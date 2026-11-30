import io
import unittest
from unittest.mock import patch

from PIL import Image
from streamlit.testing.v1 import AppTest

from app_workflow import _review_thumbnail


class MobileReviewTests(unittest.TestCase):
    def test_lower_recognition_button_processes_nine_uploaded_photos(self):
        photos = []
        for index in range(9):
            photo = io.BytesIO()
            photo.name = f"phone-{index + 1}.jpg"
            with Image.new("RGB", (64, 48), (index * 24, 0, 0)) as image:
                image.save(photo, format="JPEG")
            photos.append(photo)

        def local_uploads(*args, key, **kwargs):
            return photos if key == "case_uploads" else None

        def offline_recognition(client, asset, model):
            aid = asset["id"]
            return {"asset_id": aid, "category": "imaging", "title": "胸部影像",
                    "date": "", "findings": ["检查已完成"], "transcription": "",
                    "warnings": [], "regions": [{"id": f"{aid}-r1", "label": "检查图",
                                                  "box": [0, 0, 1000, 1000]}]}

        app = AppTest.from_string("from app_workflow import render_workflow\nrender_workflow()")

        def generate_button():
            return next(button for button in app.button if button.label == "整理病例并生成图文 PPT")

        with (patch("app_workflow.st.file_uploader", side_effect=local_uploads),
              patch("app_workflow.setting", return_value="offline-test"),
              patch("app_workflow.make_client"),
              patch("app_workflow.analyze_asset", side_effect=offline_recognition) as recognize,
              patch("app_workflow._show_review_preview") as preview):
            app.run(timeout=20)
            self.assertEqual(list(app.exception), [])
            self.assertIn("已上传 9 张照片，已识别 0 张。", [m.value for m in app.markdown])
            self.assertTrue(generate_button().disabled)
            lower = app.button(key="recognize_below")
            self.assertFalse(lower.disabled)
            lower.click().run(timeout=20)
            self.assertEqual(list(app.exception), [])
            self.assertIn("已上传 9 张照片，已识别 9 张。", [m.value for m in app.markdown])
            self.assertEqual([call.args[1]["name"] for call in recognize.call_args_list],
                             [photo.name for photo in photos])
            self.assertEqual(sum(e.label.endswith("· 已识别") for e in app.expander), 9)
            self.assertFalse(generate_button().disabled)
            preview.assert_not_called()

    def test_collapsed_photos_keep_review_data_without_generating_images(self):
        app = AppTest.from_string("""
import streamlit as st
from app_workflow import review_assets
if "assets" not in st.session_state:
    st.session_state.upload_signature = "synthetic"
    st.session_state.assets = [{"id": f"img-{i}", "name": f"photo{i}.jpg"}
                               for i in range(9)]
    st.session_state.analyses = {"img-0": {"asset_id": "img-0", "category": "imaging",
        "date": "", "title": "检查", "findings": [], "transcription": "", "warnings": [],
        "regions": [{"id": "img-0-r1", "label": "图组", "box": [0, 0, 1000, 1000]}]}}
    st.session_state.asset_errors = {"img-2": "请求超时"}
    st.session_state.refine_errors = {}
    st.session_state.analysis_versions = {}
    st.session_state.crop_edits = {}
assets, analyses, pending = review_assets()
st.session_state.result = (len(analyses), len(pending))
""")
        with patch("app_workflow._show_review_preview") as render_preview:
            app.run()
            self.assertEqual(list(app.exception), [])
            self.assertEqual(app.session_state.result, (1, 8))
            self.assertTrue(any("photo2.jpg · 识别失败" in e.label for e in app.expander))
            self.assertTrue(any("请求超时" in e.value for e in app.error))
            self.assertTrue(any("photo3.jpg · 待识别" in e.label for e in app.expander))
            # Validation of a collapsed crop still blocks an invalid export.
            app.slider[0].set_range(200, 200).run()
            self.assertEqual(app.session_state.result[1], 9)
            render_preview.assert_not_called()

    def test_preview_bounds_and_orientation_match_the_selected_source_pixels(self):
        with Image.new("RGB", (2400, 1000), (255, 0, 0)) as image:
            image.paste((0, 0, 255), (1200, 0, 2400, 1000))
            full = _review_thumbnail(image)
            right = _review_thumbnail(image, (1200, 0, 2400, 1000))
            self.assertEqual(image.size, (2400, 1000))
        with Image.open(io.BytesIO(full)) as full, Image.open(io.BytesIO(right)) as region:
            self.assertEqual(full.size, (1100, 458))
            self.assertEqual(region.size, (1100, 917))
            self.assertGreater(full.getpixel((100, 200))[0], 245)
            self.assertGreater(region.getpixel((100, 200))[2], 245)


if __name__ == "__main__":
    unittest.main()
