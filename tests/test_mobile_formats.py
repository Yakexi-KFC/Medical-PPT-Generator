import io
import unittest
from unittest.mock import patch

import pillow_heif
from PIL import Image

import vision_pipeline as vision


class MobilePhotoFormatTests(unittest.TestCase):
    def test_mpo_named_jpeg_uses_oriented_primary_photo_and_strips_metadata(self):
        primary = Image.new("RGB", (90, 60), "red")
        primary.paste("blue", (45, 0, 90, 60))
        metadata = Image.Exif()
        metadata[274] = 6
        metadata[315] = "synthetic-private-metadata"
        source = io.BytesIO()
        primary.save(source, format="MPO", save_all=True, append_images=[Image.new("RGB", (30, 20), "green")],
                     exif=metadata, quality=95)
        with Image.open(io.BytesIO(source.getvalue())) as original:
            self.assertEqual((original.format, original.n_frames), ("MPO", 2))
        asset = vision.prepare_asset(source.getvalue(), "IMG_1208.jpeg")
        with Image.open(io.BytesIO(asset["image_bytes"])) as result:
            self.assertEqual(result.format, "PNG")
            self.assertEqual(result.size, (60, 90))
            self.assertGreater(result.getpixel((30, 10))[0], 240)
            self.assertGreater(result.getpixel((30, 80))[2], 240)
            self.assertFalse(result.getexif())

    def test_heic_source_decoded_for_native_and_jpeg_extensions(self):
        primary = Image.new("RGB", (90, 60), (35, 60, 205))
        metadata = Image.Exif()
        metadata[315] = "synthetic-private-metadata"
        primary.info["exif"] = metadata.tobytes()
        source = io.BytesIO()
        pillow_heif.from_pillow(primary).save(source, quality=95)
        for filename in ("report.heic", "report.heif", "phone-export.jpeg"):
            with self.subTest(filename=filename):
                asset = vision.prepare_asset(source.getvalue(), filename)
                with Image.open(io.BytesIO(asset["image_bytes"])) as result:
                    self.assertEqual((result.format, result.size), ("PNG", (90, 60)))
                    self.assertGreater(result.getpixel((45, 30))[2], 190)
                    self.assertFalse(result.getexif())
        with patch.object(vision, "MAX_IMAGE_PIXELS", 100), self.assertRaises(vision.VisionPipelineError):
            vision.prepare_asset(source.getvalue(), "large.jpeg")

    def test_rejects_heif_collection_with_two_independent_reports(self):
        reports = pillow_heif.from_pillow(Image.new("RGB", (90, 60), "white"))
        reports.add_from_pillow(Image.new("RGB", (90, 60), "black"))
        source = io.BytesIO()
        reports.save(source)
        self.assertEqual(len(pillow_heif.open_heif(source.getvalue())), 2)
        with self.assertRaises(vision.VisionPipelineError):
            vision.prepare_asset(source.getvalue(), "reports.heic")


if __name__ == "__main__":
    unittest.main()
