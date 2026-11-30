"""A restarted upload must not reuse a half-prepared batch."""
import unittest
from unittest.mock import Mock, patch

from test_app_workflow import State, uploaded_image, workflow


@unittest.skipIf(workflow is None, "Install Streamlit and OpenAI to run workflow tests")
class InterruptedUploadTests(unittest.TestCase):
    def test_retry_prepares_every_file_after_interrupted_batch(self):
        state = State()
        files = [uploaded_image("a.png"), uploaded_image("b.png")]
        prepare = workflow.prepare_asset

        def interrupted_prepare(raw, name, aid):
            if name == "b.png":
                raise RuntimeError("simulated interruption")
            return prepare(raw, name, aid)

        with patch.object(workflow, "st", Mock(session_state=state)):
            with patch.object(workflow, "prepare_asset", side_effect=interrupted_prepare):
                with self.assertRaisesRegex(RuntimeError, "simulated interruption"):
                    workflow.sync_uploads(files)
            workflow.sync_uploads(files)
            self.assertEqual([a["name"] for a in state.assets], ["a.png", "b.png"])
            self.assertEqual(state.upload_errors, [])
