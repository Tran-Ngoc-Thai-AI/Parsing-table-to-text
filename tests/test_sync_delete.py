import sys
import unittest
from unittest.mock import MagicMock, patch

# The delete step does not parse DOCX, so docling is not needed here.
with patch.dict(sys.modules, {"src.docx_processor": MagicMock()}):
    from src.pipeline import DocumentPipeline


def blob(name, **metadata):
    return {"name": name, "etag": "e1", "content_md5": None, "metadata": metadata}


def deleted_outputs(input_names, output_names):
    input_client, output_client = MagicMock(), MagicMock()
    input_client.list_docx_metadata.return_value = [
        blob(name) for name in input_names
    ]
    output_client.list_md_metadata.return_value = [
        blob(name, source_etag="e1", source_format="VBLQ")
        for name in output_names
    ]
    DocumentPipeline().sync_blobs(input_client, output_client)
    return [
        call.kwargs["blob_name"]
        for call in output_client.delete_blob.call_args_list
    ]


class SyncDeleteTest(unittest.TestCase):
    def test_keeps_output_when_input_is_in_subfolder(self):
        self.assertEqual(deleted_outputs(["Knowledge/a.docx"], ["a.md"]), [])

    def test_keeps_output_when_input_is_at_root(self):
        self.assertEqual(deleted_outputs(["a.docx"], ["a.md"]), [])

    def test_keeps_output_when_extension_is_uppercase(self):
        self.assertEqual(deleted_outputs(["Knowledge/a.DOCX"], ["a.md"]), [])

    def test_deletes_only_output_whose_input_is_gone(self):
        self.assertEqual(
            deleted_outputs(["Knowledge/a.docx"], ["a.md", "b.md"]), ["b.md"]
        )


if __name__ == "__main__":
    unittest.main()
