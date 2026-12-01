import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from app.pipeline import PPTImagePipeline


class HttpSlideImageTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.output = Path(temp.name) / "slide.png"
        self.pipeline = PPTImagePipeline(SimpleNamespace(
            output_root=temp.name, image_timeout=30, image_retries=0,
            image_size="4K", image_variants=1,
        ))
        factory = patch("app.pipeline.requests.Session")
        self.addCleanup(factory.stop)
        self.session = factory.start().return_value.__enter__.return_value
        self.session.post.return_value.status_code = 200
        self.session.post.return_value.text = ""
        download = self.session.get.return_value.__enter__.return_value
        download.iter_content.return_value = [b"slide bytes"]

    def generate(self, endpoint, response):
        self.session.post.return_value.json.return_value = response
        self.pipeline._generate_http_slide_image(
            image_api_url=endpoint, image_api_key="test", image_model="image-01",
            prompt="A harbor", output_path=self.output, slide_page=None, logger=None,
        )

    def test_regional_endpoints_request_and_download_a_widescreen_slide(self):
        for host in ("api.minimax.io", "api.minimaxi.com"):
            with self.subTest(host=host):
                endpoint = f"https://{host}/v1/image_generation"
                url = "https://images.example/slide.png"
                self.generate(endpoint, {"base_resp": {"status_code": 0},
                                         "data": {"image_urls": [url]}})
                self.assertEqual(self.session.post.call_args.args, (endpoint,))
                self.assertEqual(self.session.post.call_args.kwargs["json"], {
                    "model": "image-01", "prompt": "A harbor", "aspect_ratio": "16:9",
                    "n": 1, "response_format": "url",
                })
                self.session.get.assert_called_with(url, stream=True, timeout=30)
                self.assertEqual(self.output.read_bytes(), b"slide bytes")

    def test_service_error_prevents_download(self):
        with self.assertRaisesRegex(ValueError, "invalid prompt"):
            self.generate("https://api.minimax.io/v1/image_generation", {
                "base_resp": {"status_code": 1001, "status_msg": "invalid prompt"},
                "data": {"image_urls": ["https://images.example/unused.png"]},
            })
        self.session.get.assert_not_called()

    def test_generic_http_payload_and_result_remain_supported(self):
        self.generate("https://custom.example/v1/image_generation",
                      {"results": [{"url": "https://images.example/generic.png"}]})
        self.assertEqual(self.session.post.call_args.kwargs["json"], {
            "model": "image-01", "prompt": "A harbor", "imageSize": "4K",
            "variants": 1, "shutProgress": True,
        })
        self.assertEqual(self.output.read_bytes(), b"slide bytes")
