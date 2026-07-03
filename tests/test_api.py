import base64
import os

import requests

BASE_URL = os.environ.get("API_URL", "http://127.0.0.1:8000")


class TestGetSolicitud:
    def test_existing_id_returns_pdf(self):
        r = requests.get(f"{BASE_URL}/api/v1/solicitud/1")
        assert r.status_code == 200
        data = r.json()
        assert data["status"] == "success"
        assert data["id_asset"] == 1
        decoded = base64.b64decode(data["pdf_base64"])
        assert decoded[:5] == b"%PDF-"
        assert len(decoded) > 1000

    def test_nonexistent_id_returns_404(self):
        r = requests.get(f"{BASE_URL}/api/v1/solicitud/999999")
        assert r.status_code == 404
        data = r.json()
        assert "not found" in data["detail"].lower()

    def test_response_has_expected_structure(self):
        r = requests.get(f"{BASE_URL}/api/v1/solicitud/1")
        assert r.status_code == 200
        data = r.json()
        assert set(data.keys()) == {"status", "id_asset", "pdf_base64"}

    def test_pdf_can_be_saved_to_file(self):
        r = requests.get(f"{BASE_URL}/api/v1/solicitud/1")
        assert r.status_code == 200
        data = r.json()
        decoded = base64.b64decode(data["pdf_base64"])
        output_dir = os.path.join(os.path.dirname(os.path.dirname(__file__)), "output")
        os.makedirs(output_dir, exist_ok=True)
        path = os.path.join(output_dir, "test_api_output.pdf")
        with open(path, "wb") as f:
            f.write(decoded)
        assert os.path.getsize(path) > 1000


class TestHealthCheck:
    def test_swagger_docs_available(self):
        r = requests.get(f"{BASE_URL}/docs")
        assert r.status_code == 200
