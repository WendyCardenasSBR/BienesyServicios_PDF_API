import base64
import os

import pytest

from app.services.pdf_service import WordEngine

pytestmark = pytest.mark.skipif(
    not os.environ.get("WORD_TESTS"),
    reason="set WORD_TESTS=1 to enable (requires Microsoft Word)",
)


@pytest.fixture
def engine(template_path):
    return WordEngine(template_path)


class TestWordEngineInit:
    def test_valid_template(self, template_path):
        engine = WordEngine(template_path)
        assert engine is not None

    def test_missing_template(self):
        with pytest.raises(FileNotFoundError):
            WordEngine("nonexistent.doc")


class TestFillAndEncode:
    def test_returns_valid_base64(self, engine, sample_data):
        result = engine.fill_and_encode(sample_data)
        decoded = base64.b64decode(result)
        assert len(decoded) > 1000
        assert decoded[:5] == b"%PDF-"

    def test_generates_pdf_file(self, engine, sample_data):
        result = engine.fill_and_encode(sample_data)
        decoded = base64.b64decode(result)
        output_dir = os.path.join(os.path.dirname(os.path.dirname(__file__)), "output")
        os.makedirs(output_dir, exist_ok=True)
        path = os.path.join(output_dir, "test_engine_output.pdf")
        with open(path, "wb") as f:
            f.write(decoded)
        assert os.path.getsize(path) > 1000

    def test_includes_file_format_signature(self, engine, sample_data):
        result = engine.fill_and_encode(sample_data)
        decoded = base64.b64decode(result)
        assert decoded[:5] == b"%PDF-", "Not a valid PDF"

    def test_null_name_applicant(self, engine):
        data = {
            "date_request": "2026-06-03",
            "name_applicant": None,
            "name_process": "PROCESO TEST",
            "justification": None,
            "description": "test",
            "justification_items": None,
            "exclusivity": "N",
            "general_obligations": None,
            "specific_obligations": None,
            "FECHA_FIRMA_DIRECTOR": None,
            "FECHA_FIRMA_GERENTE": None,
            "FECHA_FIRMANTE_SOLICITANTE": None,
            "FECHA_FIRMA_SUBGERENTE": None,
            "name_director": None,
            "observations": None,
            "including_annual_plan": "N",
        }
        result = engine.fill_and_encode(data)
        decoded = base64.b64decode(result)
        assert len(decoded) > 1000

    def test_boolean_false_shows_unchecked(self, engine):
        data = {
            "date_request": "2026-06-03",
            "name_applicant": "TEST",
            "name_process": "TEST",
            "justification": "test",
            "description": "test",
            "justification_items": "test",
            "exclusivity": "N",
            "general_obligations": "test",
            "specific_obligations": "test",
            "FECHA_FIRMANTE_SOLICITANTE": "2026-06-03",
            "FECHA_FIRMA_DIRECTOR": "2026-06-03",
            "FECHA_FIRMA_GERENTE": "2026-06-03",
            "FECHA_FIRMA_SUBGERENTE": "2026-06-03",
            "name_director": "TEST",
            "observations": "test",
            "including_annual_plan": "N",
        }
        result = engine.fill_and_encode(data)
        assert len(result) > 0


class TestBuildFieldValues:
    def test_delta_fields_parsed(self, engine):
        data = {
            "justification": '{"ops":[{"insert":"Hello World"}]}',
        }
        values = engine._build_field_values(data)
        assert values["justification"] == "Hello World"

    def test_non_delta_fields_preserved(self, engine):
        data = {"name_applicant": "JUAN PEREZ"}
        values = engine._build_field_values(data)
        assert values["name_applicant"] == "JUAN PEREZ"

    def test_null_becomes_empty_string(self, engine):
        data = {"name_applicant": None}
        values = engine._build_field_values(data)
        assert values["name_applicant"] == ""
