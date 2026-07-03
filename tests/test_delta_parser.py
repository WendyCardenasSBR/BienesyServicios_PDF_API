import json
import pytest
from app.services.delta_parser import DeltaParser


@pytest.fixture
def parser():
    return DeltaParser()


class TestToPlainText:
    def test_none_value(self, parser):
        assert parser.to_plain_text(None) == ""

    def test_empty_string(self, parser):
        assert parser.to_plain_text("") == ""

    def test_plain_string_not_json(self, parser):
        assert parser.to_plain_text("hello world") == "hello world"

    def test_simple_insert(self, parser):
        delta = json.dumps({"ops": [{"insert": "Hello "}, {"insert": "World"}]})
        assert parser.to_plain_text(delta) == "Hello World"

    def test_newlines(self, parser):
        delta = json.dumps({"ops": [{"insert": "Line 1\n"}, {"insert": "Line 2"}]})
        assert parser.to_plain_text(delta) == "Line 1\nLine 2"

    def test_skips_non_string_inserts(self, parser):
        delta = json.dumps({
            "ops": [
                {"insert": "Text "},
                {"insert": {"embed": True}, "attributes": {"color": "red"}},
                {"insert": "more"},
            ]
        })
        assert parser.to_plain_text(delta) == "Text more"

    def test_attributes_ignored(self, parser):
        delta = json.dumps({
            "ops": [{"insert": "Bold ", "attributes": {"bold": True}}]
        })
        assert parser.to_plain_text(delta) == "Bold"

    def test_strips_whitespace(self, parser):
        delta = json.dumps({"ops": [{"insert": "  spaced  "}]})
        assert parser.to_plain_text(delta) == "spaced"

    def test_real_sample(self, parser):
        delta = json.dumps({
            "ops": [
                {"insert": "La Subred Integrada de Servicios de Salud "},
                {"insert": "Centro Oriente E.S.E."},
            ]
        })
        result = parser.to_plain_text(delta)
        assert "Subred" in result
        assert "Centro Oriente" in result


class TestDeltaParserEdgeCases:
    def test_invalid_json(self, parser):
        assert parser.to_plain_text("{invalid}") == "{invalid}"

    def test_empty_ops_list(self, parser):
        delta = json.dumps({"ops": []})
        assert parser.to_plain_text(delta) == ""

    def test_not_a_dict(self, parser):
        delta = json.dumps(["not", "a", "dict"])
        assert parser.to_plain_text(delta) == json.dumps(["not", "a", "dict"])

    def test_list_of_dicts_with_missing_insert(self, parser):
        delta = json.dumps({"ops": [{"attributes": {"bold": True}}]})
        assert parser.to_plain_text(delta) == ""
