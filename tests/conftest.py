import sys
import os

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

import pytest

pytest.register_assert_rewrite("tests.test_word_engine")


@pytest.fixture(scope="session")
def sample_data():
    return {
        "date_request": "2026-06-03",
        "name_applicant": "JUAN CARLOS PEREZ GOMEZ",
        "name_process": "OFICINA DE SISTEMAS DE INFORMACION TIC",
        "justification": "Justificacion de prueba con texto largo",
        "description": "Descripcion del bien o servicio a contratar",
        "justification_items": "Especificaciones tecnicas detalladas",
        "exclusivity": "S",
        "general_obligations": "Cumplir con las normas de seguridad",
        "specific_obligations": "Entregar informes mensuales",
        "FECHA_FIRMANTE_SOLICITANTE": "2026-06-03",
        "FECHA_FIRMA_SUBGERENTE": "2026-06-04",
        "FECHA_FIRMA_GERENTE": "2026-06-05",
        "FECHA_FIRMA_DIRECTOR": "2026-06-06",
        "name_director": "MARIA FERNANDA GARCIA",
        "observations": "Sin observaciones relevantes",
        "including_annual_plan": "S",
    }


@pytest.fixture(scope="session")
def template_path():
    return os.path.abspath(
        "templates/AP-IA-FT-001 FORMATO SOLICITUD DE BIEN O SERVICIO..doc"
    )
