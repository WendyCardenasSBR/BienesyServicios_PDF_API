# Tests - pdf_filler_sbr

## Requisitos

- Python 3.11+
- Dependencias instaladas: `pip install -r requirements.txt`
- Servidor API corriendo para `test_api.py` (por defecto en `http://127.0.0.1:8000`)
- Microsoft Word instalado para `test_word_engine.py` (requiere `WORD_TESTS=1`)
- Template Word en `templates/AP-IA-FT-001 FORMATO SOLICITUD DE BIEN O SERVICIO..doc`

## Cómo correrlos

```bash
# Todos los tests
pytest tests/ -v

# Solo un archivo
pytest tests/test_delta_parser.py -v

# Solo una clase
pytest tests/test_delta_parser.py::TestToPlainText -v

# Solo un test
pytest tests/test_delta_parser.py::TestToPlainText::test_simple_insert -v

# Incluir tests de Word (requiere Microsoft Word)
WORD_TESTS=1 pytest tests/test_word_engine.py -v

# Con cobertura
pytest tests/ -v --cov=app --cov-report=term-missing

# API URL personalizada
API_URL=http://192.168.1.100:8000 pytest tests/test_api.py -v
```

---

## test_api.py — Tests de integración de la API REST

Requiere el servidor corriendo. Variables de entorno: `API_URL` (default `http://127.0.0.1:8000`).

### TestGetSolicitud

| Test | Descripción | Entrada | Salida esperada |
|------|-------------|---------|-----------------|
| `test_existing_id_returns_pdf` | Obtener PDF de una solicitud existente | `GET /api/v1/solicitud/1` | `200 OK`, JSON con `status: "success"`, `id_asset: 1`, `pdf_base64` que decodifica a PDF válido (>1000 bytes, header `%PDF-`) |
| `test_nonexistent_id_returns_404` | Solicitud inexistente | `GET /api/v1/solicitud/999999` | `404 Not Found`, JSON con `detail` conteniendo "not found" |
| `test_response_has_expected_structure` | Estructura de respuesta correcta | `GET /api/v1/solicitud/1` | `200 OK`, JSON con keys exactas: `status`, `id_asset`, `pdf_base64` |
| `test_pdf_can_be_saved_to_file` | El PDF se puede guardar a disco | `GET /api/v1/solicitud/1` | `200 OK`, archivo `output/test_api_output.pdf` generado válido (>1000 bytes) |

### TestHealthCheck

| Test | Descripción | Entrada | Salida esperada |
|------|-------------|---------|-----------------|
| `test_swagger_docs_available` | Swagger UI disponible | `GET /docs` | `200 OK` |

---

## test_delta_parser.py — Tests unitarios del DeltaParser

Convierte formato Delta (Quill.js editor) a texto plano. No requiere servicios externos.

### TestToPlainText

| Test | Descripción | Entrada | Salida esperada |
|------|-------------|---------|-----------------|
| `test_none_value` | Valor None | `None` | `""` (string vacío) |
| `test_empty_string` | String vacío | `""` | `""` |
| `test_plain_string_not_json` | Texto plano sin formato Delta | `"hello world"` | `"hello world"` |
| `test_simple_insert` | Dos inserts consecutivos | `{"ops":[{"insert":"Hello "},{"insert":"World"}]}` | `"Hello World"` |
| `test_newlines` | Saltos de línea en inserts | `{"ops":[{"insert":"Line 1\n"},{"insert":"Line 2"}]}` | `"Line 1\nLine 2"` |
| `test_skips_non_string_inserts` | Inserts que son objetos (embeds) | `{"ops":[{"insert":"Text "},{"insert":{"embed":true}},{"insert":"more"}]}` | `"Text more"` (ignora el embed) |
| `test_attributes_ignored` | Atributos de formato ignorados | `{"ops":[{"insert":"Bold ","attributes":{"bold":true}}]}` | `"Bold"` |
| `test_strips_whitespace` | Espacios sobrantes | `{"ops":[{"insert":"  spaced  "}]}` | `"spaced"` |
| `test_real_sample` | Texto real de la aplicación | Delta con "La Subred Integrada..." | String conteniendo "Subred" y "Centro Oriente" |

### TestDeltaParserEdgeCases

| Test | Descripción | Entrada | Salida esperada |
|------|-------------|---------|-----------------|
| `test_invalid_json` | JSON malformado | `"{invalid}"` | `"{invalid}"` (devuelve el texto original) |
| `test_empty_ops_list` | Lista de ops vacía | `{"ops":[]}` | `""` |
| `test_not_a_dict` | Input no es un dict | `["not","a","dict"]` | `'["not","a","dict"]'` (serializado) |
| `test_list_of_dicts_with_missing_insert` | Op sin key `insert` | `{"ops":[{"attributes":{"bold":true}}]}` | `""` |

---

## test_word_engine.py — Tests de integración del motor Word-to-PDF

Requiere Microsoft Word instalado. Saltado a menos que `WORD_TESTS=1`. Usa `conftest.py` fixtures: `sample_data` y `template_path`.

### TestWordEngineInit

| Test | Descripción | Entrada | Salida esperada |
|------|-------------|---------|-----------------|
| `test_valid_template` | Inicializar con template válido | `template_path` (archivo `.doc` existente) | Instancia de `WordEngine` creada sin errores |
| `test_missing_template` | Template inexistente | `"nonexistent.doc"` | Lanza `FileNotFoundError` |

### TestFillAndEncode

| Test | Descripción | Entrada | Salida esperada |
|------|-------------|---------|-----------------|
| `test_returns_valid_base64` | Llenar template y obtener PDF | `sample_data` completo | Base64 que decodifica a PDF válido (>1000 bytes, header `%PDF-`) |
| `test_generates_pdf_file` | El PDF se puede guardar a disco | `sample_data` completo | Archivo `output/test_engine_output.pdf` válido (>1000 bytes) |
| `test_includes_file_format_signature` | Firma PDF presente | `sample_data` completo | Bytes decodificados empiezan con `%PDF-` |
| `test_null_name_applicant` | Campos null manejados correctamente | Datos con `name_applicant: None` y varios nulls | PDF generado válido (>1000 bytes) |
| `test_boolean_false_shows_unchecked` | Todos los campos llenos, exclusivity "N" | Datos completos con `including_annual_plan: "N"` | PDF generado (no vacío) |

### TestBuildFieldValues

| Test | Descripción | Entrada | Salida esperada |
|------|-------------|---------|-----------------|
| `test_delta_fields_parsed` | Campos Delta se convierten a texto plano | `justification` con Delta JSON | `values["justification"]` = `"Hello World"` |
| `test_non_delta_fields_preserved` | Campos normales se mantienen | `name_applicant: "JUAN PEREZ"` | `values["name_applicant"]` = `"JUAN PEREZ"` |
| `test_null_becomes_empty_string` | Null se convierte en string vacío | `name_applicant: None` | `values["name_applicant"]` = `""` |
