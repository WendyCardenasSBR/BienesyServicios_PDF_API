# "Bienes y servicios" PDF generator API

Enterprise FastAPI service to fill institutional form **AP-IA-FT-001** from SQL Server data, returning the result as Base64 PDF.

The template is a legacy `.doc` file (not `.docx`, not PDF with AcroForm). It is edited via **Microsoft Word COM automation** (`win32com` + `DispatchEx`) and exported to PDF.

## Project Structure

```
app/
├── main.py                    # FastAPI app factory + CORS middleware
├── config.py                  # Settings (pydantic-settings, env-aware)
├── database.py                # SQLAlchemy engine, session factory, DI
├── models/
│   └── repository.py          # Repository: parametrized SQL via text()
├── services/
│   ├── delta_parser.py        # DeltaParser: Delta Quill JSON → plain text
│   └── pdf_service.py         # WordEngine: .doc fill + PDF export via Word COM
├── controllers/
│   └── solicitud.py           # FastAPI router (thin controller)
└── schemas/
    └── responses.py           # Pydantic response models
tests/
├── conftest.py                # Shared fixtures (sample data, template path)
├── test_delta_parser.py       # Unit tests for DeltaParser (no external deps)
├── test_word_engine.py        # Integration tests for WordEngine (requires Word)
└── test_api.py                # Integration tests for HTTP endpoint
output/                        # Generated PDFs land here
templates/                     # Template .doc + signature.png
```

**Layers:**
- **Config** → environment-aware credentials and connection strings
- **Database** → engine + session dependency injection
- **Repository** → data access layer (parametrized SQL via `text()`)
- **Services** → business logic (`DeltaParser`, `WordEngine`)
- **Controllers** → HTTP routes (thin, delegates to services)
- **Schemas** → API contract validation (Pydantic)

## Endpoint

### `GET /api/v1/solicitud/{id_asset}`

| Status | Description |
|--------|-------------|
| 200    | `{"status":"success","id_asset":1,"pdf_base64":"JVBERi0x..."}` |
| 404    | `{"detail":"Solicitud with id_asset=999 not found"}` |

## Prerequisites

- **Python 3.10+**
- **Microsoft Word** (Office desktop) — required for COM automation
- **ODBC Driver 17 for SQL Server**

## Setup

```bash
# 1. Create virtual environment
python -m venv venv

# 2. Activate it
#    Windows (PowerShell):
.\venv\Scripts\Activate.ps1
#    Windows (CMD):
venv\Scripts\activate.bat

# 3. Copy environment config
copy .env.example .env

# 4. Install dependencies
pip install -r requirements.txt

# 5. Run (dev mode, port 8000)
uvicorn app.main:app --reload
```

> **Note**: In PowerShell, `activate.bat` does NOT work (environment changes are lost in the child process). Always use `.\venv\Scripts\Activate.ps1`.

## Configuration

Set environment variables (prefix `APP_`) or edit `.env` file:

| Variable | Default | Purpose |
|----------|---------|---------|
| `APP_ENV` | `dev` | `dev` or `qa` |
| `APP_DB_HOST` | `172.31.43.43` | SQL Server host |
| `APP_DB_DRIVER` | `ODBC Driver 17 for SQL Server` | ODBC driver name |
| `APP_DEV_DB_NAME` | `BienesyServicios_dev` | Dev database |
| `APP_DEV_DB_USER` | `saDEV` | Dev login |
| `APP_DEV_DB_PASS` | `b456_g3Is7Tj` | Dev password |
| `APP_QA_DB_NAME` | `BienesyServicios_qa` | QA database |
| `APP_QA_DB_USER` | `saQA` | QA login |
| `APP_QA_DB_PASS` | `cn20Qkq69=5` | QA password |
| `APP_TEMPLATE_PATH` | `templates/AP-IA-FT-001 FORMATO SOLICITUD DE BIEN O SERVICIO..doc` | Path to the .doc template |

## Usage

### 1. Swagger UI (recommended)
With the server running, open:
```
http://localhost:8000/docs
```
Click `GET /api/v1/solicitud/{id_asset}`, then **Try it out**, enter an `id_asset` (e.g. 1), and press **Execute**.

### 2. With curl
```bash
curl http://localhost:8000/api/v1/solicitud/1
```

### 3. With Python requests
```python
import requests
import base64

resp = requests.get("http://localhost:8000/api/v1/solicitud/1")
data = resp.json()

with open("output/solicitud.pdf", "wb") as f:
    f.write(base64.b64decode(data["pdf_base64"]))
```

### 4. Expected response
```json
{
  "status": "success",
  "id_asset": 1,
  "pdf_base64": "JVBERi0xLjQKJ..."
}
```

## Running Tests

```bash
# Unit tests (no external dependencies)
pytest tests/test_delta_parser.py -v

# API integration tests (requires running server)
pytest tests/test_api.py -v

# WordEngine integration tests (requires Microsoft Word)
$env:WORD_TESTS=1
pytest tests/test_word_engine.py -v

# All
pytest tests -v
```

Generated PDFs from tests are saved to the `output/` folder.

## How It Works

1. The template is a legacy `.doc` file with a complex table (27 rows × 12 cols, many merged cells).
2. `WordEngine` opens the document via `win32com.client.DispatchEx("Word.Application")`.
3. Each field is placed into its corresponding cell:

   | Field | Row | Col | Strategy |
   |-------|-----|-----|----------|
   | date_request | 1 | 2 | `_set_cell` (placeholder) |
   | name_applicant | 5 | 2 | `_set_cell` (empty cell) |
   | name_process | 6 | 2 | `_set_cell` (empty cell) |
   | justification | 9 | 1 | `_set_cell` (blank field below title) |
   | description | 12 | 1 | `_append_to_cell` (after label) |
   | justification_items | 15-16 | 2-4 | Parsed into structured items → Col 2 (Nombre/Descripción), Col 3 (Cantidad), Col 4 (Unidad de medida) |
   | exclusivity | 17 | 1 | Regex `_{3,}` → ` [ ]`, `SI [X]` or `NO [X]` |
   | general_obligations / specific_obligations | 21 | 1 | Bulleted list (Generales: + Especificas:) |
   | applicant signature (name + C.C. + date) | 22 | 3 | Inline image 35pt + text via hanging indent (FirstLineIndent=-35) |
   | director signature (name + C.C. + date) | 23 | 3 | Inline image 35pt + text via hanging indent |
   | subgerente signature (C.C. + date) | 24 | 3 | Inline image 35pt + text via hanging indent |
   | gerente signature (C.C. + date) | 25 | 3 | Inline image 35pt + text via hanging indent |
   | including_annual_plan | 26 | 1 | Regex `_{3,}` → ` [ ]`, `SI [X]` or `NO [X]` |
   | observations | 27 | 1 | `_append_to_cell` (after label) |

4. `justification_items` is parsed from Delta Quill JSON into structured records (item number, description, unit, quantity). Only items with a unit+quantity pair are placed into the items table (rows 15-16, max 2 items).
5. Boolean fields use proper spacing (`SI [ ] NO [ ]`) and correctly check `NO [X]` when the field value is `N`.
6. Obligations are rendered as a bulleted list with `•` characters under "Generales:" and "Especificas:" sections.
7. Signature fields use `InlineShapes.AddPicture` (35×35pt) with `FirstLineIndent=-35` hanging indent to place the image left of the text. All lines (name, C.C., date) share the same `LeftIndent=42` and `Alignment=0` for consistent x=584pt alignment.
8. Signature date is the current generation time (not the stored DB date).
9. The filled document is exported to PDF via `doc.SaveAs(…, FileFormat=17)`.
10. The PDF is read into memory, Base64-encoded, and returned in the JSON response.

## Security Notes

- Credentials are loaded via pydantic-settings from environment variables (highest priority) or `.env` file
- All SQL queries use `text()` with named parameters to prevent injection
- Template is validated at startup — app fails fast if file is missing
- PDF generation runs entirely in memory (`BytesIO`) — no temp files written to disk
- Each request starts a new Word instance via `DispatchEx` (isolated, no stale process reuse)
- CORS middleware enabled for frontend consumption
