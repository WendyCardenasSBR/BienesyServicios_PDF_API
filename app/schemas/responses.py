from pydantic import BaseModel


class SolicitudResponse(BaseModel):
    status: str
    id_asset: int
    pdf_base64: str
