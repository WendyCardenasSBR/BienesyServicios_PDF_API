from fastapi import APIRouter, Depends, HTTPException, status
from sqlalchemy.orm import Session

from app.config import settings
from app.database import get_session
from app.models.repository import SolicitudRepository
from app.services.pdf_service import WordEngine
from app.schemas.responses import SolicitudResponse

router = APIRouter(prefix="/api/v1", tags=["Solicitud"])

_word_engine = WordEngine(settings.template_path)


@router.get(
    "/solicitud/{id_asset}",
    response_model=SolicitudResponse,
    responses={404: {"description": "Solicitud not found"}},
)
def get_solicitud(id_asset: int, session: Session = Depends(get_session)):
    repo = SolicitudRepository(session)
    data = repo.get_by_id(id_asset)

    if data is None:
        raise HTTPException(
            status_code=status.HTTP_404_NOT_FOUND,
            detail=f"Solicitud with id_asset={id_asset} not found",
        )

    pdf_base64 = _word_engine.fill_and_encode(data, asset_id=id_asset)

    return SolicitudResponse(
        status="success",
        id_asset=id_asset,
        pdf_base64=pdf_base64,
    )
