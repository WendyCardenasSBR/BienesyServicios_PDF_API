from sqlalchemy import text
from sqlalchemy.orm import Session
from typing import Optional, Dict, Any


SQL_QUERY = text("""
SELECT
    srco_asset_service.date AS date_request,
    srco_asset_service.name_applicant AS name_applicant,
    srco_process_upss.name_process_upss AS name_process,
    srco_asset_service.justification AS justification,
    srco_asset_service.description AS description,
    srco_asset_service.justification_items AS justification_items,
    CASE WHEN srco_asset_service.exclusivity = 0 THEN 'N' ELSE 'S' END AS exclusivity,
    srco_asset_service.general_obligation AS general_obligations,
    srco_asset_service.specific_obligation AS specific_obligations,
    srco_asset_service.applicant_signature_date AS FECHA_FIRMANTE_SOLICITANTE,
    srco_asset_service.assistant_manager_signature_date AS FECHA_FIRMA_SUBGERENTE,
    srco_asset_service.manager_signature_date AS FECHA_FIRMA_GERENTE,
    srco_asset_service.director_signature_date AS FECHA_FIRMA_DIRECTOR,
    srco_asset_service.name_director AS name_director,
    srco_asset_service.applicant_signature_code AS applicant_signature_code,
    srco_asset_service.director_signature_code AS director_signature_code,
    srco_asset_service.assistant_manager_signature_code AS assistant_manager_signature_code,
    srco_asset_service.manager_signature_code AS manager_signature_code,
    srco_asset_service.observation AS observations,
    CASE WHEN srco_asset_service.including_annual_plan = 0 THEN 'N' ELSE 'S' END AS including_annual_plan
FROM srco_asset_service
INNER JOIN srco_process_upss ON srco_process_upss.id_process_upss = srco_asset_service.process_upss_id
WHERE srco_asset_service.id_asset = :id_asset;
""")


class SolicitudRepository:
    def __init__(self, session: Session):
        self._session = session

    def get_by_id(self, id_asset: int) -> Optional[Dict[str, Any]]:
        row = self._session.execute(SQL_QUERY, {"id_asset": id_asset}).mappings().one_or_none()
        if row is None:
            return None
        return dict(row)
