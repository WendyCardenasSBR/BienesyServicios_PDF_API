from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware

from app.controllers.solicitud import router as solicitud_router

app = FastAPI(
    title="PDF Filler SBR API",
    description="Enterprise API to fill PDF form AP-IA-FT-001 from SQL Server data",
    version="1.0.0",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

app.include_router(solicitud_router)
