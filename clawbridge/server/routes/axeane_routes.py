"""
REST endpoints for Axeane Kompta automation:
  POST /api/axeane/navigate   — open PWA and go to Saisie des écritures
  POST /api/axeane/parse-vente — parse Excel journal
"""

import tempfile
from pathlib import Path

from fastapi import APIRouter, HTTPException, UploadFile, File
from fastapi.responses import JSONResponse
from pydantic import BaseModel

from clawbridge.parsers.axeane_navigator import run_navigation
from clawbridge.parsers.axeane_vente_parser import parse_vente_excel

router = APIRouter(prefix="/api/axeane", tags=["axeane"])


class NavigateRequest(BaseModel):
    entreprise: str = "CPR"
    exercice: str   = "EX 2026"
    cdp_url: str    = "http://localhost:9222"


@router.post("/navigate")
def navigate(req: NavigateRequest):
    """
    Tell the agent: navigate to Saisie des écritures for a given context.
    """
    try:
        run_navigation(req.entreprise, req.exercice, req.cdp_url)
        return {"status": "ok", "message": f"Navigated to Saisie des écritures — {req.entreprise} / {req.exercice}"}
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@router.post("/parse-vente")
async def parse_vente(file: UploadFile = File(...)) -> JSONResponse:
    """
    Accept a Tunisian Vente Excel journal (.xlsx) and return
    balanced double-entry JSON payloads.
    """
    if not file.filename.endswith(".xlsx"):
        raise HTTPException(status_code=400, detail="Only .xlsx files are accepted.")

    contents = await file.read()

    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
        tmp.write(contents)
        tmp_path = Path(tmp.name)

    try:
        entries = parse_vente_excel(tmp_path)
    except ValueError as exc:
        raise HTTPException(status_code=422, detail=str(exc))
    finally:
        tmp_path.unlink(missing_ok=True)

    return JSONResponse(content=entries)
