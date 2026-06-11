"""REST endpoint for the Axeane Vente Excel parser."""

import tempfile
from pathlib import Path

from fastapi import APIRouter, HTTPException, UploadFile, File
from fastapi.responses import JSONResponse

from clawbridge.parsers.axeane_vente_parser import parse_vente_excel

router = APIRouter(prefix="/api/axeane", tags=["axeane-vente"])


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
