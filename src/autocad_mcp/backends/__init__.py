"""Selección de backend.

Variable de entorno ``AUTOCAD_MCP_BACKEND``:

* ``auto`` (por defecto): usa AutoCAD vía COM si está disponible (Windows),
  si no cae al backend DXF.
* ``autocad``: exige AutoCAD vía COM.
* ``dxf``: usa ezdxf (sin AutoCAD), ideal para Mac/Linux o para generar
  archivos en lote.

``AUTOCAD_MCP_DXF_PATH`` define el archivo DXF inicial del backend DXF.
"""

from __future__ import annotations

import logging
import os
import sys

from .base import CadBackend

log = logging.getLogger(__name__)


def create_backend(kind: str | None = None) -> CadBackend:
    kind = (kind or os.environ.get("AUTOCAD_MCP_BACKEND", "auto")).lower()

    if kind in ("autocad", "com", "auto") and sys.platform == "win32":
        try:
            from .com_backend import ComBackend

            return ComBackend()
        except Exception as exc:
            if kind != "auto":
                raise
            log.warning("No se pudo conectar con AutoCAD (%s); uso el backend DXF", exc)
    elif kind in ("autocad", "com"):
        raise RuntimeError("El backend 'autocad' sólo funciona en Windows con AutoCAD instalado")

    from .dxf_backend import DxfBackend

    return DxfBackend(os.environ.get("AUTOCAD_MCP_DXF_PATH"))


__all__ = ["CadBackend", "create_backend"]
