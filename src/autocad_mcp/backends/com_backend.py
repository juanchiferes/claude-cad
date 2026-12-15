"""Backend que controla una instancia de AutoCAD abierta vía COM (ActiveX).

Requiere Windows, AutoCAD (no LT: LT no expone la API ActiveX) y pywin32.
"""

from __future__ import annotations

import math
import os
import time
from typing import Any

from .base import CadBackend, Point, to3d

try:  # pragma: no cover - sólo en Windows
    import pythoncom
    import win32com.client
except ImportError:  # pragma: no cover
    pythoncom = None
    win32com = None

PROGIDS = ("AutoCAD.Application",)


def _retry(fn, attempts: int = 6, delay: float = 0.5):
    """AutoCAD rechaza llamadas COM mientras está ocupado (RPC_E_CALL_REJECTED)."""
    last = None
    for _ in range(attempts):
        try:
            return fn()
        except Exception as exc:  # pragma: no cover
            last = exc
            if "rejected" in str(exc).lower() or "-2147418111" in str(exc):
                time.sleep(delay)
                continue
            raise
    raise last  # pragma: no cover


class ComBackend(CadBackend):  # pragma: no cover - requiere AutoCAD
    name = "autocad"

    def __init__(self, visible: bool = True) -> None:
        if win32com is None:
            raise RuntimeError("pywin32 no está instalado o no estás en Windows")
        pythoncom.CoInitialize()
        self.app = None
        for progid in PROGIDS:
            try:
                self.app = win32com.client.GetActiveObject(progid)
                break
            except Exception:
                continue
        if self.app is None:
            self.app = win32com.client.Dispatch(PROGIDS[0])
        self.app.Visible = visible
        if self.app.Documents.Count == 0:
            self.app.Documents.Add()

    # --- helpers ---------------------------------------------------------
    @property
    def doc(self):
        pythoncom.CoInitialize()
        return self.app.ActiveDocument

    @property
    def msp(self):
        return self.doc.ModelSpace

    @staticmethod
    def _pt(p: Point):
        return win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, list(to3d(p)))

    @staticmethod
    def _darr(values):
        return win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [float(v) for v in values])

    def _ensure_layer(self, name: str):
        try:
            return self.doc.Layers.Item(name)
        except Exception:
            return self.doc.Layers.Add(name)

    def _finish(self, obj, layer: str | None) -> str:
        if layer:
            self._ensure_layer(layer)
            obj.Layer = layer
        obj.Update()
        return obj.Handle

    def _entity(self, handle: str):
        try:
            return self.doc.HandleToObject(handle.upper())
        except Exception as exc:
            raise KeyError(f"No existe ninguna entidad con handle {handle}") from exc

    def _describe(self, o) -> dict[str, Any]:
        name = o.ObjectName  # p.ej. AcDbLine
        d: dict[str, Any] = {"handle": o.Handle, "type": name, "layer": o.Layer}
        try:
            c = o.Color
            d["color"] = "BYLAYER" if c == 256 else c
        except Exception:
            pass
        try:
            if name == "AcDbLine":
                d["start"] = list(o.StartPoint)
                d["end"] = list(o.EndPoint)
                d["length"] = o.Length
            elif name == "AcDbCircle":
                d["center"] = list(o.Center)
                d["radius"] = o.Radius
            elif name == "AcDbArc":
                d["center"] = list(o.Center)
                d["radius"] = o.Radius
                d["start_angle"] = math.degrees(o.StartAngle)
                d["end_angle"] = math.degrees(o.EndAngle)
            elif name == "AcDbPolyline":
                c = list(o.Coordinates)
                d["points"] = [c[i : i + 2] for i in range(0, len(c), 2)]
                d["closed"] = bool(o.Closed)
            elif name in ("AcDbText", "AcDbMText"):
                d["text"] = o.TextString
                d["insert"] = list(o.InsertionPoint)
                d["height"] = o.Height
            elif name == "AcDbBlockReference":
                d["block"] = o.EffectiveName
                d["insert"] = list(o.InsertionPoint)
                d["rotation"] = math.degrees(o.Rotation)
            elif "Dimension" in name:
                d["measurement"] = o.Measurement
            elif name == "AcDbHatch":
                d["pattern"] = o.PatternName
        except Exception:
            pass
        return d

    # --- documento -------------------------------------------------------
    def new_drawing(self, path: str | None = None) -> dict[str, Any]:
        doc = _retry(lambda: self.app.Documents.Add())
        doc.Activate()
        if path:
            doc.SaveAs(os.path.abspath(path))
        return self.info()

    def open_drawing(self, path: str) -> dict[str, Any]:
        doc = _retry(lambda: self.app.Documents.Open(os.path.abspath(path)))
        doc.Activate()
        return self.info()

    def save(self, path: str | None = None) -> dict[str, Any]:
        doc = self.doc
        if path:
            _retry(lambda: doc.SaveAs(os.path.abspath(path)))
        else:
            _retry(lambda: doc.Save())
        return {"saved": doc.FullName}

    def info(self) -> dict[str, Any]:
        doc = self.doc
        ext = None
        try:
            ext = {"min": list(doc.GetVariable("EXTMIN")), "max": list(doc.GetVariable("EXTMAX"))}
        except Exception:
            pass
        return {
            "backend": self.name,
            "autocad_version": self.app.Version,
            "file": doc.FullName or doc.Name,
            "current_layer": doc.ActiveLayer.Name,
            "entity_count": doc.ModelSpace.Count,
            "layer_count": doc.Layers.Count,
            "units_insunits": doc.GetVariable("INSUNITS"),
            "extents": ext,
            "open_documents": [d.Name for d in self.app.Documents],
        }

    # --- capas -----------------------------------------------------------
    def create_layer(self, name: str, color: int = 7, linetype: str | None = None) -> dict[str, Any]:
        existed = True
        try:
            layer = self.doc.Layers.Item(name)
        except Exception:
            layer = self.doc.Layers.Add(name)
            existed = False
        layer.Color = color
        if linetype:
            try:
                self.doc.Linetypes.Item(linetype)
            except Exception:
                self.doc.Linetypes.Load(linetype, "acad.lin")
            layer.Linetype = linetype
        return {"layer": name, "created": not existed}

    def list_layers(self) -> list[dict[str, Any]]:
        return [
            {
                "name": l.Name,
                "color": l.Color,
                "linetype": l.Linetype,
                "on": bool(l.LayerOn),
                "frozen": bool(l.Freeze),
                "locked": bool(l.Lock),
            }
            for l in self.doc.Layers
        ]

    def set_current_layer(self, name: str) -> dict[str, Any]:
        self.doc.ActiveLayer = self.doc.Layers.Item(name)
        return {"current_layer": name}

    # --- geometría -------------------------------------------------------
    def add_line(self, start, end, layer=None) -> str:
        return self._finish(_retry(lambda: self.msp.AddLine(self._pt(start), self._pt(end))), layer)

    def add_circle(self, center, radius, layer=None) -> str:
        return self._finish(_retry(lambda: self.msp.AddCircle(self._pt(center), radius)), layer)

    def add_arc(self, center, radius, start_angle, end_angle, layer=None) -> str:
        obj = _retry(
            lambda: self.msp.AddArc(self._pt(center), radius, math.radians(start_angle), math.radians(end_angle))
        )
        return self._finish(obj, layer)

    def add_polyline(self, points, closed=False, layer=None) -> str:
        flat = [c for p in points for c in (p[0], p[1])]
        obj = _retry(lambda: self.msp.AddLightWeightPolyline(self._darr(flat)))
        obj.Closed = closed
        return self._finish(obj, layer)

    def add_text(self, text, insert, height=2.5, rotation=0.0, layer=None) -> str:
        obj = _retry(lambda: self.msp.AddText(text, self._pt(insert), height))
        obj.Rotation = math.radians(rotation)
        return self._finish(obj, layer)

    def add_mtext(self, text, insert, width=0.0, height=2.5, layer=None) -> str:
        obj = _retry(lambda: self.msp.AddMText(self._pt(insert), width, text))
        obj.Height = height
        return self._finish(obj, layer)

    def add_aligned_dimension(self, p1, p2, offset=5.0, layer=None) -> str:
        x1, y1, _ = to3d(p1)
        x2, y2, _ = to3d(p2)
        length = math.hypot(x2 - x1, y2 - y1) or 1.0
        nx, ny = -(y2 - y1) / length, (x2 - x1) / length
        text_pos = ((x1 + x2) / 2 + nx * offset, (y1 + y2) / 2 + ny * offset)
        obj = _retry(lambda: self.msp.AddDimAligned(self._pt(p1), self._pt(p2), self._pt(text_pos)))
        return self._finish(obj, layer)

    def add_hatch(self, boundary, pattern="SOLID", scale=1.0, layer=None) -> str:
        pl = self.msp.AddLightWeightPolyline(self._darr([c for p in boundary for c in (p[0], p[1])]))
        pl.Closed = True
        hatch = _retry(lambda: self.msp.AddHatch(0 if pattern.upper() == "SOLID" else 1, pattern.upper(), True))
        loop = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, [pl])
        hatch.AppendOuterLoop(loop)
        if pattern.upper() != "SOLID":
            hatch.PatternScale = scale
        hatch.Evaluate()
        pl.Delete()  # el sombreado queda no asociativo
        return self._finish(hatch, layer)

    def insert_block(self, name, insert, scale=1.0, rotation=0.0, layer=None) -> str:
        obj = _retry(lambda: self.msp.InsertBlock(self._pt(insert), name, scale, scale, scale, math.radians(rotation)))
        return self._finish(obj, layer)

    def list_blocks(self) -> list[str]:
        return [b.Name for b in self.doc.Blocks if not b.Name.startswith("*") and not b.IsLayout]

    # --- consulta / edición ---------------------------------------------
    def list_entities(self, layer=None, entity_type=None, limit=200) -> list[dict[str, Any]]:
        out = []
        wanted = entity_type.lower() if entity_type else None
        for o in self.msp:
            if layer and o.Layer != layer:
                continue
            if wanted and wanted not in o.ObjectName.lower():
                continue
            out.append(self._describe(o))
            if len(out) >= limit:
                break
        return out

    def get_entity(self, handle) -> dict[str, Any]:
        return self._describe(self._entity(handle))

    def delete_entity(self, handle) -> None:
        self._entity(handle).Delete()

    def move_entity(self, handle, dx, dy, dz=0.0) -> None:
        self._entity(handle).Move(self._pt((0, 0, 0)), self._pt((dx, dy, dz)))

    def copy_entity(self, handle, dx, dy, dz=0.0) -> str:
        new = self._entity(handle).Copy()
        new.Move(self._pt((0, 0, 0)), self._pt((dx, dy, dz)))
        return new.Handle

    def rotate_entity(self, handle, base, angle) -> None:
        self._entity(handle).Rotate(self._pt(base), math.radians(angle))

    def scale_entity(self, handle, base, factor) -> None:
        self._entity(handle).ScaleEntity(self._pt(base), factor)

    def set_entity_properties(self, handle, layer=None, color=None) -> None:
        o = self._entity(handle)
        if layer:
            self._ensure_layer(layer)
            o.Layer = layer
        if color is not None:
            o.Color = color
        o.Update()

    # --- específico de AutoCAD ------------------------------------------
    def zoom_extents(self) -> None:
        _retry(lambda: self.app.ZoomExtents())

    def send_command(self, command: str) -> None:
        if not command.endswith((" ", "\n", "\r")):
            command += "\n"
        _retry(lambda: self.doc.SendCommand(command))
