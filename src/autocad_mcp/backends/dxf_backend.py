"""Backend headless basado en ezdxf: genera/edita archivos DXF sin AutoCAD.

Funciona en cualquier sistema operativo. El resultado se abre luego en
AutoCAD (o cualquier visor DXF).
"""

from __future__ import annotations

import math
import os
from typing import Any

import ezdxf
from ezdxf.math import Matrix44

from .base import CadBackend, Point, to3d


def _point_list(v: Any) -> list[float]:
    return [round(float(c), 6) for c in v]


class DxfBackend(CadBackend):
    name = "dxf"

    def __init__(self, path: str | None = None) -> None:
        self.path: str | None = None
        self.doc = ezdxf.new("R2018", setup=True)
        self.msp = self.doc.modelspace()
        if path and os.path.exists(path):
            self.open_drawing(path)
        elif path:
            self.path = os.path.abspath(path)

    # --- helpers ---------------------------------------------------------
    def _attribs(self, layer: str | None) -> dict[str, Any]:
        if layer:
            if layer not in self.doc.layers:
                self.doc.layers.add(layer)
            return {"layer": layer}
        current = self.doc.header.get("$CLAYER", "0")
        return {"layer": current}

    def _entity(self, handle: str):
        e = self.doc.entitydb.get(handle.upper())
        if e is None or not e.is_alive:
            raise KeyError(f"No existe ninguna entidad con handle {handle}")
        return e

    def _describe(self, e) -> dict[str, Any]:
        t = e.dxftype()
        d: dict[str, Any] = {"handle": e.dxf.handle, "type": t, "layer": e.dxf.get("layer", "0")}
        color = e.dxf.get("color", 256)
        d["color"] = "BYLAYER" if color == 256 else color
        if t == "LINE":
            d["start"] = _point_list(e.dxf.start)
            d["end"] = _point_list(e.dxf.end)
            d["length"] = round(e.dxf.start.distance(e.dxf.end), 6)
        elif t == "CIRCLE":
            d["center"] = _point_list(e.dxf.center)
            d["radius"] = e.dxf.radius
        elif t == "ARC":
            d["center"] = _point_list(e.dxf.center)
            d["radius"] = e.dxf.radius
            d["start_angle"] = e.dxf.start_angle
            d["end_angle"] = e.dxf.end_angle
        elif t == "LWPOLYLINE":
            d["points"] = [[round(p[0], 6), round(p[1], 6)] for p in e.get_points("xy")]
            d["closed"] = bool(e.closed)
        elif t in ("TEXT", "MTEXT"):
            d["text"] = e.dxf.text if t == "TEXT" else e.text
            d["insert"] = _point_list(e.dxf.insert)
            d["height"] = e.dxf.get("height" if t == "TEXT" else "char_height", None)
        elif t == "INSERT":
            d["block"] = e.dxf.name
            d["insert"] = _point_list(e.dxf.insert)
            d["rotation"] = e.dxf.get("rotation", 0.0)
        elif t == "DIMENSION":
            d["measurement"] = round(e.get_measurement(), 6) if hasattr(e, "get_measurement") else None
        elif t == "HATCH":
            d["pattern"] = e.dxf.pattern_name
        return d

    # --- documento -------------------------------------------------------
    def new_drawing(self, path: str | None = None) -> dict[str, Any]:
        self.doc = ezdxf.new("R2018", setup=True)
        self.msp = self.doc.modelspace()
        self.path = os.path.abspath(path) if path else None
        return self.info()

    def open_drawing(self, path: str) -> dict[str, Any]:
        path = os.path.abspath(path)
        self.doc = ezdxf.readfile(path)
        self.msp = self.doc.modelspace()
        self.path = path
        return self.info()

    def save(self, path: str | None = None) -> dict[str, Any]:
        target = os.path.abspath(path) if path else self.path
        if not target:
            raise ValueError("Indicá una ruta: el dibujo todavía no tiene archivo asociado.")
        if not target.lower().endswith(".dxf"):
            raise ValueError("El backend DXF sólo puede guardar archivos .dxf")
        os.makedirs(os.path.dirname(target) or ".", exist_ok=True)
        self.doc.saveas(target)
        self.path = target
        return {"saved": target}

    def info(self) -> dict[str, Any]:
        from ezdxf import bbox

        ext = bbox.extents(self.msp, fast=True)
        return {
            "backend": self.name,
            "file": self.path,
            "dxf_version": self.doc.dxfversion,
            "units": self.doc.units,
            "current_layer": self.doc.header.get("$CLAYER", "0"),
            "entity_count": len(self.msp),
            "layer_count": len(self.doc.layers),
            "extents": (
                {"min": _point_list(ext.extmin), "max": _point_list(ext.extmax)} if ext.has_data else None
            ),
        }

    # --- capas -----------------------------------------------------------
    def create_layer(self, name: str, color: int = 7, linetype: str | None = None) -> dict[str, Any]:
        attribs: dict[str, Any] = {"color": color}
        if linetype:
            if linetype not in self.doc.linetypes:
                raise ValueError(f"Tipo de línea '{linetype}' no definido en el dibujo")
            attribs["linetype"] = linetype
        if name in self.doc.layers:
            layer = self.doc.layers.get(name)
            layer.color = color
            if linetype:
                layer.dxf.linetype = linetype
            return {"layer": name, "created": False}
        self.doc.layers.add(name, **attribs)
        return {"layer": name, "created": True}

    def list_layers(self) -> list[dict[str, Any]]:
        return [
            {
                "name": l.dxf.name,
                "color": l.color,
                "linetype": l.dxf.get("linetype", "Continuous"),
                "on": l.is_on(),
                "frozen": l.is_frozen(),
                "locked": l.is_locked(),
            }
            for l in self.doc.layers
        ]

    def set_current_layer(self, name: str) -> dict[str, Any]:
        if name not in self.doc.layers:
            raise KeyError(f"La capa '{name}' no existe")
        self.doc.header["$CLAYER"] = name
        return {"current_layer": name}

    # --- geometría -------------------------------------------------------
    def add_line(self, start, end, layer=None) -> str:
        return self.msp.add_line(to3d(start), to3d(end), dxfattribs=self._attribs(layer)).dxf.handle

    def add_circle(self, center, radius, layer=None) -> str:
        return self.msp.add_circle(to3d(center), radius, dxfattribs=self._attribs(layer)).dxf.handle

    def add_arc(self, center, radius, start_angle, end_angle, layer=None) -> str:
        return self.msp.add_arc(
            to3d(center), radius, start_angle, end_angle, dxfattribs=self._attribs(layer)
        ).dxf.handle

    def add_polyline(self, points, closed=False, layer=None) -> str:
        pts = [(float(p[0]), float(p[1])) for p in points]
        return self.msp.add_lwpolyline(pts, close=closed, dxfattribs=self._attribs(layer)).dxf.handle

    def add_text(self, text, insert, height=2.5, rotation=0.0, layer=None) -> str:
        attribs = self._attribs(layer) | {"height": height, "rotation": rotation}
        t = self.msp.add_text(text, dxfattribs=attribs)
        t.set_placement(to3d(insert))
        return t.dxf.handle

    def add_mtext(self, text, insert, width=0.0, height=2.5, layer=None) -> str:
        attribs = self._attribs(layer) | {"insert": to3d(insert), "char_height": height}
        if width:
            attribs["width"] = width
        return self.msp.add_mtext(text, dxfattribs=attribs).dxf.handle

    def add_aligned_dimension(self, p1, p2, offset=5.0, layer=None) -> str:
        dim = self.msp.add_aligned_dim(
            p1=to3d(p1),
            p2=to3d(p2),
            distance=offset,
            dxfattribs=self._attribs(layer),
            # mostrar la medida real en unidades del dibujo (el estilo EZDXF multiplica x100)
            override={"dimlfac": 1.0, "dimdec": 2},
        )
        dim.render()
        return dim.dimension.dxf.handle

    def add_hatch(self, boundary, pattern="SOLID", scale=1.0, layer=None) -> str:
        hatch = self.msp.add_hatch(dxfattribs=self._attribs(layer))
        if pattern.upper() != "SOLID":
            hatch.set_pattern_fill(pattern.upper(), scale=scale)
        hatch.paths.add_polyline_path([(float(p[0]), float(p[1])) for p in boundary], is_closed=True)
        return hatch.dxf.handle

    def insert_block(self, name, insert, scale=1.0, rotation=0.0, layer=None) -> str:
        if name not in self.doc.blocks:
            raise KeyError(f"El bloque '{name}' no está definido en el dibujo")
        attribs = self._attribs(layer) | {"xscale": scale, "yscale": scale, "zscale": scale, "rotation": rotation}
        return self.msp.add_blockref(name, to3d(insert), dxfattribs=attribs).dxf.handle

    def list_blocks(self) -> list[str]:
        return [b.name for b in self.doc.blocks if not b.name.startswith("*")]

    # --- consulta / edición ---------------------------------------------
    def list_entities(self, layer=None, entity_type=None, limit=200) -> list[dict[str, Any]]:
        out = []
        for e in self.msp:
            if layer and e.dxf.get("layer", "0") != layer:
                continue
            if entity_type and e.dxftype() != entity_type.upper():
                continue
            out.append(self._describe(e))
            if len(out) >= limit:
                break
        return out

    def get_entity(self, handle) -> dict[str, Any]:
        return self._describe(self._entity(handle))

    def delete_entity(self, handle) -> None:
        self.msp.delete_entity(self._entity(handle))

    def move_entity(self, handle, dx, dy, dz=0.0) -> None:
        self._entity(handle).translate(dx, dy, dz)

    def copy_entity(self, handle, dx, dy, dz=0.0) -> str:
        new = self._entity(handle).copy()
        self.msp.add_entity(new)
        new.translate(dx, dy, dz)
        return new.dxf.handle

    def rotate_entity(self, handle, base, angle) -> None:
        bx, by, bz = to3d(base)
        m = Matrix44.chain(
            Matrix44.translate(-bx, -by, -bz),
            Matrix44.z_rotate(math.radians(angle)),
            Matrix44.translate(bx, by, bz),
        )
        self._entity(handle).transform(m)

    def scale_entity(self, handle, base, factor) -> None:
        bx, by, bz = to3d(base)
        m = Matrix44.chain(
            Matrix44.translate(-bx, -by, -bz),
            Matrix44.scale(factor),
            Matrix44.translate(bx, by, bz),
        )
        self._entity(handle).transform(m)

    def set_entity_properties(self, handle, layer=None, color=None) -> None:
        e = self._entity(handle)
        if layer:
            if layer not in self.doc.layers:
                self.doc.layers.add(layer)
            e.dxf.layer = layer
        if color is not None:
            e.dxf.color = color

    # --- extra: vista previa --------------------------------------------
    def render_png(self, path: str, dpi: int = 150) -> str:
        try:
            import matplotlib

            matplotlib.use("Agg")
            import matplotlib.pyplot as plt
            from ezdxf.addons.drawing import Frontend, RenderContext
            from ezdxf.addons.drawing.matplotlib import MatplotlibBackend
        except ImportError as exc:  # pragma: no cover
            raise RuntimeError("Instalá matplotlib para generar vistas previas: pip install matplotlib") from exc

        fig = plt.figure()
        ax = fig.add_axes([0, 0, 1, 1])
        Frontend(RenderContext(self.doc), MatplotlibBackend(ax)).draw_layout(self.msp, finalize=True)
        path = os.path.abspath(path)
        fig.savefig(path, dpi=dpi)
        plt.close(fig)
        return path
