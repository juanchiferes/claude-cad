"""Servidor MCP que expone herramientas de dibujo para AutoCAD.

Ejecutar con ``autocad-mcp`` (o ``python -m autocad_mcp``). Usa transporte
stdio, que es el que esperan Claude Desktop y Claude Code.
"""

from __future__ import annotations

import os
from typing import Any, Optional

try:  # mcp >= 2.0
    from mcp.server.mcpserver import MCPServer as _Server
except ImportError:  # mcp 1.x
    from mcp.server.fastmcp import FastMCP as _Server

from .backends import CadBackend, create_backend

INSTRUCTIONS = """\
Herramientas para dibujar y editar planos de AutoCAD.
- Unidades: las del dibujo (por defecto se asumen metros o milímetros según la plantilla; preguntá si no está claro).
- Ángulos en grados, antihorario desde el eje X.
- Cada entidad creada devuelve su `handle`; usalo para mover, copiar, rotar, escalar o borrar.
- Organizá el dibujo en capas (create_layer) y usá `layer` al crear entidades.
- Llamá a drawing_info para conocer el estado y a save_drawing al terminar.
"""

mcp = _Server("autocad", instructions=INSTRUCTIONS)

_backend: CadBackend | None = None


def backend() -> CadBackend:
    global _backend
    if _backend is None:
        _backend = create_backend()
    return _backend


def set_backend(b: CadBackend) -> None:
    """Permite inyectar un backend (usado en tests)."""
    global _backend
    _backend = b


# ---------------------------------------------------------------- documento
@mcp.tool()
def drawing_info() -> dict[str, Any]:
    """Estado del dibujo activo: backend, archivo, capa actual, cantidad de entidades y extensión."""
    return backend().info()


@mcp.tool()
def new_drawing(path: Optional[str] = None) -> dict[str, Any]:
    """Crea un dibujo nuevo y vacío. `path` opcional: dónde se guardará (.dxf o .dwg según backend)."""
    return backend().new_drawing(path)


@mcp.tool()
def open_drawing(path: str) -> dict[str, Any]:
    """Abre un dibujo existente (.dwg con AutoCAD, .dxf con ambos backends)."""
    return backend().open_drawing(path)


@mcp.tool()
def save_drawing(path: Optional[str] = None) -> dict[str, Any]:
    """Guarda el dibujo. Sin `path` guarda sobre el archivo actual; con `path` hace 'Guardar como'."""
    return backend().save(path)


# -------------------------------------------------------------------- capas
@mcp.tool()
def create_layer(name: str, color: int = 7, linetype: Optional[str] = None) -> dict[str, Any]:
    """Crea (o actualiza) una capa. `color` es índice ACI (1 rojo, 2 amarillo, 3 verde, 4 cian, 5 azul, 6 magenta, 7 blanco/negro, 8 gris). `linetype` p.ej. 'DASHED', 'CENTER', 'HIDDEN'."""
    return backend().create_layer(name, color, linetype)


@mcp.tool()
def list_layers() -> list[dict[str, Any]]:
    """Lista las capas con color, tipo de línea y estado (on/frozen/locked)."""
    return backend().list_layers()


@mcp.tool()
def set_current_layer(name: str) -> dict[str, Any]:
    """Define la capa actual, donde se crean las entidades sin `layer` explícito."""
    return backend().set_current_layer(name)


# ---------------------------------------------------------------- geometría
@mcp.tool()
def draw_line(start: list[float], end: list[float], layer: Optional[str] = None) -> dict[str, str]:
    """Dibuja una línea entre `start` y `end` ([x, y] o [x, y, z])."""
    return {"handle": backend().add_line(start, end, layer)}


@mcp.tool()
def draw_circle(center: list[float], radius: float, layer: Optional[str] = None) -> dict[str, str]:
    """Dibuja un círculo."""
    return {"handle": backend().add_circle(center, radius, layer)}


@mcp.tool()
def draw_arc(
    center: list[float], radius: float, start_angle: float, end_angle: float, layer: Optional[str] = None
) -> dict[str, str]:
    """Dibuja un arco antihorario desde `start_angle` hasta `end_angle` (grados)."""
    return {"handle": backend().add_arc(center, radius, start_angle, end_angle, layer)}


@mcp.tool()
def draw_polyline(points: list[list[float]], closed: bool = False, layer: Optional[str] = None) -> dict[str, str]:
    """Dibuja una polilínea 2D por los puntos dados ([[x, y], ...]). `closed` la cierra."""
    if len(points) < 2:
        raise ValueError("Se necesitan al menos 2 puntos")
    return {"handle": backend().add_polyline(points, closed, layer)}


@mcp.tool()
def draw_rectangle(corner1: list[float], corner2: list[float], layer: Optional[str] = None) -> dict[str, str]:
    """Dibuja un rectángulo (polilínea cerrada) a partir de dos esquinas opuestas."""
    x1, y1, x2, y2 = corner1[0], corner1[1], corner2[0], corner2[1]
    pts = [[x1, y1], [x2, y1], [x2, y2], [x1, y2]]
    return {"handle": backend().add_polyline(pts, True, layer)}


@mcp.tool()
def add_text(
    text: str, insert: list[float], height: float = 2.5, rotation: float = 0.0, layer: Optional[str] = None
) -> dict[str, str]:
    """Agrega texto de una línea en `insert` con altura y rotación (grados)."""
    return {"handle": backend().add_text(text, insert, height, rotation, layer)}


@mcp.tool()
def add_mtext(
    text: str, insert: list[float], width: float = 0.0, height: float = 2.5, layer: Optional[str] = None
) -> dict[str, str]:
    """Agrega texto multilínea (MTEXT). Usá '\\P' para saltos de párrafo. `insert` es la esquina superior izquierda."""
    return {"handle": backend().add_mtext(text, insert, width, height, layer)}


@mcp.tool()
def add_dimension(
    p1: list[float], p2: list[float], offset: float = 5.0, layer: Optional[str] = None
) -> dict[str, str]:
    """Acota (cota alineada) la distancia entre `p1` y `p2`. `offset` separa la línea de cota (positivo = a la izquierda de p1→p2)."""
    return {"handle": backend().add_aligned_dimension(p1, p2, offset, layer)}


@mcp.tool()
def add_hatch(
    boundary: list[list[float]], pattern: str = "SOLID", scale: float = 1.0, layer: Optional[str] = None
) -> dict[str, str]:
    """Sombrea el área encerrada por `boundary` ([[x, y], ...]). Patrones: SOLID, ANSI31, ANSI37, AR-CONC, AR-SAND, etc."""
    if len(boundary) < 3:
        raise ValueError("El contorno necesita al menos 3 puntos")
    return {"handle": backend().add_hatch(boundary, pattern, scale, layer)}


@mcp.tool()
def insert_block(
    name: str, insert: list[float], scale: float = 1.0, rotation: float = 0.0, layer: Optional[str] = None
) -> dict[str, str]:
    """Inserta una referencia a un bloque ya definido en el dibujo (ver list_blocks)."""
    return {"handle": backend().insert_block(name, insert, scale, rotation, layer)}


@mcp.tool()
def list_blocks() -> list[str]:
    """Lista las definiciones de bloque disponibles en el dibujo."""
    return backend().list_blocks()


# --------------------------------------------------------- consulta/edición
@mcp.tool()
def list_entities(
    layer: Optional[str] = None, entity_type: Optional[str] = None, limit: int = 200
) -> list[dict[str, Any]]:
    """Lista entidades del espacio modelo con su geometría. Filtros opcionales por capa y tipo (LINE, CIRCLE, LWPOLYLINE, TEXT...)."""
    return backend().list_entities(layer, entity_type, limit)


@mcp.tool()
def get_entity(handle: str) -> dict[str, Any]:
    """Devuelve las propiedades de una entidad por su handle."""
    return backend().get_entity(handle)


@mcp.tool()
def delete_entity(handle: str) -> dict[str, str]:
    """Borra una entidad."""
    backend().delete_entity(handle)
    return {"deleted": handle}


@mcp.tool()
def move_entity(handle: str, dx: float, dy: float, dz: float = 0.0) -> dict[str, str]:
    """Desplaza una entidad (dx, dy, dz)."""
    backend().move_entity(handle, dx, dy, dz)
    return {"moved": handle}


@mcp.tool()
def copy_entity(handle: str, dx: float, dy: float, dz: float = 0.0) -> dict[str, str]:
    """Copia una entidad desplazada (dx, dy, dz) y devuelve el handle de la copia."""
    return {"handle": backend().copy_entity(handle, dx, dy, dz)}


@mcp.tool()
def rotate_entity(handle: str, base: list[float], angle: float) -> dict[str, str]:
    """Rota una entidad `angle` grados alrededor del punto `base`."""
    backend().rotate_entity(handle, base, angle)
    return {"rotated": handle}


@mcp.tool()
def scale_entity(handle: str, base: list[float], factor: float) -> dict[str, str]:
    """Escala una entidad desde el punto `base`."""
    if factor <= 0:
        raise ValueError("El factor de escala debe ser positivo")
    backend().scale_entity(handle, base, factor)
    return {"scaled": handle}


@mcp.tool()
def set_entity_properties(handle: str, layer: Optional[str] = None, color: Optional[int] = None) -> dict[str, str]:
    """Cambia capa y/o color (ACI; 256 = PorCapa) de una entidad."""
    backend().set_entity_properties(handle, layer, color)
    return {"updated": handle}


# ------------------------------------------------------ específicos AutoCAD
@mcp.tool()
def zoom_extents() -> dict[str, str]:
    """Hace zoom extensión en AutoCAD (sin efecto en el backend DXF)."""
    backend().zoom_extents()
    return {"ok": "zoom extents"}


@mcp.tool()
def send_command(command: str) -> dict[str, str]:
    """Envía un comando crudo a la línea de comandos de AutoCAD (p.ej. '_REGEN', '_PURGE _A * _N'). Sólo backend 'autocad'. El comando corre de forma asíncrona: no devuelve resultado."""
    backend().send_command(command)
    return {"sent": command}


@mcp.tool()
def render_preview(path: Optional[str] = None, dpi: int = 150) -> dict[str, str]:
    """Genera una imagen PNG del dibujo para revisarlo (backend DXF, requiere matplotlib)."""
    b = backend()
    if not hasattr(b, "render_png"):
        raise NotImplementedError("render_preview sólo está disponible con el backend DXF")
    target = path or os.path.splitext(getattr(b, "path", None) or "preview.dxf")[0] + ".png"
    return {"image": b.render_png(target, dpi)}


def main() -> None:
    mcp.run()


if __name__ == "__main__":
    main()
