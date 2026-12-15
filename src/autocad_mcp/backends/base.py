"""Interfaz común para los backends de dibujo.

Todas las coordenadas son (x, y) o (x, y, z). Los ángulos se expresan en
grados. Las entidades se identifican por su *handle* (string hexadecimal),
que es el mismo identificador que usa AutoCAD y el formato DXF.
"""

from __future__ import annotations

from abc import ABC, abstractmethod
from typing import Any, Sequence

Point = Sequence[float]


def to3d(p: Point) -> tuple[float, float, float]:
    if len(p) == 2:
        return (float(p[0]), float(p[1]), 0.0)
    if len(p) == 3:
        return (float(p[0]), float(p[1]), float(p[2]))
    raise ValueError(f"Punto inválido {p!r}: se esperaban 2 o 3 coordenadas")


class CadBackend(ABC):
    name: str = "base"

    # --- documento -------------------------------------------------------
    @abstractmethod
    def new_drawing(self, path: str | None = None) -> dict[str, Any]: ...

    @abstractmethod
    def open_drawing(self, path: str) -> dict[str, Any]: ...

    @abstractmethod
    def save(self, path: str | None = None) -> dict[str, Any]: ...

    @abstractmethod
    def info(self) -> dict[str, Any]: ...

    # --- capas -----------------------------------------------------------
    @abstractmethod
    def create_layer(self, name: str, color: int = 7, linetype: str | None = None) -> dict[str, Any]: ...

    @abstractmethod
    def list_layers(self) -> list[dict[str, Any]]: ...

    @abstractmethod
    def set_current_layer(self, name: str) -> dict[str, Any]: ...

    # --- geometría -------------------------------------------------------
    @abstractmethod
    def add_line(self, start: Point, end: Point, layer: str | None) -> str: ...

    @abstractmethod
    def add_circle(self, center: Point, radius: float, layer: str | None) -> str: ...

    @abstractmethod
    def add_arc(self, center: Point, radius: float, start_angle: float, end_angle: float, layer: str | None) -> str: ...

    @abstractmethod
    def add_polyline(self, points: list[Point], closed: bool, layer: str | None) -> str: ...

    @abstractmethod
    def add_text(self, text: str, insert: Point, height: float, rotation: float, layer: str | None) -> str: ...

    @abstractmethod
    def add_mtext(self, text: str, insert: Point, width: float, height: float, layer: str | None) -> str: ...

    @abstractmethod
    def add_aligned_dimension(self, p1: Point, p2: Point, offset: float, layer: str | None) -> str: ...

    @abstractmethod
    def add_hatch(self, boundary: list[Point], pattern: str, scale: float, layer: str | None) -> str: ...

    @abstractmethod
    def insert_block(self, name: str, insert: Point, scale: float, rotation: float, layer: str | None) -> str: ...

    @abstractmethod
    def list_blocks(self) -> list[str]: ...

    # --- consulta / edición ---------------------------------------------
    @abstractmethod
    def list_entities(self, layer: str | None, entity_type: str | None, limit: int) -> list[dict[str, Any]]: ...

    @abstractmethod
    def get_entity(self, handle: str) -> dict[str, Any]: ...

    @abstractmethod
    def delete_entity(self, handle: str) -> None: ...

    @abstractmethod
    def move_entity(self, handle: str, dx: float, dy: float, dz: float) -> None: ...

    @abstractmethod
    def copy_entity(self, handle: str, dx: float, dy: float, dz: float) -> str: ...

    @abstractmethod
    def rotate_entity(self, handle: str, base: Point, angle: float) -> None: ...

    @abstractmethod
    def scale_entity(self, handle: str, base: Point, factor: float) -> None: ...

    @abstractmethod
    def set_entity_properties(self, handle: str, layer: str | None, color: int | None) -> None: ...

    # --- específico de AutoCAD (opcional) -------------------------------
    def zoom_extents(self) -> None:  # pragma: no cover - no-op por defecto
        return None

    def send_command(self, command: str) -> None:
        raise NotImplementedError(
            "send_command sólo está disponible con el backend 'autocad' (AutoCAD abierto en Windows)."
        )
