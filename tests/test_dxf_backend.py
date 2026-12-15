import ezdxf
import pytest

from autocad_mcp.backends.dxf_backend import DxfBackend


@pytest.fixture
def b(tmp_path):
    return DxfBackend(str(tmp_path / "plano.dxf"))


def test_draw_and_save_roundtrip(b, tmp_path):
    b.create_layer("MUROS", color=1)
    b.create_layer("EJES", color=4, linetype="CENTER")
    h_line = b.add_line([0, 0], [10, 0], "EJES")
    h_rect = b.add_polyline([[0, 0], [5, 0], [5, 3], [0, 3]], True, "MUROS")
    b.add_circle([2, 2], 1.5, None)
    b.add_arc([0, 0], 4, 0, 90, None)
    b.add_text("LIVING", [1, 1], 0.3, 0, "TEXTOS")
    b.add_mtext("Linea 1\\PLinea 2", [0, 5], 4, 0.2, None)
    b.add_aligned_dimension([0, 0], [5, 0], -1, "COTAS")
    b.add_hatch([[0, 0], [5, 0], [5, 3], [0, 3]], "ANSI31", 0.05, "SOMBREADOS")

    assert b.get_entity(h_line)["length"] == 10
    assert b.get_entity(h_rect)["closed"] is True

    out = b.save()
    doc = ezdxf.readfile(out["saved"])
    types = sorted(e.dxftype() for e in doc.modelspace())
    assert types == sorted(["LINE", "LWPOLYLINE", "CIRCLE", "ARC", "TEXT", "MTEXT", "DIMENSION", "HATCH"])
    assert {"MUROS", "EJES", "TEXTOS", "COTAS", "SOMBREADOS"} <= {l.dxf.name for l in doc.layers}


def test_transformations(b):
    h = b.add_line([0, 0], [1, 0], None)
    b.move_entity(h, 2, 3)
    assert b.get_entity(h)["start"][:2] == [2, 3]

    b.rotate_entity(h, [2, 3], 90)
    e = b.get_entity(h)
    assert e["end"][0] == pytest.approx(2)
    assert e["end"][1] == pytest.approx(4)

    b.scale_entity(h, [2, 3], 2)
    assert b.get_entity(h)["length"] == pytest.approx(2)

    c = b.copy_entity(h, 10, 0)
    assert c != h
    assert b.get_entity(c)["start"][0] == pytest.approx(12)

    b.set_entity_properties(c, "NUEVA", 3)
    assert b.get_entity(c)["layer"] == "NUEVA"
    assert b.get_entity(c)["color"] == 3

    b.delete_entity(c)
    with pytest.raises(KeyError):
        b.get_entity(c)


def test_layers_and_filters(b):
    b.create_layer("A", 2)
    b.set_current_layer("A")
    b.add_circle([0, 0], 1, None)
    b.add_line([0, 0], [1, 1], "B")
    assert b.info()["current_layer"] == "A"
    assert len(b.list_entities("A", None, 100)) == 1
    assert len(b.list_entities(None, "line", 100)) == 1
    with pytest.raises(KeyError):
        b.set_current_layer("NO_EXISTE")


def test_open_existing(tmp_path):
    path = tmp_path / "existente.dxf"
    doc = ezdxf.new()
    doc.modelspace().add_line((0, 0), (3, 4))
    doc.saveas(path)
    b = DxfBackend(str(path))
    assert b.info()["entity_count"] == 1
    assert b.list_entities(None, None, 10)[0]["length"] == 5


def test_render_preview(b, tmp_path):
    pytest.importorskip("matplotlib")
    b.add_circle([0, 0], 5, None)
    png = b.render_png(str(tmp_path / "p.png"), dpi=50)
    assert open(png, "rb").read(4) == b"\x89PNG"
