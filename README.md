# claude-cad

Vinculando Claude con AutoCAD: un **servidor MCP** que le da a Claude herramientas para dibujar y editar planos.

Tiene dos modos (backends):

| Backend | Requiere | Qué hace |
|---|---|---|
| `autocad` | Windows + AutoCAD completo (**no LT**: LT no expone la API ActiveX) + `pywin32` | Controla en vivo el AutoCAD abierto vía COM: ves cómo se dibuja en pantalla. Abre y guarda `.dwg`. |
| `dxf` | Nada (Windows, Mac o Linux) | Genera y edita archivos `.dxf` con [ezdxf], que después abrís en AutoCAD. |

Con `auto` (por defecto) usa AutoCAD si está abierto/instalado y, si no, cae al modo DXF.

## Herramientas

- **Documento:** `drawing_info`, `new_drawing`, `open_drawing`, `save_drawing`
- **Capas:** `create_layer`, `list_layers`, `set_current_layer`
- **Dibujo:** `draw_line`, `draw_circle`, `draw_arc`, `draw_polyline`, `draw_rectangle`, `add_text`, `add_mtext`, `add_dimension`, `add_hatch`, `insert_block`, `list_blocks`
- **Consulta / edición:** `list_entities`, `get_entity`, `delete_entity`, `move_entity`, `copy_entity`, `rotate_entity`, `scale_entity`, `set_entity_properties`
- **Sólo AutoCAD:** `zoom_extents`, `send_command` (cualquier comando de la línea de comandos)
- **Sólo DXF:** `render_preview` (PNG del plano para que Claude lo revise; requiere `matplotlib`)

Convenciones: coordenadas `[x, y]` o `[x, y, z]` en unidades del dibujo, ángulos en grados, colores en índice ACI. Cada entidad creada devuelve su `handle`, que se usa para editarla.

## Instalación (Windows + AutoCAD)

1. Instalá [Python 3.10+](https://www.python.org/downloads/) (marcá *Add python.exe to PATH*).
2. Cloná el repo e instalalo:

   ```bash
   git clone https://github.com/juanchiferes/claude-cad.git
   ```

   ```bash
   cd claude-cad
   ```

   ```bash
   pip install -e ".[preview]"
   ```

3. Abrí AutoCAD.

### Claude Desktop

Editá `%APPDATA%\Claude\claude_desktop_config.json` (Configuración → Desarrollador → Editar configuración):

```json
{
  "mcpServers": {
    "autocad": {
      "command": "autocad-mcp",
      "env": { "AUTOCAD_MCP_BACKEND": "auto" }
    }
  }
}
```

Si `autocad-mcp` no está en el PATH, usá `"command": "python", "args": ["-m", "autocad_mcp"]`. Reiniciá Claude Desktop y vas a ver el servidor "autocad" en el menú de herramientas.

### Claude Code

```bash
claude mcp add autocad -- autocad-mcp
```

## Modo DXF (Mac / Linux / sin AutoCAD)

```json
{
  "mcpServers": {
    "autocad": {
      "command": "autocad-mcp",
      "env": {
        "AUTOCAD_MCP_BACKEND": "dxf",
        "AUTOCAD_MCP_DXF_PATH": "C:/proyectos/plano.dxf"
      }
    }
  }
}
```

Si `AUTOCAD_MCP_DXF_PATH` existe se abre; si no, se crea al llamar `save_drawing`.

## Ejemplo de pedido

> Creá las capas MUROS (rojo), COTAS (verde) y TEXTOS. Dibujá una planta de 8 × 6 m con muros de 20 cm, un tabique al medio con una puerta de 90 cm, acotá el perímetro y rotulá LIVING y DORMITORIO. Guardalo.

## Desarrollo

```bash
pip install -e ".[dev]"
```

```bash
pytest
```

Los tests usan el backend DXF y levantan el servidor real por stdio. El backend COM sólo puede probarse en Windows con AutoCAD.

## Variables de entorno

| Variable | Valores | Default |
|---|---|---|
| `AUTOCAD_MCP_BACKEND` | `auto`, `autocad`, `dxf` | `auto` |
| `AUTOCAD_MCP_DXF_PATH` | ruta a un `.dxf` | — |

[ezdxf]: https://ezdxf.mozman.de/
