from __future__ import annotations

from io import BytesIO
from pathlib import Path
import html
import os
import re
import tempfile
from urllib.parse import quote

from openpyxl import load_workbook

from automatizar_cuadro import build_rows, detect_layout, find_header_sheet, write_output


MAX_UPLOAD_BYTES = 8 * 1024 * 1024


def safe_name(name: str) -> str:
    stem = Path(name).stem or "archivo"
    stem = re.sub(r"[^A-Za-z0-9._ -]+", "_", stem).strip(" ._") or "archivo"
    return stem[:80]


def render_page(message: str = "") -> bytes:
    alert = ""
    if message:
        alert = f'<div class="alert">{html.escape(message)}</div>'

    content = f"""<!doctype html>
<html lang="es">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Generador de cuadro Word</title>
  <style>
    :root {{
      --ink: #17212b;
      --muted: #5e6975;
      --line: #cbd5df;
      --panel: #ffffff;
      --bg: #f5f7f9;
      --accent: #0f766e;
      --accent-dark: #115e59;
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0;
      font-family: Arial, Helvetica, sans-serif;
      color: var(--ink);
      background: var(--bg);
    }}
    header {{
      padding: 24px 28px 15px;
      background: var(--panel);
      border-bottom: 1px solid var(--line);
    }}
    h1 {{
      margin: 0 0 7px;
      font-size: 23px;
      line-height: 1.2;
      letter-spacing: 0;
    }}
    .sub {{
      margin: 0;
      color: var(--muted);
      font-size: 14px;
    }}
    main {{
      max-width: 940px;
      padding: 28px;
    }}
    form {{
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 22px;
      display: grid;
      gap: 18px;
    }}
    label {{
      font-size: 13px;
      color: var(--muted);
      font-weight: 700;
    }}
    input[type=file] {{
      width: 100%;
      padding: 16px;
      border: 1px dashed #8aa0b5;
      border-radius: 6px;
      background: #fbfcfd;
      font-size: 14px;
    }}
    button {{
      width: fit-content;
      min-height: 38px;
      border-radius: 6px;
      border: 1px solid var(--accent-dark);
      background: var(--accent);
      color: #ffffff;
      padding: 9px 15px;
      font-size: 14px;
      font-weight: 700;
      cursor: pointer;
    }}
    .hint {{
      margin: 0;
      color: var(--muted);
      font-size: 13px;
    }}
    .alert {{
      margin-top: 18px;
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 14px 16px;
      font-size: 14px;
    }}
    table {{
      width: 100%;
      margin-top: 24px;
      border-collapse: collapse;
      background: var(--panel);
      border: 1px solid var(--line);
      font-size: 13px;
    }}
    th, td {{
      border: 1px solid var(--line);
      padding: 9px 10px;
      text-align: left;
      vertical-align: top;
    }}
    th {{
      background: #e9eef3;
      font-weight: 700;
    }}
    @media (max-width: 680px) {{
      header, main {{ padding-left: 16px; padding-right: 16px; }}
      h1 {{ font-size: 20px; }}
      button {{ width: 100%; }}
    }}
  </style>
</head>
<body>
  <header>
    <h1>Generador de cuadro Word</h1>
    <p class="sub">Sube el Excel recibido y descarga el cuadro listo para copiar o usar en Word.</p>
  </header>
  <main>
    <form method="post" enctype="multipart/form-data">
      <label for="excel">Excel de embarque</label>
      <input id="excel" name="excel" type="file" accept=".xlsx,.xlsm" required>
      <button type="submit">Generar cuadro</button>
      <p class="hint">La salida incluye Cuadro_Word y Datos_Contenedores.</p>
    </form>
    {alert}
    <table aria-label="Campos de salida">
      <thead>
        <tr>
          <th>Hoja</th>
          <th>Uso</th>
        </tr>
      </thead>
      <tbody>
        <tr>
          <td>Cuadro_Word</td>
          <td>Tabla final con contenedores, lotes, cartons, net weight y gross weight.</td>
        </tr>
        <tr>
          <td>Datos_Contenedores</td>
          <td>Completa TARA MT o GROSS MANUAL MT cuando ese dato no venga en el Excel.</td>
        </tr>
      </tbody>
    </table>
  </main>
</body>
</html>"""
    return content.encode("utf-8")


def parse_upload(environ) -> tuple[str, bytes]:
    content_length = int(environ.get("CONTENT_LENGTH") or "0")
    if content_length <= 0:
        raise ValueError("No se recibio ningun archivo.")
    if content_length > MAX_UPLOAD_BYTES:
        raise ValueError("El archivo supera el limite de 8 MB.")

    content_type = environ.get("CONTENT_TYPE", "")
    match = re.search(r"boundary=(.+)", content_type)
    if not match:
        raise ValueError("La carga no tiene formato multipart valido.")

    boundary = match.group(1).strip().strip('"').encode()
    body = environ["wsgi.input"].read(content_length)

    for part in body.split(b"--" + boundary):
        if b'name="excel"' not in part:
            continue
        header, separator, payload = part.partition(b"\r\n\r\n")
        if not separator:
            continue
        filename_match = re.search(rb'filename="([^"]+)"', header)
        filename = filename_match.group(1).decode("utf-8", errors="replace") if filename_match else "archivo.xlsx"
        payload = payload.rstrip(b"\r\n")
        if payload.endswith(b"--"):
            payload = payload[:-2]
        if not payload:
            raise ValueError("El archivo esta vacio.")
        return filename, payload

    raise ValueError("No se encontro el campo de archivo Excel.")


def generate_workbook(filename: str, payload: bytes) -> tuple[str, bytes]:
    if not filename.lower().endswith((".xlsx", ".xlsm")):
        raise ValueError("Sube un archivo .xlsx o .xlsm.")

    source_wb = load_workbook(BytesIO(payload), data_only=False)
    src, header_row = find_header_sheet(source_wb)
    layout, container_cols = detect_layout(src, header_row)
    grouped = build_rows(src, header_row, layout, container_cols)

    with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as temp_file:
        output_path = Path(temp_file.name)

    try:
        write_output(grouped, output_path)
        output_bytes = output_path.read_bytes()
    finally:
        try:
            output_path.unlink()
        except OSError:
            pass

    output_name = f"{safe_name(filename)}_solo_cuadro.xlsx"
    return output_name, output_bytes


def response(start_response, status: str, body: bytes, headers: list[tuple[str, str]]):
    start_response(status, [("Content-Length", str(len(body))), *headers])
    return [body]


def app(environ, start_response):
    method = environ.get("REQUEST_METHOD", "GET").upper()
    path = environ.get("PATH_INFO", "/")

    if path not in ("/", ""):
        return response(
            start_response,
            "404 Not Found",
            render_page("Ruta no encontrada."),
            [("Content-Type", "text/html; charset=utf-8")],
        )

    if method == "GET":
        return response(
            start_response,
            "200 OK",
            render_page(),
            [("Content-Type", "text/html; charset=utf-8")],
        )

    if method != "POST":
        return response(
            start_response,
            "405 Method Not Allowed",
            render_page("Metodo no permitido."),
            [("Content-Type", "text/html; charset=utf-8")],
        )

    try:
        filename, payload = parse_upload(environ)
        output_name, output_bytes = generate_workbook(filename, payload)
        return response(
            start_response,
            "200 OK",
            output_bytes,
            [
                ("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
                ("Content-Disposition", f'attachment; filename="{quote(output_name)}"'),
            ],
        )
    except Exception as exc:
        return response(
            start_response,
            "400 Bad Request",
            render_page(f"Error: {exc}"),
            [("Content-Type", "text/html; charset=utf-8")],
        )


if __name__ == "__main__":
    from wsgiref.simple_server import make_server

    port = int(os.environ.get("PORT", "8765"))
    print(f"Servidor local en http://127.0.0.1:{port}")
    make_server("127.0.0.1", port, app).serve_forever()
