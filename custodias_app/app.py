from __future__ import annotations

import html
import json
import mimetypes
import os
import shutil
import tempfile
import traceback
from dataclasses import dataclass
from datetime import date, datetime
from email import policy
from email.parser import BytesParser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, quote, unquote, urlparse

from engine import default_output_name, files_from_folder, generate_custody_report


APP_DIR = Path(__file__).resolve().parent
WORKSPACE_DIR = APP_DIR.parent
DEFAULT_RAW_DIR = WORKSPACE_DIR / "demo" / "gps_crudos"
DEFAULT_TEMPLATE = WORKSPACE_DIR / "demo" / "plantilla_demo.xlsx"
OUTPUT_DIR = APP_DIR / "outputs"

HOST = "127.0.0.1"
PORT = int(os.environ.get("RUTAS_PORT", "39217"))


@dataclass
class FormField:
    value: str = ""
    filename: str = ""
    data: bytes = b""


FormData = dict[str, list[FormField]]


HTML_PAGE = """<!doctype html>
<html lang="es">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Route Operations Automation</title>
  <style>
    :root {
      color-scheme: light;
      --ink: #172126;
      --muted: #66747c;
      --line: #d7dee2;
      --panel: #f7f9fa;
      --field: #ffffff;
      --accent: #116b5f;
      --accent-dark: #0c4f48;
      --warn: #8a5a14;
      --blue: #1d5f99;
    }
    * { box-sizing: border-box; }
    html {
      min-height: 100%;
      background: #eef2f3;
      color: var(--ink);
    }
    body {
      margin: 0;
      min-height: 100vh;
      color: var(--ink);
      background: #eef2f3;
      font-family: Inter, ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
      letter-spacing: 0;
    }
    header {
      background: #ffffff;
      border-bottom: 1px solid var(--line);
    }
    .bar {
      width: min(1180px, calc(100vw - 32px));
      margin: 0 auto;
      display: flex;
      align-items: center;
      justify-content: space-between;
      min-height: 64px;
      gap: 16px;
    }
    h1 {
      font-size: 20px;
      margin: 0;
      font-weight: 700;
    }
    .status {
      font-size: 13px;
      color: var(--muted);
      white-space: nowrap;
    }
    main {
      width: min(1180px, calc(100vw - 32px));
      margin: 24px auto 40px;
      display: grid;
      grid-template-columns: minmax(0, 1.2fr) minmax(280px, 0.8fr);
      gap: 20px;
    }
    section {
      background: #ffffff;
      border: 1px solid var(--line);
      border-radius: 8px;
      overflow: hidden;
    }
    .section-title {
      padding: 14px 16px;
      border-bottom: 1px solid var(--line);
      background: var(--panel);
      font-weight: 700;
      font-size: 14px;
    }
    form {
      padding: 16px;
      display: grid;
      gap: 16px;
    }
    .grid {
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 14px;
    }
    label {
      display: grid;
      gap: 6px;
      font-size: 13px;
      font-weight: 650;
    }
    input[type="date"],
    input[type="number"],
    input[type="text"],
    input[type="file"] {
      width: 100%;
      min-height: 40px;
      border: 1px solid var(--line);
      border-radius: 6px;
      padding: 8px 10px;
      background: var(--field);
      color: var(--ink);
      font: inherit;
      font-size: 14px;
    }
    input[type="file"] {
      padding: 7px 10px;
    }
    .checkline {
      display: flex;
      align-items: center;
      gap: 10px;
      font-size: 14px;
      font-weight: 650;
    }
    .checkline input { width: 18px; height: 18px; }
    .actions {
      display: flex;
      align-items: center;
      gap: 10px;
      border-top: 1px solid var(--line);
      padding-top: 16px;
    }
    button {
      min-height: 42px;
      border: 0;
      border-radius: 6px;
      padding: 0 16px;
      background: var(--accent);
      color: white;
      font-weight: 750;
      font-size: 14px;
      cursor: pointer;
    }
    button:hover { background: var(--accent-dark); }
    button:disabled { opacity: .6; cursor: progress; }
    a { color: var(--accent); }
    .secondary {
      background: #e5ecef;
      color: var(--ink);
    }
    .secondary:hover { background: #d6e0e4; }
    .side {
      padding: 16px;
      display: grid;
      gap: 12px;
      align-content: start;
    }
    .metric {
      display: grid;
      grid-template-columns: 1fr auto;
      gap: 12px;
      align-items: center;
      padding: 10px 0;
      border-bottom: 1px solid var(--line);
      font-size: 14px;
    }
    .metric:last-child { border-bottom: 0; }
    .metric span:first-child { color: var(--muted); }
    .metric strong { color: var(--blue); }
    .result {
      display: none;
      margin-top: 4px;
      padding: 12px;
      background: #f1f7f6;
      border: 1px solid #c8ded9;
      border-radius: 8px;
      font-size: 14px;
      line-height: 1.4;
    }
    .result.error {
      display: block;
      background: #fff7ed;
      border-color: #f1d2a7;
      color: #5c3606;
    }
    .result.ready { display: block; }
    .download {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      margin-top: 10px;
      min-height: 38px;
      padding: 0 12px;
      border-radius: 6px;
      background: var(--accent);
      color: white;
      text-decoration: none;
      font-weight: 750;
    }
    table {
      width: 100%;
      border-collapse: collapse;
      font-size: 13px;
    }
    th, td {
      border-bottom: 1px solid var(--line);
      text-align: left;
      padding: 8px 0;
      overflow-wrap: anywhere;
      vertical-align: top;
    }
    th {
      color: var(--muted);
      font-weight: 700;
    }
    @media (max-width: 860px) {
      main { grid-template-columns: 1fr; }
      .grid { grid-template-columns: 1fr; }
      .bar { align-items: flex-start; flex-direction: column; padding: 14px 0; }
      .status { white-space: normal; }
    }
  </style>
</head>
<body>
  <header>
    <div class="bar">
      <h1>Route Operations Automation</h1>
      <div class="status">Demo publica con datos sinteticos</div>
    </div>
  </header>
  <main>
    <section>
      <div class="section-title">Generar archivo</div>
      <form id="generate-form">
        <div class="grid">
          <label>
            Inicio de corte
            <input name="start_date" type="date" value="2026-06-01" required>
          </label>
          <label>
            Fin de corte
            <input name="end_date" type="date" value="2026-06-07" required>
          </label>
        </div>
        <div class="grid">
          <label>
            Actualizado hasta
            <input name="updated_until" type="date" value="2026-06-07" required>
          </label>
          <label>
            Ajuste de horas
            <input name="hour_adjustment" type="number" value="0" step="0.5">
          </label>
        </div>
        <div class="grid">
          <label>
            Plantilla
            <input name="template_path" type="text" value="{{ template_path }}">
          </label>
        </div>
        <label>
          Carpeta de exportaciones GPS
          <input name="local_folder" type="text" value="{{ raw_dir }}">
        </label>
        <label class="checkline">
          <input name="use_local_folder" type="checkbox" checked>
          Usar carpeta local
        </label>
        <label>
          Archivos de telemetria
          <input name="gps_files" type="file" accept=".xlsx" multiple>
        </label>
        <div class="actions">
          <button id="submit-button" type="submit">Generar Excel</button>
          <button class="secondary" type="reset">Restablecer</button>
        </div>
        <div id="result" class="result"></div>
      </form>
    </section>
    <section>
      <div class="section-title">Resumen</div>
      <div class="side">
        <div class="metric"><span>Formato</span><strong>Plantilla manual</strong></div>
        <div class="metric"><span>Entrada</span><strong>XLSX de telemetria</strong></div>
        <div class="metric"><span>Corte</span><strong>Por inicio de custodia</strong></div>
        <div id="summary"></div>
      </div>
    </section>
  </main>
  <script>
    const form = document.getElementById('generate-form');
    const result = document.getElementById('result');
    const summary = document.getElementById('summary');
    const button = document.getElementById('submit-button');

    form.addEventListener('submit', async (event) => {
      event.preventDefault();
      result.className = 'result';
      result.textContent = '';
      summary.innerHTML = '';
      button.disabled = true;
      button.textContent = 'Generando...';
      try {
        const response = await fetch('/generate', {
          method: 'POST',
          body: new FormData(form)
        });
        if (!response.ok) {
          const data = await response.json();
          throw new Error(data.error || 'No se pudo generar el archivo');
        }
        const data = await response.json();
        const meta = data.meta || {};
        const filename = data.file_name || 'custodias.xlsx';
        const openTrips = meta.open_trips || [];
        result.className = 'result ready';
        result.innerHTML = [
          `Archivo generado: <strong>${escapeHtml(filename)}</strong>`,
          `Carpeta: <strong>${escapeHtml(data.folder_name || '')}</strong>`,
          `Crudos movidos a procesados: <strong>${Number(data.raw_files_moved || 0)}</strong>`,
          data.processed_folder ? `Procesados: <strong>${escapeHtml(data.processed_folder)}</strong>` : '',
          openTrips.length ? `<strong>${openTrips.length} viaje(s) abierto(s): falta crudo de dias extra para cerrar antes de ACTUALIZADO.</strong>` : '',
          `<a class="download" href="${escapeHtml(data.download_url)}">Descargar Excel</a>`
        ].filter(Boolean).join('<br>');
        renderSummary(meta);
      } catch (error) {
        result.className = 'result error';
        result.textContent = error.message;
      } finally {
        button.disabled = false;
        button.textContent = 'Generar Excel';
      }
    });

    function renderSummary(meta) {
      const trips = meta.trips || {};
      const events = meta.events || {};
      const rows = Object.keys(trips).sort((a, b) => Number(a) - Number(b)).map((patrol) => {
        return `<tr><td>${escapeHtml(patrol)}</td><td>${trips[patrol]}</td><td>${events[patrol] || 0}</td></tr>`;
      }).join('');
      const fileRows = (meta.files || []).map((file) => {
        const patrols = (file.patrols || []).join(', ') || '-';
        const status = file.status || '-';
        const points = file.points || 0;
        const timeRange = file.first_time && file.last_time ? `${file.first_time}<br>${file.last_time}` : escapeHtml(file.message || '');
        return `<tr><td>${escapeHtml(file.file || '')}</td><td>${escapeHtml(status)}</td><td>${escapeHtml(patrols)}</td><td>${points}</td><td>${timeRange}</td></tr>`;
      }).join('');
      const parts = [];
      if (rows) {
        parts.push(`<table><thead><tr><th>Patrulla</th><th>Custodias</th><th>Eventos</th></tr></thead><tbody>${rows}</tbody></table>`);
      }
      if (fileRows) {
        parts.push(`<table><thead><tr><th>Archivo</th><th>Estado</th><th>Patrulla</th><th>Puntos</th><th>Rango</th></tr></thead><tbody>${fileRows}</tbody></table>`);
      }
      const openRows = (meta.open_trips || []).map((trip) => {
        return `<tr><td>${escapeHtml(trip.patrol || '')}</td><td>${escapeHtml(trip.inicio_custodia || '')}</td><td>${escapeHtml(trip.last_event || '')}</td><td>${escapeHtml(trip.last_label || '')}</td></tr>`;
      }).join('');
      if (openRows) {
        parts.push(`<table><thead><tr><th>Patrulla</th><th>Inicio custodia</th><th>Ultimo evento</th><th>Evento</th></tr></thead><tbody>${openRows}</tbody></table>`);
      }
      summary.innerHTML = parts.join('');
    }

    function escapeHtml(value) {
      return String(value).replace(/[&<>"']/g, (char) => ({
        '&': '&amp;',
        '<': '&lt;',
        '>': '&gt;',
        '"': '&quot;',
        "'": '&#039;'
      }[char]));
    }
  </script>
</body>
</html>
"""


class AppHandler(BaseHTTPRequestHandler):
    server_version = "CustodiasApp/1.0"

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/health":
            self.respond_json({"app": "custodias-samsara", "ok": True})
            return
        if parsed.path == "/":
            self.respond_html(render_home())
            return
        if parsed.path.startswith("/outputs/"):
            self.serve_output(parsed.path.removeprefix("/outputs/"))
            return
        self.send_error(404)

    def do_HEAD(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/health":
            self.respond_json({"app": "custodias-samsara", "ok": True}, head_only=True)
            return
        if parsed.path == "/":
            self.respond_html(render_home(), head_only=True)
            return
        if parsed.path.startswith("/outputs/"):
            self.serve_output(parsed.path.removeprefix("/outputs/"), head_only=True)
            return
        self.send_error(404)

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path != "/generate":
            self.send_error(404)
            return
        try:
            self.handle_generate()
        except Exception as exc:
            traceback.print_exc()
            self.respond_json({"error": str(exc)}, status=400)

    def handle_generate(self) -> None:
        form = self.parse_form()
        start = parse_iso_date(field_value(form, "start_date"))
        end = parse_iso_date(field_value(form, "end_date"))
        if end < start:
            raise ValueError("El fin de corte no puede ser anterior al inicio.")
        updated_until = parse_iso_date(field_value(form, "updated_until") or field_value(form, "end_date"))

        hour_adjustment = float(field_value(form, "hour_adjustment") or 0)
        template_path = resolve_workspace_path(
            field_value(form, "template_path"),
            DEFAULT_TEMPLATE,
        )
        if not template_path.exists():
            raise FileNotFoundError(f"No encontré la plantilla: {template_path}")

        work_dir = Path(tempfile.mkdtemp(prefix="custodias_upload_"))
        try:
            files = uploaded_files(form, work_dir)
            local_files: list[Path] = []
            local_folder: Path | None = None
            if has_field(form, "use_local_folder"):
                local_folder = resolve_workspace_path(
                    field_value(form, "local_folder"),
                    DEFAULT_RAW_DIR,
                )
                if not local_folder.exists():
                    raise FileNotFoundError(f"No encontre la carpeta de telemetria: {local_folder}")
                local_files = files_from_folder(local_folder)
                files.extend(local_files)

            files = [path for path in files if path.suffix.lower() == ".xlsx"]
            if not files:
                raise ValueError("No hay archivos XLSX de telemetria para procesar.")

            output_name = default_output_name(start, end)
            folder_name = weekly_folder_name(start, end)
            output_folder = OUTPUT_DIR / folder_name
            output_path = unique_output_path(output_folder, output_name)
            output_name = output_path.name
            meta = generate_custody_report(
                gps_files=files,
                template_path=template_path,
                output_path=output_path,
                report_start=start,
                report_end=end,
                updated_until=updated_until,
                hour_adjustment=hour_adjustment,
            )
            processed_folder = local_folder / "Procesados" / folder_name if local_folder else None
            moved_count = move_raw_files_to_processed(local_files, processed_folder)
            download_url = f"/outputs/{quote(folder_name)}/{quote(output_name)}"
            self.respond_json(
                {
                    "file_name": output_name,
                    "folder_name": folder_name,
                    "folder_path": str(output_folder),
                    "download_url": download_url,
                    "raw_files_moved": moved_count,
                    "processed_folder": (
                        str(processed_folder.relative_to(WORKSPACE_DIR))
                        if processed_folder and moved_count
                        else ""
                    ),
                    "meta": meta,
                }
            )
        finally:
            shutil.rmtree(work_dir, ignore_errors=True)

    def parse_form(self) -> FormData:
        content_length = int(self.headers.get("Content-Length", "0") or 0)
        content_type = self.headers.get("Content-Type", "")
        body = self.rfile.read(content_length)
        return parse_form_data(content_type, body)

    def respond_html(self, content: str, status: int = 200, head_only: bool = False) -> None:
        data = content.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        if not head_only:
            self.wfile.write(data)

    def respond_json(self, payload: dict[str, object], status: int = 200, head_only: bool = False) -> None:
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        if not head_only:
            self.wfile.write(data)

    def respond_file(self, path: Path, filename: str, meta: dict[str, object]) -> None:
        data = path.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
        self.send_header("Content-Length", str(len(data)))
        self.send_header("X-File-Name", filename)
        self.send_header("X-Report-Meta", json.dumps(meta, ensure_ascii=False))
        self.end_headers()
        self.wfile.write(data)

    def serve_output(self, name: str, head_only: bool = False) -> None:
        path = (OUTPUT_DIR / unquote(name)).resolve()
        if OUTPUT_DIR.resolve() not in path.parents or not path.exists():
            self.send_error(404)
            return
        content_type = mimetypes.guess_type(path.name)[0] or "application/octet-stream"
        data = path.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        if path.suffix.lower() == ".xlsx":
            self.send_header("Content-Disposition", f'attachment; filename="{path.name}"')
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        if not head_only:
            self.wfile.write(data)

    def log_message(self, format: str, *args) -> None:
        print(f"{self.address_string()} - {format % args}")


def render_home() -> str:
    return (
        HTML_PAGE.replace(
            "{{ template_path }}",
            html.escape(str(DEFAULT_TEMPLATE.relative_to(WORKSPACE_DIR))),
        )
        .replace(
            "{{ raw_dir }}",
            html.escape(str(DEFAULT_RAW_DIR.relative_to(WORKSPACE_DIR))),
        )
    )


def resolve_workspace_path(value: str, default: Path) -> Path:
    path = Path(value).expanduser() if value.strip() else default
    if not path.is_absolute():
        path = WORKSPACE_DIR / path
    return path.resolve()


def parse_form_data(content_type: str, body: bytes) -> FormData:
    form: FormData = {}
    if content_type.startswith("multipart/form-data"):
        message = BytesParser(policy=policy.default).parsebytes(
            f"Content-Type: {content_type}\nMIME-Version: 1.0\n\n".encode("utf-8") + body
        )
        for part in message.iter_parts():
            params = dict(part.get_params(header="content-disposition", unquote=True) or [])
            name = params.get("name")
            if not name:
                continue
            filename = Path(params.get("filename") or "").name
            data = part.get_payload(decode=True) or b""
            charset = part.get_content_charset() or "utf-8"
            value = "" if filename else data.decode(charset, errors="replace")
            form.setdefault(name, []).append(FormField(value=value, filename=filename, data=data))
        return form

    if content_type.startswith("application/x-www-form-urlencoded"):
        parsed = parse_qs(body.decode("utf-8", errors="replace"), keep_blank_values=True)
        for name, values in parsed.items():
            for value in values:
                form.setdefault(name, []).append(FormField(value=value))
        return form

    return form


def field_value(form: FormData, name: str) -> str:
    fields = form.get(name) or []
    return fields[0].value if fields else ""


def has_field(form: FormData, name: str) -> bool:
    return name in form


def parse_iso_date(value: str) -> date:
    return datetime.strptime(value, "%Y-%m-%d").date()


def weekly_folder_name(start: date, end: date) -> str:
    return f"Semana_{start:%Y-%m-%d}_a_{end:%Y-%m-%d}"


def unique_output_path(folder: Path, filename: str) -> Path:
    candidate = folder / filename
    if not candidate.exists():
        return candidate

    stem = candidate.stem
    suffix = candidate.suffix
    version = 2
    while True:
        candidate = folder / f"{stem}_v{version}{suffix}"
        if not candidate.exists():
            return candidate
        version += 1


def move_raw_files_to_processed(files: list[Path], processed_folder: Path | None) -> int:
    if not processed_folder:
        return 0

    processed_folder.mkdir(parents=True, exist_ok=True)
    moved = 0
    for path in files:
        try:
            if path.exists() and path.suffix.lower() == ".xlsx":
                target = unique_output_path(processed_folder, path.name)
                shutil.move(str(path), str(target))
                moved += 1
        except OSError:
            pass
    return moved


def uploaded_files(form: FormData, work_dir: Path) -> list[Path]:
    output: list[Path] = []
    for item in form.get("gps_files", []):
        filename = Path(item.filename).name
        if not filename:
            continue
        target = work_dir / filename
        with target.open("wb") as handle:
            handle.write(item.data)
        output.append(target)
    return output


def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    server = ThreadingHTTPServer((HOST, PORT), AppHandler)
    print(f"Route Operations Automation: http://{HOST}:{PORT}")
    server.serve_forever()


if __name__ == "__main__":
    main()
