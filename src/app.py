import os
from io import BytesIO
from typing import List, Dict
import re
import unicodedata

from flask import Flask, request, send_file, render_template_string, abort
import inspect

from places_mvp import text_search, place_details, shape_record


def load_env_file(path: str = ".env") -> None:
    """Carrega pares KEY=VALUE de um arquivo .env simples para o ambiente,
    sem sobrescrever variáveis já definidas."""
    try:
        if not os.path.exists(path):
            return
        with open(path, "r", encoding="utf-8") as fh:
            for line in fh:
                s = line.strip()
                if not s or s.startswith("#"):
                    continue
                if "=" not in s:
                    continue
                k, v = s.split("=", 1)
                k = k.strip()
                v = v.strip().strip('"').strip("'")
                if k and k not in os.environ:
                    os.environ[k] = v
    except Exception:
        # Não bloquear execução caso .env esteja ausente ou inacessível
        pass


def slugify_filename(text: str, max_len: int = 60) -> str:
    """Converte a consulta em um nome de arquivo seguro: sem acentos, espaços viram underscores,
    e remove caracteres inválidos para sistemas de arquivos.
    """
    text = text.strip().lower()
    # Remover acentos
    text = (
        unicodedata.normalize("NFKD", text)
        .encode("ascii", "ignore")
        .decode("ascii")
    )
    # Substituir separadores por underscore
    text = re.sub(r"[\s\-/\\]+", "_", text)
    # Manter apenas [a-z0-9_]
    text = re.sub(r"[^a-z0-9_]", "", text)
    # Garantir que não fique vazio
    text = text.strip("_") or "resultado"
    # Limitar tamanho
    if len(text) > max_len:
        text = text[:max_len].rstrip("_")
    return text
from openpyxl import Workbook


load_env_file()  # Permite definir GOOGLE_MAPS_API_KEY em um arquivo .env no servidor
app = Flask(__name__)


def generate_excel_bytes(rows: List[Dict]) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "places"

    headers_pt = [
        "Nome",
        "Endereço",
        "Avaliação",
        "Qtd de Avaliação",
        "Telefone",
        "Site",
    ]
    ws.append(headers_pt)

    for row in rows:
        ws.append([
            row.get("name"),
            row.get("formatted_address"),
            row.get("rating"),
            row.get("user_ratings_total"),
            row.get("phone"),
            row.get("website"),
        ])

    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio.getvalue()


INDEX_HTML = """
<!doctype html>
<html lang=\"pt-br\">
<head>
  <meta charset=\"utf-8\">
  <meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">
  <title>Gerar Planilha • Google Places</title>
  <style>
    :root{
      --bg: #0f172a;
      --card: #0b1220;
      --text: #e5e7eb;
      --muted: #94a3b8;
      --accent: #22c55e;
      --accent-2: #06b6d4;
      --border: #1f2937;
    }
    *{ box-sizing: border-box; }
    body{
      margin:0; background:
        radial-gradient(1200px 600px at 10% -20%, rgba(34,197,94,.18), transparent),
        radial-gradient(900px 500px at 110% 20%, rgba(6,182,212,.18), transparent),
        linear-gradient(180deg, #0b1220 0%, #0f172a 100%);
      color: var(--text); font-family: ui-sans-serif, system-ui, -apple-system, Segoe UI, Roboto, sans-serif;
    }
    .wrap{ max-width: 960px; margin: 0 auto; padding: 36px 20px 56px; }
    .hero{
      text-align:center; margin-bottom: 28px; position: relative;
    }
    .hero .badge{ display:inline-block; padding:6px 10px; border-radius:999px; font-size:12px; color:#02201a; background:linear-gradient(90deg, var(--accent), var(--accent-2)); margin-bottom:10px; font-weight:700; }
    .hero h1{ font-weight:800; letter-spacing:.2px; font-size: clamp(24px, 4vw, 40px); margin: 0 0 8px; }
    .hero p{ margin:0; color: var(--muted); font-size: 15px; }
    .card{
      background:
        linear-gradient(180deg, rgba(255,255,255,.02), transparent),
        linear-gradient(180deg, rgba(255,255,255,.02), transparent), var(--card);
      border:1px solid var(--border); border-radius: 16px; padding: 22px; box-shadow: 0 18px 40px rgba(0,0,0,.35);
      max-width: 760px; margin: 0 auto; position: relative; overflow:hidden;
    }
    .card::before{
      content:''; position:absolute; inset:-1px; border-radius:16px; padding:1px;
      background: linear-gradient(90deg, rgba(34,197,94,.45), rgba(6,182,212,.45));
      -webkit-mask:linear-gradient(#000 0 0) content-box, linear-gradient(#000 0 0);
      -webkit-mask-composite: xor; mask-composite: exclude;
      pointer-events: none; z-index: 0;
    }
    .card > *{ position: relative; z-index: 1; }
    label{ display:block; margin:.75rem 0 .35rem; color: #cbd5e1; font-weight:600; }
    input{ width:100%; padding:12px 14px; border-radius:10px; border:1px solid var(--border); background:#0a1020; color:var(--text); transition: border-color .15s ease, box-shadow .15s ease; }
    input:focus{ outline:none; border-color:#22c55e; box-shadow: 0 0 0 3px rgba(34,197,94,.15); }
    .row{ display:grid; grid-template-columns: 2fr 1fr; gap:12px; }
    .muted{ color: var(--muted); font-size: 13px; margin-top: 10px; }
    button{
      margin-top: 18px; padding: 12px 16px; border-radius: 10px; border:1px solid rgba(255,255,255,.12);
      background: linear-gradient(90deg, var(--accent), var(--accent-2)); color:#021016; font-weight:700; cursor:pointer;
    }
    button:hover{ filter: brightness(1.05); }
    .foot{ text-align:center; color:var(--muted); font-size:12px; margin-top: 24px; }
    .brand{ position: fixed; right: 16px; bottom: 16px; font-size: 11px; color: #9ca3af; opacity:.85; }
  </style>
</head>
<body>
  <div class=\"wrap\">
    <div class=\"hero\">
      <div class=\"badge\">Google Places • Exportador</div>
      <h1>Planilha de Empresas do Google Maps</h1>
      <p>Informe a consulta e a quantidade. Baixe o Excel com 1 clique.</p>
    </div>
    <div class=\"card\">
      <form method=\"post\" action=\"/download\" onsubmit=\"this.querySelector('button').disabled=true\">
        <label for=\"query\">Consulta</label>
        <input id=\"query\" name=\"query\" type=\"text\" placeholder=\"ex.: restaurantes em Santos\" required>

        <div class=\"row\">
          <div>
            <label for=\"language\">Idioma</label>
            <input id=\"language\" name=\"language\" type=\"text\" value=\"pt-BR\" placeholder=\"pt-BR\">
          </div>
          <div>
            <label for=\"region\">Região</label>
            <input id=\"region\" name=\"region\" type=\"text\" placeholder=\"br\">
          </div>
        </div>

        <label for=\"limit\">Quantidade de empresas</label>
        <input id=\"limit\" name=\"limit\" type=\"number\" min=\"1\" max=\"120\" value=\"40\" required>

        <p class=\"muted\">A chave da API fica no servidor (GOOGLE_MAPS_API_KEY). Nada é exposto no navegador.</p>
        <button type=\"submit\">Gerar e baixar Excel</button>
      </form>
    </div>
    <div class=\"foot\">Feito com Google Places API • Apenas para fins demonstrativos</div>
  </div>
  <div class=\"brand\">MVP</div>
</body>
</html>
"""


@app.get("/")
def index():
    return render_template_string(INDEX_HTML)


@app.post("/download")
def download():
    api_key = os.getenv("GOOGLE_MAPS_API_KEY") or os.getenv("GOOGLE_API_KEY")
    if not api_key:
        return abort(400, description="Chave da API não configurada no servidor.")

    query = request.form.get("query", "").strip()
    limit_str = request.form.get("limit", "40").strip()
    language = request.form.get("language", "pt-BR").strip() or "pt-BR"
    region = request.form.get("region", "").strip() or None

    if not query:
        return abort(400, description="Informe a consulta.")
    try:
        limit = max(1, min(120, int(limit_str)))
    except ValueError:
        return abort(400, description="Quantidade inválida.")

    # Busca com resultados crus para poder usar endereço como fallback
    raw_results, place_ids = text_search(api_key=api_key, query=query, language=language, region=region, limit=limit)

    rows: List[Dict] = []
    raw_by_id = {r.get("place_id"): r for r in raw_results}
    for pid in place_ids:
        det = place_details(api_key, pid, language=language)
        shaped = shape_record(raw_by_id.get(pid), det)
        rows.append(shaped)

    if not rows:
        return abort(404, description="Nenhum resultado encontrado.")

    data = generate_excel_bytes(rows)
    # filename com base na consulta, sanitizado
    filename_base = slugify_filename(query)
    filename = f"{filename_base}.xlsx" if filename_base else "resultado.xlsx"
    fileobj = BytesIO(data)
    params = {
        "mimetype": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "as_attachment": True,
    }
    # Compat: Flask < 2.0 usa attachment_filename; Flask >= 2.0 usa download_name
    if "download_name" in inspect.signature(send_file).parameters:
        params["download_name"] = filename
    else:
        params["attachment_filename"] = filename  # type: ignore[arg-type]
    return send_file(fileobj, **params)


if __name__ == "__main__":
    port = int(os.getenv("PORT", "5000"))
    debug = os.getenv("FLASK_DEBUG", "1").lower() not in ("0", "false")
    app.run(host="0.0.0.0", port=port, debug=debug)
