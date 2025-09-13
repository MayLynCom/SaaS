import argparse
import os
import sys
import time
from typing import Dict, List, Optional, Tuple

import requests
from openpyxl import Workbook
from openpyxl.worksheet.worksheet import Worksheet


GOOGLE_TEXT_SEARCH_URL = "https://maps.googleapis.com/maps/api/place/textsearch/json"
GOOGLE_PLACE_DETAILS_URL = "https://maps.googleapis.com/maps/api/place/details/json"


def read_api_key(cli_key: Optional[str]) -> str:
    key = cli_key or os.getenv("GOOGLE_MAPS_API_KEY") or os.getenv("GOOGLE_API_KEY")
    if not key:
        print("Erro: Defina a chave via --api-key ou variável de ambiente GOOGLE_MAPS_API_KEY.")
        sys.exit(2)
    return key


def build_query(query: Optional[str], tipo: Optional[str], cidade: Optional[str]) -> str:
    if query:
        return query
    parts: List[str] = []
    if tipo:
        parts.append(tipo)
    if cidade:
        parts.append(cidade)
    if not parts:
        print("Erro: informe --query ou ao menos --tipo e/ou --cidade.")
        sys.exit(2)
    return " ".join(parts)


def http_get_json(url: str, params: Dict[str, str]) -> Dict:
    resp = requests.get(url, params=params, timeout=30)
    resp.raise_for_status()
    return resp.json()


def text_search(
    api_key: str,
    query: str,
    language: str = "pt-BR",
    region: Optional[str] = None,
    limit: int = 20,
) -> Tuple[List[Dict], List[str]]:
    """
    Runs Places Text Search and returns raw result dicts and collected place_ids up to 'limit'.
    Handles pagination using next_page_token.
    """
    collected: List[Dict] = []
    place_ids: List[str] = []
    page_token: Optional[str] = None

    while len(collected) < limit:
        params: Dict[str, str] = {
            "key": api_key,
            "query": query,
            "language": language,
        }
        if region:
            params["region"] = region
        if page_token:
            params["pagetoken"] = page_token

        data = http_get_json(GOOGLE_TEXT_SEARCH_URL, params)

        status = data.get("status")
        if status == "INVALID_REQUEST" and page_token:
            # next_page_token not ready; wait and retry
            time.sleep(2.0)
            data = http_get_json(GOOGLE_TEXT_SEARCH_URL, params)
            status = data.get("status")

        if status not in ("OK", "ZERO_RESULTS"):
            print(f"Erro no Text Search: status={status}, info={data.get('error_message')}")
            break

        results = data.get("results", [])
        if not results:
            break

        for r in results:
            if len(collected) >= limit:
                break
            collected.append(r)
            pid = r.get("place_id")
            if pid:
                place_ids.append(pid)

        page_token = data.get("next_page_token")
        if not page_token:
            break
        # Per docs, token takes a brief time to become valid
        time.sleep(2.0)

    return collected, place_ids


def place_details(
    api_key: str,
    place_id: str,
    language: str = "pt-BR",
) -> Optional[Dict]:
    fields = [
        "name",
        "formatted_address",
        "website",
        "formatted_phone_number",
        "international_phone_number",
        "opening_hours",
        "place_id",
        "rating",
        "user_ratings_total",
        "price_level",
        "url",
        "types",
        "business_status",
    ]
    params = {
        "key": api_key,
        "place_id": place_id,
        "fields": ",".join(fields),
        "language": language,
    }
    data = http_get_json(GOOGLE_PLACE_DETAILS_URL, params)
    if data.get("status") != "OK":
        # Could be NOT_FOUND, PERMISSION_DENIED, etc.
        return None
    return data.get("result")


def shape_record(raw: Dict, details: Optional[Dict]) -> Dict:
    r = details or raw or {}
    # Prefer details when available, fallback to text search fields
    name = r.get("name")
    address = r.get("formatted_address") or raw.get("formatted_address") if raw else None
    rating = r.get("rating", raw.get("rating") if raw else None)
    user_ratings_total = r.get("user_ratings_total", raw.get("user_ratings_total") if raw else None)
    price_level = r.get("price_level", raw.get("price_level") if raw else None)
    types = r.get("types") or (raw.get("types") if raw else None)
    opening_hours = r.get("opening_hours") or (raw.get("opening_hours") if raw else None)
    open_now = None
    weekday_text = None
    if opening_hours:
        open_now = opening_hours.get("open_now")
        weekday_text = "; ".join(opening_hours.get("weekday_text", [])) if opening_hours.get("weekday_text") else None

    return {
        "name": name,
        "formatted_address": address,
        "rating": rating,
        "user_ratings_total": user_ratings_total,
        "price_level": price_level,
        "phone": r.get("formatted_phone_number"),
        "international_phone": r.get("international_phone_number"),
        "website": r.get("website"),
        "place_id": r.get("place_id") or (raw.get("place_id") if raw else None),
        "google_maps_url": r.get("url"),
        "open_now": open_now,
        "opening_hours_weekday_text": weekday_text,
        "types": ", ".join(types) if isinstance(types, list) else types,
        "business_status": r.get("business_status"),
    }


def write_excel(rows: List[Dict], output_path: str) -> None:
    wb = Workbook()
    ws: Worksheet = wb.active
    ws.title = "places"

    # Only the requested columns with Portuguese headers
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

    wb.save(output_path)


def main():
    parser = argparse.ArgumentParser(
        description="MVP: Busca empresas no Google Places e exporta para Excel",
    )
    parser.add_argument("--query", help="Consulta livre, ex: 'restaurantes em Santos'")
    parser.add_argument("--tipo", help="Tipo/termo (será concatenado)")
    parser.add_argument("--cidade", help="Cidade (será concatenada)")
    parser.add_argument("--limit", type=int, default=40, help="Quantidade desejada de empresas")
    parser.add_argument("--language", default="pt-BR", help="Idioma das respostas")
    parser.add_argument("--region", help="Código do país (ccTLD), ex: br")
    parser.add_argument("--output", default="places_results.xlsx", help="Caminho do arquivo Excel de saída")
    parser.add_argument("--api-key", dest="api_key", help="Chave da API do Google (Places)")

    args = parser.parse_args()

    api_key = read_api_key(args.api_key)
    query = build_query(args.query, args.tipo, args.cidade)

    print(f"Buscando: '{query}' | limite: {args.limit}")
    raw_results, place_ids = text_search(
        api_key=api_key,
        query=query,
        language=args.language,
        region=args.region,
        limit=args.limit,
    )
    print(f"Encontrados {len(place_ids)} place_ids (Text Search). Obtendo detalhes...")

    rows: List[Dict] = []
    # Map raw results by place_id for fallback fields
    raw_by_id = {r.get("place_id"): r for r in raw_results}

    for pid in place_ids:
        det = place_details(api_key, pid, language=args.language)
        shaped = shape_record(raw_by_id.get(pid), det)
        rows.append(shaped)

    if not rows:
        print("Nenhum resultado para exportar.")
        return

    write_excel(rows, args.output)
    print(f"Arquivo gerado: {args.output} ({len(rows)} linhas)")


if __name__ == "__main__":
    main()
