// Netlify Function: Generates an Excel file from Google Places and returns it as a download
// Requires env var: GOOGLE_MAPS_API_KEY

const ExcelJS = require('exceljs');

function sleep(ms) { return new Promise(r => setTimeout(r, ms)); }

function slugifyFilename(text, maxLen = 60) {
  if (!text) return 'resultado';
  const noAccents = text.normalize('NFD').replace(/\p{Diacritic}+/gu, '');
  let out = noAccents.toLowerCase().trim()
    .replace(/[\s\-/\\]+/g, '_')
    .replace(/[^a-z0-9_]/g, '')
    .replace(/^_+|_+$/g, '');
  if (!out) out = 'resultado';
  if (out.length > maxLen) out = out.slice(0, maxLen).replace(/_+$/,'');
  return out;
}

async function httpGetJson(url, params) {
  const usp = new URLSearchParams(params);
  const res = await fetch(`${url}?${usp.toString()}`, { method: 'GET', timeout: 30000 });
  if (!res.ok) {
    const txt = await res.text().catch(() => '');
    throw new Error(`HTTP ${res.status}: ${txt}`);
  }
  return res.json();
}

async function textSearch({ apiKey, query, language = 'pt-BR', region, limit = 40 }) {
  const GOOGLE_TEXT_SEARCH_URL = 'https://maps.googleapis.com/maps/api/place/textsearch/json';
  const collected = [];
  const placeIds = [];
  let pageToken = undefined;

  while (collected.length < limit) {
    const params = { key: apiKey, query, language };
    if (region) params.region = region;
    if (pageToken) params.pagetoken = pageToken;

    let data = await httpGetJson(GOOGLE_TEXT_SEARCH_URL, params);
    if (data.status === 'INVALID_REQUEST' && pageToken) {
      await sleep(2000);
      data = await httpGetJson(GOOGLE_TEXT_SEARCH_URL, params);
    }
    if (!['OK', 'ZERO_RESULTS'].includes(data.status)) {
      throw new Error(`Text Search error: ${data.status} ${data.error_message || ''}`);
    }
    const results = data.results || [];
    if (results.length === 0) break;
    for (const r of results) {
      if (collected.length >= limit) break;
      collected.push(r);
      if (r.place_id) placeIds.push(r.place_id);
    }
    pageToken = data.next_page_token;
    if (!pageToken) break;
    await sleep(2000);
  }
  return { raw: collected, placeIds };
}

async function placeDetails({ apiKey, placeId, language = 'pt-BR' }) {
  const GOOGLE_PLACE_DETAILS_URL = 'https://maps.googleapis.com/maps/api/place/details/json';
  const fields = [
    'name', 'formatted_address', 'website', 'formatted_phone_number',
    'international_phone_number', 'opening_hours', 'place_id', 'rating',
    'user_ratings_total', 'price_level', 'url', 'types', 'business_status'
  ].join(',');
  const params = { key: apiKey, place_id: placeId, fields, language };
  const data = await httpGetJson(GOOGLE_PLACE_DETAILS_URL, params);
  if (data.status !== 'OK') return null;
  return data.result;
}

function shapeRecord(raw, details) {
  const r = details || raw || {};
  const address = r.formatted_address || (raw && raw.formatted_address) || null;
  return {
    name: r.name || (raw && raw.name) || null,
    formatted_address: address,
    rating: r.rating ?? (raw && raw.rating) ?? null,
    user_ratings_total: r.user_ratings_total ?? (raw && raw.user_ratings_total) ?? null,
    phone: r.formatted_phone_number || null,
    website: r.website || null,
  };
}

async function generateWorkbook(rows) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('places');
  ws.addRow(['Nome', 'Endereço', 'Avaliação', 'Qtd de Avaliação', 'Telefone', 'Site']);
  for (const row of rows) {
    ws.addRow([
      row.name || '',
      row.formatted_address || '',
      row.rating ?? '',
      row.user_ratings_total ?? '',
      row.phone || '',
      row.website || '',
    ]);
  }
  return wb.xlsx.writeBuffer();
}

exports.handler = async (event) => {
  try {
    if (event.httpMethod !== 'POST') {
      return { statusCode: 405, body: 'Method Not Allowed' };
    }
    const apiKey = process.env.GOOGLE_MAPS_API_KEY || process.env.GOOGLE_API_KEY;
    if (!apiKey) {
      return { statusCode: 400, body: 'Chave da API não configurada no servidor.' };
    }
    let body;
    try {
      body = JSON.parse(event.body || '{}');
    } catch {
      return { statusCode: 400, body: 'JSON inválido' };
    }
    const query = `${body.query || ''}`.trim();
    const limit = Math.max(1, Math.min(120, parseInt(body.limit || '40', 10)));
    const language = (body.language || 'pt-BR').trim() || 'pt-BR';
    const region = (body.region || '').trim() || undefined;
    if (!query) {
      return { statusCode: 400, body: 'Informe a consulta.' };
    }

    const { raw, placeIds } = await textSearch({ apiKey, query, language, region, limit });
    const rawById = Object.fromEntries(raw.map(r => [r.place_id, r]));

    const rows = [];
    for (const pid of placeIds) {
      const det = await placeDetails({ apiKey, placeId: pid, language });
      rows.push(shapeRecord(rawById[pid], det));
    }
    if (rows.length === 0) {
      return { statusCode: 404, body: 'Nenhum resultado encontrado.' };
    }

    const buffer = await generateWorkbook(rows);
    const filename = `${slugifyFilename(query)}.xlsx`;

    return {
      statusCode: 200,
      headers: {
        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition': `attachment; filename="${filename}"`,
        'Cache-Control': 'no-store',
      },
      body: Buffer.from(buffer).toString('base64'),
      isBase64Encoded: true,
    };
  } catch (err) {
    console.error(err);
    return { statusCode: 500, body: 'Erro interno' };
  }
};

