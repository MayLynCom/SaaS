# MVP: Exportar empresas do Google Maps para Excel

Este MVP usa a Google Places API (Text Search + Details) para buscar empresas por uma consulta (ex.: "restaurantes em Santos"), pegar campos do “card” do Maps e exportar para um arquivo Excel (`.xlsx`).

## Pré‑requisitos

- Python 3.9+
- Conta no Google Cloud com faturamento habilitado
- Chave de API com a Places API ativada

## Configurar a chave da API

1. Acesse o Google Cloud Console e crie um projeto (se ainda não tiver).
2. Ative as APIs necessárias: "Places API" (e opcionalmente "Maps JavaScript API" para testes).
3. Crie uma credencial de **API key** e restrinja o uso (APIs + IPs/domínios conforme necessário).
4. Anote a chave. Você pode fornecê‑la:
   - Via argumento `--api-key` na execução, ou
   - Via variável de ambiente `GOOGLE_MAPS_API_KEY`.

No PowerShell (Windows):

```
$env:GOOGLE_MAPS_API_KEY="SUA_CHAVE_AQUI"
```

## Instalação

Recomendado usar um ambiente virtual.

```
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

## Uso

Execute o script passando uma consulta livre ou combinando tipo + cidade. O script pagina os resultados até atingir o limite e depois busca os detalhes de cada empresa para enriquecer os dados.

Opção 1 – consulta livre:

```
python src/places_mvp.py --query "restaurantes em Santos" --limit 40 --output "restaurantes_santos.xlsx" --language pt-BR
```

Opção 2 – combinar tipo e cidade (o script monta a consulta):

```
python src/places_mvp.py --tipo "restaurantes" --cidade "Santos" --limit 40 --output "restaurantes_santos.xlsx" --language pt-BR
```

Você também pode passar a chave diretamente:

```
python src/places_mvp.py --query "restaurantes em Santos" --limit 40 --api-key "SUA_CHAVE"
```

## Campos exportados (Excel)

Agora exporta apenas as colunas solicitadas, com cabeçalhos em português:

- Nome (name)
- Endereço (formatted_address)
- Avaliação (rating)
- Qtd de Avaliação (user_ratings_total)
- Telefone (formatted_phone_number)
- Site (website)

O arquivo Excel é salvo no caminho indicado por `--output` (padrão: `places_results.xlsx`).

## Observações importantes

- A Places API cobra por uso. Avalie custos e limites de cota no seu projeto.
- O Text Search retorna até 20 resultados por página; o script espera brevemente pelo `next_page_token` para continuar paginando até atingir o `--limit` (se houver resultados suficientes).
- Alguns campos (telefone, website, horário) exigem a chamada de **Place Details** por item; isso aumenta o consumo de cota.
- Ajuste `--language` e `--region` conforme seu público (ex.: `--region br`).

## Troubleshooting

- `Erro: Defina a chave...`: passe `--api-key` ou configure `GOOGLE_MAPS_API_KEY`.
- `status=REQUEST_DENIED` ou `PERMISSION_DENIED`: verifique se a Places API está habilitada e se a chave tem permissão.
- `ZERO_RESULTS`: tente variar a consulta (ex.: tipo + cidade) ou remover filtros.

---

Se quiser, posso validar com sua chave e rodar um teste aqui para gerar um exemplo de planilha.

## Interface Web (Flask)

Incluí uma interface simples em Flask para colocar em um site. Ela permite digitar a consulta (ex.: "restaurantes em Santos") e a quantidade desejada, gerando automaticamente o download do Excel com um clique.

Como rodar localmente (PowerShell):

```
$env:GOOGLE_MAPS_API_KEY="SUA_CHAVE_AQUI"
python src/app.py
```

Acesse no navegador: `http://localhost:5000`

Campos na página:
- Consulta: texto livre (ex.: "restaurantes em Santos")
- Quantidade de empresas: número (padrão 40)
- Idioma (opcional, padrão pt-BR)
- Região (opcional, ex.: br)

Ao enviar, o servidor chama a Places API, monta as colunas:
Nome, Endereço, Avaliação, Qtd de Avaliação, Telefone, Site — e faz o browser baixar o `.xlsx`.

### Hospedar em domínio próprio

- Opção rápida (VPS Ubuntu):
  - Instale dependências de sistema e Python.
  - Configure a variável de ambiente `GOOGLE_MAPS_API_KEY` (no shell, service ou `.env` carregado pelo sistema).
  - Rode o app com um servidor WSGI (ex.: `gunicorn -w 2 -b 0.0.0.0:8000 src.app:app`).
  - Coloque o Nginx como proxy reverso no seu domínio, apontando para `127.0.0.1:8000` e habilite HTTPS (Let's Encrypt).
- Plataformas gerenciadas (Render, Railway, Fly.io, Google Cloud Run):
  - Crie um serviço web apontando o comando `gunicorn src.app:app`.
  - Defina `GOOGLE_MAPS_API_KEY` no painel de variáveis de ambiente.
  - Faça o apontamento DNS do seu domínio para o serviço.

## Implantação em Netlify (sem servidor Python)

Este repositório também inclui uma opção 100% Netlify: um site estático (`web/`) e uma Netlify Function (`netlify/functions/download.js`) em Node.js que chama a Google Places API e devolve o Excel. Sua chave fica segura no servidor do Netlify.

Arquivos relevantes:
- `web/index.html` – interface do usuário (form + JS)
- `netlify/functions/download.js` – função serverless que consulta a Places API e gera `.xlsx`
- `netlify.toml` – configuração (publica `web/` e funções em `netlify/functions`)
- `package.json` – dependências da função (usa `exceljs`)

Passos:
1) Crie um site no Netlify apontando para este repositório (ou arraste a pasta do projeto no painel).
2) Nas “Site settings > Build & deploy > Environment”, adicione a variável:
   - `GOOGLE_MAPS_API_KEY` = SUA_CHAVE
3) Garanta o Node 18 em “Environment” (ou use o campo `NODE_VERSION=18`); o `package.json` já define engines.
4) Deploy: o Netlify publicará `web/` e criará a função `/.netlify/functions/download` automaticamente.
5) Acesse seu domínio do Netlify. Preencha o formulário e clique no botão para baixar o `.xlsx`.

Observações:
- A função retorna o arquivo com nome baseado na consulta (ex.: `restaurantes_em_santos.xlsx`).
- O front chama a função via fetch e baixa o blob como arquivo. Nada da sua chave aparece no front-end.

### Nome do arquivo baixado

Na interface web, o arquivo `.xlsx` baixado usa o texto da consulta como nome (sanitizado). Ex.: consulta `restaurantes em Santos` gera `restaurantes_em_santos.xlsx`.

### Segurança da chave da API

- Mantenha a chave apenas no servidor, via variável de ambiente; nunca exponha no front-end.
- Restrinja a chave às APIs necessárias ("Places API") em "Restrições de API".
- Se o servidor tiver IP fixo, restrinja por IP da chave.
- Aplique limites de cota e monitore uso no Cloud Console.
- Use chaves separadas para produção e desenvolvimento.
