# Sheets to pgvector

Turn a spreadsheet into a local vector database. Each row becomes its own searchable record: the columns stay in Postgres, and a short text version of that row is embedded with a model running on your machine.

Row-sized chunks keep semantic search specific. A question can match one vendor, product, or ticket instead of a single embedding of the whole file.

The app reads `.xlsx`, `.xls`, and `.csv`. You pick an existing Postgres table or create one, match spreadsheet headers to database columns, and import. Embeddings are 768-dimensional vectors from `nomic-embed-text`, stored with [pgvector](https://github.com/pgvector/pgvector).

## What you need

- [Node.js](https://nodejs.org/) 20 or newer, which includes npm
- [Docker](https://www.docker.com/products/docker-desktop/) (Docker Desktop on Mac and Windows, Docker Engine on Linux)
- [Ollama](https://ollama.com/)

Nothing leaves your computer. Postgres and the embedding model both run locally.

## Install

### 1. Node.js and npm

Download the installer from [nodejs.org](https://nodejs.org/) and install it. Check that both commands work:

```bash
node -v
npm -v
```

### 2. Docker and Postgres

Install Docker and start it. Then create a Postgres database that already includes pgvector:

```bash
docker run -d --name local-vectordb \
  -e POSTGRES_PASSWORD=postgres \
  -p 5432:5432 \
  pgvector/pgvector:pg17
```

The app expects this database at `localhost:5432` with user `postgres` and password `postgres`. Port 5432 needs to be free. If another Postgres container is stopped but still assigned to that port, start that container or stop it before running this one.

### 3. Ollama and the embedding model

Install Ollama from [ollama.com](https://ollama.com/) and leave the app running. Then download the embedding model:

```bash
ollama pull nomic-embed-text
```

### 4. This app

```bash
git clone https://github.com/HMTEUNIS/sheet-to-pgvector.git
cd sheet-to-pgvector
npm install
npm start
```

Open [http://localhost:3000](http://localhost:3000).

## Import a spreadsheet

1. Click **Re-check Connection**. Postgres, Ollama, and the embedding model should all be green.
2. Choose an existing table, or click **Create New Table**, name the columns, and save it.
3. Choose an Excel or CSV file.
4. Match each database column to a spreadsheet header. Names that already line up are selected for you. Leave a column on **Skip** to store it empty.
5. Check the preview. Each row is shown as the chunk that will be embedded.
6. Click **Embed & Import Rows into Postgres**. Empty rows are skipped.

The app adds `id`, `content`, `embedding`, and `created_at` itself. `content` is the row chunk, one line per filled column, for example:

```text
vendor: Acme Corp
amount: 1200
status: paid
```

## Optional settings

| Variable | Default |
| --- | --- |
| `DATABASE_URL` | `postgresql://postgres:postgres@localhost:5432/postgres` |
| `OLLAMA_URL` | `http://localhost:11434/api/embed` |
| `EMBED_MODEL` | `nomic-embed-text` |
| `PORT` | `3000` |

Example:

```bash
DATABASE_URL=postgresql://postgres:postgres@localhost:5432/postgres npm start
```
