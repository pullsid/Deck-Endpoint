# caden-prod

Production service scaffold. No application logic yet — this is a skeleton to
build on.

## Requirements

- Node.js 20 or newer (see `.nvmrc`)

## Getting started

```bash
npm install       # no dependencies yet, but sets up the lockfile
cp .env.example .env
npm start
```

The server listens on `PORT` (default `3000`) and serves a single route:

```bash
curl http://localhost:3000/health
# {"status":"ok"}
```

## Scripts

| Script        | Purpose                                  |
| ------------- | ---------------------------------------- |
| `npm start`   | Run the service                          |
| `npm run dev` | Run with `--watch` for local development |
| `npm test`    | Run the test suite (`node --test`)       |

## Layout

```
src/index.js        entry point — replace the handler with the real app
test/health.test.js smoke tests
.env.example        template for local environment variables
```

## Configuration

| Variable   | Default       | Purpose               |
| ---------- | ------------- | --------------------- |
| `NODE_ENV` | `development` | Runtime mode          |
| `PORT`     | `3000`        | Port the server binds |

Copy `.env.example` to `.env` for local use. `.env` is gitignored — keep real
secrets out of version control.
