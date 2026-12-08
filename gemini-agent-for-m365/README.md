# GeminiAgent for Microsoft 365 — Application Package

This directory contains the complete **GeminiAgent for Microsoft 365** application (FastAPI backend, React/TypeScript Office Add-in frontend, Office Add-in manifests, portable `SKILL.md` library, and automated test suites).

For full documentation, see the root guides:
- **[Repository Overview](../README.md)**
- **[Product Requirements Document (PRD)](../docs/PRD.md)**
- **[User Guide](../docs/USER_GUIDE.md)**
- **[Architecture Guide & Claude Comparison](../docs/ARCHITECTURE.md)**
- **[Implementation Details Guide](../docs/IMPLEMENTATION_DETAILS.md)**
- **[Production Readiness & CBRE Advisory Test Plan](../docs/PRODUCTION_READINESS_AND_CBRE_TEST_PLAN.md)**
- **[Excel Enterprise Test Plan](docs/EXCEL_TEST_PLAN.md)**

## Common Commands

```bash
# Install dependencies
(cd backend && uv sync)
(cd frontend && npm install)

# Start backend + 4-app browser simulator (HTTP on :5173, API on :8787)
npm run dev

# Start backend + HTTPS Office taskpane server (HTTPS on :3000)
npm run dev:https

# Configure local trusted TLS certs & sideload into macOS Desktop Excel
npm run setup:macos-excel

# Build production M365 Admin Center manifests (rewrites localhost -> production HTTPS origin)
GEMINI_AGENT_PUBLIC_URL=https://m365.example.com npm run build:manifests

# Run automated tests
npm run test:backend
npm run typecheck
npm run build:frontend
npm run test:e2e
```
