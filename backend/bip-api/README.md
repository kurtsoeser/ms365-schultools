# bip-api – Bildungsportal-Proxy

Kleines Azure-Functions-Backend für MS365-Schul-Tools.

- **Jetzt:** `BIP_MODE=mock` liefert Fixture-Daten (`readorgdata` / `readuserdata_v3`-Form).
- **Später:** `BIP_MODE=live` + Basic-Auth / Partner-Key / feste Ausgangs-IP gegen `bildung.gv.at`.

## Endpoints

| Methode | Route | Zweck |
|---------|-------|--------|
| GET | `/api/bip/health` | Health + Modus |
| POST | `/api/bip/org` | Org/Klassen (`orgids`) |
| POST | `/api/bip/users` | Personen (`orgids`, `usertypes`, `timechanged`) |

Optional: Header `x-admin-key` = `BIP_ADMIN_KEY` (wenn gesetzt).

## Lokal

```bash
cd backend/bip-api
cp local.settings.example.json local.settings.json
npm install
npm start
```

Frontend: `window.ms365BipProxyBase = 'http://localhost:7071'` und Modus **Proxy** in der Bildungsportal-UI.

Private Keys und BIP-Credentials nie ins Git.
