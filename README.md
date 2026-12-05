# DataShadow Web — Zero-Trust Personal Data Architecture

A full-stack implementation of privacy-preserving data submission where sensitive computation runs in-browser via WebCrypto and only derived, non-reconstructable representations reach the Express + SQLite backend.

## What it demonstrates

| Requirement | Implementation |
|---|---|
| Sensitive-field classification | Real-time regex + heuristic classifier (HIGH / MEDIUM / LOW) |
| Local computation | HMAC-SHA256, age-bracket derivation, credit/income tier bucketing — all via WebCrypto |
| Remote computation | Simulated server call receives only derived representations |
| Automatic routing | Each field routes itself based on sensitivity class |
| Data minimization | Payload builder strips raw sensitive values before transmission |
| Restricted connectivity | Toggle online / restricted / offline — pipeline adapts each time |
| Results without raw data | ZK-style commitments let the server verify claims without seeing raw values |

## Architecture

```
Browser
│
├── Classifier        — assigns HIGH / MEDIUM / LOW to each field
├── Router            — HIGH → local-only, MEDIUM → transform then send, LOW → pass-through
├── Local Compute     — WebCrypto HMAC, age-range, credit bracket, income tier
├── Leak Verifier     — scans outgoing payload for raw sensitive strings
└── Payload Builder   — assembles minimized JSON for server
        │
        ▼ (derived representations only)
Server receives:  age_bracket, credit_tier, income_tier, email_domain, HMAC commitments
Server never sees: DOB, SSN, credit score, raw income, raw email
```

## Tabs

- **Demo Form** — submit a profile; watch classification + processing log live
- **Classifier** — type any field name or value and see sensitivity + route in real time
- **Pipeline** — animated step-by-step view of the zero-trust pipeline
- **Commitments** — generate range, bucket, age, or hash commitments with per-session nonces
- **Vault & Offline Queue** — AES-256-GCM local vault + encrypted offline/restricted queue that auto-syncs when online
- **Server & Breach Sim** — inspect SQLite records, audit log, verify session tokens, and simulate a DB breach

## Running

```bash
npm install
npm start
# Open http://127.0.0.1:3000/index.html
```
