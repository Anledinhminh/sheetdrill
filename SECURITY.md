# Security Policy

## Security Model

SheetDrill is designed as a strictly local desktop utility:

- **Loopback-Only Server:** The embedded HTTP server binds exclusively to `127.0.0.1` and never listens on external network interfaces.
- **Zero Telemetry & Offline UI:** The interface loads zero remote scripts, fonts, or CDNs and makes zero outbound network requests.
- **Restricted File Access:** The `/api/open_file` endpoint validates that requested paths resolve strictly inside the local `reports/` directory and have an `.html` extension.
- **No Registry or System Modifications:** All runtime files (`assets/templates/`, `workspace/`, `reports/`, `logs/`) remain inside the repository directory.

## Reporting a Vulnerability

If you discover a security issue (such as path traversal, unsafe file handling, or local privilege escalation), please do **not** open a public issue with exploit details. Instead, use GitHub's **Private Vulnerability Reporting** feature on the repository's *Security* tab or contact the repository maintainer directly.
