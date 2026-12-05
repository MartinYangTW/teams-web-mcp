# Changelog

All notable changes are listed here. The format follows [Keep a Changelog](https://keepachangelog.com/),
and versions follow [Semantic Versioning](https://semver.org/). Before 1.0.0 anything may change.

## 0.1.0

First versioned release.

- Read-only export of a Teams chat to `messages.md`, `messages.json`, `links.json` and `attachments/`
  (inline photos, and with `--files` readable SharePoint/OneDrive files), as a CLI and a stdio MCP server.
- Large files are streamed to disk and an oversized file fails instead of being truncated.
- The token is read from an outlook-web-mcp style `token.json`; no code from that project is needed.
- `teams.py --version`; ambiguous titles and Graph errors give a clear message and exit code 1.
