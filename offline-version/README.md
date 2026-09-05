# Tea House offline version

This directory is independent of the original application at repository root. Use the offline-version branch for a NEW Cloudflare Pages project. Do not change the old project's production branch or domain.

Cloudflare Pages settings:
- Production branch: offline-version
- Root directory: offline-version
- Build command: npm run build
- Build output directory: dist
- Node.js: 22

First open needs a working connection. On iPhone, add to Home Screen, open from the icon online and wait for offline readiness, then verify in airplane mode. Export JSON on the old Safari site first; import it in the new app and compare records. Data is stored locally and does not automatically transfer between origins.

The source includes Excel notes fixes and validated import of legacy version 8.0 JSON. No real ledger data is included.
