# Warehouse Operations Hub (GitHub + Cloudflare + Google Apps Script)

Naka-ayos ang repository na ito para madaling ma-upload sa GitHub at ma-import/ma-deploy sa Cloudflare Workers habang pinapanatili ang lahat ng bot at dashboard functions.

## Folder Structure

- `cloudflare-worker/src/index.js` — Cloudflare Worker entry point para sa SeaTalk event verification at pagpasa ng group chat mentions sa GAS Bridge.
- `cloudflare-worker/wrangler.toml` — Cloudflare Worker configuration para sa Git integration / deployment.
- `gas-bridge/Bridge.gs` — Google Apps Script bridge para sa queue (`BRIDGE_SHEET_ID`).
- `warehouse-hub/Code.gs` — Main Google Apps Script backend (Inbound Operations, Staff Headcount, MT Forecast, PO Forecast, Pallet Monitoring, Total Orders, at SeaTalk Bot).
- `warehouse-hub/Index.html` — Web dashboard frontend (`HtmlService`).

## Paalala sa Deployment

1. **Cloudflare Workers**: I-connect ang GitHub repository na ito sa Cloudflare Workers at itakda ang root/path sa `cloudflare-worker` (gamit ang `wrangler.toml`).
2. **Google Apps Script**: Kopyahin ang `gas-bridge/Bridge.gs` sa bridge script project, at ang `warehouse-hub/Code.gs` at `warehouse-hub/Index.html` sa main hub script project.
