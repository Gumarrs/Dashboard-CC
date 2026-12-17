# Cost Control Dashboard (`Dashboard-CC`)

Centralized **Cost Control Operations & Audit Suite** unifying all six standalone Google Apps Script tools (`CAR`, `SR`, `PAC`, `RMD`, `RTA`, `ARFI`) into a single workspace without altering any business logic, formulas, sheet schemas, function signatures, or Spreadsheet/Drive IDs.

## Project Structure

```text
COST-CONTROL-DASHBOARD/
├── Code.gs               # Single GAS doGet(e) & include(filename) entrypoint
├── Config.gs             # Global registry, categories, and preserved Drive/Sheet IDs
├── Router.gs             # Bootstrap metadata & page routing helper
├── Modules/
│   ├── CAR.gs            # Comprehensive Anomaly Review (isolated CAR_Module)
│   ├── SR.gs             # Weekly Statement Generator (isolated SR_Module)
│   ├── PAC.gs            # Petty Cash Analytics & Control (isolated PAC_Module)
│   ├── RMD.gs            # Raw Material Diagnostic (isolated RMD_Module)
│   ├── RTA.gs            # Return Tracking & Approval (isolated RTA_Module)
│   └── ARFI.gs           # Auto Recap Findings Identification + Quick Adjust (isolated ARFI_Module)
├── Views/
│   ├── Index.html        # Unified HTML5 dashboard entry shell
│   ├── Layout.html       # Top header, breadcrumb, global search trigger, theme toggle
│   ├── Sidebar.html      # Collapsible categorized sidebar + favorites
│   ├── Dashboard.html    # Bento Grid overview, category filter, recent activities
│   └── Components.html   # Dedicated workspaces & templates for all 6 tools (no iframes)
└── Assets/
    ├── CSS.html          # Light & Dark Enterprise Dashboard theme (Inter, Navy/Cyan/Blue)
    └── JS.html           # Router, Shadow DOM tool mounter, dual-mode RPC bridge
```

## Preserved Google Drive & Spreadsheet IDs (Unchanged)

- **Data Analysis Root (`CAR`, `SR`, `ARFI`)**: `1d6SIwk4rwlt5YeaQO-AVJEeni0y6Z3YB`
- **Finding Root (`SR`, `ARFI`)**: `1nSNdRVzE58lvDUgxU0iDFVWhW3DaUI-v`
- **SR Logo Folder**: `1hBk4y9QBeW9YkpbPK-pogoH3AZki7Qib`
- **PAC Petty Cash Folder**: `16K8_7r8BsbgOkNKIP5BkfbwQzo757HsK`
- **RMD Source `.xlsx`**: `1UAQ6Me5fH8KjErPmBmboeEAlfKvZVRT5` (skipped tabs: `Laporan_Cek`, `Riwayat_Item`)
- **RTA Spreadsheet (`RETUR BUAH`)**: `1_xUcuuOPpNw6C8pwDQPsGrA8da_YTN5w-LglC6wrWvc`
- **CAR WhatsApp Recipient**: `6289656676683`

## Integration Architecture Notes

1. **Zero Logic Drift**: Every `.gs` module retains its original algorithms, thresholds, formulas, and public `google.script.run` function signatures verbatim inside an isolated IIFE namespace (`CAR_Module`, `SR_Module`, `PAC_Module`, `RMD_Module`, `RTA_Module`, `ARFI_Module`), eliminating cross-module naming collisions (e.g., `CONFIG`, `lookupItemPrice`, `analyzeVarianceUsage`).
2. **Zero-`<iframe>` UI Isolation**: All six original UIs mount inside dedicated Shadow DOM containers (`Views/Components.html` + `Assets/JS.html`) with scoped CSS and scoped `document`/`window` proxies so internal DOM IDs, themes (`data-theme`), and inline event handlers work identically without CSS or global variable leaks.
3. **Dual-Mode Runtime**: Runs natively in Google Apps Script (`COST-CONTROL-DASHBOARD/`) or locally via Node.js/Express (`server.ts` + `src/gas-vm.ts` + `src/mock-drive-sheets.ts` on port `3000`).

## Local Preview Commands

```bash
npm install
npm run dev      # Starts Express + GAS Sandbox on http://localhost:3000
npm run lint     # TypeScript check
npm run build    # Compiles TypeScript to dist/
```
