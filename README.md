# AI Helper for Excel

A local, cross-platform Microsoft Excel Task Pane Add-in built with **Office.js**, **React**, **TypeScript**, **Tailwind CSS**, and **Vite**. It brings a Gemini-in-Sheets style AI sidebar directly into Excel with support for **Google Gemini**, **Anthropic Claude**, and **OpenAI ChatGPT**, built around a strict **Propose → Review → Approve** execution flow.

## Key Features

- **Bring Your Own Key (100% Local)**: API keys and preferences are stored locally in `localStorage` and `Office.context.document.settings`—never hardcoded or sent to any third-party backend.
- **Multi-Provider & Model Switcher**:
  - **Google Gemini**: `gemini-4-hydrogen`, `gemini-4-neon`, `gemini-4-carbon`, `gemini-3.5-flash-lite` (plus live-fetched models from your API key)
  - **Anthropic Claude**: `claude-sonnet-5-5`, `claude-opus-5-5`, `claude-haiku-5-5`, `claude-fable-5-2` (plus live-fetched models)
  - **OpenAI ChatGPT**: `gpt-6.2-sol`, `gpt-6.3-astra`, `gpt-6.1-terra`, `gpt-5.6`, `gpt-4.1`, `o3-mini` (plus live-fetched models)
- **First-Run Onboarding & Settings Modal**: Guided first-load setup plus a Settings drawer (gear icon) to switch your default provider, manage keys, and test connections live.
- **Propose → Review → Approve Safety Flow**:
  1. Reads the active Excel selection or entire active sheet (safely truncated for huge sheets).
  2. Prompts the LLM for a strict JSON action plan (`UPDATE_CELLS`, `FORMAT_RANGE`, `CREATE_SHEET`, `ADD_CHART`, `SORT_FILTER`).
  3. Renders a **Proposed Changes Card** with exact cell ranges and before/after diffs before modifying the workbook.
  4. Executes batched `Excel.run` mutations only after clicking **Approve & Apply**, and keeps an in-memory snapshot for **Revert Last Change**.
- **CORS Ready**: Calls Google AI Studio (`x-goog-api-key`), Anthropic (`anthropic-dangerous-direct-browser-access: true`), and OpenAI directly from the browser/WebView, with an optional Vite local proxy (`/__proxy/*`) toggle in Settings for restricted local dev networks.

## Prerequisites

- **Node.js 20+** and **npm**
- **Microsoft Excel** (Windows Desktop, macOS Desktop, or Excel on the web)

## Local Development Setup

1. **Install dependencies**:

   ```bash
   npm install
   ```

2. **Install trusted local HTTPS certificates** (required by Excel task panes):

   ```bash
   npm run certs
   ```

   *(This runs `npx office-addin-dev-certs install --machine` and stores certs in `~/.office-addin-dev-certs/`.)*

3. **Start the local HTTPS dev server** (`https://localhost:3000`):

   ```bash
   npm run dev
   ```

4. **Validate the add-in manifest** (optional check):

   ```bash
   npm run validate
   ```

## Sideloading into Microsoft Excel

### Windows (Excel Desktop)

1. Ensure `npm run dev` is running at `https://localhost:3000`.
2. Create or pick a local folder (e.g. `C:\ExcelAddins`) and copy `manifest.xml` into it.
3. Right-click the folder → **Properties** → **Sharing** tab → **Share...** (share with your Windows user account) and copy the network path (e.g. `\\YOUR-PC\ExcelAddins`).
4. Open Excel → **File** → **Options** → **Trust Center** → **Trust Center Settings...** → **Trusted Add-in Catalogs**.
5. Paste the network path into **Catalog Url**, click **Add catalog**, check **Show in Menu**, and click **OK**.
6. Restart Excel, go to **Home** (or **Insert**) → **Add-ins** → **Shared Folder**, and select **AI Helper for Excel**.
7. Click **AI Assistant** in the **Home** tab ribbon to open the sidebar.

### macOS (Excel Desktop)

1. Ensure `npm run dev` is running at `https://localhost:3000`.
2. Open Finder and press **Cmd + Shift + G**, then navigate to:
   `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef`
   *(Create the `wef` folder if it does not exist.)*
3. Copy `manifest.xml` into that `wef` folder.
4. Restart Microsoft Excel, open a workbook, and go to **Home** → **Add-ins** → **Developer Add-ins** → **AI Helper for Excel**.
5. Click **AI Assistant** in the **Home** tab ribbon to open the sidebar.

### Excel on the Web

1. Ensure `npm run dev` is running at `https://localhost:3000` (accept the local dev certificate in your browser first by visiting `https://localhost:3000`).
2. Open a workbook at [excel.new](https://excel.new).
3. Go to **Home** → **Add-ins** → **More Add-ins** → **MY ADD-INS** → **Upload My Add-in**, and upload `manifest.xml`.

## Project Structure

```text
├── manifest.xml                       # Office Task Pane Add-in manifest
├── public/assets/                     # Add-in ribbon icons (16, 32, 64, 80 px)
├── src/
│   ├── components/
│   │   ├── ChatPane.tsx               # Scrollable chat, quick chips, context toggle
│   │   ├── OnboardingModal.tsx        # First-run provider & API key modal
│   │   ├── ProposalCard.tsx           # Before/after diff preview & approval buttons
│   │   ├── SettingsModal.tsx          # Multi-provider keys & connection tester
│   │   └── TopHeader.tsx              # Provider/model switcher, context badge, undo
│   ├── services/
│   │   ├── excel/
│   │   │   ├── excelBridge.ts         # Office.js read/diff/apply/revert bridge
│   │   │   └── rangeUtils.ts          # A1 range parsing & matrix helpers
│   │   ├── llm/
│   │   │   ├── jsonParser.ts          # Strict ProposalPlan JSON parser & validator
│   │   │   ├── promptBuilder.ts       # System prompt & context serializer
│   │   │   └── providers.ts           # Gemini, Claude, OpenAI unified client
│   │   └── storage/
│   │       └── settingsStorage.ts     # localStorage + Office settings persistence
│   ├── types/                         # TypeScript definitions
│   ├── App.tsx
│   ├── index.css
│   └── main.tsx
├── tsconfig.json
└── vite.config.ts                     # HTTPS dev server + optional local CORS proxy
```

## Verification Commands

- `npm run typecheck` — TypeScript strict check (`tsc --noEmit`)
- `npm run build` — Type-check and production bundle (`dist/`)
- `npm run validate` — Validate `manifest.xml` against Microsoft's Office Add-in schema
