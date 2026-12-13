# AI Helper for Excel

A free, local-first Microsoft Excel Task Pane Add-in built with **Office.js**, **React**, **TypeScript**, **Tailwind CSS**, and **Vite**. It brings a Gemini-in-Sheets style AI sidebar into Excel with support for **Google Gemini (Free Tier)**, **OpenRouter (`:free` models)**, **Local Ollama (100% Free & Offline)**, **Anthropic Claude**, and **OpenAI ChatGPT**, built around a strict **Propose → Review → Approve** workflow.

## Key Features

- **100% Client-Side & Private**: API keys, Ollama URLs, and model settings are stored locally in `localStorage` and `Office.context.document.settings`—never hardcoded or sent to any intermediary backend.
- **Free & Local AI Support**:
  - **Google Gemini (Free Tier Available)**: `gemini-4-hydrogen`, `gemini-4-neon`, `gemini-4-carbon`, `gemini-3.5-flash-lite` + live `/models` sync.
  - **OpenRouter (Free Tier Available)**: `openrouter/free`, `google/gemini-2.0-flash-exp:free`, `meta-llama/llama-3.3-70b-instruct:free`, `qwen/qwen-2.5-72b-instruct:free` + custom slug support.
  - **Ollama (100% Free & Offline)**: Connects to your local `http://localhost:11434` instance with automatic `GET /api/tags` model discovery (`llama3.2`, `qwen2.5-coder`, `gemma3`, or any installed model).
  - **Anthropic Claude & OpenAI ChatGPT**: Latest `claude-sonnet-5-5` / `claude-opus-5-5` and `gpt-6.2-sol` / `gpt-6.3-astra` / `o3-mini` + live `/models` sync.
- **Propose → Review → Approve Safety Flow**:
  1. Reads the active Excel selection or entire active sheet (safely truncated for huge sheets).
  2. Prompts the selected AI for a strict JSON action plan (`UPDATE_CELLS`, `FORMAT_RANGE`, `CREATE_SHEET`, `ADD_CHART`, `SORT_FILTER`).
  3. Shows a **Proposed Changes Card** with exact cell ranges and before/after diffs before modifying anything.
  4. Executes batched `Excel.run` edits only after clicking **Approve & Apply**, and keeps a snapshot for **Revert Last Change**.

---

## Zero-Install Quick Start (No Node.js, Certificates, or Build Needed)

The web app is already hosted over HTTPS at `https://mxhzn.github.io/excel-ai-sidebar/`. You do **not** need Node.js, SSL certificates, or any zip files from GitHub Actions—just download `manifest.prod.xml` and sideload it into Excel in **3 steps**:

- **Direct Download (1-Click)**: [Download `manifest.prod.xml`](https://raw.githubusercontent.com/mxhzn/excel-ai-sidebar/main/manifest.prod.xml) *(right-click → **Save Link As...** if it opens in browser)*
- **Releases Page**: [Latest GitHub Release (`manifest.prod.xml` asset)](https://github.com/mxhzn/excel-ai-sidebar/releases/latest)

1. **Save `manifest.prod.xml`** using either the direct download link or the [GitHub Releases](https://github.com/mxhzn/excel-ai-sidebar/releases/latest) page above (ensure the file is saved as `manifest.prod.xml`).
2. **Sideload `manifest.prod.xml` into Excel**:
   - **Excel on the Web (Fastest)**: Open [excel.new](https://excel.new) → **Home** → **Add-ins** → **More Add-ins** → **MY ADD-INS** → **Upload My Add-in** → select `manifest.prod.xml`.
   - **Windows Excel Desktop**: Place `manifest.prod.xml` in a shared folder (e.g. `\\YOUR-PC\ExcelAddins`), add that network path under **File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs** (check **Show in Menu**), restart Excel, then go to **Home → Add-ins → Shared Folder**.
   - **Mac Excel Desktop**: In Finder press **Cmd + Shift + G**, open `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef`, copy `manifest.prod.xml` inside, restart Excel, and open **Home → Add-ins → Developer Add-ins**.
3. **Start Using It**: Click **AI Assistant** on the **Home** ribbon tab and choose a free or paid AI provider in the 1-minute onboarding screen.

### Using Free AI Providers

- **Google Gemini (Free)**: Click the link in Onboarding/Settings to open [Google AI Studio](https://aistudio.google.com/apikey), sign in with your Google account, and click **Create API Key** (no credit card required).
- **OpenRouter (`:free` models)**: Create a free key at [openrouter.ai/keys](https://openrouter.ai/keys) — models ending in `:free` and `openrouter/free` require zero credits.
- **Local Ollama (Offline)**: Install [Ollama](https://ollama.com/download), set `OLLAMA_ORIGINS=*` in your environment variables, restart Ollama, then click **Fetch Local Models** inside the add-in.

---

## Local Development Setup (Optional)

If you want to modify the add-in locally against `https://localhost:3000`:

```bash
npm install
npm run certs       # Installs trusted local HTTPS certs in ~/.office-addin-dev-certs
npm run dev         # Starts Vite HTTPS dev server on https://localhost:3000
npm run sideload    # Registers manifest.xml and launches Excel Desktop (Windows/Mac)
```

### Verification Commands

- `npm run typecheck` — Run TypeScript strict type-checking (`tsc --noEmit`)
- `npm run build` — Type-check and build relative-path production bundle into `dist/`
- `npm run validate` — Validate local `manifest.xml`
- `npm run validate:prod` — Validate production `manifest.prod.xml`

---

## License

This project is licensed under the **MIT License** — see the [LICENSE](./LICENSE) file for details. Attribution (`Copyright (c) 2026 Muhsin Ibrahim (@mxhzn)`) must be retained in any copies or substantial portions of the software.
