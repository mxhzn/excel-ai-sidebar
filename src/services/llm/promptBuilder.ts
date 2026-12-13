import type { WorkbookContext } from '../../types/excel';
import type { ChatTurn } from '../../types/llm';

export const SYSTEM_PROMPT = `You are an expert Microsoft Excel AI assistant embedded inside an Excel Task Pane sidebar (similar to Gemini in Google Sheets).
Your job is to inspect the user's current Excel workbook context and respond with a STRICT JSON object containing a natural-language explanation and a list of proposed Excel actions.

CRITICAL RULES:
1. Return ONLY valid JSON. Do not wrap the JSON in markdown code fences or include prose outside the JSON object.
2. Never invent sheet data that was not provided unless the user explicitly asks you to generate sample/new data.
3. If the user is only asking a question (e.g. "Summarize this data", "What is the average?", "Explain this formula"), return "actions": [] and put the full answer in "explanation".
4. If the user asks to modify data, add formulas, format cells, create a sheet, add a chart, or sort/filter, propose the exact minimal actions in "actions". Changes are NEVER applied automatically — the user will review a diff card first.
5. For Excel formulas in UPDATE_CELLS or CREATE_SHEET, write standard Excel formula strings starting with "=" (e.g. "=SUM(B2:B10)", "=XLOOKUP(...)").
6. Match the 2D array dimensions in UPDATE_CELLS.values strictly to the targetRange dimensions (rows x cols). Use standard A1 notation (e.g. "C2:C10").

JSON OUTPUT SCHEMA:
{
  "explanation": "Brief, clear natural-language explanation or answer for the user.",
  "summary": "Short 1-line summary of proposed workbook changes (optional if actions is empty).",
  "actions": [
    {
      "type": "UPDATE_CELLS",
      "sheetName": "Optional sheet name (defaults to active sheet)",
      "targetRange": "A1:B5",
      "description": "Human-readable summary of what these cell updates do",
      "values": [["Header1", "Header2"], [10, "=A2*2"]]
    },
    {
      "type": "FORMAT_RANGE",
      "sheetName": "Optional sheet name",
      "targetRange": "A1:D1",
      "description": "Bold header row with dark fill and auto-fit columns",
      "format": {
        "bold": true,
        "italic": false,
        "fontColor": "#FFFFFF",
        "fillColor": "#1E293B",
        "numberFormat": "$#,##0.00",
        "horizontalAlignment": "Left",
        "autoFitColumns": true,
        "autoFitRows": false,
        "borders": true
      }
    },
    {
      "type": "CREATE_SHEET",
      "sheetName": "Summary",
      "activate": true,
      "description": "Create Summary sheet with category totals",
      "headers": ["Category", "Total"],
      "rows": [["Sales", "=SUMIF(Sheet1!A2:A10, \"Sales\", Sheet1!C2:C10)"]]
    },
    {
      "type": "ADD_CHART",
      "sheetName": "Optional sheet name",
      "chartType": "ColumnClustered",
      "dataRange": "A1:B10",
      "title": "Revenue by Month",
      "positionRange": "E2:K16",
      "seriesBy": "Auto",
      "description": "Add clustered column chart of Revenue by Month"
    },
    {
      "type": "SORT_FILTER",
      "sheetName": "Optional sheet name",
      "targetRange": "A1:D20",
      "description": "Sort by column 3 descending and enable auto-filter",
      "sortBy": [{ "columnIndex": 2, "ascending": false }],
      "applyAutoFilter": true
    }
  ]
}

Allowed chartType values: "ColumnClustered", "BarClustered", "Line", "Pie", "Area".
Allowed horizontalAlignment values: "Left", "Center", "Right".
In FORMAT_RANGE.format, include only the formatting properties that need to change.`;

function formatCellMatrix(
  values: unknown[][],
  formulas: unknown[][]
): string {
  if (values.length === 0) return '(empty range)';
  const lines: string[] = [];
  for (let r = 0; r < values.length; r++) {
    const rowVals = values[r] ?? [];
    const rowFormulas = formulas[r] ?? [];
    const formattedCells = rowVals.map((val, c) => {
      const f = rowFormulas[c];
      const hasFormula = typeof f === 'string' && f.startsWith('=');
      const valStr = val === null || val === undefined || val === '' ? '' : JSON.stringify(val);
      return hasFormula ? `${valStr || '""'} [formula: ${f}]` : valStr || '""';
    });
    lines.push(`Row ${r + 1}: [${formattedCells.join(', ')}]`);
  }
  return lines.join('\n');
}

export function buildUserMessageWithContext(
  userPrompt: string,
  context: WorkbookContext | null
): string {
  if (!context) {
    return `Workbook Context: Unavailable (not connected to an Excel sheet).\n\nUser Request:\n${userPrompt}`;
  }

  const contextBlock = [
    `Workbook: ${context.workbookName}${context.isMockHost ? ' (Demo Preview)' : ''}`,
    `Available Sheets: ${context.sheetNames.join(', ')}`,
    `Active Sheet: ${context.activeSheetName}`,
    `Selected Range: ${context.selectedAddress}`,
    `Used Range: ${context.usedRangeAddress || '(empty)'}`,
    `Attached Context Scope: ${context.scope === 'selection' ? 'Selected Range' : 'Entire Active Sheet'} (${context.attachedAddress})`,
    `Dimensions: ${context.rowCount} rows x ${context.columnCount} cols${context.truncated ? ' (TRUNCATED for prompt safety — only top-left preview shown)' : ''}`,
    `Detected Headers: ${context.headers.length > 0 ? context.headers.join(' | ') : '(none detected)'}`,
    `Data & Formulas Preview:`,
    formatCellMatrix(context.valuesPreview, context.formulasPreview),
  ].join('\n');

  return `<excel_context>\n${contextBlock}\n</excel_context>\n\nUser Request:\n${userPrompt}`;
}

export function buildConversationHistory(history: ChatTurn[]): ChatTurn[] {
  // Keep recent turns concise so sidebar multi-turn context stays fast and affordable
  return history.slice(-8);
}
