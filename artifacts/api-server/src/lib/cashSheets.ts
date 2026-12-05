import { ReplitConnectors } from "@replit/connectors-sdk";
import { and, eq, isNotNull } from "drizzle-orm";
import { appSettingsTable, db, type AppSetting } from "@workspace/db";
import type { CashLogEntryInput } from "@workspace/api-zod";

const connectors = new ReplitConnectors();
const DEFAULT_RATES = {
  usd: 162.49,
  euro: 188.03,
  pound: 216.63,
  cad: 115.76,
  dirham: 44.72,
  rial: 44.06,
};
const STAFF_OPTIONS = [
  "Aster",
  "Haimi",
  "Rediet",
  "Tsega",
  "Kedja",
  "Etenesh",
  "Mulat",
  "Yeti",
  "None",
] as const;
const SHIFT_OPTIONS = ["S1", "S2", "S3", "None"] as const;
const FORMULA_COLUMNS = ["G", "I", "K", "M", "O", "Q", "T", "W", "X"] as const;

const headers = [
  "Date",
  "Staff",
  "Shift",
  "Z-No",
  "Z-Report",
  "USD_Qty",
  "USD_Birr (Auto)",
  "Euro_Qty",
  "Euro_Birr (Auto)",
  "Pound_Qty",
  "Pound_Birr (Auto)",
  "CAD_Qty",
  "CAD_Birr (Auto)",
  "Dirham_Qty",
  "Dirham_Birr (Auto)",
  "Rial_Qty",
  "Rial_Birr (Auto)",
  "Birr_Cash",
  "POS_USD_Qty",
  "POS_USD_Birr (Auto)",
  "POS_Birr",
  "MB",
  "Grand_Total (Auto)",
  "Shortage/Over (Auto)",
  "Entry ID",
  "Created By",
];

export type ExchangeRates = typeof DEFAULT_RATES;

export type CashLogEntry = CashLogEntryInput & {
  id: string;
  usdBirr: number;
  euroBirr: number;
  poundBirr: number;
  cadBirr: number;
  dirhamBirr: number;
  rialBirr: number;
  posUsdBirr: number;
  grandTotal: number;
  shortageOver: number;
  createdBy: string;
};

type StoredRow = { entry: CashLogEntry; rowNumber: number };

async function requestSheets<T>(
  path: string,
  method = "GET",
  body?: unknown,
): Promise<T> {
  const response = await connectors.proxy("google-sheet", path, {
    method,
    headers: body === undefined ? undefined : { "Content-Type": "application/json" },
    body,
  });
  const responseText = await response.text();
  if (!response.ok) {
    throw new Error(
      `Google Sheets request failed (${response.status}): ${responseText.slice(0, 500)}`,
    );
  }
  return (responseText ? JSON.parse(responseText) : {}) as T;
}

function formulasForRow(row: number): Record<(typeof FORMULA_COLUMNS)[number], string> {
  return {
    G: `=IF(F${row}="","",F${row}*Rates!$B$2)`,
    I: `=IF(H${row}="","",H${row}*Rates!$B$3)`,
    K: `=IF(J${row}="","",J${row}*Rates!$B$4)`,
    M: `=IF(L${row}="","",L${row}*Rates!$B$5)`,
    O: `=IF(N${row}="","",N${row}*Rates!$B$6)`,
    Q: `=IF(P${row}="","",P${row}*Rates!$B$7)`,
    T: `=IF(S${row}="","",S${row}*Rates!$B$2)`,
    W: `=IF(A${row}="","",SUM(G${row},I${row},K${row},M${row},O${row},Q${row},R${row},T${row},U${row},V${row}))`,
    X: `=IF(A${row}="","",W${row}-E${row})`,
  };
}

function formulaRangesThrough(lastRow: number) {
  return FORMULA_COLUMNS.map((column) => ({
    range: `'Daily Log'!${column}2:${column}${lastRow}`,
    values: Array.from({ length: lastRow - 1 }, (_, index) => [
      formulasForRow(index + 2)[column],
    ]),
  }));
}

function validationRequests(sheetId: number) {
  return [
    {
      startColumnIndex: 1,
      endColumnIndex: 2,
      values: STAFF_OPTIONS,
      inputMessage: "Select a cashier from the staff list.",
    },
    {
      startColumnIndex: 2,
      endColumnIndex: 3,
      values: SHIFT_OPTIONS,
      inputMessage: "Select a shift.",
    },
  ].map(({ startColumnIndex, endColumnIndex, values, inputMessage }) => ({
    setDataValidation: {
      range: {
        sheetId,
        startRowIndex: 1,
        endRowIndex: 5000,
        startColumnIndex,
        endColumnIndex,
      },
      rule: {
        condition: {
          type: "ONE_OF_LIST",
          values: values.map((value) => ({ userEnteredValue: value })),
        },
        inputMessage,
        strict: true,
        showCustomUi: true,
      },
    },
  }));
}

async function restoreSheetFormulas(
  spreadsheetId: string,
  dailyLogSheetId: number,
): Promise<void> {
  const currentRows = await requestSheets<{ values?: unknown[][] }>(
    `/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${encodeURIComponent("'Daily Log'!A2:Z")}?valueRenderOption=FORMATTED_VALUE`,
  );
  const inputColumns = [0, 1, 2, 3, 4, 5, 7, 9, 11, 13, 15, 17, 18, 20, 21];
  const lastDataRow = (currentRows.values ?? []).reduce((lastRow, row, index) => {
    const hasEntryData = inputColumns.some((column) => String(row[column] ?? "").trim() !== "");
    return hasEntryData ? Math.max(lastRow, index + 2) : lastRow;
  }, 1);
  const lastFormulaRow = Math.max(401, lastDataRow);

  await requestSheets(
    `/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values:batchClear`,
    "POST",
    {
      ranges: FORMULA_COLUMNS.map((column) => `'Daily Log'!${column}2:${column}`),
    },
  );
  await requestSheets(
    `/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values:batchUpdate`,
    "POST",
    {
      valueInputOption: "USER_ENTERED",
      data: formulaRangesThrough(lastFormulaRow),
    },
  );
  await requestSheets(
    `/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
    "POST",
    { requests: validationRequests(dailyLogSheetId) },
  );
}

export async function getAppSetting(): Promise<AppSetting | null> {
  const [setting] = await db.select().from(appSettingsTable).limit(1);
  return setting ?? null;
}

export async function getConnectedSetting(): Promise<AppSetting | null> {
  const [setting] = await db
    .select()
    .from(appSettingsTable)
    .where(and(isNotNull(appSettingsTable.spreadsheetId), isNotNull(appSettingsTable.dailyLogSheetId)))
    .limit(1);
  return setting ?? null;
}

export async function createWorkbook(): Promise<{
  spreadsheetId: string;
  spreadsheetUrl: string;
}> {
  const existing = await getConnectedSetting();
  if (existing?.spreadsheetId && existing.spreadsheetUrl) {
    await restoreSheetFormulas(
      existing.spreadsheetId,
      Number(existing.dailyLogSheetId),
    );
    return {
      spreadsheetId: existing.spreadsheetId,
      spreadsheetUrl: existing.spreadsheetUrl,
    };
  }

  const spreadsheet = await requestSheets<{
    spreadsheetId: string;
    spreadsheetUrl: string;
    sheets: { properties: { sheetId: number; title: string } }[];
  }>("/v4/spreadsheets", "POST", {
    properties: {
      title: "Daily Cash Log",
      locale: "en_US",
      timeZone: "Africa/Nairobi",
    },
    sheets: [
      {
        properties: {
          title: "Daily Log",
          gridProperties: { frozenRowCount: 1, hideGridlines: true },
        },
      },
      {
        properties: {
          title: "Rates",
          gridProperties: { frozenRowCount: 1, hideGridlines: true },
        },
      },
      {
        properties: {
          title: "Daily Summary",
          gridProperties: { frozenRowCount: 1, hideGridlines: true },
        },
      },
    ],
  });

  const dailyLogSheetId = spreadsheet.sheets.find(
    (sheet) => sheet.properties.title === "Daily Log",
  )?.properties.sheetId;
  if (dailyLogSheetId === undefined) {
    throw new Error("Google Sheets did not create the Daily Log tab.");
  }

  await requestSheets(
    `/v4/spreadsheets/${encodeURIComponent(spreadsheet.spreadsheetId)}/values:batchUpdate`,
    "POST",
    {
      valueInputOption: "USER_ENTERED",
      data: [
        { range: "'Daily Log'!A1:Z1", values: [headers] },
        ...formulaRangesThrough(401),
        {
          range: "'Rates'!A1:B7",
          values: [
            ["Currency", "Daily Rate (Birr)"],
            ["USD", DEFAULT_RATES.usd],
            ["Euro", DEFAULT_RATES.euro],
            ["Pound", DEFAULT_RATES.pound],
            ["CAD", DEFAULT_RATES.cad],
            ["Dirham", DEFAULT_RATES.dirham],
            ["Rial", DEFAULT_RATES.rial],
          ],
        },
        {
          range: "'Daily Summary'!A1:F1",
          values: [
            [
              "Date",
              "Total Cash (Birr)",
              "Total MB",
              "Total POS (Birr)",
              "Total Sales",
              "Total Shortage/Over",
            ],
          ],
        },
        {
          range: "'Daily Summary'!A2",
          values: [
            [
              '=IFERROR(SORT(UNIQUE(FILTER(\'Daily Log\'!A2:A,\'Daily Log\'!A2:A<>""))),"")',
            ],
          ],
        },
        {
          range: "'Daily Summary'!B2:F2",
          values: [
            [
              '=MAP(A2:A,LAMBDA(d,IF(d="","",SUMIF(\'Daily Log\'!A:A,d,\'Daily Log\'!G:G)+SUMIF(\'Daily Log\'!A:A,d,\'Daily Log\'!I:I)+SUMIF(\'Daily Log\'!A:A,d,\'Daily Log\'!K:K)+SUMIF(\'Daily Log\'!A:A,d,\'Daily Log\'!M:M)+SUMIF(\'Daily Log\'!A:A,d,\'Daily Log\'!O:O)+SUMIF(\'Daily Log\'!A:A,d,\'Daily Log\'!Q:Q)+SUMIF(\'Daily Log\'!A:A,d,\'Daily Log\'!R:R))))',
              '=MAP(A2:A,LAMBDA(d,IF(d="","",SUMIF(\'Daily Log\'!A:A,d,\'Daily Log\'!V:V))))',
              '=MAP(A2:A,LAMBDA(d,IF(d="","",SUMIF(\'Daily Log\'!A:A,d,\'Daily Log\'!T:T)+SUMIF(\'Daily Log\'!A:A,d,\'Daily Log\'!U:U))))',
              '=MAP(A2:A,LAMBDA(d,IF(d="","",SUMIF(\'Daily Log\'!A:A,d,\'Daily Log\'!W:W))))',
              '=MAP(A2:A,LAMBDA(d,IF(d="","",SUMIF(\'Daily Log\'!A:A,d,\'Daily Log\'!X:X))))',
            ],
          ],
        },
      ],
    },
  );

  await requestSheets(
    `/v4/spreadsheets/${encodeURIComponent(spreadsheet.spreadsheetId)}:batchUpdate`,
    "POST",
    {
      requests: [
        {
          repeatCell: {
            range: { sheetId: dailyLogSheetId, startRowIndex: 1, endRowIndex: 5000, startColumnIndex: 0, endColumnIndex: 1 },
            cell: { userEnteredFormat: { numberFormat: { type: "DATE", pattern: "yyyy-mm-dd" } } },
            fields: "userEnteredFormat.numberFormat",
          },
        },
        {
          updateDimensionProperties: {
            range: { sheetId: dailyLogSheetId, dimension: "COLUMNS", startIndex: 24, endIndex: 26 },
            properties: { hiddenByUser: true },
            fields: "hiddenByUser",
          },
        },
        ...validationRequests(dailyLogSheetId),
      ],
    },
  );

  await db
    .insert(appSettingsTable)
    .values({
      id: "00000000-0000-4000-8000-000000000001",
      spreadsheetId: spreadsheet.spreadsheetId,
      spreadsheetUrl: spreadsheet.spreadsheetUrl,
      dailyLogSheetId: String(dailyLogSheetId),
      configuredAt: new Date(),
      updatedAt: new Date(),
    })
    .onConflictDoUpdate({
      target: appSettingsTable.id,
      set: {
        spreadsheetId: spreadsheet.spreadsheetId,
        spreadsheetUrl: spreadsheet.spreadsheetUrl,
        dailyLogSheetId: String(dailyLogSheetId),
        configuredAt: new Date(),
        updatedAt: new Date(),
      },
    });

  return {
    spreadsheetId: spreadsheet.spreadsheetId,
    spreadsheetUrl: spreadsheet.spreadsheetUrl,
  };
}

export async function getExchangeRates(): Promise<ExchangeRates> {
  const setting = await getConnectedSetting();
  if (!setting?.spreadsheetId) return DEFAULT_RATES;

  const result = await requestSheets<{ values?: unknown[][] }>(
    `/v4/spreadsheets/${encodeURIComponent(setting.spreadsheetId)}/values/${encodeURIComponent("'Rates'!B2:B7")}?valueRenderOption=UNFORMATTED_VALUE`,
  );
  const values = result.values?.map((row) => numberValue(row[0])) ?? [];
  return {
    usd: values[0] || DEFAULT_RATES.usd,
    euro: values[1] || DEFAULT_RATES.euro,
    pound: values[2] || DEFAULT_RATES.pound,
    cad: values[3] || DEFAULT_RATES.cad,
    dirham: values[4] || DEFAULT_RATES.dirham,
    rial: values[5] || DEFAULT_RATES.rial,
  };
}

export async function updateExchangeRates(rates: ExchangeRates): Promise<void> {
  const setting = await getConnectedSetting();
  if (!setting?.spreadsheetId) {
    throw new Error("Create the Google Sheet before changing exchange rates.");
  }
  await requestSheets(
    `/v4/spreadsheets/${encodeURIComponent(setting.spreadsheetId)}/values/${encodeURIComponent("'Rates'!B2:B7")}?valueInputOption=RAW`,
    "PUT",
    { majorDimension: "ROWS", values: [[rates.usd], [rates.euro], [rates.pound], [rates.cad], [rates.dirham], [rates.rial]] },
  );
}

export async function listStoredEntries(): Promise<StoredRow[]> {
  const setting = await getConnectedSetting();
  if (!setting?.spreadsheetId) return [];
  const [result, rates] = await Promise.all([
    requestSheets<{ values?: unknown[][] }>(
      `/v4/spreadsheets/${encodeURIComponent(setting.spreadsheetId)}/values/${encodeURIComponent("'Daily Log'!A2:Z")}?valueRenderOption=FORMATTED_VALUE`,
    ),
    getExchangeRates(),
  ]);
  return (result.values ?? [])
    .map((row, index) => parseRow(row, index + 2, rates))
    .filter((row): row is StoredRow => row !== null);
}

export async function appendEntry(
  input: CashLogEntryInput,
  createdBy: string,
): Promise<CashLogEntry> {
  const setting = await getConnectedSetting();
  if (!setting?.spreadsheetId) {
    throw new Error("Create the Google Sheet before entering records.");
  }
  const rates = await getExchangeRates();
  const id = crypto.randomUUID();
  const row = rowFromInput(input, id, createdBy);
  const result = await requestSheets<{
    updates?: { updatedRange?: string };
  }>(
    `/v4/spreadsheets/${encodeURIComponent(setting.spreadsheetId)}/values/${encodeURIComponent("'Daily Log'!A:Z")}:append?valueInputOption=USER_ENTERED&insertDataOption=INSERT_ROWS`,
    "POST",
    { majorDimension: "ROWS", values: [row] },
  );
  const appendedRow = result.updates?.updatedRange?.match(/![A-Z]+(\d+):/i)?.[1];
  if (!appendedRow) {
    throw new Error("Google Sheets did not return the appended row number.");
  }
  await writeRowFormulas(setting.spreadsheetId, Number(appendedRow));
  return calculateEntry(input, id, createdBy, rates);
}

export async function updateEntry(
  id: string,
  input: CashLogEntryInput,
): Promise<CashLogEntry | null> {
  const setting = await getConnectedSetting();
  if (!setting?.spreadsheetId) return null;
  const rows = await listStoredEntries();
  const stored = rows.find((row) => row.entry.id === id);
  if (!stored) return null;
  const row = rowFromInput(input, id, stored.entry.createdBy, stored.rowNumber);
  await requestSheets(
    `/v4/spreadsheets/${encodeURIComponent(setting.spreadsheetId)}/values/${encodeURIComponent(`'Daily Log'!A${stored.rowNumber}:Z${stored.rowNumber}`)}?valueInputOption=USER_ENTERED`,
    "PUT",
    { majorDimension: "ROWS", values: [row] },
  );
  return calculateEntry(input, id, stored.entry.createdBy, await getExchangeRates());
}

export async function removeEntry(id: string): Promise<boolean> {
  const setting = await getConnectedSetting();
  if (!setting?.spreadsheetId || !setting.dailyLogSheetId) return false;
  const rows = await listStoredEntries();
  const stored = rows.find((row) => row.entry.id === id);
  if (!stored) return false;
  await requestSheets(
    `/v4/spreadsheets/${encodeURIComponent(setting.spreadsheetId)}:batchUpdate`,
    "POST",
    {
      requests: [
        {
          deleteDimension: {
            range: {
              sheetId: Number(setting.dailyLogSheetId),
              dimension: "ROWS",
              startIndex: stored.rowNumber - 1,
              endIndex: stored.rowNumber,
            },
          },
        },
      ],
    },
  );
  return true;
}

async function writeRowFormulas(spreadsheetId: string, rowNumber: number): Promise<void> {
  const formulas = formulasForRow(rowNumber);
  await requestSheets(
    `/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values:batchUpdate`,
    "POST",
    {
      valueInputOption: "USER_ENTERED",
      data: FORMULA_COLUMNS.map((column) => ({
        range: `'Daily Log'!${column}${rowNumber}`,
        values: [[formulas[column]]],
      })),
    },
  );
}

function rowFromInput(
  input: CashLogEntryInput,
  id: string,
  createdBy: string,
  rowNumber?: number,
): unknown[] {
  const formulas = rowNumber ? formulasForRow(rowNumber) : null;
  return [
    dateKey(input.date),
    safeText(input.staff),
    safeText(input.shift),
    safeText(input.zNo),
    input.zReport,
    input.usdQty,
    formulas?.G ?? "",
    input.euroQty,
    formulas?.I ?? "",
    input.poundQty,
    formulas?.K ?? "",
    input.cadQty,
    formulas?.M ?? "",
    input.dirhamQty,
    formulas?.O ?? "",
    input.rialQty,
    formulas?.Q ?? "",
    input.birrCash,
    input.posUsdQty,
    formulas?.T ?? "",
    input.posBirr,
    input.mb,
    formulas?.W ?? "",
    formulas?.X ?? "",
    id,
    safeText(createdBy),
  ];
}

function parseRow(
  row: unknown[],
  rowNumber: number,
  rates: ExchangeRates,
): StoredRow | null {
  const dateText = String(row[0] ?? "");
  if (!dateText) return null;
  const date = new Date(`${dateText.slice(0, 10)}T00:00:00.000Z`);
  if (!Number.isFinite(date.getTime())) return null;
  const id = String(row[24] ?? `legacy-${rowNumber}`);
  const createdBy = String(row[25] ?? "");
  const input: CashLogEntryInput = {
    date,
    staff: String(row[1] ?? ""),
    shift: String(row[2] ?? ""),
    zNo: String(row[3] ?? ""),
    zReport: numberValue(row[4]),
    usdQty: numberValue(row[5]),
    euroQty: numberValue(row[7]),
    poundQty: numberValue(row[9]),
    cadQty: numberValue(row[11]),
    dirhamQty: numberValue(row[13]),
    rialQty: numberValue(row[15]),
    birrCash: numberValue(row[17]),
    posUsdQty: numberValue(row[18]),
    posBirr: numberValue(row[20]),
    mb: numberValue(row[21]),
  };
  return {
    rowNumber,
    entry: calculateEntry(input, id, createdBy, rates),
  };
}

function calculateEntry(
  input: CashLogEntryInput,
  id: string,
  createdBy: string,
  rates: ExchangeRates,
): CashLogEntry {
  const usdBirr = money(input.usdQty * rates.usd);
  const euroBirr = money(input.euroQty * rates.euro);
  const poundBirr = money(input.poundQty * rates.pound);
  const cadBirr = money(input.cadQty * rates.cad);
  const dirhamBirr = money(input.dirhamQty * rates.dirham);
  const rialBirr = money(input.rialQty * rates.rial);
  const posUsdBirr = money(input.posUsdQty * rates.usd);
  const grandTotal = money(
    usdBirr +
      euroBirr +
      poundBirr +
      cadBirr +
      dirhamBirr +
      rialBirr +
      input.birrCash +
      posUsdBirr +
      input.posBirr +
      input.mb,
  );
  return {
    ...input,
    id,
    usdBirr,
    euroBirr,
    poundBirr,
    cadBirr,
    dirhamBirr,
    rialBirr,
    posUsdBirr,
    grandTotal,
    shortageOver: money(grandTotal - input.zReport),
    createdBy,
  };
}

function numberValue(value: unknown): number {
  if (typeof value === "number") return Number.isFinite(value) ? value : 0;
  const parsed = Number(String(value ?? "").replaceAll(",", "").trim());
  return Number.isFinite(parsed) ? parsed : 0;
}

function money(value: number): number {
  return Math.round((value + Number.EPSILON) * 100) / 100;
}

export function dateKey(value: Date): string {
  return value.toISOString().slice(0, 10);
}

export function dateFromKey(value: string): Date {
  return new Date(`${value}T00:00:00.000Z`);
}

function safeText(value: string): string {
  return /^[=+\-@]/.test(value) ? `'${value}` : value;
}
