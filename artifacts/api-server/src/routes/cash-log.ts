import { Router, type IRouter } from "express";
import {
  CreateCashLogEntryBody,
  CreateCashLogEntryResponse,
  DeleteCashLogEntryParams,
  DeleteCashLogEntryResponse,
  GetDashboardResponse,
  GetDailySummaryQueryParams,
  GetDailySummaryResponse,
  ListCashLogEntriesQueryParams,
  ListCashLogEntriesResponse,
  UpdateCashLogEntryBody,
  UpdateCashLogEntryParams,
  UpdateCashLogEntryResponse,
} from "@workspace/api-zod";
import { requireAppUser } from "../lib/appAccess";
import {
  appendEntry,
  dateFromKey,
  dateKey,
  listStoredEntries,
  removeEntry,
  updateEntry,
  type CashLogEntry,
} from "../lib/cashSheets";

const router: IRouter = Router();
const CASHIER_ROLES = ["SUPER_USER", "MAIN_CASHIER"] as const;

router.get("/cash-log", async (req, res): Promise<void> => {
  const user = await requireAppUser(req, res, CASHIER_ROLES);
  if (!user) return;
  const query = ListCashLogEntriesQueryParams.safeParse(withParsedDateFilters(req.query));
  if (!query.success) {
    res.status(400).json({ error: query.error.message });
    return;
  }

  try {
    let entries = (await listStoredEntries()).map((stored) => stored.entry);
    const { dateFrom, dateTo, search } = query.data;
    const dateFromKey = dateFrom ? toDateKey(dateFrom) : undefined;
    const dateToKey = dateTo ? toDateKey(dateTo) : undefined;
    if (dateFromKey) entries = entries.filter((entry) => dateKey(entry.date) >= dateFromKey);
    if (dateToKey) entries = entries.filter((entry) => dateKey(entry.date) <= dateToKey);
    if (search?.trim()) {
      const needle = search.trim().toLowerCase();
      entries = entries.filter((entry) =>
        [entry.staff, entry.shift, entry.zNo, entry.createdBy]
          .join(" ")
          .toLowerCase()
          .includes(needle),
      );
    }
    entries.sort(
      (a, b) =>
        dateKey(b.date).localeCompare(dateKey(a.date)) ||
        b.id.localeCompare(a.id),
    );
    res.json(ListCashLogEntriesResponse.parse(entries));
  } catch (error) {
    req.log.error({ error }, "Failed to list cash log entries");
    res.status(502).json({ error: "Could not read the connected Google Sheet." });
  }
});

router.post("/cash-log", async (req, res): Promise<void> => {
  const user = await requireAppUser(req, res);
  if (!user) return;
  const body = CreateCashLogEntryBody.safeParse(req.body);
  if (!body.success) {
    res.status(400).json({ error: body.error.message });
    return;
  }

  try {
    const entry = await appendEntry(body.data, user.email);
    res.status(201).json(CreateCashLogEntryResponse.parse(entry));
  } catch (error) {
    req.log.error({ error }, "Failed to create cash log entry");
    const message =
      error instanceof Error && error.message.includes("Create the Google Sheet")
        ? error.message
        : "Could not save the entry to Google Sheets.";
    res.status(message.startsWith("Create") ? 409 : 502).json({ error: message });
  }
});

router.patch("/cash-log/:id", async (req, res): Promise<void> => {
  const user = await requireAppUser(req, res, CASHIER_ROLES);
  if (!user) return;
  const params = UpdateCashLogEntryParams.safeParse(req.params);
  if (!params.success) {
    res.status(400).json({ error: params.error.message });
    return;
  }
  const body = UpdateCashLogEntryBody.safeParse(req.body);
  if (!body.success) {
    res.status(400).json({ error: body.error.message });
    return;
  }

  try {
    const entry = await updateEntry(params.data.id, body.data);
    if (!entry) {
      res.status(404).json({ error: "Cash log entry not found." });
      return;
    }
    res.json(UpdateCashLogEntryResponse.parse(entry));
  } catch (error) {
    req.log.error({ error }, "Failed to update cash log entry");
    res.status(502).json({ error: "Could not update the connected Google Sheet." });
  }
});

router.delete("/cash-log/:id", async (req, res): Promise<void> => {
  const user = await requireAppUser(req, res, CASHIER_ROLES);
  if (!user) return;
  const params = DeleteCashLogEntryParams.safeParse(req.params);
  if (!params.success) {
    res.status(400).json({ error: params.error.message });
    return;
  }

  try {
    const deleted = await removeEntry(params.data.id);
    if (!deleted) {
      res.status(404).json({ error: "Cash log entry not found." });
      return;
    }
    res.json(DeleteCashLogEntryResponse.parse({ message: "Entry deleted." }));
  } catch (error) {
    req.log.error({ error }, "Failed to delete cash log entry");
    res.status(502).json({ error: "Could not delete the entry from Google Sheets." });
  }
});

router.get("/summary", async (req, res): Promise<void> => {
  const user = await requireAppUser(req, res, CASHIER_ROLES);
  if (!user) return;
  const query = GetDailySummaryQueryParams.safeParse(withParsedDateFilters(req.query));
  if (!query.success) {
    res.status(400).json({ error: query.error.message });
    return;
  }
  try {
    const entries = (await listStoredEntries()).map((stored) => stored.entry);
    const summaries = summarize(
      entries,
      query.data.dateFrom ? toDateKey(query.data.dateFrom) : undefined,
      query.data.dateTo ? toDateKey(query.data.dateTo) : undefined,
    );
    res.json(GetDailySummaryResponse.parse(summaries));
  } catch (error) {
    req.log.error({ error }, "Failed to summarize cash log entries");
    res.status(502).json({ error: "Could not read the connected Google Sheet." });
  }
});

router.get("/dashboard", async (req, res): Promise<void> => {
  const user = await requireAppUser(req, res, CASHIER_ROLES);
  if (!user) return;
  try {
    const entries = (await listStoredEntries()).map((stored) => stored.entry);
    const todayKey = new Intl.DateTimeFormat("en-CA", {
      timeZone: "Africa/Nairobi",
    }).format(new Date());
    const monthKey = `${todayKey.slice(0, 7)}-01`;
    const todayEntries = entries.filter((entry) => dateKey(entry.date) === todayKey);
    const monthEntries = entries.filter((entry) =>
      dateKey(entry.date).startsWith(todayKey.slice(0, 7)),
    );
    res.json(
      GetDashboardResponse.parse({
        today: summarizeOneDay(dateFromKey(todayKey), todayEntries),
        month: summarizeOneDay(dateFromKey(monthKey), monthEntries),
        entryCount: entries.length,
        recentEntries: entries
          .sort(
            (a, b) =>
              dateKey(b.date).localeCompare(dateKey(a.date)) ||
              b.id.localeCompare(a.id),
          )
          .slice(0, 8),
      }),
    );
  } catch (error) {
    req.log.error({ error }, "Failed to load cash log dashboard");
    res.status(502).json({ error: "Could not read the connected Google Sheet." });
  }
});

function summarize(
  entries: CashLogEntry[],
  dateFrom?: string,
  dateTo?: string,
): {
  date: Date;
  totalCash: number;
  totalMb: number;
  totalPos: number;
  totalSales: number;
  totalShortageOver: number;
}[] {
  const grouped = new Map<string, CashLogEntry[]>();
  for (const entry of entries) {
    const date = dateKey(entry.date);
    if (dateFrom && date < dateFrom) continue;
    if (dateTo && date > dateTo) continue;
    const day = grouped.get(date) ?? [];
    day.push(entry);
    grouped.set(date, day);
  }
  return [...grouped.entries()]
    .map(([date, dayEntries]) => summarizeOneDay(dateFromKey(date), dayEntries))
    .sort(
      (a, b) => dateKey(b.date).localeCompare(dateKey(a.date)),
    );
}

function summarizeOneDay(
  date: Date,
  entries: CashLogEntry[],
): {
  date: Date;
  totalCash: number;
  totalMb: number;
  totalPos: number;
  totalSales: number;
  totalShortageOver: number;
} {
  return {
    date,
    totalCash: round(
      entries.reduce(
        (sum, entry) =>
          sum +
          entry.usdBirr +
          entry.euroBirr +
          entry.poundBirr +
          entry.cadBirr +
          entry.dirhamBirr +
          entry.rialBirr +
          entry.birrCash,
        0,
      ),
    ),
    totalMb: round(entries.reduce((sum, entry) => sum + entry.mb, 0)),
    totalPos: round(
      entries.reduce((sum, entry) => sum + entry.posUsdBirr + entry.posBirr, 0),
    ),
    totalSales: round(entries.reduce((sum, entry) => sum + entry.grandTotal, 0)),
    totalShortageOver: round(
      entries.reduce((sum, entry) => sum + entry.shortageOver, 0),
    ),
  };
}

function toDateKey(value: Date): string {
  return value.toISOString().slice(0, 10);
}

function withParsedDateFilters(query: Record<string, unknown>): Record<string, unknown> {
  return {
    ...query,
    dateFrom: parseDateFilter(query.dateFrom),
    dateTo: parseDateFilter(query.dateTo),
  };
}

function parseDateFilter(value: unknown): unknown {
  if (value === undefined || value === "") return undefined;
  if (typeof value !== "string" || !/^\d{4}-\d{2}-\d{2}$/.test(value)) return value;
  const parsed = new Date(`${value}T00:00:00.000Z`);
  return Number.isNaN(parsed.getTime()) || toDateKey(parsed) !== value ? value : parsed;
}

function round(value: number): number {
  return Math.round((value + Number.EPSILON) * 100) / 100;
}

export default router;
