import { Router, type IRouter } from "express";
import {
  CreateDailyCashSpreadsheetResponse,
  GetExchangeRatesResponse,
  GetSheetSetupResponse,
  UpdateExchangeRatesBody,
  UpdateExchangeRatesResponse,
} from "@workspace/api-zod";
import { requireAppUser } from "../lib/appAccess";
import {
  createWorkbook,
  getAppSetting,
  getExchangeRates,
  updateExchangeRates,
} from "../lib/cashSheets";

const router: IRouter = Router();
const CASHIER_ROLES = ["SUPER_USER", "MAIN_CASHIER"] as const;

router.get("/setup", async (req, res): Promise<void> => {
  const user = await requireAppUser(req, res, CASHIER_ROLES);
  if (!user) return;
  const setting = await getAppSetting();
  res.json(
    GetSheetSetupResponse.parse({
      configured: Boolean(setting?.spreadsheetId),
      spreadsheetId: setting?.spreadsheetId ?? null,
      spreadsheetUrl: setting?.spreadsheetUrl ?? null,
    }),
  );
});

router.post("/setup", async (req, res): Promise<void> => {
  const user = await requireAppUser(req, res, ["SUPER_USER"]);
  if (!user) return;
  try {
    const sheet = await createWorkbook();
    res.status(201).json(
      CreateDailyCashSpreadsheetResponse.parse({
        configured: true,
        spreadsheetId: sheet.spreadsheetId,
        spreadsheetUrl: sheet.spreadsheetUrl,
      }),
    );
  } catch (error) {
    req.log.error({ error }, "Failed to create the Google Sheets workbook");
    res.status(502).json({
      error: "Could not create the Google Sheet. Check the connected Google account and try again.",
    });
  }
});

router.get("/rates", async (req, res): Promise<void> => {
  const user = await requireAppUser(req, res);
  if (!user) return;
  try {
    res.json(GetExchangeRatesResponse.parse(await getExchangeRates()));
  } catch (error) {
    req.log.error({ error }, "Failed to read exchange rates");
    res.status(502).json({ error: "Could not read exchange rates from Google Sheets." });
  }
});

router.put("/rates", async (req, res): Promise<void> => {
  const user = await requireAppUser(req, res, ["SUPER_USER"]);
  if (!user) return;
  const body = UpdateExchangeRatesBody.safeParse(req.body);
  if (!body.success) {
    res.status(400).json({ error: body.error.message });
    return;
  }
  try {
    await updateExchangeRates(body.data);
    res.json(UpdateExchangeRatesResponse.parse(body.data));
  } catch (error) {
    req.log.error({ error }, "Failed to save exchange rates");
    res.status(502).json({
      error:
        error instanceof Error && error.message.includes("Create the Google Sheet")
          ? error.message
          : "Could not save exchange rates to Google Sheets.",
    });
  }
});

export default router;
