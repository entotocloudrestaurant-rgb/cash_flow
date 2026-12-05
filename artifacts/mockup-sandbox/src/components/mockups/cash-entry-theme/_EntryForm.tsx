import { useState } from "react";
import { ArrowRight } from "lucide-react";

const rates = { usd: 162.49, euro: 188.03, pound: 216.63, cad: 115.76, dirham: 44.72, rial: 44.06 };
const staffOptions = ["Aster", "Haimi", "Rediet", "Tsega", "Kedja", "Etenesh", "Mulat", "Yeti", "None"];
const currencyFields = [
  { id: "usd", label: "US dollar", symbol: "USD", key: "usdQty" },
  { id: "euro", label: "Euro", symbol: "EUR", key: "euroQty" },
  { id: "pound", label: "Pound sterling", symbol: "GBP", key: "poundQty" },
  { id: "cad", label: "Canadian dollar", symbol: "CAD", key: "cadQty" },
  { id: "dirham", label: "UAE dirham", symbol: "AED", key: "dirhamQty" },
  { id: "rial", label: "Saudi riyal", symbol: "SAR", key: "rialQty" },
] as const;
const money = (value: number) => `Br ${value.toLocaleString("en-ET", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;

type Values = {
  date: string; staff: string; shift: string; zNo: string; zReport: number;
  usdQty: number; euroQty: number; poundQty: number; cadQty: number;
  dirhamQty: number; rialQty: number; birrCash: number; posUsdQty: number;
  posBirr: number; mb: number;
};

export function CashEntry({ staffList = false }: { staffList?: boolean }) {
  const [values, setValues] = useState<Values>({
    date: "2026-11-06", staff: staffList ? "" : "Aster", shift: staffList ? "S1" : "Evening",
    zNo: "", zReport: 0, usdQty: 0, euroQty: 0, poundQty: 0, cadQty: 0,
    dirhamQty: 0, rialQty: 0, birrCash: 0, posUsdQty: 0, posBirr: 0, mb: 0,
  });
  const set = (field: keyof Values, value: string) => setValues((old) => ({
    ...old,
    [field]: ["date", "staff", "shift", "zNo"].includes(field) ? value : Math.max(0, Number(value) || 0),
  }));
  const totalFx = currencyFields.reduce((sum, currency) => sum + values[currency.key] * rates[currency.id], 0);
  const total = totalFx + values.birrCash + values.posBirr + values.posUsdQty * rates.usd + values.mb;
  const difference = total - values.zReport;
  const input = (field: keyof Values, label: string, type: "text" | "number" | "date" = "number") => (
    <label className="field" key={field}>
      <span>{label}</span>
      <input type={type} min={type === "number" ? "0" : undefined} step={type === "number" ? "0.01" : undefined}
        value={values[field] as string | number} onChange={(event) => set(field, event.target.value)}
        placeholder={type === "number" ? "0.00" : ""} />
    </label>
  );
  return (
    <div className="entry-editor full-entry-editor">
      <form className="entry-form entry-form-page" onSubmit={(event) => event.preventDefault()}>
        <div className="eyebrow">{staffList ? "SHIFT OPERATIONS / NEW RECORD" : "COUNT THE SHIFT"}</div>
        <h2>{staffList ? "Record a shift" : "Cash & payment count"}</h2>
        <p className="form-intro">Enter the count from the till and payment reports. Totals update as you go.</p>
        <div className="form-section">
          <div className="section-title"><span>01</span><b>Shift details</b></div>
          <div className="form-grid form-grid-four">
            {input("date", "Business date", "date")}
            {staffList ? (
              <label className="field"><span>Cashier / Staff</span>
                <select required value={values.staff} onChange={(event) => set("staff", event.target.value)}>
                  <option value="">Select cashier</option>
                  {staffOptions.map((name) => <option key={name} value={name}>{name}</option>)}
                </select>
              </label>
            ) : input("staff", "Cashier name", "text")}
            <label className="field"><span>Shift</span>
              <select value={values.shift} onChange={(event) => set("shift", event.target.value)}>
                {(staffList ? ["S1", "S2", "S3", "None"] : ["Morning", "Afternoon", "Evening", "Overnight"]).map((shift) => <option key={shift}>{shift}</option>)}
              </select>
            </label>
            {input("zNo", "Z-report no.", "text")}
          </div>
        </div>
        <div className="form-section">
          <div className="section-title"><span>02</span><b>Foreign currency</b><small>Quantity × current rate</small></div>
          <div className="currency-grid">
            {currencyFields.map((currency) => (
              <div className="currency-row" key={currency.id}>
                <div className="currency-name"><b>{currency.symbol}</b><span>{currency.label}<small>Rate · {money(rates[currency.id])}</small></span></div>
                <label className="qty-control"><span>Qty</span><input type="number" min="0" step="0.01" value={values[currency.key]} onChange={(event) => set(currency.key, event.target.value)} /></label>
                <div className="currency-value"><span>Birr value</span><b>{money(values[currency.key] * rates[currency.id])}</b></div>
              </div>
            ))}
          </div>
        </div>
        <div className="form-section">
          <div className="section-title"><span>03</span><b>Local cash & payments</b></div>
          <div className="form-grid-three">
            {input("birrCash", "Birr cash counted")}
            {input("posBirr", "POS · Birr")}
            {input("posUsdQty", "POS · USD amount")}
            {input("mb", "Mobile banking")}
            {input("zReport", "Z-report total")}
          </div>
        </div>
        <div className="reconciliation-card">
          <div><span className="eyebrow">CALCULATED CASH TOTAL</span><strong>{money(total)}</strong></div>
          <div className="reconciliation-divider" />
          <div className="reconciliation-diff"><span>Difference vs Z-report</span>
            <b className={difference === 0 ? "text-good" : difference < 0 ? "text-short" : "text-over"}>{difference > 0 ? "+" : ""}{money(difference)}</b>
            <small>{difference === 0 ? "Balanced" : difference < 0 ? "Short" : "Over"}</small>
          </div>
        </div>
        <div className="form-actions">
          <button type="button" className="button button-outline">Cancel</button>
          <button className="button button-primary" type="submit">Save shift record <ArrowRight size={15} /></button>
        </div>
      </form>
    </div>
  );
}
