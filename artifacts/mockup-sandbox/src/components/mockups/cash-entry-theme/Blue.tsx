import "./_group.css";
import { CashEntry } from "./_EntryForm";

export function Blue() {
  return (
    <main className="cash-preview theme-blue">
      <header className="preview-header">
        <div><div className="eyebrow">DAILY CASH LOG / NEW RECORD</div><h1>Record a shift</h1><p>Count currency and payment methods, then check the balance against the Z-report.</p></div>
        <span className="eyebrow">UPDATED THEME + STAFF LIST</span>
      </header>
      <div className="preview-content"><CashEntry staffList /></div>
    </main>
  );
}
