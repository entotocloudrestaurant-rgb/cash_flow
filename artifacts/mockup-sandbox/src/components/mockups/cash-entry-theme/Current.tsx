import "./_group.css";
import { CashEntry } from "./_EntryForm";

export function Current() {
  return (
    <main className="cash-preview">
      <header className="preview-header">
        <div><div className="eyebrow">DAILY CASH LOG / NEW RECORD</div><h1>Record a shift</h1><p>Count currency and payment methods, then check the balance against the Z-report.</p></div>
        <span className="eyebrow">CURRENT THEME</span>
      </header>
      <div className="preview-content"><CashEntry /></div>
    </main>
  );
}
