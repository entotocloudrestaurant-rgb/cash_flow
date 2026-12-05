import { useEffect, useMemo, useState } from 'react';
import type { Worksheet } from 'exceljs';
import type { FormEvent, ReactNode } from 'react';
import { QueryClient, QueryClientProvider, useQueryClient } from '@tanstack/react-query';
import { ClerkProvider, SignIn, SignUp, Show, useAuth, useClerk, useUser } from '@clerk/react';
import { publishableKeyFromHost } from '@clerk/react/internal';
import { shadcn } from '@clerk/themes';
import {
  Activity, ArrowLeft, ArrowRight, Banknote, BookOpen,
  Check, ChevronDown, CircleAlert, ClipboardList, Coins, Download, ExternalLink,
  FileSpreadsheet, Filter, Gauge, Landmark, LogOut, Menu, Plus, RefreshCw, Search,
  Settings, ShieldCheck, Users, X,
} from 'lucide-react';
import {
  useCreateCashLogEntry, useCreateDailyCashSpreadsheet, useCreateTeamUser,
  useDeleteCashLogEntry, useGetCurrentSession, useGetDashboard, useGetDailySummary,
  useGetExchangeRates, useGetSheetSetup, useListCashLogEntries, useListTeamUsers,
  useRevokeTeamUser, useUpdateCashLogEntry, useUpdateExchangeRates, useUpdateTeamUser,
  getGetCurrentSessionQueryKey, getGetDashboardQueryKey, getGetDailySummaryQueryKey,
  getGetExchangeRatesQueryKey, getGetSheetSetupQueryKey, getListCashLogEntriesQueryKey,
  getListTeamUsersQueryKey,
} from '@workspace/api-client-react';
import type {
  CashLogEntry, CashLogEntryInput, ExchangeRates, TeamUser,
  TeamUserInput, TeamUserUpdate,
} from '@workspace/api-client-react';
import { Link, Route, Router as WouterRouter, Switch, useLocation } from 'wouter';
import NotFound from '@/pages/not-found';
import { ErrorBoundary } from '@/components/error-boundary';
import { Toaster } from '@/components/ui/toaster';
import { TooltipProvider } from '@/components/ui/tooltip';

const queryClient = new QueryClient();
const basePath = import.meta.env.BASE_URL.replace(/\/$/, '');
const clerkPubKey = publishableKeyFromHost(window.location.hostname, import.meta.env.VITE_CLERK_PUBLISHABLE_KEY);
const clerkProxyUrl = import.meta.env.VITE_CLERK_PROXY_URL;
const currencies = [
  { id: 'usd', label: 'US dollar', symbol: 'USD', qty: 'usdQty', rate: 'usdBirr' },
  { id: 'euro', label: 'Euro', symbol: 'EUR', qty: 'euroQty', rate: 'euroBirr' },
  { id: 'pound', label: 'Pound sterling', symbol: 'GBP', qty: 'poundQty', rate: 'poundBirr' },
  { id: 'cad', label: 'Canadian dollar', symbol: 'CAD', qty: 'cadQty', rate: 'cadBirr' },
  { id: 'dirham', label: 'UAE dirham', symbol: 'AED', qty: 'dirhamQty', rate: 'dirhamBirr' },
  { id: 'rial', label: 'Saudi riyal', symbol: 'SAR', qty: 'rialQty', rate: 'rialBirr' },
] as const;
const staffOptions = ['Aster', 'Haimi', 'Rediet', 'Tsega', 'Kedja', 'Etenesh', 'Mulat', 'Yeti', 'None'];
const shiftOptions = ['S1', 'S2', 'S3', 'None'];
const money = (value?: number) => `Br ${Number(value || 0).toLocaleString('en-ET', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
const today = () => new Intl.DateTimeFormat('en-CA', { timeZone: 'Africa/Nairobi' }).format(new Date());
const dateKey = (value: string | Date) => value instanceof Date ? value.toISOString().slice(0, 10) : String(value).slice(0, 10);
const dateLabel = (value: string | Date) => new Date(`${dateKey(value)}T00:00:00.000Z`).toLocaleDateString('en-ET', { day: '2-digit', month: 'short', year: 'numeric', timeZone: 'UTC' });
const roles = ['SUPER_USER', 'MAIN_CASHIER', 'CASHIER'] as const;
const roleLabel = (role: string) => role === 'SUPER_USER' ? 'Super user' : role === 'MAIN_CASHIER' ? 'Main cashier' : 'Cashier';
function apiErrorMessage(error: unknown, fallback: string) {
  if (!error || typeof error !== 'object' || !('data' in error)) return fallback;
  const data = (error as { data?: unknown }).data;
  if (!data || typeof data !== 'object' || !('error' in data)) return fallback;
  const message = (data as { error?: unknown }).error;
  return typeof message === 'string' ? message : fallback;
}
const navLinks = [
  { href: '/dashboard', title: 'Overview', icon: Gauge },
  { href: '/entries', title: 'Daily log', icon: BookOpen },
  { href: '/new-entry', title: 'New entry', icon: Plus },
  { href: '/summary', title: 'Summary', icon: Activity },
  { href: '/team', title: 'Team access', icon: Users },
  { href: '/settings', title: 'Settings', icon: Settings },
];

function stripBase(path: string) {
  return basePath && path.startsWith(basePath) ? path.slice(basePath.length) || '/' : path;
}

const clerkAppearance = {
  theme: shadcn,
  cssLayerName: 'clerk',
  options: { logoPlacement: 'inside' as const, logoLinkUrl: basePath || '/', logoImageUrl: `${window.location.origin}${basePath}/logo.svg` },
  variables: {
    colorPrimary: '#2475a8', colorForeground: '#19364f', colorMutedForeground: '#597487',
    colorDanger: '#a94338', colorBackground: '#f2f7fb', colorInput: '#f8fbfe',
    colorInputForeground: '#19364f', colorNeutral: '#19364f', fontFamily: 'DM Sans, sans-serif', borderRadius: '0.7rem',
  },
  elements: {
    rootBox: 'w-full flex justify-center', cardBox: 'bg-[#f2f7fb] rounded-2xl w-[440px] max-w-full overflow-hidden',
    card: '!shadow-none !border-0 !bg-transparent !rounded-none', footer: '!shadow-none !border-0 !bg-transparent !rounded-none',
    headerTitle: 'text-[#19364f] font-bold', headerSubtitle: 'text-[#597487]',
    socialButtonsBlockButtonText: 'text-[#19364f] font-semibold', formFieldLabel: 'text-[#19364f] font-semibold',
    footerActionLink: 'text-[#2475a8] font-semibold', footerActionText: 'text-[#597487]',
    dividerText: 'text-[#597487]', identityPreviewEditButton: 'text-[#2475a8]',
    formFieldSuccessText: 'text-[#2475a8]', alertText: 'text-[#8d382e]', logoBox: 'mb-3',
    logoImage: 'max-h-10', socialButtonsBlockButton: 'border-[#d4e2ed] bg-[#f8fbfe]',
    formButtonPrimary: 'bg-[#2475a8] hover:bg-[#155d8b]', formFieldInput: 'border-[#d4e2ed] bg-[#f8fbfe] text-[#19364f]',
    footerAction: 'border-0', dividerLine: 'bg-[#d4e2ed]', alert: 'bg-[#f9e9e5]',
    otpCodeFieldInput: 'border-[#d4e2ed] bg-[#f8fbfe]', formFieldRow: 'gap-2', main: 'gap-4',
  },
};

function ErrorState({ retry }: { retry?: () => void }) {
  return <div className="state-box" data-testid="state-error"><CircleAlert size={19} /><div><strong>Could not load this view</strong><p>Check your connection and try again.</p></div>{retry && <button className="button button-quiet" onClick={retry} data-testid="button-retry"><RefreshCw size={15} /> Retry</button>}</div>;
}
function LoadingRows() {
  return <div className="skeleton-stack" data-testid="state-loading">{[0, 1, 2, 3].map((x) => <div className="skeleton-line" key={x} />)}</div>;
}
function EmptyState({ title, detail, action }: { title: string; detail: string; action?: ReactNode }) {
  return <div className="empty-state" data-testid="state-empty"><div className="empty-mark"><Landmark size={22} /></div><strong>{title}</strong><p>{detail}</p>{action}</div>;
}
function PageHeader({ eyebrow, title, detail, action }: { eyebrow: string; title: string; detail: string; action?: ReactNode }) {
  return <header className="page-header"><div><div className="eyebrow">{eyebrow}</div><h1>{title}</h1><p>{detail}</p></div>{action && <div className="page-actions">{action}</div>}</header>;
}
function AppMark() {
  return <div className="brand-lockup"><div className="brand-icon"><Banknote size={20} strokeWidth={1.8} /></div><span>daily<span className="brand-cash">cash</span><small>SHIFT RECONCILIATION</small></span></div>;
}
function PublicHome() {
  const { isLoaded, isSignedIn } = useAuth();
  const [, setLocation] = useLocation();
  useEffect(() => { if (isLoaded && isSignedIn) setLocation('/dashboard'); }, [isLoaded, isSignedIn, setLocation]);
  return <main className="welcome-page">
    <nav className="welcome-nav"><AppMark /><div className="welcome-nav-right"><span className="live-indicator">DAILY CLOSE, MADE CLEAR</span><Link href="/sign-in" className="button button-outline" data-testid="link-sign-in">Sign in <ArrowRight size={15} /></Link></div></nav>
    <section className="welcome-hero">
      <div className="hero-copy"><div className="hero-kicker"><span className="kicker-rule" /> CASH HANDLING, WITHOUT THE GUESSWORK</div><h1>Every shift.<br /><em>Every birr.</em><br />Accounted for.</h1>
        <p>A clear, dependable closeout for restaurant teams. Count local and foreign cash, reconcile against the Z-report, and leave a record the next shift can trust.</p>
        <div className="hero-actions"><Link href="/sign-up" className="button button-primary button-large" data-testid="link-get-started">Get started <ArrowRight size={17} /></Link><Link href="/sign-in" className="text-link" data-testid="link-existing-account">I already have an account <ArrowRight size={14} /></Link></div>
        <div className="hero-footnote"><ShieldCheck size={16} /> Role-based access · Shared daily records · Birr totals at a glance</div>
      </div>
      <div className="hero-ledger" aria-label="Example till reconciliation">
        <div className="ledger-top"><span className="ledger-label"><span className="live-dot" /> SHIFT CLOSE PREVIEW</span><span className="ledger-date">TODAY · EVENING</span></div>
        <div className="ledger-total"><small>COUNTED TOTAL</small><strong>Br 48,260<span>.00</span></strong><div className="ledger-under"><span>Z-report</span><b>Br 48,260.00</b></div></div>
        <div className="ledger-rule" />
        <div className="ledger-lines"><div><span>Birr cash</span><b>Br 34,810.00</b></div><div><span>Foreign currency</span><b>Br 8,950.00</b></div><div><span>POS + mobile banking</span><b>Br 4,500.00</b></div></div>
        <div className="ledger-balanced"><Check size={16} /> Till balanced <span>Br 0.00 difference</span></div>
        <div className="ledger-stamp">SHIFT<br />VERIFIED</div>
      </div>
    </section>
    <section className="welcome-strip"><div><span className="strip-number">01</span><b>Count once</b><p>Enter quantities by currency. Birr values calculate from your live rates.</p></div><div><span className="strip-number">02</span><b>Reconcile clearly</b><p>Compare your counted total to the Z-report and see the difference immediately.</p></div><div><span className="strip-number">03</span><b>Hand over confidently</b><p>Keep a searchable shared log for every date, cashier, and shift.</p></div></section>
    <footer className="welcome-footer"><AppMark /><span>Built for the moment the till closes.</span></footer>
  </main>;
}
function AuthPage({ kind }: { kind: 'sign-in' | 'sign-up' }) {
  const [location] = useLocation();
  return <div className="auth-page"><Link href="/" className="auth-back" data-testid="link-auth-home"><ArrowLeft size={15} /> Daily Cash Log</Link><div className="auth-pitch"><span className="eyebrow">YOUR SHIFT, IN BALANCE</span><h1>Close with<br /><em>confidence.</em></h1><p>A calm, accurate record of cash handled — in every currency.</p><div className="auth-pitch-rule" /></div><div className="auth-form-wrap">{kind === 'sign-in' ? <SignIn routing="path" path={`${basePath}/sign-in`} signUpUrl={`${basePath}/sign-up`} /> : <SignUp routing="path" path={`${basePath}/sign-up`} signInUrl={`${basePath}/sign-in`} />}</div><span className="auth-path" aria-hidden="true">{location}</span></div>;
}
function AccessGate({ children }: { children: ReactNode }) {
  const { isLoaded, isSignedIn } = useAuth();
  const session = useGetCurrentSession({ query: { enabled: !!isSignedIn, queryKey: getGetCurrentSessionQueryKey() } });
  if (!isLoaded || (isSignedIn && session.isLoading)) return <div className="center-state"><div className="loading-mark"><Banknote size={21} /></div><span>Checking your workspace access…</span></div>;
  if (!isSignedIn) return <div className="center-state"><ShieldCheck size={28} /><strong>Sign in to continue</strong><p>Your shift log is available to authorized team members.</p><Link href="/sign-in" className="button button-primary" data-testid="link-gate-sign-in">Sign in</Link></div>;
  if (session.isError || !session.data) return <div className="center-state access-denied" data-testid="status-access-denied"><ShieldCheck size={29} /><span className="eyebrow">ACCESS NOT GRANTED</span><h2>This account isn’t on the team yet.</h2><p>Ask a supervisor to add your account to Daily Cash Log. You can sign out and try another account.</p><LogoutButton /></div>;
  return <>{children}</>;
}
function RoleGate({ children, allowed }: { children: ReactNode; allowed: readonly string[] }) {
  const { isLoaded, isSignedIn } = useAuth();
  const session = useGetCurrentSession({ query: { enabled: !!isSignedIn, queryKey: getGetCurrentSessionQueryKey() } });
  if (!isLoaded || (isSignedIn && session.isLoading)) return <div className="center-state"><div className="loading-mark"><Banknote size={21} /></div><span>Checking your workspace access…</span></div>;
  if (!isSignedIn || session.isError || !session.data) return <AccessGate>{children}</AccessGate>;
  if (!allowed.includes(session.data.role)) {
    const home = session.data.role === 'CASHIER' ? '/new-entry' : '/dashboard';
    return <div className="center-state access-denied" data-testid="status-role-denied"><ShieldCheck size={29} /><span className="eyebrow">ROLE ACCESS</span><h2>This page isn’t available for your role.</h2><p>Your permissions only show the parts of the cash log you need.</p><Link className="button button-primary" href={home} data-testid="link-role-home">{session.data.role === 'CASHIER' ? 'Record a shift' : 'Go to overview'}</Link></div>;
  }
  return <>{children}</>;
}
function LogoutButton() {
  const { signOut } = useClerk();
  return <button className="button button-outline" onClick={() => signOut({ redirectUrl: basePath || '/' })} data-testid="button-sign-out"><LogOut size={15} /> Sign out</button>;
}
function Shell({ children }: { children: ReactNode }) {
  const [location] = useLocation();
  const { user } = useUser();
  const { signOut } = useClerk();
  const [mobileNav, setMobileNav] = useState(false);
  const session = useGetCurrentSession({ query: { queryKey: getGetCurrentSessionQueryKey() } });
  const current = session.data;
  const visibleLinks = navLinks.filter(({ href }) => {
    if (current?.role === 'CASHIER') return href === '/new-entry';
    if (current?.role === 'MAIN_CASHIER') return href !== '/team' && href !== '/settings';
    return true;
  });
  return <div className="app-shell">
    <aside className={`sidebar ${mobileNav ? 'sidebar-open' : ''}`}><Link href={current?.role === 'CASHIER' ? '/new-entry' : '/dashboard'} className="sidebar-brand" data-testid="link-brand"><AppMark /></Link><div className="nav-caption">WORKSPACE</div><nav className="main-nav">{visibleLinks.map(({ href, title, icon: Icon }) => <Link key={href} href={href} onClick={() => setMobileNav(false)} className={`nav-link ${location === href ? 'nav-link-active' : ''}`} data-testid={`link-nav-${href.slice(1)}`}><Icon size={17} strokeWidth={1.8} /><span>{title}</span>{href === '/new-entry' && <span className="nav-plus"><Plus size={13} /></span>}</Link>)}</nav><div className="sidebar-bottom"><div className="side-date"><span>LOCAL DATE</span><b>{new Date().toLocaleDateString('en-ET', { weekday: 'short', day: 'numeric', month: 'short' })}</b></div><div className="sidebar-user"><div className="user-avatar">{(current?.displayName || user?.firstName || 'U').slice(0, 1).toUpperCase()}</div><div className="sidebar-user-meta"><b>{current?.displayName || user?.fullName || 'Team member'}</b><small>{current ? roleLabel(current.role) : 'Signed in'}</small></div><button title="Sign out" className="icon-button side-logout" onClick={() => signOut({ redirectUrl: basePath || '/' })} data-testid="button-sidebar-sign-out"><LogOut size={16} /></button></div></div></aside>
    {mobileNav && <button className="mobile-scrim" aria-label="Close navigation" onClick={() => setMobileNav(false)} data-testid="button-close-nav" />}
    <div className="main-column"><header className="topbar"><button className="mobile-menu icon-button" onClick={() => setMobileNav(!mobileNav)} aria-label="Toggle navigation" data-testid="button-toggle-nav"><Menu size={19} /></button><div className="breadcrumb"><span>Daily Cash Log</span><span className="crumb-slash">/</span><b>{navLinks.find((x) => x.href === location)?.title || 'Workspace'}</b></div><div className="topbar-right"><span className="session-chip"><i /> {current ? roleLabel(current.role) : 'Cashier workspace'}</span><div className="top-avatar">{(current?.displayName || user?.firstName || 'U').slice(0, 1).toUpperCase()}</div></div></header><main className="content-area">{children}</main><footer className="app-footer"><span>DAILY CASH LOG</span><span>Count clearly. Close confidently.</span></footer></div>
  </div>;
}
function ProtectedLayout({ children }: { children: ReactNode }) {
  return <AccessGate><Shell>{children}</Shell></AccessGate>;
}
function HomeRoute() {
  return <><Show when="signed-out"><PublicHome /></Show><Show when="signed-in"><SignedInHome /></Show></>;
}
function SignedInHome() {
  const { isSignedIn } = useAuth();
  const session = useGetCurrentSession({ query: { enabled: !!isSignedIn, queryKey: getGetCurrentSessionQueryKey() } });
  if (session.isLoading) return <div className="center-state"><div className="loading-mark"><Banknote size={21} /></div><span>Opening your workspace…</span></div>;
  if (session.data?.role === 'CASHIER') return <EntryFormPage />;
  if (!session.data) return <AccessGate><DashboardPage /></AccessGate>;
  return <DashboardPage />;
}
function DashboardPage() {
  const [, setLocation] = useLocation();
  const q = useGetDashboard();
  const todayTotal = q.data?.today?.totalSales || 0;
  return <ProtectedLayout><PageHeader eyebrow="SHIFT OPERATIONS / OVERVIEW" title="Good day. Let’s close clean." detail="A live view of today’s cash handling and reconciliation." action={<button className="button button-primary" onClick={() => setLocation('/new-entry')} data-testid="button-new-entry"><Plus size={16} /> Record a shift</button>} />
    {q.isLoading ? <LoadingRows /> : q.isError ? <ErrorState retry={() => q.refetch()} /> : <><section className="metric-grid"><Metric label="Today’s sales" value={money(todayTotal)} note="Cash + POS + mobile" icon={<Landmark size={17} />} /><Metric label="Counted cash" value={money(q.data?.today?.totalCash)} note="Birr equivalent" icon={<Coins size={17} />} /><Metric label="Reconciliation" value={money(q.data?.today?.totalShortageOver)} note="Short / over against Z-report" icon={<Activity size={17} />} accent={q.data?.today?.totalShortageOver === 0 ? 'good' : 'warm'} /><Metric label="Entries this month" value={String(q.data?.entryCount || 0)} note="Recorded shifts" icon={<ClipboardList size={17} />} /></section>
      <section className="overview-grid"><div className="panel recent-panel"><div className="panel-heading"><div><span className="eyebrow">THE LATEST CLOSES</span><h2>Recent entries</h2></div><Link href="/entries" className="text-link" data-testid="link-all-entries">All records <ArrowRight size={14} /></Link></div>{q.data?.recentEntries?.length ? <EntryTable entries={q.data.recentEntries.slice(0, 6)} compact /> : <EmptyState title="No shifts recorded yet" detail="Your first completed cash count will appear here." action={<button className="button button-primary" onClick={() => setLocation('/new-entry')} data-testid="button-first-entry"><Plus size={15} /> Add first shift</button>} />}</div><div className="panel month-panel"><div className="eyebrow">MONTH TO DATE</div><h2>Sales at a glance</h2><div className="month-big">{money(q.data?.month?.totalSales)}</div><div className="month-caption">Total recorded sales</div><div className="month-breakdown"><div><span>Cash equivalent</span><b>{money(q.data?.month?.totalCash)}</b></div><div><span>Mobile banking</span><b>{money(q.data?.month?.totalMb)}</b></div><div><span>POS transactions</span><b>{money(q.data?.month?.totalPos)}</b></div><div className="month-diff"><span>Short / over</span><b>{money(q.data?.month?.totalShortageOver)}</b></div></div><Link href="/summary" className="button button-outline full-button" data-testid="link-month-summary">View daily summary <ArrowRight size={15} /></Link></div></section></>}
  </ProtectedLayout>;
}
function Metric({ label, value, note, icon, accent }: { label: string; value: string; note: string; icon: ReactNode; accent?: string }) {
  return <article className={`metric-card ${accent || ''}`} data-testid={`metric-${label.toLowerCase().replaceAll(' ', '-')}`}><div className="metric-top"><span>{label}</span><span className="metric-icon">{icon}</span></div><strong>{value}</strong><small>{note}</small></article>;
}
function EntryTable({ entries, compact = false, onEdit, onDelete }: { entries: CashLogEntry[]; compact?: boolean; onEdit?: (entry: CashLogEntry) => void; onDelete?: (entry: CashLogEntry) => void }) {
  return <div className="table-scroll"><table className="data-table"><thead><tr><th>DATE / SHIFT</th><th>STAFF</th><th>Z NO.</th><th>Z-REPORT</th><th>COUNTED TOTAL</th><th>SHORT / OVER</th>{!compact && <th aria-label="Actions" />}</tr></thead><tbody>{entries.map((entry) => <tr key={entry.id} data-testid={`row-entry-${entry.id}`}><td><b>{dateLabel(entry.date)}</b><small>{entry.shift || '—'} shift</small></td><td>{entry.staff}</td><td className="mono">{entry.zNo || '—'}</td><td className="mono">{money(entry.zReport)}</td><td className="mono strong">{money(entry.grandTotal)}</td><td><span className={`difference-pill ${entry.shortageOver === 0 ? 'diff-balanced' : entry.shortageOver < 0 ? 'diff-short' : 'diff-over'}`}>{entry.shortageOver > 0 ? '+' : ''}{money(entry.shortageOver)}</span></td>{!compact && <td><div className="row-actions"><button className="table-action" onClick={() => onEdit?.(entry)} data-testid={`button-edit-entry-${entry.id}`}>Edit</button><button className="table-action table-delete" onClick={() => onDelete?.(entry)} data-testid={`button-delete-entry-${entry.id}`}>Delete</button></div></td>}</tr>)}</tbody></table></div>;
}
function EntriesPage() {
  const qc = useQueryClient();
  const [search, setSearch] = useState('');
  const [dateFrom, setDateFrom] = useState('');
  const [dateTo, setDateTo] = useState('');
  const [editing, setEditing] = useState<CashLogEntry | null>(null);
  const [confirm, setConfirm] = useState<CashLogEntry | null>(null);
  const params = useMemo(() => ({ search: search || undefined, dateFrom: dateFrom || undefined, dateTo: dateTo || undefined }), [search, dateFrom, dateTo]);
  const q = useListCashLogEntries(params);
  const update = useUpdateCashLogEntry();
  const remove = useDeleteCashLogEntry();
  const invalidate = () => { qc.invalidateQueries({ queryKey: getListCashLogEntriesQueryKey() }); qc.invalidateQueries({ queryKey: getGetDashboardQueryKey() }); qc.invalidateQueries({ queryKey: getGetDailySummaryQueryKey() }); };
  return <ProtectedLayout><PageHeader eyebrow="RECORDS / SEARCH & REVIEW" title="Daily log" detail="Every recorded shift, kept in one place." action={<Link href="/new-entry" className="button button-primary" data-testid="link-add-entry"><Plus size={16} /> New entry</Link>} />
    <div className="filter-bar"><label className="search-field"><Search size={16} /><input type="search" placeholder="Find a cashier, shift, or Z number…" value={search} onChange={(e) => setSearch(e.target.value)} data-testid="input-entry-search" /></label><label className="date-filter"><span>From</span><input type="date" value={dateFrom} max={dateTo || undefined} onChange={(e) => setDateFrom(e.target.value)} data-testid="input-date-from" /></label><label className="date-filter"><span>To</span><input type="date" value={dateTo} min={dateFrom || undefined} onChange={(e) => setDateTo(e.target.value)} data-testid="input-date-to" /></label><button className="button button-quiet filter-reset" onClick={() => { setSearch(''); setDateFrom(''); setDateTo(''); }} data-testid="button-clear-filters"><Filter size={15} /> Clear</button></div>
    <section className="panel log-panel"><div className="panel-heading"><div><span className="eyebrow">SHARED REGISTER</span><h2>Shift records <span className="count-tag">{q.data?.length ?? '—'}</span></h2></div><span className="data-caption">Birr equivalent · local time</span></div>{q.isLoading ? <LoadingRows /> : q.isError ? <ErrorState retry={() => q.refetch()} /> : q.data?.length ? <EntryTable entries={q.data} onEdit={setEditing} onDelete={setConfirm} /> : <EmptyState title="No matching entries" detail={search || dateFrom || dateTo ? 'Try adjusting your search or date range.' : 'New shift entries will appear in the shared register.'} />}</section>
    {editing && <EntryEditor entry={editing} onClose={() => setEditing(null)} onSubmit={(data) => update.mutate({ id: editing.id, data }, { onSuccess: () => { invalidate(); setEditing(null); }, onError: () => {} })} pending={update.isPending} error={update.isError} />}
    {confirm && <ConfirmDialog title="Delete this shift entry?" detail={`This will remove the record for ${confirm.staff}, Z no. ${confirm.zNo || '—'}. This action cannot be undone.`} busy={remove.isPending} error={remove.isError} onCancel={() => setConfirm(null)} onConfirm={() => remove.mutate({ id: confirm.id }, { onSuccess: () => { invalidate(); setConfirm(null); }, onError: () => {} })} />}
  </ProtectedLayout>;
}
function EntryFormPage() {
  const qc = useQueryClient();
  const [, setLocation] = useLocation();
  const create = useCreateCashLogEntry();
  const ratesQ = useGetExchangeRates();
  const session = useGetCurrentSession({ query: { queryKey: getGetCurrentSessionQueryKey() } });
  const [formError, setFormError] = useState('');
  const [formNonce, setFormNonce] = useState(0);
  const [saved, setSaved] = useState(false);
  const isCashier = session.data?.role === 'CASHIER';
  const resetEntry = () => { setFormNonce((value) => value + 1); setFormError(''); };
  return <ProtectedLayout><PageHeader eyebrow="SHIFT OPERATIONS / NEW RECORD" title="Record a shift" detail="Count currency and payment methods, then check the balance against the Z-report." action={!isCashier && <Link href="/entries" className="button button-quiet" data-testid="link-cancel-entry"><ArrowLeft size={15} /> Back to log</Link>} />
    {saved && <div className="save-message" data-testid="status-entry-saved"><Check size={15} /> Shift saved to the shared cash log.</div>}
    {ratesQ.isLoading ? <LoadingRows /> : ratesQ.isError ? <ErrorState retry={() => ratesQ.refetch()} /> : <EntryEditor key={formNonce} rates={ratesQ.data} staffDefault="" onClose={() => isCashier ? resetEntry() : setLocation('/entries')} onSubmit={(data) => { setFormError(''); setSaved(false); create.mutate({ data }, { onSuccess: () => { qc.invalidateQueries({ queryKey: getListCashLogEntriesQueryKey() }); qc.invalidateQueries({ queryKey: getGetDashboardQueryKey() }); qc.invalidateQueries({ queryKey: getGetDailySummaryQueryKey() }); if (isCashier) { resetEntry(); setSaved(true); } else setLocation('/entries'); }, onError: () => setFormError('Entry could not be saved. Check the details and try again.') }); }} pending={create.isPending} error={create.isError || !!formError} fullPage />}
  </ProtectedLayout>;
}
const emptyInput: CashLogEntryInput = { date: today(), staff: '', shift: 'S1', zNo: '', zReport: 0, usdQty: 0, euroQty: 0, poundQty: 0, cadQty: 0, dirhamQty: 0, rialQty: 0, birrCash: 0, posUsdQty: 0, posBirr: 0, mb: 0 };
function EntryEditor({ entry, rates, staffDefault, onClose, onSubmit, pending, error, fullPage = false }: { entry?: CashLogEntry; rates?: ExchangeRates; staffDefault?: string; onClose: () => void; onSubmit: (data: CashLogEntryInput) => void; pending: boolean; error: boolean; fullPage?: boolean }) {
  const [values, setValues] = useState<CashLogEntryInput>(() => entry ? { date: entry.date, staff: entry.staff, shift: entry.shift, zNo: entry.zNo, zReport: entry.zReport, usdQty: entry.usdQty, euroQty: entry.euroQty, poundQty: entry.poundQty, cadQty: entry.cadQty, dirhamQty: entry.dirhamQty, rialQty: entry.rialQty, birrCash: entry.birrCash, posUsdQty: entry.posUsdQty, posBirr: entry.posBirr, mb: entry.mb } : { ...emptyInput, staff: staffDefault || '' });
  const set = (field: keyof CashLogEntryInput, value: string) => setValues((prev) => ({ ...prev, [field]: field === 'date' || field === 'staff' || field === 'shift' || field === 'zNo' ? value : Math.max(0, Number(value) || 0) }));
  const staffChoices = values.staff && !staffOptions.includes(values.staff) ? [...staffOptions, values.staff] : staffOptions;
  const shiftChoices = values.shift && !shiftOptions.includes(values.shift) ? [...shiftOptions, values.shift] : shiftOptions;
  const totalFx = currencies.reduce((sum, c) => sum + Number(values[c.qty] || 0) * Number(rates?.[c.id] || entry?.[c.rate] || 0), 0);
  const posUsd = Number(values.posUsdQty || 0) * Number(rates?.usd || entry?.posUsdBirr || 0);
  const total = totalFx + Number(values.birrCash || 0) + Number(values.posBirr || 0) + posUsd + Number(values.mb || 0);
  const diff = total - Number(values.zReport || 0);
  const input = (field: keyof CashLogEntryInput, label: string, kind: 'text' | 'number' | 'date' = 'number', hint?: string) => <label className="field"><span>{label}</span><input type={kind} min={kind === 'number' ? '0' : undefined} step={kind === 'number' ? '0.01' : undefined} value={values[field] as string | number} onChange={(e) => set(field, e.target.value)} placeholder={kind === 'number' ? '0.00' : ''} data-testid={`input-${field}`} />{hint && <small>{hint}</small>}</label>;
  return <div className={fullPage ? 'entry-editor full-entry-editor' : 'modal-backdrop'} onMouseDown={(e) => { if (!fullPage && e.target === e.currentTarget) onClose(); }}><form className={`entry-form ${fullPage ? 'entry-form-page' : 'entry-form-modal'}`} onSubmit={(e) => { e.preventDefault(); if (values.staff.trim()) onSubmit(values); }}>
    {!fullPage && <button type="button" className="modal-close icon-button" onClick={onClose} aria-label="Close" data-testid="button-close-edit"><X size={18} /></button>}
    <div className="eyebrow">{entry ? 'EDIT REGISTER ENTRY' : 'COUNT THE SHIFT'}</div><h2>{entry ? 'Update shift details' : 'Cash & payment count'}</h2><p className="form-intro">Enter the count from the till and payment reports. Totals update as you go.</p>
    <div className="form-section"><div className="section-title"><span>01</span><b>Shift details</b></div><div className="form-grid form-grid-four">{input('date', 'Business date', 'date')}<label className="field"><span>Cashier / Staff</span><select required value={values.staff} onChange={(e) => set('staff', e.target.value)} data-testid="input-staff"><option value="">Select cashier</option>{staffChoices.map((name) => <option key={name} value={name}>{name}</option>)}</select></label><label className="field"><span>Shift</span><select value={values.shift} onChange={(e) => set('shift', e.target.value)} data-testid="select-shift">{shiftChoices.map((shift) => <option key={shift} value={shift}>{shift}</option>)}</select></label>{input('zNo', 'Z-report no.', 'text')}</div></div>
    <div className="form-section"><div className="section-title"><span>02</span><b>Foreign currency</b><small>Quantity × current rate</small></div><div className="currency-grid">{currencies.map((c) => <div className="currency-row" key={c.id}><div className="currency-name"><b>{c.symbol}</b><span>{c.label}<small>Rate · {money(rates?.[c.id] || entry?.[c.rate])}</small></span></div><label className="qty-control"><span>Qty</span><input type="number" min="0" step="0.01" value={values[c.qty]} onChange={(e) => set(c.qty, e.target.value)} data-testid={`input-${c.qty}`} /></label><div className="currency-value"><span>Birr value</span><b>{money(Number(values[c.qty] || 0) * Number(rates?.[c.id] || entry?.[c.rate] || 0))}</b></div></div>)}</div></div>
    <div className="form-section"><div className="section-title"><span>03</span><b>Local cash & payments</b></div><div className="form-grid form-grid-three">{input('birrCash', 'Birr cash counted', 'number', 'Physical notes and coins')}{input('posBirr', 'POS · Birr', 'number', 'Card settlements in Birr')}{input('posUsdQty', 'POS · USD amount', 'number', `Rate · ${money(rates?.usd || entry?.posUsdBirr)}`)}{input('mb', 'Mobile banking', 'number', 'Transfer / mobile total')}{input('zReport', 'Z-report total', 'number', 'Sales per register report')}</div></div>
    <div className="reconciliation-card"><div><span className="eyebrow">CALCULATED CASH TOTAL</span><strong>{money(total)}</strong></div><div className="reconciliation-divider" /><div className="reconciliation-diff"><span>Difference vs Z-report</span><b className={diff === 0 ? 'text-good' : diff < 0 ? 'text-short' : 'text-over'}>{diff > 0 ? '+' : ''}{money(diff)}</b><small>{diff === 0 ? 'Balanced' : diff < 0 ? 'Short' : 'Over'}</small></div></div>
    {error && <div className="inline-error" data-testid="status-entry-error"><CircleAlert size={16} /> Unable to save this entry. Please try again.</div>}
    <div className="form-actions"><button type="button" className="button button-outline" onClick={onClose} data-testid="button-cancel-entry">{fullPage ? 'Cancel' : 'Discard changes'}</button><button className="button button-primary" type="submit" disabled={pending || !values.staff.trim()} data-testid="button-save-entry">{pending ? 'Saving…' : entry ? 'Save changes' : 'Save shift record'} {!pending && <ArrowRight size={15} />}</button></div>
  </form></div>;
}
function ConfirmDialog({ title, detail, busy, error, onCancel, onConfirm }: { title: string; detail: string; busy: boolean; error: boolean; onCancel: () => void; onConfirm: () => void }) {
  return <div className="modal-backdrop"><div className="confirm-modal"><div className="confirm-icon"><CircleAlert size={21} /></div><h2>{title}</h2><p>{detail}</p>{error && <div className="inline-error" data-testid="status-delete-error">Record could not be deleted. Try again.</div>}<div className="form-actions"><button className="button button-outline" onClick={onCancel} data-testid="button-cancel-delete">Keep entry</button><button className="button button-danger" onClick={onConfirm} disabled={busy} data-testid="button-confirm-delete">{busy ? 'Deleting…' : 'Delete record'}</button></div></div></div>;
}
function SummaryPage() {
  const [from, setFrom] = useState('');
  const [to, setTo] = useState('');
  const [exportFormat, setExportFormat] = useState<'excel' | 'pdf'>('excel');
  const params = useMemo(() => ({ dateFrom: from || undefined, dateTo: to || undefined }), [from, to]);
  const q = useGetDailySummary(params);
  const entriesQ = useListCashLogEntries(params);
  const ratesQ = useGetExchangeRates();
  const rows = q.data || [];
  const invalidRange = Boolean(from && to && from > to);
  const totals = rows.reduce((a, r) => ({ cash: a.cash + r.totalCash, mb: a.mb + r.totalMb, pos: a.pos + r.totalPos, sales: a.sales + r.totalSales, diff: a.diff + r.totalShortageOver }), { cash: 0, mb: 0, pos: 0, sales: 0, diff: 0 });
  const download = async () => {
    const entries = entriesQ.data || [];
    if (exportFormat === 'pdf') {
      const escapeHtml = (value: unknown) => String(value ?? '').replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;');
      const printWindow = window.open('', '_blank');
      if (!printWindow) return;
      const rangeLabel = from || to ? `${from || 'All dates'} to ${to || 'All dates'}` : 'All dates';
      const summaryTable = rows.map((row) => `<tr><td>${escapeHtml(dateKey(row.date))}</td><td>${money(row.totalCash)}</td><td>${money(row.totalMb)}</td><td>${money(row.totalPos)}</td><td>${money(row.totalSales)}</td><td>${money(row.totalShortageOver)}</td></tr>`).join('');
      const entryTable = entries.map((entry) => `<tr><td>${escapeHtml(dateKey(entry.date))}</td><td>${escapeHtml(entry.staff)}</td><td>${escapeHtml(entry.shift)}</td><td>${escapeHtml(entry.zNo)}</td><td>${money(entry.zReport)}</td><td>${money(entry.grandTotal)}</td><td>${money(entry.shortageOver)}</td></tr>`).join('');
      printWindow.document.write(`<!doctype html><html><head><meta charset="utf-8"><title>Daily Cash Log ${escapeHtml(rangeLabel)}</title><style>
        body{font:12px Arial,sans-serif;color:#19364f;padding:28px}h1{font-size:22px;margin:0 0 6px}h2{font-size:15px;margin:24px 0 8px}.sub{color:#597487;margin:0 0 20px}table{width:100%;border-collapse:collapse;margin-bottom:18px}th,td{padding:7px;border:1px solid #ccd9e2;text-align:left}th{background:#eaf2f7;color:#19364f;font-size:10px}td:nth-child(n+2){text-align:right;font-variant-numeric:tabular-nums}.totals{display:flex;gap:22px;flex-wrap:wrap;margin:12px 0 22px}.totals b{display:block;margin-top:4px}@media print{body{padding:0}h2{break-after:avoid}table{break-inside:auto}tr{break-inside:avoid}}</style></head><body>
        <h1>Daily Cash Log</h1><p class="sub">Date range: ${escapeHtml(rangeLabel)} · ${entries.length} shift records</p>
        <div class="totals"><div>SALES TOTAL<b>${money(totals.sales)}</b></div><div>CASH EQUIVALENT<b>${money(totals.cash)}</b></div><div>POS + MOBILE<b>${money(totals.pos + totals.mb)}</b></div><div>SHORT / OVER<b>${money(totals.diff)}</b></div></div>
        <h2>Daily totals</h2><table><thead><tr><th>Date</th><th>Cash</th><th>Mobile banking</th><th>POS</th><th>Total sales</th><th>Short / over</th></tr></thead><tbody>${summaryTable || '<tr><td colspan="6">No daily totals in this date range.</td></tr>'}</tbody></table>
        <h2>Shift records</h2><table><thead><tr><th>Date</th><th>Staff</th><th>Shift</th><th>Z no.</th><th>Z-report</th><th>Counted total</th><th>Short / over</th></tr></thead><tbody>${entryTable || '<tr><td colspan="7">No entries in this date range.</td></tr>'}</tbody></table>
        </body></html>`);
      printWindow.document.close();
      printWindow.focus();
      window.setTimeout(() => printWindow.print(), 250);
      return;
    }
    const { default: ExcelJS } = await import('exceljs');
    const workbook = new ExcelJS.Workbook();
    workbook.creator = 'Daily Cash Log';
    workbook.subject = 'Date-filtered cash and payment summary';
    workbook.created = new Date();

    const headerStyle = {
      font: { bold: true, color: { argb: 'FFF9F7F0' } },
      fill: { type: 'pattern' as const, pattern: 'solid' as const, fgColor: { argb: 'FF31594D' } },
      alignment: { vertical: 'middle' as const, wrapText: true },
    };
    const moneyFormat = '"Br "#,##0.00;[Red]-"Br "#,##0.00';
    const quantityFormat = '#,##0.##';
    const styleHeader = (sheet: Worksheet) => {
      const header = sheet.getRow(1);
      header.height = 32;
      header.eachCell((cell) => { cell.style = headerStyle; });
      sheet.views = [{ state: 'frozen', ySplit: 1 }];
      sheet.autoFilter = { from: 'A1', to: `${sheet.getColumn(sheet.columnCount).letter}1` };
    };

    const log = workbook.addWorksheet('Daily Log');
    log.columns = [
      { header: 'Date', key: 'date', width: 14 }, { header: 'Staff', key: 'staff', width: 20 },
      { header: 'Shift', key: 'shift', width: 10 }, { header: 'Z-No', key: 'zNo', width: 12 },
      { header: 'Z-Report', key: 'zReport', width: 18 }, { header: 'USD_Qty', key: 'usdQty', width: 14 },
      { header: 'USD_Birr (Auto)', key: 'usdBirr', width: 20 }, { header: 'Euro_Qty', key: 'euroQty', width: 14 },
      { header: 'Euro_Birr (Auto)', key: 'euroBirr', width: 20 }, { header: 'Pound_Qty', key: 'poundQty', width: 14 },
      { header: 'Pound_Birr (Auto)', key: 'poundBirr', width: 20 }, { header: 'CAD_Qty', key: 'cadQty', width: 14 },
      { header: 'CAD_Birr (Auto)', key: 'cadBirr', width: 20 }, { header: 'Dirham_Qty', key: 'dirhamQty', width: 14 },
      { header: 'Dirham_Birr (Auto)', key: 'dirhamBirr', width: 20 }, { header: 'Rial_Qty', key: 'rialQty', width: 14 },
      { header: 'Rial_Birr (Auto)', key: 'rialBirr', width: 20 }, { header: 'Birr_Cash', key: 'birrCash', width: 18 },
      { header: 'POS_USD_Qty', key: 'posUsdQty', width: 16 }, { header: 'POS_USD_Birr (Auto)', key: 'posUsdBirr', width: 23 },
      { header: 'POS_Birr', key: 'posBirr', width: 18 }, { header: 'MB', key: 'mb', width: 18 },
      { header: 'Grand_Total (Auto)', key: 'grandTotal', width: 23 }, { header: 'Shortage/Over (Auto)', key: 'shortageOver', width: 24 },
    ];
    const rateRowByCurrency = { usd: 2, euro: 3, pound: 4, cad: 5, dirham: 6, rial: 7 } as const;
    entries.forEach((entry) => {
      const rowNumber = log.rowCount + 1;
      const row = log.addRow([
        dateKey(entry.date), entry.staff, entry.shift, entry.zNo, entry.zReport, entry.usdQty,
        { formula: `F${rowNumber}*Rates!$B$${rateRowByCurrency.usd}`, result: entry.usdBirr },
        entry.euroQty, { formula: `H${rowNumber}*Rates!$B$${rateRowByCurrency.euro}`, result: entry.euroBirr },
        entry.poundQty, { formula: `J${rowNumber}*Rates!$B$${rateRowByCurrency.pound}`, result: entry.poundBirr },
        entry.cadQty, { formula: `L${rowNumber}*Rates!$B$${rateRowByCurrency.cad}`, result: entry.cadBirr },
        entry.dirhamQty, { formula: `N${rowNumber}*Rates!$B$${rateRowByCurrency.dirham}`, result: entry.dirhamBirr },
        entry.rialQty, { formula: `P${rowNumber}*Rates!$B$${rateRowByCurrency.rial}`, result: entry.rialBirr },
        entry.birrCash, entry.posUsdQty,
        { formula: `S${rowNumber}*Rates!$B$${rateRowByCurrency.usd}`, result: entry.posUsdBirr },
        entry.posBirr, entry.mb,
        { formula: `SUM(G${rowNumber},I${rowNumber},K${rowNumber},M${rowNumber},O${rowNumber},Q${rowNumber},R${rowNumber},T${rowNumber},U${rowNumber},V${rowNumber})`, result: entry.grandTotal },
        { formula: `W${rowNumber}-E${rowNumber}`, result: entry.shortageOver },
      ]);
      row.eachCell((cell, column) => {
        if (column >= 5) cell.numFmt = quantityFormat;
        if ([5, 7, 9, 11, 13, 15, 17, 18, 20, 21, 22, 23, 24].includes(column)) cell.numFmt = moneyFormat;
      });
      row.getCell(23).font = { bold: true, color: { argb: 'FF31594D' } };
    });
    styleHeader(log);

    const rates = workbook.addWorksheet('Rates');
    rates.columns = [{ header: 'Currency', key: 'currency', width: 18 }, { header: 'Daily Rate (Birr)', key: 'rate', width: 22 }];
    [
      ['USD', ratesQ.data?.usd || 0], ['Euro', ratesQ.data?.euro || 0],
      ['Pound', ratesQ.data?.pound || 0], ['CAD', ratesQ.data?.cad || 0],
      ['Dirham', ratesQ.data?.dirham || 0], ['Rial', ratesQ.data?.rial || 0],
    ].forEach(([currency, rate]) => {
      const row = rates.addRow([currency, rate]);
      row.getCell(2).numFmt = moneyFormat;
    });
    styleHeader(rates);

    const dailySummary = workbook.addWorksheet('Daily Summary');
    dailySummary.columns = [
      { header: 'Date', key: 'date', width: 16 }, { header: 'Total Cash (Birr)', key: 'cash', width: 22 },
      { header: 'Total MB', key: 'mb', width: 18 }, { header: 'Total POS (Birr)', key: 'pos', width: 22 },
      { header: 'Total Sales', key: 'sales', width: 22 }, { header: 'Total Shortage/Over', key: 'difference', width: 25 },
    ];
    rows.forEach((row) => {
      const rowNumber = dailySummary.rowCount + 1;
      const summaryRow = dailySummary.addRow([
        dateKey(row.date), row.totalCash, row.totalMb, row.totalPos,
        { formula: `SUM(B${rowNumber}:D${rowNumber})`, result: row.totalSales }, row.totalShortageOver,
      ]);
      summaryRow.eachCell((cell, column) => { if (column > 1) cell.numFmt = moneyFormat; });
      summaryRow.getCell(5).font = { bold: true, color: { argb: 'FF31594D' } };
    });
    const totalRowNumber = dailySummary.rowCount + 1;
    const periodRow = dailySummary.addRow([
      'PERIOD TOTAL',
      rows.length ? { formula: `SUM(B2:B${totalRowNumber - 1})`, result: totals.cash } : totals.cash,
      rows.length ? { formula: `SUM(C2:C${totalRowNumber - 1})`, result: totals.mb } : totals.mb,
      rows.length ? { formula: `SUM(D2:D${totalRowNumber - 1})`, result: totals.pos } : totals.pos,
      rows.length ? { formula: `SUM(E2:E${totalRowNumber - 1})`, result: totals.sales } : totals.sales,
      rows.length ? { formula: `SUM(F2:F${totalRowNumber - 1})`, result: totals.diff } : totals.diff,
    ]);
    periodRow.font = { bold: true, color: { argb: 'FF203C34' } };
    periodRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE8ECE4' } };
    periodRow.eachCell((cell, column) => { if (column > 1) cell.numFmt = moneyFormat; });
    styleHeader(dailySummary);

    try {
      const buffer = await workbook.xlsx.writeBuffer();
      const blob = new Blob([buffer as BlobPart], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `daily-cash-log-${today()}.xlsx`;
      a.click();
      window.setTimeout(() => URL.revokeObjectURL(url), 1000);
    } catch (error) {
      console.error('Failed to generate the Excel workbook', error);
      window.alert('The Excel file could not be created. Please try again.');
    }
  };
  return <ProtectedLayout><PageHeader eyebrow="REVIEW / DATE-GROUPED TOTALS" title="Daily summary" detail="A date-by-date view of cash, mobile, POS, sales, and reconciliation." action={<div className="export-controls"><select aria-label="Export format" value={exportFormat} onChange={(e) => setExportFormat(e.target.value as 'excel' | 'pdf')} data-testid="select-export-format"><option value="excel">Excel</option><option value="pdf">PDF</option></select><button className="button button-outline" onClick={download} disabled={!entriesQ.data?.length || entriesQ.isLoading || ratesQ.isLoading || entriesQ.isError || ratesQ.isError || invalidRange} data-testid="button-export-summary"><Download size={16} /> Export {exportFormat === 'excel' ? 'Excel' : 'PDF'}</button></div>} />
    <div className="filter-bar summary-filter"><label className="date-filter"><span>From</span><input type="date" value={from} max={to || undefined} onChange={(e) => setFrom(e.target.value)} data-testid="input-summary-from" /></label><label className="date-filter"><span>To</span><input type="date" value={to} min={from || undefined} onChange={(e) => setTo(e.target.value)} data-testid="input-summary-to" /></label><button className="button button-quiet" onClick={() => { setFrom(''); setTo(''); }} data-testid="button-reset-summary">Reset dates</button><span className="range-note"><Filter size={14} /> {rows.length} day{rows.length === 1 ? '' : 's'} in view</span>{invalidRange && <span className="range-error" role="alert">End date must be on or after start date.</span>}</div>
    <section className="summary-highlights"><div><span>SALES TOTAL</span><b>{money(totals.sales)}</b></div><div><span>CASH EQUIVALENT</span><b>{money(totals.cash)}</b></div><div><span>POS + MOBILE</span><b>{money(totals.pos + totals.mb)}</b></div><div><span>SHORT / OVER</span><b className={totals.diff === 0 ? 'text-good' : 'text-short'}>{money(totals.diff)}</b></div></section>
     <section className="panel summary-panel"><div className="panel-heading"><div><span className="eyebrow">CLOSEOUT HISTORY</span><h2>Daily totals</h2></div><span className="data-caption">Birr equivalent</span></div>{q.isLoading ? <LoadingRows /> : q.isError ? <ErrorState retry={() => q.refetch()} /> : rows.length ? <div className="table-scroll"><table className="data-table summary-table"><thead><tr><th>DATE</th><th>CASH</th><th>MOBILE BANKING</th><th>POS</th><th>TOTAL SALES</th><th>SHORT / OVER</th></tr></thead><tbody>{rows.map((row) => <tr key={dateKey(row.date)} data-testid={`row-summary-${dateKey(row.date)}`}><td><b>{dateLabel(row.date)}</b></td><td className="mono">{money(row.totalCash)}</td><td className="mono">{money(row.totalMb)}</td><td className="mono">{money(row.totalPos)}</td><td className="mono strong">{money(row.totalSales)}</td><td className={`mono ${row.totalShortageOver === 0 ? 'text-good' : 'text-short'}`}>{money(row.totalShortageOver)}</td></tr>)}<tr className="total-row"><td><b>Period total</b></td><td className="mono">{money(totals.cash)}</td><td className="mono">{money(totals.mb)}</td><td className="mono">{money(totals.pos)}</td><td className="mono strong">{money(totals.sales)}</td><td className="mono">{money(totals.diff)}</td></tr></tbody></table></div> : <EmptyState title="No daily totals for this range" detail="Choose another date range or record a shift to begin building the summary." />}</section>
      <div className="export-note"><FileSpreadsheet size={15} /><span>Exports include only records in the selected date range. PDF opens the print dialog, where you can save it as a PDF file.</span></div>
  </ProtectedLayout>;
}
function TeamPage() {
  const qc = useQueryClient();
  const q = useListTeamUsers();
  const add = useCreateTeamUser();
  const edit = useUpdateTeamUser();
  const revoke = useRevokeTeamUser();
  const [adding, setAdding] = useState(false);
  const [form, setForm] = useState<TeamUserInput>({ email: '', displayName: '', password: '', role: 'CASHIER' });
  const [error, setError] = useState('');
  const [successMessage, setSuccessMessage] = useState('');
  const refresh = () => qc.invalidateQueries({ queryKey: getListTeamUsersQueryKey() });
  const submitNew = (e: FormEvent) => { e.preventDefault(); setError(''); setSuccessMessage(''); add.mutate({ data: form }, { onSuccess: () => { refresh(); setAdding(false); setForm({ email: '', displayName: '', password: '', role: 'CASHIER' }); setSuccessMessage('Team member added. If the email already had an account, its existing password stays unchanged.'); }, onError: (err) => setError(apiErrorMessage(err, 'Could not add this team member. Please check the email and password requirements.')) }); };
  const editUser = (user: TeamUser) => { const data: TeamUserUpdate = { displayName: user.displayName, role: user.role, active: user.active }; edit.mutate({ id: user.id, data }, { onSuccess: refresh, onError: () => setError('Could not update access. Try again.') }); };
  const revokeUser = (user: TeamUser) => { if (window.confirm(`Revoke access for ${user.displayName}?`)) revoke.mutate({ id: user.id }, { onSuccess: refresh, onError: () => setError('Could not revoke access. Try again.') }); };
  return <ProtectedLayout><PageHeader eyebrow="WORKSPACE / PEOPLE & PERMISSIONS" title="Team access" detail="Manage who can record and review daily cash closeouts." action={<button className="button button-primary" onClick={() => { setError(''); setSuccessMessage(''); setAdding(true); }} data-testid="button-add-team-user"><Plus size={16} /> Add team member</button>} />
    <div className="team-summary"><div className="team-summary-icon"><ShieldCheck size={19} /></div><div><b>Access is role-based</b><p>Super users manage the workspace. Main cashiers oversee daily operations. Cashiers record shift entries.</p></div><span>{q.data?.length || 0} PEOPLE</span></div>
    {error && <div className="inline-error" data-testid="status-team-error"><CircleAlert size={15} />{error}</div>}
    {successMessage && <div className="save-message" role="status" data-testid="status-team-success">{successMessage}</div>}
    <section className="panel team-panel"><div className="panel-heading"><div><span className="eyebrow">AUTHORIZED USERS</span><h2>Team directory <span className="count-tag">{q.data?.length ?? '—'}</span></h2></div><span className="data-caption">Changes apply immediately</span></div>{q.isLoading ? <LoadingRows /> : q.isError ? <ErrorState retry={() => q.refetch()} /> : q.data?.length ? <div className="team-list">{q.data.map((member) => <div className="team-row" key={member.id} data-testid={`row-team-user-${member.id}`}><div className="team-avatar">{member.displayName.slice(0, 1).toUpperCase()}</div><div className="team-person"><b>{member.displayName}</b><span>{member.email}</span></div><div className="role-select-wrap"><select value={member.role} onChange={(e) => editUser({ ...member, role: e.target.value as TeamUser['role'] })} data-testid={`select-role-${member.id}`} aria-label={`Role for ${member.displayName}`}>{roles.map((role) => <option value={role} key={role}>{roleLabel(role)}</option>)}</select><ChevronDown size={14} /></div><span className={`access-status ${member.active ? 'active' : ''}`}><i />{member.active ? 'Active' : 'Inactive'}</span><span className="last-active">{member.lastActiveAt ? `Seen ${new Date(member.lastActiveAt).toLocaleDateString()}` : 'No recent activity'}</span><button className="table-action table-delete" onClick={() => revokeUser(member)} data-testid={`button-revoke-${member.id}`}>Revoke</button></div>)}</div> : <EmptyState title="No team members yet" detail="Add a cashier or supervisor to begin sharing daily records." />}</section>
    {adding && <div className="modal-backdrop"><form className="simple-modal" onSubmit={submitNew}><button type="button" className="modal-close icon-button" onClick={() => setAdding(false)} aria-label="Close" data-testid="button-close-team-form"><X size={18} /></button><div className="eyebrow">TEAM / ACCESS</div><h2>Add a team member</h2><p>Create a new login with this password. If this email already has an account, the existing password stays unchanged.</p><label className="field"><span>Display name</span><input required value={form.displayName} onChange={(e) => setForm({ ...form, displayName: e.target.value })} data-testid="input-team-name" /></label><label className="field"><span>Email address</span><input required type="email" value={form.email} onChange={(e) => setForm({ ...form, email: e.target.value })} data-testid="input-team-email" /></label><label className="field"><span>Password</span><input required type="password" minLength={8} autoComplete="new-password" value={form.password} onChange={(e) => setForm({ ...form, password: e.target.value })} data-testid="input-team-password" /><small>Use at least 8 characters and share it with the team member securely.</small></label><label className="field"><span>Role</span><select value={form.role} onChange={(e) => setForm({ ...form, role: e.target.value as TeamUserInput['role'] })} data-testid="select-team-role">{roles.map((r) => <option key={r} value={r}>{roleLabel(r)}</option>)}</select></label>{error && <div className="inline-error">{error}</div>}<div className="form-actions"><button type="button" className="button button-outline" onClick={() => setAdding(false)} data-testid="button-cancel-team">Cancel</button><button className="button button-primary" disabled={add.isPending} data-testid="button-save-team">{add.isPending ? 'Adding…' : 'Add member'} <ArrowRight size={15} /></button></div></form></div>}
  </ProtectedLayout>;
}
function SettingsPage() {
  const qc = useQueryClient();
  const ratesQ = useGetExchangeRates();
  const sheetQ = useGetSheetSetup();
  const save = useUpdateExchangeRates();
  const setup = useCreateDailyCashSpreadsheet();
  const [rates, setRates] = useState<ExchangeRates | null>(null);
  const [saveMessage, setSaveMessage] = useState('');
  const [setupMessage, setSetupMessage] = useState('');
  useEffect(() => { if (ratesQ.data && !rates) setRates(ratesQ.data); }, [ratesQ.data, rates]);
  const rateNames = [{ key: 'usd', name: 'US dollar', code: 'USD' }, { key: 'euro', name: 'Euro', code: 'EUR' }, { key: 'pound', name: 'Pound sterling', code: 'GBP' }, { key: 'cad', name: 'Canadian dollar', code: 'CAD' }, { key: 'dirham', name: 'UAE dirham', code: 'AED' }, { key: 'rial', name: 'Saudi riyal', code: 'SAR' }] as const;
  return <ProtectedLayout><PageHeader eyebrow="WORKSPACE / CONFIGURATION" title="Settings" detail="Keep exchange rates current and review the shared spreadsheet connection." />
    <section className="settings-section"><div className="settings-intro"><div className="settings-icon"><Coins size={19} /></div><div><span className="eyebrow">CURRENCY CONVERSION</span><h2>Exchange rates</h2><p>Rates are applied to foreign cash and USD POS quantities when a shift is recorded.</p></div></div>
      <div className="panel rates-panel">{ratesQ.isLoading ? <LoadingRows /> : ratesQ.isError ? <ErrorState retry={() => ratesQ.refetch()} /> : <><div className="rate-grid">{rateNames.map((r) => <label className="rate-row" key={r.key}><div><b>{r.code}</b><span>{r.name}</span></div><div className="rate-input"><span>Br</span><input type="number" min="0" step="0.01" value={rates?.[r.key] ?? ''} onChange={(e) => setRates((prev) => ({ ...(prev || ratesQ.data!), [r.key]: Number(e.target.value) }))} data-testid={`input-rate-${r.key}`} /></div></label>)}</div><div className="rate-footer"><span>All exchange rates are expressed in Ethiopian birr.</span><button className="button button-primary" onClick={() => { if (rates) save.mutate({ data: rates }, { onSuccess: () => { qc.invalidateQueries({ queryKey: getGetExchangeRatesQueryKey() }); qc.invalidateQueries({ queryKey: getListCashLogEntriesQueryKey() }); qc.invalidateQueries({ queryKey: getGetDashboardQueryKey() }); qc.invalidateQueries({ queryKey: getGetDailySummaryQueryKey() }); setSaveMessage('Rates saved and the workbook totals have recalculated.'); }, onError: () => setSaveMessage('Rates could not be saved. Please try again.') }); }} disabled={!rates || save.isPending} data-testid="button-save-rates">{save.isPending ? 'Saving…' : <><Check size={15} /> Save rates</>}</button></div>{saveMessage && <div className={`save-message ${save.isError ? 'save-error' : ''}`} data-testid="status-rates-save">{save.isError && <CircleAlert size={15} />}{!save.isError && <Check size={15} />}{saveMessage}</div>}</>}</div>
    </section>
    <section className="settings-section sheet-section"><div className="settings-intro"><div className="settings-icon sheet-icon"><FileSpreadsheet size={19} /></div><div><span className="eyebrow">SHARED RECORDS</span><h2>Google Sheets</h2><p>Keep a spreadsheet copy available to supervisors and authorized staff.</p></div></div>
      <div className="panel sheet-panel">{sheetQ.isLoading ? <LoadingRows /> : sheetQ.isError ? <ErrorState retry={() => sheetQ.refetch()} /> : <><div className="sheet-status-row"><div className={`sheet-status-mark ${sheetQ.data?.configured ? 'sheet-connected' : ''}`}>{sheetQ.data?.configured ? <Check size={20} /> : <FileSpreadsheet size={20} />}</div><div><b>{sheetQ.data?.configured ? 'Spreadsheet connected' : 'No spreadsheet connected'}</b><p>{sheetQ.data?.configured ? 'Daily records use formula columns and the workbook staff list.' : 'Create the daily cash spreadsheet from this workspace.'}</p></div>{sheetQ.data?.configured && <span className="connected-badge">CONNECTED</span>}</div>{sheetQ.data?.spreadsheetUrl && <a className="sheet-link" href={sheetQ.data.spreadsheetUrl} target="_blank" rel="noreferrer" data-testid="link-google-sheet"><ExternalLink size={15} /> Open Google spreadsheet</a>}<button className="button button-primary" onClick={() => { setSetupMessage(''); setup.mutate(undefined, { onSuccess: () => { qc.invalidateQueries({ queryKey: getGetSheetSetupQueryKey() }); setSetupMessage(sheetQ.data?.configured ? 'Formula columns and cashier list restored.' : 'Spreadsheet created with formula columns and the cashier list.'); } }); }} disabled={setup.isPending} data-testid={sheetQ.data?.configured ? 'button-restore-sheet-template' : 'button-create-spreadsheet'}>{setup.isPending ? 'Updating spreadsheet…' : sheetQ.data?.configured ? <><RefreshCw size={15} /> Restore formulas & staff list</> : <><Plus size={15} /> Create daily spreadsheet</>}</button>{setupMessage && <div className="save-message" data-testid="status-sheet-setup">{setupMessage}</div>}{setup.isError && <div className="inline-error" data-testid="status-sheet-error"><CircleAlert size={15} />The spreadsheet could not be updated. Please try again.</div>}</>}</div>
    </section>
    <div className="settings-footnote"><ShieldCheck size={16} /><span>Only authorized workspace users can access these settings and shared records.</span></div>
  </ProtectedLayout>;
}
function ClerkCacheInvalidator() {
  const { addListener } = useClerk();
  const client = useQueryClient();
  useEffect(() => addListener(({ user }) => { if (user) client.invalidateQueries({ queryKey: getGetCurrentSessionQueryKey() }); }), [addListener, client]);
  return null;
}
function RoutedErrorBoundary({ children }: { children: ReactNode }) {
  const [location] = useLocation();
  return <ErrorBoundary resetKey={location}>{children}</ErrorBoundary>;
}
function ClerkRoutes() {
  const [, setLocation] = useLocation();
  return <ClerkProvider publishableKey={clerkPubKey!} proxyUrl={clerkProxyUrl} appearance={clerkAppearance} signInUrl={`${basePath}/sign-in`} signUpUrl={`${basePath}/sign-up`} localization={{ signIn: { start: { title: 'Welcome back', subtitle: 'Sign in to your shift workspace' } }, signUp: { start: { title: 'Join your team', subtitle: 'Create your Daily Cash Log account' } } }} routerPush={(to) => setLocation(stripBase(to))} routerReplace={(to) => setLocation(stripBase(to), { replace: true })}><Routes /></ClerkProvider>;
}
function Routes() {
  return <RoutedErrorBoundary><ClerkCacheInvalidator /><Switch>
    <Route path="/" component={HomeRoute} />
    <Route path="/sign-in/*?" component={() => <AuthPage kind="sign-in" />} />
    <Route path="/sign-up/*?" component={() => <AuthPage kind="sign-up" />} />
    <Route path="/dashboard" component={() => <RoleGate allowed={['SUPER_USER', 'MAIN_CASHIER']}><DashboardPage /></RoleGate>} />
    <Route path="/entries" component={() => <RoleGate allowed={['SUPER_USER', 'MAIN_CASHIER']}><EntriesPage /></RoleGate>} />
    <Route path="/new-entry" component={() => <RoleGate allowed={['SUPER_USER', 'MAIN_CASHIER', 'CASHIER']}><EntryFormPage /></RoleGate>} />
    <Route path="/summary" component={() => <RoleGate allowed={['SUPER_USER', 'MAIN_CASHIER']}><SummaryPage /></RoleGate>} />
    <Route path="/team" component={() => <RoleGate allowed={['SUPER_USER']}><TeamPage /></RoleGate>} />
    <Route path="/settings" component={() => <RoleGate allowed={['SUPER_USER']}><SettingsPage /></RoleGate>} />
    <Route component={NotFound} />
  </Switch></RoutedErrorBoundary>;
}
function App() {
  if (!clerkPubKey) return <div className="center-state"><CircleAlert size={26} /><strong>Authentication isn’t configured</strong><p>Set up the workspace Clerk provider to sign in to Daily Cash Log.</p></div>;
  return <QueryClientProvider client={queryClient}><TooltipProvider><WouterRouter base={basePath}><ClerkRoutes /></WouterRouter><Toaster /></TooltipProvider></QueryClientProvider>;
}

export default App;
