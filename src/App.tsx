import { useMemo, useState, type CSSProperties } from "react";
import {
  BarChart3,
  BookOpenCheck,
  Calculator,
  Check,
  ChevronRight,
  CircleDollarSign,
  DatabaseZap,
  FileSpreadsheet,
  Landmark,
  LayoutDashboard,
  LineChart,
  LoaderCircle,
  PieChart,
  Search,
  ShieldCheck,
  Sparkles,
  TableProperties,
  WandSparkles,
  X,
} from "lucide-react";
import { formulaTools } from "./data/formulas";
import {
  buildExecutiveSummary,
  cleanSelection,
  createSelectionChart,
  flagRiskValues,
  insertFormula,
  isExcelHost,
  selectionSummary,
  writeLoanAnalysis,
} from "./lib/excel";
import type { ActionResult, ChartKind, LoanInput, ToolSection } from "./types";

const demoRows = [
  ["Account", "Balance", "DPD", "Risk"],
  ["CHK-1024", "$48,230", "0", "Low"],
  ["LOC-2048", "$92,100", "14", "Low"],
  ["CRE-4096", "$31,880", "42", "Review"],
  ["MTG-8192", "$246,500", "0", "Low"],
  ["CRE-1638", "-$1,240", "68", "High"],
];

const navItems: Array<{ id: ToolSection; label: string; icon: typeof LayoutDashboard }> = [
  { id: "home", label: "Home", icon: LayoutDashboard },
  { id: "formulas", label: "Formulas", icon: Calculator },
  { id: "banking", label: "Banking", icon: Landmark },
  { id: "charts", label: "Charts", icon: BarChart3 },
  { id: "audit", label: "Audit", icon: ShieldCheck },
];

const initialLoan: LoanInput = {
  principal: 250000,
  annualRate: 6.5,
  years: 15,
  collateralValue: 340000,
  annualIncome: 155000,
  annualDebt: 72000,
};

function money(value: number) {
  return new Intl.NumberFormat("en-US", {
    style: "currency",
    currency: "USD",
    maximumFractionDigits: 0,
  }).format(value);
}

function App() {
  const [active, setActive] = useState<ToolSection>("home");
  const [search, setSearch] = useState("");
  const [formulaCategory, setFormulaCategory] = useState("All");
  const [loan, setLoan] = useState<LoanInput>(initialLoan);
  const [chart, setChart] = useState<ChartKind>("column");
  const [busy, setBusy] = useState<string | null>(null);
  const [message, setMessage] = useState<ActionResult | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [demoFlags, setDemoFlags] = useState(false);
  const connected = isExcelHost();

  const monthlyRate = loan.annualRate / 100 / 12;
  const periods = loan.years * 12;
  const monthlyPayment =
    monthlyRate === 0
      ? loan.principal / periods
      : (loan.principal * monthlyRate * (1 + monthlyRate) ** periods) /
        ((1 + monthlyRate) ** periods - 1);
  const totalInterest = monthlyPayment * periods - loan.principal;
  const ltv = loan.collateralValue > 0 ? loan.principal / loan.collateralValue : 0;
  const dscr = loan.annualDebt > 0 ? loan.annualIncome / loan.annualDebt : 0;

  const filteredFormulas = useMemo(
    () =>
      formulaTools.filter((tool) => {
        const categoryMatch = formulaCategory === "All" || tool.category === formulaCategory;
        const query = search.trim().toLowerCase();
        const searchMatch =
          !query ||
          tool.name.toLowerCase().includes(query) ||
          tool.description.toLowerCase().includes(query);
        return categoryMatch && searchMatch;
      }),
    [formulaCategory, search],
  );

  async function run(
    key: string,
    action: () => Promise<ActionResult>,
    demoResult: ActionResult,
  ) {
    setBusy(key);
    setError(null);
    try {
      const result = connected ? await action() : demoResult;
      setMessage(result);
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : "Something went wrong. Try again.");
    } finally {
      setBusy(null);
    }
  }

  function changeLoan(field: keyof LoanInput, value: string) {
    const parsed = Number(value);
    setLoan((current) => ({ ...current, [field]: Number.isFinite(parsed) ? parsed : 0 }));
  }

  return (
    <div className="app-shell">
      <header className="topbar">
        <div className="brand">
          <div className="brand-mark">LL</div>
          <div>
            <strong>LedgerLens</strong>
            <span>Finance tools for Excel</span>
          </div>
        </div>
        <div className={`connection ${connected ? "live" : "demo"}`}>
          <span />
          {connected ? "Excel connected" : "Interactive demo"}
        </div>
      </header>

      <div className="workspace">
        <aside className="sidebar" aria-label="LedgerLens tools">
          {navItems.map((item) => {
            const Icon = item.icon;
            return (
              <button
                key={item.id}
                type="button"
                className={active === item.id ? "active" : ""}
                onClick={() => setActive(item.id)}
                aria-current={active === item.id ? "page" : undefined}
              >
                <Icon size={18} aria-hidden="true" />
                <span>{item.label}</span>
              </button>
            );
          })}
          <div className="sidebar-note">
            <ShieldCheck size={18} />
            <span>No customer data leaves the workbook.</span>
          </div>
        </aside>

        <main className="content">
          {active === "home" && (
            <section className="section-stack">
              <div className="hero-card">
                <div>
                  <p className="eyebrow"><Sparkles size={14} /> Finance operations, simplified</p>
                  <h1>Turn raw workbook data into a decision.</h1>
                  <p>
                    Build banking formulas, credit reviews, charts, and management summaries without hunting through menus.
                  </p>
                  <div className="hero-actions">
                    <button type="button" className="primary" onClick={() => setActive("formulas")}>
                      Open formula library <ChevronRight size={17} />
                    </button>
                    <button
                      type="button"
                      className="secondary"
                      onClick={() => run("selection", selectionSummary, { title: "Demo range selected", detail: "Accounts!A1:D6 · 6 rows × 4 columns" })}
                    >
                      Check selection
                    </button>
                  </div>
                </div>
                <div className="hero-stat">
                  <span>12</span>
                  <small>one-click workflows</small>
                </div>
              </div>

              <div className="metric-grid">
                <article><CircleDollarSign /><span>Exposure</span><strong>$416.2K</strong><small>Selected portfolio</small></article>
                <article><ShieldCheck /><span>Risk flags</span><strong>2</strong><small>Values need review</small></article>
                <article><DatabaseZap /><span>Data quality</span><strong>96%</strong><small>Ready for reporting</small></article>
              </div>

              <div className="panel demo-workbook">
                <div className="panel-heading">
                  <div>
                    <p className="eyebrow">Workbook preview</p>
                    <h2>Commercial portfolio</h2>
                  </div>
                  <span className="range-pill">A1:D6</span>
                </div>
                <div className="sheet-table" role="table" aria-label="Sample banking data">
                  {demoRows.map((row, rowIndex) =>
                    row.map((cell, cellIndex) => (
                      <div
                        role="cell"
                        key={`${rowIndex}-${cellIndex}`}
                        className={`${rowIndex === 0 ? "sheet-head" : ""} ${demoFlags && (cell === "-$1,240" || cell === "High") ? "risk-cell" : ""}`}
                      >
                        {cell}
                      </div>
                    )),
                  )}
                </div>
              </div>
            </section>
          )}

          {active === "formulas" && (
            <section className="section-stack">
              <div className="section-title">
                <p className="eyebrow"><Calculator size={14} /> Formula library</p>
                <h1>Reliable formulas, inserted correctly.</h1>
                <p>Select the source cells in Excel, then choose a formula. LedgerLens places the labeled result directly below your data.</p>
              </div>
              <div className="filter-row">
                <label className="search-box">
                  <Search size={17} />
                  <span className="sr-only">Search formulas</span>
                  <input value={search} onChange={(event) => setSearch(event.target.value)} placeholder="Search formulas" />
                </label>
                <div className="chips" aria-label="Formula categories">
                  {["All", "Core", "Credit", "Investment", "Risk"].map((category) => (
                    <button key={category} type="button" className={formulaCategory === category ? "selected" : ""} onClick={() => setFormulaCategory(category)}>{category}</button>
                  ))}
                </div>
              </div>
              <div className="tool-grid">
                {filteredFormulas.map((tool) => (
                  <article className="tool-card" key={tool.id}>
                    <div className="tool-card-top"><span>{tool.category}</span><Calculator size={18} /></div>
                    <h3>{tool.name}</h3>
                    <p>{tool.description}</p>
                    {tool.requirement && <small>{tool.requirement}</small>}
                    <button
                      type="button"
                      onClick={() => run(tool.id, () => insertFormula(tool.name, tool.formula, tool.format), { title: `${tool.name} inserted`, detail: "Demo result added below the selected range." })}
                      disabled={busy !== null}
                    >
                      {busy === tool.id ? <LoaderCircle className="spin" size={16} /> : <WandSparkles size={16} />}
                      Insert formula
                    </button>
                  </article>
                ))}
              </div>
            </section>
          )}

          {active === "banking" && (
            <section className="section-stack">
              <div className="section-title">
                <p className="eyebrow"><Landmark size={14} /> Credit analysis</p>
                <h1>Build a review-ready loan analysis.</h1>
                <p>Enter the deal terms. LedgerLens calculates payment, total interest, LTV, DSCR, and a policy signal.</p>
              </div>
              <div className="banking-layout">
                <form className="panel input-panel" onSubmit={(event) => event.preventDefault()}>
                  <h2>Deal assumptions</h2>
                  <div className="form-grid">
                    {[
                      ["principal", "Loan principal", "$"],
                      ["annualRate", "Annual rate", "%"],
                      ["years", "Term", "years"],
                      ["collateralValue", "Collateral value", "$"],
                      ["annualIncome", "Annual income", "$"],
                      ["annualDebt", "Annual debt", "$"],
                    ].map(([field, label, suffix]) => (
                      <label key={field}>
                        <span>{label}</span>
                        <div className="number-input"><input type="number" min="0" step={field === "annualRate" ? "0.01" : "1"} value={loan[field as keyof LoanInput]} onChange={(event) => changeLoan(field as keyof LoanInput, event.target.value)} /><small>{suffix}</small></div>
                      </label>
                    ))}
                  </div>
                  <button
                    type="button"
                    className="primary full"
                    onClick={() => run("loan", () => writeLoanAnalysis(loan), { title: "Credit analysis created", detail: "A formula-driven analysis sheet was generated in demo mode." })}
                    disabled={busy !== null || loan.principal <= 0 || loan.years <= 0}
                  >
                    {busy === "loan" ? <LoaderCircle className="spin" size={17} /> : <FileSpreadsheet size={17} />}
                    Write analysis to workbook
                  </button>
                </form>
                <div className="panel result-panel">
                  <div className="result-header"><span>Live assessment</span><strong className={ltv > 0.8 || dscr < 1.25 ? "review" : "pass"}>{ltv > 0.8 || dscr < 1.25 ? "Review" : "Within policy"}</strong></div>
                  <div className="big-result"><span>Monthly payment</span><strong>{money(monthlyPayment)}</strong></div>
                  <div className="result-list">
                    <div><span>Total interest</span><strong>{money(totalInterest)}</strong></div>
                    <div><span>Loan-to-value</span><strong>{(ltv * 100).toFixed(1)}%</strong></div>
                    <div><span>Debt-service coverage</span><strong>{dscr.toFixed(2)}x</strong></div>
                  </div>
                  <div className="policy-note"><ShieldCheck size={18} /><p>Demo policy flags LTV above 80% or DSCR below 1.25x. Institutions can adapt thresholds to internal policy.</p></div>
                </div>
              </div>
            </section>
          )}

          {active === "charts" && (
            <section className="section-stack">
              <div className="section-title">
                <p className="eyebrow"><BarChart3 size={14} /> Chart studio</p>
                <h1>Build management-ready visuals.</h1>
                <p>Select an Excel table with headers, choose a view, and LedgerLens places the chart beside your data.</p>
              </div>
              <div className="chart-layout">
                <div className="panel chart-options">
                  {([
                    ["column", "Column", BarChart3, "Compare balances, products, or branches."],
                    ["line", "Trend", LineChart, "Show changes across dates or periods."],
                    ["pie", "Composition", PieChart, "Explain portfolio mix or exposure."],
                  ] as const).map(([id, label, Icon, detail]) => (
                    <button type="button" key={id} className={chart === id ? "selected" : ""} onClick={() => setChart(id)}><Icon size={22} /><span><strong>{label}</strong><small>{detail}</small></span><Check size={18} /></button>
                  ))}
                  <button type="button" className="primary full" onClick={() => run("chart", () => createSelectionChart(chart), { title: "Chart created", detail: `${chart} chart added from demo portfolio data.` })} disabled={busy !== null}>{busy === "chart" ? <LoaderCircle className="spin" size={17} /> : <BarChart3 size={17} />}Create chart from selection</button>
                </div>
                <div className="panel chart-preview">
                  <div className="panel-heading"><div><p className="eyebrow">Preview</p><h2>Exposure by product</h2></div><span className="range-pill">Live</span></div>
                  {chart === "pie" ? (
                    <div className="pie-preview"><div className="donut" /><ul><li><span />Mortgage 59%</li><li><span />Credit 22%</li><li><span />LOC 19%</li></ul></div>
                  ) : (
                    <div className={`bars ${chart === "line" ? "line-mode" : ""}`}><div style={{ "--h": "48%" } as CSSProperties}><span>$48K</span></div><div style={{ "--h": "72%" } as CSSProperties}><span>$92K</span></div><div style={{ "--h": "34%" } as CSSProperties}><span>$32K</span></div><div style={{ "--h": "94%" } as CSSProperties}><span>$247K</span></div><div style={{ "--h": "18%" } as CSSProperties}><span>-$1K</span></div></div>
                  )}
                </div>
              </div>
            </section>
          )}

          {active === "audit" && (
            <section className="section-stack">
              <div className="section-title">
                <p className="eyebrow"><ShieldCheck size={14} /> Data controls</p>
                <h1>Clean, flag, and summarize in one pass.</h1>
                <p>LedgerLens keeps processing inside Excel and records no customer information.</p>
              </div>
              <div className="audit-grid">
                <article className="panel action-card"><TableProperties /><div><span>Data cleanup</span><h2>Remove duplicate rows</h2><p>Deduplicates the selected table, then resizes rows and columns.</p></div><button type="button" onClick={() => run("clean", cleanSelection, { title: "Selection cleaned", detail: "2 duplicate rows removed and columns resized." })} disabled={busy !== null}>{busy === "clean" ? <LoaderCircle className="spin" size={17} /> : "Run cleanup"}</button></article>
                <article className="panel action-card"><ShieldCheck /><div><span>Risk scan</span><h2>Highlight negative values</h2><p>Marks negative amounts in red so exceptions stand out immediately.</p></div><button type="button" onClick={() => { setDemoFlags(true); void run("risk", flagRiskValues, { title: "Risk scan complete", detail: "2 high-risk cells highlighted in the demo workbook." }); }} disabled={busy !== null}>{busy === "risk" ? <LoaderCircle className="spin" size={17} /> : "Flag exceptions"}</button></article>
                <article className="panel action-card featured"><BookOpenCheck /><div><span>Management reporting</span><h2>Create executive summary</h2><p>Builds a separate summary sheet with record count, total, average, range, and exceptions.</p></div><button type="button" onClick={() => run("summary", buildExecutiveSummary, { title: "Executive summary ready", detail: "A management summary was generated from the demo portfolio." })} disabled={busy !== null}>{busy === "summary" ? <LoaderCircle className="spin" size={17} /> : "Build summary"}</button></article>
              </div>
            </section>
          )}
        </main>
      </div>

      {(message || error) && (
        <div className={`toast ${error ? "toast-error" : ""}`} role="status">
          <div className="toast-icon">{error ? <X size={17} /> : <Check size={17} />}</div>
          <div><strong>{error ? "Action failed" : message?.title}</strong><span>{error ?? message?.detail}</span></div>
          <button type="button" onClick={() => { setMessage(null); setError(null); }} aria-label="Dismiss message"><X size={16} /></button>
        </div>
      )}
    </div>
  );
}

export default App;
