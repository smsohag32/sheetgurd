/**
 * Documentation-grade studio shell for the SheetGuard Playground.
 *
 * Layout is modeled on world-class docs sites (react.dev, Vercel, Stripe docs):
 * - Full-width top header: brand, Ctrl+K command search, Workspace/Docs switch, theme toggle.
 * - Left sidebar with grouped, collapsible navigation (Workspaces / Learn / Reference).
 * - Centered reading column with eyebrow breadcrumb, large title, lead paragraph, and a
 *   "What you'll try" card — followed by the live `<SheetGuardWorkbench />` Excel editor.
 * - Right "On this page" table of contents on the Developer Guide for wide screens.
 */

import {
  BookOpen,
  Box,
  Check,
  ChevronDown,
  ChevronRight,
  Code2,
  Copy,
  Keyboard,
  Layers,
  Menu,
  Moon,
  RotateCcw,
  Search,
  Sun,
  Table2,
  Users,
  X,
  Zap,
} from 'lucide-react';
import { useEffect, useMemo, useRef, useState, type CSSProperties, type ReactNode } from 'react';
import { SheetExcelEditor } from 'sheetguard/ui';
import { CodeBlock } from './components/CodeBlock';
import { ComponentsShowcase } from './components/ComponentsShowcase';
import { PLAYGROUND_SCENARIOS, type PlaygroundScenario } from './data/scenarios';
import { EXCEL_SHORTCUTS, TUTORIAL_SECTIONS } from './data/tutorialSteps';

type AppView = 'workspace' | 'components' | 'guide' | 'shortcuts';
type ThemeMode = 'light' | 'dark';

interface AccentPreset {
  id: string;
  label: string;
  light: string;
  dark: string;
}

/** Accent presets propagated to both the docs shell and `sheetguard/ui` CSS variables. */
const ACCENTS: readonly AccentPreset[] = [
  { id: 'cyan', label: 'React Cyan', light: '#087ea4', dark: '#58c4dc' },
  { id: 'emerald', label: 'Excel Emerald', light: '#107c41', dark: '#34d399' },
  { id: 'indigo', label: 'Indigo', light: '#4f46e5', dark: '#a5b4fc' },
  { id: 'amber', label: 'Amber', light: '#b45309', dark: '#fbbf24' },
];

const SCENARIO_ICONS: Record<string, ReactNode> = {
  'simple-contacts': <Users size={15} />,
  'simple-sku': <Box size={15} />,
  'complex-sku': <Table2 size={15} />,
  'bulk-sku-10k': <Zap size={15} />,
};

/** Converts a hex color into an `rgba()` string for soft accent tints. */
function hexToRgba(hex: string, alpha: number): string {
  const clean = hex.replace('#', '');
  const r = Number.parseInt(clean.slice(0, 2), 16);
  const g = Number.parseInt(clean.slice(2, 4), 16);
  const b = Number.parseInt(clean.slice(4, 6), 16);
  return `rgba(${r}, ${g}, ${b}, ${alpha})`;
}

export function App() {
  const [view, setView] = useState<AppView>('workspace');
  const [theme, setTheme] = useState<ThemeMode>('dark');
  const [accentId, setAccentId] = useState('cyan');
  const [scenarioId, setScenarioId] = useState(PLAYGROUND_SCENARIOS[0]!.id);
  const [sampleSeed, setSampleSeed] = useState(0);
  const [showSchema, setShowSchema] = useState(false);
  const [allowPartial, setAllowPartial] = useState(true);
  const [submittedRows, setSubmittedRows] = useState<Record<string, unknown>[] | null>(null);
  const [copied, setCopied] = useState<string | null>(null);
  const [searchQuery, setSearchQuery] = useState('');
  const [mobileNavOpen, setMobileNavOpen] = useState(false);
  const [openGroups, setOpenGroups] = useState<Record<string, boolean>>({
    workspaces: true,
    learn: true,
    reference: true,
  });
  const searchRef = useRef<HTMLInputElement | null>(null);

  const scenario: PlaygroundScenario = useMemo(
    () => PLAYGROUND_SCENARIOS.find((s) => s.id === scenarioId) ?? PLAYGROUND_SCENARIOS[0]!,
    [scenarioId],
  );
  const accent = ACCENTS.find((a) => a.id === accentId) ?? ACCENTS[0]!;

  const initialFile = useMemo(() => {
    void sampleSeed;
    return scenario.createSampleFile();
  }, [scenario, sampleSeed]);

  useEffect(() => {
    document.documentElement.setAttribute('data-theme', theme);
    document.documentElement.classList.toggle('dark', theme === 'dark');
  }, [theme]);

  // Ctrl/Cmd + K focuses the sidebar command search, matching modern docs UX.
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k') {
        e.preventDefault();
        searchRef.current?.focus();
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, []);

  const accentColor = theme === 'dark' ? accent.dark : accent.light;
  const themeVars = {
    '--pg-accent': accentColor,
    '--pg-accent-soft': hexToRgba(accentColor, theme === 'dark' ? 0.14 : 0.09),
    '--pg-accent-border': hexToRgba(accentColor, 0.32),
    '--sg-selection-accent': accentColor,
    '--sg-selection-bg': hexToRgba(accentColor, theme === 'dark' ? 0.14 : 0.08),
    '--sg-selection-header-bg': hexToRgba(accentColor, theme === 'dark' ? 0.18 : 0.12),
    '--sg-selection-header-full-bg': hexToRgba(accentColor, theme === 'dark' ? 0.26 : 0.18),
  } as CSSProperties;

  const q = searchQuery.trim().toLowerCase();
  const matches = (text: string) => q.length === 0 || text.toLowerCase().includes(q);

  const copyText = async (key: string, text: string) => {
    try {
      await navigator.clipboard.writeText(text);
      setCopied(key);
      window.setTimeout(() => setCopied(null), 1600);
    } catch {
      // Clipboard may be unavailable on insecure origins; fail silently.
    }
  };

  const goScenario = (id: string) => {
    setScenarioId(id);
    setView('workspace');
    setSubmittedRows(null);
    setSampleSeed((n) => n + 1);
    setMobileNavOpen(false);
  };

  const goView = (next: AppView) => {
    setView(next);
    setMobileNavOpen(false);
    window.scrollTo({ top: 0 });
  };

  const toggleGroup = (key: string) =>
    setOpenGroups((prev) => ({ ...prev, [key]: !prev[key] }));

  const renderGroupHeader = (key: string, label: string) => (
    <button type="button" className="pg-group-head" onClick={() => toggleGroup(key)}>
      <span>{label}</span>
      {openGroups[key] || q ? <ChevronDown size={14} /> : <ChevronRight size={14} />}
    </button>
  );

  const visibleScenarios = PLAYGROUND_SCENARIOS.filter(
    (s) => matches(s.name) || matches(s.category),
  );
  const visibleGuide = TUTORIAL_SECTIONS.filter((s) => matches(s.title));
  const referenceItems: Array<{ id: AppView; label: string; icon: ReactNode }> = [
    { id: 'components', label: 'UI Components', icon: <Layers size={15} /> },
    { id: 'shortcuts', label: 'Excel Shortcuts', icon: <Keyboard size={15} /> },
  ];
  const visibleReference = referenceItems.filter((r) => matches(r.label));

  return (
    <div className="pg-app" style={themeVars}>
      {/* ------------------------------------------------------------------ */}
      {/* Top Header                                                          */}
      {/* ------------------------------------------------------------------ */}
      <header className="pg-header">
        <div className="pg-header-brand">
          <button
            type="button"
            className="pg-icon-btn pg-only-mobile"
            onClick={() => setMobileNavOpen(true)}
            aria-label="Open navigation"
          >
            <Menu size={18} />
          </button>
          <button type="button" className="pg-brand" onClick={() => goScenario(scenarioId)}>
            <img
              src={`${import.meta.env.BASE_URL}favicon.svg`}
              alt="SheetGuard logo"
              className="pg-brand-logo"
            />
            <span className="pg-brand-name">sheetguard</span>
            <span className="pg-brand-version">v0.3.0</span>
          </button>
        </div>

        <div className="pg-header-search">
          <Search size={15} className="pg-search-icon" />
          <input
            ref={searchRef}
            type="search"
            placeholder="Search workspaces & docs"
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            aria-label="Search navigation"
          />
          <span className="pg-search-kbd">
            <kbd>Ctrl</kbd>
            <kbd>K</kbd>
          </span>
        </div>

        <nav className="pg-header-nav" aria-label="Primary">
          <button
            type="button"
            className={`pg-top-link ${view === 'workspace' ? 'pg-top-link-active' : ''}`}
            onClick={() => goScenario(scenarioId)}
          >
            Workspace
          </button>
          <button
            type="button"
            className={`pg-top-link ${view !== 'workspace' ? 'pg-top-link-active' : ''}`}
            onClick={() => goView('guide')}
          >
            Docs
          </button>
          <span className="pg-header-divider" />
          <button
            type="button"
            className="pg-icon-btn"
            onClick={() => setTheme((t) => (t === 'dark' ? 'light' : 'dark'))}
            aria-label="Toggle color mode"
            title="Toggle color mode"
          >
            {theme === 'dark' ? <Sun size={16} /> : <Moon size={16} />}
          </button>
        </nav>
      </header>

      <div className="pg-body">
        {mobileNavOpen && (
          <div className="pg-backdrop" onClick={() => setMobileNavOpen(false)} aria-hidden="true" />
        )}

        {/* ---------------------------------------------------------------- */}
        {/* Left Sidebar                                                      */}
        {/* ---------------------------------------------------------------- */}
        <aside className={`pg-sidebar ${mobileNavOpen ? 'pg-sidebar-open' : ''}`}>
          <div className="pg-sidebar-mobile-head pg-only-mobile">
            <span className="pg-brand-name">Navigation</span>
            <button
              type="button"
              className="pg-icon-btn"
              onClick={() => setMobileNavOpen(false)}
              aria-label="Close navigation"
            >
              <X size={16} />
            </button>
          </div>

          <nav className="pg-sidebar-nav">
            {visibleScenarios.length > 0 && (
              <div className="pg-group">
                {renderGroupHeader('workspaces', 'Live Workspaces')}
                {(openGroups.workspaces || q) &&
                  visibleScenarios.map((s) => {
                    const active = view === 'workspace' && s.id === scenario.id;
                    return (
                      <button
                        key={s.id}
                        type="button"
                        className={`pg-nav-link ${active ? 'pg-nav-link-active' : ''}`}
                        onClick={() => goScenario(s.id)}
                      >
                        <span className="pg-nav-icon">{SCENARIO_ICONS[s.id]}</span>
                        <span className="pg-nav-label">{s.name}</span>
                        <span className="pg-nav-count">{s.badge.split(' • ')[0]}</span>
                      </button>
                    );
                  })}
              </div>
            )}

            {visibleGuide.length > 0 && (
              <div className="pg-group">
                {renderGroupHeader('learn', 'Learn')}
                {(openGroups.learn || q) && (
                  <>
                    <button
                      type="button"
                      className={`pg-nav-link ${view === 'guide' ? 'pg-nav-link-active' : ''}`}
                      onClick={() => goView('guide')}
                    >
                      <span className="pg-nav-icon">
                        <BookOpen size={15} />
                      </span>
                      <span className="pg-nav-label">Quick Start Guide</span>
                    </button>
                    {view === 'guide' &&
                      visibleGuide.map((sec) => (
                        <a key={sec.id} href={`#guide-${sec.id}`} className="pg-nav-sublink">
                          {sec.title}
                        </a>
                      ))}
                  </>
                )}
              </div>
            )}

            {visibleReference.length > 0 && (
              <div className="pg-group">
                {renderGroupHeader('reference', 'Reference')}
                {(openGroups.reference || q) &&
                  visibleReference.map((item) => (
                    <button
                      key={item.id}
                      type="button"
                      className={`pg-nav-link ${view === item.id ? 'pg-nav-link-active' : ''}`}
                      onClick={() => goView(item.id)}
                    >
                      <span className="pg-nav-icon">{item.icon}</span>
                      <span className="pg-nav-label">{item.label}</span>
                    </button>
                  ))}
              </div>
            )}

            {visibleScenarios.length + visibleGuide.length + visibleReference.length === 0 && (
              <p className="pg-empty-search">No results for “{searchQuery}”.</p>
            )}
          </nav>

          <div className="pg-sidebar-foot">
            <div className="pg-foot-row">
              <span className="pg-foot-label">Accent</span>
              <div className="pg-swatches">
                {ACCENTS.map((a) => (
                  <button
                    key={a.id}
                    type="button"
                    title={a.label}
                    aria-label={a.label}
                    className={`pg-swatch ${a.id === accentId ? 'pg-swatch-active' : ''}`}
                    style={{ background: theme === 'dark' ? a.dark : a.light }}
                    onClick={() => setAccentId(a.id)}
                  />
                ))}
              </div>
            </div>
            <button
              type="button"
              className="pg-install"
              onClick={() => void copyText('install', 'npm install sheetguard')}
            >
              <span>
                <span className="pg-install-prompt">$</span> npm install sheetguard
              </span>
              {copied === 'install' ? <Check size={13} /> : <Copy size={13} />}
            </button>
          </div>
        </aside>

        {/* ---------------------------------------------------------------- */}
        {/* Main Content                                                      */}
        {/* ---------------------------------------------------------------- */}
        <main className="pg-main">
          {view === 'workspace' && (
            <div className="pg-page pg-page-wide">
              <div className="pg-page-head">
                <div>
                  <div className="pg-eyebrow-link">
                    {scenario.category} <ChevronRight size={13} />
                  </div>
                  <h1 className="pg-page-title">{scenario.name}</h1>
                  <p className="pg-page-lead">{scenario.description}</p>
                </div>
                <div className="pg-page-actions">
                  <button
                    type="button"
                    className={`pg-pill-btn ${showSchema ? 'pg-pill-btn-active' : ''}`}
                    onClick={() => setShowSchema((v) => !v)}
                  >
                    <Code2 size={14} />
                    {showSchema ? 'Hide schema' : 'View schema'}
                  </button>
                  <button
                    type="button"
                    className="pg-pill-btn"
                    onClick={() => void copyText('schema', scenario.schemaCode)}
                  >
                    {copied === 'schema' ? <Check size={14} /> : <Copy size={14} />}
                    Copy schema
                  </button>
                  <button
                    type="button"
                    className="pg-pill-btn"
                    onClick={() => {
                      setSubmittedRows(null);
                      setSampleSeed((n) => n + 1);
                    }}
                  >
                    <RotateCcw size={14} />
                    Reset
                  </button>
                </div>
              </div>

              <div className="pg-learn-card">
                <div className="pg-learn-col">
                  <h3>What you’ll try</h3>
                  <ul>
                    <li>Drag across cells, row numbers, or column headers to select ranges</li>
                    <li>Right-click any cell for Cut, Copy, Paste, Fill, and Delete actions</li>
                    <li>Double-click or start typing to edit — re-validation is instant</li>
                    <li>Drag the corner handle to auto-fill in 4 directions</li>
                  </ul>
                </div>
                <div className="pg-learn-col">
                  <h3>Schema features</h3>
                  <div className="pg-chip-row">
                    {scenario.highlights.map((h) => (
                      <span key={h} className="pg-chip">
                        {h}
                      </span>
                    ))}
                  </div>
                  <label className="pg-check">
                    <input
                      type="checkbox"
                      checked={allowPartial}
                      onChange={(e) => setAllowPartial(e.target.checked)}
                    />
                    Allow importing valid rows while errors remain
                  </label>
                </div>
              </div>

              {showSchema && (
                <CodeBlock
                  title={`schemas/${scenario.id}.ts`}
                  language="ts"
                  code={scenario.schemaCode}
                />
              )}

              <SheetExcelEditor
                key={`${scenario.id}-${sampleSeed}`}
                schema={scenario.schema}
                title={scenario.schema.title}
                subtitle={`${scenario.badge} — upload your own .xlsx / .csv anytime`}
                initialFile={initialFile}
                allowPartialSubmit={allowPartial}
                showStatusColumn
                showTypeBadges
                theme={theme}
                submitLabel="Import Valid Rows"
                onComplete={(rows) => setSubmittedRows(rows as Record<string, unknown>[])}
              />

              {submittedRows && (
                <section className="pg-output">
                  <div className="pg-output-head">
                    <div>
                      <h3>Typed output · {submittedRows.length.toLocaleString()} rows</h3>
                      <p>
                        Delivered to <code>onComplete(validRows)</code> with full TypeScript
                        inference. Showing the first {Math.min(5, submittedRows.length)}.
                      </p>
                    </div>
                    <button
                      type="button"
                      className="pg-pill-btn"
                      onClick={() => setSubmittedRows(null)}
                    >
                      Dismiss
                    </button>
                  </div>
                  <CodeBlock
                    title="validRows.json"
                    language="json"
                    code={JSON.stringify(submittedRows.slice(0, 5), null, 2)}
                  />
                </section>
              )}
            </div>
          )}

          {view === 'guide' && (
            <div className="pg-doc-layout">
              <article className="pg-page pg-doc">
                <div className="pg-eyebrow-link">
                  Learn sheetguard <ChevronRight size={13} />
                </div>
                <div className="pg-doc-title-row">
                  <h1 className="pg-page-title">Quick Start</h1>
                </div>
                <p className="pg-page-lead">
                  Welcome to the sheetguard documentation! This page walks you through 80% of what
                  you need to ship a production-grade Excel/CSV importer.
                </p>

                <div className="pg-learn-card pg-learn-card-single">
                  <div className="pg-learn-col">
                    <h3>You will learn</h3>
                    <ul>
                      {TUTORIAL_SECTIONS.map((s) => (
                        <li key={s.id}>{s.title}</li>
                      ))}
                    </ul>
                  </div>
                </div>

                {TUTORIAL_SECTIONS.map((sec) => (
                  <section key={sec.id} id={`guide-${sec.id}`} className="pg-doc-section">
                    <h2>{sec.title}</h2>
                    <p>{sec.description}</p>
                    {sec.callout && (
                      <div className="pg-callout">
                        <strong>{sec.callout.label}</strong>
                        <span>{sec.callout.text}</span>
                      </div>
                    )}
                    <CodeBlock title={sec.codeTitle} language={sec.language} code={sec.code} />
                  </section>
                ))}
              </article>

              <aside className="pg-toc">
                <div className="pg-toc-title">On this page</div>
                {TUTORIAL_SECTIONS.map((sec) => (
                  <a key={sec.id} href={`#guide-${sec.id}`} className="pg-toc-link">
                    {sec.title}
                  </a>
                ))}
              </aside>
            </div>
          )}

          {view === 'components' && (
            <ComponentsShowcase theme={theme} onOpenPlayground={() => goScenario(scenarioId)} />
          )}

          {view === 'shortcuts' && (
            <div className="pg-page">
              <div className="pg-eyebrow-link">
                Reference <ChevronRight size={13} />
              </div>
              <h1 className="pg-page-title">Excel Shortcuts</h1>
              <p className="pg-page-lead">
                Every gesture, context-menu action, and keyboard shortcut built into{' '}
                <code>&lt;SheetGrid /&gt;</code>.
              </p>
              <div className="pg-shortcuts-grid">
                {EXCEL_SHORTCUTS.map((item) => (
                  <div key={item.action} className="pg-shortcut-card">
                    <div className="pg-shortcut-keys">
                      {item.keys.map((k) => (
                        <kbd key={k} className="pg-kbd">
                          {k}
                        </kbd>
                      ))}
                    </div>
                    <h3>{item.action}</h3>
                    <p>{item.detail}</p>
                  </div>
                ))}
              </div>
            </div>
          )}
        </main>
      </div>
    </div>
  );
}
