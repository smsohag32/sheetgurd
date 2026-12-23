/**
 * Main application shell for the SheetGuard Interactive Playground & Developer Guide.
 *
 * Provides three cohesive developer experiences:
 * 1. Live Playground — pre-loaded realistic datasets running directly in `<SheetGuardWorkbench />`
 *    with instant schema code inspection and typed JSON output preview.
 * 2. Developer Guide — 5-step interactive tutorial with copy-ready TypeScript/React snippets.
 * 3. Excel Shortcuts — visual reference of every Microsoft Excel interaction built into `SheetGrid`.
 */

import {
  ArrowRight,
  BookOpen,
  Check,
  Code2,
  Copy,
  FileSpreadsheet,
  Keyboard,
  Layers,
  Moon,
  Play,
  RotateCcw,
  Sparkles,
  Sun,
} from 'lucide-react';
import { useEffect, useMemo, useState } from 'react';
import { SheetGuardWorkbench } from 'sheetguard/ui';
import { CodeBlock } from './components/CodeBlock';
import { ComponentsShowcase } from './components/ComponentsShowcase';
import { PLAYGROUND_SCENARIOS, type PlaygroundScenario } from './data/scenarios';
import { EXCEL_SHORTCUTS, TUTORIAL_SECTIONS } from './data/tutorialSteps';

type AppTab = 'playground' | 'components' | 'guide' | 'shortcuts';

export function App() {
  const [activeTab, setActiveTab] = useState<AppTab>('playground');
  const [theme, setTheme] = useState<'light' | 'dark'>('light');
  const [scenarioId, setScenarioId] = useState<string>(PLAYGROUND_SCENARIOS[0]!.id);
  const [sampleSeed, setSampleSeed] = useState(0);
  const [showSchemaCode, setShowSchemaCode] = useState(false);
  const [allowPartialSubmit, setAllowPartialSubmit] = useState(true);
  const [submittedRows, setSubmittedRows] = useState<Record<string, unknown>[] | null>(null);
  const [copiedInstall, setCopiedInstall] = useState(false);
  const [activeGuideId, setActiveGuideId] = useState<string>(TUTORIAL_SECTIONS[0]!.id);

  const activeScenario: PlaygroundScenario = useMemo(
    () => PLAYGROUND_SCENARIOS.find((s) => s.id === scenarioId) ?? PLAYGROUND_SCENARIOS[0]!,
    [scenarioId],
  );

  // Create a fresh File instance whenever the developer switches scenarios or clicks Reload Sample.
  const initialFile = useMemo(() => {
    void sampleSeed;
    return activeScenario.createSampleFile();
  }, [activeScenario, sampleSeed]);

  useEffect(() => {
    document.documentElement.setAttribute('data-theme', theme);
    document.documentElement.classList.toggle('dark', theme === 'dark');
  }, [theme]);

  const handleSelectScenario = (id: string) => {
    setScenarioId(id);
    setSubmittedRows(null);
    setSampleSeed((n) => n + 1);
  };

  const handleCopyInstall = async () => {
    try {
      await navigator.clipboard.writeText('pnpm add sheetguard');
      setCopiedInstall(true);
      window.setTimeout(() => setCopiedInstall(false), 1800);
    } catch {
      // Ignore clipboard failures on restricted contexts.
    }
  };

  return (
    <div className="pg-shell">
      {/* Top Sticky Navigation Bar */}
      <header className="pg-navbar">
        <div className="pg-navbar-inner">
          <div className="pg-brand">
            <div className="pg-brand-mark" aria-hidden="true">
              <FileSpreadsheet size={18} />
            </div>
            <div className="pg-brand-text">
              <span className="pg-brand-name">sheetguard</span>
              <span className="pg-version-pill">v0.2.2</span>
            </div>
          </div>

          <nav className="pg-nav-tabs" aria-label="Primary navigation">
            <button
              type="button"
              className={`pg-nav-tab ${activeTab === 'playground' ? 'pg-nav-tab-active' : ''}`}
              onClick={() => setActiveTab('playground')}
            >
              <Play size={14} />
              <span>Live Playground</span>
            </button>
            <button
              type="button"
              className={`pg-nav-tab ${activeTab === 'components' ? 'pg-nav-tab-active' : ''}`}
              onClick={() => setActiveTab('components')}
            >
              <Layers size={14} />
              <span>Components</span>
            </button>
            <button
              type="button"
              className={`pg-nav-tab ${activeTab === 'guide' ? 'pg-nav-tab-active' : ''}`}
              onClick={() => setActiveTab('guide')}
            >
              <BookOpen size={14} />
              <span>Developer Guide</span>
            </button>
            <button
              type="button"
              className={`pg-nav-tab ${activeTab === 'shortcuts' ? 'pg-nav-tab-active' : ''}`}
              onClick={() => setActiveTab('shortcuts')}
            >
              <Keyboard size={14} />
              <span>Excel Shortcuts</span>
            </button>
          </nav>

          <div className="pg-nav-actions">
            <button
              type="button"
              className="pg-install-pill"
              onClick={() => void handleCopyInstall()}
              title="Copy install command"
            >
              <code>pnpm add sheetguard</code>
              {copiedInstall ? <Check size={13} /> : <Copy size={13} />}
            </button>

            <button
              type="button"
              className="pg-theme-btn"
              onClick={() => setTheme((t) => (t === 'light' ? 'dark' : 'light'))}
              aria-label={`Switch to ${theme === 'light' ? 'dark' : 'light'} theme`}
              title={`Switch to ${theme === 'light' ? 'dark' : 'light'} theme`}
            >
              {theme === 'light' ? <Moon size={16} /> : <Sun size={16} />}
            </button>
          </div>
        </div>
      </header>

      <main className="pg-main">
        {activeTab === 'playground' && (
          <div className="pg-container">
            {/* Compact Hero Header */}
            <section className="pg-hero">
              <div className="pg-hero-copy">
                <div className="pg-eyebrow">
                  <Sparkles size={13} />
                  <span>Interactive Studio &amp; Excel-Grade Editor</span>
                </div>
                <h1 className="pg-hero-title">
                  Validate, repair, and export spreadsheets like Microsoft Excel.
                </h1>
                <p className="pg-hero-subtitle">
                  Pick a live scenario below to test drag-selecting cells, rows, and columns,
                  4-way fill handle, formula bar editing, TSV copy/paste, and O(1) schema
                  re-validation in real time.
                </p>
              </div>
              <div className="pg-hero-stats">
                <div className="pg-stat-card">
                  <span className="pg-stat-value">0 deps</span>
                  <span className="pg-stat-label">Core Engine</span>
                </div>
                <div className="pg-stat-card">
                  <span className="pg-stat-value">&lt; 1 ms</span>
                  <span className="pg-stat-label">O(1) Cell Patch</span>
                </div>
                <div className="pg-stat-card">
                  <span className="pg-stat-value">100k+</span>
                  <span className="pg-stat-label">Row Scale</span>
                </div>
              </div>
            </section>

            {/* Scenario Selector Strip */}
            <section className="pg-scenarios" aria-label="Sample dataset scenarios">
              {PLAYGROUND_SCENARIOS.map((scenario) => {
                const isActive = scenario.id === activeScenario.id;
                return (
                  <button
                    key={scenario.id}
                    type="button"
                    className={`pg-scenario-card ${isActive ? 'pg-scenario-card-active' : ''}`}
                    onClick={() => handleSelectScenario(scenario.id)}
                  >
                    <div className="pg-scenario-top">
                      <span className="pg-scenario-cat">{scenario.category}</span>
                      <span className="pg-scenario-badge">{scenario.badge}</span>
                    </div>
                    <div className="pg-scenario-name">{scenario.name}</div>
                    <p className="pg-scenario-desc">{scenario.description}</p>
                    <div className="pg-scenario-tags">
                      {scenario.highlights.map((tag) => (
                        <span key={tag} className="pg-tag">
                          {tag}
                        </span>
                      ))}
                    </div>
                  </button>
                );
              })}
            </section>

            {/* Studio Control Bar */}
            <section className="pg-studio-bar">
              <div className="pg-studio-hints">
                <span className="pg-hint-dot" />
                <span>
                  <strong>Try it:</strong> Drag across cells, row numbers, or column letters (A–F),
                  drag the green corner fill handle, or press <kbd>Ctrl+C</kbd> / <kbd>Ctrl+V</kbd>.
                </span>
              </div>
              <div className="pg-studio-controls">
                <label className="pg-toggle-label">
                  <input
                    type="checkbox"
                    checked={allowPartialSubmit}
                    onChange={(e) => setAllowPartialSubmit(e.target.checked)}
                  />
                  <span>Allow partial submit</span>
                </label>

                <button
                  type="button"
                  className={`pg-btn ${showSchemaCode ? 'pg-btn-active' : ''}`}
                  onClick={() => setShowSchemaCode((v) => !v)}
                >
                  <Code2 size={14} />
                  <span>{showSchemaCode ? 'Hide Schema Code' : 'View Schema Code'}</span>
                </button>

                <button
                  type="button"
                  className="pg-btn"
                  onClick={() => {
                    setSubmittedRows(null);
                    setSampleSeed((n) => n + 1);
                  }}
                >
                  <RotateCcw size={14} />
                  <span>Reset Sample</span>
                </button>
              </div>
            </section>

            {/* Optional Collapsible Schema Code Viewer */}
            {showSchemaCode && (
              <section className="pg-schema-drawer">
                <CodeBlock
                  title={`schemas/${activeScenario.id}.ts`}
                  language="ts"
                  code={activeScenario.schemaCode}
                />
              </section>
            )}

            {/* Live SheetGuardWorkbench */}
            <section className="pg-workbench-stage">
              <SheetGuardWorkbench
                key={`${activeScenario.id}-${sampleSeed}`}
                schema={activeScenario.schema}
                title={activeScenario.schema.title}
                subtitle={`${activeScenario.category} — Drag cells, rows, or columns, edit inline, or upload your own .xlsx / .csv`}
                initialFile={initialFile}
                allowPartialSubmit={allowPartialSubmit}
                theme={theme}
                submitLabel="Import Valid Rows"
                onComplete={(validRows) => {
                  setSubmittedRows(validRows as Record<string, unknown>[]);
                }}
              />
            </section>

            {/* Live Typed Output Preview */}
            {submittedRows && (
              <section className="pg-output-card">
                <div className="pg-output-header">
                  <div>
                    <h3 className="pg-output-title">
                      Typed Output Ready ({submittedRows.length.toLocaleString()} valid rows)
                    </h3>
                    <p className="pg-output-sub">
                      Produced by <code>onComplete(validRows)</code> with full TypeScript inference
                      (<code>InferSheetRow&lt;typeof schema&gt;[]</code>). Showing first{' '}
                      {Math.min(5, submittedRows.length)} rows:
                    </p>
                  </div>
                  <button
                    type="button"
                    className="pg-btn"
                    onClick={() => setSubmittedRows(null)}
                  >
                    Dismiss
                  </button>
                </div>
                <CodeBlock
                  title="onComplete(validRows) payload"
                  language="json"
                  code={JSON.stringify(submittedRows.slice(0, 5), null, 2)}
                />
              </section>
            )}
          </div>
        )}

        {activeTab === 'components' && (
          <ComponentsShowcase
            theme={theme}
            onOpenPlayground={() => setActiveTab('playground')}
          />
        )}

        {activeTab === 'guide' && (
          <div className="pg-container">
            <div className="pg-guide-layout">
              {/* Sticky Sidebar TOC */}
              <aside className="pg-guide-sidebar">
                <div className="pg-sidebar-heading">Developer Tutorial</div>
                <p className="pg-sidebar-sub">
                  Go from zero to a production Excel/CSV importer in 5 minutes.
                </p>
                <div className="pg-toc-list">
                  {TUTORIAL_SECTIONS.map((sec) => (
                    <a
                      key={sec.id}
                      href={`#guide-${sec.id}`}
                      className={`pg-toc-item ${activeGuideId === sec.id ? 'pg-toc-item-active' : ''}`}
                      onClick={() => setActiveGuideId(sec.id)}
                    >
                      <span className="pg-toc-step">{sec.step}</span>
                      <span>{sec.title}</span>
                    </a>
                  ))}
                </div>

                <div className="pg-sidebar-cta">
                  <div className="pg-sidebar-cta-title">Want to test interactively?</div>
                  <p>Jump back to the live workbench with pre-loaded sample datasets.</p>
                  <button
                    type="button"
                    className="pg-btn pg-btn-primary"
                    onClick={() => setActiveTab('playground')}
                  >
                    <span>Open Live Playground</span>
                    <ArrowRight size={14} />
                  </button>
                </div>
              </aside>

              {/* Tutorial Content Column */}
              <div className="pg-guide-content">
                <div className="pg-guide-intro">
                  <div className="pg-eyebrow">
                    <BookOpen size={13} />
                    <span>Step-by-Step Developer Guide</span>
                  </div>
                  <h1 className="pg-hero-title">Build with SheetGuard</h1>
                  <p className="pg-hero-subtitle">
                    One schema powers validation, Excel template generation, error reports, and
                    React inline repair UI. Copy any snippet directly into your project.
                  </p>
                </div>

                {TUTORIAL_SECTIONS.map((sec) => (
                  <article key={sec.id} id={`guide-${sec.id}`} className="pg-guide-card">
                    <div className="pg-guide-card-head">
                      <span className="pg-step-badge">Step {sec.step}</span>
                      <h2 className="pg-guide-card-title">{sec.title}</h2>
                      <p className="pg-guide-card-summary">{sec.summary}</p>
                    </div>
                    <p className="pg-guide-card-body">{sec.description}</p>
                    {sec.callout && (
                      <div className="pg-callout">
                        <strong>{sec.callout.label}:</strong> {sec.callout.text}
                      </div>
                    )}
                    <CodeBlock title={sec.codeTitle} language={sec.language} code={sec.code} />
                  </article>
                ))}
              </div>
            </div>
          </div>
        )}

        {activeTab === 'shortcuts' && (
          <div className="pg-container">
            <div className="pg-shortcuts-header">
              <div>
                <div className="pg-eyebrow">
                  <Keyboard size={13} />
                  <span>Microsoft Excel Parity</span>
                </div>
                <h1 className="pg-hero-title">Excel Editor Interactions &amp; Shortcuts</h1>
                <p className="pg-hero-subtitle">
                  Every gesture and keyboard shortcut built into <code>&lt;SheetGrid /&gt;</code> —
                  designed so operations teams feel right at home on day one.
                </p>
              </div>
              <button
                type="button"
                className="pg-btn pg-btn-primary"
                onClick={() => setActiveTab('playground')}
              >
                <span>Try in Live Playground</span>
                <ArrowRight size={14} />
              </button>
            </div>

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
                  <h3 className="pg-shortcut-title">{item.action}</h3>
                  <p className="pg-shortcut-desc">{item.detail}</p>
                </div>
              ))}
            </div>
          </div>
        )}
      </main>

      <footer className="pg-footer">
        <div className="pg-footer-inner">
          <span>
            <strong>sheetguard</strong> — Schema-driven Excel &amp; CSV validation engine
          </span>
          <span>MIT License • Built with TypeScript &amp; React</span>
        </div>
      </footer>
    </div>
  );
}
