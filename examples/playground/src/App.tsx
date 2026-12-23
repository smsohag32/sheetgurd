/**
 * Enterprise SaaS Studio shell for the SheetGuard Interactive Playground & Developer Guide.
 *
 * Uses a sleek left-sidebar application layout (inspired by Linear & Supabase Studio):
 * - Fixed left sidebar housing live spreadsheet workspaces, UI Component Gallery,
 *   Developer Guide, Excel Shortcuts, live Theme Accent swatches, and Light/Dark toggle.
 * - Minimal sticky top utility bar with breadcrumb and workspace actions.
 * - Full-bleed main canvas putting `<SheetGuardWorkbench />` immediately above the fold.
 */

import {
  ArrowRight,
  BookOpen,
  Box,
  Check,
  ChevronRight,
  Code2,
  Copy,
  Database,
  FileSpreadsheet,
  Keyboard,
  Layers,
  Menu,
  Moon,
  RotateCcw,
  Sun,
  Table2,
  Users,
  X,
  Zap,
} from 'lucide-react';
import { useEffect, useMemo, useState, type CSSProperties } from 'react';
import { SheetGuardWorkbench } from 'sheetguard/ui';
import { CodeBlock } from './components/CodeBlock';
import { ComponentsShowcase } from './components/ComponentsShowcase';
import { PLAYGROUND_SCENARIOS, type PlaygroundScenario } from './data/scenarios';
import { EXCEL_SHORTCUTS, TUTORIAL_SECTIONS } from './data/tutorialSteps';

type AppView = 'workspace' | 'components' | 'guide' | 'shortcuts';

interface AccentTheme {
  id: string;
  label: string;
  light: string;
  dark: string;
  softLight: string;
  softDark: string;
}

const ACCENT_THEMES: readonly AccentTheme[] = [
  {
    id: 'emerald',
    label: 'Excel Emerald',
    light: '#107c41',
    dark: '#22c55e',
    softLight: 'rgba(16, 124, 65, 0.1)',
    softDark: 'rgba(34, 197, 94, 0.15)',
  },
  {
    id: 'indigo',
    label: 'Indigo Pro',
    light: '#4f46e5',
    dark: '#818cf8',
    softLight: 'rgba(79, 70, 229, 0.1)',
    softDark: 'rgba(129, 140, 248, 0.16)',
  },
  {
    id: 'ocean',
    label: 'Ocean Blue',
    light: '#0284c7',
    dark: '#38bdf8',
    softLight: 'rgba(2, 132, 199, 0.1)',
    softDark: 'rgba(56, 189, 248, 0.16)',
  },
  {
    id: 'slate',
    label: 'Enterprise Slate',
    light: '#0f172a',
    dark: '#e2e8f0',
    softLight: 'rgba(15, 23, 42, 0.08)',
    softDark: 'rgba(226, 232, 240, 0.14)',
  },
];

function getScenarioIcon(id: string) {
  switch (id) {
    case 'simple-contacts':
      return <Users size={15} />;
    case 'simple-sku':
      return <Box size={15} />;
    case 'complex-sku':
      return <Table2 size={15} />;
    case 'bulk-sku-10k':
      return <Zap size={15} />;
    default:
      return <Database size={15} />;
  }
}

export function App() {
  const [view, setView] = useState<AppView>('workspace');
  const [theme, setTheme] = useState<'light' | 'dark'>('light');
  const [accentId, setAccentId] = useState<string>('emerald');
  const [scenarioId, setScenarioId] = useState<string>(PLAYGROUND_SCENARIOS[0]!.id);
  const [sampleSeed, setSampleSeed] = useState(0);
  const [showSchemaCode, setShowSchemaCode] = useState(false);
  const [allowPartialSubmit, setAllowPartialSubmit] = useState(true);
  const [submittedRows, setSubmittedRows] = useState<Record<string, unknown>[] | null>(null);
  const [copiedInstall, setCopiedInstall] = useState(false);
  const [activeGuideId, setActiveGuideId] = useState<string>(TUTORIAL_SECTIONS[0]!.id);
  const [mobileNavOpen, setMobileNavOpen] = useState(false);

  const activeScenario: PlaygroundScenario = useMemo(
    () => PLAYGROUND_SCENARIOS.find((s) => s.id === scenarioId) ?? PLAYGROUND_SCENARIOS[0]!,
    [scenarioId],
  );

  const activeAccent = useMemo(
    () => ACCENT_THEMES.find((a) => a.id === accentId) ?? ACCENT_THEMES[0]!,
    [accentId],
  );

  const initialFile = useMemo(() => {
    void sampleSeed;
    return activeScenario.createSampleFile();
  }, [activeScenario, sampleSeed]);

  useEffect(() => {
    document.documentElement.setAttribute('data-theme', theme);
    document.documentElement.classList.toggle('dark', theme === 'dark');
  }, [theme]);

  // Propagate live theme accent tokens to both the studio shell and `sheetguard/ui`.
  const dynamicThemeVars = useMemo(() => {
    const accent = theme === 'dark' ? activeAccent.dark : activeAccent.light;
    const soft = theme === 'dark' ? activeAccent.softDark : activeAccent.softLight;
    return {
      '--pg-accent': accent,
      '--pg-accent-soft': soft,
      '--sg-selection-accent': accent,
      '--sg-selection-bg': soft,
      '--sg-selection-header-bg': soft,
      '--sg-selection-header-full-bg': soft,
    } as CSSProperties;
  }, [theme, activeAccent]);

  const handleSelectScenario = (id: string) => {
    setScenarioId(id);
    setView('workspace');
    setSubmittedRows(null);
    setSampleSeed((n) => n + 1);
    setMobileNavOpen(false);
  };

  const handleSelectView = (nextView: AppView) => {
    setView(nextView);
    setMobileNavOpen(false);
  };

  const handleCopyInstall = async () => {
    try {
      await navigator.clipboard.writeText('pnpm add sheetguard');
      setCopiedInstall(true);
      window.setTimeout(() => setCopiedInstall(false), 1800);
    } catch {
      // Ignore clipboard failures in restricted contexts.
    }
  };

  const currentBreadcrumb =
    view === 'workspace'
      ? activeScenario.name
      : view === 'components'
        ? 'UI Components'
        : view === 'guide'
          ? 'Developer Guide'
          : 'Excel Shortcuts';

  return (
    <div className="pg-app" style={dynamicThemeVars}>
      {/* Mobile Sidebar Backdrop */}
      {mobileNavOpen && (
        <div
          className="pg-sidebar-backdrop"
          onClick={() => setMobileNavOpen(false)}
          aria-hidden="true"
        />
      )}

      {/* Left Enterprise Navigation Sidebar */}
      <aside className={`pg-sidebar ${mobileNavOpen ? 'pg-sidebar-open' : ''}`}>
        <div className="pg-sidebar-brand">
          <div className="pg-brand">
            <div className="pg-brand-mark" aria-hidden="true">
              <FileSpreadsheet size={16} />
            </div>
            <div className="pg-brand-text">
              <span className="pg-brand-name">sheetguard</span>
              <span className="pg-version-pill">v0.2.2</span>
            </div>
          </div>
          <button
            type="button"
            className="pg-mobile-close"
            onClick={() => setMobileNavOpen(false)}
            aria-label="Close navigation"
          >
            <X size={16} />
          </button>
        </div>

        <div className="pg-sidebar-scroll">
          {/* Live Workspaces Group */}
          <div className="pg-nav-group">
            <div className="pg-nav-group-label">Live Workspaces</div>
            <div className="pg-nav-list">
              {PLAYGROUND_SCENARIOS.map((scenario) => {
                const isActive = view === 'workspace' && scenario.id === activeScenario.id;
                return (
                  <button
                    key={scenario.id}
                    type="button"
                    className={`pg-nav-item ${isActive ? 'pg-nav-item-active' : ''}`}
                    onClick={() => handleSelectScenario(scenario.id)}
                  >
                    <span className="pg-nav-item-icon">{getScenarioIcon(scenario.id)}</span>
                    <span className="pg-nav-item-copy">
                      <span className="pg-nav-item-title">{scenario.name}</span>
                      <span className="pg-nav-item-meta">{scenario.badge}</span>
                    </span>
                  </button>
                );
              })}
            </div>
          </div>

          {/* Documentation & UI Group */}
          <div className="pg-nav-group">
            <div className="pg-nav-group-label">Library &amp; Docs</div>
            <div className="pg-nav-list">
              <button
                type="button"
                className={`pg-nav-item ${view === 'components' ? 'pg-nav-item-active' : ''}`}
                onClick={() => handleSelectView('components')}
              >
                <span className="pg-nav-item-icon">
                  <Layers size={15} />
                </span>
                <span className="pg-nav-item-title">UI Components</span>
              </button>

              <button
                type="button"
                className={`pg-nav-item ${view === 'guide' ? 'pg-nav-item-active' : ''}`}
                onClick={() => handleSelectView('guide')}
              >
                <span className="pg-nav-item-icon">
                  <BookOpen size={15} />
                </span>
                <span className="pg-nav-item-title">Developer Guide</span>
              </button>

              <button
                type="button"
                className={`pg-nav-item ${view === 'shortcuts' ? 'pg-nav-item-active' : ''}`}
                onClick={() => handleSelectView('shortcuts')}
              >
                <span className="pg-nav-item-icon">
                  <Keyboard size={15} />
                </span>
                <span className="pg-nav-item-title">Excel Shortcuts</span>
              </button>
            </div>
          </div>
        </div>

        {/* Bottom Theme, Accent & Install Footer */}
        <div className="pg-sidebar-footer">
          <div className="pg-theme-row">
            <span className="pg-footer-label">Accent</span>
            <div className="pg-swatch-row" role="radiogroup" aria-label="Theme accent color">
              {ACCENT_THEMES.map((preset) => (
                <button
                  key={preset.id}
                  type="button"
                  title={preset.label}
                  aria-label={preset.label}
                  className={`pg-swatch ${accentId === preset.id ? 'pg-swatch-active' : ''}`}
                  style={{ background: theme === 'dark' ? preset.dark : preset.light }}
                  onClick={() => setAccentId(preset.id)}
                />
              ))}
            </div>
          </div>

          <div className="pg-mode-switch" role="group" aria-label="Color mode">
            <button
              type="button"
              className={`pg-mode-btn ${theme === 'light' ? 'pg-mode-btn-active' : ''}`}
              onClick={() => setTheme('light')}
            >
              <Sun size={13} />
              <span>Light</span>
            </button>
            <button
              type="button"
              className={`pg-mode-btn ${theme === 'dark' ? 'pg-mode-btn-active' : ''}`}
              onClick={() => setTheme('dark')}
            >
              <Moon size={13} />
              <span>Dark</span>
            </button>
          </div>

          <button
            type="button"
            className="pg-install-box"
            onClick={() => void handleCopyInstall()}
            title="Copy install command"
          >
            <code>pnpm add sheetguard</code>
            {copiedInstall ? <Check size={13} /> : <Copy size={13} />}
          </button>
        </div>
      </aside>

      {/* Main Content Area */}
      <div className="pg-content-col">
        {/* Minimal Sticky Top Utility Bar */}
        <header className="pg-topbar">
          <div className="pg-topbar-left">
            <button
              type="button"
              className="pg-mobile-menu-btn"
              onClick={() => setMobileNavOpen(true)}
              aria-label="Open navigation menu"
            >
              <Menu size={18} />
            </button>

            <div className="pg-breadcrumb">
              <span className="pg-breadcrumb-root">
                {view === 'workspace' ? 'Workspace' : 'Docs'}
              </span>
              <ChevronRight size={14} className="pg-breadcrumb-sep" />
              <span className="pg-breadcrumb-current">{currentBreadcrumb}</span>
            </div>

            {view === 'workspace' && (
              <div className="pg-topbar-tags">
                {activeScenario.highlights.slice(0, 3).map((tag) => (
                  <span key={tag} className="pg-tag">
                    {tag}
                  </span>
                ))}
              </div>
            )}
          </div>

          <div className="pg-topbar-right">
            {view === 'workspace' ? (
              <>
                <label className="pg-toggle-label">
                  <input
                    type="checkbox"
                    checked={allowPartialSubmit}
                    onChange={(e) => setAllowPartialSubmit(e.target.checked)}
                  />
                  <span>Partial submit</span>
                </label>

                <button
                  type="button"
                  className={`pg-btn ${showSchemaCode ? 'pg-btn-active' : ''}`}
                  onClick={() => setShowSchemaCode((v) => !v)}
                >
                  <Code2 size={14} />
                  <span>{showSchemaCode ? 'Hide Schema' : 'Schema Code'}</span>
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
                  <span>Reset</span>
                </button>
              </>
            ) : (
              <button
                type="button"
                className="pg-btn pg-btn-primary"
                onClick={() => setView('workspace')}
              >
                <span>Open Live Editor</span>
                <ArrowRight size={14} />
              </button>
            )}
          </div>
        </header>

        {/* Scrollable Workspace Canvas */}
        <main className="pg-main">
          {view === 'workspace' && (
            <div className="pg-workspace-wrap">
              {showSchemaCode && (
                <section className="pg-schema-drawer">
                  <CodeBlock
                    title={`schemas/${activeScenario.id}.ts`}
                    language="ts"
                    code={activeScenario.schemaCode}
                  />
                </section>
              )}

              {/* Primary Enterprise Excel Workbench (Immediately Above the Fold) */}
              <section className="pg-workbench-stage">
                <SheetGuardWorkbench
                  key={`${activeScenario.id}-${sampleSeed}`}
                  schema={activeScenario.schema}
                  title={activeScenario.schema.title}
                  subtitle={activeScenario.description}
                  initialFile={initialFile}
                  allowPartialSubmit={allowPartialSubmit}
                  theme={theme}
                  submitLabel="Import Valid Rows"
                  onComplete={(validRows) => {
                    setSubmittedRows(validRows as Record<string, unknown>[]);
                  }}
                />
              </section>

              {/* Compact Pro-Tip Footer Strip */}
              <div className="pg-pro-tip">
                <span className="pg-hint-dot" />
                <span>
                  <strong>Excel Power Tips:</strong> Drag across cells, row numbers, or column
                  headers (A–Z) • <strong>Right-click</strong> any cell for context menu • Drag the
                  corner square to auto-fill 4 ways • Press <kbd>Ctrl+C</kbd> / <kbd>Ctrl+V</kbd> to
                  copy/paste with Microsoft Excel.
                </span>
              </div>

              {/* Typed JSON Output Preview */}
              {submittedRows && (
                <section className="pg-output-card">
                  <div className="pg-output-header">
                    <div>
                      <h3 className="pg-output-title">
                        Typed Output Ready ({submittedRows.length.toLocaleString()} valid rows)
                      </h3>
                      <p className="pg-output-sub">
                        Produced by <code>onComplete(validRows)</code> with full TypeScript
                        inference. Showing first {Math.min(5, submittedRows.length)} rows:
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

          {view === 'components' && (
            <ComponentsShowcase
              theme={theme}
              onOpenPlayground={() => setView('workspace')}
            />
          )}

          {view === 'guide' && (
            <div className="pg-container">
              <div className="pg-guide-layout">
                <aside className="pg-guide-sidebar">
                  <div className="pg-sidebar-heading">On this page</div>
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
                </aside>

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

          {view === 'shortcuts' && (
            <div className="pg-container">
              <div className="pg-shortcuts-header">
                <div>
                  <div className="pg-eyebrow">
                    <Keyboard size={13} />
                    <span>Microsoft Excel Parity</span>
                  </div>
                  <h1 className="pg-hero-title">Excel Editor Interactions &amp; Shortcuts</h1>
                  <p className="pg-hero-subtitle">
                    Every gesture, right-click menu action, and keyboard shortcut built into{' '}
                    <code>&lt;SheetGrid /&gt;</code>.
                  </p>
                </div>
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
      </div>
    </div>
  );
}
