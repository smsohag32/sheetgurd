/**
 * Reusable developer code snippet viewer with filename header, language badge,
 * and one-click clipboard copy feedback.
 */

import { Check, Copy, Terminal } from 'lucide-react';
import { useState } from 'react';

export interface CodeBlockProps {
  title?: string;
  language?: string;
  code: string;
}

export function CodeBlock({ title, language = 'ts', code }: CodeBlockProps) {
  const [copied, setCopied] = useState(false);

  const handleCopy = async () => {
    try {
      await navigator.clipboard.writeText(code);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 1800);
    } catch {
      // Fallback for non-secure origins
      const area = document.createElement('textarea');
      area.value = code;
      area.style.position = 'fixed';
      area.style.opacity = '0';
      document.body.appendChild(area);
      area.select();
      document.execCommand('copy');
      document.body.removeChild(area);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 1800);
    }
  };

  return (
    <div className="pg-code">
      <div className="pg-code-header">
        <div className="pg-code-meta">
          <Terminal size={13} className="pg-code-icon" />
          <span className="pg-code-title">{title ?? 'Snippet'}</span>
          <span className="pg-code-lang">{language}</span>
        </div>
        <button
          type="button"
          className="pg-copy-btn"
          onClick={() => void handleCopy()}
          aria-label="Copy code snippet"
        >
          {copied ? <Check size={13} /> : <Copy size={13} />}
          <span>{copied ? 'Copied' : 'Copy'}</span>
        </button>
      </div>
      <pre className="pg-code-pre">
        <code>{code}</code>
      </pre>
    </div>
  );
}
