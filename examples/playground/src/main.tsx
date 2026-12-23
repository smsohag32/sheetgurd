/**
 * Client entrypoint for the SheetGuard Interactive Playground & Developer Guide.
 */

import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import 'sheetguard/ui/styles.css';
import './styles/playground.css';
import { App } from './App';

createRoot(document.getElementById('root')!).render(
  <StrictMode>
    <App />
  </StrictMode>,
);
