import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import { App } from './App';
import { FILE_ONLY, fetchDiagnostics } from './api';
import { ErrorBoundary } from './ErrorBoundary';
import './styles.css';

createRoot(document.getElementById('root')!).render(
  <StrictMode>
    <ErrorBoundary diagnostics={FILE_ONLY ? fetchDiagnostics : undefined}>
      <App />
    </ErrorBoundary>
  </StrictMode>,
);
