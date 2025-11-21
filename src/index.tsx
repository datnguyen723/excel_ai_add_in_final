// Fix: Declared Office global to resolve type errors. The root cause is likely a missing @types/office-js package.
declare const Office: any;

import React from 'react';
import ReactDOM from 'react-dom/client';
import App from './App';
import './index.css';

Office.onReady((info) => {
  if (info.host === Office.HostType.Excel) {
    const rootElement = document.getElementById('root');
    if (!rootElement) {
      throw new Error("Could not find root element to mount to");
    }

    const root = ReactDOM.createRoot(rootElement);
    root.render(
      <React.StrictMode>
        <App />
      </React.StrictMode>
    );
  }
});