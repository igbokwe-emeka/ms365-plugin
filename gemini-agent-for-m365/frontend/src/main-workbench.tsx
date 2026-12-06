import React from 'react';
import ReactDOM from 'react-dom/client';
import { WorkbenchApp } from './components/simulator/WorkbenchApp';
import './styles/gemini-agent.css';

ReactDOM.createRoot(document.getElementById('root')!).render(
  <React.StrictMode>
    <WorkbenchApp />
  </React.StrictMode>
);
