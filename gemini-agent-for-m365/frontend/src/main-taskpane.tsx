import React, { useEffect, useState } from 'react';
import ReactDOM from 'react-dom/client';
import { GeminiAgentSidebar } from './components/GeminiAgentSidebar';
import { AuthGate } from './components/AuthGate';
import { createLiveOfficeBridge, detectLiveOfficeHost, type OfficeHostBridge } from './office/bridge';
import type { HostApp } from './types/geminiAgent';
import './styles/gemini-agent.css';

declare const Office: any;

function getFallbackHostFromQuery(): HostApp {
  const params = new URLSearchParams(window.location.search);
  const h = (params.get('host') || 'excel').toLowerCase();
  if (h === 'word' || h === 'powerpoint' || h === 'outlook') return h;
  return 'excel';
}

function syncOfficeTheme(): void {
  try {
    const bg = String(Office?.context?.officeTheme?.bodyBackgroundColor || '').replace('#', '').trim();
    if (bg.length === 6) {
      const r = parseInt(bg.slice(0, 2), 16);
      const g = parseInt(bg.slice(2, 4), 16);
      const b = parseInt(bg.slice(4, 6), 16);
      const luminance = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
      document.documentElement.dataset.theme = luminance < 0.5 ? 'dark' : 'light';
    }
  } catch {
    // ignore outside live Office
  }
}

const TaskPaneRoot: React.FC = () => {
  const [bridge, setBridge] = useState<OfficeHostBridge | null>(null);
  const [sessionId, setSessionId] = useState<string>('default-deal-session');

  useEffect(() => {
    const mountBridge = (host: HostApp, isLive: boolean) => {
      if (isLive) {
        setBridge(createLiveOfficeBridge(host));
      } else {
        setBridge({
          mode: 'simulator',
          hostApp: host,
          getContext: async () => ({
            host_app: host,
            file_name: `Standalone ${host.toUpperCase()} Task Pane`,
            active_view: 'Task Pane Preview',
            selection: '',
            summary: `Task pane opened directly in browser for ${host.toUpperCase()}.`,
            data: {},
          }),
          applyAction: async (action) =>
            `Staged "${action.title}". Sideload this taskpane inside Microsoft ${host.toUpperCase()} to execute directly via Office.js!`,
        });
      }
    };

    if (typeof Office !== 'undefined' && typeof Office.onReady === 'function') {
      Office.onReady(() => {
        syncOfficeTheme();
        const liveHost = detectLiveOfficeHost();
        if (liveHost) {
          mountBridge(liveHost, true);
        } else {
          mountBridge(getFallbackHostFromQuery(), false);
        }
      });
    } else {
      mountBridge(getFallbackHostFromQuery(), false);
    }
  }, []);

  if (!bridge) {
    return (
      <main style={{ display: 'grid', placeItems: 'center', height: '100vh', fontSize: 13 }}>
        Connecting GeminiAgent to Microsoft 365…
      </main>
    );
  }

  return (
    <GeminiAgentSidebar
      sessionId={sessionId}
      bridge={bridge}
      standalone
      onNewThread={async () => {
        const created = await import('./api/client').then((m) =>
          m.geminiAgentApi.createSession(`Excel Add-in Session (${new Date().toLocaleTimeString()})`)
        );
        setSessionId(created.id);
      }}
      activeContextLabel={
        bridge.mode === 'office_live'
          ? `Live Office.js · ${bridge.hostApp.toUpperCase()}`
          : `Task Pane Preview · ${bridge.hostApp.toUpperCase()}`
      }
    />
  );
};

ReactDOM.createRoot(document.getElementById('root')!).render(
  <React.StrictMode>
    <AuthGate>
      <TaskPaneRoot />
    </AuthGate>
  </React.StrictMode>
);
