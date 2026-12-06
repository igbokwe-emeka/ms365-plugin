import React, { useEffect, useState } from 'react';
import ReactDOM from 'react-dom/client';
import { GeminiAgentSidebar } from './components/GeminiAgentSidebar';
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
    <TaskPaneRoot />
  </React.StrictMode>
);
