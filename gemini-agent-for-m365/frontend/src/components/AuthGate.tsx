import React, { useCallback, useEffect, useState } from 'react';
import { AUTH_REQUIRED_EVENT, geminiAgentApi, getApiToken, setApiToken, signInWithGoogle } from '../api/client';

type GateState =
  | { kind: 'checking' }
  | { kind: 'open' } // backend does not use Google sign-in
  | { kind: 'signed_out'; error?: string }
  | { kind: 'signing_in' }
  | { kind: 'signed_in'; email: string };

/**
 * Shows "Sign in with Google" when the backend runs in Google Identity mode, and renders the
 * task pane once the user has an app session. Any 401 from the API returns the user here.
 */
export const AuthGate: React.FC<{ children: React.ReactNode }> = ({ children }) => {
  const [state, setState] = useState<GateState>({ kind: 'checking' });

  const verifySession = useCallback(async () => {
    try {
      const cfg = await geminiAgentApi.authConfig();
      if (!cfg.google_sign_in) {
        setState({ kind: 'open' });
        return;
      }
      if (!getApiToken()) {
        setState({ kind: 'signed_out' });
        return;
      }
      const me = await geminiAgentApi.me();
      setState({ kind: 'signed_in', email: me.user_id });
    } catch (err: any) {
      const msg = String(err?.message || '');
      if (msg.includes('API 404')) {
        // Older backend without /api/auth/config: it has no Google sign-in.
        setState({ kind: 'open' });
      } else if (msg.includes('API 401')) {
        setApiToken('');
        setState({ kind: 'signed_out' });
      } else {
        setState({ kind: 'signed_out', error: `Cannot reach the GeminiAgent service: ${msg}` });
      }
    }
  }, []);

  useEffect(() => {
    verifySession();
    const onAuthRequired = () => {
      setState((curr) => {
        if (curr.kind !== 'signed_in') return curr;
        setApiToken('');
        return { kind: 'signed_out', error: 'Your Google session ended. Sign in again.' };
      });
    };
    window.addEventListener(AUTH_REQUIRED_EVENT, onAuthRequired);
    return () => window.removeEventListener(AUTH_REQUIRED_EVENT, onAuthRequired);
  }, [verifySession]);

  const handleSignIn = async () => {
    setState({ kind: 'signing_in' });
    try {
      const res = await signInWithGoogle();
      setApiToken(res.sessionToken);
      setState({ kind: 'signed_in', email: res.email });
    } catch (err: any) {
      setState({ kind: 'signed_out', error: err?.message || 'Sign-in failed.' });
    }
  };

  const handleSignOut = async () => {
    try {
      await geminiAgentApi.logout();
    } catch {
      // the local token is dropped either way
    }
    setApiToken('');
    setState({ kind: 'signed_out' });
  };

  if (state.kind === 'open') return <>{children}</>;

  if (state.kind === 'signed_in') {
    return (
      <div style={{ display: 'flex', flexDirection: 'column', height: '100vh' }}>
        <div className="auth-bar" role="status">
          <span title="Gemini Enterprise is called with this Google account">Google: {state.email}</span>
          <button type="button" className="btn btn-ghost btn-sm" onClick={handleSignOut}>
            Sign out
          </button>
        </div>
        <div style={{ flex: 1, minHeight: 0 }}>{children}</div>
      </div>
    );
  }

  return (
    <main className="auth-screen">
      <h2>GeminiAgent for Microsoft 365</h2>
      <p>Sign in with your Google Workspace account to use your Gemini Enterprise agent from this add-in.</p>
      <button
        type="button"
        className="btn btn-primary"
        onClick={handleSignIn}
        disabled={state.kind === 'checking' || state.kind === 'signing_in'}
      >
        {state.kind === 'signing_in' ? 'Waiting for Google…' : state.kind === 'checking' ? 'Checking…' : 'Sign in with Google'}
      </button>
      {state.kind === 'signed_out' && state.error && (
        <p className="auth-error" role="alert">
          {state.error}
        </p>
      )}
    </main>
  );
};
