/**
 * Microsoft Graph token acquisition via MSAL Nested App Authentication (NAA).
 *
 * - Tokens are obtained and cached by MSAL inside the task pane (sessionStorage), never by our code,
 *   never in localStorage, and never sent to the GeminiAgent backend.
 * - Silent acquisition is tried first; interactive consent needs a user gesture, so it is only
 *   triggered from an explicit "Connect Microsoft Graph" click (connectMicrosoftGraph).
 *
 * Configuration (Vite env): VITE_ENTRA_CLIENT_ID (required), VITE_ENTRA_TENANT_ID (default "organizations").
 */

const LEGACY_TOKEN_KEY = 'geminiAgentMsGraphToken';

type TokenResult = { accessToken: string };
type NestablePca = {
  acquireTokenSilent(req: { scopes: string[] }): Promise<TokenResult>;
  acquireTokenPopup(req: { scopes: string[] }): Promise<TokenResult>;
};

let pcaPromise: Promise<NestablePca> | null = null;

function env(name: string): string {
  return String(((import.meta as any).env || {})[name] || '').trim();
}

/** Remove any raw Graph token written to localStorage by earlier builds. */
export function clearLegacyGraphToken(): void {
  try {
    window.localStorage.removeItem(LEGACY_TOKEN_KEY);
  } catch {
    // storage unavailable in restricted webviews
  }
}

export function graphAuthConfigured(): boolean {
  return Boolean(env('VITE_ENTRA_CLIENT_ID'));
}

async function getPca(): Promise<NestablePca> {
  const clientId = env('VITE_ENTRA_CLIENT_ID');
  if (!clientId) {
    throw new Error('Microsoft Graph sign-in is not configured: set VITE_ENTRA_CLIENT_ID for the add-in build.');
  }
  if (!pcaPromise) {
    const tenant = env('VITE_ENTRA_TENANT_ID') || 'organizations';
    pcaPromise = (async () => {
      // @ts-ignore -- types come from @azure/msal-browser once `npm install` has run
      const msal: any = await import('@azure/msal-browser');
      return (await msal.createNestablePublicClientApplication({
        auth: { clientId, authority: `https://login.microsoftonline.com/${tenant}` },
        cache: { cacheLocation: 'sessionStorage' },
      })) as NestablePca;
    })();
    // Allow a retry after a failed initialisation instead of caching the rejection forever.
    pcaPromise.catch(() => {
      pcaPromise = null;
    });
  }
  return pcaPromise;
}

export class GraphConsentRequiredError extends Error {}

/** Silent token for Graph; throws GraphConsentRequiredError when the user must click Connect. */
export async function acquireGraphTokenSilent(scopes: readonly string[]): Promise<string> {
  clearLegacyGraphToken();
  const pca = await getPca();
  try {
    const res = await pca.acquireTokenSilent({ scopes: [...scopes] });
    return res.accessToken;
  } catch (err: any) {
    throw new GraphConsentRequiredError(
      `Microsoft Graph needs consent or sign-in (${err?.errorCode || err?.name || 'interaction_required'}). ` +
        'Click "Connect Microsoft Graph" in Settings, then retry.'
    );
  }
}

/** Interactive sign-in/consent. Call only from a user click. */
export async function connectMicrosoftGraph(scopes: readonly string[]): Promise<void> {
  const pca = await getPca();
  await pca.acquireTokenPopup({ scopes: [...scopes] });
}
