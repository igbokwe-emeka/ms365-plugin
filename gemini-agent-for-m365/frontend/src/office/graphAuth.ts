/**
 * Microsoft Graph token acquisition via MSAL Nested App Authentication (NAA)
 * with built-in fallback to Office.auth.getAccessToken({ forMSGraphAccess: true }).
 *
 * - Tokens are obtained and cached only in session memory / MSAL sessionStorage inside the task pane,
 *   never in localStorage, and never sent to the GeminiAgent backend.
 * - Silent acquisition is tried first; interactive consent requires a user gesture, so it is only
 *   triggered from an explicit "Connect Microsoft Graph" click (connectMicrosoftGraph).
 *
 * Configuration (Vite env): VITE_ENTRA_CLIENT_ID (required for MSAL NAA), VITE_ENTRA_TENANT_ID (default "organizations").
 */

declare const Office: any;

const LEGACY_TOKEN_KEY = 'geminiAgentMsGraphToken';

type TokenResult = { accessToken: string };
type NestablePca = {
  acquireTokenSilent(req: { scopes: string[] }): Promise<TokenResult>;
  acquireTokenPopup(req: { scopes: string[] }): Promise<TokenResult>;
};

let pcaPromise: Promise<NestablePca | null> | null = null;
let officeSsoSessionToken: { token: string; expiresAt: number } | null = null;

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
  return Boolean(env('VITE_ENTRA_CLIENT_ID')) || Boolean(typeof Office !== 'undefined' && Office?.auth?.getAccessToken);
}

async function getOptionalMsalPca(): Promise<NestablePca | null> {
  const clientId = env('VITE_ENTRA_CLIENT_ID');
  if (!clientId) return null;
  if (!pcaPromise) {
    const tenant = env('VITE_ENTRA_TENANT_ID') || 'organizations';
    const pkgName = '@azure/msal-browser';
    pcaPromise = (async () => {
      try {
        const msal: any = await import(/* @vite-ignore */ pkgName);
        return (await msal.createNestablePublicClientApplication({
          auth: { clientId, authority: `https://login.microsoftonline.com/${tenant}` },
          cache: { cacheLocation: 'sessionStorage' },
        })) as NestablePca;
      } catch {
        return null;
      }
    })();
    pcaPromise.catch(() => {
      pcaPromise = null;
    });
  }
  return pcaPromise;
}

async function acquireViaOfficeSso(interactive: boolean): Promise<string> {
  if (!interactive && officeSsoSessionToken && Date.now() < officeSsoSessionToken.expiresAt) {
    return officeSsoSessionToken.token;
  }
  if (typeof Office === 'undefined' || typeof Office?.auth?.getAccessToken !== 'function') {
    throw new Error('Microsoft Graph sign-in is not configured (set VITE_ENTRA_CLIENT_ID or run inside a SSO-enabled Office host).');
  }
  const token: string = await Office.auth.getAccessToken({
    allowSignInPrompt: interactive,
    allowConsentPrompt: interactive,
    forMSGraphAccess: true,
  });
  officeSsoSessionToken = { token, expiresAt: Date.now() + 45 * 60 * 1000 };
  return token;
}

export class GraphConsentRequiredError extends Error {}

/** Silent token for Graph; throws GraphConsentRequiredError when the user must click Connect. */
export async function acquireGraphTokenSilent(scopes: readonly string[]): Promise<string> {
  clearLegacyGraphToken();
  const pca = await getOptionalMsalPca();
  if (pca) {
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
  try {
    return await acquireViaOfficeSso(false);
  } catch (err: any) {
    throw new GraphConsentRequiredError(
      `Microsoft Graph needs consent or sign-in (${err?.code || err?.name || 'interaction_required'}). ` +
        'Click "Connect Microsoft Graph" in Settings, then retry.'
    );
  }
}

/** Interactive sign-in/consent. Call only from a user click. */
export async function connectMicrosoftGraph(scopes: readonly string[]): Promise<void> {
  const pca = await getOptionalMsalPca();
  if (pca) {
    await pca.acquireTokenPopup({ scopes: [...scopes] });
    return;
  }
  await acquireViaOfficeSso(true);
}
