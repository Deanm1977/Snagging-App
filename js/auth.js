// Microsoft 365 sign-in (MSAL). Staff use their work account; subcontractors
// sign in as guests that have been invited into the company's Microsoft 365.
import { CONFIG } from './config.js';

const SCOPES = ['User.Read', 'Sites.ReadWrite.All'];
let pca = null;
let account = null;

function loadScript(src) {
  return new Promise((resolve, reject) => {
    const s = document.createElement('script');
    s.src = src;
    s.onload = resolve;
    s.onerror = () => reject(new Error('Could not load ' + src));
    document.head.appendChild(s);
  });
}

export async function initAuth() {
  // Test hook: lets automated tests stand in for Microsoft sign-in.
  if (window.__testAuth) {
    account = window.__testAuth.account;
    return account;
  }
  if (!window.msal) await loadScript('vendor/msal-browser.min.js');
  pca = new window.msal.PublicClientApplication({
    auth: {
      clientId: CONFIG.clientId,
      authority: `https://login.microsoftonline.com/${CONFIG.tenantId}`,
      redirectUri: new URL('redirect.html', location.href).href,
      postLogoutRedirectUri: new URL('./', location.href).href,
    },
    // localStorage keeps people signed in, so the app opens offline on site.
    cache: { cacheLocation: 'localStorage' },
  });
  await pca.initialize();
  try {
    const res = await pca.handleRedirectPromise();
    if (res?.account) account = res.account;
  } catch (e) {
    console.warn('Sign-in did not complete', e);
  }
  account ||= pca.getActiveAccount() || pca.getAllAccounts()[0] || null;
  if (account) pca.setActiveAccount(account);
  return account;
}

export function currentUser() {
  if (!account) return null;
  return { name: account.name || account.username, email: account.username };
}

export function signIn() {
  return pca.loginRedirect({ scopes: SCOPES, prompt: 'select_account' });
}

export function signOut() {
  if (window.__testAuth) return;
  return pca.logoutRedirect({ account });
}

export class NeedsSignIn extends Error {}

// Gets a token without leaving the page. If Microsoft needs the person to sign in
// again, throws NeedsSignIn so the app can show a button rather than jump away mid-job.
export async function getToken() {
  if (window.__testAuth) return window.__testAuth.token;
  if (!account) throw new NeedsSignIn('Not signed in');
  try {
    const r = await pca.acquireTokenSilent({ scopes: SCOPES, account });
    return r.accessToken;
  } catch (e) {
    if (e instanceof window.msal.InteractionRequiredAuthError) throw new NeedsSignIn('Sign in again');
    throw e;
  }
}

export function reauthenticate() {
  return pca.acquireTokenRedirect({ scopes: SCOPES, account });
}
