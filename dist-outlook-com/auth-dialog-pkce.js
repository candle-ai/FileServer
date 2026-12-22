/*
 * Sign-in dialog for the Outlook add-in (auth-dialog-pkce.html).
 *
 * A classic script, not a module, kept out of the page so the page's content
 * security policy can refuse inline script. Loaded at the end of <body>, so
 * the elements it reads already exist.
 */

// Environment detection and configuration
function getEnvironmentConfig() {
  const hostname = window.location.hostname;
  const path = window.location.pathname;
  const isLocal = hostname === 'localhost';
  
  if (isLocal) {
    // Check for env query param (initial dialog open) or sessionStorage (callback after redirect)
    const urlParams = new URLSearchParams(window.location.search);
    const envParam = urlParams.get('env') || sessionStorage.getItem('pkce_env');

    // Persist env choice so it survives the Cognito redirect
    if (envParam) sessionStorage.setItem('pkce_env', envParam);

    if (envParam === 'dev2') {
      // Dev2 local environment — uses dev2 AWS account (751821721024)
      return {
        environment: 'dev2-local',
        COGNITO_DOMAIN: 'https://auth.dev2.trycandle.ai',
        CLIENT_ID: '7iuhipiovk7d08esf8im7hr3ml',
        REDIRECT_URI: 'https://localhost:5174/auth-dialog-pkce.html?callback=true',
        TOKEN_ENDPOINT: 'https://auth.dev2.trycandle.ai/oauth2/token',
        USERINFO_ENDPOINT: 'https://auth.dev2.trycandle.ai/oauth2/userInfo'
      };
    }

    if (envParam === 'demo') {
      // Demo local environment — uses demo AWS account (482624378498)
      return {
        environment: 'demo-local',
        COGNITO_DOMAIN: 'https://auth.demo.trycandle.ai',
        CLIENT_ID: '580d2bi0qbpije4b55vflcsehg',
        REDIRECT_URI: 'https://localhost:5174/auth-dialog-pkce.html?callback=true',
        TOKEN_ENDPOINT: 'https://auth.demo.trycandle.ai/oauth2/token',
        USERINFO_ENDPOINT: 'https://auth.demo.trycandle.ai/oauth2/userInfo'
      };
    }

    // Default local environment — uses dev AWS account (663321693918)
    return {
      environment: 'local',
      COGNITO_DOMAIN: 'https://auth.dev.trycandle.ai',
      CLIENT_ID: '4hoar9e471p1vtkiaavocfgkdt',
      REDIRECT_URI: 'https://localhost:5174/auth-dialog-pkce.html?callback=true',
      TOKEN_ENDPOINT: 'https://auth.dev.trycandle.ai/oauth2/token',
      USERINFO_ENDPOINT: 'https://auth.dev.trycandle.ai/oauth2/userInfo'
    };
  } else if (path.includes('FileServer_Staging')) {
    // Staging environment (GitHub Pages)
    return {
      environment: 'staging',
      COGNITO_DOMAIN: 'https://auth.staging.trycandle.ai',
      CLIENT_ID: '22pj09tqppmia7sh207a3ufaq9',
      REDIRECT_URI: 'https://candle-ai.github.io/FileServer_Staging/dist-outlook-addin/src/apps/outlook-addin/auth-dialog-pkce.html?callback=true',
      TOKEN_ENDPOINT: 'https://auth.staging.trycandle.ai/oauth2/token',
      USERINFO_ENDPOINT: 'https://auth.staging.trycandle.ai/oauth2/userInfo'
    };
  } else if (path.includes('FileServer_Prod')) {
    // Prod environment (GitHub Pages)
    return {
      environment: 'prod',
      COGNITO_DOMAIN: 'https://auth.trycandle.ai',
      CLIENT_ID: '6s4fvuas12p625ssbstt48rpke',
      REDIRECT_URI: 'https://candle-ai.github.io/FileServer_Prod/dist-outlook-addin/src/apps/outlook-addin/auth-dialog-pkce.html?callback=true',
      TOKEN_ENDPOINT: 'https://auth.trycandle.ai/oauth2/token',
      USERINFO_ENDPOINT: 'https://auth.trycandle.ai/oauth2/userInfo'
    };
  } else if (path.includes('FileServer_Dev2')) {
    // Dev2 environment (GitHub Pages) — uses dev2 AWS account (751821721024)
    return {
      environment: 'dev2',
      COGNITO_DOMAIN: 'https://auth.dev2.trycandle.ai',
      CLIENT_ID: '7iuhipiovk7d08esf8im7hr3ml',
      REDIRECT_URI: 'https://candle-ai.github.io/FileServer_Dev2/dist-outlook-addin/src/apps/outlook-addin/auth-dialog-pkce.html?callback=true',
      TOKEN_ENDPOINT: 'https://auth.dev2.trycandle.ai/oauth2/token',
      USERINFO_ENDPOINT: 'https://auth.dev2.trycandle.ai/oauth2/userInfo'
    };
  } else if (path.includes('FileServer_Demo')) {
    // Demo environment (GitHub Pages) — uses demo AWS account (482624378498)
    return {
      environment: 'demo',
      COGNITO_DOMAIN: 'https://auth.demo.trycandle.ai',
      CLIENT_ID: '580d2bi0qbpije4b55vflcsehg',
      REDIRECT_URI: 'https://candle-ai.github.io/FileServer_Demo/dist-outlook-addin/src/apps/outlook-addin/auth-dialog-pkce.html?callback=true',
      TOKEN_ENDPOINT: 'https://auth.demo.trycandle.ai/oauth2/token',
      USERINFO_ENDPOINT: 'https://auth.demo.trycandle.ai/oauth2/userInfo'
    };
  } else {
    // Dev environment (GitHub Pages) — default fallback
    return {
      environment: 'dev',
      COGNITO_DOMAIN: 'https://auth.dev.trycandle.ai',
      CLIENT_ID: '4hoar9e471p1vtkiaavocfgkdt',
      REDIRECT_URI: 'https://candle-ai.github.io/FileServer/dist-outlook-addin/src/apps/outlook-addin/auth-dialog-pkce.html?callback=true',
      TOKEN_ENDPOINT: 'https://auth.dev.trycandle.ai/oauth2/token',
      USERINFO_ENDPOINT: 'https://auth.dev.trycandle.ai/oauth2/userInfo'
    };
  }
}

// PKCE utility functions
function generateCodeVerifier() {
  const array = new Uint8Array(32);
  crypto.getRandomValues(array);
  return base64URLEncode(array);
}

async function generateCodeChallenge(verifier) {
  const encoder = new TextEncoder();
  const data = encoder.encode(verifier);
  const digest = await crypto.subtle.digest('SHA-256', data);
  return base64URLEncode(new Uint8Array(digest));
}

function base64URLEncode(buffer) {
  return btoa(String.fromCharCode(...buffer))
    .replace(/\+/g, '-')
    .replace(/\//g, '_')
    .replace(/=/g, '');
}

function generateState() {
  return generateCodeVerifier(); // Use same function for state
}

// ---- Outlook on the web: handoff mode ---------------------------------
// On the web the taskpane owns the sign-in: it holds the PKCE verifier,
// hands this page a ready-made authorize URL, and polls the API for the
// code that Cognito parks there. Office requires the dialog's first page to
// be on the add-in's own domain, which is the only reason this page loads
// at all in that mode; its one job is to send the dialog window straight
// on to Cognito, with no click and no second window. Cognito's COOP header
// will sever Office's handle on this window a few seconds later and Office
// will report the dialog as closed; the taskpane knows to ignore that on
// the web, and the API callback page closes the window when sign-in ends.
//
// The page redirects to whatever it is handed, it is publicly hosted, and
// it redirects before Office is involved, so in a plain browser it would be
// an open redirector. It therefore accepts exactly one destination: the
// Cognito origin this environment signs in with (CONFIG.COGNITO_DOMAIN,
// the same value the taskpane builds the authorize URL from). Not another
// AWS customer's Cognito host, not another Candle environment's, not
// another Candle subdomain.
function isHandoffMode(search) {
  return new URLSearchParams(search).get('mode') === 'handoff';
}

function getHandoffAuthorizeUrl(search) {
  var params = new URLSearchParams(search);
  if (params.get('mode') !== 'handoff') return null;
  var raw = params.get('authorize');
  if (!raw) return null;
  var url;
  try {
    url = new URL(raw);
  } catch (e) {
    return null;
  }
  var expectedOrigin;
  try {
    expectedOrigin = new URL(CONFIG.COGNITO_DOMAIN).origin;
  } catch (e) {
    return null;
  }
  if (url.protocol !== 'https:' || url.origin !== expectedOrigin) return null;
  return url.toString();
}

// The one seam through which this page navigates, so tests can observe it.
function redirectToSignIn(authorizeUrl) {
  window.location.replace(authorizeUrl);
}

// Returns true when the page is in handoff mode (whether or not the
// redirect happened), so the caller knows the desktop flow does not apply.
function startHandoffIfRequested() {
  if (!isHandoffMode(window.location.search)) return false;
  var authorizeUrl = getHandoffAuthorizeUrl(window.location.search);
  if (!authorizeUrl) {
    console.error('Handoff mode with a missing or untrusted authorize URL');
    showError('This sign-in link is not valid. Close this window and try again from Candle.');
    return true;
  }
  console.log('Handoff mode: sending the dialog to Cognito...');
  showLoading();
  redirectToSignIn(authorizeUrl);
  return true;
}

// Initialize configuration
const CONFIG = getEnvironmentConfig();

// Display environment info
document.getElementById('env-info').textContent = `Environment: ${CONFIG.environment}`;

// Outlook on the web: leave for Cognito immediately. Everything below this
// point is the desktop in-dialog flow.
var IN_HANDOFF_MODE = startHandoffIfRequested();

async function startAuth() {
  if (IN_HANDOFF_MODE) {
    // Try Again after a refused URL simply re-runs the handoff check.
    startHandoffIfRequested();
    return;
  }

  console.log(`Starting PKCE authentication in ${CONFIG.environment} environment...`);
  showLoading();

  try {
    // Generate PKCE parameters
    const codeVerifier = generateCodeVerifier();
    const codeChallenge = await generateCodeChallenge(codeVerifier);
    const state = generateState();

    // Store PKCE parameters for callback
    sessionStorage.setItem('pkce_verifier', codeVerifier);
    sessionStorage.setItem('pkce_state', state);
    sessionStorage.setItem('pkce_environment', CONFIG.environment);

    // Build auth URL with PKCE
    const authUrl = `${CONFIG.COGNITO_DOMAIN}/login?` +
      `client_id=${CONFIG.CLIENT_ID}&` +
      `response_type=code&` +
      `scope=email+openid+profile&` +
      `redirect_uri=${encodeURIComponent(CONFIG.REDIRECT_URI)}&` +
      `code_challenge=${codeChallenge}&` +
      `code_challenge_method=S256&` +
      `state=${state}`;

    console.log('Auth URL:', authUrl);
    console.log('Redirect URI:', CONFIG.REDIRECT_URI);
    window.location.href = authUrl;
  } catch (error) {
    console.error('Error starting auth:', error);
    showError('Failed to start authentication: ' + error.message);
  }
}

async function handleCallback() {
  console.log(`Handling OAuth callback in ${CONFIG.environment} environment...`);
  showLoading();

  const urlParams = new URLSearchParams(window.location.search);
  const code = urlParams.get('code');
  const state = urlParams.get('state');
  const error = urlParams.get('error');
  const errorDescription = urlParams.get('error_description');

  if (error || errorDescription) {
    // A refusal from a Cognito trigger (address not added to Candle, wrong
    // sign-in method) lands here as error_description, written as
    // "PreSignUp failed with error <sentence>." Show the sentence and hand
    // it to the taskpane, which closes this dialog and shows it in the
    // panel. Mirrors cleanCognitoErrorDescription in
    // src/platforms/helpers/authErrors.ts.
    console.error('OAuth error:', error, errorDescription);
    const message = readableSignInError(errorDescription, error);
    showError(message);
    sendMessage({ type: 'AUTH_ERROR', error: message });
    return;
  }

  if (!code) {
    console.error('No authorization code received');
    showError(SIGN_IN_FAILED_MESSAGE);
    sendMessage({ type: 'AUTH_ERROR', error: SIGN_IN_FAILED_MESSAGE });
    return;
  }

  // Validate state
  const storedState = sessionStorage.getItem('pkce_state');
  if (state !== storedState) {
    console.error('State mismatch:', { received: state, stored: storedState });
    showError('Invalid state parameter - possible security issue');
    return;
  }

  try {
    // Exchange code for tokens
    const codeVerifier = sessionStorage.getItem('pkce_verifier');
    if (!codeVerifier) {
      throw new Error('Code verifier not found in session storage');
    }

    const tokens = await exchangeCodeForTokens(code, codeVerifier);
    
    // Clean up
    sessionStorage.removeItem('pkce_verifier');
    sessionStorage.removeItem('pkce_state');
    sessionStorage.removeItem('pkce_environment');
    sessionStorage.removeItem('pkce_env');

    console.log('Authentication successful');
    sendMessage({ 
      type: 'AUTH_SUCCESS', 
      tokens: tokens,
      environment: CONFIG.environment
    });
  } catch (error) {
    console.error('Token exchange failed:', error);
    showError('Token exchange failed: ' + error.message);
  }
}

async function exchangeCodeForTokens(code, verifier) {
  const tokenRequest = {
    grant_type: 'authorization_code',
    code: code,
    redirect_uri: CONFIG.REDIRECT_URI,
    client_id: CONFIG.CLIENT_ID,
    code_verifier: verifier
  };

  console.log('Exchanging code for tokens...');
  console.log('Token request (without code):', { ...tokenRequest, code: '[REDACTED]' });
  
  const response = await fetch(CONFIG.TOKEN_ENDPOINT, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams(tokenRequest).toString()
  });

  if (!response.ok) {
    const errorText = await response.text();
    console.error('Token exchange response:', response.status, errorText);
    throw new Error(`Token exchange failed: ${response.status} ${errorText}`);
  }

  const tokens = await response.json();
  console.log('Tokens received successfully');
  
  // Fetch user info
  let userInfo = null;
  try {
    const userInfoResponse = await fetch(CONFIG.USERINFO_ENDPOINT, {
      headers: { Authorization: `Bearer ${tokens.access_token}` }
    });

    if (userInfoResponse.ok) {
      userInfo = await userInfoResponse.json();
      console.log('User info retrieved successfully');
    } else {
      console.warn('Failed to fetch user info:', userInfoResponse.status);
    }
  } catch (error) {
    console.warn('Error fetching user info:', error);
  }

  return {
    access_token: tokens.access_token,
    refresh_token: tokens.refresh_token,
    id_token: tokens.id_token,
    expires_in: tokens.expires_in,
    token_type: tokens.token_type || 'Bearer',
    fetched_at: Math.floor(Date.now()),
    userInfo: userInfo
  };
}

const SIGN_IN_FAILED_MESSAGE = 'Sign-in could not be completed. Please try again. If this keeps happening, contact your admin or the Candle team.';

function readableSignInError(description, errorCode) {
  const text = (description || '')
    // Cognito wraps the trigger sentence twice: the API layer adds
    // "<Trigger> failed with error ", and managed login renders that
    // behind "Invalid input: ". Match any lead-in up to the first
    // "failed with error" so both forms are stripped. Kept identical to
    // TRIGGER_PREFIX in src/platforms/helpers/authErrors.ts and to the
    // copy in apps/options/public/oauth-callback.js.
    .replace(/^\s*(?:[^:]{0,80}:\s*)?[A-Za-z_]+ failed with error[:\s]*/i, '')
    .trim()
    .replace(/\.{2,}$/, '.');
  if (text) {
    return text;
  }
  if (errorCode === 'access_denied') {
    return 'The sign-in window was closed before sign-in finished. Try again when you are ready.';
  }
  return SIGN_IN_FAILED_MESSAGE;
}

function sendMessage(message) {
  console.log('Sending message:', { ...message, tokens: message.tokens ? '[REDACTED]' : undefined });
  
  // Try Office Dialog API first
  if (typeof Office !== 'undefined' && Office.context && Office.context.ui && Office.context.ui.messageParent) {
    try {
      Office.context.ui.messageParent(JSON.stringify(message));
      console.log('Message sent via Office.context.ui.messageParent');
      return;
    } catch (error) {
      console.error('Office.context.ui.messageParent failed:', error);
    }
  }
  
  // Fallback to postMessage
  try {
    if (window.opener && !window.opener.closed) {
      window.opener.postMessage(message, '*');
      console.log('Message sent via postMessage');
    } else {
      console.warn('No window.opener available');
    }
  } catch (error) {
    console.error('postMessage failed:', error);
  }
}

function showLoading() {
  document.getElementById('sign-in').style.display = 'none';
  document.getElementById('loading').style.display = 'block';
  document.getElementById('error').style.display = 'none';
}

function showError(message) {
  document.getElementById('sign-in').style.display = 'none';
  document.getElementById('loading').style.display = 'none';
  document.getElementById('error').style.display = 'block';
  document.getElementById('error-message').textContent = message;
}

// Initialize when Office is ready
Office.onReady(() => {
  console.log(`Office ready in auth dialog (${CONFIG.environment} environment)`);
  if (IN_HANDOFF_MODE) return;

  // Check if this is a callback
  const urlParams = new URLSearchParams(window.location.search);
  if (urlParams.get('callback') === 'true') {
    handleCallback();
  }
});

// Fallback initialization if Office.js doesn't load
setTimeout(() => {
  if (typeof Office === 'undefined' || !Office.context) {
    console.log('Office.js not available, using fallback initialization');
    const urlParams = new URLSearchParams(window.location.search);
    if (urlParams.get('callback') === 'true') {
      handleCallback();
    }
  }
}, 2000);

document.getElementById('sign-in').addEventListener('click', function () { startAuth(); });
document.getElementById('try-again').addEventListener('click', function () { location.reload(); });
