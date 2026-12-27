/**
 * EXO Tools – Reverse Mailbox Permission Search
 * Express web application entry point.
 */

"use strict";

const path = require("path");
const fs = require("fs");
const { URL } = require("url");
const { execFile } = require("child_process");
const crypto = require("crypto");

const express = require("express");
const session = require("express-session");
const FileStore = require("session-file-store")(session);
const { rateLimit, ipKeyGenerator } = require("express-rate-limit");
const msal = require("@azure/msal-node");
const axios = require("axios");

const config = require("./config");

function getBuildMetadata() {
  return {
    commit: process.env.GIT_COMMIT || "unknown",
    buildTime: process.env.BUILD_TIME || "unknown",
  };
}

// ---------------------------------------------------------------------------
// Logging
// ---------------------------------------------------------------------------
const logger = {
  info: (...args) => console.log(new Date().toISOString(), "INFO", ...args),
  warn: (...args) => console.warn(new Date().toISOString(), "WARN", ...args),
  error: (...args) => console.error(new Date().toISOString(), "ERROR", ...args),
};

// ---------------------------------------------------------------------------
// App setup
// ---------------------------------------------------------------------------
const app = express();
app.set("view engine", "ejs");
app.set("views", path.join(__dirname, "views"));

app.disable("x-powered-by");

// Trust X-Forwarded-* only from the configured number of reverse proxies.
app.set("trust proxy", config.TRUST_PROXY_HOPS);

// Security headers. Framing is forbidden because a framed page on another site gets no
// session cookie and could otherwise be used to attack a signed-in admin. The CDN is
// limited to the exact packages in use, since it serves any npm package.
const CDN = "https://cdn.jsdelivr.net/npm";
const CONTENT_SECURITY_POLICY = [
  "default-src 'self'",
  `script-src 'self' ${CDN}/bootstrap@5.3.2/`,
  `style-src 'self' ${CDN}/bootstrap@5.3.2/ ${CDN}/bootstrap-icons@1.11.3/`,
  "style-src-attr 'unsafe-inline'", // the templates use style="" attributes
  `font-src 'self' ${CDN}/bootstrap-icons@1.11.3/`,
  "img-src 'self' data:",
  "object-src 'none'",
  "base-uri 'none'",
  "form-action 'self'",
  "frame-ancestors 'none'",
].join("; ");

app.use((_req, res, next) => {
  res.set({
    "Content-Security-Policy": CONTENT_SECURITY_POLICY,
    "X-Frame-Options": "DENY",
    "X-Content-Type-Options": "nosniff",
    "Referrer-Policy": "same-origin",
  });
  next();
});

// Parse JSON request bodies
app.use(express.json());

// Serve static files
app.use("/static", express.static(path.join(__dirname, "static")));

// CSRF protection for API mutation endpoints.
// Verify that POST/PUT/PATCH/DELETE requests to /api/* include a JSON
// Content-Type header.  Browsers cannot send cross-origin requests with
// this content type from plain HTML forms, so this check effectively
// prevents CSRF attacks on the API endpoints.
app.use("/api", (req, res, next) => {
  if (["POST", "PUT", "PATCH", "DELETE"].includes(req.method)) {
    const ct = req.headers["content-type"] || "";
    if (!ct.includes("application/json")) {
      return res.status(415).json({ error: "Content-Type must be application/json" });
    }
  }
  next();
});

// ---------------------------------------------------------------------------
// Session directory setup
// ---------------------------------------------------------------------------

/**
 * Make the session directory (login state and refresh tokens) private to this user.
 * On a mounted volume that belongs to another account this can fail; that is only a
 * warning for the configured directory. The fallback in the shared /tmp must be ours.
 */
function restrictToOwner(dir, preferred) {
  try {
    fs.chmodSync(dir, 0o700);
  } catch (err) {
    if (dir !== preferred) throw err;
    logger.warn(`Could not restrict permissions of ${dir}: ${err.message}`);
  }
}

/**
 * Return the first writable candidate directory, creating it if needed.
 */
function findSessionDir(preferred) {
  for (const candidate of [preferred, "/tmp/exo_session"]) {
    try {
      fs.mkdirSync(candidate, { recursive: true, mode: 0o700 });
      restrictToOwner(candidate, preferred);
      const probe = path.join(candidate, ".write_probe");
      fs.writeFileSync(probe, "");
      fs.unlinkSync(probe);
      return candidate;
    } catch {
      logger.warn(`Session directory not writable: ${candidate} – trying next`);
    }
  }
  throw new Error(
    `No writable session directory found. Tried: ${preferred} and /tmp/exo_session. ` +
      "Set SESSION_FILE_DIR to a writable path."
  );
}

const sessionDir = findSessionDir(config.SESSION_FILE_DIR);
logger.info(`Using session directory: ${sessionDir}`);

// ---------------------------------------------------------------------------
// Session middleware
// ---------------------------------------------------------------------------
app.use(
  session({
    store: new FileStore({
      path: sessionDir,
      ttl: 86400,
      retries: 0,
      fileExtension: ".json",
    }),
    secret: config.SECRET_KEY,
    resave: false,
    saveUninitialized: false,
    cookie: {
      httpOnly: config.SESSION_COOKIE_HTTPONLY,
      sameSite: config.SESSION_COOKIE_SAMESITE,
      secure: config.SESSION_COOKIE_SECURE,
    },
  })
);

// ---------------------------------------------------------------------------
// Rate limiting
// ---------------------------------------------------------------------------

// Azure App Service (and some reverse proxies) include the client port in the
// X-Forwarded-For header (e.g. "91.37.41.151:59928").  With trust proxy,
// Express propagates that raw string as req.ip, which express-rate-limit
// rejects as an invalid IP address.  This helper strips the port so every
// rate-limiter can hand a plain IP address to express-rate-limit's IPv6-safe
// key generator.
function ipKey(req) {
  const ip = req.ip || req.socket.remoteAddress || "";
  let normalizedIp = ip;
  // Bracket-notation IPv6 with port: "[2001:db8::1]:12345" → "2001:db8::1"
  if (ip.startsWith("[")) {
    normalizedIp = ip.replace(/^\[|\].*$/g, "");
  } else {
    // IPv4 with port: "1.2.3.4:12345" → "1.2.3.4" (exactly one colon)
    const colonCount = (ip.match(/:/g) || []).length;
    if (colonCount === 1) {
      normalizedIp = ip.substring(0, ip.lastIndexOf(":"));
    }
  }
  // Pure IPv4 or bare IPv6 – return as-is.
  // An empty string here (no remote address at all) is an extreme edge case;
  // Express always populates req.socket.remoteAddress for live TCP connections.
  return ipKeyGenerator(normalizedIp || "127.0.0.1");
}

// General API rate limiter: 60 requests per minute per IP
const apiLimiter = rateLimit({
  windowMs: 60 * 1000,
  max: 60,
  standardHeaders: true,
  legacyHeaders: false,
  keyGenerator: ipKey,
  message: { error: "Too many requests, please try again later." },
});
app.use("/api/", apiLimiter);

// Stricter limiter for the permission-check endpoint (expensive PowerShell call).
// Only applied to the POST (job-start) route, not the GET (poll) route.
const permissionsLimiter = rateLimit({
  windowMs: 60 * 1000,
  max: 5,
  standardHeaders: true,
  legacyHeaders: false,
  keyGenerator: ipKey,
  message: { error: "Too many permission check requests, please try again later." },
});

// ---------------------------------------------------------------------------
// Async permission-check job store
// ---------------------------------------------------------------------------

/**
 * In-memory map of jobId → job object.
 * Each job: { status, upn, oid, startedAt, result, error, child }
 * status: "pending" | "done" | "error"
 */
const jobs = new Map();

/** Environment for the PowerShell process, without the web app's own secrets. */
function powershellEnv() {
  const env = { ...process.env, EXO_CERT_PASSWORD: config.EXO_CERT_PASSWORD };
  delete env.CLIENT_SECRET;
  delete env.SECRET_KEY;
  return env;
}

// Purge completed/failed jobs older than 1 hour to prevent unbounded growth.
// Only removes non-pending jobs so active long-running checks are never evicted
// mid-flight (PS_TIMEOUT caps execution at ≤ 600 s, so in practice no pending
// job survives 1 hour, but we guard defensively).
setInterval(() => {
  const cutoff = Date.now() - 60 * 60 * 1000;
  for (const [id, job] of jobs) {
    if (job.status !== "pending" && job.startedAt < cutoff) jobs.delete(id);
  }
}, 10 * 60 * 1000).unref();

// Auth route rate limiter: prevent brute-force / enumeration on login and
// callback endpoints (30 attempts per 15 minutes per IP).
const authLimiter = rateLimit({
  windowMs: 15 * 60 * 1000,
  max: 30,
  standardHeaders: true,
  legacyHeaders: false,
  keyGenerator: ipKey,
  message: "Too many authentication attempts. Please try again later.",
});

// ---------------------------------------------------------------------------
// MSAL token cache (filesystem-backed)
// ---------------------------------------------------------------------------

// Separate directory for MSAL token caches to keep session cookies small.
const msalCacheDir = path.join(sessionDir, "msal_tokens");
fs.mkdirSync(msalCacheDir, { recursive: true });

/** How long MSAL token caches persist on disk (ms). */
const MSAL_CACHE_TTL = 86400 * 1000; // 24 hours

function getMsalCachePath(oid) {
  // Sanitise OID to prevent path traversal
  const safeOid = oid.replace(/[^a-zA-Z0-9-]/g, "");
  return path.join(msalCacheDir, `msal_${safeOid}.json`);
}

function loadMsalCache(oid) {
  if (!oid) return null;
  const filePath = getMsalCachePath(oid);
  try {
    if (fs.existsSync(filePath)) {
      const stat = fs.statSync(filePath);
      // Check TTL
      if (Date.now() - stat.mtimeMs > MSAL_CACHE_TTL) {
        fs.unlinkSync(filePath);
        return null;
      }
      return fs.readFileSync(filePath, "utf8");
    }
  } catch (err) {
    logger.warn(`Failed to load MSAL cache for ${oid}: ${err.message}`);
  }
  return null;
}

function saveMsalCache(oid, cacheData) {
  if (!oid || !cacheData) return;
  try {
    // Strip large short-lived token blobs. MSAL can silently re-acquire
    // access tokens using the refresh token, and the ID token is already
    // decoded into session user.
    const parsed = JSON.parse(cacheData);
    delete parsed.AccessToken;
    delete parsed.IdToken;
    fs.writeFileSync(getMsalCachePath(oid), JSON.stringify(parsed), {
      mode: 0o600,
    });
  } catch (err) {
    logger.warn(`Failed to save MSAL cache for ${oid}: ${err.message}`);
  }
}

function deleteMsalCache(oid) {
  if (!oid) return;
  try {
    const filePath = getMsalCachePath(oid);
    if (fs.existsSync(filePath)) {
      fs.unlinkSync(filePath);
    }
  } catch (err) {
    logger.warn(`Failed to delete MSAL cache for ${oid}: ${err.message}`);
  }
}

// ---------------------------------------------------------------------------
// MSAL helpers
// ---------------------------------------------------------------------------

function buildMsalApp(cachePlugin) {
  const msalConfig = {
    auth: {
      clientId: config.CLIENT_ID,
      authority: config.AUTHORITY,
      clientSecret: config.CLIENT_SECRET,
    },
  };
  if (cachePlugin) {
    msalConfig.cache = { cachePlugin };
  }
  return new msal.ConfidentialClientApplication(msalConfig);
}

/**
 * Create a cache plugin for MSAL that reads/writes to the filesystem.
 */
function createCachePlugin(oid) {
  if (!oid) return null;

  const beforeCacheAccess = async (cacheContext) => {
    const data = loadMsalCache(oid);
    if (data) {
      cacheContext.tokenCache.deserialize(data);
    }
  };

  const afterCacheAccess = async (cacheContext) => {
    if (cacheContext.cacheHasChanged) {
      saveMsalCache(oid, cacheContext.tokenCache.serialize());
    }
  };

  return { beforeCacheAccess, afterCacheAccess };
}

const SESSION_EXPIRED = "Your session has expired. Please sign in again.";

/**
 * Get a Graph token for the signed-in user. Returns null when the user has to sign in
 * again; throws on temporary problems such as a network failure.
 */
async function getTokenFromCache(req) {
  const oid = req.session.user && req.session.user.oid;
  if (!oid) return null;

  const cachePlugin = createCachePlugin(oid);
  const cca = buildMsalApp(cachePlugin);

  const accounts = await cca.getTokenCache().getAllAccounts();
  if (accounts.length > 0) {
    try {
      const result = await cca.acquireTokenSilent({
        scopes: config.SCOPES,
        account: accounts[0],
      });
      return result;
    } catch (err) {
      logger.warn(`Token refresh failed: ${err.message}`);
      if (err instanceof msal.InteractionRequiredAuthError || err.errorCode === "invalid_grant") {
        return null;
      }
      throw err;
    }
  }
  return null;
}

// ---------------------------------------------------------------------------
// Access-control helpers
// ---------------------------------------------------------------------------

async function checkGroupMembership(accessToken) {
  const groupId = config.ACCESS_GROUP_ID;
  if (!groupId) return true; // no restriction configured

  logger.info(`Checking group membership against ACCESS_GROUP_ID: ${groupId}`);

  // Graph API check – throws on network/API error so callers can surface a
  // meaningful message instead of silently treating failures as "not a member".
  try {
    const resp = await axios.post(
      `${config.GRAPH_API_BASE}/me/checkMemberObjects`,
      { ids: [groupId] },
      {
        headers: { Authorization: `Bearer ${accessToken}` },
        timeout: 10000,
      }
    );
    if (resp.status === 200) {
      const isMember = (resp.data.value || []).includes(groupId);
      logger.info(`Group membership result: ${isMember ? "member – access granted" : "not a member – access denied"}`);
      return isMember;
    }
    throw new Error(`Unexpected HTTP status ${resp.status} from checkMemberObjects`);
  } catch (err) {
    logger.warn(`Group membership check failed: ${err.message}`);
    throw err;
  }
}

// ---------------------------------------------------------------------------
// Auth middleware
// ---------------------------------------------------------------------------

function loginRequired(req, res, next) {
  if (!req.session.user) {
    // API callers need a status they can act on, not an HTML login page.
    if (/^\/api(\/|$)/i.test(req.path)) {
      return res.status(401).json({ error: SESSION_EXPIRED });
    }
    // Only preserve same-origin relative paths as the post-login destination.
    // Reject absolute URLs and protocol-relative URLs (//) to prevent open
    // redirect abuse after a successful OAuth callback.
    const url = req.originalUrl;
    req.session.next = url.startsWith("/") && !url.startsWith("//") ? url : "/";
    return res.redirect("/login");
  }
  next();
}

// How long a successful access check stays valid. Someone who is removed from the access
// group or disabled in Entra ID loses access after this time at the latest.
const ACCESS_RECHECK_MS = 5 * 60 * 1000;

/** oid → time of the last successful access check. */
const accessVerifiedAt = new Map();

/** Sign the user out here, so that the next page load leads to the login page. */
function endSession(req) {
  const { oid } = req.session.user;
  accessVerifiedAt.delete(oid);
  deleteMsalCache(oid);
  return new Promise((resolve) => req.session.destroy(resolve));
}

/** Get a Graph token, or send the error response and return null. */
async function requireToken(req, res) {
  let tokenResult;
  try {
    tokenResult = await getTokenFromCache(req);
  } catch {
    res.status(503).json({ error: "Could not verify your access. Please try again later." });
    return null;
  }
  if (!tokenResult) {
    await endSession(req);
    res.status(401).json({ error: SESSION_EXPIRED });
  }
  return tokenResult;
}

/**
 * Confirm that a signed-in user may still use the app. The permission report runs with
 * the app's own certificate, so without this check a session would keep working after the
 * user's access was withdrawn. Use after loginRequired.
 */
async function accessRequired(req, res, next) {
  const { oid } = req.session.user;
  if (Date.now() - (accessVerifiedAt.get(oid) ?? -Infinity) < ACCESS_RECHECK_MS) {
    return next();
  }

  // Refreshing the token fails for disabled accounts and revoked sessions.
  const tokenResult = await requireToken(req, res);
  if (!tokenResult) return;

  let isMember;
  try {
    isMember = await checkGroupMembership(tokenResult.accessToken);
  } catch {
    return res
      .status(503)
      .json({ error: "Could not verify group membership. Please try again later." });
  }
  if (!isMember) {
    await endSession(req);
    return res
      .status(403)
      .json({ error: "Access denied. Your account is not in the required group." });
  }

  accessVerifiedAt.set(oid, Date.now());
  req.tokenResult = tokenResult;
  next();
}

// ---------------------------------------------------------------------------
// Redirect safety helper
// ---------------------------------------------------------------------------

/**
 * Validate a post-login redirect URL.
 *
 * Only same-origin relative paths are permitted. The URL is resolved the way a browser
 * does it, because browsers also treat "/\host" and "/<tab>/host" as absolute URLs.
 * Everything else – absolute URLs, protocol-relative URLs, or empty strings –
 * falls back to '/' to prevent open redirect attacks (CWE-601).
 *
 * @param {string|undefined} url  The candidate redirect URL.
 * @returns {string}              A safe, same-origin relative path.
 */
function safeRedirectUrl(url) {
  const base = "http://app.invalid";
  if (typeof url === "string" && url.startsWith("/") && URL.canParse(url, base)) {
    const parsed = new URL(url, base);
    // Normalising can itself produce a leading "//" (e.g. from "/.//host").
    if (parsed.origin === base && !parsed.pathname.startsWith("//")) {
      return parsed.pathname + parsed.search + parsed.hash;
    }
  }
  return "/";
}

// ---------------------------------------------------------------------------
// Auth URL helper
// ---------------------------------------------------------------------------

/**
 * Generate a fresh Microsoft login URL and store the CSRF state token in the
 * session.  Returns null when MSAL cannot be reached (misconfiguration).
 */
async function buildAuthUrl(req) {
  try {
    const state = crypto.randomUUID();
    req.session.state = state;
    const cca = buildMsalApp();
    return await cca.getAuthCodeUrl({
      scopes: config.SCOPES,
      redirectUri: config.REDIRECT_URI,
      state,
    });
  } catch (err) {
    logger.error(`Failed to build auth URL: ${err.message}`);
    return null;
  }
}

// ---------------------------------------------------------------------------
// HTTP request logging
// ---------------------------------------------------------------------------

app.use((req, res, next) => {
  const start = Date.now();
  res.on("finish", () => {
    const ms = Date.now() - start;
    const user =
      req.session && req.session.user
        ? req.session.user.preferred_username || req.session.user.oid
        : "anonymous";
    logger.info(`${req.method} ${req.path} ${res.statusCode} ${ms}ms user=${user}`);
  });
  next();
});

// ---------------------------------------------------------------------------
// Warn at startup if REDIRECT_URI is misconfigured
// ---------------------------------------------------------------------------
try {
  const redirectPath = new URL(config.REDIRECT_URI).pathname.replace(/\/+$/, "");
  if (!redirectPath.endsWith("/callback")) {
    logger.warn(
      `REDIRECT_URI (${config.REDIRECT_URI}) does not end with /callback. ` +
        "Authentication will fail. Set REDIRECT_URI to " +
        "https://<your-app>.azurewebsites.net/callback"
    );
  }
} catch {
  logger.warn(`REDIRECT_URI is not a valid URL: ${config.REDIRECT_URI}`);
}

// ---------------------------------------------------------------------------
// Routes – authentication
// ---------------------------------------------------------------------------

app.get("/", (req, res) => {
  if (!req.session.user) {
    return res.redirect("/login");
  }
  res.render("dashboard", { title: "EXO Tools – Mailbox Permission Search", user: req.session.user });
});

app.get("/login", authLimiter, async (req, res) => {
  if (req.session.user) {
    return res.redirect("/");
  }

  logger.info("Login page requested – generating auth URL");
  if (config.SESSION_COOKIE_SECURE && !req.secure) {
    logger.warn(
      "Sign-in will fail: the session cookie is HTTPS-only, but this request does not look like " +
        "HTTPS. The reverse proxy must send 'X-Forwarded-Proto: https' and TRUST_PROXY_HOPS must " +
        "match the number of proxies."
    );
  }

  let error = null;
  const authUrl = await buildAuthUrl(req);
  if (!authUrl) {
    error =
      "Could not reach the Microsoft login service. Please check the application configuration.";
  }

  res.render("login", { title: "EXO Tools – Sign In", authUrl, error });
});

app.get("/callback", authLimiter, async (req, res) => {
  logger.info("Auth callback received");

  // CSRF guard. The state is single-use, and a missing state never matches: without a
  // session both values would be undefined.
  const expectedState = req.session.state;
  delete req.session.state;
  if (typeof expectedState !== "string" || req.query.state !== expectedState) {
    logger.warn("State mismatch in auth callback – possible CSRF or expired session");
    const authUrl = await buildAuthUrl(req);
    return res
      .status(400)
      .render("login", {
        title: "EXO Tools – Sign In",
        authUrl,
        error: "Session expired or state mismatch. Please sign in again.",
      });
  }

  if (req.query.error) {
    const desc = req.query.error_description || "Unknown error";
    // JSON.stringify keeps line breaks in these values from forging log entries.
    logger.warn(`Azure AD returned an error: ${JSON.stringify([req.query.error, desc])}`);
    const authUrl = await buildAuthUrl(req);
    return res
      .status(400)
      .render("login", {
        title: "EXO Tools – Sign In",
        authUrl,
        error: `Authentication failed: ${desc}`,
      });
  }

  // Exchange the auth code for tokens
  let result;
  const cca = buildMsalApp();
  try {
    result = await cca.acquireTokenByCode({
      code: req.query.code,
      scopes: config.SCOPES,
      redirectUri: config.REDIRECT_URI,
    });
    logger.info("Token acquired successfully");
  } catch (err) {
    logger.error(`Token acquisition failed: ${err.message}`);
    const authUrl = await buildAuthUrl(req);
    return res
      .status(400)
      .render("login", {
        title: "EXO Tools – Sign In",
        authUrl,
        error: `Could not acquire token: ${err.message}`,
      });
  }

  // Group membership check (separate try/catch to distinguish API errors from
  // a definitive "not a member" result)
  if (config.ACCESS_GROUP_ID) {
    try {
      const isMember = await checkGroupMembership(result.accessToken);
      if (!isMember) {
        const authUrl = await buildAuthUrl(req);
        return res
          .status(403)
          .render("login", {
            title: "EXO Tools – Sign In",
            authUrl,
            error: "Access denied. Your account is not in the required group.",
          });
      }
    } catch (err) {
      logger.error(`Group membership check error: ${err.message}`);
      const authUrl = await buildAuthUrl(req);
      return res
        .status(503)
        .render("login", {
          title: "EXO Tools – Sign In",
          authUrl,
          error:
            "Could not verify group membership. Please try again later.",
        });
    }
  }

  // Extract identity claims from the account object
  const account = result.account;
  if (!account || !account.localAccountId) {
    logger.error(
      "Azure AD token is missing the account identifier – cannot establish session"
    );
    const authUrl = await buildAuthUrl(req);
    return res.status(400).render("login", {
      title: "EXO Tools – Sign In",
      authUrl,
      error:
        "Authentication failed: the identity token is missing required claims.",
    });
  }

  const userOid = account.localAccountId;
  logger.info(`User authenticated: ${account.username || userOid}`);

  // Use safeRedirectUrl to prevent open redirect attacks (CWE-601).
  const nextUrl = safeRedirectUrl(req.session.next);

  // Issue a new session ID at login so that an ID planted beforehand is worthless
  // (session fixation).
  await new Promise((resolve, reject) => {
    req.session.regenerate((err) => (err ? reject(err) : resolve()));
  });

  req.session.user = {
    name: account.name || "",
    preferred_username: account.username || "",
    oid: userOid,
    tid: account.tenantId || "",
    groups: [],
  };

  // Persist the MSAL token cache to the filesystem (not the session).
  saveMsalCache(userOid, cca.getTokenCache().serialize());
  accessVerifiedAt.set(userOid, Date.now());

  // Store the session before redirecting. Otherwise the browser can follow the redirect
  // before the file is written, and ends up on the login page again.
  await new Promise((resolve, reject) => {
    req.session.save((err) => (err ? reject(err) : resolve()));
  });

  logger.info(`Redirecting authenticated user to: ${nextUrl}`);
  res.redirect(nextUrl);
});

app.get("/logout", (req, res) => {
  // Remove the user's MSAL token cache from the filesystem store
  const oid = req.session.user && req.session.user.oid;
  if (oid) {
    deleteMsalCache(oid);
    accessVerifiedAt.delete(oid);
  }

  req.session.destroy(() => {
    const postLogout = `${req.protocol}://${req.get("host")}/`;
    res.redirect(
      `${config.AUTHORITY}/oauth2/v2.0/logout?post_logout_redirect_uri=${encodeURIComponent(postLogout)}`
    );
  });
});

// ---------------------------------------------------------------------------
// Routes – API
// ---------------------------------------------------------------------------

app.get("/api/search-users", loginRequired, accessRequired, async (req, res) => {
  // Quotes and backslashes would end the quoted term and change the search expression.
  const query = (typeof req.query.q === "string" ? req.query.q : "")
    .replace(/["\\]/g, " ")
    .trim();
  if (query.length < 2) {
    return res.json({ users: [] });
  }

  const tokenResult = req.tokenResult || (await requireToken(req, res));
  if (!tokenResult) return;

  try {
    const resp = await axios.get(`${config.GRAPH_API_BASE}/users`, {
      headers: {
        Authorization: `Bearer ${tokenResult.accessToken}`,
        ConsistencyLevel: "eventual",
      },
      params: {
        $search: `"displayName:${query}" OR "userPrincipalName:${query}"`,
        $select:
          "id,displayName,userPrincipalName,mail,jobTitle,department",
        $top: "15",
        $count: "true",
      },
      timeout: 10000,
    });

    const users = (resp.data.value || [])
      .filter((u) => u.userPrincipalName)
      .map((u) => ({
        id: u.id,
        displayName: u.displayName || "",
        userPrincipalName: u.userPrincipalName || "",
        mail: u.mail || u.userPrincipalName || "",
        jobTitle: u.jobTitle || "",
        department: u.department || "",
      }));

    return res.json({ users });
  } catch (err) {
    if (err.code === "ECONNABORTED") {
      return res.status(504).json({ error: "Search timed out", users: [] });
    }
    if (err.response) {
      logger.error(
        `Graph API ${err.response.status}: ${JSON.stringify(err.response.data).substring(0, 200)}`
      );
      return res
        .status(err.response.status)
        .json({ error: "Failed to search users", users: [] });
    }
    logger.error(`User search error: ${err.message}`);
    return res.status(500).json({ error: "Internal server error", users: [] });
  }
});

// POST – start a permission-check job (returns immediately with a jobId).
app.post("/api/get-permissions", permissionsLimiter, loginRequired, accessRequired, (req, res) => {
  const rawUpn = req.body && req.body.userPrincipalName;
  const upn = typeof rawUpn === "string" ? rawUpn.trim() : "";

  // Input validation – strict UPN format to prevent injection. Entra ID allows
  // ' . - _ ! # ^ ~ in user names (guests contain #EXT#). The first character must not
  // be "-", which PowerShell could take for a parameter name.
  const upnRegex = /^[a-zA-Z0-9._%+'!#^~][a-zA-Z0-9._%+'!#^~\-]*@[a-zA-Z0-9.\-]+\.[a-zA-Z0-9\-]{2,}$/;
  if (!upn || !upnRegex.test(upn)) {
    return res
      .status(400)
      .json({ error: "A valid userPrincipalName is required." });
  }

  // Check EXO configuration
  const cfgErrors = [];
  if (!config.EXO_APP_ID) cfgErrors.push("EXO_APP_ID is not set.");
  if (!config.EXO_ORGANIZATION) cfgErrors.push("EXO_ORGANIZATION is not set.");
  if (!fs.existsSync(config.EXO_CERT_PATH)) {
    cfgErrors.push(`EXO certificate not found at: ${config.EXO_CERT_PATH}`);
  }
  if (cfgErrors.length) {
    return res.status(503).json({
      error: "Exchange Online is not configured: " + cfgErrors.join(" "),
    });
  }

  const scriptPath = path.join(__dirname, "scripts", "Get-MailboxPermissions.ps1");
  if (!fs.existsSync(scriptPath)) {
    return res
      .status(500)
      .json({ error: "PowerShell script not found on server." });
  }

  const args = [
    "-NonInteractive",
    "-NoProfile",
    "-ExecutionPolicy",
    "Bypass",
    "-File",
    scriptPath,
    "-UserPrincipalName",
    upn,
    "-AppId",
    config.EXO_APP_ID,
    "-CertificatePath",
    config.EXO_CERT_PATH,
    "-Organization",
    config.EXO_ORGANIZATION,
  ];

  // Reuse the user's running check for the same mailbox user (e.g. after a page reload)
  // and limit how many PowerShell processes can run at once.
  const oid = req.session.user.oid;
  const running = [...jobs].filter(([, job]) => job.status === "pending");
  const ownRunning = running.filter(([, job]) => job.oid === oid);
  const same = ownRunning.find(([, job]) => job.upn.toLowerCase() === upn.toLowerCase());
  if (same) {
    return res.status(202).json({ jobId: same[0] });
  }
  if (ownRunning.length >= config.MAX_JOBS_PER_USER || running.length >= config.MAX_CONCURRENT_JOBS) {
    return res.status(429).json({
      error: "Too many permission checks are already running. Please wait for one to finish.",
    });
  }

  // Create the job record and return its ID immediately so the HTTP connection
  // is not held open while PowerShell runs (avoids 504 Gateway Timeout).
  const jobId = crypto.randomUUID();
  logger.info(`Starting permission check for: ${upn} (jobId=${jobId})`);

  const child = execFile(
    config.PWSH_PATH,
    args,
    {
      timeout: config.PS_TIMEOUT * 1000,
      maxBuffer: 50 * 1024 * 1024,
      // The PFX password travels in the environment, not on the command line, which any
      // process on the host can read.
      env: powershellEnv(),
    },
    (err, stdout, stderr) => {
      const job = jobs.get(jobId);
      if (!job || job.status !== "pending") return; // cleaned up or cancelled

      if (err) {
        if (err.killed || err.signal === "SIGTERM") {
          job.status = "error";
          job.error =
            "The permission check timed out. " +
            "This usually happens on very large tenants. " +
            "Consider increasing PS_TIMEOUT.";
          return;
        }
        if (err.code === "ENOENT") {
          job.status = "error";
          job.error =
            `PowerShell not found at '${config.PWSH_PATH}'. ` +
            "Please install PowerShell 7.6 or later and set the PWSH_PATH environment variable.";
          return;
        }

        const errMsg = (stderr || "").trim() || "PowerShell exited with a non-zero status.";
        logger.error(`PowerShell stderr: ${errMsg.substring(0, 500)}`);
        job.status = "error";
        job.error = `Permission check failed: ${errMsg.substring(0, 300)}`;
        return;
      }

      const parsed = parsePsJson(stdout);
      if (!parsed) {
        // Never present unreadable output as "no permissions found".
        logger.error(`Unreadable PowerShell output (jobId=${jobId}): ${JSON.stringify((stdout || "").slice(-300))}`);
        job.status = "error";
        job.error = "The permission check returned a result that could not be read. Please try again.";
        return;
      }
      const { permissions, warnings } = parsed;
      if (warnings.length) {
        logger.warn(`Permission check incomplete (jobId=${jobId}): ${JSON.stringify(warnings)}`);
      }
      logger.info(
        `Permission check complete. Found ${permissions.length} permissions. (jobId=${jobId})`
      );
      job.status = "done";
      job.result = { permissions, warnings, user: upn, count: permissions.length };
    }
  );
  // Registered only now: some spawn errors are thrown above, and a job without a process
  // would stay "pending" and occupy a slot forever. The callbacks always run later.
  jobs.set(jobId, {
    status: "pending", upn, oid, startedAt: Date.now(), result: null, error: null, child,
  });

  // Handle spawn errors (e.g. ENOENT if pwsh not found before the process starts)
  child.on("error", (err) => {
    const job = jobs.get(jobId);
    if (!job) return;
    if (err.code === "ENOENT") {
      job.status = "error";
      job.error =
        `PowerShell not found at '${config.PWSH_PATH}'. ` +
        "Please install PowerShell 7.6 or later and set the PWSH_PATH environment variable.";
      return;
    }
    logger.error(`Unexpected error during permission check: ${err.message}`);
    job.status = "error";
    job.error = `Internal server error: ${err.message}`;
  });

  // Return 202 Accepted with the job ID – the client will poll for results.
  return res.status(202).json({ jobId });
});

/** Load the job from the URL into req.job, if it exists and belongs to the user. */
function ownJob(req, res, next) {
  const job = jobs.get(req.params.jobId);
  if (!job) {
    return res.status(404).json({ error: "Job not found or expired." });
  }
  // Prevent one user from polling or cancelling another user's job.
  if (job.oid !== req.session.user.oid) {
    return res.status(403).json({ error: "Access denied." });
  }
  req.job = job;
  next();
}

// DELETE – cancel a running job, so that a check nobody waits for frees its slot.
app.delete("/api/get-permissions/:jobId", loginRequired, ownJob, (req, res) => {
  const { job } = req;
  if (job.status === "pending") {
    job.status = "error";
    job.error = "The permission check was cancelled.";
    job.child.kill();
    logger.info(`Permission check cancelled (jobId=${req.params.jobId})`);
  }
  res.status(204).end();
});

// GET – poll the status of an existing permission-check job.
app.get("/api/get-permissions/:jobId", (req, res, next) => {
  const { jobId } = req.params;

  // Validate jobId is a well-formed UUID to guard against path traversal etc.
  if (!/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(jobId)) {
    return res.status(400).json({ error: "Invalid job ID." });
  }

  next();
}, loginRequired, accessRequired, ownJob, (req, res) => {
  const { job } = req;

  if (job.status === "pending") {
    return res.json({ status: "pending" });
  }
  if (job.status === "error") {
    return res.status(500).json({ status: "error", error: job.error });
  }
  // done
  return res.json({ status: "done", ...job.result });
});

/**
 * Read the result of Get-MailboxPermissions.ps1: the last non-empty stdout line, a JSON
 * object { permissions: [...], warnings: [...] }. Earlier lines are progress messages.
 * Returns null when that line is missing or malformed, which is a failed check and must
 * not be confused with an empty result.
 */
function parsePsJson(output) {
  const lastLine = (output || "").trimEnd().split("\n").pop();
  try {
    const { permissions, warnings } = JSON.parse(lastLine);
    if (Array.isArray(permissions) && Array.isArray(warnings)) {
      return { permissions, warnings };
    }
  } catch {
    // Not JSON (or JSON null) – handled below.
  }
  return null;
}

// ---------------------------------------------------------------------------
// Health check
// ---------------------------------------------------------------------------

app.get("/health", (_req, res) => {
  const buildMetadata = getBuildMetadata();
  res.json({
    status: "ok",
    version: "1.0.0",
    commit: buildMetadata.commit,
    buildTime: buildMetadata.buildTime,
  });
});

// ---------------------------------------------------------------------------
// Error handler – never send stack traces, whatever NODE_ENV is set to
// ---------------------------------------------------------------------------

app.use((err, req, res, next) => {
  const status = err.status >= 400 && err.status < 500 ? err.status : 500;
  if (status === 500) logger.error(`Unhandled error: ${err.stack || err}`);
  if (res.headersSent) return next(err);
  res.status(status).json({ error: status === 500 ? "Internal server error" : "Bad request" });
});

// ---------------------------------------------------------------------------
// Main
// ---------------------------------------------------------------------------

const port = parseInt(process.env.PORT || "5000", 10);

function startServer() {
  return app.listen(port, "0.0.0.0", () => {
    // Startup configuration summary – visible in Azure App Service Log Stream
    // Sensitive values are masked to show only the first 8 characters.
    const mask = (v) => (v && v.length > 0 ? `${v.substring(0, 8)}…` : "NOT SET");
    logger.info("=".repeat(60));
    logger.info(`EXO Tools listening on http://0.0.0.0:${port}`);
    logger.info(`NODE_ENV          : ${process.env.NODE_ENV || "not set (defaults to production)"}`);
    logger.info(`Session directory : ${sessionDir}`);
    logger.info("-".repeat(60));
    logger.info("Azure AD / Auth");
    logger.info(`  CLIENT_ID       : ${mask(config.CLIENT_ID)}`);
    logger.info(`  TENANT_ID       : ${mask(config.TENANT_ID)}`);
    logger.info(`  CLIENT_SECRET   : ${config.CLIENT_SECRET ? "set" : "NOT SET"}`);
    logger.info(`  REDIRECT_URI    : ${config.REDIRECT_URI}`);
    logger.info(`  ACCESS_GROUP_ID : ${config.ACCESS_GROUP_ID || "not set (all authenticated users allowed)"}`);
    logger.info("-".repeat(60));
    logger.info("Exchange Online");
    logger.info(`  EXO_APP_ID      : ${mask(config.EXO_APP_ID)}`);
    logger.info(`  EXO_ORGANIZATION: ${config.EXO_ORGANIZATION || "NOT SET"}`);
    logger.info(`  EXO_CERT_PATH   : ${config.EXO_CERT_PATH || "NOT SET"} (exists: ${config.EXO_CERT_PATH ? fs.existsSync(config.EXO_CERT_PATH) : false})`);
    logger.info(`  EXO_CERT_PW     : ${config.EXO_CERT_PASSWORD ? "set" : "not set"}`);
    logger.info(`  PWSH_PATH       : ${config.PWSH_PATH}`);
    logger.info("=".repeat(60));
  });
}

/**
 * Stop cleanly on SIGTERM (Docker, Nomad, App Service). In a container Node runs as PID 1,
 * where the signal does nothing without a handler, so every stop would wait for the kill
 * timeout. Running checks are stopped too: their results exist only in this process.
 */
function stopOnSignal(server) {
  for (const signal of ["SIGTERM", "SIGINT"]) {
    process.once(signal, () => {
      logger.info(`${signal} received, shutting down`);
      for (const job of jobs.values()) {
        if (job.status === "pending") job.child.kill();
      }
      server.close(() => process.exit(0));
      setTimeout(() => process.exit(0), 5000).unref(); // connections that stay open
    });
  }
}

if (require.main === module) {
  stopOnSignal(startServer());
}

module.exports = app;
module.exports.parsePsJson = parsePsJson;
module.exports.safeRedirectUrl = safeRedirectUrl;
module.exports.startServer = startServer;
