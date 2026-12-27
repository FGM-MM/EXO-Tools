"use strict";
/**
 * Server behaviour with stubbed MSAL, Microsoft Graph and PowerShell: sign-in, access
 * control, user search and permission-check jobs. No live Microsoft service is called.
 */
const fs = require("node:fs");
const http = require("node:http");
const os = require("node:os");
const path = require("node:path");
const test = require("node:test");
const assert = require("node:assert/strict");
const { once } = require("node:events");
const { spawn, spawnSync } = require("node:child_process");

// app.js and config.js read the environment when they are loaded, so set it first.
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "exo-test-"));
const certPath = path.join(tmp, "exo.pfx");
fs.writeFileSync(certPath, "x");

// An existing directory with loose permissions, as an earlier version would have left it.
fs.mkdirSync(path.join(tmp, "sessions"), { mode: 0o755 });

// Stand-in for pwsh: records how it was called and prints what the test asks for.
const fakePwsh = path.join(tmp, "fake-pwsh");
fs.writeFileSync(
  fakePwsh,
  `#!${process.execPath}
const fs = require("fs");
const { FAKE_CALL, FAKE_OUT, FAKE_ERR, FAKE_CODE, FAKE_WAIT } = process.env;
fs.writeFileSync(FAKE_CALL, JSON.stringify({ pid: process.pid, args: process.argv.slice(2), env: process.env }));
const finish = () => {
  process.stdout.write(FAKE_OUT || "");
  process.stderr.write(FAKE_ERR || "");
  process.exitCode = Number(FAKE_CODE || 0);
};
if (!FAKE_WAIT) finish();
else {
  const timer = setInterval(() => {
    if (fs.existsSync(FAKE_WAIT)) { clearInterval(timer); finish(); }
  }, 20);
}
`,
  { mode: 0o755 }
);

Object.assign(process.env, {
  NODE_ENV: "development", // the mode in which Express would reveal stack traces
  SESSION_FILE_DIR: path.join(tmp, "sessions"),
  SECRET_KEY: "test-secret-key",
  CLIENT_ID: "client-id",
  CLIENT_SECRET: "test-client-secret",
  TENANT_ID: "tenant-id",
  REDIRECT_URI: "http://localhost/callback",
  SESSION_COOKIE_SECURE: "",
  TRUST_PROXY_HOPS: "1", // lets every test use its own client IP
  ACCESS_GROUP_ID: "access-group",
  EXO_APP_ID: "exo-app",
  EXO_CERT_PATH: certPath,
  EXO_CERT_PASSWORD: "pfx-password",
  EXO_ORGANIZATION: "contoso.onmicrosoft.com",
  PWSH_PATH: fakePwsh,
  PS_TIMEOUT: "20", // ends stand-ins that a failed test left waiting
  MAX_CONCURRENT_JOBS: "3",
  MAX_JOBS_PER_USER: "2",
  FAKE_CALL: path.join(tmp, "call.json"),
});

const msal = require("@azure/msal-node");
const axios = require("axios");
const request = require("supertest");

/** What the stubbed Microsoft services answer. Reset before every test. */
const cloud = {};
function resetCloud() {
  Object.assign(cloud, {
    oid: "user-a",
    account: true,
    redeemError: null,
    refreshError: null,
    member: true,
    groupError: null,
    searchResult: [],
    redeemed: [],
    groupChecks: 0,
    lastSearch: null,
  });
}

msal.ConfidentialClientApplication = class {
  async getAuthCodeUrl({ state }) {
    return `https://login.example/authorize?state=${state}`;
  }
  async acquireTokenByCode({ code }) {
    cloud.redeemed.push(code);
    if (cloud.redeemError) throw new Error(cloud.redeemError);
    return {
      accessToken: "access-token",
      account: cloud.account
        ? { localAccountId: cloud.oid, username: `${cloud.oid}@contoso.com`, name: cloud.oid, tenantId: "t" }
        : null,
    };
  }
  async acquireTokenSilent() {
    if (cloud.refreshError) throw cloud.refreshError;
    return { accessToken: "refreshed-token" };
  }
  getTokenCache() {
    return {
      getAllAccounts: async () => [{ localAccountId: cloud.oid }],
      serialize: () =>
        JSON.stringify({
          RefreshToken: { r: { secret: "refresh-secret" } },
          AccessToken: { a: { secret: "access-secret" } },
          IdToken: { i: { secret: "id-secret" } },
        }),
    };
  }
};
axios.post = async (_url, body) => {
  cloud.groupChecks++;
  if (cloud.groupError) throw new Error(cloud.groupError);
  return { status: 200, data: { value: cloud.member ? body.ids : [] } };
};
axios.get = async (_url, options) => {
  cloud.lastSearch = options;
  if (cloud.searchResult instanceof Error) throw cloud.searchResult;
  return { status: 200, data: { value: cloud.searchResult } };
};

const config = require("../config");
const app = require("../app");

test.beforeEach(() => {
  resetCloud();
  for (const key of ["FAKE_OUT", "FAKE_ERR", "FAKE_CODE", "FAKE_WAIT"]) delete process.env[key];
});
test.after(() => fs.rmSync(tmp, { recursive: true, force: true }));

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

let clients = 0;
/** A new browser with its own cookies and IP address (rate limits are per IP). */
function browser() {
  clients++;
  return request.agent(app).set("X-Forwarded-For", `10.0.${clients >> 8}.${clients & 255}`);
}

async function openLogin(client) {
  const response = await client.get("/login").expect(200);
  return /authorize\?state=([0-9a-f-]+)/.exec(response.text)[1];
}

let users = 0;
/** Sign in as a new user, or as the given one. */
async function signIn(client, oid = `user-${++users}`) {
  cloud.oid = oid;
  const state = await openLogin(client);
  await client.get("/callback").query({ code: "code", state }).expect(302).expect("Location", "/");
  return client;
}

const check = (client, userPrincipalName = "jan@contoso.com") =>
  client.post("/api/get-permissions").send({ userPrincipalName });

async function finished(client, jobId) {
  for (let i = 0; i < 200; i++) {
    const response = await client.get(`/api/get-permissions/${jobId}`);
    if (response.body.status !== "pending") return response;
    await new Promise((resolve) => setTimeout(resolve, 50));
    // Stay below the limit of 60 API requests per minute and IP address.
    if (i > 50) throw new Error("job did not finish");
  }
}

const REVOKED = () => new msal.InteractionRequiredAuthError("invalid_grant", "token revoked");

async function runCheck(client, upn) {
  const started = await check(client, upn).expect(202);
  return finished(client, started.body.jobId);
}

/** Retry `fn` for up to 5 seconds until it returns a truthy value without throwing. */
async function eventually(fn) {
  for (let i = 0; ; i++) {
    try {
      const value = fn();
      if (value) return value;
    } catch (err) {
      if (i >= 100) throw err;
    }
    assert.ok(i < 100, "condition was not met in time");
    await new Promise((resolve) => setTimeout(resolve, 50));
  }
}

const output = (permissions, warnings = []) =>
  `Retrieving all mailboxes...\n${JSON.stringify({ permissions, warnings })}\n`;
const row = (name) => ({ MailboxDisplayName: name, PermissionType: "FullAccess" });

/** Run `fn` as if `ms` milliseconds had passed. */
async function later(ms, fn) {
  const realNow = Date.now;
  Date.now = () => realNow() + ms;
  try {
    return await fn();
  } finally {
    Date.now = realNow;
  }
}

// ---------------------------------------------------------------------------
// Sign-in
// ---------------------------------------------------------------------------

test("sign-in creates a session and shows the dashboard", async () => {
  const client = await signIn(browser());
  const response = await client.get("/").expect(200);
  assert.match(response.text, /Mailbox Permission Search/);
});

test("callback without a session or state is refused (login CSRF)", async () => {
  await browser().get("/callback?code=attacker-code").expect(400);
  assert.deepEqual(cloud.redeemed, []);
});

test("callback with a wrong state is refused", async () => {
  const client = browser();
  await openLogin(client);
  await client.get("/callback?code=code&state=wrong").expect(400);
  assert.deepEqual(cloud.redeemed, []);
  await client.get("/").expect(302);
});

test("a state can be used only once", async () => {
  const client = browser();
  const state = await openLogin(client);
  cloud.redeemError = "first attempt fails";
  await client.get("/callback").query({ code: "1", state }).expect(400);
  cloud.redeemError = null;
  await client.get("/callback").query({ code: "2", state }).expect(400);
  assert.deepEqual(cloud.redeemed, ["1"]);
});

test("the session ID changes at sign-in (session fixation)", async () => {
  const client = browser();
  const login = await client.get("/login");
  const cookieBefore = login.headers["set-cookie"][0].split(";")[0];
  const state = /state=([0-9a-f-]+)/.exec(login.text)[1];
  await client.get("/callback").query({ code: "code", state }).expect(302);
  await request(app).get("/").set("Cookie", cookieBefore).expect(302).expect("Location", "/login");
});

test("the session is stored before the redirect after sign-in is sent", async (t) => {
  // Browsers follow a redirect as soon as the headers arrive, so use a slow store and look
  // at the moment of the headers instead of waiting for the end of the response.
  const client = browser();
  const login = await client.get("/login");
  const cookie = login.headers["set-cookie"][0].split(";")[0];
  const state = /state=([0-9a-f-]+)/.exec(login.text)[1];

  const store = require("session-file-store/lib/session-file-helpers");
  const realSet = store.set;
  let completedWrites = 0;
  t.mock.method(store, "set", (id, session, options, callback) => {
    setTimeout(() => {
      realSet(id, session, options, (...result) => {
        completedWrites++;
        callback?.(...result);
      });
    }, 100);
  });

  const server = app.listen(0);
  t.after(() => server.close());
  await new Promise((resolve, reject) => {
    const { port } = server.address();
    http
      .get({ port, path: `/callback?code=c&state=${state}`, headers: { cookie }, agent: false }, (response) => {
        try {
          assert.equal(response.headers.location, "/");
          assert.ok(completedWrites > 0, "redirect was sent before the session was stored");
          response.resume().on("end", resolve);
        } catch (err) {
          reject(err);
        }
      })
      .on("error", reject);
  });
});

test("HTML in error messages is escaped (reflected XSS)", async () => {
  const html = "<img src=x onerror=alert(1)>";

  // Attacker-supplied description, once without and once with a matching state.
  const noState = await browser().get("/callback").query({ error: "x", error_description: html });
  assert.ok(!noState.text.includes(html));

  const client = browser();
  const state = await openLogin(client);
  const withState = await client.get("/callback").query({ error: "x", error_description: html, state });
  assert.ok(!withState.text.includes(html));
  assert.match(withState.text, /Authentication failed: &lt;img/);

  // Message from a failed token request.
  cloud.redeemError = html;
  const other = browser();
  const response = await other.get("/callback").query({ code: "c", state: await openLogin(other) });
  assert.ok(!response.text.includes(html));
});

test("line breaks in the error description cannot forge log entries", async (t) => {
  const client = browser();
  const state = await openLogin(client);
  const warn = t.mock.method(console, "warn", () => {});
  await client.get("/callback").query({ error: "x", error_description: "a\nFORGED", state });
  assert.ok(warn.mock.callCount() > 0);
  for (const call of warn.mock.calls) assert.doesNotMatch(call.arguments.join(" "), /\n/);
});

test("a failed token request or missing account gives no session", async () => {
  for (const problem of [{ redeemError: "AADSTS70008" }, { account: false }]) {
    resetCloud();
    Object.assign(cloud, problem);
    const client = browser();
    const state = await openLogin(client);
    await client.get("/callback").query({ code: "c", state }).expect(400);
    await client.get("/").expect(302);
  }
});

test("users outside the group are refused, and so is everyone when Graph fails", async () => {
  for (const [problem, status] of [[{ member: false }, 403], [{ groupError: "down" }, 503]]) {
    resetCloud();
    Object.assign(cloud, problem);
    const client = browser();
    const state = await openLogin(client);
    await client.get("/callback").query({ code: "c", state }).expect(status);
    await client.get("/").expect(302);
  }
});

test("security headers forbid framing and inline scripts", async () => {
  const { headers } = await browser().get("/login");
  const csp = headers["content-security-policy"];
  assert.match(csp, /frame-ancestors 'none'/);
  assert.doesNotMatch(/script-src [^;]*/.exec(csp)[0], /unsafe-inline/);
  assert.equal(headers["x-frame-options"], "DENY");
  assert.equal(headers["x-content-type-options"], "nosniff");
  assert.equal(headers["x-powered-by"], undefined);
});

test("every CDN file used by the pages is allowed by the CSP", async () => {
  const client = await signIn(browser());
  for (const response of [await browser().get("/login"), await client.get("/")]) {
    const urls = response.text.match(/https:\/\/cdn\.jsdelivr\.net\/[^"]+/g);
    assert.ok(urls.length >= 3);
    const allowed = response.headers["content-security-policy"].match(/https:\/\/cdn[^\s;]+/g);
    for (const url of urls) assert.ok(allowed.some((prefix) => url.startsWith(prefix)), url);
  }
});

// ---------------------------------------------------------------------------
// Sessions and stored tokens
// ---------------------------------------------------------------------------

test("session directory and token cache are private; logout removes the token", async () => {
  const client = await signIn(browser(), "user-store");
  assert.equal(fs.statSync(config.SESSION_FILE_DIR).mode & 0o777, 0o700);

  const cacheFile = path.join(config.SESSION_FILE_DIR, "msal_tokens", "msal_user-store.json");
  assert.equal(fs.statSync(cacheFile).mode & 0o777, 0o600);
  assert.doesNotMatch(fs.readFileSync(cacheFile, "utf8"), /access-secret|id-secret/);

  await client.get("/logout").expect(302);
  assert.ok(!fs.existsSync(cacheFile));
  await client.get("/").expect(302);
});

test("access is re-checked: a user removed from the group loses it within 5 minutes", async () => {
  const client = await signIn(browser());
  cloud.member = false;
  await later(6 * 60 * 1000, async () => {
    await check(client).expect(403);
    await client.get("/").expect(302).expect("Location", "/login");
  });
});

test("every API route is covered by the access re-check", async () => {
  const requests = [
    (client) => client.get("/api/search-users?q=jan"),
    (client) => check(client),
    (client, jobId) => client.get(`/api/get-permissions/${jobId}`),
  ];
  for (const send of requests) {
    const client = await signIn(browser());
    process.env.FAKE_OUT = output([]);
    const { jobId } = (await check(client).expect(202)).body;
    await finished(client, jobId);
    cloud.member = false;
    await later(6 * 60 * 1000, () => send(client, jobId).expect(403));
    cloud.member = true;
  }
});

test("a revoked token ends the session, so the user really can sign in again", async () => {
  const client = await signIn(browser());
  cloud.refreshError = REVOKED();
  await later(6 * 60 * 1000, () => check(client).expect(401));
  await client.get("/").expect(302).expect("Location", "/login");
  await client.get("/login").expect(200);
});

test("temporary failures of Entra ID or Graph refuse access but keep the session", async () => {
  const client = await signIn(browser());
  await later(6 * 60 * 1000, async () => {
    cloud.refreshError = new Error("network_error");
    await check(client).expect(503);
    cloud.refreshError = null;
    cloud.groupError = "down";
    await check(client).expect(503);
    cloud.groupError = null;
    await client.get("/api/search-users?q=jan").expect(200);
  });
});

test("logout makes other sessions of the same user re-check at once", async () => {
  const [first, second] = [await signIn(browser(), "two-browsers"), await signIn(browser(), "two-browsers")];
  await first.get("/logout").expect(302);
  const before = cloud.groupChecks;
  await second.get("/api/search-users?q=jan").expect(200);
  assert.equal(cloud.groupChecks, before + 1);
});

test("a recent access check is reused", async () => {
  const client = await signIn(browser());
  const before = cloud.groupChecks;
  await client.get("/api/search-users?q=jan").expect(200);
  await client.get("/api/search-users?q=jane").expect(200);
  assert.equal(cloud.groupChecks, before);
});

test("API calls without a session get 401 JSON and do not affect the next sign-in", async () => {
  const client = browser();
  for (const url of ["/api/search-users?q=jan", "/API/search-users?q=jan"]) {
    const response = await client.get(url).expect(401);
    assert.match(response.body.error, /session has expired/);
  }
  await check(client).expect(401);
  await signIn(client); // asserts that it lands on "/"
});

// ---------------------------------------------------------------------------
// User search
// ---------------------------------------------------------------------------

test("search maps the Graph result and skips entries without a UPN", async () => {
  const client = await signIn(browser());
  cloud.searchResult = [{ id: "1", displayName: "Jan", userPrincipalName: "jan@contoso.com" }, { id: "2" }];
  const response = await client.get("/api/search-users?q=jan").expect(200);
  assert.deepEqual(response.body.users, [
    { id: "1", displayName: "Jan", userPrincipalName: "jan@contoso.com", mail: "jan@contoso.com", jobTitle: "", department: "" },
  ]);
  assert.equal(cloud.lastSearch.headers.Authorization, "Bearer refreshed-token");
});

test("search text cannot change the Graph search expression", async () => {
  const client = await signIn(browser());
  await client.get("/api/search-users").query({ q: 'x" OR "mail:ceo\\' }).expect(200);
  assert.equal(cloud.lastSearch.params.$search.match(/"/g).length, 4);
  assert.doesNotMatch(cloud.lastSearch.params.$search, /\\/);
});

test("short or repeated search parameters return nothing and skip Graph", async () => {
  const client = await signIn(browser());
  for (const query of ["q=a", "", "q=jan&q=eva"]) {
    const response = await client.get(`/api/search-users?${query}`).expect(200);
    assert.deepEqual(response.body.users, []);
  }
  assert.equal(cloud.lastSearch, null);
});

test("search reports Graph timeouts and errors", async () => {
  const client = await signIn(browser());
  cloud.searchResult = Object.assign(new Error("timeout"), { code: "ECONNABORTED" });
  await client.get("/api/search-users?q=jan").expect(504);
  cloud.searchResult = Object.assign(new Error("busy"), { response: { status: 429, data: {} } });
  await client.get("/api/search-users?q=jan").expect(429);
});

// ---------------------------------------------------------------------------
// Permission checks
// ---------------------------------------------------------------------------

test("a check returns every row, whatever characters the names contain", async () => {
  const client = await signIn(browser());
  const rows = ["CEO", "Sales [EMEA]", "a {b}", "Reception"].map(row);
  process.env.FAKE_OUT = output(rows);
  const response = await runCheck(client);
  assert.deepEqual(response.body, {
    status: "done", permissions: rows, warnings: [], user: "jan@contoso.com", count: 4,
  });
});

test("warnings of the script reach the browser", async () => {
  const client = await signIn(browser());
  process.env.FAKE_OUT = output([], ["Send As permissions could not be retrieved"]);
  const response = await runCheck(client);
  assert.deepEqual(response.body.warnings, ["Send As permissions could not be retrieved"]);
});

test("unreadable output is an error, not an empty result", async () => {
  const client = await signIn(browser());
  for (const text of ["", "Total: 0\n", '{"permissions":[{"Mailb', "[]\n"]) {
    process.env.FAKE_OUT = text;
    const response = await runCheck(client);
    assert.equal(response.status, 500, JSON.stringify(text));
    assert.match(response.body.error, /could not be read/);
  }
});

test("PowerShell gets the arguments, and secrets stay off the command line", async () => {
  const client = await signIn(browser());
  process.env.FAKE_OUT = output([]);
  await runCheck(client);
  const { args, env } = JSON.parse(fs.readFileSync(process.env.FAKE_CALL, "utf8"));
  assert.equal(args[args.indexOf("-UserPrincipalName") + 1], "jan@contoso.com");
  assert.equal(args[args.indexOf("-CertificatePath") + 1], certPath);
  assert.ok(!args.includes("pfx-password"));
  assert.equal(env.EXO_CERT_PASSWORD, "pfx-password");
  assert.equal(env.CLIENT_SECRET, undefined);
  assert.equal(env.SECRET_KEY, undefined);
});

test("script errors, timeouts and a missing pwsh are reported", async () => {
  const client = await signIn(browser());
  process.env.FAKE_CODE = "1";
  process.env.FAKE_ERR = "Failed to connect to Exchange Online";
  assert.match((await runCheck(client)).body.error, /Failed to connect to Exchange Online/);

  const saved = { ...config };
  try {
    config.PS_TIMEOUT = 0.3;
    process.env.FAKE_WAIT = path.join(tmp, "never");
    assert.match((await runCheck(client)).body.error, /timed out/);
    config.PWSH_PATH = path.join(tmp, "missing");
    assert.match((await runCheck(client)).body.error, /PowerShell not found/);
    config.EXO_CERT_PATH = path.join(tmp, "missing.pfx");
    await check(client).expect(503);
  } finally {
    Object.assign(config, saved);
  }
});

test("valid user names are accepted, including guests and apostrophes", async () => {
  const names = ["miles.o'brien@contoso.com", "guest_x.com#EXT#@contoso.onmicrosoft.com", "_svc-a@contoso.com"];
  for (const name of names) {
    const client = await signIn(browser());
    process.env.FAKE_OUT = output([]);
    assert.equal((await runCheck(client, name)).body.user, name);
  }
});

test("invalid user names are refused before PowerShell starts", async () => {
  fs.rmSync(process.env.FAKE_CALL, { force: true });
  const invalid = ["", "a b@c.com", "-AppId@c.com", "a@b.com;ls", "$(id)@c.com", "a@b", 5, {}, ["a@b.com"], true, null];
  for (const name of invalid) {
    const client = await signIn(browser());
    await check(client, name).expect(400);
  }
  assert.ok(!fs.existsSync(process.env.FAKE_CALL));
});

test("a job can be read only by the user who started it", async () => {
  const owner = await signIn(browser());
  const other = await signIn(browser());
  process.env.FAKE_OUT = output([]);
  const { jobId } = (await check(owner).expect(202)).body;
  await other.get(`/api/get-permissions/${jobId}`).expect(403);
  await owner.get("/api/get-permissions/00000000-0000-4000-8000-000000000000").expect(404);
  await finished(owner, jobId);
});

test("a check that could not be started does not occupy a slot", async () => {
  const client = await signIn(browser());
  config.PWSH_PATH = path.join(certPath, "pwsh"); // below a file: spawn throws ENOTDIR
  try {
    await check(client).expect(500);
  } finally {
    config.PWSH_PATH = fakePwsh;
  }
  process.env.FAKE_OUT = output([]);
  assert.equal((await runCheck(client)).body.status, "done");
});

test("cancelling stops PowerShell and frees the slot; only the owner can do it", async () => {
  const [owner, other] = [await signIn(browser()), await signIn(browser())];
  process.env.FAKE_WAIT = path.join(tmp, "never");
  const cancel = (client, jobId) =>
    client.delete(`/api/get-permissions/${jobId}`).set("Content-Type", "application/json");

  fs.rmSync(process.env.FAKE_CALL, { force: true });
  const { jobId } = (await check(owner, "one@contoso.com").expect(202)).body;
  const pid = await eventually(() => JSON.parse(fs.readFileSync(process.env.FAKE_CALL, "utf8")).pid);
  await cancel(other, jobId).expect(403);
  assert.equal((await owner.get(`/api/get-permissions/${jobId}`)).body.status, "pending");

  await cancel(owner, jobId).expect(204);
  assert.match((await owner.get(`/api/get-permissions/${jobId}`)).body.error, /cancelled/);
  await eventually(() => assert.throws(() => process.kill(pid, 0), { code: "ESRCH" }) ?? true);

  // The user can start two others although the limit is two.
  delete process.env.FAKE_WAIT;
  process.env.FAKE_OUT = output([]);
  const next = [(await check(owner, "two@contoso.com").expect(202)).body.jobId,
    (await check(owner, "one@contoso.com").expect(202)).body.jobId];
  assert.ok(!next.includes(jobId));
  for (const id of next) assert.equal((await finished(owner, id)).body.status, "done");
});

test("running checks are limited per user and in total, and repeats reuse the running one", async (t) => {
  const release = path.join(tmp, "release");
  t.after(() => fs.writeFileSync(release, "")); // also when an assertion fails
  process.env.FAKE_WAIT = release;
  process.env.FAKE_OUT = output([]);
  const [a, b] = [await signIn(browser()), await signIn(browser())];

  const first = (await check(a, "one@contoso.com").expect(202)).body.jobId;
  assert.equal((await check(a, "ONE@contoso.com").expect(202)).body.jobId, first);
  const second = (await check(a, "two@contoso.com").expect(202)).body.jobId;
  await check(a, "three@contoso.com").expect(429); // 2 per user

  const third = (await check(b, "one@contoso.com").expect(202)).body.jobId;
  assert.notEqual(third, first);
  await check(b, "two@contoso.com").expect(429); // 3 in total

  fs.writeFileSync(release, "");
  await Promise.all([finished(a, first), finished(a, second), finished(b, third)]);
  await runCheck(b, "two@contoso.com"); // slots are free again
});

// ---------------------------------------------------------------------------
// Rate limits, CSRF, errors
// ---------------------------------------------------------------------------

test("rate limits apply per client IP and ignore the port", async () => {
  const from = (ip) => request(app).post("/api/get-permissions").set("X-Forwarded-For", ip).send({});
  for (let i = 0; i < 5; i++) await from(`192.0.2.7:${5000 + i}`).expect(401);
  await from("192.0.2.7:9999").expect(429);
  await from("192.0.2.8").expect(401);
});

test("a client cannot fake its IP address to get around the rate limit", async () => {
  // The proxy appends the real address; whatever the client sent stands before it.
  const from = (fake) =>
    request(app).post("/api/get-permissions").set("X-Forwarded-For", `${fake}, 192.0.2.20`).send({});
  for (let i = 0; i < 5; i++) await from(`198.51.100.${i}`).expect(401);
  await from("198.51.100.99").expect(429);
});

test("a check cannot be started with a content type that cross-site forms can send", async () => {
  const client = await signIn(browser());
  const response = await client
    .post("/api/get-permissions")
    .set("Content-Type", "text/plain; application/json")
    .send('{"userPrincipalName":"jan@contoso.com"}');
  assert.ok([400, 415].includes(response.status));
});

test("errors do not reveal stack traces, even in development mode", async () => {
  const response = await browser().post("/api/x").set("Content-Type", "application/json").send("{bad");
  assert.equal(response.status, 400);
  assert.deepEqual(response.body, { error: "Bad request" });
});

test("safeRedirectUrl rejects everything a browser treats as another site", () => {
  for (const url of ["/\\evil.example", "/\t/evil.example", "/\n/evil.example", "/.//evil.example", "/x/..//evil.example", "", undefined, ["/"]]) {
    assert.equal(app.safeRedirectUrl(url), "/", JSON.stringify(url));
  }
  assert.equal(app.safeRedirectUrl("/a/b?c=//d#e"), "/a/b?c=//d#e");
});

// ---------------------------------------------------------------------------
// Configuration
// ---------------------------------------------------------------------------

test("cookie security and proxy trust follow REDIRECT_URI unless set explicitly", () => {
  const load = (env) => {
    const script = "const c = require('./config'); console.log(JSON.stringify([c.SESSION_COOKIE_SECURE, c.TRUST_PROXY_HOPS, c.PS_TIMEOUT]))";
    const result = spawnSync(process.execPath, ["-e", script], {
      cwd: path.join(__dirname, ".."),
      encoding: "utf8",
      env: { PATH: process.env.PATH, SESSION_COOKIE_SECURE: "", TRUST_PROXY_HOPS: "", PS_TIMEOUT: "", ...env },
    });
    return JSON.parse(result.stdout.trim().split("\n").pop());
  };
  const https = { REDIRECT_URI: "https://exo.example/callback" };
  const http = { REDIRECT_URI: "http://localhost:5000/callback" };
  assert.deepEqual(load(https), [true, 1, 600]);
  assert.deepEqual(load({ ...https, NODE_ENV: "development" }), [true, 1, 600]);
  assert.deepEqual(load(http), [false, 0, 600]);
  assert.deepEqual(load({ ...http, SESSION_COOKIE_SECURE: "True", TRUST_PROXY_HOPS: "2", PS_TIMEOUT: "900" }), [true, 2, 900]);
  assert.deepEqual(load({ ...https, SESSION_COOKIE_SECURE: "false", TRUST_PROXY_HOPS: "0", PS_TIMEOUT: "abc" }), [false, 0, 600]);
});

test("the app applies the cookie and proxy settings", () => {
  // Separate processes, because app.js reads the settings when it is loaded.
  const login = (env, headers) => {
    const script = `
      const msal = require("@azure/msal-node");
      msal.ConfidentialClientApplication = class { async getAuthCodeUrl() { return "https://login.example/"; } };
      require("supertest")(require("./app")).get("/login").set(${JSON.stringify(headers)})
        .then((r) => { console.log(JSON.stringify(r.headers["set-cookie"] || [])); process.exit(0); });`;
    const result = spawnSync(process.execPath, ["-e", script], {
      cwd: path.join(__dirname, ".."),
      encoding: "utf8",
      env: { PATH: process.env.PATH, SESSION_FILE_DIR: path.join(tmp, "sessions2"), SESSION_COOKIE_SECURE: "", TRUST_PROXY_HOPS: "", ...env },
    });
    return { cookie: JSON.parse(result.stdout.trim().split("\n").pop()).join(), log: result.stderr };
  };
  const https = { REDIRECT_URI: "https://exo.example/callback" };
  const http = { REDIRECT_URI: "http://localhost:5000/callback" };

  assert.match(login(https, { "X-Forwarded-Proto": "https" }).cookie, /; Secure/);
  assert.match(login(http, {}).cookie, /^connect\.sid=(?!.*Secure)/);

  // A proxy that does not announce HTTPS makes sign-in impossible; the log says why.
  const misconfigured = login(https, {});
  assert.equal(misconfigured.cookie, "");
  assert.match(misconfigured.log, /X-Forwarded-Proto/);
});

test("SIGTERM stops running checks and exits cleanly", async (t) => {
  // app.js as the main program in its own process, with sign-in stubbed by a preloaded file.
  const stub = path.join(tmp, "stub.js");
  fs.writeFileSync(stub, `
    require(${JSON.stringify(require.resolve("@azure/msal-node"))}).ConfidentialClientApplication = class {
      async getAuthCodeUrl({ state }) { return "https://login.example/authorize?state=" + state; }
      async acquireTokenByCode() { return { accessToken: "a", account: { localAccountId: "u", username: "u@contoso.com" } }; }
      getTokenCache() { return { getAllAccounts: async () => [{ localAccountId: "u" }], serialize: () => "{}" }; }
    };`);
  const probe = http.createServer().listen(0, "127.0.0.1");
  await once(probe, "listening");
  const { port } = probe.address();
  await new Promise((resolve) => probe.close(resolve));

  const call = path.join(tmp, "stop-call.json");
  const server = spawn(process.execPath, ["-r", stub, path.join(__dirname, "..", "app.js")], {
    env: {
      ...process.env, PORT: String(port), ACCESS_GROUP_ID: "", FAKE_CALL: call,
      FAKE_WAIT: path.join(tmp, "never"), SESSION_FILE_DIR: path.join(tmp, "sessions3"),
    },
    stdio: ["ignore", "pipe", "pipe"],
  });
  t.after(() => server.kill("SIGKILL"));
  let log = "";
  for (const stream of [server.stdout, server.stderr]) stream.on("data", (data) => (log += data));
  await eventually(() => log.includes("listening on"));

  const client = request.agent(`http://127.0.0.1:${port}`);
  const state = await openLogin(client);
  await client.get("/callback").query({ code: "code", state }).expect(302);
  await check(client).expect(202);
  const pid = await eventually(() => JSON.parse(fs.readFileSync(call, "utf8")).pid);

  const exited = once(server, "exit");
  server.kill("SIGTERM");
  // Exit code 0 means that the handler ran: without it, the signal ends the process.
  assert.deepEqual(await exited, [0, null]);
  await eventually(() => assert.throws(() => process.kill(pid, 0), { code: "ESRCH" }) ?? true);
});
