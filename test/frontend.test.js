"use strict";
/** Browser code (static/js/app.js) on the real dashboard page, in jsdom with a stubbed fetch. */
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const assert = require("node:assert/strict");
const ejs = require("ejs");
const { JSDOM } = require("jsdom");

const root = path.join(__dirname, "..");
const script = fs.readFileSync(path.join(root, "static/js/app.js"), "utf8");

const ALICE = ["1", "Alice", "alice@contoso.com"];
const BOB = ["2", "Bob", "bob@contoso.com"];
const row = (name, extra) => ({
  MailboxDisplayName: name, MailboxUPN: "mailbox@contoso.com", MailboxType: "UserMailbox", PermissionType: "FullAccess", ...extra,
});
const json = (body, status = 200) => ({ ok: status < 400, status, json: async () => body });
const tick = (ms = 20) => new Promise((resolve) => setTimeout(resolve, ms));

/**
 * Load the dashboard. `start` and `poll` answer the two permission-check requests; the
 * URLs of cancel requests are collected in `cancelled`.
 */
async function dashboard({ start = () => json({ jobId: "job" }, 202), poll, search } = {}) {
  const html = await ejs.renderFile(path.join(root, "views/dashboard.ejs"), { title: "t", user: { name: "Admin" } });
  const { window } = new JSDOM(html, {
    runScripts: "outside-only", // the page's own <script> tags are neither loaded nor run
    url: "http://localhost/",
  });
  const cancelled = [];
  const realSetTimeout = window.setTimeout.bind(window);
  window.setTimeout = (fn) => realSetTimeout(fn, 1); // no debounce or polling delay
  window.fetch = async (url, options) => {
    if (url.startsWith("/api/search-users")) return search(url);
    if (options?.method === "DELETE") return cancelled.push(url);
    return options ? start(JSON.parse(options.body)) : poll(url);
  };
  window.eval(`${script}\nwindow.ui = { selectUser, renderDropdown, runPermissionCheck };`);
  window.document.dispatchEvent(new window.Event("DOMContentLoaded"));

  const element = (id) => window.document.getElementById(id);
  return {
    window,
    element,
    cancelled,
    ...window.ui,
    text: (id) => element(id).textContent.trim(),
    visible: (id) => !element(id).classList.contains("d-none"),
  };
}

const done = (permissions, warnings = []) => json({ status: "done", permissions, warnings });

/** Export the shown results; returns the file name and content. */
function exportCsv({ window, element }) {
  const file = {};
  window.Blob = class { constructor(parts) { file.content = parts.join(""); } };
  window.URL.createObjectURL = () => "blob:x";
  window.URL.revokeObjectURL = () => {};
  window.HTMLAnchorElement.prototype.click = function () { file.name = this.download; };
  element("exportBtn").click();
  return file;
}

test("results are shown for the checked user", async () => {
  const page = await dashboard({ poll: () => done([row("CEO"), row("HR", { PermissionType: "SendAs" })]) });
  page.selectUser(...ALICE);
  await page.runPermissionCheck();
  assert.equal(page.text("resultUserName"), "Alice");
  assert.equal(page.text("totalBadge"), "2 permissions");
  assert.equal(page.element("permTableBody").rows.length, 2);
  assert.ok(!page.visible("warningBar"));
});

test("names from Exchange and Graph are never interpreted as HTML", async () => {
  const evil = "<img src=x onerror=alert(1)>\"'";
  const page = await dashboard({
    poll: () => done([{ MailboxDisplayName: evil, MailboxUPN: evil, MailboxType: evil, PermissionType: evil }], [evil]),
  });
  page.renderDropdown([{ id: evil, displayName: evil, userPrincipalName: evil, jobTitle: evil, department: evil }]);
  page.selectUser("1", evil, evil);
  await page.runPermissionCheck();
  assert.equal(page.element("permTableBody").rows.length, 1);
  assert.equal(page.window.document.querySelectorAll("img").length, 0);
});

test("selecting another user discards and cancels the running check", async () => {
  let release;
  const pending = new Promise((resolve) => (release = resolve));
  const page = await dashboard({ poll: async () => { await pending; return done([row("CEO")]); } });
  page.selectUser(...ALICE);
  const check = page.runPermissionCheck();
  await tick();
  page.selectUser(...BOB);
  release();
  await check;
  assert.ok(!page.visible("resultsCard"));
  assert.ok(!page.visible("errorAlert"));
  assert.deepEqual(page.cancelled, ["/api/get-permissions/job"]);
});

test("a check is also cancelled when the user changes before it has started", async () => {
  let release;
  const pending = new Promise((resolve) => (release = resolve));
  const page = await dashboard({ start: async () => { await pending; return json({ jobId: "job" }, 202); } });
  page.selectUser(...ALICE);
  const check = page.runPermissionCheck();
  page.selectUser(...BOB);
  release();
  await check;
  assert.deepEqual(page.cancelled, ["/api/get-permissions/job"]);
});

test("checking the same user again, or after a finished check, cancels nothing", async () => {
  const page = await dashboard({ poll: () => done([row("CEO")]) });
  page.selectUser(...ALICE);
  await Promise.all([page.runPermissionCheck(), page.runPermissionCheck()]);
  assert.ok(page.visible("resultsCard"));
  page.selectUser(...BOB);
  assert.deepEqual(page.cancelled, []);
});

test("a late result cannot replace that of a newer check", async () => {
  let releaseAlice;
  const alicePending = new Promise((resolve) => (releaseAlice = resolve));
  const page = await dashboard({
    start: ({ userPrincipalName }) => json({ jobId: userPrincipalName }, 202),
    poll: async (url) => {
      if (!url.includes("alice")) return done([row("Bob's mailbox")]);
      await alicePending;
      return done([row("Alice's mailbox")]);
    },
  });
  page.selectUser(...ALICE);
  const aliceCheck = page.runPermissionCheck();
  await tick();
  page.selectUser(...BOB);
  await page.runPermissionCheck();
  releaseAlice();
  await aliceCheck;
  assert.equal(page.text("resultUserName"), "Bob");
  assert.match(page.text("permTableBody"), /Bob's mailbox/);
  assert.doesNotMatch(page.text("permTableBody"), /Alice's mailbox/);
});

test("clearing the selection during a check shows no error", async () => {
  let release;
  const pending = new Promise((resolve) => (release = resolve));
  const page = await dashboard({ poll: async () => { await pending; throw new Error("offline"); } });
  page.selectUser(...ALICE);
  const check = page.runPermissionCheck();
  await tick();
  page.element("clearBtn").click();
  release();
  await check;
  assert.ok(!page.visible("errorAlert"));
  assert.ok(!page.visible("loadingCard"));
});

test("an incomplete check is marked as such on the page and in the export", async () => {
  const page = await dashboard({ poll: () => done([row("CEO")], ["Send As could not be retrieved."]) });
  page.selectUser(...ALICE);
  await page.runPermissionCheck();
  assert.ok(page.visible("warningBar"));
  assert.match(page.text("warningText"), /Send As could not be retrieved/);
  assert.match(exportCsv(page).name, /^mailbox-permissions-alice@contoso\.com-.*-INCOMPLETE\.csv$/);
});

test("an empty result is called complete only when nothing failed", async () => {
  const warnings = [[], ["Send As could not be retrieved."]];
  for (const [list, title] of [[warnings[0], "No Permissions Found"], [warnings[1], "Check Incomplete"]]) {
    const page = await dashboard({ poll: () => done([], list) });
    page.selectUser(...ALICE);
    await page.runPermissionCheck();
    assert.ok(page.visible("emptyState"));
    assert.equal(page.text("emptyTitle"), title);
  }
});

test("temporary poll failures do not end the check", async () => {
  const answers = [json({ error: "Too many requests" }, 429), json({ error: "Try later" }, 503), done([row("CEO")])];
  const page = await dashboard({ poll: () => answers.shift() });
  page.selectUser(...ALICE);
  await page.runPermissionCheck();
  assert.ok(page.visible("resultsCard"));
});

test("server errors are shown", async () => {
  const page = await dashboard({ poll: () => json({ status: "error", error: "Failed to connect" }, 500) });
  page.selectUser(...ALICE);
  await page.runPermissionCheck();
  assert.equal(page.text("errorMsg"), "Failed to connect");
});

test("a failed search is not reported as 'no users found'", async () => {
  for (const search of [() => json({ error: "Your session has expired." }, 401), () => { throw new Error("offline"); }]) {
    const page = await dashboard({ search });
    page.element("userSearch").value = "alice";
    page.element("userSearch").dispatchEvent(new page.window.Event("input"));
    await tick();
    assert.match(page.text("searchDropdown"), /session has expired|search failed/);
  }
});

test("the CSV export defuses spreadsheet formulas and keeps quotes intact", async () => {
  const names = ['=HYPERLINK("http://evil.example")', "+1", "-1", "@x", " =1", 'Sales "EMEA"'];
  const page = await dashboard({ poll: () => done(names.map((name) => row(name))) });
  page.selectUser(...ALICE);
  await page.runPermissionCheck();
  const firstCells = exportCsv(page).content.split("\r\n").slice(1).map((line) => line.split('","')[0]);
  assert.deepEqual(firstCells, [
    `"'=HYPERLINK(""http://evil.example"")`, `"'+1`, `"'-1`, `"'@x`, `"' =1`, `"Sales ""EMEA""`,
  ]);
});
