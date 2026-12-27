"use strict";
/**
 * Runs the real Get-MailboxPermissions.ps1 against stubbed Exchange cmdlets. Needs only
 * Node and pwsh 7.6, so CI can run it inside the Docker image. Skipped when pwsh is not
 * available, unless REQUIRE_PWSH is set.
 */
const path = require("node:path");
const test = require("node:test");
const assert = require("node:assert/strict");
const { spawnSync } = require("node:child_process");

const PWSH = process.env.PWSH_PATH || "pwsh";
const SCRIPT = path.join(__dirname, "..", "scripts", "Get-MailboxPermissions.ps1");

const version = spawnSync(PWSH, ["-v"], { encoding: "utf8" }).stdout || "";
const [, major, minor] = (/PowerShell (\d+)\.(\d+)/.exec(version) || []).map(Number);
const usable = major > 7 || (major === 7 && minor >= 6);
// On Windows the per-user module folder cannot be redirected to the stub.
const skip = process.platform === "win32" ? "not supported on Windows" : !usable && !process.env.REQUIRE_PWSH && "needs PowerShell 7.6 or later";

const USER = {
  UserPrincipalName: "jan.meier@contoso.com",
  Name: "jan.meier",
  DisplayName: "Jan Meier",
  DistinguishedName: "CN=jan.meier,OU=contoso",
  Guid: "11111111-1111-4111-8111-111111111111",
  ExternalDirectoryObjectId: "22222222-2222-4222-8222-222222222222",
};
const mailbox = (name, extra) => ({ name, upn: `${name.toLowerCase()}@contoso.com`, onBehalf: [], ...extra });

function run(tenant, env = {}) {
  const result = spawnSync(
    PWSH,
    ["-NonInteractive", "-NoProfile", "-File", SCRIPT, "-UserPrincipalName", USER.UserPrincipalName,
      "-AppId", "app", "-CertificatePath", "/cert.pfx", "-Organization", "contoso.onmicrosoft.com"],
    {
      encoding: "utf8",
      env: {
        ...process.env,
        // The per-user module folder is searched first, ahead of an installed real module.
        XDG_DATA_HOME: path.join(__dirname, "stubs"),
        STUB_TENANT: JSON.stringify({ user: USER, mailboxes: [], recipients: {}, ...tenant }),
        ...env,
      },
    }
  );
  return result;
}

function report(tenant, env) {
  const result = run(tenant, env);
  assert.equal(result.status, 0, result.stderr);
  const parsed = JSON.parse(result.stdout.trimEnd().split("\n").pop());
  assert.deepEqual(Object.keys(parsed), ["permissions", "warnings"]);
  return { ...parsed, found: parsed.permissions.map((p) => `${p.PermissionType}:${p.MailboxDisplayName}`) };
}

test("reports all three permission types", { skip }, () => {
  const { permissions, warnings, found } = report({
    mailboxes: [
      mailbox("CEO", { fullAccess: true }),
      mailbox("HR", { sendAs: true }),
      mailbox("Info", { onBehalf: ["jan.meier"] }),
      mailbox("Other"),
    ],
  });
  assert.deepEqual(found, ["FullAccess:CEO", "SendAs:HR", "SendOnBehalf:Info"]);
  assert.deepEqual(warnings, []);
  assert.deepEqual(permissions[0], {
    ...permissions[0], MailboxUPN: "ceo@contoso.com", MailboxType: "SharedMailbox", AccessRights: "FullAccess",
  });
});

test("no permissions gives an explicit empty result", { skip }, () => {
  const { permissions, warnings } = report({ mailboxes: [mailbox("CEO")] });
  assert.deepEqual(permissions, []);
  assert.deepEqual(warnings, []);
});

test("special characters in mailbox names survive", { skip }, () => {
  const names = ["Sales [EMEA]", "a {b} \"c\" \\", "Müller 日本 🎉"];
  const { permissions } = report({ mailboxes: names.map((n) => mailbox(n, { fullAccess: true })) });
  assert.deepEqual(permissions.map((p) => p.MailboxDisplayName), names);
});

test("Send on Behalf matches the user exactly, not by substring", { skip }, () => {
  const { found, warnings } = report({
    mailboxes: [
      mailbox("ByName", { onBehalf: ["JAN.MEIER"] }),
      mailbox("ByDn", { onBehalf: [USER.DistinguishedName] }),
      mailbox("ById", { onBehalf: [USER.ExternalDirectoryObjectId] }),
      mailbox("Similar", { onBehalf: ["jan.meiers", "Jan Meiers"] }),
    ],
    recipients: { "jan.meiers": { Guid: "3" }, "Jan Meiers": { Guid: "3" } },
  });
  assert.deepEqual(found, ["SendOnBehalf:ByName", "SendOnBehalf:ByDn", "SendOnBehalf:ById"]);
  assert.deepEqual(warnings, []);
});

test("Send on Behalf resolves entries in other formats by ID", { skip }, () => {
  const { found, warnings } = report({
    mailboxes: [
      mailbox("Mine", { onBehalf: ["contoso/Jan Meier"] }),
      mailbox("Namesake", { onBehalf: ["Jan Meier"] }),
      mailbox("Orphan", { onBehalf: ["deleted.user"] }),
    ],
    recipients: { "contoso/Jan Meier": { Guid: USER.Guid }, "Jan Meier": { Guid: "someone-else" } },
  });
  assert.deepEqual(found, ["SendOnBehalf:Mine"]);
  assert.deepEqual(warnings, []);
});

test("delegates that are loaded mailboxes need no extra lookup", { skip }, () => {
  const recipients = { HR: { error: "unexpected lookup" }, "guid-hr": { error: "unexpected lookup" } };
  const { found, warnings } = report({
    mailboxes: [mailbox("HR", { guid: "guid-hr" }), mailbox("A", { onBehalf: ["hr", "guid-hr"] })],
    recipients,
  });
  assert.deepEqual(found, []);
  assert.deepEqual(warnings, []);
});

test("a delegate that might be the user but cannot be identified is a warning", { skip }, () => {
  const { found, warnings } = report({
    mailboxes: [mailbox("A", { onBehalf: ["Jan Meier"] }), mailbox("B", { onBehalf: ["x"] })],
    recipients: { x: { error: "Server busy" } },
  });
  assert.deepEqual(found, []);
  assert.match(warnings.join(), /2 Send on Behalf delegate\(s\) could not be identified/);
});

test("wildcard characters in the user's names do not break the check", { skip }, () => {
  const user = { ...USER, Name: "Bob [ext", DisplayName: "Bob [Contractor]" };
  const { found } = report({ user, mailboxes: [mailbox("A", { onBehalf: ["Bob [ext"] }), mailbox("B", { onBehalf: ["bob c"] })] });
  assert.deepEqual(found, ["SendOnBehalf:A"]);
});

test("a mailbox that cannot be read becomes a warning, the rest is still reported", { skip }, () => {
  const { found, warnings } = report({
    mailboxes: [mailbox("CEO", { error: "Server busy" }), mailbox("HR", { fullAccess: true })],
  });
  assert.deepEqual(found, ["FullAccess:HR"]);
  assert.equal(warnings.length, 1);
  assert.match(warnings[0], /1 of 2 mailbox\(es\).*ceo@contoso\.com: Server busy/);
});

test("a failed Send As query becomes a warning", { skip }, () => {
  const { warnings } = report({ mailboxes: [mailbox("CEO")], sendAsError: "Access denied" });
  assert.deepEqual(warnings, ["Send As permissions could not be retrieved: Access denied"]);
});

test("the certificate password comes from the environment and is removed from it", { skip }, () => {
  report({ expectPassword: "p4ss" }, { EXO_CERT_PASSWORD: "p4ss" });
});

test("connection and lookup failures exit non-zero with a readable message", { skip }, () => {
  const connect = run({ connectError: "AADSTS700027" });
  assert.equal(connect.status, 1);
  assert.equal(connect.stderr, "Failed to connect to Exchange Online: AADSTS700027\n");

  const lookup = run({ userError: "Access denied" });
  assert.equal(lookup.status, 1);
  assert.equal(lookup.stderr, "Could not look up user 'jan.meier@contoso.com' in Exchange Online: Access denied\n");
});
