// Invoice Processing setup page. Order: check everything, create the Azure resources, give the app its
// permissions, install the code, test, save. Runs only in the admin's browser: nothing here is a secret.
import { PublicClientApplication } from "./vendor/msal-browser.js";
import * as project from "./project.js";

const ARM = "https://management.azure.com";
const GRAPH = "https://graph.microsoft.com/v1.0";
const ARM_SCOPES = ["https://management.azure.com/user_impersonation"];
const GRAPH_APP_ID = "00000003-0000-0000-c000-000000000000";
const ADMIN_ROLES = ["62e90394-69f5-4237-9190-012177145e10", "e8611ab8-c189-46e8-94e1-60213ab1f814"]; // Global Admin, Privileged Role Admin
const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const SITE = /^https:\/\/[a-z0-9-]+\.sharepoint\.com(\/(sites|teams)\/[^/?#]+)?\/?$/i;

const $ = (id) => document.getElementById(id);
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

function say(text, kind = "") { const m = $("message"); m.textContent = text; m.className = kind; }
function stage(text) {
  const li = document.createElement("li");
  li.textContent = text;
  $("stages").append(li);
  return { ok: (t) => { li.textContent = t || text; li.className = "ok"; } };
}
function option(select, value, label) { const o = document.createElement("option"); o.value = value; o.textContent = label; select.append(o); }

// ---------- start-up checks ----------
if (window.top !== window.self) {
  say("The setup cannot run inside another page.", "bad");
  $("step-signin").hidden = true;
  throw new Error("The setup cannot run inside a frame.");
}
const q = new URLSearchParams(location.search);
const siteUrl = (q.get("site") || "").replace(/\/$/, "");
const tenantId = q.get("tenant") || "";
if (!SITE.test(siteUrl) || !GUID.test(tenantId)) {
  say("Open this page from the Azure setup button in the SharePoint app.", "bad");
  $("step-signin").hidden = true;
  throw new Error("Missing or invalid site / tenant.");
}
const siteOrigin = new URL(siteUrl).origin;
const config = await (await fetch("./installer.config.json", { cache: "no-store" })).json();
$("product").textContent = `${config.product}: Azure setup`;
$("site").textContent = `SharePoint site: ${siteUrl} · version ${config.templateVersion}`;

const msal = new PublicClientApplication({
  auth: {
    clientId: config.clientId,
    authority: `https://login.microsoftonline.com/${tenantId}`,
    redirectUri: new URL("redirect.html", location.href).href,
  },
  cache: { cacheLocation: "sessionStorage" },
});
await msal.initialize();

// Sign-in problems in words an administrator can act on.
function plain(e) {
  const code = e.errorCode || "";
  const text = e.message || String(e);
  if (/popup_window_error|empty_window_error/.test(code)) return "The browser blocked the sign-in window. Allow pop-ups for this page and try again.";
  if (/user_cancelled/.test(code)) return "The sign-in window was closed before you finished. Try again.";
  if (/AADSTS(65001|65004|90094|90095)|consent_required|access_denied/i.test(`${code} ${text}`))
    return "The setup app was not approved for your organisation. A Global Administrator must choose Accept in the sign-in window.";
  return project.explainFailure([text]) || text;
}

// ---------- HTTP helpers ----------
async function token(scopes) {
  const account = msal.getActiveAccount();
  try { return (await msal.acquireTokenSilent({ account, scopes })).accessToken; }
  catch { return (await msal.acquireTokenPopup({ account, scopes })).accessToken; }
}
async function call(base, scopes, method, path, body) {
  const res = await fetch(path.startsWith("https://") ? path : base + path, {
    method,
    headers: { Authorization: `Bearer ${await token(scopes)}`, ...(body ? { "Content-Type": "application/json" } : {}) },
    body: body ? JSON.stringify(body) : undefined,
  });
  const text = await res.text();
  let data = null;
  try { data = text ? JSON.parse(text) : null; } catch { data = { raw: text }; }
  if (!res.ok) {
    const why = [data?.error?.message, ...(data?.error?.details || []).map((d) => d.message)].filter(Boolean).join(" ");
    const e = new Error(why || `${method} ${path}: HTTP ${res.status}`);
    e.status = res.status;
    throw e;
  }
  return data;
}
const arm = (method, path, body) => call(ARM, ARM_SCOPES, method, path, body);
const graph = (method, path, body) => call(GRAPH, config.graphScopes, method, path, body);
async function retry(fn, times, waitMs) {
  for (let i = 1; ; i++) {
    try { return await fn(); } catch (e) { if (i >= times) throw e; await sleep(waitMs); }
  }
}

// ---------- SharePoint ----------
let siteId = null;
async function getSiteId() {
  if (siteId) return siteId;
  const u = new URL(siteUrl);
  const path = u.pathname.replace(/\/$/, "");
  try { siteId = (await graph("GET", path ? `/sites/${u.host}:${path}?$select=id` : `/sites/${u.host}?$select=id`)).id; }
  catch (e) {
    if (![403, 404].includes(e.status)) throw e;
    throw new Error(`The SharePoint site cannot be opened with your account. Add yourself as a site owner of ${siteUrl} and try again.`);
  }
  return siteId;
}
const listPath = async (name) => `/sites/${await getSiteId()}/lists/${encodeURIComponent(name)}`;

// Every list, column and choice the app needs, before anything is created.
async function checkSharePoint() {
  const wanted = { ...config.lists, [config.settings.list]: config.settings.columns };
  const problems = [];
  for (const [name, columns] of Object.entries(wanted)) {
    let actual;
    try { actual = (await graph("GET", `${await listPath(name)}/columns?$top=200`)).value; }
    catch (e) {
      if (e.status !== 404) throw e;
      problems.push(`list "${name}" is missing`);
      continue;
    }
    const byName = new Map(actual.map((c) => [c.name, c]));
    const missing = columns.filter((c) => !byName.has(c));
    if (missing.length) problems.push(`list "${name}" has no column ${missing.join(", ")}`);
    // The app searches by these columns, which SharePoint only allows when they are indexed.
    for (const column of columns) {
      const found = byName.get(column);
      if (!found) continue;
      if (config.indexes.includes(`${name}.${column}`) && !found.indexed) problems.push(`column ${name}.${column} is not indexed`);
      if (config.unique.includes(`${name}.${column}`) && !found.enforceUniqueValues) problems.push(`column ${name}.${column} does not enforce unique values`);
    }
    for (const [key, values] of Object.entries(config.choices || {})) {
      const [list, column] = key.split(".");
      const choice = list === name && byName.get(column)?.choice;
      if (!choice) continue;
      const absent = values.filter((v) => !choice.choices.includes(v));
      if (absent.length) problems.push(`column ${key} has no choice ${absent.join(", ")}`);
    }
  }
  if (problems.length) throw new Error(`The SharePoint site is not ready. Nothing was created. ${problems.join("; ")}.`);
}

// Creating role assignments needs more than Contributor.
async function checkOwner(sub) {
  const { value } = await arm("GET", `/subscriptions/${sub}/providers/Microsoft.Authorization/permissions?api-version=2022-04-01`);
  const covers = (pattern) => new RegExp(`^${pattern.replace(/[.]/g, "\\.").replace(/\*/g, ".*")}$`, "i").test("Microsoft.Authorization/roleAssignments/write");
  if (!value.some((p) => p.actions.some(covers) && !(p.notActions || []).some(covers)))
    throw new Error("You must be Owner of the Azure subscription. Nothing was created.");
}

async function saveSettings(outputs, key, startedAt) {
  const s = config.settings;
  const base = `${await listPath(s.list)}/items`;
  const item = (await graph("GET", `${base}?$expand=fields&$top=50`)).value.find((i) => i.fields.Title === s.title);
  // A newer install has saved its own address meanwhile: keep it.
  if (item && item.fields.ApiBaseUrl !== outputs.apiBaseUrl && Date.parse(item.lastModifiedDateTime) > startedAt)
    throw new Error("A newer install has already saved its settings. Nothing was overwritten.");
  const fields = { Title: s.title, ApiBaseUrl: outputs.apiBaseUrl, FunctionKey: key, TemplateVersion: config.templateVersion };
  if (item) await graph("PATCH", `${base}/${item.id}/fields`, fields);
  else await graph("POST", base, { fields });
}

function notify(status, message) {
  // Never put keys or tokens in the message: SPFx re-reads its settings list.
  window.opener?.postMessage({ type: "installer-result", status, version: config.templateVersion, message }, siteOrigin);
}

// ---------- unfinished install, remembered in this browser ----------
const resumeKey = () => `invproc-resume:${siteUrl.toLowerCase()}`;
const readResume = () => { try { return JSON.parse(localStorage.getItem(resumeKey())); } catch { return null; } };
const saveResume = (value) => (value ? localStorage.setItem(resumeKey(), JSON.stringify(value)) : localStorage.removeItem(resumeKey()));

// ---------- sign in ----------
$("signin").addEventListener("click", async () => {
  try {
    $("signin").disabled = true;
    say("");
    const r = await msal.loginPopup({ scopes: config.graphScopes, extraScopesToConsent: ARM_SCOPES, prompt: "select_account" });
    if (r.account.tenantId !== tenantId) throw new Error("You signed in to a different organisation than this SharePoint site.");
    msal.setActiveAccount(r.account);
    const roles = await graph("GET", "/me/memberOf/microsoft.graph.directoryRole?$select=roleTemplateId");
    if (!roles.value.some((x) => ADMIN_ROLES.includes(x.roleTemplateId)))
      throw new Error("Only a Global Administrator can run this setup. Nothing was changed.");
    await showChoices();
  } catch (e) { say(plain(e), "bad"); $("signin").disabled = false; }
});

// ---------- choices ----------
let subscriptions = new Set();
function validResume(v) {
  const name = new RegExp(`^${config.deploymentPrefix.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}\\d{14}$`);
  return v && GUID.test(v.subscriptionId || "") && subscriptions.has(v.subscriptionId.toLowerCase()) &&
    /^[-\w.()]{1,90}$/.test(v.resourceGroup || "") && name.test(v.deploymentName || "");
}
async function showChoices() {
  const subs = (await arm("GET", "/subscriptions?api-version=2022-12-01")).value.filter((s) => s.state === "Enabled");
  if (!subs.length) throw new Error("Your account has no active Azure subscription in this organisation. You must be Owner of a paid subscription.");
  subscriptions = new Set(subs.map((s) => s.subscriptionId.toLowerCase()));
  subs.forEach((s) => option($("subscription"), s.subscriptionId, s.displayName));
  const loadRegions = async () => {
    $("region").replaceChildren();
    const sub = $("subscription").value;
    const flex = (await arm("GET", `/subscriptions/${sub}/providers/Microsoft.Web/geoRegions?sku=FlexConsumption&api-version=2023-12-01`)).value
      .map((r) => r.name.replace(/\s/g, "").toLowerCase());
    const regions = (await arm("GET", `/subscriptions/${sub}/locations?api-version=2022-12-01`)).value
      .filter((l) => flex.includes(l.name)).sort((a, b) => a.displayName.localeCompare(b.displayName));
    regions.forEach((l) => option($("region"), l.name, l.displayName));
    if (flex.includes(project.defaultRegion)) $("region").value = project.defaultRegion;
    await project.renderChoices(ctx(), $("project-choices"));
  };
  $("subscription").addEventListener("change", () => loadRegions().catch((e) => say(plain(e), "bad")));
  $("region").addEventListener("change", () => project.renderChoices(ctx(), $("project-choices")).catch((e) => say(plain(e), "bad")));
  await loadRegions();

  const saved = readResume();
  if (validResume(saved)) {
    $("resume").hidden = false;
    $("resume").textContent = `Continue the unfinished install (${saved.resourceGroup})`;
    $("resume").addEventListener("click", () => run(saved));
  }
  $("step-signin").hidden = true;
  $("step-choose").hidden = false;
}
function ctx() { return { arm, subscriptionId: $("subscription").value, region: $("region").value, siteUrl }; }

$("install").addEventListener("click", () => run(null));

// ---------- Azure ----------
const deploymentPath = (sub, rg, name) => `/subscriptions/${sub}/resourcegroups/${rg}/providers/Microsoft.Resources/deployments/${name}`;
const deployment = (parameters) => ({ properties: { mode: "Incremental", templateLink: { uri: config.templateUrl }, parameters } });

async function waitFor(path) {
  for (;;) {
    const d = await arm("GET", `${path}?api-version=2024-03-01`);
    const state = d.properties.provisioningState;
    if (state === "Succeeded") return d;
    if (["Failed", "Canceled"].includes(state)) {
      const failed = (await arm("GET", `${path}/operations?api-version=2024-03-01`)).value
        .filter((o) => o.properties.provisioningState === "Failed")
        .map((o) => `${o.properties.targetResource?.resourceName || "step"}: ${o.properties.statusMessage?.error?.message || "failed"}`);
      throw new Error(project.explainFailure(failed) || failed.join(" | ") || "The deployment failed.");
    }
    await sleep(10000);
  }
}

// Returns the values the template expects, without anything the page did not set itself.
async function prepare() {
  const c = ctx();
  const { parameters, resourceGroup } = await project.getParameters(c);
  const sub = c.subscriptionId;
  let s = stage("Checking your Azure role and the SharePoint site");
  await checkOwner(sub);
  await checkSharePoint();
  s.ok();

  s = stage("Preparing the subscription");
  for (const ns of config.providers) {
    const path = `/subscriptions/${sub}/providers/${ns}`;
    if ((await arm("GET", `${path}?api-version=2021-04-01`)).registrationState === "Registered") continue;
    await arm("POST", `${path}/register?api-version=2021-04-01`);
    await retry(async () => {
      if ((await arm("GET", `${path}?api-version=2021-04-01`)).registrationState !== "Registered") throw new Error(`${ns} is still registering. Try again in a few minutes.`);
    }, 30, 10000);
  }
  await arm("PUT", `/subscriptions/${sub}/resourcegroups/${resourceGroup}?api-version=2021-04-01`, { location: c.region });
  s.ok();

  const name = `${config.deploymentPrefix}${new Date().toISOString().replace(/\D/g, "").slice(0, 14)}`;
  const path = deploymentPath(sub, resourceGroup, name);
  const body = deployment({ ...parameters, packageUri: { value: config.packageUrl }, installCode: { value: false } });
  s = stage("Checking the template");
  await arm("POST", `${path}/validate?api-version=2024-03-01`, body);
  s.ok();
  await arm("PUT", `${path}?api-version=2024-03-01`, body);
  const state = { subscriptionId: sub, resourceGroup, deploymentName: name, startedAt: Date.now() };
  saveResume(state);
  return state;
}

// Before granting anything: the deployment must be ours, for this site, with our code, and the identity its app's.
async function verify(d, outputs, sub, rg) {
  const stop = (why) => { throw new Error(`This deployment cannot be trusted (${why}). Nothing was granted.`); };
  const given = (name) => d.properties.parameters?.[name]?.value;
  if (d.properties.templateLink?.uri !== config.templateUrl) stop("it was not made from this setup page's template");
  if (String(given("siteUrl")).replace(/\/$/, "").toLowerCase() !== siteUrl.toLowerCase()) stop("it is for another SharePoint site");
  if (given("packageUri") !== config.packageUrl) stop("it uses different app code");
  if (given("installerOrigin") !== location.origin) stop("it allows another setup page");
  const prefix = `/subscriptions/${sub}/resourceGroups/${rg}/providers/Microsoft.Web/sites/`.toLowerCase();
  if (!String(outputs.functionAppResourceId || "").toLowerCase().startsWith(prefix)) stop("the app is outside its resource group");
  const app = await arm("GET", `${outputs.functionAppResourceId}?api-version=2024-04-01`);
  if (app.name !== outputs.functionAppName || app.identity?.principalId !== outputs.grantTo) stop("the identity does not belong to the app");
}

// ---------- permissions of the app's identity ----------
async function grantAccess(outputs) {
  const mi = await retry(() => graph("GET", `/servicePrincipals/${outputs.grantTo}?$select=id,appId,displayName,servicePrincipalType`), 6, 20000);
  if (mi.servicePrincipalType !== "ManagedIdentity" || mi.displayName !== outputs.functionAppName)
    throw new Error(`The identity does not belong to ${outputs.functionAppName}. Nothing was changed.`);
  const have = (await graph("GET", `/servicePrincipals/${mi.id}/appRoleAssignments`)).value;
  const grant = async (appId, names, product) => {
    let api;
    try { api = await graph("GET", `/servicePrincipals(appId='${appId}')?$select=id,appRoles`); }
    catch (e) {
      if (e.status !== 404) throw e;
      throw new Error(`${product} is not available in this organisation.`);
    }
    for (const value of names) {
      const id = api.appRoles.find((r) => r.value === value && r.allowedMemberTypes.includes("Application"))?.id;
      if (!id) throw new Error(`${product} has no permission ${value}.`);
      if (!have.some((a) => a.appRoleId === id && a.resourceId === api.id))
        await graph("POST", `/servicePrincipals/${mi.id}/appRoleAssignments`, { principalId: mi.id, resourceId: api.id, appRoleId: id });
    }
  };
  await grant(GRAPH_APP_ID, config.appRoles, "Microsoft Graph");
  for (const other of config.otherAppRoles || []) await grant(other.appId, [other.role], other.name);

  const sid = await getSiteId();
  const perms = (await graph("GET", `/sites/${sid}/permissions`)).value;
  const mine = perms.find((p) => [...(p.grantedToIdentitiesV2 || []), ...(p.grantedToIdentities || [])].some((x) => x.application?.id === mi.appId));
  if (!mine)
    await graph("POST", `/sites/${sid}/permissions`, { roles: [config.siteRole], grantedToIdentities: [{ application: { id: mi.appId, displayName: mi.displayName } }] });
  else if (!(mine.roles || []).includes(config.siteRole))
    await graph("PATCH", `/sites/${sid}/permissions/${mine.id}`, { roles: [config.siteRole] });
  return mi;
}

// ---------- install ----------
async function run(resume) {
  $("step-choose").hidden = true;
  $("step-progress").hidden = false;
  $("stages").replaceChildren();
  say("Installing. Keep this window open. If it closes, open Azure setup again to continue.");
  try {
    const { subscriptionId: sub, resourceGroup: rg, deploymentName: name, startedAt } = resume || (await prepare());

    let s = stage("Creating the Azure resources (about 5 minutes)");
    const first = deploymentPath(sub, rg, name);
    let d;
    try { d = await waitFor(first); }
    catch (e) {
      if (e.status !== 404) throw e;
      saveResume(null);
      throw new Error("The unfinished install no longer exists in Azure. Reload the page and choose Install.");
    }
    const outputs = Object.fromEntries(Object.entries(d.properties.outputs || {}).map(([k, v]) => [k, v.value]));
    await verify(d, outputs, sub, rg);
    s.ok();

    s = stage("Giving the app its permissions");
    const identity = await grantAccess(outputs);
    s.ok();

    // The code starts only now, so its first sign-in already has the permissions.
    s = stage("Installing the app (about 5 minutes)");
    const second = deploymentPath(sub, rg, `${name}-code`);
    let exists = true;
    try { await arm("GET", `${second}?api-version=2024-03-01`); } catch (e) { if (e.status !== 404) throw e; exists = false; }
    if (!exists) {
      const parameters = Object.fromEntries(Object.entries(d.properties.parameters)
        .filter(([, v]) => v.value !== undefined).map(([k, v]) => [k, { value: v.value }]));
      await arm("PUT", `${second}?api-version=2024-03-01`, deployment({ ...parameters, installCode: { value: true } }));
    }
    try { await waitFor(second); }
    catch (e) {
      // A failed code install is sent again when the user continues.
      await arm("DELETE", `${second}?api-version=2024-03-01`).catch(() => {});
      throw e;
    }
    s.ok();

    s = stage("Testing SharePoint, mail and the AI model (up to 15 minutes)");
    const later = (c) => config.laterChecks.includes(c.name);
    let check = null;
    let key = "";
    for (let i = 0; i < 15; i++) {
      try {
        key ||= (await arm("POST", `${outputs.functionAppResourceId}/host/default/listkeys?api-version=2024-04-01`)).functionKeys?.default || "";
        if (key) check = await (await fetch(outputs.setupCheckUrl, { headers: { "x-functions-key": key } })).json();
        if (check?.checks?.length && check.checks.every((c) => c.ok || later(c))) break;
      } catch { /* the app is still starting */ }
      await sleep(60000);
    }
    const failed = (check?.checks || []).filter((c) => !c.ok && !later(c));
    if (!check?.checks?.length || failed.length) {
      const why = failed.map((c) => `${c.name}: ${c.detail}`).join(" | ") || "The app did not answer.";
      throw new Error(`Installed, but not working yet. ${why} Open Azure setup again in a few minutes and continue.`);
    }
    s.ok();

    s = stage("Saving the address and key in SharePoint");
    await saveSettings(outputs, key, startedAt);
    saveResume(null);
    s.ok();

    const open = check.checks.filter((c) => !c.ok);
    stage(`To do in Business Central: search "Microsoft Entra Applications", choose New, Client ID ${identity.appId}, add permission set D365 BUS FULL ACCESS, then set State to Enabled. Note this ID before closing.`);
    for (const c of open) stage(`Still open: ${c.name}: ${c.detail}`);
    stage(`Check that only administrators and app users can read the list "${config.settings.list}". This page cannot check that.`);
    say(open.length ? "Installed. Finish the steps listed above, then close this window." : "Installed and working. You can close this window.", "ok");
    notify("done", "Installed");
  } catch (e) {
    say(plain(e), "bad");
    notify("failed", plain(e));
    const saved = readResume();
    if (saved) {
      const again = document.createElement("button");
      again.type = "button";
      again.textContent = "Try to continue";
      again.addEventListener("click", () => { again.remove(); run(saved); });
      $("step-progress").append(again);
    }
  }
}
