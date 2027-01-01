"""Runs the real setup page in a browser against a simulated Azure and Microsoft Graph. Not part of `npm test`.
    pip install playwright        (uses the installed Microsoft Edge)
    python test/installer_page_check.py [folder for screenshots]
"""
import copy
import json
import re
import sys
import threading
from datetime import datetime, timedelta, timezone
from functools import partial
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import unquote
from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parent.parent
CONFIG = json.loads((ROOT / "installer/installer.config.json").read_text())
SITE, TENANT = "https://contoso.sharepoint.com/sites/Proc", "11111111-1111-1111-1111-111111111111"
SUB = "22222222-2222-2222-2222-222222222222"
GA = "62e90394-69f5-4237-9190-012177145e10"
FUNC = "func-invproc-abc123"
SETTINGS = CONFIG["settings"]["list"]
RESUME = f"invproc-resume:{SITE.lower()}"
MSAL = """export class PublicClientApplication {
  async initialize() {} getActiveAccount() { return this.a; } setActiveAccount(a) { this.a = a; }
  async loginPopup() { if (window.fake.login) throw Object.assign(new Error(window.fake.login), { errorCode: window.fake.login }); return { account: { tenantId: window.fake.tenant } }; }
  async acquireTokenSilent(r) { return { accessToken: r.scopes[0].includes("graph") ? "GRAPH" : "ARM" }; } }"""


def now(delta=0):
    return (datetime.now(timezone.utc) + timedelta(seconds=delta)).strftime("%Y-%m-%dT%H:%M:%SZ")


class Microsoft:
    """One tenant. Every change is recorded in self.writes, in order."""
    def __init__(self, **o):
        self.o = o
        self.writes, self.deployments, self.rows, self.assignments, self.site_permissions = [], {}, [], [], []
        self.columns = copy.deepcopy(CONFIG["lists"])
        self.columns[SETTINGS] = list(CONFIG["settings"]["columns"])
        for name, cols in o.get("columns", {}).items():
            self.columns.pop(name) if cols is None else self.columns.update({name: cols})

    def deployment(self, name):
        d = self.deployments[name]
        rid = f"/subscriptions/{SUB}/resourceGroups/{d['rg']}/providers/Microsoft.Web/sites/{FUNC}"
        host = f"https://{FUNC}.azurewebsites.net/api"
        out = {"functionAppResourceId": rid, "functionAppName": FUNC, "grantTo": "mi", "apiBaseUrl": host,
               "setupCheckUrl": f"{host}/setup/check", **self.o.get("outputs", {})}
        failed = self.o.get("fail_code") if name.endswith("-code") else self.o.get("fail_main")
        params = {k: dict(v) for k, v in d["parameters"].items()}
        return {"properties": {"provisioningState": "Failed" if failed else "Succeeded", "templateLink": {"uri": d["uri"]},
                               "parameters": params, "outputs": {k: {"value": v} for k, v in out.items()}}}

    def code_installed(self):
        return any(n.endswith("-code") for n in self.deployments) and not self.o.get("fail_code")

    def setup_check(self):
        granted = bool(self.site_permissions) and len(self.assignments) >= 3
        ready = self.code_installed() and granted and not self.o.get("never_ready")
        checks = [{"name": "Azure OpenAI", "ok": ready, "detail": "reads a PDF" if ready else "No answer."},
                  {"name": "Business Central", "ok": False, "detail": "Not connected yet."}]
        if self.o.get("mail_refused"):
            checks.append({"name": "Mailbox ap@contoso.com", "ok": False, "detail": "Access is denied."})
        return {"ready": False, "checks": checks}

    def answer(self, method, url, body, auth):
        if "azurewebsites" in url:
            assert auth == "KEY", "setup check without the key"
            return 200, self.setup_check()
        graph = "graph.microsoft" in url
        assert auth == ("Bearer GRAPH" if graph else "Bearer ARM"), url
        if method != "GET" and "/validate" not in url and "listkeys" not in url:
            self.writes.append((method, url.split("?")[0], body))
        return self.graph(method, url, body) if graph else self.arm(method, url, body)

    def arm(self, method, url, body):
        p = url.split("management.azure.com")[1].split("?")[0]
        if p == "/subscriptions":
            return 200, {"value": [] if self.o.get("no_sub") else [{"subscriptionId": SUB, "displayName": "Contoso Production", "state": "Enabled"}]}
        if p.endswith("/geoRegions"):
            return 200, {"value": [{"name": "South India"}, {"name": "East US 2"}]}
        if p.endswith("/locations"):
            return 200, {"value": [{"name": "southindia", "displayName": "South India"}, {"name": "eastus2", "displayName": "East US 2"}, {"name": "noflex", "displayName": "No Flex"}]}
        if p.endswith("/usages"):
            return 200, {"value": [{"name": {"value": "OpenAI.GlobalStandard.gpt-4.1-mini"}, "limit": 0 if "eastus2" in p else 200, "currentValue": 0}]}
        if p.endswith("/permissions"):
            return 200, {"value": [{"actions": ["*"], "notActions": ["Microsoft.Authorization/*/Write"] if self.o.get("contributor") else []}]}
        if "/deployments/" in p:
            name = p.split("/deployments/")[1].split("/")[0]
            if p.endswith("/validate"):
                if self.o.get("quota"):
                    return 400, {"error": {"message": "See inner errors.", "details": [{"message": "InsufficientQuota: none left"}]}}
                return 200, {}
            if p.endswith("/operations"):
                why = self.o.get("fail_code") or self.o.get("fail_main")
                return 200, {"value": [{"properties": {"provisioningState": "Failed", "targetResource": {"resourceName": "aoai"}, "statusMessage": {"error": {"message": why}}}}]}
            if method == "DELETE":
                self.deployments.pop(name, None)
                return 200, {}
            if method == "PUT":
                q = body["properties"]
                self.deployments[name] = {"rg": p.split("/")[4], "uri": q["templateLink"]["uri"], "parameters": q["parameters"]}
                return 201, {}
            if name not in self.deployments:
                return 404, {"error": {"message": "Deployment not found"}}
            return 200, self.deployment(name)
        if "/resourcegroups/" in p and method == "PUT":
            return 201, {}
        if p.endswith("/listkeys"):
            return 200, {"functionKeys": {"default": "KEY"}}
        if p.endswith(FUNC):
            return 200, {"name": FUNC, "identity": {"principalId": self.o.get("principal", "mi")}}
        if "/providers/" in p:
            return 200, {"registrationState": "Registered"}
        raise AssertionError(f"unexpected {method} {url}")

    def graph(self, method, url, body):
        p = unquote(url.split("/v1.0")[1].split("?")[0])
        if p.startswith("/me/"):
            return 200, {"value": [{"roleTemplateId": "other" if self.o.get("not_admin") else GA}]}
        if p.startswith("/sites/contoso"):
            return (403, {"error": {"message": "Access denied"}}) if self.o.get("no_site") else (200, {"id": "S"})
        if p == "/sites/S/permissions":
            if method == "POST":
                self.site_permissions.append({"id": "1", "roles": body["roles"], "grantedToIdentitiesV2": body["grantedToIdentities"]})
            return 200, {"value": self.site_permissions}
        m = re.match(r"/sites/S/lists/([^/]+)/columns$", p)
        if m:
            if m[1] not in self.columns:
                return 404, {"error": {"message": "List not found"}}
            def column(name):
                values = CONFIG["choices"].get(f"{m[1]}.{name}")
                if values and name == self.o.get("short_choice"):
                    values = values[1:]
                key = f"{m[1]}.{name}"
                return {"name": name, "indexed": key in CONFIG["indexes"] and key != self.o.get("not_indexed"),
                        "enforceUniqueValues": key in CONFIG["unique"], **({"choice": {"choices": values}} if values else {})}
            return 200, {"value": [column(c) for c in self.columns[m[1]]]}
        if p.endswith("/items"):
            if method == "POST":
                self.rows.append({"id": "1", "fields": body["fields"], "lastModifiedDateTime": now()})
            return 200, {"value": self.rows}
        if p.endswith("/fields"):
            self.rows[0]["fields"].update(body)
            return 200, {}
        if "appId=" in p:
            if "996def3d" in p:
                return 200, {"id": "BC", "appRoles": [{"id": "BCRW", "value": "API.ReadWrite.All", "allowedMemberTypes": ["Application"]}]}
            return 200, {"id": "G", "appRoles": [{"id": i, "value": v, "allowedMemberTypes": ["Application"]} for i, v in [("SEL", "Sites.Selected"), ("MAIL", "Mail.Read")]]}
        if p == "/servicePrincipals/mi":
            return 200, {"id": "mi", "appId": "miapp", "displayName": FUNC, "servicePrincipalType": "ManagedIdentity"}
        if p.endswith("/appRoleAssignments"):
            if method == "POST":
                if self.o.get("grant_refused"):
                    return 403, {"error": {"message": "Insufficient privileges to complete the operation."}}
                self.assignments.append(body)
            return 200, {"value": self.assignments}
        raise AssertionError(f"unexpected {method} {url}")


class Quiet(SimpleHTTPRequestHandler):
    def log_message(self, *a):
        pass


server = ThreadingHTTPServer(("127.0.0.1", 0), partial(Quiet, directory=str(ROOT)))
threading.Thread(target=server.serve_forever, daemon=True).start()
ORIGIN = f"http://127.0.0.1:{server.server_port}"
BASE = f"{ORIGIN}/installer/"
SHOTS = Path(sys.argv[1]) if len(sys.argv) > 1 else None
results = []


def open_page(browser, ms, query=f"?site={SITE}&tenant={TENANT}", login="", tenant=TENANT, width=760, height=860):
    page = browser.new_context(viewport={"width": width, "height": height}).new_page()
    page.problems = []
    page.on("console", lambda m: page.problems.append(m.text) if m.type == "error" and "Failed to load resource" not in m.text else None)
    page.on("pageerror", lambda e: page.problems.append(str(e)))
    page.add_init_script(f"""window.fake = {json.dumps({'login': login, 'tenant': tenant})}; window.sent = [];
        window.opener = {{ postMessage: (m, o) => window.sent.push([m, o]) }};
        const real = window.setTimeout; window.setTimeout = (f, ms, ...a) => real(f, Math.min(ms || 0, 3), ...a);""")
    page.route("**/vendor/msal-browser.js", lambda r: r.fulfill(content_type="text/javascript", body=MSAL))

    def handle(route):
        q = route.request
        cors = {"Access-Control-Allow-Origin": "*", "Access-Control-Allow-Headers": "*", "Access-Control-Allow-Methods": "*"}
        if q.method == "OPTIONS":
            return route.fulfill(status=204, headers=cors)
        try:
            status, data = ms.answer(q.method, q.url, q.post_data_json if q.post_data else None,
                                     q.headers.get("x-functions-key") or q.headers.get("authorization"))
        except Exception as e:
            page.problems.append(f"simulator: {e!r}")
            status, data = 500, {}
        route.fulfill(status=status, json=data, headers=cors)

    page.route(re.compile(r"https://(management\.azure|graph\.microsoft|[^/]+\.azurewebsites)\."), handle)
    page.goto(BASE + query)
    wait(page, "() => !document.getElementById('step-signin').hidden || document.getElementById('message').textContent !== ''")
    return page


def wait(page, js):
    """Polls from outside: the page's security policy blocks wait_for_function."""
    for _ in range(1200):
        if page.evaluate(js):
            return
        page.wait_for_timeout(25)
    raise TimeoutError(f"{js}; message: {text(page)}; {page.problems}")


def text(page):
    return page.inner_text("#message")


def sign_in(page):
    page.click("#signin")
    wait(page, "() => !document.getElementById('step-choose').hidden || document.getElementById('message').textContent !== ''")


def finish(page):
    wait(page, "() => window.sent.length > 0")


def install(page, button="#install"):
    if button == "#install":
        page.fill("#project-choices input >> nth=2", "CRONUS")
    page.click(button)
    finish(page)


def shot(page, name):
    if SHOTS:
        page.screenshot(path=str(SHOTS / f"{name}.png"), full_page=True)


def check(name, ok, info=""):
    results.append(ok)
    print(("PASS " if ok else "FAIL ") + name + ("" if ok else f"   <- {info}"), flush=True)


def run(browser, **o):
    ms = Microsoft(**o)
    page = open_page(browser, ms)
    sign_in(page)
    install(page)
    return ms, page


def refused(browser, name, expect, **o):
    page_args = {k: o.pop(k) for k in ("query", "login", "tenant") if k in o}
    ms = Microsoft(**o)
    page = open_page(browser, ms, **page_args)
    if page.is_visible("#signin"):
        sign_in(page)
    check(name, expect in text(page) and not ms.writes, (text(page), ms.writes))
    return page


def stops(browser, name, expect, **o):
    """Fails after Install, before anything is written."""
    ms, page = run(browser, **o)
    check(name, expect in text(page) and not ms.writes, (text(page), ms.writes))
    return ms, page


def normal(b):
    ms = Microsoft()
    page = open_page(b, ms)
    shot(page, "1-signin")
    sign_in(page)
    shot(page, "2-choose")
    check("only regions that can run it are offered", page.locator("#region option").all_inner_texts() == ["East US 2", "South India"])
    check("nothing is written before Install", ms.writes == [], ms.writes)
    page.select_option("#region", "eastus2")
    wait(page, "() => document.querySelector('#project-choices select')?.innerText.includes('No model')")
    page.click("#install")
    wait(page, "() => window.sent.length > 0")
    check("a region without model quota cannot install", not ms.writes, ms.writes)

    ms, page = run(b)
    shot(page, "3-installed")
    check("full install finishes", "Installed" in text(page) and page.evaluate("window.sent[0][0].status") == "done" and not page.problems,
          (text(page), page.problems))
    order = [next((i for i, w in enumerate(ms.writes) if test(w)), -1) for test in (
        lambda w: "/deployments/" in w[1] and not w[1].endswith("-code"),
        lambda w: w[1].endswith("appRoleAssignments"),
        lambda w: w[1].endswith("/sites/S/permissions"),
        lambda w: "/deployments/" in w[1] and w[1].endswith("-code"),
        lambda w: w[1].endswith("/items"))]
    check("order is: resources, permissions, app code, settings", -1 not in order and order == sorted(order), order)
    check("only Sites.Selected, Mail.Read and Business Central are given",
          sorted(a["appRoleId"] for a in ms.assignments) == ["BCRW", "MAIL", "SEL"], ms.assignments)
    check("write access on one site only", [x["roles"] for x in ms.site_permissions] == [["write"]], ms.site_permissions)
    first, second = [d["parameters"] for d in ms.deployments.values()]
    check("both deployments use the same values", {k: v for k, v in first.items() if k != "installCode"} == {k: v for k, v in second.items() if k != "installCode"}
          and first["installCode"]["value"] is False and second["installCode"]["value"] is True, (first, second))
    check("the settings row has address, key and version", ms.rows[0]["fields"] == {"Title": "Invoice Processing", "ApiBaseUrl": f"https://{FUNC}.azurewebsites.net/api",
          "FunctionKey": "KEY", "TemplateVersion": CONFIG["templateVersion"]}, ms.rows)
    sent, origin = page.evaluate("window.sent[0]")
    check("SPFx is told without a key, at its own address only", origin == "https://contoso.sharepoint.com" and "KEY" not in json.dumps(sent), (sent, origin))
    check("the key is never on the page", "KEY" not in page.content())
    check("the Business Central Client ID and the open step are shown", "miapp" in page.inner_text("#stages") and "Not connected yet" in page.inner_text("#stages"))
    check("nothing is left to continue", page.evaluate(f"localStorage.getItem('{RESUME}')") is None)

    page.reload()
    sign_in(page)
    page.evaluate("window.sent = []")
    install(page)
    check("running it again duplicates nothing", "Installed" in text(page) and len(ms.assignments) == 3 and len(ms.site_permissions) == 1 and len(ms.rows) == 1,
          (text(page), len(ms.assignments), len(ms.rows)))


def resume(b):
    ms = Microsoft(never_ready=True)
    page = open_page(b, ms)
    sign_in(page)
    install(page)
    check("app not answering: says why, nothing saved, can continue", "No answer." in text(page) and not ms.rows
          and page.evaluate(f"localStorage.getItem('{RESUME}')") is not None, (text(page), ms.rows))
    ms.o["never_ready"] = False
    puts = sum(1 for w in ms.writes if w[0] == "PUT" and "/deployments/" in w[1])
    page.reload()
    wait(page, "() => !document.getElementById('step-signin').hidden")
    sign_in(page)
    shot(page, "4-continue")
    install(page, "#resume")
    check("closed window: continues without installing again", "Installed" in text(page)
          and sum(1 for w in ms.writes if w[0] == "PUT" and "/deployments/" in w[1]) == puts and len(ms.rows) == 1, text(page))

    ms = Microsoft(never_ready=True)
    page = open_page(b, ms)
    sign_in(page)
    install(page)
    ms.o["never_ready"] = False
    ms.rows.append({"id": "1", "fields": {"Title": "Invoice Processing", "ApiBaseUrl": "https://newer.azurewebsites.net/api"}, "lastModifiedDateTime": now(60)})
    page.reload()
    sign_in(page)
    install(page, "#resume")
    check("an older install does not overwrite a newer one", "newer install" in text(page) and ms.rows[0]["fields"]["ApiBaseUrl"].startswith("https://newer"),
          (text(page), ms.rows))


def refusals(b):
    refused(b, "not a Global Administrator", "Only a Global Administrator", not_admin=True)
    refused(b, "account of another organisation", "different organisation", tenant="99999999-9999-9999-9999-999999999999")
    refused(b, "sign-in window closed", "was closed", login="user_cancelled")
    refused(b, "pop-up blocked", "Allow pop-ups", login="popup_window_error")
    refused(b, "consent not given", "not approved", login="AADSTS65004")
    refused(b, "no subscription", "no active Azure subscription", no_sub=True)
    for bad in ("", f"?site=https://evil.com/sites/x&tenant={TENANT}", f"?site=https://contoso.sharepoint.com.evil.com/sites/x&tenant={TENANT}",
                f"?site={SITE}&tenant=x", f"?site=javascript:alert(1)&tenant={TENANT}"):
        refused(b, f"bad address {bad[:45] or '(none)'}", "Azure setup button", query=bad)

    stops(b, "Contributor instead of Owner", "must be Owner", contributor=True)
    stops(b, "no access to the SharePoint site", "site owner", no_site=True)
    _, page = stops(b, "a list is missing", 'list "UserRoles" is missing', columns={"UserRoles": None})
    shot(page, "5-missing-list")
    stops(b, "a column is missing", "has no column FunctionKey", columns={SETTINGS: ["Title", "ApiBaseUrl", "TemplateVersion"]})
    stops(b, "a choice is missing", "has no choice", short_choice="ProcessingStatus")
    stops(b, "a column is not indexed", "Invoices.IntakeKey is not indexed", not_indexed="Invoices.IntakeKey")

    ms, page = run(b, quota=True)
    check("no quota: clear message, no deployment", "quota" in text(page) and not ms.deployments, text(page))
    ms, page = run(b, fail_main="Unusual activity detected")
    shot(page, "6-blocked")
    check("Microsoft block is explained, no permission given", "Azure support request" in text(page) and not ms.assignments, text(page))
    ms, page = run(b, grant_refused=True)
    check("permission refused: stops before the app code", "Insufficient privileges" in text(page) and len(ms.deployments) == 1 and not ms.rows, text(page))
    ms, page = run(b, mail_refused=True)
    check("a mailbox that cannot be read is not reported as installed", "Access is denied" in text(page) and not ms.rows, text(page))
    ms, page = run(b, fail_code="Broken on purpose")
    check("failed code install is shown and can be sent again", "Broken on purpose" in text(page) and not ms.rows and len(ms.deployments) == 1, text(page))
    ms.o.pop("fail_code")
    page.evaluate("window.sent = []")
    install(page, "#step-progress button")
    check("continuing repeats the code install", "Installed" in text(page) and len(ms.deployments) == 2, text(page))


def tampering(b):
    for name, o in {"foreign identity": {"principal": "someone-else"},
                    "app outside its resource group": {"outputs": {"functionAppResourceId": "/subscriptions/x/other"}}}.items():
        ms, page = run(b, **o)
        check(f"{name}: no permission is given", "cannot be trusted" in text(page) and not ms.assignments and not ms.site_permissions, text(page))

    good = {"siteUrl": {"value": SITE}, "packageUri": {"value": CONFIG["packageUrl"]}, "installerOrigin": {"value": ORIGIN}}
    saved = {"subscriptionId": SUB, "resourceGroup": "rg-planted", "deploymentName": "invproc-20260101000000", "startedAt": 0}
    for name, change in {"another template": {"uri": "https://evil/x.json"},
                         "another site": {"parameters": {**good, "siteUrl": {"value": "https://contoso.sharepoint.com/sites/Other"}}},
                         "other app code": {"parameters": {**good, "packageUri": {"value": "https://evil/app.zip"}}},
                         "another setup page": {"parameters": {**good, "installerOrigin": {"value": "https://evil"}}}}.items():
        ms = Microsoft()
        ms.deployments[saved["deploymentName"]] = {"rg": "rg-planted", "uri": CONFIG["templateUrl"], "parameters": good, **change}
        page = open_page(b, ms)
        page.evaluate(f"localStorage.setItem('{RESUME}', {json.dumps(json.dumps(saved))})")
        sign_in(page)
        install(page, "#resume")
        check(f"planted install with {name}: no permission is given", "cannot be trusted" in text(page) and not ms.writes, (text(page), ms.writes))
    for bad in ({"resourceGroup": "../x"}, {"deploymentName": "x"}, {"subscriptionId": "x"}):
        page = open_page(b, Microsoft())
        page.evaluate(f"localStorage.setItem('{RESUME}', {json.dumps(json.dumps({**saved, **bad}))})")
        sign_in(page)
        check(f"damaged saved install {list(bad)[0]}: not offered", not page.is_visible("#resume"))

    page = open_page(b, Microsoft(), width=390, height=844)
    shot(page, "7-phone-signin")
    sign_in(page)
    shot(page, "8-phone-choose")
    check("no sideways scrolling on a phone", page.evaluate("document.documentElement.scrollWidth <= innerWidth"))
    frame = b.new_page()
    frame.goto(BASE + "installer.css")
    frame.set_content(f'<iframe src="{BASE}?site={SITE}&tenant={TENANT}"></iframe>')
    frame.wait_for_timeout(700)
    check("refuses to run inside another page", "cannot run" in frame.frames[1].inner_text("#message"))


with sync_playwright() as p:
    browser = p.chromium.launch(channel="msedge")
    for part in (normal, resume, refusals, tampering):
        part(browser)
    print(f"\n{sum(results)} of {len(results)} passed", flush=True)
    browser.close()
sys.exit(not all(results))
