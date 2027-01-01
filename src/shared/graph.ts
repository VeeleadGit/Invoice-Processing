import { ClientSecretCredential, DefaultAzureCredential, TokenCredential } from "@azure/identity";

let credential: TokenCredential | undefined;

/** Managed identity in Azure; GRAPH_* settings (app registration) for local and cross-tenant testing. */
function getCredential(): TokenCredential {
  const { GRAPH_TENANT_ID: tenant, GRAPH_CLIENT_ID: id, GRAPH_CLIENT_SECRET: secret } = process.env;
  credential ??= tenant && id && secret ? new ClientSecretCredential(tenant, id, secret) : new DefaultAzureCredential();
  return credential;
}

/** Calls Microsoft Graph, waiting and retrying when throttled or briefly unavailable. */
export async function graph<T>(path: string, method = "GET", body?: unknown): Promise<T> {
  const res = await send(path, method, body);
  return (res.status === 204 ? undefined : await res.json()) as T;
}

/** A file's content. */
export async function graphBytes(path: string): Promise<Buffer> {
  return Buffer.from(await (await send(path, "GET")).arrayBuffer());
}

/** A Buffer body is uploaded as it is; anything else is sent as JSON. */
async function send(path: string, method: string, body?: unknown): Promise<Response> {
  const token = await getCredential().getToken("https://graph.microsoft.com/.default");
  if (!token) throw new Error("Could not get a Microsoft Graph token.");
  for (let attempt = 1; ; attempt++) {
    const res = await fetch(path.startsWith("https://") ? path : `https://graph.microsoft.com/v1.0${path}`, {
      method,
      headers: {
        Authorization: `Bearer ${token.token}`,
        "Content-Type": Buffer.isBuffer(body) ? "application/octet-stream" : "application/json",
      },
      body: body === undefined ? undefined : Buffer.isBuffer(body) ? new Uint8Array(body) : JSON.stringify(body),
    });
    // A failed POST may still have created something, so only throttling (429) is safe to repeat for it.
    const retry = res.status === 429 || (res.status >= 500 && method !== "POST");
    if (retry && attempt < 4) {
      const seconds = Number(res.headers.get("retry-after")) || attempt * 2;
      await new Promise((resolve) => setTimeout(resolve, seconds * 1000));
      continue;
    }
    if (!res.ok) throw new Error(`Graph ${method} ${path} failed: ${res.status} ${await res.text()}`);
    return res;
  }
}
