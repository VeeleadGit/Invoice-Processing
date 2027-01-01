import { graph } from "./graph";

export interface ListItem {
  id: string;
  fields: Record<string, unknown>;
  lastModifiedBy?: { user?: { email?: string; displayName?: string } };
}

let site: string | undefined;

export async function sitePath(): Promise<string> {
  if (!site) {
    const { SP_HOSTNAME: host, SP_SITE_PATH: path } = process.env;
    if (!host || !path) throw new Error("SP_HOSTNAME and SP_SITE_PATH are not set.");
    site = `/sites/${(await graph<{ id: string }>(`/sites/${host}:${path}`)).id}`;
  }
  return site;
}

async function listPath(list: string): Promise<string> {
  return `${await sitePath()}/lists/${encodeURIComponent(list)}`;
}

/** An OData filter for one column value. Use indexed columns only. */
export const equals = (column: string, value: string): string => `fields/${column} eq '${value.replace(/'/g, "''")}'`;

export async function getItem(list: string, id: string): Promise<ListItem | undefined> {
  try {
    return await graph<ListItem>(`${await listPath(list)}/items/${encodeURIComponent(id)}?$expand=fields`);
  } catch (err) {
    if (err instanceof Error && / failed: 404 /.test(err.message)) return undefined;
    throw err;
  }
}

/** All items of a list, optionally filtered (OData, on indexed columns). */
export async function getItems(list: string, filter?: string): Promise<ListItem[]> {
  const items: ListItem[] = [];
  let next: string | undefined =
    `${await listPath(list)}/items?$expand=fields&$top=200` + (filter ? `&$filter=${encodeURIComponent(filter)}` : "");
  while (next) {
    const page: { value: ListItem[]; "@odata.nextLink"?: string } = await graph(next);
    items.push(...page.value);
    next = page["@odata.nextLink"];
  }
  return items;
}

export interface ListColumn {
  name: string;
  choice?: { choices: string[] };
  indexed?: boolean;
  enforceUniqueValues?: boolean;
}

export async function getColumns(list: string): Promise<ListColumn[]> {
  return (await graph<{ value: ListColumn[] }>(`${await listPath(list)}/columns?$top=200`)).value;
}

export async function createItem(list: string, fields: Record<string, unknown>): Promise<ListItem> {
  return graph<ListItem>(`${await listPath(list)}/items`, "POST", { fields });
}

export async function updateItem(list: string, id: string, fields: Record<string, unknown>): Promise<void> {
  await graph(`${await listPath(list)}/items/${encodeURIComponent(id)}/fields`, "PATCH", fields);
}

export async function deleteItem(list: string, id: string): Promise<void> {
  await graph(`${await listPath(list)}/items/${encodeURIComponent(id)}`, "DELETE");
}
