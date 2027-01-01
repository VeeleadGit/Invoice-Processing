import { HttpRequest } from "@azure/functions";
import { getItems, ListItem } from "./lists";
import { text } from "./values";

export interface SiteUser {
  id: string;
  email: string;
  name: string;
}

/** People known to the SharePoint site; their id is what person columns store. */
export async function siteUsers(): Promise<SiteUser[]> {
  return (await getItems("User Information List")).map((item) => ({
    id: item.id,
    email: text(item.fields.EMail).toLowerCase(),
    name: text(item.fields.Title),
  }));
}

export interface Actor extends SiteUser {
  roles: { role: string; limit?: number }[];
}

export function rolesOf(userId: string, userRoles: ListItem[]): Actor["roles"] {
  return userRoles
    .filter(({ fields }) => text(fields.UserAccountLookupId) === userId && fields.IsActive === true)
    .map(({ fields }) => ({
      role: text(fields.AppRole),
      limit: typeof fields.ApprovalLimit === "number" ? fields.ApprovalLimit : undefined,
    }));
}

/** Roles that may approve an invoice or a customer order. */
export const APPROVERS = ["AP Manager", "Finance Manager", "CFO", "Admin"];

/** Whether one of the person's roles is allowed, for an invoice of this amount. */
export function mayAct(actor: Actor, allowed: string[], amount = 0): boolean {
  return actor.roles.some(({ role, limit }) => allowed.includes(role) && (limit === undefined || amount <= limit));
}

/**
 * Who is calling. With App Service sign-in switched on, the platform sets the name header and a caller cannot fake
 * it. Before that exists, ALLOW_TEST_ACTOR=true (development only) takes the name from the request.
 */
export async function findActor(req: HttpRequest, claimed: unknown): Promise<Actor | undefined> {
  let email = "";
  if (process.env.WEBSITE_AUTH_ENABLED === "True") email = text(req.headers.get("x-ms-client-principal-name"));
  else if (process.env.ALLOW_TEST_ACTOR === "true") email = text(claimed);
  if (!email) return undefined;
  const user = (await siteUsers()).find((candidate) => candidate.email === email.toLowerCase());
  if (!user) return undefined;
  return { ...user, roles: rolesOf(user.id, await getItems("UserRoles")) };
}
