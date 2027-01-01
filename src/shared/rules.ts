import { getItems } from "./lists";
import { text } from "./values";

/** Built-in values, used when SystemConfiguration has no row with that key. */
export const DEFAULT_RULES = {
  AI_CONFIDENCE_THRESHOLD: 70,
  PRICE_TOLERANCE_PCT: 2,
  APPROVAL_LIMIT: 500000, // above this, a Finance Manager or CFO approves
  AUTO_APPROVE_LIMIT: 0, // clean invoices up to this amount skip approval; 0 = never
  APPROVAL_SLA_HOURS: 24,
  ESCALATION_HOURS: 72,
  MAX_ATTACHMENT_MB: 20,
  DEFAULT_COST_CENTRE: "", // used when neither the invoice nor its purchase order shows one
  DEFAULT_GL_ACCOUNT: "", // Business Central account for purchases
  DEFAULT_SALES_ACCOUNT: "",
  DEFAULT_TAX_ACCOUNT: "",
};
export type Rules = typeof DEFAULT_RULES;

export async function loadRules(): Promise<Rules> {
  const rules = { ...DEFAULT_RULES };
  for (const item of await getItems("SystemConfiguration")) {
    const key = text(item.fields.Title) as keyof Rules;
    const value = text(item.fields.ConfigValue);
    if (!(key in rules) || !value) continue;
    if (typeof rules[key] === "string") Object.assign(rules, { [key]: value });
    else if (Number.isFinite(Number(value))) Object.assign(rules, { [key]: Number(value) });
  }
  return rules;
}
