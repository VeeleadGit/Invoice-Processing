export const text = (value: unknown): string => String(value ?? "").trim();

/** A SharePoint person or lookup column is written through its "<Name>LookupId" field. */
export const lookupId = (value: unknown): number | null => (text(value) ? Number(value) : null);
