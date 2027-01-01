export interface DocIntelResult {
  contentText: string;
  hasHandwrittenStyles: boolean;
  fields: Record<string, { value: unknown; confidence?: number; content?: string }>;
  overallConfidence: number;
}

/**
 * Calls Azure AI Document Intelligence (prebuilt-invoice, REST API 2024-11-30)
 * on either a PDF or an image (PNG/JPG/WEBP/TIFF).
 * Returns null if DOCINTEL_ENDPOINT / DOCINTEL_KEY are not configured.
 */
export async function analyzeWithDocumentIntelligence(
  buffer: Buffer,
  mimeType: string
): Promise<DocIntelResult | null> {
  const endpoint = (process.env.DOCINTEL_ENDPOINT || "").replace(/\/+$/, "");
  const key = process.env.DOCINTEL_KEY || "";

  if (!endpoint || !key) {
    return null;
  }

  const analyzeUrl = `${endpoint}/documentintelligence/documentModels/prebuilt-invoice:analyze?api-version=2024-11-30`;
  const submitRes = await fetch(analyzeUrl, {
    method: "POST",
    headers: {
      "Ocp-Apim-Subscription-Key": key,
      "Content-Type": mimeType,
    },
    body: new Uint8Array(buffer),
  });

  if (submitRes.status !== 202) {
    const errText = await submitRes.text();
    throw new Error(`Document Intelligence submit failed (${submitRes.status}): ${errText}`);
  }

  const opLocation = submitRes.headers.get("operation-location");
  if (!opLocation) {
    throw new Error("Document Intelligence did not return operation-location header.");
  }

  // Poll until succeeded/failed (up to ~45s)
  for (let attempt = 0; attempt < 30; attempt++) {
    await new Promise((r) => setTimeout(r, 1500));
    const pollRes = await fetch(opLocation, {
      headers: { "Ocp-Apim-Subscription-Key": key },
    });
    if (!pollRes.ok) {
      throw new Error(`Document Intelligence poll failed (${pollRes.status}): ${await pollRes.text()}`);
    }
    const payload = (await pollRes.json()) as {
      status: string;
      error?: { message?: string };
      analyzeResult?: {
        content?: string;
        styles?: Array<{ isHandwritten?: boolean; confidence?: number }>;
        documents?: Array<{
          confidence?: number;
          fields?: Record<
            string,
            {
              valueString?: string;
              valueNumber?: number;
              valueDate?: string;
              valueCurrency?: { amount?: number; currencyCode?: string; currencySymbol?: string };
              valueArray?: unknown[];
              content?: string;
              confidence?: number;
            }
          >;
        }>;
      };
    };

    if (payload.status === "failed") {
      throw new Error(`Document Intelligence analysis failed: ${payload.error?.message || "unknown error"}`);
    }

    if (payload.status === "succeeded" && payload.analyzeResult) {
      const ar = payload.analyzeResult;
      const doc = ar.documents?.[0];
      const rawFields = doc?.fields || {};
      const simplified: DocIntelResult["fields"] = {};

      for (const [k, v] of Object.entries(rawFields)) {
        const val =
          v.valueString ??
          v.valueDate ??
          v.valueNumber ??
          (v.valueCurrency ? `${v.valueCurrency.amount} ${v.valueCurrency.currencyCode || v.valueCurrency.currencySymbol || ""}`.trim() : undefined) ??
          v.content;
        simplified[k] = {
          value: val,
          confidence: v.confidence !== undefined ? Math.round(v.confidence * 100) : undefined,
          content: v.content,
        };
      }

      const hasHandwrittenStyles = (ar.styles || []).some(
        (s) => s.isHandwritten === true && (s.confidence ?? 1) >= 0.5
      );

      return {
        contentText: (ar.content || "").trim(),
        hasHandwrittenStyles,
        fields: simplified,
        overallConfidence: doc?.confidence !== undefined ? Math.round(doc.confidence * 100) : 80,
      };
    }
  }

  throw new Error("Document Intelligence analysis timed out.");
}
