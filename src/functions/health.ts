import { app, HttpRequest, HttpResponseInit } from "@azure/functions";
import { version } from "../../package.json";

export async function healthHandler(_req: HttpRequest): Promise<HttpResponseInit> {
  return {
    status: 200,
    jsonBody: {
      status: "ok",
      service: "invoice-processor-starter",
      version,
      timestamp: new Date().toISOString(),
    },
  };
}

app.http("health", {
  methods: ["GET"],
  authLevel: "anonymous",
  route: "health",
  handler: healthHandler,
});
