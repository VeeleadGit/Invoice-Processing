// Invoice Processing: the installer's own fields and what it saves in SharePoint.

export const defaultRegion = "southindia";

const MODELS = [
  { value: "gpt-4.1-mini|2025-04-14", label: "gpt-4.1-mini (tested; retires 14 April 2027)" },
  { value: "gpt-5-mini|2025-08-07", label: "gpt-5-mini (not yet tested)" },
  { value: "gpt-5.4-mini|2026-03-17", label: "gpt-5.4-mini (not yet tested)" },
];
let current = null;

export async function renderChoices({ arm, subscriptionId, region }, box) {
  box.replaceChildren();
  const name = field(box, "Short name for the Azure resources (3-10 lowercase letters or digits)", "input");
  name.value = "invproc";
  const environment = field(box, "Business Central environment", "input");
  environment.value = "Sandbox";
  const company = field(box, "Business Central company name, exactly as shown there", "input");
  const model = field(box, "AI model (only models with free quota in this region are listed)", "select");

  const usages = await arm("GET",
    `/subscriptions/${subscriptionId}/providers/Microsoft.CognitiveServices/locations/${region}/usages?api-version=2024-10-01`);
  const free = new Map(usages.value.map((u) => [u.name.value, u.limit - u.currentValue]));
  for (const m of MODELS) {
    if ((free.get(`OpenAI.GlobalStandard.${m.value.split("|")[0]}`) || 0) >= 50) model.append(new Option(m.label, m.value));
  }
  if (!model.options.length) model.append(new Option("No model has free quota in this region: pick another region", ""));
  current = { name, environment, company, model };
}

export async function getParameters({ siteUrl }) {
  const appName = current.name.value.trim();
  const bcEnvironment = current.environment.value.trim();
  const bcCompanyName = current.company.value.trim();
  if (!/^[a-z0-9]{3,10}$/.test(appName)) throw new Error("The short name must be 3-10 lowercase letters or digits.");
  if (!bcEnvironment || !bcCompanyName) throw new Error("Enter the Business Central environment and company name.");
  if (!current.model.value) throw new Error("Pick a region where a model has free quota.");
  if (!/\/(sites|teams)\//i.test(siteUrl)) throw new Error("The app must be in a SharePoint site under /sites/ or /teams/.");
  const [modelName, modelVersion] = current.model.value.split("|");
  const values = { appName, siteUrl, modelName, modelVersion, bcEnvironment, bcCompanyName, installerOrigin: location.origin };
  return {
    resourceGroup: `rg-${appName}`,
    parameters: Object.fromEntries(Object.entries(values).map(([key, value]) => [key, { value }])),
  };
}

export function explainFailure(messages) {
  const all = messages.join(" ");
  if (/quota/i.test(all)) return "No model quota left in this region. Pick another model or region and install again.";
  if (/AuthorizationFailed|roleAssignments\/write/i.test(all)) return "You must be Owner of the Azure subscription.";
  if (/unusual activity/i.test(all)) return "Microsoft blocked creating Azure OpenAI in this subscription. Open an Azure support request with the tracking ID, or use another subscription.";
  return null;
}

function field(box, labelText, tag) {
  const label = document.createElement("label");
  label.textContent = labelText;
  const el = document.createElement(tag);
  label.append(el);
  box.append(label);
  return el;
}
