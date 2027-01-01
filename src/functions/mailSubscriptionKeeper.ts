import { app, InvocationContext } from "@azure/functions";
import { keepSubscriptions } from "../services/subscriptions";
import { mailQueue } from "../shared/queues";

app.timer("mailSubscriptionKeeper", {
  schedule: "0 */15 * * * *",
  extraOutputs: [mailQueue],
  handler: async (_timer, context: InvocationContext) => {
    const result = await keepSubscriptions();
    if (result.catchUp.length) context.extraOutputs.set(mailQueue, result.catchUp);
    context.log(`Watching ${result.watching.join(", ") || "no mailbox"}; catching up on ${result.catchUp.length} mail(s).`);
    for (const error of result.errors) context.error(error);
  },
});
