import { decodeFrames, encodeFrame } from "@zhyx91/docwen-machine-client";
import type { InputHandle, Owner, PlanInput, Session, Stage } from "@zhyx91/docwen-machine-client";

declare const owner: Owner;
declare const session: Session;
declare const stage: Stage;
declare const input: InputHandle;
declare const request: PlanInput;

for await (const message of decodeFrames(owner.stdout)) {
  // @ts-expect-error JSON input is immutable
  message.id = 42;
  await owner.write(encodeFrame(message));
}

const discovery = await session.query("capability/list", {});
// @ts-expect-error no raw execute request
await session.query("task/execute", {});
// @ts-expect-error input handle is required
await session.query("file/inspect", {});
await session.query("file/inspect", { input });
// @ts-expect-error slot collection is readonly
discovery.capabilities[0]!.input_shape.slots.pop();

const result = await session.query("resource/list", { kind: "templates" });
if (result.kind === "templates") {
  const isDefault: boolean = result.resources[0]!.is_default;
  void isDefault;
}
const plan = await session.plan(request, stage);
// @ts-expect-error approval must be explicit
await session.execute(plan);
const completed = await session.execute(plan, "confirmed");
// @ts-expect-error artifact metadata cannot be reassigned
completed.bundle.artifacts[0]!.sha256 = "changed";
// @ts-expect-error host captures cannot be injected through this map
completed.captures.clear();
