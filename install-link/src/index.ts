// The Worker entry. It gives handle() in core.ts the real fetch, clock and id generator, and the bundled copy of AI-AUTO-SETUP.md.
import bundled from "../../AI-AUTO-SETUP.md";
import { handle, type Ctx, type Env } from "./core";

export default {
  fetch(request: Request, env: Env, ctx: Ctx): Promise<Response> {
    return handle(request, env, ctx, {
      fetch: (input, init) => fetch(input, init),
      now: () => Date.now(),
      bundled,
      newId: () => crypto.randomUUID(),
    });
  },
};
