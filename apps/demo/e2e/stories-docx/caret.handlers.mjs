// The insertion-point contexts of keys.handlers.mjs (no selection): `<where>-<script>-start|mid|end`,
// `<where>-empty`, `link-` and `comment-start|mid|end`. Same actions and checks.
import { contexts as all } from "./keys.handlers.mjs";

export { actions, expects, open, close } from "./keys.handlers.mjs";
export const contexts = Object.fromEntries(Object.entries(all).filter(([k]) => /-(start|mid|end|empty)$/.test(k)));
