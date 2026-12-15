// The selection contexts of keys.handlers.mjs: `<where>-<script>-word|para|cross`, `link-word`,
// `comment-word`. Same actions and checks.
import { contexts as all } from "./keys.handlers.mjs";

export { actions, expects, open, close } from "./keys.handlers.mjs";
export const contexts = Object.fromEntries(Object.entries(all).filter(([k]) => /-(word|para|cross)$/.test(k)));
