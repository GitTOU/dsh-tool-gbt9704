//#region lib/types/invariant.js
/**
* Package-owned invariant companion for `@deepseek-ai/dsh-tool-gbt9704`.
* @module @deepseek-ai/dsh-tool-gbt9704/invariant
*/
const PACKAGE_NAME = "@deepseek-ai/dsh-tool-gbt9704";
/** Cordis companion plugin name. */
const name = "tool-gbt9704-invariant";
/** Service required before the companion can reserve package ownership. */
const inject = ["invariants"];
/**
* No runtime invariant: the tool's conversion is a pure path-in/path-out file
* transformation; it writes no session events, so there is no durable stream
* relation for this package to own.
*/
const install = () => {};
/**
* Register this package's invariant companion.
* @param ctx - Cordis context carrying the invariant service.
* @returns the installed registration's disposer after setup succeeds.
*/
const apply = (ctx) => Promise.resolve(ctx.invariants.register(PACKAGE_NAME, install));
//#endregion
export { apply, inject, name };
