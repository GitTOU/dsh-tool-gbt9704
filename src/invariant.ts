/**
 * Package-owned invariant companion for `@deepseek-ai/dsh-tool-gbt9704`.
 * @module @deepseek-ai/dsh-tool-gbt9704/invariant
 */

/* jscpd:ignore-start */
import type { Context } from '@deepseek-ai/cordis'
import type { InvariantInstaller } from '@deepseek-ai/dsh-invariants'

const PACKAGE_NAME = '@deepseek-ai/dsh-tool-gbt9704'

/** Cordis companion plugin name. */
export const name = 'tool-gbt9704-invariant'
/** Service required before the companion can reserve package ownership. */
export const inject = ['invariants']

/**
 * No runtime invariant: the tool's conversion is a pure path-in/path-out file
 * transformation; it writes no session events, so there is no durable stream
 * relation for this package to own.
 */
const install: InvariantInstaller = () => {}

/**
 * Register this package's invariant companion.
 * @param ctx - Cordis context carrying the invariant service.
 * @returns the installed registration's disposer after setup succeeds.
 */
export const apply = (ctx: Context): Promise<() => void> =>
  Promise.resolve(ctx.invariants.register(PACKAGE_NAME, install))
/* jscpd:ignore-end */
