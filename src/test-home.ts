import { homedir } from "node:os";

/**
 * Whether this is a parity run: the home directory is one the tests made.
 *
 * ONENOTE_GRAPH_BASE and ONENOTE_LOGIN_BASE, which send requests and the
 * tokens that go with them to a stand-in, count only there. The runtime loads
 * a `.env` file from the working directory, which somebody else may have
 * written, and a token must not go where that says. (A `.env` file cannot
 * change a HOME that is set.) The native binary asks the same
 * (`test_home` in rs/src/auth.rs).
 */
export function inTestHome(): boolean {
  return /(^|[\\/])rustify-parity-/.test(homedir());
}
