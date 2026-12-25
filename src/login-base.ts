import type { PublicClientApplication } from "@azure/msal-node";
import { homedir } from "node:os";

const LOGIN = "https://login.microsoftonline.com";

/**
 * Where Microsoft's sign-in service is.
 *
 * ONENOTE_LOGIN_BASE is for tests only. It points every request for a token,
 * and the refresh token that goes with it, at a stand-in on this machine, so
 * it is taken only in the form http://127.0.0.1:<port>, optionally followed
 * by a path (http://127.0.0.1:8080/login). Any other value is ignored and the
 * requests go to Microsoft as always. It also counts only when the home
 * directory is a parity run's: the runtime loads a `.env` file from the
 * working directory, which somebody else may have written, and the refresh
 * token must not go where that says. (A `.env` file cannot change a HOME that
 * is set.) The native binary reads it the same way (rs/src/login.rs).
 */
export function loginBase(): string {
  const base = process.env.ONENOTE_LOGIN_BASE;
  return base && /^http:\/\/127\.0\.0\.1:[0-9]{1,5}(\/[A-Za-z0-9._~-]+)*$/.test(base) && /(^|[\\/])rustify-parity-/.test(homedir())
    ? base
    : LOGIN;
}

/** In a test, makes MSAL send its requests to the stand-in; otherwise nothing. */
export function useLoginBase(pca: PublicClientApplication): void {
  const base = loginBase();
  if (base === LOGIN) return;
  const network = pca["config"].system.networkClient;
  const address = (url: string) => (url.startsWith(`${LOGIN}/`) ? base + url.slice(LOGIN.length) : url);
  const get = network.sendGetRequestAsync.bind(network);
  const post = network.sendPostRequestAsync.bind(network);
  network.sendGetRequestAsync = (url, options) => get(address(url), options);
  network.sendPostRequestAsync = (url, options) => post(address(url), options);
}
