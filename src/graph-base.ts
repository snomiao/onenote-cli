import { inTestHome } from "./test-home";

const GRAPH = "https://graph.microsoft.com/v1.0";

/**
 * Where Microsoft Graph is.
 *
 * ONENOTE_GRAPH_BASE is for tests only. It points every Graph request, and
 * the token that goes with it, at a stand-in on this machine, so it is taken
 * only in the form http://127.0.0.1:<port>, optionally followed by a path
 * (http://127.0.0.1:8080/v1.0). Any other value is ignored and the requests
 * go to Microsoft Graph as always. It also counts only when the home
 * directory is a parity run's (`inTestHome`). The native binary reads it the
 * same way (rs/src/graph.rs).
 */
export function graphBase(): string {
  const base = process.env.ONENOTE_GRAPH_BASE;
  return base && /^http:\/\/127\.0\.0\.1:[0-9]{1,5}(\/[A-Za-z0-9._~-]+)*$/.test(base) && inTestHome()
    ? base
    : GRAPH;
}

/**
 * An address on Microsoft Graph as it is to be asked for: a next page, a copy
 * operation or a media file that Graph itself named. The same address, except
 * in a test: with ONENOTE_GRAPH_BASE set, it is the stand-in's.
 */
export function graphAddress(url: string): string {
  const base = graphBase();
  return base !== GRAPH && url.startsWith(`${GRAPH}/`) ? base + url.slice(GRAPH.length) : url;
}
