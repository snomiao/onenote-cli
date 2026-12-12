/**
 * Where Microsoft Graph is.
 *
 * ONENOTE_GRAPH_BASE is for tests only. It points every Graph request, and
 * the token that goes with it, at a stand-in on this machine, so it is taken
 * only in the form http://127.0.0.1:<port>, optionally followed by a path
 * (http://127.0.0.1:8080/v1.0). Any other value is ignored and the requests
 * go to Microsoft Graph as always. The native binary reads it the same way
 * (rs/src/graph.rs).
 */
export function graphBase(): string {
  const base = process.env.ONENOTE_GRAPH_BASE;
  return base && /^http:\/\/127\.0\.0\.1:[0-9]{1,5}(\/[A-Za-z0-9._~-]+)*$/.test(base)
    ? base
    : "https://graph.microsoft.com/v1.0";
}
