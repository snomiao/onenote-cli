#!/bin/sh
# Everything that shows the binary behaves like the TypeScript, in one go.
#
#   sh rs/parity/proof.sh <rustify's templates/parity/parity.mjs> <the onenote-cli binary>
#
# after `bun install`, on Linux, macOS or Windows (in Git Bash there). The
# CI workflow runs this on each of the three, against the binary it has just
# built for that system ($RUSTIFY_PLATFORM names the system; without it,
# `uname` does). First rs/parity.json is checked to be what rs/parity.gen.mjs
# writes, rs/parity-graph.json what rs/parity-graph.gen.mjs writes,
# rs/src/help/ what this TypeScript's yargs prints (rs/help.gen.mjs), and
# rs/src/unicode.rs, the lower case of every code point the binary answers
# from, to be what this bun says (rs/unicode.gen.mjs); then these run side
# by side (the first alone takes six minutes on Linux, and the CI job has
# thirty for all of them):
#
#   plain     every case, TypeScript against the binary
#   terminal  the same with a pseudo-terminal as standard input, output and
#             error, where the search prints colours and clickable titles
#             (rs/parity/terminal.py, python3's pty)
#   handback  the binary alone against a stand-in package, which fails unless
#             exactly the cases marked "handback" for this system reach the
#             JavaScript; then the same on a pseudo-terminal
#   graph     the commands that talk to Microsoft Graph, those that change
#             something among them, and what yargs answers: TypeScript against
#             the binary, both talking to a stand-in for Graph and for the
#             sign-in service on 127.0.0.1 with a made-up sign-in
#             (rs/parity-graph.gen.mjs, rs/parity/graph.mjs), which writes
#             down every request; nothing reaches Microsoft
#   graph-terminal
#             the same on a pseudo-terminal
#   graph-handback
#             the binary alone for those, against the stand-in package, on
#             pipes and on a pseudo-terminal
#   refresh   that no refresh token is lost: commands side by side, killed,
#             with a full disk, before and after the TypeScript
#             (rs/parity/refresh.mjs)
#   login     `auth login` played through on both, with a stand-in for the
#             sign-in service and for the browser: what is printed, asked and
#             saved, and which redirects are refused (rs/parity/login.mjs)
#   sync      `sync`, `reindex` and the searches that sync first or read the
#             section files, on both, with stand-ins for Graph and for
#             OneDrive and generated section files; each goes on from the
#             other's files, a sync is killed at any moment, and one runs on
#             a terminal (rs/parity/sync.mjs)
#   zones     `cargo test` in rs/: the unit tests, among them the one that
#             compares every time zone the binary reads with the runtime's
#             own time zone database, for 1970 to 2099 (rs/src/time.rs), and
#             the one that holds the binary's lower case of every code point
#             against the runtime's (rs/src/js.rs), and one that reads twenty
#             thousand made-up command lines as the TypeScript's own yargs
#             does (rs/src/args.rs). This one builds the crate
#             again, from the same sources and Cargo.lock, with the toolchain
#             at hand; it does not run the binary named above.
#
# On Windows, where this runs in Git Bash:
#   - There is no pseudo-terminal (python's pty is for Linux and macOS, and
#     the parity runner has none there either), so `terminal`,
#     `graph-terminal` and the terminal halves of `handback` and
#     `graph-handback` are left out; the binary hands every command on a
#     Windows console back anyway (rs/src/main.rs, machine).
#   - `sync` is left out: SQLite is not compiled in there, and all of it is
#     handed back.
#   - Nor is there a time zone to compare: the search, which alone reads
#     one, is not compiled for Windows, and with it rs/src/time.rs. So there
#     `cargo test` runs as `unit`, the unit tests of what is compiled.
#   - The TypeScript is started by rs/parity/ts.py instead of ts.sh: Git
#     Bash's sh would drop TZ on the way to bun.
#   - Every program a case starts takes a tenth of a second or more to start,
#     so a case takes seconds. `plain` and `handback` therefore run in lanes,
#     side by side, each lane taking every fourth (every second) group of
#     cases that rs/parity.gen.mjs --groups names, one run of the parity
#     runner per group; `graph` runs in three lanes, each taking every third
#     case of rs/parity-graph.json, and `graph-handback` in two.
#
# Each writes to a file. At the end one line is printed for each that
# passed (and how many cases were skipped on this system), and all of what a
# failed one wrote. The exit code is 0 only when all of them passed.
set -u
usage="usage: proof.sh <parity.mjs> <binary>"
absolute() {
  case "$1" in
    /* | [A-Za-z]:[\\/]*) printf '%s\n' "$1" ;;
    *) printf '%s/%s\n' "$here" "$1" ;;
  esac
}
# In Git Bash `pwd -W` gives the directory as Windows programs (node, the
# binary) read it.
here=$(pwd -W 2> /dev/null || pwd)
runner=$(absolute "${1:?$usage}")
binary=$(absolute "${2:?$usage}")
cd "$(dirname "$0")/../.." || exit 1

platform=${RUSTIFY_PLATFORM:-}
if [ -z "$platform" ]; then
  case "$(uname -s)" in
    Linux) platform=linux ;;
    Darwin) platform=darwin ;;
    MINGW* | MSYS* | CYGWIN*) platform=win32 ;;
    *) platform=$(uname -s) ;;
  esac
fi
case "$platform" in
  win32*) runs="plain0 plain1 plain2 plain3 handback0 handback1 graph0 graph1 graph2 graph-handback0 graph-handback1 refresh login unit" ts="python -I rs/parity/ts.py" terminal=no ;;
  *) runs="plain terminal handback graph graph-terminal graph-handback refresh login sync zones" ts="sh rs/parity/ts.sh" terminal=yes ;;
esac
# The Graph cases: both sides behind the stand-in for Graph.
graph="node rs/parity/graph.mjs"

node rs/parity.gen.mjs --check || exit 1
node rs/parity-graph.gen.mjs --check || exit 1
node rs/help.gen.mjs --check || exit 1
bun rs/unicode.gen.mjs --check || exit 1

# In $TMPDIR, which macOS's mktemp passes over without a template.
logs=$(mktemp -d "${TMPDIR:-/tmp}/onenote-proof.XXXXXX")
start() {
  name=$1
  shift
  (
    "$@" > "$logs/$name.log" 2>&1
    echo $? > "$logs/$name.exit"
  ) &
}
handback() {
  node "$runner" --cases rs/parity.json --rs "$binary" --handback ONENOTE_CLI_PACKAGE_ROOT=src/index.ts || return
  node "$runner" --cases rs/parity.json --rs "python3 rs/parity/terminal.py $binary" --handback ONENOTE_CLI_PACKAGE_ROOT=src/index.ts
}
graph_handback() {
  node "$runner" --cases rs/parity-graph.json --rs "$graph $binary" --handback ONENOTE_CLI_PACKAGE_ROOT=src/index.ts || return
  [ "$terminal" = no ] || node "$runner" --cases rs/parity-graph.json --rs "python3 rs/parity/terminal.py $graph $binary" --handback ONENOTE_CLI_PACKAGE_ROOT=src/index.ts
}
# graph_lane <number> <of how many> <runner options...>: every so-manyth
# case of rs/parity-graph.json, from a cases file of their own (in the logs
# directory, named as Windows programs read it).
graph_lane() {
  number=$1 lanes=$2
  shift 2
  node -e 'const spec = JSON.parse(require("fs").readFileSync(process.argv[1], "utf8")); spec.cases = spec.cases.filter((_, i) => i % Number(process.argv[3]) === Number(process.argv[2])); process.stdout.write(JSON.stringify(spec));' rs/parity-graph.json "$number" "$lanes" > "$logs/graph$number-$lanes.json" || return
  node "$runner" --cases "$(cd "$logs" && (pwd -W 2> /dev/null || pwd))/graph$number-$lanes.json" "$@"
}
node rs/parity.gen.mjs --groups > "$logs/groups" 2> /dev/null || exit 1
# lane <number> <of how many> <runner options...>: the runner once for each
# of those groups, in turn.
lane() {
  number=$1 lanes=$2
  shift 2
  code=0 at=0
  while IFS= read -r group; do
    if [ $((at % lanes)) = "$number" ]; then
      node "$runner" --cases rs/parity.json --filter "$group" "$@" || code=1
    fi
    at=$((at + 1))
  done < "$logs/groups"
  return $code
}
for name in $runs; do
  case $name in
    plain) start plain node "$runner" --cases rs/parity.json --ts "$ts" --rs "$binary" ;;
    plain[0-9]) start "$name" lane "${name#plain}" 4 --ts "$ts" --rs "$binary" ;;
    terminal) start terminal node "$runner" --cases rs/parity.json --ts "python3 rs/parity/terminal.py $ts" --rs "python3 rs/parity/terminal.py $binary" ;;
    handback) start handback handback ;;
    handback[0-9]) start "$name" lane "${name#handback}" 2 --rs "$binary" --handback ONENOTE_CLI_PACKAGE_ROOT=src/index.ts ;;
    graph) start graph node "$runner" --cases rs/parity-graph.json --ts "$graph $ts" --rs "$graph $binary" ;;
    graph[0-9]) start "$name" graph_lane "${name#graph}" 3 --ts "$graph $ts" --rs "$graph $binary" ;;
    graph-terminal) start graph-terminal node "$runner" --cases rs/parity-graph.json --ts "python3 rs/parity/terminal.py $graph $ts" --rs "python3 rs/parity/terminal.py $graph $binary" ;;
    graph-handback) start graph-handback graph_handback ;;
    refresh) start refresh node rs/parity/refresh.mjs "$binary" ;;
    login) start login node rs/parity/login.mjs "$binary" ;;
    sync) start sync node rs/parity/sync.mjs "$binary" ;;
    graph-handback[0-9]) start "$name" graph_lane "${name#graph-handback}" 2 --rs "$graph $binary" --handback ONENOTE_CLI_PACKAGE_ROOT=src/index.ts ;;
    zones | unit) start "$name" cargo test --locked --manifest-path rs/Cargo.toml -- --nocapture ;;
  esac
done
wait

echo "proof on $platform: $runs"
failed=0
for name in $runs; do
  code=$(cat "$logs/$name.exit" 2> /dev/null || echo "no exit code")
  if [ "$code" = 0 ]; then
    grep -E 'case\(s\)|sign-in test|sync test|^test result|answers compared' "$logs/$name.log" | sed "s/^/$name: /"
  else
    echo "$name: FAILED ($code)"
    cat "$logs/$name.log"
    failed=1
  fi
done
rm -rf "$logs"
exit $failed
