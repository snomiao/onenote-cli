#!/bin/sh
# Makes a case's package (package.sh) one that was installed globally: what it
# depends on lies beside it in node_modules, not inside it. yargs, which looks
# for the package from where it lies itself, is a copy there and no link.
#
# For a case whose ONENOTE_CLI_PACKAGE_ROOT is …/node_modules/onenote-cli. A
# --handback run points it at its own stand-in package, which stays as it is.
set -eu
root=${ONENOTE_CLI_PACKAGE_ROOT:?}
case "$root" in
  */rustify-parity-*/node_modules/onenote-cli) ;;
  *) exit 0 ;;
esac
repo=$(cd "$(dirname "$0")/../.." && pwd)
rm "$root/node_modules"
for module in "$repo"/node_modules/*; do
  case "$module" in
    */yargs) cp -R "$module" "${root%/*}/yargs" ;;
    *) ln -s "$module" "${root%/*}/${module##*/}" ;;
  esac
done
