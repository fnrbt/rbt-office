#!/usr/bin/env bash
set -euo pipefail

if [[ $# -ne 2 ]]; then
  echo "usage: $0 <version> <output-directory>" >&2
  exit 2
fi
version=$1
mkdir -p "$2"
out=$(cd "$2" && pwd)
repo=$(cd "$(dirname "$0")/.." && pwd)
work=$(mktemp -d)
trap 'rm -rf "$work"' EXIT
for app in word spreadsheet; do
  case $app in
    word) project=word-wisp/Rbt.WordWisp.fsproj ;;
    spreadsheet) project=spreadsheet-wisp/Rbt.SpreadsheetWisp.fsproj ;;
  esac
  name="rbt-$app-$version-linux-x64"
  mkdir -p "$work/$name"
  dotnet publish "$repo/$project" -c Release -r linux-x64 --self-contained false -o "$work/$name"
  cp "$repo/LICENSE" "$work/$name/LICENSE"
  tar -C "$work" -czf "$out/$name.tar.gz" "$name"
  rm -rf "$work/$name"
done
