#!/usr/bin/env bash
# Fetch the ABCD dataset files (MIT license, github.com/asappresearch/abcd) into this folder.
cd "$(dirname "$0")"
for f in abcd_v1.1.json.gz guidelines.json ontology.json utterances.json kb.json; do
  [ -f "$f" ] || curl -sL -o "$f" "https://github.com/asappresearch/abcd/raw/master/data/$f"
done
ls -la
