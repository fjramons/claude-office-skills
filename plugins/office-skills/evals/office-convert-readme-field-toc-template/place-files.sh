#!/usr/bin/env bash
# Generates the input files into the current directory (no documents in the repo).
set -eu
"$(dirname "$0")/../_inputs/generate.sh" office-convert-readme-field-toc-template .
