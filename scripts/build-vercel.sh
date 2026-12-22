#!/usr/bin/env bash
set -euo pipefail

pnpm --dir "$(dirname "${BASH_SOURCE[0]}")/.." build
