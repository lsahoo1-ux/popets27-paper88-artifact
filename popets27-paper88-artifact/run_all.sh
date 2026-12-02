#!/bin/sh
# Runs the full evaluation: environment check, then the recomputation of counts.
set -e
cd "$(dirname "$0")"
python3 scripts/check_environment.py
python3 scripts/reproduce_claims.py
