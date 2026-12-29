#!/usr/bin/env bash
# demo.sh: the session recorded in assets/demo.gif
#
# Regenerate (asciinema 2.x and agg):
#   asciinema rec --cols 104 --rows 25 -c assets/demo.sh demo.cast
#   agg --theme monokai --font-size 16 --idle-time-limit 3 demo.cast assets/demo.gif

set -e
repo="$(cd "$(dirname "$0")/.." && pwd)"
work="$(mktemp -d)"
trap 'rm -rf "$work"' EXIT

(cd "$repo" && go build -o "$work/pricelist" ./examples/pricelist)
cd "$work"
export PATH="$work:$PATH"

say() { printf '\033[38;5;244m# %s\033[0m\n' "$1"; sleep 0.8; }

run() {
	printf '\033[1;32m$\033[0m '
	for ((i = 0; i < ${#1}; i++)); do
		printf '%s' "${1:i:1}"
		sleep 0.035
	done
	sleep 0.4
	echo
	eval "$1" || true
	sleep "${2:-1.8}"
}

clear
say "go-spreadsheets: a price list, its totals always those of its prices"
run "pricelist new && pricelist show" 2.5
echo
say "change a price: the results in the file are the new ones"
run "pricelist set B3 3 && pricelist show" 2.8
run "pricelist check" 1.8
echo
say "formulas made to end the program: their cells answer, it goes on"
run "pricelist hostile" 3.5
