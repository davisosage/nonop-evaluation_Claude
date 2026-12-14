#!/bin/bash
# run_nonop.sh <key> <deal dir> <model name> : fills the template, loads the deck, writes the model, then re-runs at the solved max price
set -e
cd "$(dirname "$0")/../../toolkit"
R=/mnt/skills/public/xlsx/scripts/recalc.py
key=$1; dir=../deals/$2; name="$3"
one(){ f=$dir/_filled.xlsx; cp "../Non-Op Evaluation Template.xlsx" $f
  python3 ../deals/osage-2979-co-minerals/fill_nonop.py $key $f $1 >/dev/null
  python3 strip.py $f ../prices/deck_2026-12-11_wti70.csv >/dev/null; python3 $R $f 600 >/dev/null
  python3 write_model.py $f $dir "$dir/$name" >/dev/null 2>&1; python3 $R "$dir/$name" 900 | grep -E '"total_errors"'
  rm -f $f; }
one 100000
p=$(python3 -c "import openpyxl;print(round(openpyxl.load_workbook('$dir/$name',data_only=True)['Summary']['C56'].value))")
echo "max price $p"; one $p
python3 -c "
import openpyxl;S=openpyxl.load_workbook('$dir/$name',data_only=True)['Summary']
print('price',S['C10'].value,'IRR',S['C12'].value,'MOIC',S['C13'].value,'NPV10',S['C14'].value,'payout',S['C17'].value,'max',S['C56'].value,'| \$65:',S['C58'].value,'| TC80',S['C63'].value,'|',S['C77'].value,'| ties',S['D75'].value,S['C75'].value)"
