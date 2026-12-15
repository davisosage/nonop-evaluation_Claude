#!/bin/bash
# run_pdp.sh slug "Model name.xlsx" ... : pdp_fit, write_pdp, recalc, engine tie
cd "$(dirname "$0")/../../toolkit"
R=/mnt/skills/public/xlsx/scripts/recalc.py
while [ $# -gt 1 ]; do d=$1; n="$2"; shift 2
  echo "=== $d"
  python3 pdp_fit.py ../deals/$d 2>&1 | tail -2
  python3 write_pdp.py ../deals/$d "../deals/$d/$n" 2>&1 | grep -v Deprec | tail -2
  python3 $R "../deals/$d/$n" 1200 | grep total_errors
  python3 pdp_engine.py "../deals/$d/$n" 2>&1 | tail -1
  python3 -c "
import openpyxl;S=openpyxl.load_workbook('../deals/$d/$n',data_only=True)['Summary']
print('C45',S['C45'].value,'| price',S['C11'].value,'| max20',[S.cell(r,3).value for r in range(4,60) if S.cell(r,2).value and 'Max price' in str(S.cell(r,2).value)][:2])"
done
