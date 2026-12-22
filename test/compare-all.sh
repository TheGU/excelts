#!/bin/sh
# Run from the repository root after npm run build. Only the isolated ExcelJS
# installation is needed for the runtime comparisons and these two inventories.
set -eu
reference=${1:?Pass the isolated ExcelJS prefix}
for suite in test/compare.mjs test/compare-*.mjs; do
  echo "Running $suite"
  case "${suite#test/compare-}" in
    workbook-examples.mjs|row-examples.mjs|insert-examples.mjs|validation-examples.mjs|cell-examples.mjs|value-examples.mjs|cell-display.mjs|csv-examples.mjs|csv-values.mjs|csv-dates.mjs|csv-repeated-dates.mjs|csv-weekdays.mjs|csv-literal-tokens.mjs|csv-output-options.mjs|csv-conversion-order.mjs|zip-times.mjs)
      for zone in UTC America/New_York Asia/Kathmandu; do
        TZ="$zone" node "$suite" "$reference"
      done
      ;;
    *) node "$suite" "$reference" ;;
  esac
done
CHECK_INVENTORY=1 node test/runtime-inventory.mjs "$reference"
CHECK_INVENTORY=1 node test/workflow-inventory.mjs "$reference"
