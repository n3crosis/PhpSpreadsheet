<?php

namespace PhpOffice\PhpSpreadsheet\Calculation\LookupRef;

use PhpOffice\PhpSpreadsheet\Calculation\ArrayEnabled;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ExcelError;

class Selection
{
    use ArrayEnabled;

    /**
     * CHOOSE.
     *
     * Uses lookup_value to return a value from the list of value arguments.
     * Use CHOOSE to select one of up to 254 values based on the lookup_value.
     *
     * Excel Function:
     *        =CHOOSE(index_num, value1, [value2], ...)
     *
     * @param mixed $chosenEntry The entry to select from the list (indexed from 1)
     * @param mixed ...$chooseArgs Data values
     *
     * @return mixed The selected value
     */
    public static function choose(mixed $chosenEntry, mixed ...$chooseArgs): mixed
    {
        if (is_array($chosenEntry)) {
            if (count($chosenEntry) === 1) {
                $firstRow = reset($chosenEntry);
                if (is_array($firstRow) && count($firstRow) === 1 && !is_array(reset($firstRow))) {
                    $chosenEntry = reset($firstRow);
                }
            }
            if (is_array($chosenEntry)) {
                return self::evaluateArrayArgumentsSubset([self::class, __FUNCTION__], 1, $chosenEntry, ...$chooseArgs);
            }
        }

        $entryCount = count($chooseArgs) - 1;

        if (!is_numeric($chosenEntry)) {
            return ExcelError::VALUE();
        }
        $floatEntry = floor((float) $chosenEntry) - 1.0;
        if (!is_finite($floatEntry) || $floatEntry < 0.0 || $floatEntry > (float) $entryCount) {
            return ExcelError::VALUE();
        }
        $chosenEntry = (int) $floatEntry;

        $selected = $chooseArgs[$chosenEntry];
        if (is_array($selected)) {
            $reindexed = [];
            foreach ($selected as $row) {
                $reindexed[] = is_array($row) ? array_values($row) : $row;
            }

            return $reindexed;
        }

        return $selected;
    }
}
