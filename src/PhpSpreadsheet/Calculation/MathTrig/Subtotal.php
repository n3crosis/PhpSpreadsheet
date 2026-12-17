<?php

namespace PhpOffice\PhpSpreadsheet\Calculation\MathTrig;

use PhpOffice\PhpSpreadsheet\Calculation\Exception;
use PhpOffice\PhpSpreadsheet\Calculation\Functions;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ErrorValue;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ExcelError;
use PhpOffice\PhpSpreadsheet\Calculation\Statistical;
use PhpOffice\PhpSpreadsheet\Cell\Cell;
use PhpOffice\PhpSpreadsheet\Cell\DataType;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;

class Subtotal
{
    /**
     * Resolve the target worksheet, row, and column encoded in a flattened SUBTOTAL argument key.
     * Cross-sheet references are prefixed with a bracketed worksheet title (`0.[Sheet].3.A`),
     * while local references use `0.3.A`.
     *
     * @return array{?Worksheet, string, string}
     */
    private static function resolveTargetCell(Worksheet $defaultWorksheet, int|string $index): array
    {
        $indexString = (string) $index;
        if (preg_match('/^\d+\.\[([^\[\]]+)\]\.(\d+)\.([A-Z]+)(?:#\d+)?$/i', $indexString, $matches) === 1) {
            return [$defaultWorksheet->getParent()?->getSheetByName($matches[1]), $matches[2], $matches[3]];
        }

        $explodeArray = explode('.', $indexString);
        $column = $explodeArray[2] ?? '';
        if (str_contains($column, '#')) {
            $column = explode('#', $column, 2)[0];
        }

        return [$defaultWorksheet, $explodeArray[1] ?? '', $column];
    }

    /**
     * @param mixed[] $args
     *
     * @return mixed[]
     */
    protected static function filterHiddenArgs(Cell $cellReference, array $args): array
    {
        $worksheet = $cellReference->getWorksheet();

        return array_filter(
            $args,
            function ($index) use ($worksheet): bool {
                [$targetWorksheet, $row] = self::resolveTargetCell($worksheet, $index);
                if (!is_numeric($row) || $targetWorksheet === null) {
                    return true;
                }

                return $targetWorksheet->getRowDimension((int) $row)->getVisible();
            },
            ARRAY_FILTER_USE_KEY
        );
    }

    /**
     * @param mixed[] $args
     *
     * @return mixed[]
     */
    protected static function filterFilteredArgs(Cell $cellReference, array $args): array
    {
        $worksheet = $cellReference->getWorksheet();

        return array_filter(
            $args,
            function ($index) use ($worksheet): bool {
                [$targetWorksheet, $row] = self::resolveTargetCell($worksheet, $index);
                if (!is_numeric($row) || $targetWorksheet === null) {
                    return true;
                }

                return $targetWorksheet->getRowDimension((int) $row)->getVisibleAfterFilter();
            },
            ARRAY_FILTER_USE_KEY
        );
    }

    /**
     * @param mixed[] $args
     *
     * @return mixed[]
     */
    protected static function filterFormulaArgs(Cell $cellReference, array $args): array
    {
        $worksheet = $cellReference->getWorksheet();

        return array_filter(
            $args,
            function ($index) use ($worksheet): bool {
                [$targetWorksheet, $row, $column] = self::resolveTargetCell($worksheet, $index);
                $retVal = true;
                if ($targetWorksheet !== null && $column !== '' && $row !== '' && $targetWorksheet->cellExists($column . $row)) {
                    //take this cell out if it contains the SUBTOTAL or AGGREGATE functions in a formula
                    $targetCell = $targetWorksheet->getCell($column . $row);
                    $isFormula = $targetCell->isFormula();
                    $cellFormula = !preg_match(
                        '/^=.*\b(SUBTOTAL|AGGREGATE)\s*\(/i',
                        $targetCell->getValueString()
                    );

                    $retVal = !$isFormula || $cellFormula;
                }

                return $retVal;
            },
            ARRAY_FILTER_USE_KEY
        );
    }

    /**
     * @var array<int, callable>
     */
    private const CALL_FUNCTIONS = [
        1 => [Statistical\Averages::class, 'average'], // 1 and 101
        [Statistical\Counts::class, 'COUNT'], // 2 and 102
        [Statistical\Counts::class, 'COUNTA'], // 3 and 103
        [Statistical\Maximum::class, 'max'], // 4 and 104
        [Statistical\Minimum::class, 'min'], // 5 and 105
        [Operations::class, 'product'], // 6 and 106
        [Statistical\StandardDeviations::class, 'STDEV'], // 7 and 107
        [Statistical\StandardDeviations::class, 'STDEVP'], // 8 and 108
        [Sum::class, 'sumErroringStrings'], // 9 and 109
        [Statistical\Variances::class, 'VAR'], // 10 and 110
        [Statistical\Variances::class, 'VARP'], // 111 and 111
    ];

    /**
     * SUBTOTAL.
     *
     * Returns a subtotal in a list or database.
     *
     * @param mixed $functionType
     *            A number 1 to 11 that specifies which function to
     *                    use in calculating subtotals within a range
     *                    list
     *            Numbers 101 to 111 shadow the functions of 1 to 11
     *                    but ignore any values in the range that are
     *                    in hidden rows
     * @param mixed[] $args A mixed data series of values
     */
    public static function evaluate(mixed $functionType, ...$args): float|int|string
    {
        /** @var Cell */
        $cellReference = array_pop($args);
        $worksheet = $cellReference->getWorksheet();
        $bArgs = Functions::flattenArrayIndexed($args);
        $aArgs = [];
        // int keys must come before string keys for PHP 8.0+
        // Otherwise, PHP thinks positional args follow keyword
        //    in the subsequent call to call_user_func_array.
        // Fortunately, order of args is unimportant to Subtotal.
        foreach ($bArgs as $key => $value) {
            if (is_int($key)) {
                $aArgs[$key] = $value;
            }
        }
        foreach ($bArgs as $key => $value) {
            if (!is_int($key)) {
                $aArgs[$key] = $value;
            }
        }

        try {
            $subtotalFloat = (float) Helpers::validateNumericNullBool($functionType);
        } catch (Exception $e) {
            return $e->getMessage();
        }
        if (!is_finite($subtotalFloat) || $subtotalFloat < 1.0 || $subtotalFloat >= 200.0) {
            return ExcelError::VALUE();
        }
        $subtotal = (int) $subtotalFloat;

        // Calculate
        if ($subtotal > 100) {
            $aArgs = self::filterHiddenArgs($cellReference, $aArgs);
            $subtotal -= 100;
        } else {
            $aArgs = self::filterFilteredArgs($cellReference, $aArgs);
        }

        $aArgs = self::filterFormulaArgs($cellReference, $aArgs);
        if (array_key_exists($subtotal, self::CALL_FUNCTIONS)) {
            if ($subtotal !== 2 && $subtotal !== 3) {
                foreach ($aArgs as $key => $value) {
                    if (is_string($value) && ErrorValue::isError($value, true)) {
                        [$targetWorksheet, $row, $column] = self::resolveTargetCell($worksheet, $key);
                        if (
                            $targetWorksheet !== null
                            && preg_match('/^[A-Z]{1,3}$/i', $column) === 1
                            && ctype_digit($row)
                            && (int) $row >= 1
                            && $targetWorksheet->cellExists($column . $row)
                        ) {
                            $dataType = $targetWorksheet->getCell($column . $row)->getDataType();
                            if (
                                $dataType === DataType::TYPE_STRING
                                || $dataType === DataType::TYPE_STRING2
                                || $dataType === DataType::TYPE_INLINE
                            ) {
                                $aArgs[$key] = '';

                                continue;
                            }
                        }

                        return $value;
                    }
                }
            }
            $call = self::CALL_FUNCTIONS[$subtotal];

            /** @var float|int|string */
            $temp = call_user_func_array($call, $aArgs);

            return $temp;
        }

        return ExcelError::VALUE();
    }
}
