<?php

namespace PhpOffice\PhpSpreadsheet\Calculation\LookupRef;

use PhpOffice\PhpSpreadsheet\Calculation\Functions;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ErrorValue;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ExcelError;

class Filter
{
    private static bool $lastCallUsedIfEmpty = false;

    /** @internal */
    public static function wasLastCallIfEmpty(): bool
    {
        return self::$lastCallUsedIfEmpty;
    }

    public static function filter(mixed $lookupArray, mixed $matchArray, mixed $ifEmpty = null): mixed
    {
        $hasIfEmpty = func_num_args() >= 3;
        self::$lastCallUsedIfEmpty = false;
        if (!is_array($lookupArray)) {
            return ExcelError::VALUE();
        }
        /** @var mixed[] $lookupArray */
        if ($lookupArray !== [] && !is_array(reset($lookupArray))) {
            $lookupArray = [$lookupArray];
        }
        if (!is_array($matchArray)) {
            if (is_string($matchArray) && ErrorValue::isError($matchArray, true)) {
                return $matchArray;
            }
            if (is_bool($matchArray) || is_int($matchArray) || is_float($matchArray)) {
                $firstRow = reset($lookupArray);
                $lookupCols = is_array($firstRow) ? count($firstRow) : 0;
                if (count($lookupArray) === 1 || $lookupCols === 1) {
                    $matchArray = [[$matchArray]];
                }
            }
            if (!is_array($matchArray)) {
                return ExcelError::VALUE();
            }
        } elseif ($matchArray !== [] && !is_array(reset($matchArray))) {
            $matchArray = [$matchArray];
        }

        foreach ($matchArray as $matchRow) {
            $cells = is_array($matchRow) ? $matchRow : [$matchRow];
            foreach ($cells as $matchCell) {
                if (is_string($matchCell)) {
                    if (ErrorValue::isError($matchCell, true)) {
                        return $matchCell;
                    }

                    return ExcelError::VALUE();
                }
            }
        }

        $matchArray = self::enumerateArrayKeys($matchArray);
        $lookupRows = count($lookupArray);
        $firstLookupRow = reset($lookupArray);
        $lookupCols = is_array($firstLookupRow) ? count($firstLookupRow) : 0;
        $matchRows = count($matchArray);
        $firstMatchRow = reset($matchArray);
        $matchCols = is_array($firstMatchRow) ? count($firstMatchRow) : 0;
        if (
            ($matchRows > 1 && $matchCols > 1)
            || ($matchRows === 1 && $matchCols === 1 && $lookupRows > 1 && $lookupCols > 1)
        ) {
            return ExcelError::VALUE();
        }

        $filterByRow = ($matchRows === 1 && $matchCols === 1)
            ? ($lookupRows === 1)
            : Matrix::isColumnVector($matchArray);

        $result = $filterByRow
            ? self::filterByRow($lookupArray, $matchArray)
            : self::filterByColumn($lookupArray, $matchArray);

        if (empty($result)) {
            self::$lastCallUsedIfEmpty = $hasIfEmpty;
            if (!$hasIfEmpty) {
                return ExcelError::CALC();
            }
            if ($ifEmpty === null) {
                return 0;
            }
            if (is_array($ifEmpty) && count(Functions::flattenArray($ifEmpty)) === 1 && Functions::flattenSingleValue($ifEmpty) === null) {
                return 0;
            }

            return $ifEmpty;
        }
        /** @var callable(mixed): mixed */
        $func = 'array_values';

        return array_values(array_map($func, $result));
    }

    /**
     * @param mixed[] $sortArray
     *
     * @return mixed[]
     */
    private static function enumerateArrayKeys(array $sortArray): array
    {
        array_walk(
            $sortArray,
            function (&$columns): void {
                if (is_array($columns)) {
                    $columns = array_values($columns);
                }
            }
        );

        return array_values($sortArray);
    }

    /**
     * @param mixed[] $lookupArray
     * @param mixed[] $matchArray
     *
     * @return mixed[]
     */
    private static function filterByRow(array $lookupArray, array $matchArray): array
    {
        $matchArray = array_values(array_column($matchArray, 0));

        return array_filter(
            array_values($lookupArray),
            fn ($index): bool => (bool) ($matchArray[$index] ?? null),
            ARRAY_FILTER_USE_KEY
        );
    }

    /**
     * @param mixed[] $lookupArray
     * @param mixed[] $matchArray
     *
     * @return mixed[]
     */
    private static function filterByColumn(array $lookupArray, array $matchArray): array
    {
        $lookupArray = Matrix::transpose($lookupArray);

        if (count($matchArray) === 1) {
            $matchArray = array_pop($matchArray);
        }
        /** @var mixed[] $matchArray */
        array_walk(
            $matchArray,
            function (&$value): void {
                $value = [$value];
            }
        );

        $result = self::filterByRow($lookupArray, $matchArray);

        return Matrix::transpose($result);
    }
}
