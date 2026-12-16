<?php

namespace PhpOffice\PhpSpreadsheet\Calculation\LookupRef;

use PhpOffice\PhpSpreadsheet\Calculation\Functions;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ExcelError;
use PhpOffice\PhpSpreadsheet\Shared\StringHelper;

class Unique
{
    /**
     * UNIQUE
     * The UNIQUE function searches for value either from a one-row or one-column range or from an array.
     *
     * @param mixed $lookupVector The range of cells being searched
     * @param mixed $byColumn Whether the uniqueness should be determined by row (the default) or by column
     * @param mixed $exactlyOnce Whether the function should return only entries that occur just once in the list
     *
     * @return mixed The unique values from the search range
     */
    public static function unique(mixed $lookupVector, mixed $byColumn = false, mixed $exactlyOnce = false): mixed
    {
        if (!is_array($lookupVector)) {
            // Scalars are always returned "as is"
            return $lookupVector;
        }

        $byColumn = (bool) Functions::flattenSingleValue($byColumn);
        $exactlyOnce = (bool) Functions::flattenSingleValue($exactlyOnce);

        return ($byColumn === true)
            ? self::uniqueByColumn($lookupVector, $exactlyOnce)
            : self::uniqueByRow($lookupVector, $exactlyOnce);
    }

    /** @param mixed[] $lookupVector */
    private static function uniqueByRow(array $lookupVector, bool $exactlyOnce): mixed
    {
        if ($lookupVector !== [] && !is_array(reset($lookupVector))) {
            $lookupVector = [$lookupVector];
        }
        $counts = [];
        $firstRows = [];
        foreach ($lookupVector as $rawRow) {
            $row = is_array($rawRow) ? array_values($rawRow) : [$rawRow];
            $keyParts = [];
            foreach ($row as $colIdx => $cellValue) {
                if (
                    is_float($cellValue)
                    && is_finite($cellValue)
                    && floor($cellValue) === $cellValue
                    && $cellValue >= PHP_INT_MIN
                    && $cellValue < 9223372036854775808.0
                ) {
                    $row[$colIdx] = (int) $cellValue;
                }
                $part = self::scalarUniqueKey($cellValue);
                $keyParts[] = strlen($part) . ':' . $part;
            }
            $rowKey = implode('|', $keyParts);
            if (!array_key_exists($rowKey, $counts)) {
                $counts[$rowKey] = 0;
                $firstRows[$rowKey] = $row;
            }
            ++$counts[$rowKey];
        }

        if ($exactlyOnce === true) {
            $counts = self::exactlyOnceFilter($counts);
        }

        if (count($counts) === 0) {
            return ExcelError::CALC();
        }

        $result = [];
        foreach (array_keys($counts) as $key) {
            $result[] = $firstRows[$key];
        }

        return (count($result) === 1) ? array_pop($result) : $result;
    }

    /** @param mixed[] $lookupVector */
    private static function uniqueByColumn(array $lookupVector, bool $exactlyOnce): mixed
    {
        $flattenedLookupVector = Functions::flattenArray($lookupVector);

        if (count($lookupVector, COUNT_RECURSIVE) > count($flattenedLookupVector, COUNT_RECURSIVE) + 1) {
            // We're looking at a full column check (multiple rows)
            $transpose = Matrix::transpose($lookupVector);
            $result = self::uniqueByRow($transpose, $exactlyOnce);

            return (is_array($result)) ? Matrix::transpose($result) : $result;
        }

        // Preserve original scalar types (floats, ints, numeric strings, booleans) instead
        // of reconstructing results from PHP array keys.
        $counts = [];
        $firstValues = [];
        foreach ($flattenedLookupVector as $value) {
            $key = self::scalarUniqueKey($value);
            if (!array_key_exists($key, $counts)) {
                $counts[$key] = 0;
                $firstValues[$key] = $value;
            }
            ++$counts[$key];
        }

        if ($exactlyOnce === true) {
            $counts = self::exactlyOnceFilter($counts);
        }

        if (count($counts) === 0) {
            return ExcelError::CALC();
        }

        $result = [];
        foreach (array_keys($counts) as $key) {
            $result[] = $firstValues[$key];
        }

        return $result;
    }

    private static function scalarUniqueKey(mixed $value): string
    {
        if (is_int($value) || is_float($value)) {
            $floatVal = (float) $value;
            if ($floatVal === 0.0) {
                return 'N:0';
            }
            if (is_int($value) && ($floatVal >= 9223372036854775808.0 || $floatVal < -9223372036854775808.0 || (int) $floatVal !== $value)) {
                return 'I:' . $value;
            }

            return 'N:' . sprintf('%.17H', $floatVal);
        }
        if (is_bool($value)) {
            return $value ? 'B:1' : 'B:0';
        }

        return 'S:' . StringHelper::strToUpper(StringHelper::convertToString($value));
    }

    /**
     * @param mixed[] $values
     *
     * @return mixed[]
     */
    private static function exactlyOnceFilter(array $values): array
    {
        return array_filter(
            $values,
            fn ($value): bool => $value === 1
        );
    }
}
