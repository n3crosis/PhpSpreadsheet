<?php

namespace PhpOffice\PhpSpreadsheet\Calculation\LookupRef;

use PhpOffice\PhpSpreadsheet\Calculation\ArrayEnabled;
use PhpOffice\PhpSpreadsheet\Calculation\Exception;
use PhpOffice\PhpSpreadsheet\Calculation\Functions;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ExcelError;
use UnhandledMatchError;

class XLookup extends LookupBase
{
    private static bool $lastCallUsedIfNotFound = false;

    /** @internal */
    public static function wasLastCallIfNotFound(): bool
    {
        return self::$lastCallUsedIfNotFound;
    }

    //use ArrayEnabled; // not yet supported

    /** @internal */
    public static function isHorizontalLookupArray(mixed $lookupArray): bool
    {
        if (!is_array($lookupArray) || $lookupArray === []) {
            return false;
        }
        $first = reset($lookupArray);
        if (is_array($first)) {
            return count($lookupArray) === 1 && count($first) > 1;
        }

        return count($lookupArray) > 1;
    }

    /**
     * XLOOKUP — PHP emulation of Excel's XLOOKUP function.
     *
     * @param mixed $lookupValue Value to search for
     * @param mixed $lookupArray Expect array, Array to search in
     * @param mixed $returnArray Expect array, Array to return from (must match lookupArray size)
     * @param mixed $ifNotFound Value to return if no match found (default: #N/A)
     * @param mixed $matchMode expect int 0 = exact match (default)
     *                                     -1 = exact or next smaller
     *                                      1 = exact or next larger
     *                                      2 = wildcard match (* ? ~)
     * @param mixed $searchMode expect int 1  = first to last (default)
     *                                    -1  = last to first
     *                                     2  = binary search ascending
     *                                    -2  = binary search descending
     */
    public static function lookup(
        mixed $lookupValue,
        mixed $lookupArray,
        mixed $returnArray,
        mixed $ifNotFound = ExcelError::ERROR_CODES['na'],
        mixed $matchMode = 0,
        mixed $searchMode = 1
    ): mixed {
        self::$lastCallUsedIfNotFound = false;
        if (is_array($lookupValue)) {
            $flatLookup = Functions::flattenArray($lookupValue);
            if ($flatLookup === []) {
                return ExcelError::NA();
            }
            if (count($flatLookup) === 1) {
                $lookupValue = reset($flatLookup);
            } else {
                $normalizedIfNotFound = is_array($ifNotFound) && count(Functions::flattenArray($ifNotFound)) === 1
                    ? Functions::flattenSingleValue($ifNotFound)
                    : $ifNotFound;
                $firstRow = reset($lookupValue);
                if (count($lookupValue) > 1 && is_array($firstRow)) {
                    $hasMultiColRow = false;
                    foreach ($lookupValue as $row) {
                        if (is_array($row) && count($row) > 1) {
                            $hasMultiColRow = true;

                            break;
                        }
                    }
                    if ($hasMultiColRow) {
                        $result = [];
                        foreach ($lookupValue as $row) {
                            $rowCells = is_array($row) ? $row : [$row];
                            $rowResult = [];
                            foreach ($rowCells as $value) {
                                $matched = self::lookup($value, $lookupArray, $returnArray, $normalizedIfNotFound, $matchMode, $searchMode);
                                $rowResult[] = is_array($matched) ? Functions::flattenSingleValue($matched) : $matched;
                            }
                            $result[] = $rowResult;
                        }
                        self::$lastCallUsedIfNotFound = false;

                        return $result;
                    }

                    $entries = [];
                    $maxWidth = 1;
                    foreach ($lookupValue as $row) {
                        $singleKey = is_array($row) ? reset($row) : $row;
                        $matched = self::lookup($singleKey, $lookupArray, $returnArray, $normalizedIfNotFound, $matchMode, $searchMode);
                        if (is_array($matched)) {
                            $matched = array_values(Functions::flattenArray($matched));
                            $maxWidth = max($maxWidth, count($matched));
                        }
                        $entries[] = $matched;
                    }
                    $result = [];
                    foreach ($entries as $entry) {
                        if (is_array($entry)) {
                            $result[] = count($entry) < $maxWidth
                                ? array_pad($entry, $maxWidth, ExcelError::NA())
                                : $entry;
                        } else {
                            $result[] = array_fill(0, $maxWidth, $entry);
                        }
                    }
                    self::$lastCallUsedIfNotFound = false;

                    return $result;
                }

                $isHorizontalLookup = self::isHorizontalLookupArray($lookupArray);
                $entries = [];
                $hasArrayEntry = false;
                $maxSliceLen = 1;
                foreach ($flatLookup as $value) {
                    $matched = self::lookup($value, $lookupArray, $returnArray, $normalizedIfNotFound, $matchMode, $searchMode);
                    if (is_array($matched)) {
                        $matched = array_values(Functions::flattenArray($matched));
                        $hasArrayEntry = true;
                        $maxSliceLen = max($maxSliceLen, count($matched));
                    }
                    $entries[] = $matched;
                }
                self::$lastCallUsedIfNotFound = false;
                if (!$hasArrayEntry) {
                    return $entries;
                }
                if ($isHorizontalLookup) {
                    $result = [];
                    for ($r = 0; $r < $maxSliceLen; ++$r) {
                        $row = [];
                        foreach ($entries as $entry) {
                            if (is_array($entry)) {
                                $row[] = array_key_exists($r, $entry) ? $entry[$r] : ExcelError::NA();
                            } else {
                                $row[] = $entry;
                            }
                        }
                        $result[] = $row;
                    }

                    return $result;
                }

                $result = [];
                foreach ($entries as $entry) {
                    if (is_array($entry)) {
                        $result[] = count($entry) < $maxSliceLen
                            ? array_pad($entry, $maxSliceLen, ExcelError::NA())
                            : $entry;
                    } else {
                        $result[] = array_fill(0, $maxSliceLen, $entry);
                    }
                }

                return $result;
            }
        }
        $isHorizontalLookup = self::isHorizontalLookupArray($lookupArray);
        if (!is_array($lookupArray)) {
            $lookupArray = [$lookupArray];
        }
        if (!is_array($returnArray)) {
            $returnArray = [$returnArray];
        }
        $lookupArray = Functions::flattenArray($lookupArray);
        if (count($returnArray) === 1) {
            $returnArray = Functions::flattenArray($returnArray);
        } elseif ($isHorizontalLookup) {
            $oldArray = Matrix::transpose($returnArray);
            $returnArray = [];
            foreach ($oldArray as $col) {
                $newCol = Functions::flattenArray($col);
                if (count($newCol) === 1) {
                    $returnArray[] = reset($newCol);
                } else {
                    $returnArray[] = array_map(static fn (mixed $v): array => [$v], $newCol);
                }
            }
        } else {
            $oldArray = $returnArray;
            $returnArray = [];
            foreach ($oldArray as $row) {
                $newRow = Functions::flattenArray($row);
                if (count($newRow) === 1) {
                    $newRow = reset($newRow);
                }
                $returnArray[] = $newRow;
            }
        }
        /*if (is_array($lookupValue)) { // not yet supported by ArrayEnabled
            return self::evaluateArrayArgumentsIgnore([self::class, __FUNCTION__], 1, $lookupValue, $lookupArray, $returnArray, $ifNotFound, $matchMode, $searchMode);
        }*/

        if (is_array($matchMode)) {
            $flatMatch = Functions::flattenArray($matchMode);
            $matchMode = (count($flatMatch) === 1) ? reset($flatMatch) : $matchMode;
        }
        if (is_array($searchMode)) {
            $flatSearch = Functions::flattenArray($searchMode);
            $searchMode = (count($flatSearch) === 1) ? reset($flatSearch) : $searchMode;
        }

        try {
            self::validateLookupArray($lookupArray);
            self::validateLookupArray($returnArray);
            $matchMode = LookupRefValidations::validateInt($matchMode);
            $searchMode = LookupRefValidations::validateInt($searchMode);
        } catch (Exception $e) {
            return $e->getMessage();
        }

        if (!in_array($matchMode, [0, -1, 1, 2], true)) {
            return ExcelError::VALUE();
        }

        if (count($lookupArray) !== count($returnArray)) {
            return ExcelError::VALUE();
        }

        try {
            $index = match ($searchMode) {
                1 => self::searchLinear($lookupValue, $lookupArray, $matchMode, false),
                -1 => self::searchLinear($lookupValue, $lookupArray, $matchMode, true),
                2 => self::searchBinary($lookupValue, $lookupArray, $matchMode, true),
                -2 => self::searchBinary($lookupValue, $lookupArray, $matchMode, false),
            };
        } catch (UnhandledMatchError) {
            return ExcelError::VALUE();
        }

        if ($index === null) {
            self::$lastCallUsedIfNotFound = true;

            return $ifNotFound;
        }

        return $returnArray[$index];
    }

    /**
     * Resolve the 0-based matched index for a scalar XLOOKUP call so Calculation
     * can preserve cell/range reference origin on successful matches and distinguish
     * a genuine no-match (`null`) from a validation/array error (`false`).
     */
    public static function resolveMatchedIndex(
        mixed $lookupValue,
        mixed $lookupArray,
        mixed $returnArray,
        mixed $matchMode = 0,
        mixed $searchMode = 1
    ): false|int|null {
        if (is_array($lookupValue)) {
            $lookupValue = Functions::flattenArray($lookupValue);
            if (count($lookupValue) !== 1) {
                return false;
            }
            $lookupValue = reset($lookupValue);
        }
        $isHorizontalLookup = self::isHorizontalLookupArray($lookupArray);
        if (!is_array($lookupArray)) {
            $lookupArray = [$lookupArray];
        }
        if (!is_array($returnArray)) {
            $returnArray = [$returnArray];
        }
        $lookupArray = Functions::flattenArray($lookupArray);
        if (count($returnArray) === 1) {
            $returnArray = Functions::flattenArray($returnArray);
        } elseif ($isHorizontalLookup) {
            $oldArray = Matrix::transpose($returnArray);
            $returnArray = [];
            foreach ($oldArray as $col) {
                $newCol = Functions::flattenArray($col);
                if (count($newCol) === 1) {
                    $returnArray[] = reset($newCol);
                } else {
                    $returnArray[] = array_map(static fn (mixed $v): array => [$v], $newCol);
                }
            }
        } else {
            $oldArray = $returnArray;
            $returnArray = [];
            foreach ($oldArray as $row) {
                $newRow = Functions::flattenArray($row);
                if (count($newRow) === 1) {
                    $newRow = reset($newRow);
                }
                $returnArray[] = $newRow;
            }
        }

        if (is_array($matchMode)) {
            $flatMatch = Functions::flattenArray($matchMode);
            $matchMode = (count($flatMatch) === 1) ? reset($flatMatch) : $matchMode;
        }
        if (is_array($searchMode)) {
            $flatSearch = Functions::flattenArray($searchMode);
            $searchMode = (count($flatSearch) === 1) ? reset($flatSearch) : $searchMode;
        }

        try {
            self::validateLookupArray($lookupArray);
            self::validateLookupArray($returnArray);
            $matchMode = LookupRefValidations::validateInt($matchMode);
            $searchMode = LookupRefValidations::validateInt($searchMode);
        } catch (Exception) {
            return false;
        }

        if (!in_array($matchMode, [0, -1, 1, 2], true) || count($lookupArray) !== count($returnArray)) {
            return false;
        }

        try {
            return match ($searchMode) {
                1 => self::searchLinear($lookupValue, $lookupArray, $matchMode, false),
                -1 => self::searchLinear($lookupValue, $lookupArray, $matchMode, true),
                2 => self::searchBinary($lookupValue, $lookupArray, $matchMode, true),
                -2 => self::searchBinary($lookupValue, $lookupArray, $matchMode, false),
            };
        } catch (UnhandledMatchError) {
            return false;
        }
    }

    // ---------------------------------------------------------------------------
    // Search strategies
    // ---------------------------------------------------------------------------

    /**
     * Linear search (searchMode 1 and -1).
     *
     * @param mixed[] $lookupArray
     */
    private static function searchLinear(
        mixed $lookupValue,
        array $lookupArray,
        int $matchMode,
        bool $reverse
    ): ?int {

        $keys = array_keys($lookupArray);
        if ($reverse) {
            $keys = array_reverse($keys);
        }

        $bestIdx = null;
        $bestVal = null;

        foreach ($keys as $i) {
            /** @var scalar */
            $candidate = $lookupArray[$i];

            if ($matchMode === 2) {
                // Wildcard: convert Excel wildcards to PHP regex
                /** @var scalar $lookupValue */
                if (self::wildcardMatch((string) $lookupValue, (string) $candidate)) {
                    return $i;
                }

                continue;
            }

            $cmp = self::compareValues($candidate, $lookupValue);

            if ($cmp === 0) {
                return $i; // Exact match — return immediately
            }

            if ($matchMode === -1 && $cmp < 0) {
                // Next smaller: track largest value still below lookupValue
                if ($bestVal === null || self::compareValues($candidate, $bestVal) > 0) {
                    $bestVal = $candidate;
                    $bestIdx = $i;
                }
            }

            if ($matchMode === 1 && $cmp > 0) {
                // Next larger: track smallest value still above lookupValue
                if ($bestVal === null || self::compareValues($candidate, $bestVal) < 0) {
                    $bestVal = $candidate;
                    $bestIdx = $i;
                }
            }
        }
        /** @var ?int $bestIdx */

        return $bestIdx;
    }

    /**
     * Binary search (searchMode 2 and -2)
     * Assumes array is sorted ascending (searchMode 2) or descending (searchMode -2).
     *
     * @param mixed[] $lookupArray
     */
    private static function searchBinary(
        mixed $lookupValue,
        array $lookupArray,
        int $matchMode,
        bool $ascending
    ): ?int {

        $values = array_values($lookupArray);
        $keys = array_keys($lookupArray);
        $lo = 0;
        $hi = count($values) - 1;
        $bestIdx = null;

        while ($lo <= $hi) {
            $mid = intdiv($lo + $hi, 2);
            $cmp = self::compareValues($values[$mid], $lookupValue);

            if (!$ascending) {
                $cmp = -$cmp; // Flip for descending
            }

            if ($cmp === 0) {
                return $keys[$mid]; // Exact match
            }

            if ($cmp < 0) {
                if ($matchMode === -1) {
                    $bestIdx = $keys[$mid]; // Candidate for next smaller
                }
                $lo = $mid + 1;
            } else {
                if ($matchMode === 1) {
                    $bestIdx = $keys[$mid]; // Candidate for next larger
                }
                $hi = $mid - 1;
            }
        }
        /** @var int $bestIdx */

        return ($matchMode !== 0) ? $bestIdx : null;
    }

    /**
     * Compare two values with type coercion matching Excel's behaviour:
     * numbers < strings < booleans
     */
    private static function compareValues(mixed $a, mixed $b): int
    {
        // Numeric comparison
        if (is_numeric($a) && is_numeric($b)) {
            return $a <=> $b;
        }
        // String comparison (case-insensitive, like Excel)
        if (is_string($a) && is_string($b)) {
            return strcasecmp($a, $b);
        }
        // Bool comparison
        if (is_bool($a) && is_bool($b)) {
            return $a <=> $b;
        }
        // Cross-type: number < string < bool
        $typeOrder = fn ($v) => match (true) {
            is_numeric($v) => 0,
            is_string($v) => 1,
            is_bool($v) => 2,
            default => 3,
        };

        return $typeOrder($a) <=> $typeOrder($b);
    }

    /**
     * Wildcard match (matchMode 2)
     * Supports Excel wildcards: * (any sequence), ? (any single char), ~ (escape).
     */
    private static function wildcardMatch(string $pattern, string $subject): bool
    {
        // Handle ~* and ~? escapes first
        $regex = '';
        $len = strlen($pattern);
        for ($i = 0; $i < $len; ++$i) {
            $ch = $pattern[$i];
            if ($ch === '~' && $i + 1 < $len) {
                $next = $pattern[++$i];
                $regex .= preg_quote($next, '/');
            } elseif ($ch === '*') {
                $regex .= '.*';
            } elseif ($ch === '?') {
                $regex .= '.';
            } else {
                $regex .= preg_quote($ch, '/');
            }
        }

        return (bool) preg_match('/^' . $regex . '$/i', $subject);
    }
}
