<?php

namespace PhpOffice\PhpSpreadsheet\Calculation;

use PhpOffice\PhpSpreadsheet\Calculation\Information\ErrorValue;
use PhpOffice\PhpSpreadsheet\Shared\StringHelper;

class BinaryComparison
{
    /**
     * Compare two strings in the same way as strcmp() except that lowercase come before uppercase letters.
     *
     * @param mixed $str1 First string value for the comparison, expect ?string
     * @param mixed $str2 Second string value for the comparison, expect ?string
     */
    private static function strcmpLowercaseFirst(mixed $str1, mixed $str2): int
    {
        $str1 = StringHelper::convertToString($str1);
        $str2 = StringHelper::convertToString($str2);
        $inversedStr1 = StringHelper::strCaseReverse($str1);
        $inversedStr2 = StringHelper::strCaseReverse($str2);

        return strcmp($inversedStr1, $inversedStr2);
    }

    /**
     * Compare two already-uppercased strings using Excel's word-sort hyphen collation:
     * hyphens are ignored in the primary pass and resolved by hyphen positions as a secondary
     * tie-breaker (e.g., "2a" < "5" < "-5", "ab" < "a-b" < "ab-"), forming a strict total order.
     */
    private static function strcmpExcelWordSort(mixed $str1, mixed $str2): int
    {
        $a = StringHelper::convertToString($str1);
        $b = StringHelper::convertToString($str2);
        if (!str_contains($a, '-') && !str_contains($b, '-')) {
            return strcmp($a, $b);
        }

        $comp = strcmp(str_replace('-', '', $a), str_replace('-', '', $b));
        if ($comp !== 0 || $a === $b) {
            return $comp;
        }

        $aPositions = self::hyphenPositions($a);
        $bPositions = self::hyphenPositions($b);
        $shared = min(count($aPositions), count($bPositions));
        for ($i = 0; $i < $shared; ++$i) {
            if ($aPositions[$i] !== $bPositions[$i]) {
                return $aPositions[$i] <=> $bPositions[$i];
            }
        }

        return count($aPositions) <=> count($bPositions);
    }

    /** @return list<int> */
    private static function hyphenPositions(string $str): array
    {
        $positions = [];
        $offset = 0;
        while (($pos = strpos($str, '-', $offset)) !== false) {
            $positions[] = $pos;
            $offset = $pos + 1;
        }

        return $positions;
    }

    public static function compare(
        mixed $operand1,
        mixed $operand2,
        string $operator,
        bool $operand1IsLiteral = false,
        bool $operand2IsLiteral = false,
        bool $unwrapOperand1 = true,
        bool $unwrapOperand2 = true
    ): bool|string {
        //    Simple validate the two operands if they are string values
        if ($unwrapOperand1 && is_string($operand1) && $operand1 > '' && $operand1[0] == Calculation::FORMULA_STRING_QUOTE) {
            $operand1 = Calculation::unwrapResult($operand1);
            if ($operand1 !== Functions::NOT_YET_IMPLEMENTED) {
                $operand1IsLiteral = true;
            }
        }
        if (!$operand1IsLiteral && ErrorValue::isError($operand1, true)) {
            /** @var string $operand1 */
            return $operand1;
        }
        if ($unwrapOperand2 && is_string($operand2) && $operand2 > '' && $operand2[0] == Calculation::FORMULA_STRING_QUOTE) {
            $operand2 = Calculation::unwrapResult($operand2);
            if ($operand2 !== Functions::NOT_YET_IMPLEMENTED) {
                $operand2IsLiteral = true;
            }
        }
        if (!$operand2IsLiteral && ErrorValue::isError($operand2, true)) {
            /** @var string $operand2 */
            return $operand2;
        }

        if (
            Functions::getCompatibilityMode() === Functions::COMPATIBILITY_OPENOFFICE
            && is_string($operand1)
            && is_string($operand2)
            && is_numeric($operand1)
            && is_numeric($operand2)
        ) {
            return self::numericStringsLibre($operand1, $operand2, $operator);
        }
        $rank1 = self::typeRank($operand1);
        $rank2 = self::typeRank($operand2);
        if ($rank1 !== null && $rank2 !== null && $rank1 !== $rank2) {
            return self::compareTypeRanks($rank1, $rank2, $operator);
        }

        // Use case-insensitive comparison if not OpenOffice mode
        if (Functions::getCompatibilityMode() != Functions::COMPATIBILITY_OPENOFFICE) {
            if (is_string($operand1)) {
                $operand1 = StringHelper::strToUpper($operand1);
            }
            if (is_string($operand2)) {
                $operand2 = StringHelper::strToUpper($operand2);
            }
        }

        $useLowercaseFirstComparison = is_string($operand1)
            && is_string($operand2)
            && Functions::getCompatibilityMode() === Functions::COMPATIBILITY_OPENOFFICE;

        return self::evaluateComparison($operand1, $operand2, $operator, $useLowercaseFirstComparison);
    }

    /**
     * Excel orders values of different types by type alone:
     * every number is less than every text, and every text is less than FALSE and TRUE.
     * So ="">0, ="a">1E+100, ="10">10 and =FALSE>"zzz" are all TRUE.
     * LibreOffice treats booleans as numbers, so only numbers and text are ranked there.
     * Null (an empty cell) keeps its existing handling.
     */
    private static function typeRank(mixed $operand): ?int
    {
        if (is_bool($operand)) {
            return Functions::getCompatibilityMode() === Functions::COMPATIBILITY_OPENOFFICE ? 0 : 2;
        }
        if (is_int($operand) || is_float($operand)) {
            return 0;
        }
        if (is_string($operand)) {
            return 1;
        }

        return null;
    }

    private static function compareTypeRanks(int $rank1, int $rank2, string $operator): bool
    {
        return match ($operator) {
            '=' => false,
            '<>' => true,
            '>', '>=' => $rank1 > $rank2,
            '<', '<=' => $rank1 < $rank2,
            default => throw new Exception('Unsupported binary comparison operator'),
        };
    }

    private static function evaluateComparison(mixed $operand1, mixed $operand2, string $operator, bool $useLowercaseFirstComparison): bool
    {
        return match ($operator) {
            '=' => self::equal($operand1, $operand2),
            '>' => self::greaterThan($operand1, $operand2, $useLowercaseFirstComparison),
            '<' => self::lessThan($operand1, $operand2, $useLowercaseFirstComparison),
            '>=' => self::greaterThanOrEqual($operand1, $operand2, $useLowercaseFirstComparison),
            '<=' => self::lessThanOrEqual($operand1, $operand2, $useLowercaseFirstComparison),
            '<>' => self::notEqual($operand1, $operand2),
            default => throw new Exception('Unsupported binary comparison operator'),
        };
    }

    /**
     * When both operands participate in a numeric comparison (two numbers, a number and
     * an empty cell, or in OpenOffice mode a number and a boolean), normalize both to int|float.
     *
     * @return ?array{float|int, float|int}
     */
    private static function extractNumericPair(mixed $operand1, mixed $operand2): ?array
    {
        $isNum1 = is_int($operand1) || is_float($operand1);
        $isNum2 = is_int($operand2) || is_float($operand2);
        if ($isNum1 && $isNum2) {
            return [$operand1, $operand2];
        }
        if ($operand1 === null && $isNum2) {
            return [0, $operand2];
        }
        if ($isNum1 && $operand2 === null) {
            return [$operand1, 0];
        }
        if (is_bool($operand1) && $isNum2) {
            return [(int) $operand1, $operand2];
        }
        if ($isNum1 && is_bool($operand2)) {
            return [$operand1, (int) $operand2];
        }

        return null;
    }

    /**
     * Compare two numbers with Excel's 15-significant-digit precision, avoiding
     * an arbitrary absolute epsilon that would conflate small non-zero numbers
     * such as 1E-14 with 0 while still treating IEEE-754 rounding noise such as
     * (0.1 + 0.2) = 0.3 as equal.
     */
    private static function numbersEqual(int|float $operand1, int|float $operand2): bool
    {
        if ($operand1 == $operand2) {
            return true;
        }
        $float1 = (float) $operand1;
        $float2 = (float) $operand2;
        if (
            !is_finite($float1)
            || !is_finite($float2)
            || $float1 == 0.0
            || $float2 == 0.0
            || ($float1 < 0.0) !== ($float2 < 0.0)
        ) {
            return false;
        }
        if (abs($float1 - $float2) > 1.0e-13 * max(abs($float1), abs($float2))) {
            return false;
        }

        return sprintf('%.15H', $float1) === sprintf('%.15H', $float2);
    }

    private static function equal(mixed $operand1, mixed $operand2): bool
    {
        $numericPair = self::extractNumericPair($operand1, $operand2);
        if ($numericPair !== null) {
            return self::numbersEqual($numericPair[0], $numericPair[1]);
        }

        return strcmp(StringHelper::convertToString($operand1), StringHelper::convertToString($operand2)) === 0;
    }

    private static function greaterThanOrEqual(mixed $operand1, mixed $operand2, bool $useLowercaseFirstComparison): bool
    {
        $numericPair = self::extractNumericPair($operand1, $operand2);
        if ($numericPair !== null) {
            return self::numbersEqual($numericPair[0], $numericPair[1]) || ($numericPair[0] > $numericPair[1]);
        }
        if ($useLowercaseFirstComparison) {
            return self::strcmpLowercaseFirst($operand1, $operand2) >= 0;
        }

        return self::strcmpExcelWordSort($operand1, $operand2) >= 0;
    }

    private static function lessThanOrEqual(mixed $operand1, mixed $operand2, bool $useLowercaseFirstComparison): bool
    {
        $numericPair = self::extractNumericPair($operand1, $operand2);
        if ($numericPair !== null) {
            return self::numbersEqual($numericPair[0], $numericPair[1]) || ($numericPair[0] < $numericPair[1]);
        }
        if ($useLowercaseFirstComparison) {
            return self::strcmpLowercaseFirst($operand1, $operand2) <= 0;
        }

        return self::strcmpExcelWordSort($operand1, $operand2) <= 0;
    }

    private static function greaterThan(mixed $operand1, mixed $operand2, bool $useLowercaseFirstComparison): bool
    {
        return self::lessThanOrEqual($operand1, $operand2, $useLowercaseFirstComparison) !== true;
    }

    private static function lessThan(mixed $operand1, mixed $operand2, bool $useLowercaseFirstComparison): bool
    {
        return self::greaterThanOrEqual($operand1, $operand2, $useLowercaseFirstComparison) !== true;
    }

    private static function notEqual(mixed $operand1, mixed $operand2): bool
    {
        return self::equal($operand1, $operand2) !== true;
    }

    private const EQUAL_COMPARES = ['=', '>=', '<='];
    private const LESS_COMPARES = ['<', '<=', '<>'];
    private const GREATER_COMPARES = ['>', '>=', '<>'];

    private static function numericStringsLibre(string $a2, string $b2, string $operator): bool
    {
        if (str_starts_with($a2, '+')) {
            if (str_starts_with($b2, '+')) {
                $comp = strcmp($a2, $b2);
            } elseif (str_starts_with($b2, '-')) {
                $comp = 1; // "+number1" is always > "-$number2"
            } else {
                $comp = -1; // "+number1" is always < "$number2" unsigned
            }
        } elseif (str_starts_with($b2, '+')) {
            // $a2 can't start with + here
            if (str_starts_with($a2, '-')) {
                $comp = -1; // "-$number1" is always < "+$number2"
            } else {
                $comp = 1; // unsigned "$number1" is always > "+$number2"
            }
        } else {
            $comp = strcmp($a2, $b2);
        }
        if ($comp === 0) {
            return in_array($operator, self::EQUAL_COMPARES, true);
        }
        if ($comp > 0) {
            return in_array($operator, self::GREATER_COMPARES, true);
        }

        return in_array($operator, self::LESS_COMPARES, true);
    }
}
