<?php

namespace PhpOffice\PhpSpreadsheet\Calculation\TextData;

use Composer\Pcre\Preg;
use PhpOffice\PhpSpreadsheet\Calculation\ArrayEnabled;
use PhpOffice\PhpSpreadsheet\Calculation\Calculation;
use PhpOffice\PhpSpreadsheet\Calculation\Exception as CalcExp;
use PhpOffice\PhpSpreadsheet\Calculation\Functions;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ErrorValue;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ExcelError;
use PhpOffice\PhpSpreadsheet\Shared\StringHelper;

class Text
{
    use ArrayEnabled;

    /**
     * LEN.
     *
     * @param mixed $value String Value
     *                         Or can be an array of values
     *
     * @return array<mixed>|int|string If an array of values is passed for the argument, then the returned result
     *            will also be an array with matching dimensions
     */
    public static function length(mixed $value = ''): array|int|string
    {
        if (is_array($value)) {
            return self::evaluateSingleArgumentArray([self::class, __FUNCTION__], $value);
        }

        try {
            $value = Helpers::extractString($value, true);
        } catch (CalcExp $e) {
            return $e->getMessage();
        }

        return mb_strlen($value, 'UTF-8');
    }

    /**
     * Compares two text strings and returns TRUE if they are exactly the same, FALSE otherwise.
     * EXACT is case-sensitive but ignores formatting differences.
     * Use EXACT to test text being entered into a document.
     *
     * @param mixed $value1 String Value
     *                         Or can be an array of values
     * @param mixed $value2 String Value
     *                         Or can be an array of values
     *
     * @return array<mixed>|bool|string If an array of values is passed for either of the arguments, then the returned result
     *            will also be an array with matching dimensions
     */
    public static function exact(mixed $value1, mixed $value2): array|bool|string
    {
        if (is_array($value1) || is_array($value2)) {
            return self::evaluateArrayArguments([self::class, __FUNCTION__], $value1, $value2);
        }

        try {
            $value1 = Helpers::extractString($value1, true);
            $value2 = Helpers::extractString($value2, true);
        } catch (CalcExp $e) {
            return $e->getMessage();
        }

        return $value2 === $value1;
    }

    /**
     * T.
     *
     * @param mixed $testValue Value to check
     *                         Or can be an array of values
     *
     * @return array<mixed>|string If an array of values is passed for the argument, then the returned result
     *            will also be an array with matching dimensions
     */
    public static function test(mixed $testValue = ''): array|string
    {
        if (is_array($testValue)) {
            return self::evaluateSingleArgumentArray([self::class, __FUNCTION__], $testValue);
        }

        if (is_string($testValue)) {
            return $testValue;
        }

        return '';
    }

    /**
     * TEXTSPLIT.
     *
     * @param mixed $text the text that you're searching
     * @param null|array<string>|string $columnDelimiter The text that marks the point where to spill the text across columns.
     *                          Multiple delimiters can be passed as an array of string values
     * @param null|array<string>|string $rowDelimiter The text that marks the point where to spill the text down rows.
     *                          Multiple delimiters can be passed as an array of string values
     * @param mixed $ignoreEmpty Specify FALSE to create an empty cell when two delimiters are consecutive.
     *                              true = create empty cells
     *                              false = skip empty cells
     *                              Defaults to TRUE, which creates an empty cell
     * @param mixed $matchMode Determines whether the match is case-insensitive or case-sensitive.
     *                              false = case-sensitive (default)
     *                              true = case-insensitive
     *                         By default, a case-sensitive match is done.
     * @param mixed $padding The value with which to pad the result.
     *                              The default is #N/A.
     *
     * @return array<mixed>|string the array built from the text, split by the row and column delimiters, or an error string
     */
    public static function split(mixed $text, $columnDelimiter = null, $rowDelimiter = null, mixed $ignoreEmpty = false, mixed $matchMode = false, mixed $padding = '#N/A'): array|string
    {
        return self::splitWithQuotedMask($text, $columnDelimiter, $rowDelimiter, $ignoreEmpty, $matchMode, $padding, false);
    }

    /**
     * @internal
     *
     * @return array<mixed>|string
     */
    public static function splitWithQuotedMask(
        mixed $text,
        mixed $columnDelimiter = null,
        mixed $rowDelimiter = null,
        mixed $ignoreEmpty = false,
        mixed $matchMode = false,
        mixed $padding = '#N/A',
        bool $textIsQuoted = false
    ): array|string {
        return self::splitWithQuotedMaskAndProvenance($text, $columnDelimiter, $rowDelimiter, $ignoreEmpty, $matchMode, $padding, $textIsQuoted, false)[0];
    }

    /**
     * @internal
     *
     * @return array{0: array<mixed>|string, 1: mixed}
     */
    public static function splitWithQuotedMaskAndProvenance(
        mixed $text,
        mixed $columnDelimiter = null,
        mixed $rowDelimiter = null,
        mixed $ignoreEmpty = false,
        mixed $matchMode = false,
        mixed $padding = '#N/A',
        bool $textIsQuoted = false,
        bool $paddingIsQuoted = false
    ): array {
        $text = Functions::flattenSingleValue($text);
        $padding = Functions::flattenSingleValue($padding);
        if (!$textIsQuoted && ErrorValue::isError($text, true)) {
            return [StringHelper::convertToString($text), null];
        }
        $ignoreEmpty = Functions::flattenSingleValue($ignoreEmpty) ?? false;
        if (ErrorValue::isError($ignoreEmpty, true)) {
            return [StringHelper::convertToString($ignoreEmpty), null];
        }
        if (is_string($ignoreEmpty) && $ignoreEmpty !== '' && !is_numeric($ignoreEmpty)) {
            return [ExcelError::VALUE(), null];
        }
        $ignoreEmpty = is_numeric($ignoreEmpty) ? ((float) $ignoreEmpty != 0.0) : (bool) $ignoreEmpty;
        $matchMode = Functions::flattenSingleValue($matchMode) ?? false;
        if (ErrorValue::isError($matchMode, true)) {
            return [StringHelper::convertToString($matchMode), null];
        }
        if (is_string($matchMode) && $matchMode !== '' && !is_numeric($matchMode)) {
            return [ExcelError::VALUE(), null];
        }
        $matchMode = is_numeric($matchMode) ? ((float) $matchMode != 0.0) : (bool) $matchMode;

        $flags = self::matchFlags($matchMode);

        if ($rowDelimiter !== null) {
            $delimiter = self::buildDelimiter($rowDelimiter);
            $rows = ($delimiter === '()')
                ? [$text]
                : Preg::split("/{$delimiter}/{$flags}", StringHelper::convertToString($text));
        } else {
            $rows = [$text];
        }

        if ($ignoreEmpty === true) {
            $rows = array_values(array_filter(
                $rows,
                fn ($row): bool => $row !== ''
            ));
        }

        if ($columnDelimiter !== null) {
            $delimiter = self::buildDelimiter($columnDelimiter);
            array_walk(
                $rows,
                function (&$row) use ($delimiter, $flags, $ignoreEmpty): void {
                    $row = ($delimiter === '()')
                        ? [$row]
                        : Preg::split("/{$delimiter}/{$flags}", StringHelper::convertToString($row));
                    if ($ignoreEmpty === true) {
                        $row = array_values(array_filter(
                            $row,
                            fn ($value): bool => $value !== ''
                        ));
                    }
                }
            );
            if ($ignoreEmpty === true) {
                $rows = array_values(array_filter(
                    $rows,
                    fn ($row): bool => $row !== [] && $row !== ['']
                ));
            }
        } else {
            $rows = array_map(
                static fn (mixed $row): array => [$row],
                $rows
            );
        }

        if ($rows === []) {
            return [ExcelError::CALC(), null];
        }

        return self::applyPaddingWithMask($rows, $padding, $paddingIsQuoted);
    }

    /**
     * @param mixed[] $rows
     *
     * @return array{0: mixed[], 1: mixed}
     */
    private static function applyPaddingWithMask(array $rows, mixed $padding, bool $paddingIsQuoted): array
    {
        $columnCount = array_reduce(
            $rows,
            fn (int $counter, array $row): int => max($counter, count($row)), //* @phpstan-ignore argument.type (I don't know)
            0
        );

        $paddedRows = [];
        $maskRows = [];
        $hasQuotedError = false;
        foreach ($rows as $row) {
            /** @var mixed[] $row */
            $rowLen = count($row);
            $padLen = $columnCount - $rowLen;
            $paddedRow = $padLen > 0 ? array_merge($row, array_fill(0, $padLen, $padding)) : $row;
            $paddedRows[] = $paddedRow;
            $maskRow = [];
            foreach ($paddedRow as $idx => $elem) {
                $isQuotedToken = ($idx < $rowLen) ? true : $paddingIsQuoted;
                $elemIsQuotedError = $isQuotedToken && is_string($elem) && ErrorValue::isError($elem, true);
                $maskRow[$idx] = $elemIsQuotedError;
                if ($elemIsQuotedError) {
                    $hasQuotedError = true;
                }
            }
            $maskRows[] = $maskRow;
        }

        return [$paddedRows, $hasQuotedError ? $maskRows : null];
    }

    /**
     * @param mixed $delimiter the text that marks the point before which you want to split
     *                         Multiple delimiters can be passed as an array of string values
     */
    private static function buildDelimiter(mixed $delimiter): string
    {
        $valueSet = Functions::flattenArray($delimiter);

        if (is_array($delimiter) && count($valueSet) > 1) {
            /** @var array<?string> $valueSet */
            $quotedDelimiters = array_map(
                fn (?string $delimiter): string => preg_quote($delimiter ?? '', '/'),
                $valueSet
            );
            $delimiters = implode('|', $quotedDelimiters);

            return '(' . $delimiters . ')';
        }

        return '(' . preg_quote(StringHelper::convertToString(Functions::flattenSingleValue($delimiter)), '/') . ')';
    }

    private static function matchFlags(bool $matchMode): string
    {
        return ($matchMode === true) ? 'miu' : 'mu';
    }

    public static function fromArray(mixed $array, mixed $format = 0): string
    {
        return self::fromArrayWithQuotedMask($array, $format, null);
    }

    /** @internal */
    public static function fromArrayWithQuotedMask(mixed $array, mixed $format = 0, mixed $quotedMask = null, bool $formatIsQuoted = false): string
    {
        $format = Functions::flattenSingleValue($format) ?? 0;
        if (!$formatIsQuoted && ErrorValue::isError($format, true)) {
            return StringHelper::convertToString($format);
        }
        if (is_bool($format)) {
            $format = (int) $format;
        } elseif (!is_numeric($format)) {
            return ExcelError::VALUE();
        } else {
            $floatFormat = (float) $format;
            if ($floatFormat !== 0.0 && $floatFormat !== 1.0) {
                return ExcelError::VALUE();
            }
            $format = (int) $floatFormat;
        }
        if (!is_array($array)) {
            $array = [[$array]];
            $quotedMask = [[$quotedMask === true]];
        }
        $maskIsArray = is_array($quotedMask);
        $maskRows = $maskIsArray ? array_values($quotedMask) : [];
        $result = [];
        $rowPos = 0;
        foreach ($array as $rowKey => $row) {
            $rowMask = $quotedMask === true
                ? true
                : ($maskIsArray ? (array_key_exists($rowKey, $quotedMask) ? $quotedMask[$rowKey] : ($maskRows[$rowPos] ?? null)) : null);
            if (!is_array($row)) {
                $row = [$row];
                $rowMask = [$rowMask === true];
            }
            $rowMaskIsArray = is_array($rowMask);
            $rowMaskCols = $rowMaskIsArray ? array_values($rowMask) : [];
            $cells = [];
            $colPos = 0;
            foreach ($row as $colKey => $cellValue) {
                $cellIsQuoted = $rowMask === true
                    || ($rowMaskIsArray && ((array_key_exists($colKey, $rowMask) ? $rowMask[$colKey] : ($rowMaskCols[$colPos] ?? null)) === true));
                $value = ($format === 1) ? self::formatValueMode1($cellValue, $cellIsQuoted) : self::formatValueMode0($cellValue);
                $cells[] = $value;
                ++$colPos;
            }
            $result[] = implode(($format === 1) ? ',' : ', ', $cells);
            ++$rowPos;
        }

        $result = implode(($format === 1) ? ';' : ', ', $result);

        return ($format === 1) ? '{' . $result . '}' : $result;
    }

    private static function formatValueMode0(mixed $cellValue): string
    {
        if (is_bool($cellValue)) {
            return Calculation::getLocaleBoolean($cellValue ? 'TRUE' : 'FALSE');
        }

        return StringHelper::convertToString($cellValue);
    }

    private static function formatValueMode1(mixed $cellValue, bool $isQuotedString = false): string
    {
        if (is_string($cellValue) && ($isQuotedString || ErrorValue::isError($cellValue) === false)) {
            return Calculation::FORMULA_STRING_QUOTE
                . str_replace(
                    Calculation::FORMULA_STRING_QUOTE,
                    Calculation::FORMULA_STRING_QUOTE . Calculation::FORMULA_STRING_QUOTE,
                    $cellValue
                )
                . Calculation::FORMULA_STRING_QUOTE;
        } elseif (is_bool($cellValue)) {
            return Calculation::getLocaleBoolean($cellValue ? 'TRUE' : 'FALSE');
        }

        return StringHelper::convertToString($cellValue);
    }
}
