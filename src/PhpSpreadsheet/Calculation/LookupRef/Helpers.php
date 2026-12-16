<?php

namespace PhpOffice\PhpSpreadsheet\Calculation\LookupRef;

use PhpOffice\PhpSpreadsheet\Cell\AddressHelper;
use PhpOffice\PhpSpreadsheet\Cell\Cell;
use PhpOffice\PhpSpreadsheet\Cell\Coordinate;
use PhpOffice\PhpSpreadsheet\DefinedName;
use PhpOffice\PhpSpreadsheet\Exception as SpreadsheetException;
use PhpOffice\PhpSpreadsheet\ReferenceHelper;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;

class Helpers
{
    public const CELLADDRESS_USE_A1 = true;

    public const CELLADDRESS_USE_R1C1 = false;

    private static function convertR1C1(string &$cellAddress1, ?string &$cellAddress2, bool $a1, ?int $baseRow = null, ?int $baseCol = null): string
    {
        if ($a1 === self::CELLADDRESS_USE_R1C1) {
            $cellAddress1 = AddressHelper::convertToA1($cellAddress1, $baseRow ?? 1, $baseCol ?? 1);
            if ($cellAddress2) {
                $cellAddress2 = AddressHelper::convertToA1($cellAddress2, $baseRow ?? 1, $baseCol ?? 1);
            }
        }

        return $cellAddress1 . ($cellAddress2 ? ":$cellAddress2" : '');
    }

    private static function adjustSheetTitle(string &$sheetTitle, ?string $value): void
    {
        if ($sheetTitle !== '') {
            if (str_contains($value ?? '', '!')) {
                $sheetTitle = '';

                return;
            }
            $sheetTitle = "'" . str_replace("'", "''", $sheetTitle) . "'!";
        }
    }

    /** @return array{string, ?string, string} */
    public static function extractCellAddresses(string $cellAddress, bool $a1, Worksheet $sheet, string $sheetName = '', ?int $baseRow = null, ?int $baseCol = null): array
    {
        $cellAddress1 = $cellAddress;
        $cellAddress2 = null;
        $namedRange = DefinedName::resolveName($cellAddress1, $sheet, $sheetName);
        if ($namedRange !== null) {
            $workSheet = $namedRange->getWorkSheet();
            $sheetTitle = ($workSheet === null) ? '' : $workSheet->getTitle();
            $value = (string) preg_replace('/^=/', '', $namedRange->getValue());
            if (!$namedRange->isFormula() && $baseRow !== null && $baseCol !== null) {
                $adjusted = ReferenceHelper::getInstance()->updateFormulaReferencesAnyWorksheet(
                    '=' . $value,
                    $baseCol - 1,
                    $baseRow - 1
                );
                $value = ltrim($adjusted, '=');
            }
            $value = self::normalizeRangeOrder($value);
            self::adjustSheetTitle($sheetTitle, $value);
            $cellAddress1 = $sheetTitle . $value;
            $cellAddress = $cellAddress1;
            $a1 = self::CELLADDRESS_USE_A1;
        }
        if (str_contains($cellAddress, ':')) {
            [$cellAddress1, $cellAddress2] = explode(':', $cellAddress, 2);
        }
        $cellAddress = self::convertR1C1($cellAddress1, $cellAddress2, $a1, $baseRow, $baseCol);
        if ($cellAddress2 !== null) {
            $normalized = self::normalizeRangeOrder($cellAddress);
            if ($normalized !== $cellAddress) {
                $cellAddress = $normalized;
                [$cellAddress1, $cellAddress2] = explode(':', $cellAddress, 2);
            }
        }

        return [$cellAddress1, $cellAddress2, $cellAddress];
    }

    /**
     * Normalize an inverted A1 cell range (e.g. `C1:B1` -> `B1:C1`, or `Sheet2!$A$2:Sheet2!$A$1` -> `'Sheet2'!$A$1:$A$2`)
     * so mixed relative/absolute named ranges and reversed endpoints resolve consistently.
     */
    public static function normalizeRangeOrder(string $range): string
    {
        $colonPos = self::findSingleUnquotedColonAndCheckNoUnquotedComma($range);
        if ($colonPos === null) {
            return $range;
        }
        $part1 = substr($range, 0, $colonPos);
        $part2 = substr($range, $colonPos + 1);
        $sheet1 = '';
        $coord1 = $part1;
        if (str_contains($part1, '!')) {
            [$s1, $c1] = Worksheet::extractSheetTitle($part1, true, true);
            $sheet1 = is_string($s1) ? $s1 : '';
            $coord1 = is_string($c1) ? $c1 : '';
        }
        $sheet2 = '';
        $coord2 = $part2;
        if (str_contains($part2, '!')) {
            [$s2, $c2] = Worksheet::extractSheetTitle($part2, true, true);
            $sheet2 = is_string($s2) ? $s2 : '';
            $coord2 = is_string($c2) ? $c2 : '';
        }
        if (
            ($sheet1 === '' && $sheet2 !== '')
            || ($sheet1 !== '' && $sheet2 !== '' && strcasecmp($sheet1, $sheet2) !== 0)
        ) {
            return $range;
        }
        if (
            preg_match('/^\$?([A-Z]{1,3})\$?([1-9]\d*)$/iD', $coord1, $m1) !== 1
            || preg_match('/^\$?([A-Z]{1,3})\$?([1-9]\d*)$/iD', $coord2, $m2) !== 1
        ) {
            return $range;
        }

        try {
            $col1 = Coordinate::columnIndexFromString(strtoupper($m1[1]));
            $col2 = Coordinate::columnIndexFromString(strtoupper($m2[1]));
        } catch (SpreadsheetException) {
            return $range;
        }
        $row1 = (int) $m1[2];
        $row2 = (int) $m2[2];
        $minCol = Coordinate::stringFromColumnIndex(min($col1, $col2));
        $maxCol = Coordinate::stringFromColumnIndex(max($col1, $col2));
        $minRow = min($row1, $row2);
        $maxRow = max($row1, $row2);
        $sheet = $sheet1 !== '' ? $sheet1 : $sheet2;
        $sheetPrefix = $sheet !== '' ? "'" . str_replace("'", "''", $sheet) . "'!" : '';

        return "{$sheetPrefix}{$minCol}{$minRow}:{$maxCol}{$maxRow}";
    }

    /**
     * Find the byte offset of a single unquoted ':' while ensuring no unquoted ',' exists
     * (so quoted worksheet titles like `'A,B'!$A$2:$A$1` are not mistaken for multi-area unions).
     */
    private static function findSingleUnquotedColonAndCheckNoUnquotedComma(string $range): ?int
    {
        $inSingleQuotes = false;
        $colonPos = null;
        $length = strlen($range);
        for ($i = 0; $i < $length; ++$i) {
            $ch = $range[$i];
            if ($inSingleQuotes) {
                if ($ch === "'") {
                    if ($i + 1 < $length && $range[$i + 1] === "'") {
                        ++$i;
                    } else {
                        $inSingleQuotes = false;
                    }
                }

                continue;
            }
            if ($ch === "'") {
                $inSingleQuotes = true;
            } elseif ($ch === ',') {
                return null;
            } elseif ($ch === ':') {
                if ($colonPos !== null) {
                    return null;
                }
                $colonPos = $i;
            }
        }

        return $inSingleQuotes ? null : $colonPos;
    }

    /** @return array{string, ?Worksheet, string} */
    public static function extractWorksheet(string $cellAddress, Cell $cell): array
    {
        $sheetName = '';
        if (str_contains($cellAddress, '!')) {
            [$sheetName, $cellAddress] = Worksheet::extractSheetTitle($cellAddress, true, true);
        }

        $worksheet = ($sheetName !== '')
            ? $cell->getWorksheet()->getParentOrThrow()->getSheetByName($sheetName)
            : $cell->getWorksheet();

        return [$cellAddress, $worksheet, $sheetName];
    }
}
