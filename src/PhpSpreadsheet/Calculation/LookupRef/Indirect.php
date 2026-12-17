<?php

namespace PhpOffice\PhpSpreadsheet\Calculation\LookupRef;

use Exception;
use PhpOffice\PhpSpreadsheet\Calculation\Calculation;
use PhpOffice\PhpSpreadsheet\Calculation\Functions;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ExcelError;
use PhpOffice\PhpSpreadsheet\Cell\AddressRange;
use PhpOffice\PhpSpreadsheet\Cell\Cell;
use PhpOffice\PhpSpreadsheet\Cell\Coordinate;
use PhpOffice\PhpSpreadsheet\Exception as SpreadsheetException;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;

class Indirect
{
    /** @internal */
    public const SPARSE_RANGE_CELL_THRESHOLD = 16384;

    private static ?string $lastResolvedReference = null;

    /** @var ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int} */
    private static ?array $lastSparseRange = null;

    private static bool $allowSparseRangeResult = false;

    /** @internal */
    public static function setAllowSparseRangeResult(bool $allow): void
    {
        self::$allowSparseRangeResult = $allow;
    }

    /** @internal */
    public static function isSparseRangeResultAllowed(): bool
    {
        return self::$allowSparseRangeResult;
    }

    /**
     * Determine whether cell address is in A1 (true) or R1C1 (false) format.
     *
     * @param mixed $a1fmt Expect bool Helpers::CELLADDRESS_USE_A1 or CELLADDRESS_USE_R1C1,
     *                      but can be provided as numeric which is cast to bool
     */
    private static function a1Format(mixed $a1fmt): bool
    {
        $a1fmt = Functions::flattenSingleValue($a1fmt);
        if ($a1fmt === null) {
            return Helpers::CELLADDRESS_USE_A1;
        }
        if (is_string($a1fmt)) {
            throw new Exception(ExcelError::VALUE());
        }

        return (bool) $a1fmt;
    }

    /**
     * Convert cellAddress to string, verify not null string.
     *
     * @param null|mixed[]|string $cellAddress
     */
    private static function validateAddress(array|string|null $cellAddress): string
    {
        $cellAddress = Functions::flattenSingleValue($cellAddress);
        if (!is_string($cellAddress) || !$cellAddress) {
            throw new Exception(ExcelError::REF());
        }

        return $cellAddress;
    }

    /**
     * INDIRECT.
     *
     * Returns the reference specified by a text string.
     * References are immediately evaluated to display their contents.
     *
     * Excel Function:
     *        =INDIRECT(cellAddress, bool) where the bool argument is optional
     *
     * @param null|mixed[]|string $cellAddress $cellAddress The cell address of the current cell (containing this formula)
     * @param mixed $a1fmt Expect bool Helpers::CELLADDRESS_USE_A1 or CELLADDRESS_USE_R1C1,
     *                      but can be provided as numeric which is cast to bool
     * @param Cell $cell The current cell (containing this formula)
     *
     * @return mixed[]|string An array containing a cell or range of cells, or a string on error
     */
    public static function INDIRECT($cellAddress, mixed $a1fmt, Cell $cell): string|array
    {
        self::$lastResolvedReference = null;
        self::$lastSparseRange = null;
        $target = self::resolveTarget($cellAddress, $a1fmt, $cell, self::$allowSparseRangeResult);
        if (is_string($target)) {
            return $target;
        }

        [$worksheet, $resolvedAddress, $isWholeRowOrCol, $sparseCoords] = $target;
        if ($sparseCoords !== null) {
            $result = self::extractSparseCells($worksheet, $resolvedAddress, $sparseCoords);
            $cleanAddress = str_replace('$', '', $resolvedAddress);
            $parts = explode(':', $cleanAddress, 2);
            if (count($parts) === 2) {
                [$minCol, $minRow] = Coordinate::indexesFromString($parts[0]);
                [$maxCol, $maxRow] = Coordinate::indexesFromString($parts[1]);
                self::$lastSparseRange = [
                    'worksheet' => $worksheet,
                    'address' => $cleanAddress,
                    'minRow' => min($minRow, $maxRow),
                    'maxRow' => max($minRow, $maxRow),
                    'minCol' => min($minCol, $maxCol),
                    'maxCol' => max($minCol, $maxCol),
                    'populatedCount' => count($sparseCoords),
                    'area' => (abs($maxRow - $minRow) + 1) * (abs($maxCol - $minCol) + 1),
                ];
            }
        } elseif (self::$allowSparseRangeResult && str_contains($resolvedAddress, ':')) {
            $sparseData = self::extractSparseRangeIfEligible($worksheet, $resolvedAddress);
            if ($sparseData !== null) {
                $result = $sparseData['values'];
                self::$lastSparseRange = $sparseData['meta'];
            } else {
                $result = self::extractRequiredCells($worksheet, $resolvedAddress, !$isWholeRowOrCol);
            }
        } else {
            $result = self::extractRequiredCells($worksheet, $resolvedAddress, !$isWholeRowOrCol);
        }
        self::$lastResolvedReference = "'" . str_replace("'", "''", $worksheet->getTitle()) . "'!" . str_replace('$', '', $resolvedAddress);

        return $result;
    }

    /** @internal */
    public static function consumeLastResolvedReference(): ?string
    {
        $ref = self::$lastResolvedReference;
        self::$lastResolvedReference = null;

        return $ref;
    }

    /**
     * @internal
     *
     * @return ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int}
     */
    public static function consumeLastSparseRange(): ?array
    {
        $sparse = self::$lastSparseRange;
        self::$lastSparseRange = null;

        return $sparse;
    }

    public static function resolveReference(mixed $cellAddress, mixed $a1fmt, ?Cell $cell): ?string
    {
        if (!$cell instanceof Cell || (!is_array($cellAddress) && !is_string($cellAddress))) {
            return null;
        }

        $target = self::resolveTarget($cellAddress, $a1fmt, $cell);
        if (is_string($target)) {
            return null;
        }

        [$worksheet, $resolvedAddress] = $target;

        return "'" . str_replace("'", "''", $worksheet->getTitle()) . "'!" . str_replace('$', '', $resolvedAddress);
    }

    /**
     * @param null|mixed[]|string $cellAddress
     *
     * @return array{Worksheet, string, bool, ?list<array{int, int, string}>}|string
     */
    private static function resolveTarget(null|array|string $cellAddress, mixed $a1fmt, Cell $cell, bool $collectSparseCoords = false): array|string
    {
        [$baseCol, $baseRow] = Coordinate::indexesFromString($cell->getCoordinate());

        try {
            $a1 = self::a1Format($a1fmt);
            $cellAddress = self::validateAddress($cellAddress);
        } catch (Exception $e) {
            return $e->getMessage();
        }

        [$cellAddress, $worksheet, $sheetName] = Helpers::extractWorksheet($cellAddress, $cell);
        if ($worksheet === null) {
            return ExcelError::REF();
        }

        $isWholeRowOrCol = false;
        $sparseCoords = null;
        if (
            preg_match('/^' . Calculation::CALCULATION_REGEXP_COLUMNRANGE_RELATIVE . '$/miu', $cellAddress)
            || preg_match('/^' . Calculation::CALCULATION_REGEXP_ROWRANGE_RELATIVE . '$/miu', $cellAddress)
        ) {
            $isWholeRowOrCol = true;
            [$rangeStart, $rangeEnd] = explode(':', $cellAddress, 2);
            [$cellAddress, $sparseCoords] = self::handleRowColumnRanges($worksheet, $rangeStart, $rangeEnd, $collectSparseCoords);
        }

        try {
            [$cellAddress1, $cellAddress2] = Helpers::extractCellAddresses($cellAddress, $a1, $cell->getWorkSheet(), $sheetName, $baseRow, $baseCol);
        } catch (Exception) {
            return ExcelError::REF();
        }

        $targetWorksheet = $worksheet;
        $spreadsheet = $cell->getWorksheet()->getParentOrThrow();
        $addr1Sheet = null;
        $coord1 = $cellAddress1;
        if (str_contains($cellAddress1, '!')) {
            [$s1, $c1] = Worksheet::extractSheetTitle($cellAddress1, true, true);
            if (!is_string($s1) || $s1 === '' || !is_string($c1)) {
                return ExcelError::REF();
            }
            $addr1Sheet = $spreadsheet->getSheetByName($s1);
            if ($addr1Sheet === null) {
                return ExcelError::REF();
            }
            $targetWorksheet = $addr1Sheet;
            $coord1 = $c1;
        }
        $coord2 = $cellAddress2;
        if ($cellAddress2 !== null && str_contains($cellAddress2, '!')) {
            [$s2, $c2] = Worksheet::extractSheetTitle($cellAddress2, true, true);
            if (!is_string($s2) || $s2 === '' || !is_string($c2)) {
                return ExcelError::REF();
            }
            $addr2Sheet = $spreadsheet->getSheetByName($s2);
            if ($addr2Sheet === null || $addr1Sheet === null || $addr2Sheet !== $addr1Sheet) {
                return ExcelError::REF();
            }
            $targetWorksheet = $addr2Sheet;
            $coord2 = $c2;
        }
        $resolvedCoord = $coord2 !== null ? "{$coord1}:{$coord2}" : $coord1;

        if (
            (!preg_match('/^' . Calculation::CALCULATION_REGEXP_CELLREF . '$/miuD', $cellAddress1))
            || (($cellAddress2 !== null) && (!preg_match('/^' . Calculation::CALCULATION_REGEXP_CELLREF . '$/miuD', $cellAddress2)))
            || !self::isWithinWorksheetBounds($coord1)
            || ($coord2 !== null && !self::isWithinWorksheetBounds($coord2))
        ) {
            return ExcelError::REF();
        }

        return [$targetWorksheet, $resolvedCoord, $isWholeRowOrCol, $sparseCoords];
    }

    /** @internal */
    public static function isWithinWorksheetBounds(string $address): bool
    {
        [, $coordinate] = Worksheet::extractSheetTitle($address, true, true);
        $coordinate = str_replace('$', '', (string) $coordinate);
        if (preg_match('/^([A-Z]{1,3})([1-9]\d*)$/iD', $coordinate, $match) !== 1) {
            return false;
        }

        try {
            $columnIndex = Coordinate::columnIndexFromString($match[1]);
        } catch (SpreadsheetException) {
            return false;
        }
        $rowIndex = (int) $match[2];

        return $columnIndex >= 1
            && $columnIndex <= AddressRange::MAX_COLUMN_INT
            && $rowIndex >= 1
            && $rowIndex <= AddressRange::MAX_ROW;
    }

    /**
     * Extract range values.
     *
     * @return mixed[] Array of values in range if range contains more than one element.
     *                  Otherwise, a single value is returned.
     */
    private static function extractRequiredCells(?Worksheet $worksheet, string $cellAddress, bool $createCell = true): array
    {
        return Calculation::getInstance($worksheet?->getParent())
            ->extractCellRange($cellAddress, $worksheet, false, createCell: $createCell);
    }

    /**
     * Extract populated cells directly for huge sparse whole-row / whole-column ranges
     * without materializing millions of empty cell coordinates.
     *
     * @internal
     *
     * @param list<array{int, int, string}> $sparseCoords
     *
     * @return mixed[]
     */
    public static function extractSparseCells(Worksheet $worksheet, string $resolvedAddress, array $sparseCoords): array
    {
        if ($sparseCoords === []) {
            $firstCoord = explode(':', $resolvedAddress)[0];
            [$colStr, $rowStr] = Coordinate::coordinateFromString($firstCoord);

            return [(int) $rowStr => [$colStr => null]];
        }

        usort($sparseCoords, static fn (array $a, array $b): int => ($a[0] <=> $b[0]) ?: ($a[1] <=> $b[1]));
        $calc = Calculation::getInstance($worksheet->getParent());
        $isArrayMode = $calc->getInstanceArrayReturnType() === Calculation::RETURN_ARRAY_AS_ARRAY;
        /** @var array<int, array<string, mixed>> $returnValue */
        $returnValue = [];
        foreach ($sparseCoords as [$rowIdx, $colIdx, $coord]) {
            $temp = $worksheet->getCell($coord)->getCalculatedValue(false);
            if ($isArrayMode) {
                while (is_array($temp)) {
                    $temp = array_shift($temp);
                }
            }
            $colStr = Coordinate::stringFromColumnIndex($colIdx);
            $returnValue[$rowIdx][$colStr] = $temp;
        }

        return $returnValue;
    }

    /**
     * Extract a large sparse rectangular range lazily without materializing empty cells.
     *
     * @internal
     *
     * @return ?array{values: mixed[], meta: array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int}}
     */
    public static function extractSparseRangeIfEligible(Worksheet $worksheet, string $cellAddress): ?array
    {
        if (!str_contains($cellAddress, ':')) {
            return null;
        }
        $cleanAddress = str_replace('$', '', $cellAddress);
        [$startCell, $endCell] = explode(':', $cleanAddress, 2);
        [$startCol, $startRow] = Coordinate::indexesFromString($startCell);
        [$endCol, $endRow] = Coordinate::indexesFromString($endCell);
        $minRow = min($startRow, $endRow);
        $maxRow = max($startRow, $endRow);
        $minCol = min($startCol, $endCol);
        $maxCol = max($startCol, $endCol);
        $area = ($maxRow - $minRow + 1) * ($maxCol - $minCol + 1);
        if ($area <= self::SPARSE_RANGE_CELL_THRESHOLD) {
            return null;
        }
        /** @var list<array{int, int, string}> $inRange */
        $inRange = [];
        foreach ($worksheet->getCoordinates(false) as $coord) {
            [$colIdx, $rowIdx] = Coordinate::indexesFromString($coord);
            if ($rowIdx >= $minRow && $rowIdx <= $maxRow && $colIdx >= $minCol && $colIdx <= $maxCol) {
                $inRange[] = [$rowIdx, $colIdx, $coord];
            }
        }
        if ((count($inRange) * 4) >= $area) {
            return null;
        }

        $values = self::extractSparseCells($worksheet, $cleanAddress, $inRange);

        return [
            'values' => $values,
            'meta' => [
                'worksheet' => $worksheet,
                'address' => $cleanAddress,
                'minRow' => $minRow,
                'maxRow' => $maxRow,
                'minCol' => $minCol,
                'maxCol' => $maxCol,
                'populatedCount' => count($inRange),
                'area' => $area,
            ],
        ];
    }

    /**
     * @return array{string, ?list<array{int, int, string}>}
     */
    private static function handleRowColumnRanges(?Worksheet $worksheet, string $start, string $end, bool $collectSparseCoords = false): array
    {
        $startClean = str_replace('$', '', $start);
        $endClean = str_replace('$', '', $end);

        if (ctype_digit($startClean) && ctype_digit($endClean)) {
            if (
                $startClean[0] === '0'
                || $endClean[0] === '0'
                || (int) $startClean < 1
                || (int) $startClean > AddressRange::MAX_ROW
                || (int) $endClean < 1
                || (int) $endClean > AddressRange::MAX_ROW
            ) {
                return ['', null];
            }
            $minRow = min((int) $startClean, (int) $endClean);
            $maxRow = max((int) $startClean, (int) $endClean);
            if ($worksheet !== null) {
                $maxColIndex = 1;
                /** @var list<array{int, int, string}> $inRange */
                $inRange = [];
                foreach ($worksheet->getCoordinates(false) as $coord) {
                    [$colIdx, $rowIdx] = Coordinate::indexesFromString($coord);
                    if ($rowIdx >= $minRow && $rowIdx <= $maxRow) {
                        if ($colIdx > $maxColIndex) {
                            $maxColIndex = $colIdx;
                        }
                        if ($collectSparseCoords) {
                            $inRange[] = [$rowIdx, $colIdx, $coord];
                        }
                    }
                }
                $endColRef = Coordinate::stringFromColumnIndex($maxColIndex);
                $area = ($maxRow - $minRow + 1) * $maxColIndex;
                $sparseCoords = ($collectSparseCoords && $area > self::SPARSE_RANGE_CELL_THRESHOLD && (count($inRange) * 4) < $area)
                    ? $inRange
                    : null;

                return ["A{$minRow}:{$endColRef}{$maxRow}", $sparseCoords];
            }

            return ["A{$minRow}:" . AddressRange::MAX_COLUMN . "{$maxRow}", null];
        } elseif (ctype_alpha($startClean) && ctype_alpha($endClean) && strlen($startClean) <= 3 && strlen($endClean) <= 3) {
            try {
                $startCol = Coordinate::columnIndexFromString($startClean);
                $endCol = Coordinate::columnIndexFromString($endClean);
            } catch (SpreadsheetException) {
                return ['', null];
            }
            if (
                $startCol < 1
                || $startCol > AddressRange::MAX_COLUMN_INT
                || $endCol < 1
                || $endCol > AddressRange::MAX_COLUMN_INT
            ) {
                return ['', null];
            }
            $minCol = min($startCol, $endCol);
            $maxCol = max($startCol, $endCol);
            $minColStr = Coordinate::stringFromColumnIndex($minCol);
            $maxColStr = Coordinate::stringFromColumnIndex($maxCol);
            if ($worksheet !== null) {
                $endRowRef = 1;
                /** @var list<array{int, int, string}> $inRange */
                $inRange = [];
                foreach ($worksheet->getCoordinates(false) as $coord) {
                    [$colIdx, $rowIdx] = Coordinate::indexesFromString($coord);
                    if ($colIdx >= $minCol && $colIdx <= $maxCol) {
                        if ($rowIdx > $endRowRef) {
                            $endRowRef = $rowIdx;
                        }
                        if ($collectSparseCoords) {
                            $inRange[] = [$rowIdx, $colIdx, $coord];
                        }
                    }
                }
                $area = $endRowRef * ($maxCol - $minCol + 1);
                $sparseCoords = ($collectSparseCoords && $area > self::SPARSE_RANGE_CELL_THRESHOLD && (count($inRange) * 4) < $area)
                    ? $inRange
                    : null;

                return ["{$minColStr}1:{$maxColStr}{$endRowRef}", $sparseCoords];
            }

            return ["{$minColStr}1:{$maxColStr}" . AddressRange::MAX_ROW, null];
        }

        return ["{$start}:{$end}", null];
    }
}
