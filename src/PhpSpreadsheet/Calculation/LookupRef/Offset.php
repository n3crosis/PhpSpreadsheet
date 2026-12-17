<?php

namespace PhpOffice\PhpSpreadsheet\Calculation\LookupRef;

use PhpOffice\PhpSpreadsheet\Calculation\Calculation;
use PhpOffice\PhpSpreadsheet\Calculation\Functions;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ErrorValue;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ExcelError;
use PhpOffice\PhpSpreadsheet\Cell\AddressRange;
use PhpOffice\PhpSpreadsheet\Cell\Cell;
use PhpOffice\PhpSpreadsheet\Cell\Coordinate;
use PhpOffice\PhpSpreadsheet\DefinedName;
use PhpOffice\PhpSpreadsheet\Exception as SpreadsheetException;
use PhpOffice\PhpSpreadsheet\ReferenceHelper;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;

class Offset
{
    /**
     * @var ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int}
     */
    private static ?array $lastSparseRange = null;

    /**
     * OFFSET.
     *
     * Returns a reference to a range that is a specified number of rows and columns from a cell or range of cells.
     * The reference that is returned can be a single cell or a range of cells. You can specify the number of rows and
     * the number of columns to be returned.
     *
     * Excel Function:
     *        =OFFSET(cellAddress, rows, cols, [height], [width])
     *
     * @param null|string $cellAddress The reference from which you want to base the offset.
     *                                     Reference must refer to a cell or range of adjacent cells;
     *                                     otherwise, OFFSET returns the #VALUE! error value.
     * @param int $rows The number of rows, up or down, that you want the upper-left cell to refer to.
     *                        Using 5 as the rows argument specifies that the upper-left cell in the
     *                        reference is five rows below reference. Rows can be positive (which means
     *                        below the starting reference) or negative (which means above the starting
     *                        reference).
     * @param int $columns The number of columns, to the left or right, that you want the upper-left cell
     *                           of the result to refer to. Using 5 as the cols argument specifies that the
     *                           upper-left cell in the reference is five columns to the right of reference.
     *                           Cols can be positive (which means to the right of the starting reference)
     *                           or negative (which means to the left of the starting reference).
     * @param ?int $height The height, in number of rows, that you want the returned reference to be.
     *                          Height must be a positive number.
     * @param ?int $width The width, in number of columns, that you want the returned reference to be.
     *                         Width must be a positive number.
     *
     * @return array<mixed>|string An array containing a cell or range of cells, or a string on error
     */
    public static function OFFSET(?string $cellAddress = null, $rows = 0, $columns = 0, $height = null, $width = null, ?Cell $cell = null): string|array
    {
        self::$lastSparseRange = null;
        $target = self::resolveTarget($cellAddress, $rows, $columns, $height, $width, $cell);
        if (is_string($target)) {
            return $target;
        }

        return self::extractRequiredCells($target[0], $target[1]);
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

    public static function resolveReference(?string $cellAddress = null, mixed $rows = 0, mixed $columns = 0, mixed $height = null, mixed $width = null, ?Cell $cell = null): ?string
    {
        $target = self::resolveTarget($cellAddress, $rows, $columns, $height, $width, $cell);
        if (is_string($target)) {
            return null;
        }

        [$worksheet, $resolvedAddress] = $target;

        return "'" . str_replace("'", "''", $worksheet->getTitle()) . "'!" . $resolvedAddress;
    }

    /** @return array{Worksheet, string}|string */
    private static function resolveTarget(?string $cellAddress = null, mixed $rows = 0, mixed $columns = 0, mixed $height = null, mixed $width = null, ?Cell $cell = null): array|string
    {
        $rows = Functions::flattenSingleValue($rows);
        $columns = Functions::flattenSingleValue($columns);
        $height = Functions::flattenSingleValue($height);
        $width = Functions::flattenSingleValue($width);

        if ($cellAddress === null || $cellAddress === '') {
            return ExcelError::VALUE();
        }
        if (ErrorValue::isError($cellAddress, true)) {
            return $cellAddress;
        }
        foreach ([$rows, $columns, $height, $width] as $offsetArg) {
            if (is_string($offsetArg) && ErrorValue::isError($offsetArg, true)) {
                return $offsetArg;
            }
        }
        $rowsInt = self::coerceOffsetInt($rows, 0);
        $columnsInt = self::coerceOffsetInt($columns, 0);
        $heightInt = $height === null ? null : self::coerceOffsetInt($height, null);
        $widthInt = $width === null ? null : self::coerceOffsetInt($width, null);
        if (
            $rowsInt === null
            || $columnsInt === null
            || ($height !== null && $heightInt === null)
            || ($width !== null && $widthInt === null)
        ) {
            return ExcelError::VALUE();
        }
        if (is_string($rowsInt)) {
            return $rowsInt;
        }
        if (is_string($columnsInt)) {
            return $columnsInt;
        }
        if (is_string($heightInt)) {
            return $heightInt;
        }
        if (is_string($widthInt)) {
            return $widthInt;
        }
        if ($heightInt === 0 || $widthInt === 0) {
            return ExcelError::REF();
        }

        if (!is_object($cell)) {
            return ExcelError::REF();
        }
        $sheet = $cell->getParent()?->getParent(); // worksheet
        if ($sheet !== null) {
            $cellAddress = self::resolveDefinedNameReference($cellAddress, $sheet, $cell);
        }

        [$cellAddress, $worksheet] = self::extractWorksheet($cellAddress, $cell);
        if ($worksheet === null) {
            return ExcelError::REF();
        }

        $cellAddress = Helpers::normalizeRangeOrder($cellAddress);
        $startCell = $endCell = $cellAddress;
        if (strpos($cellAddress, ':')) {
            [$startCell, $endCell] = explode(':', $cellAddress);
        }

        try {
            [$startCellColumn, $startCellRow] = Coordinate::indexesFromString($startCell);
            [$endCellColumnInt, $endCellRow] = Coordinate::indexesFromString($endCell);
        } catch (SpreadsheetException) {
            return ExcelError::VALUE();
        }
        if ($startCellColumn > $endCellColumnInt) {
            [$startCellColumn, $endCellColumnInt] = [$endCellColumnInt, $startCellColumn];
        }
        if ($startCellRow > $endCellRow) {
            [$startCellRow, $endCellRow] = [$endCellRow, $startCellRow];
        }
        $endCellColumn = Coordinate::stringFromColumnIndex($endCellColumnInt);

        $startCellRow += $rowsInt;
        $startCellColumn += $columnsInt - 1;

        if (
            $startCellRow <= 0
            || $startCellRow > AddressRange::MAX_ROW
            || $startCellColumn < 0
            || $startCellColumn >= AddressRange::MAX_COLUMN_INT
        ) {
            return ExcelError::REF();
        }

        if ($widthInt !== null && $widthInt < 0) {
            $endCellColumn = $startCellColumn;
            $startCellColumn = $startCellColumn + $widthInt + 1;
        } else {
            $endCellColumn = self::adjustEndCellColumnForWidth($endCellColumn, $widthInt, $startCellColumn, $columnsInt);
        }

        if ($heightInt !== null && $heightInt < 0) {
            $endCellRow = $startCellRow;
            $startCellRow = $startCellRow + $heightInt + 1;
        } else {
            $endCellRow = self::adjustEndCellRowForHeight($heightInt, $startCellRow, $rowsInt, $endCellRow);
        }

        if (
            $startCellRow <= 0
            || $startCellColumn < 0
            || $endCellRow <= 0
            || $endCellRow > AddressRange::MAX_ROW
            || $endCellColumn < 0
            || $endCellColumn >= AddressRange::MAX_COLUMN_INT
        ) {
            return ExcelError::REF();
        }
        $startCellColumnStr = Coordinate::stringFromColumnIndex($startCellColumn + 1);
        $endCellColumnStr = Coordinate::stringFromColumnIndex($endCellColumn + 1);

        $cellAddress = "{$startCellColumnStr}{$startCellRow}";
        if (($startCellColumnStr != $endCellColumnStr) || ($startCellRow != $endCellRow)) {
            $cellAddress .= ":{$endCellColumnStr}{$endCellRow}";
        }

        return [$worksheet, $cellAddress];
    }

    private static function coerceOffsetInt(mixed $value, ?int $defaultForNull): int|string|null
    {
        if ($value === null) {
            return $defaultForNull;
        }
        if (is_int($value)) {
            return abs($value) > AddressRange::MAX_ROW ? ExcelError::REF() : $value;
        }
        if (is_bool($value)) {
            return (int) $value;
        }
        if (is_float($value)) {
            if (!is_finite($value)) {
                return null;
            }

            return abs($value) >= AddressRange::MAX_ROW + 1 ? ExcelError::REF() : (int) $value;
        }
        if (is_string($value) && is_numeric($value)) {
            $num = 0 + $value;
            $floatNum = (float) $num;
            if (!is_finite($floatNum)) {
                return null;
            }

            return abs($floatNum) >= AddressRange::MAX_ROW + 1 ? ExcelError::REF() : (int) $num;
        }

        return null;
    }

    /** @return mixed[] */
    private static function extractRequiredCells(?Worksheet $worksheet, string $cellAddress): array
    {
        if ($worksheet !== null && str_contains($cellAddress, ':')) {
            if (Indirect::isSparseRangeResultAllowed()) {
                $sparse = Indirect::extractSparseRangeIfEligible($worksheet, $cellAddress);
                if ($sparse !== null) {
                    self::$lastSparseRange = $sparse['meta'];

                    return $sparse['values'];
                }
            }
            [$startCell, $endCell] = explode(':', $cellAddress, 2);
            [$startCol, $startRow] = Coordinate::indexesFromString($startCell);
            [$endCol, $endRow] = Coordinate::indexesFromString($endCell);
            $area = (abs($endRow - $startRow) + 1) * (abs($endCol - $startCol) + 1);
            if ($area > Indirect::SPARSE_RANGE_CELL_THRESHOLD) {
                return Calculation::getInstance($worksheet->getParent())
                    ->extractCellRange($cellAddress, $worksheet, false, createCell: false);
            }
        }

        return Calculation::getInstance($worksheet?->getParent())
            ->extractCellRange($cellAddress, $worksheet, false);
    }

    private static function resolveDefinedNameReference(string $cellAddress, Worksheet $sheet, Cell $cell): string
    {
        $sheetName = '';
        $nameToResolve = ltrim($cellAddress, '=');
        if (str_contains($nameToResolve, '!')) {
            [$sheetName, $nameToResolve] = Worksheet::extractSheetTitle($nameToResolve, true, true);
        }
        $definedName = DefinedName::resolveName((string) $nameToResolve, $sheet, (string) $sheetName);
        if ($definedName === null || $definedName->isFormula()) {
            return $cellAddress;
        }
        $rawValue = $definedName->getValue();
        $formula = str_starts_with($rawValue, '=') ? $rawValue : '=' . $rawValue;
        $adjusted = ReferenceHelper::getInstance()->updateFormulaReferencesAnyWorksheet(
            $formula,
            Coordinate::columnIndexFromString($cell->getColumn()) - 1,
            $cell->getRow() - 1
        );
        $resolved = Helpers::normalizeRangeOrder(ltrim($adjusted, '='));
        $targetSheet = $definedName->getWorksheet();
        if (!str_contains($resolved, '!') && $targetSheet !== null && $targetSheet !== $sheet) {
            return "'" . str_replace("'", "''", $targetSheet->getTitle()) . "'!" . $resolved;
        }

        return $resolved;
    }

    /** @return array{string, ?Worksheet} */
    private static function extractWorksheet(?string $cellAddress, Cell $cell): array
    {
        $cellAddress = self::assessCellAddress($cellAddress ?? '', $cell);

        $sheetName = '';
        if (str_contains($cellAddress, '!')) {
            [$sheetName, $cellAddress] = Worksheet::extractSheetTitle($cellAddress, true, true);
        }

        $worksheet = ($sheetName !== '')
            ? $cell->getWorksheet()->getParentOrThrow()->getSheetByName($sheetName)
            : $cell->getWorksheet();

        return [$cellAddress, $worksheet];
    }

    private static function assessCellAddress(string $cellAddress, Cell $cell): string
    {
        if (preg_match('/^' . Calculation::CALCULATION_REGEXP_DEFINEDNAME . '$/mui', $cellAddress) !== false) {
            $cellAddress = Functions::expandDefinedName($cellAddress, $cell);
        }

        return $cellAddress;
    }

    /**
     * @param null|object|scalar $width
     * @param scalar $columns
     */
    private static function adjustEndCellColumnForWidth(string $endCellColumn, $width, int $startCellColumn, $columns): int
    {
        $endCellColumn = Coordinate::columnIndexFromString($endCellColumn) - 1;
        if (($width !== null) && (!is_object($width))) {
            $endCellColumn = $startCellColumn + (int) $width - 1;
        } else {
            $endCellColumn += (int) $columns;
        }

        return $endCellColumn;
    }

    /**
     * @param null|object|scalar $height
     * @param scalar $rows
     */
    private static function adjustEndCellRowForHeight($height, int $startCellRow, $rows, int $endCellRow): int
    {
        if (($height !== null) && (!is_object($height))) {
            $endCellRow = $startCellRow + (int) $height - 1;
        } else {
            $endCellRow += (int) $rows;
        }

        return $endCellRow;
    }
}
