<?php

namespace PhpOffice\PhpSpreadsheet\Calculation\Engine;

use PhpOffice\PhpSpreadsheet\Calculation\Exception;
use PhpOffice\PhpSpreadsheet\Calculation\Functions;

class ArrayArgumentProcessor
{
    private static ArrayArgumentHelper $arrayArgumentHelper;

    /** @return mixed[] */
    public static function processArguments(
        ArrayArgumentHelper $arrayArgumentHelper,
        callable $method,
        mixed ...$arguments
    ): array {
        self::$arrayArgumentHelper = $arrayArgumentHelper;

        if (self::$arrayArgumentHelper->hasArrayArgument() === false) {
            return [$method(...$arguments)];
        }

        if (self::$arrayArgumentHelper->arrayArguments() === 1) {
            $nthArgument = self::$arrayArgumentHelper->getFirstArrayArgumentNumber();

            return self::evaluateNthArgumentAsArray($method, $nthArgument, ...$arguments);
        }

        $singleRowVectorIndex = self::$arrayArgumentHelper->getSingleRowVector();
        $singleColumnVectorIndex = self::$arrayArgumentHelper->getSingleColumnVector();

        if ($singleRowVectorIndex !== null && $singleColumnVectorIndex !== null) {
            // Basic logic for a single row vector and a single column vector
            return self::evaluateVectorPair($method, $singleRowVectorIndex, $singleColumnVectorIndex, ...$arguments);
        }

        $matrixPair = self::$arrayArgumentHelper->getMatrixPair();
        if ($matrixPair !== []) {
            if (
                (self::$arrayArgumentHelper->isVector($matrixPair[0]) === true
                    && self::$arrayArgumentHelper->isVector($matrixPair[1]) === false)
                || (self::$arrayArgumentHelper->isVector($matrixPair[0]) === false
                    && self::$arrayArgumentHelper->isVector($matrixPair[1]) === true)
            ) {
                // Logic for a matrix and a vector (row or column)
                return self::evaluateVectorMatrixPair($method, $matrixPair, ...$arguments);
            }

            // Logic for matrix/matrix, column vector/column vector or row vector/row vector
            return self::evaluateMatrixPair($method, $matrixPair, ...$arguments);
        }

        // Still need to work out the logic for more than two array arguments,
        // For the moment, we're throwing an Exception when we initialise the ArrayArgumentHelper
        return ['#VALUE!'];
    }

    /**
     * @param int[] $matrixIndexes
     *
     * @return mixed[]
     */
    private static function evaluateVectorMatrixPair(callable $method, array $matrixIndexes, mixed ...$arguments): array
    {
        $matrix2 = array_pop($matrixIndexes) ?? throw new Exception('empty array 2');
        /** @var mixed[][] $matrixValues2 */
        $matrixValues2 = array_map(
            static fn (mixed $row): array => is_array($row) ? array_values($row) : [$row],
            array_values((array) $arguments[$matrix2])
        );
        $matrix1 = array_pop($matrixIndexes) ?? throw new Exception('empty array 1');
        /** @var mixed[][] $matrixValues1 */
        $matrixValues1 = array_map(
            static fn (mixed $row): array => is_array($row) ? array_values($row) : [$row],
            array_values((array) $arguments[$matrix1])
        );

        /** @var non-empty-array<int> */
        $matrix12 = [$matrix1, $matrix2];
        $rows = min(array_map(self::$arrayArgumentHelper->rowCount(...), $matrix12));
        $columns = min(array_map(self::$arrayArgumentHelper->columnCount(...), $matrix12));

        if ($rows === 1) {
            $rows = max(array_map(self::$arrayArgumentHelper->rowCount(...), $matrix12));
        }
        if ($columns === 1) {
            $columns = max(array_map(self::$arrayArgumentHelper->columnCount(...), $matrix12));
        }

        $result = [];
        for ($rowIndex = 0; $rowIndex < $rows; ++$rowIndex) {
            for ($columnIndex = 0; $columnIndex < $columns; ++$columnIndex) {
                $rowIndex1 = self::$arrayArgumentHelper->isRowVector($matrix1) ? 0 : $rowIndex;
                $columnIndex1 = self::$arrayArgumentHelper->isColumnVector($matrix1) ? 0 : $columnIndex;
                $value1 = $matrixValues1[$rowIndex1][$columnIndex1];
                $rowIndex2 = self::$arrayArgumentHelper->isRowVector($matrix2) ? 0 : $rowIndex;
                $columnIndex2 = self::$arrayArgumentHelper->isColumnVector($matrix2) ? 0 : $columnIndex;
                $value2 = $matrixValues2[$rowIndex2][$columnIndex2];
                $arguments[$matrix1] = $value1;
                $arguments[$matrix2] = $value2;

                $result[$rowIndex][$columnIndex] = $method(...$arguments);
            }
        }

        return $result;
    }

    /**
     * @param array<int|string> $matrixIndexes
     *
     * @return mixed[]
     */
    private static function evaluateMatrixPair(callable $method, array $matrixIndexes, mixed ...$arguments): array
    {
        /** @var int|string */
        $matrix2 = array_pop($matrixIndexes);
        /** @var mixed[][] $matrixValues2 */
        $matrixValues2 = $arguments[$matrix2];
        /** @var int|string */
        $matrix1 = array_pop($matrixIndexes);
        /** @var mixed[][] $matrixValues1 */
        $matrixValues1 = $arguments[$matrix1];

        $rows1 = array_values($matrixValues1);
        $rows2 = array_values($matrixValues2);
        $rowKeys1 = array_keys($matrixValues1);
        $rowCount = min(count($rows1), count($rows2));

        $result = [];
        for ($r = 0; $r < $rowCount; ++$r) {
            if (!is_array($rows1[$r]) || !is_array($rows2[$r])) {
                continue;
            }
            $cols1 = array_values($rows1[$r]);
            $cols2 = array_values($rows2[$r]);
            $colKeys1 = array_keys($rows1[$r]);
            $colCount = min(count($cols1), count($cols2));
            for ($c = 0; $c < $colCount; ++$c) {
                $arguments[$matrix1] = $cols1[$c];
                $arguments[$matrix2] = $cols2[$c];

                $result[$rowKeys1[$r]][$colKeys1[$c]] = $method(...$arguments);
            }
        }

        return $result;
    }

    /** @return mixed[] */
    private static function evaluateVectorPair(callable $method, int $rowIndex, int $columnIndex, mixed ...$arguments): array
    {
        $rowVector = Functions::flattenArray($arguments[$rowIndex]);
        $columnVector = Functions::flattenArray($arguments[$columnIndex]);

        $result = [];
        foreach ($columnVector as $column) {
            $rowResults = [];
            foreach ($rowVector as $row) {
                $arguments[$rowIndex] = $row;
                $arguments[$columnIndex] = $column;

                $rowResults[] = $method(...$arguments);
            }
            $result[] = $rowResults;
        }

        return $result;
    }

    /**
     * Note, offset is from 1 (for the first argument) rather than from 0.
     *
     * @return mixed[]
     */
    private static function evaluateNthArgumentAsArray(callable $method, int $nthArgument, mixed ...$arguments): array
    {
        $values = array_slice($arguments, $nthArgument - 1, 1);
        /** @var mixed[] $values */
        $values = array_pop($values);

        $result = [];
        foreach ($values as $value) {
            $arguments[$nthArgument - 1] = $value;
            $result[] = $method(...$arguments);
        }

        return $result;
    }
}
