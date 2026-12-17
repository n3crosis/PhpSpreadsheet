<?php

namespace PhpOffice\PhpSpreadsheet\Calculation\LookupRef;

use PhpOffice\PhpSpreadsheet\Calculation\Information\ExcelError;

class Vstack
{
    /**
     * Excel function VSTACK.
     *
     * @return mixed[]
     */
    public static function vstack(mixed ...$inputData): array|string
    {
        $returnMatrix = [];

        $columns = 0;
        /** @var list<mixed[]> $normalized */
        $normalized = [];
        foreach ($inputData as $matrix) {
            if (!is_array($matrix)) {
                $matrix = [[$matrix]];
                $count = 1;
            } elseif ($matrix === []) {
                $count = 0;
            } else {
                $firstRow = reset($matrix);
                if (!is_array($firstRow)) {
                    $matrix = [$matrix];
                    $count = count($matrix[0]);
                } else {
                    $count = count($firstRow);
                }
            }
            $normalized[] = $matrix;
            $columns = max($columns, $count);
        }

        foreach ($normalized as $matrix) {
            foreach ($matrix as $row) {
                if (!is_array($row)) {
                    $row = [$row];
                }
                $returnMatrix[] = array_values(array_pad($row, $columns, ExcelError::NA()));
            }
        }

        return $returnMatrix;
    }
}
