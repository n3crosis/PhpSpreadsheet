<?php

namespace PhpOffice\PhpSpreadsheet\Calculation\MathTrig;

use PhpOffice\PhpSpreadsheet\Calculation\ArrayEnabled;
use PhpOffice\PhpSpreadsheet\Calculation\Exception;
use PhpOffice\PhpSpreadsheet\Calculation\Functions;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ErrorValue;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ExcelError;
use PhpOffice\PhpSpreadsheet\Cell\AddressRange;
use PhpOffice\PhpSpreadsheet\Shared\StringHelper;

class Random
{
    use ArrayEnabled;

    /**
     * RAND.
     *
     * @return float|int Random number
     */
    public static function rand(): int|float
    {
        return mt_rand(0, 10000000) / 10000000;
    }

    /**
     * RANDBETWEEN.
     *
     * @param mixed $min Minimal value
     *                      Or can be an array of values
     * @param mixed $max Maximal value
     *                      Or can be an array of values
     *
     * @return array<mixed>|int|string Random number
     *         If an array of numbers is passed as an argument, then the returned result will also be an array
     *            with the same dimensions
     */
    public static function randBetween(mixed $min, mixed $max): array|string|int
    {
        if (is_array($min) || is_array($max)) {
            return self::evaluateArrayArguments([self::class, __FUNCTION__], $min, $max);
        }

        try {
            $minFloat = (float) Helpers::validateNumericNullBool($min);
            $maxFloat = (float) Helpers::validateNumericNullBool($max);
            if (
                !is_finite($minFloat)
                || !is_finite($maxFloat)
                || $minFloat < (float) PHP_INT_MIN
                || $minFloat >= 9223372036854775808.0
                || $maxFloat < (float) PHP_INT_MIN
                || $maxFloat >= 9223372036854775808.0
            ) {
                return ExcelError::NAN();
            }
            $min = (int) $minFloat;
            $max = (int) $maxFloat;
            if ($max < $min) {
                return ExcelError::NAN();
            }
        } catch (Exception $e) {
            return $e->getMessage();
        }

        return mt_rand($min, $max);
    }

    /**
     * RANDARRAY.
     *
     * Generates a list of sequential numbers in an array.
     *
     * Excel Function:
     *      RANDARRAY([rows],[columns],[start],[step])
     *
     * @param mixed $rows the number of rows to return, defaults to 1
     * @param mixed $columns the number of columns to return, defaults to 1
     * @param mixed $min the minimum number to be returned, defaults to 0
     * @param mixed $max the maximum number to be returned, defaults to 1
     * @param mixed $wholeNumber the type of numbers to return:
     *                             False - Decimal numbers to 15 decimal places. (default)
     *                             True - Whole (integer) numbers
     *
     * @return array<mixed>|string The resulting array, or a string containing an error
     */
    public static function randArray(mixed $rows = 1, mixed $columns = 1, mixed $min = 0, mixed $max = 1, mixed $wholeNumber = false): string|array
    {
        try {
            $rowsFloat = (float) Helpers::validateNumericNullSubstitution($rows, 1);
            if (!is_finite($rowsFloat) || $rowsFloat <= 0.0 || $rowsFloat > AddressRange::MAX_ROW) {
                return ExcelError::NAN();
            }
            $rows = (int) $rowsFloat;
            Helpers::validatePositive($rows);
            $columnsFloat = (float) Helpers::validateNumericNullSubstitution($columns, 1);
            if (!is_finite($columnsFloat) || $columnsFloat <= 0.0 || $columnsFloat > AddressRange::MAX_COLUMN_INT) {
                return ExcelError::NAN();
            }
            $columns = (int) $columnsFloat;
            Helpers::validatePositive($columns);
            $min = Helpers::validateNumericNullSubstitution($min, 0);
            $max = Helpers::validateNumericNullSubstitution($max, 1);

            if ($max <= $min) {
                return ExcelError::VALUE();
            }
        } catch (Exception $e) {
            return $e->getMessage();
        }

        $wholeNumber = Functions::flattenSingleValue($wholeNumber) ?? false;
        if (ErrorValue::isError($wholeNumber, true)) {
            return StringHelper::convertToString($wholeNumber);
        }
        if (!is_bool($wholeNumber)) {
            if (is_numeric($wholeNumber)) {
                $wholeNumber = (bool) (float) $wholeNumber;
            } else {
                return ExcelError::VALUE();
            }
        }

        if ($wholeNumber) {
            $minFloat = (float) $min;
            $maxFloat = (float) $max;
            if (
                !is_finite($minFloat)
                || !is_finite($maxFloat)
                || $minFloat < (float) PHP_INT_MIN
                || $minFloat >= 9223372036854775808.0
                || $maxFloat < (float) PHP_INT_MIN
                || $maxFloat >= 9223372036854775808.0
            ) {
                return ExcelError::NAN();
            }
            $minInt = (int) $minFloat;
            $maxInt = (int) $maxFloat;
            if ($maxInt < $minInt) {
                return ExcelError::VALUE();
            }

            return array_chunk(
                array_map(
                    static fn (): int => mt_rand($minInt, $maxInt),
                    array_fill(0, $rows * $columns, $minInt)
                ),
                max($columns, 1)
            );
        }

        return array_chunk(
            array_map(
                static fn (): float => (mt_rand() / mt_getrandmax()) * ($max - $min) + $min,
                array_fill(0, $rows * $columns, $min)
            ),
            max($columns, 1)
        );
    }
}
