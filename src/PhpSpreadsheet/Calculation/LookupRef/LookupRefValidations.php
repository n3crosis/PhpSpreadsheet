<?php

namespace PhpOffice\PhpSpreadsheet\Calculation\LookupRef;

use PhpOffice\PhpSpreadsheet\Calculation\Exception;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ErrorValue;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ExcelError;

class LookupRefValidations
{
    public static function validateInt(mixed $value): int
    {
        if (!is_numeric($value)) {
            if (is_string($value) && ErrorValue::isError($value, true)) {
                throw new Exception($value);
            }

            throw new Exception(ExcelError::VALUE());
        }

        $floatValue = floor((float) $value);
        if (!is_finite($floatValue) || $floatValue < (float) PHP_INT_MIN) {
            throw new Exception(ExcelError::VALUE());
        }
        if ($floatValue >= 9223372036854775808.0) {
            return PHP_INT_MAX;
        }

        return (int) $floatValue;
    }

    public static function validatePositiveInt(mixed $value, bool $allowZero = true): int
    {
        $value = self::validateInt($value);

        if (($allowZero === false && $value <= 0) || $value < 0) {
            throw new Exception(ExcelError::VALUE());
        }

        return $value;
    }
}
