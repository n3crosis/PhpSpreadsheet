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

        $floatVal = floor((float) $value);
        if (!is_finite($floatVal)) {
            throw new Exception(ExcelError::VALUE());
        }
        if ($floatVal >= (float) PHP_INT_MAX) {
            return PHP_INT_MAX;
        }
        if ($floatVal <= (float) PHP_INT_MIN) {
            return PHP_INT_MIN;
        }

        return (int) $floatVal;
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
