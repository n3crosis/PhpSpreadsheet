<?php

namespace PhpOffice\PhpSpreadsheet\Calculation\Statistical\Averages;

use PhpOffice\PhpSpreadsheet\Calculation\Functions;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ErrorValue;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ExcelError;
use PhpOffice\PhpSpreadsheet\Calculation\MathTrig;
use PhpOffice\PhpSpreadsheet\Calculation\Statistical\Averages;
use PhpOffice\PhpSpreadsheet\Calculation\Statistical\Counts;
use PhpOffice\PhpSpreadsheet\Calculation\Statistical\Minimum;

class Mean
{
    /**
     * GEOMEAN.
     *
     * Returns the geometric mean of an array or range of positive data. For example, you
     *        can use GEOMEAN to calculate average growth rate given compound interest with
     *        variable rates.
     *
     * Excel Function:
     *        GEOMEAN(value1[,value2[, ...]])
     *
     * @param mixed ...$args Data values
     */
    public static function geometric(mixed ...$args): float|int|string
    {
        $includeRefBooleans = Functions::getCompatibilityMode() === Functions::COMPATIBILITY_OPENOFFICE;
        $values = [];

        foreach (MathTrig\Helpers::flattenArgsWithOrigin($args) as [$arg, $isLiteral]) {
            if (is_string($arg) && ErrorValue::isError($arg, true)) {
                return $arg;
            }
            if (is_int($arg) || is_float($arg)) {
                $values[] = (float) $arg;
            } elseif (is_bool($arg)) {
                if ($isLiteral || $includeRefBooleans) {
                    $values[] = (float) (int) $arg;
                }
            } elseif ($isLiteral && is_string($arg)) {
                if (is_numeric($arg)) {
                    $values[] = (float) (0 + $arg);
                } else {
                    return ExcelError::VALUE();
                }
            }
        }

        $count = count($values);
        if ($count === 0) {
            return ExcelError::NAN();
        }

        $product = 1.0;
        $needsLogSpace = false;
        foreach ($values as $value) {
            if ($value <= 0.0 || !is_finite($value)) {
                return ExcelError::NAN();
            }
            if (!$needsLogSpace) {
                $product *= $value;
                if (!is_finite($product) || $product < PHP_FLOAT_MIN) {
                    $needsLogSpace = true;
                }
            }
        }

        if ($count === 1) {
            return $values[0];
        }
        if (!$needsLogSpace) {
            return $count === 2 ? sqrt($product) : ($product ** (1.0 / $count));
        }

        $maxVal = max($values);
        $logMax = log($maxVal);
        $logDiffSum = 0.0;
        foreach ($values as $value) {
            $logDiffSum += log($value) - $logMax;
        }
        if ($logDiffSum === 0.0) {
            return $maxVal;
        }
        $scaled = exp($logMax + ($logDiffSum / $count));
        if (is_finite($scaled) && $scaled > 0.0) {
            return $scaled;
        }

        return $maxVal * exp($logDiffSum / $count);
    }

    /**
     * HARMEAN.
     *
     * Returns the harmonic mean of a data set. The harmonic mean is the reciprocal of the
     *        arithmetic mean of reciprocals.
     *
     * Excel Function:
     *        HARMEAN(value1[,value2[, ...]])
     *
     * @param mixed ...$args Data values
     */
    public static function harmonic(mixed ...$args): string|float|int
    {
        // Loop through arguments
        $aArgs = Functions::flattenArray($args);
        if (Minimum::min($aArgs) < 0) {
            return ExcelError::NAN();
        }

        $returnValue = 0;
        $aCount = 0;
        foreach ($aArgs as $arg) {
            // Is it a numeric value?
            if ((is_numeric($arg)) && (!is_string($arg))) {
                if ($arg <= 0) {
                    return ExcelError::NAN();
                }
                $returnValue += (1 / $arg);
                ++$aCount;
            }
        }

        // Return
        if ($aCount > 0) {
            return 1 / ($returnValue / $aCount);
        }

        return ExcelError::NA();
    }

    /**
     * TRIMMEAN.
     *
     * Returns the mean of the interior of a data set. TRIMMEAN calculates the mean
     *        taken by excluding a percentage of data points from the top and bottom tails
     *        of a data set.
     *
     * Excel Function:
     *        TRIMEAN(value1[,value2[, ...]], $discard)
     *
     * @param mixed $args Data values
     */
    public static function trim(mixed ...$args): float|string
    {
        $aArgs = Functions::flattenArray($args);

        // Calculate
        $percent = array_pop($aArgs);

        if ((is_numeric($percent)) && (!is_string($percent))) {
            if (($percent < 0) || ($percent > 1)) {
                return ExcelError::NAN();
            }

            $mArgs = [];
            foreach ($aArgs as $arg) {
                // Is it a numeric value?
                if ((is_numeric($arg)) && (!is_string($arg))) {
                    $mArgs[] = $arg;
                }
            }

            $discard = floor(Counts::COUNT($mArgs) * $percent / 2);
            sort($mArgs);

            for ($i = 0; $i < $discard; ++$i) {
                array_pop($mArgs);
                array_shift($mArgs);
            }

            return Averages::average($mArgs);
        }

        return ExcelError::VALUE();
    }
}
