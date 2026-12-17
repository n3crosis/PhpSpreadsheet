<?php

namespace PhpOffice\PhpSpreadsheet\Calculation\Financial\CashFlow\Variable;

use PhpOffice\PhpSpreadsheet\Calculation\Exception;
use PhpOffice\PhpSpreadsheet\Calculation\Financial\CashFlow\CashFlowValidations;
use PhpOffice\PhpSpreadsheet\Calculation\Functions;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ErrorValue;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ExcelError;

class Periodic
{
    const FINANCIAL_MAX_ITERATIONS = 128;

    const FINANCIAL_PRECISION = 1.0e-08;

    /**
     * IRR.
     *
     * Returns the internal rate of return for a series of cash flows represented by the numbers in values.
     * These cash flows do not have to be even, as they would be for an annuity. However, the cash flows must occur
     * at regular intervals, such as monthly or annually. The internal rate of return is the interest rate received
     * for an investment consisting of payments (negative values) and income (positive values) that occur at regular
     * periods.
     *
     * Excel Function:
     *        IRR(values[,guess])
     *
     * @param mixed $values An array or a reference to cells that contain numbers for which you want
     *                                    to calculate the internal rate of return.
     *                                Values must contain at least one positive value and one negative value to
     *                                    calculate the internal rate of return.
     * @param mixed $guess A number that you guess is close to the result of IRR
     */
    public static function rate(mixed $values, mixed $guess = 0.1): string|float
    {
        if (!is_array($values)) {
            if (is_string($values) && ErrorValue::isError($values, true)) {
                return $values;
            }

            return ExcelError::VALUE();
        }
        $guess = Functions::flattenSingleValue($guess);
        if (is_string($guess) && ErrorValue::isError($guess, true)) {
            return $guess;
        }
        $guess ??= 0.1;
        if (!is_numeric($guess)) {
            return ExcelError::VALUE();
        }
        $values = Functions::flattenArray($values);
        $numericValues = [];
        $hasPositive = false;
        $hasNegative = false;
        foreach ($values as $v) {
            if (is_string($v) && ErrorValue::isError($v, true)) {
                return $v;
            }
            if (is_int($v) || is_float($v)) {
                $floatVal = (float) $v;
                $numericValues[] = $floatVal;
                if ($floatVal > 0.0) {
                    $hasPositive = true;
                } elseif ($floatVal < 0.0) {
                    $hasNegative = true;
                }
            }
        }
        if (!$hasPositive || !$hasNegative) {
            return ExcelError::VALUE();
        }

        // create an initial range, with a root somewhere between 0 and guess
        $x1 = 0.0;
        $x2 = (float) $guess;
        if ($x2 == 0.0) {
            $x2 = 0.1;
        }
        $f1 = self::presentValue($x1, $numericValues);
        if (is_string($f1)) {
            return $f1;
        }
        $f2 = self::presentValue($x2, $numericValues);
        if (is_string($f2)) {
            return ExcelError::NAN();
        }
        for ($i = 0; $i < self::FINANCIAL_MAX_ITERATIONS; ++$i) {
            if (($f1 * $f2) < 0.0) {
                break;
            }
            if (abs($f1) < abs($f2)) {
                $f1 = self::presentValue($x1 += 1.6 * ($x1 - $x2), $numericValues);
                if (is_string($f1)) {
                    return ExcelError::NAN();
                }
            } else {
                $f2 = self::presentValue($x2 += 1.6 * ($x2 - $x1), $numericValues);
                if (is_string($f2)) {
                    return ExcelError::NAN();
                }
            }
        }
        if (($f1 * $f2) > 0.0) {
            return ExcelError::VALUE();
        }

        $f = self::presentValue($x1, $numericValues);
        if (is_string($f)) {
            return ExcelError::NAN();
        }
        if ($f < 0.0) {
            $rtb = $x1;
            $dx = $x2 - $x1;
        } else {
            $rtb = $x2;
            $dx = $x1 - $x2;
        }

        for ($i = 0; $i < self::FINANCIAL_MAX_ITERATIONS; ++$i) {
            $dx *= 0.5;
            $x_mid = $rtb + $dx;
            $f_mid = self::presentValue($x_mid, $numericValues);
            if (is_string($f_mid)) {
                return ExcelError::NAN();
            }
            if ($f_mid <= 0.0) {
                $rtb = $x_mid;
            }
            if ((abs($f_mid) < self::FINANCIAL_PRECISION) || (abs($dx) < self::FINANCIAL_PRECISION)) {
                return $x_mid;
            }
        }

        return ExcelError::VALUE();
    }

    /**
     * MIRR.
     *
     * Returns the modified internal rate of return for a series of periodic cash flows. MIRR considers both
     *        the cost of the investment and the interest received on reinvestment of cash.
     *
     * Excel Function:
     *        MIRR(values,finance_rate, reinvestment_rate)
     *
     * @param mixed $values An array or a reference to cells that contain a series of payments and
     *                         income occurring at regular intervals.
     *                      Payments are negative value, income is positive values.
     * @param mixed $financeRate The interest rate you pay on the money used in the cash flows
     * @param mixed $reinvestmentRate The interest rate you receive on the cash flows as you reinvest them
     *
     * @return float|string Result, or a string containing an error
     */
    public static function modifiedRate(mixed $values, mixed $financeRate, mixed $reinvestmentRate): string|float
    {
        if (!is_array($values)) {
            return ExcelError::DIV0();
        }
        $values = Functions::flattenArray($values);
        $financeRate = Functions::flattenSingleValue($financeRate);
        $reinvestmentRate = Functions::flattenSingleValue($reinvestmentRate);
        if (is_string($financeRate) && ErrorValue::isError($financeRate, true)) {
            return $financeRate;
        }
        if (is_string($reinvestmentRate) && ErrorValue::isError($reinvestmentRate, true)) {
            return $reinvestmentRate;
        }

        try {
            $financeRate = CashFlowValidations::validateRate($financeRate);
            $reinvestmentRate = CashFlowValidations::validateRate($reinvestmentRate);
        } catch (Exception $e) {
            return $e->getMessage();
        }
        $numericValues = [];
        foreach ($values as $v) {
            if (is_string($v) && ErrorValue::isError($v, true)) {
                return $v;
            }
            if (is_int($v) || is_float($v)) {
                $numericValues[] = (float) $v;
            }
        }
        $n = count($numericValues);

        $rr = 1.0 + $reinvestmentRate;
        $fr = 1.0 + $financeRate;

        $npvPos = $npvNeg = 0.0;
        foreach ($numericValues as $i => $v) {
            if ($v >= 0) {
                $denom = $rr ** $i;
                if ($denom == 0.0) {
                    return ExcelError::DIV0();
                }
                $npvPos += $v / $denom;
            } else {
                $denom = $fr ** $i;
                if ($denom == 0.0) {
                    return ExcelError::DIV0();
                }
                $npvNeg += $v / $denom;
            }
        }

        if ($n <= 1 || $npvNeg == 0.0 || $npvPos == 0.0 || $rr == 0.0 || $fr == 0.0) {
            return ExcelError::DIV0();
        }

        $denominator = $npvNeg * $rr;
        if ($denominator == 0.0 || !is_finite($denominator)) {
            return ExcelError::DIV0();
        }
        $mirr = ((-$npvPos * $rr ** $n)
                / $denominator) ** (1.0 / ($n - 1)) - 1.0;

        return is_finite($mirr) ? $mirr : ExcelError::NAN();
    }

    /**
     * NPV.
     *
     * Returns the Net Present Value of a cash flow series given a discount rate.
     *
     * @param array<mixed> $args
     */
    public static function presentValue(mixed $rate, ...$args): float|int|string
    {
        $returnValue = 0;

        $rate = Functions::flattenSingleValue($rate);
        if (is_string($rate) && ErrorValue::isError($rate, true)) {
            return $rate;
        }

        try {
            $rate = CashFlowValidations::validateRate($rate);
        } catch (Exception $e) {
            return $e->getMessage();
        }
        $aArgs = Functions::flattenArray($args);

        // Calculate
        $countArgs = count($aArgs);
        for ($i = 1; $i <= $countArgs; ++$i) {
            if (is_string($aArgs[$i - 1]) && ErrorValue::isError($aArgs[$i - 1], true)) {
                return $aArgs[$i - 1];
            }
            // Is it a numeric value?
            if (is_numeric($aArgs[$i - 1])) {
                $discount = (1 + $rate) ** $i;
                if ($discount == 0.0) {
                    return ExcelError::DIV0();
                }
                $returnValue += $aArgs[$i - 1] / $discount;
            }
        }

        return $returnValue;
    }
}
