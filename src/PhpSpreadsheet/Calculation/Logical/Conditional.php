<?php

namespace PhpOffice\PhpSpreadsheet\Calculation\Logical;

use PhpOffice\PhpSpreadsheet\Calculation\ArrayEnabled;
use PhpOffice\PhpSpreadsheet\Calculation\Exception;
use PhpOffice\PhpSpreadsheet\Calculation\Functions;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ErrorValue;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ExcelError;
use PhpOffice\PhpSpreadsheet\Calculation\Information\Value;

class Conditional
{
    use ArrayEnabled;

    /**
     * STATEMENT_IF.
     *
     * Returns one value if a condition you specify evaluates to TRUE and another value if it evaluates to FALSE.
     *
     * Excel Function:
     *        =IF(condition[,returnIfTrue[,returnIfFalse]])
     *
     *        Condition is any value or expression that can be evaluated to TRUE or FALSE.
     *            For example, A10=100 is a logical expression; if the value in cell A10 is equal to 100,
     *            the expression evaluates to TRUE. Otherwise, the expression evaluates to FALSE.
     *            This argument can use any comparison calculation operator.
     *        ReturnIfTrue is the value that is returned if condition evaluates to TRUE.
     *            For example, if this argument is the text string "Within budget" and
     *                the condition argument evaluates to TRUE, then the IF function returns the text "Within budget"
     *            If condition is TRUE and ReturnIfTrue is blank, this argument returns 0 (zero).
     *            To display the word TRUE, use the logical value TRUE for this argument.
     *            ReturnIfTrue can be another formula.
     *        ReturnIfFalse is the value that is returned if condition evaluates to FALSE.
     *            For example, if this argument is the text string "Over budget" and the condition argument evaluates
     *                to FALSE, then the IF function returns the text "Over budget".
     *            If condition is FALSE and ReturnIfFalse is omitted, then the logical value FALSE is returned.
     *            If condition is FALSE and ReturnIfFalse is blank, then the value 0 (zero) is returned.
     *            ReturnIfFalse can be another formula.
     *
     * @param mixed $condition Condition to evaluate
     * @param mixed $returnIfTrue Value to return when condition is true
     *              Note that this can be an array value
     * @param mixed $returnIfFalse Optional value to return when condition is false
     *              Note that this can be an array value
     *
     * @return mixed The value of returnIfTrue or returnIfFalse determined by condition
     */
    public static function statementIf(mixed $condition = true, mixed $returnIfTrue = 0, mixed $returnIfFalse = false): mixed
    {
        if (is_array($condition)) {
            return self::evaluateArrayArguments([self::class, 'statementIf'], $condition, $returnIfTrue, $returnIfFalse);
        }
        $condition = ($condition === null) ? true : Functions::flattenSingleValue($condition);

        if (ErrorValue::isError($condition, true)) {
            return $condition;
        }

        $returnIfTrue = $returnIfTrue ?? 0;
        $returnIfFalse = $returnIfFalse ?? false;

        return ((bool) $condition) ? $returnIfTrue : $returnIfFalse;
    }

    /**
     * STATEMENT_SWITCH.
     *
     * Returns corresponding with first match (any data type such as a string, numeric, date, etc).
     *
     * Excel Function:
     *        =SWITCH (expression, value1, result1, value2, result2, ... value_n, result_n [, default])
     *
     *        Expression
     *              The expression to compare to a list of values.
     *        value1, value2, ... value_n
     *              A list of values that are compared to expression.
     *              The SWITCH function is looking for the first value that matches the expression.
     *        result1, result2, ... result_n
     *              A list of results. The SWITCH function returns the corresponding result when a value
     *              matches expression.
     *              Note that these can be array values to be returned
     *         default
     *              Optional. It is the default to return if expression does not match any of the values
     *              (value1, value2, ... value_n).
     *              Note that this can be an array value to be returned
     *
     * @param mixed $arguments Statement arguments
     *
     * @return mixed The value of matched expression
     */
    public static function statementSwitch(mixed ...$arguments): mixed
    {
        $result = ExcelError::VALUE();

        if (count($arguments) > 0) {
            $targetValue = Functions::flattenSingleValue($arguments[0]);
            $argc = count($arguments) - 1;
            $switchCount = floor($argc / 2);
            $hasDefaultClause = $argc % 2 !== 0;
            $defaultClause = $argc % 2 === 0 ? null : $arguments[$argc];

            $switchSatisfied = false;
            if ($switchCount > 0) {
                for ($index = 0; $index < $switchCount; ++$index) {
                    if ($targetValue == Functions::flattenSingleValue($arguments[$index * 2 + 1])) {
                        $result = $arguments[$index * 2 + 2];
                        $switchSatisfied = true;

                        break;
                    }
                }
            }

            if ($switchSatisfied !== true) {
                $result = $hasDefaultClause ? $defaultClause : ExcelError::NA();
            }
        }

        return $result;
    }

    /**
     * IFERROR.
     *
     * Excel Function:
     *        =IFERROR(testValue,errorpart)
     *
     * @param mixed $testValue Value to check, is also the value returned when no error
     *                      Or can be an array of values
     * @param mixed $errorpart Value to return when testValue is an error condition
     *              Note that this can be an array value to be returned
     *
     * @return mixed The value of errorpart or testValue determined by error condition
     *         If an array of values is passed as the $testValue argument, then the returned result will also be
     *            an array with the same dimensions
     */
    public static function IFERROR(mixed $testValue = '', mixed $errorpart = ''): mixed
    {
        if (is_array($testValue)) {
            if (is_array($errorpart)) {
                return self::evaluateArrayIfError($testValue, $errorpart, false);
            }

            return self::evaluateArrayArgumentsSubset([self::class, __FUNCTION__], 1, $testValue, $errorpart);
        }

        $errorpart = $errorpart ?? '';
        $testValue = $testValue ?? 0; // this is how Excel handles empty cell

        return self::statementIf(ErrorValue::isError($testValue), $errorpart, $testValue);
    }

    /**
     * IFNA.
     *
     * Excel Function:
     *        =IFNA(testValue,napart)
     *
     * @param mixed $testValue Value to check, is also the value returned when not an NA
     *                      Or can be an array of values
     * @param mixed $napart Value to return when testValue is an NA condition
     *              Note that this can be an array value to be returned
     *
     * @return mixed The value of errorpart or testValue determined by error condition
     *         If an array of values is passed as the $testValue argument, then the returned result will also be
     *            an array with the same dimensions
     */
    public static function IFNA(mixed $testValue = '', mixed $napart = ''): mixed
    {
        if (is_array($testValue)) {
            if (is_array($napart)) {
                return self::evaluateArrayIfError($testValue, $napart, true);
            }

            return self::evaluateArrayArgumentsSubset([self::class, __FUNCTION__], 1, $testValue, $napart);
        }

        $napart = $napart ?? '';
        $testValue = $testValue ?? 0; // this is how Excel handles empty cell

        return self::statementIf(ErrorValue::isNa($testValue), $napart, $testValue);
    }

    /**
     * Broadcast array-valued IFERROR()/IFNA() element-by-element across both arguments.
     *
     * @param mixed[] $testValue
     * @param mixed[] $fallback
     *
     * @return mixed[]
     */
    private static function evaluateArrayIfError(array $testValue, array $fallback, bool $naOnly): array
    {
        $is1d1 = self::isFlatArray($testValue);
        $is1d2 = self::isFlatArray($fallback);
        $m1 = self::normalizeTo2dArray($testValue, $is1d1);
        $m2 = self::normalizeTo2dArray($fallback, $is1d2);
        $r1 = count($m1);
        $c1 = self::maxColumnCount($m1);
        $r2 = count($m2);
        $c2 = self::maxColumnCount($m2);
        if ($r1 === 0 || $c1 === 0 || $r2 === 0 || $c2 === 0) {
            return [];
        }
        $rows = max($r1, $r2);
        $cols = max($c1, $c2);
        $result = [];
        for ($r = 0; $r < $rows; ++$r) {
            $rowResult = [];
            for ($c = 0; $c < $cols; ++$c) {
                $elemVal = self::matrixElementAt($m1, $r1, $c1, $r, $c) ?? 0;
                $isErr = $naOnly ? ErrorValue::isNa($elemVal) : ErrorValue::isError($elemVal);
                if ($isErr) {
                    $rowResult[$c] = self::matrixElementAt($m2, $r2, $c2, $r, $c) ?? '';
                } else {
                    $rowResult[$c] = $elemVal;
                }
            }
            $result[$r] = $rowResult;
        }

        return ($is1d1 && $is1d2) ? $result[0] : $result;
    }

    /** @param mixed[] $value */
    private static function isFlatArray(array $value): bool
    {
        foreach ($value as $item) {
            if (is_array($item)) {
                return false;
            }
        }

        return true;
    }

    /**
     * @param mixed[] $value
     *
     * @return array<int, array<int, mixed>>
     */
    private static function normalizeTo2dArray(array $value, bool $isFlat): array
    {
        if ($value === []) {
            return [];
        }
        if ($isFlat) {
            return [array_values($value)];
        }
        $matrix = [];
        foreach ($value as $row) {
            $matrix[] = is_array($row) ? array_values($row) : [$row];
        }

        return $matrix;
    }

    /** @param array<int, array<int, mixed>> $matrix */
    private static function maxColumnCount(array $matrix): int
    {
        $cols = 0;
        foreach ($matrix as $row) {
            $cols = max($cols, count($row));
        }

        return $cols;
    }

    /** @param array<int, array<int, mixed>> $matrix */
    private static function matrixElementAt(array $matrix, int $rows, int $cols, int $r, int $c): mixed
    {
        $rowIdx = ($rows === 1) ? 0 : $r;
        $colIdx = ($cols === 1) ? 0 : $c;
        if (!array_key_exists($rowIdx, $matrix) || !array_key_exists($colIdx, $matrix[$rowIdx])) {
            return ExcelError::NA();
        }

        return $matrix[$rowIdx][$colIdx];
    }

    /**
     * IFS.
     *
     * Excel Function:
     *         =IFS(testValue1;returnIfTrue1;testValue2;returnIfTrue2;...;testValue_n;returnIfTrue_n)
     *
     *         testValue1 ... testValue_n
     *             Conditions to Evaluate
     *         returnIfTrue1 ... returnIfTrue_n
     *             Value returned if corresponding testValue (nth) was true
     *
     * @param mixed ...$arguments Statement arguments
     *              Note that this can be an array value to be returned
     *
     * @return mixed|string The value of returnIfTrue_n, if testValue_n was true. #N/A if none of testValues was true
     */
    public static function IFS(mixed ...$arguments)
    {
        $argumentCount = count($arguments);

        if ($argumentCount % 2 != 0) {
            return ExcelError::NA();
        }
        for ($i = 0; $i < $argumentCount; $i += 2) {
            if (is_array($arguments[$i])) {
                // An array condition is evaluated element by element
                return self::evaluateArrayArguments([self::class, 'IFS'], ...$arguments);
            }
        }
        // We use instance of Exception as a falseValue in order to prevent string collision with value in cell
        $falseValueException = new Exception();
        for ($i = 0; $i < $argumentCount; $i += 2) {
            $testValue = ($arguments[$i] === null) ? '' : Functions::flattenSingleValue($arguments[$i]);
            $returnIfTrue = ($arguments[$i + 1] === null) ? '' : $arguments[$i + 1];
            $result = self::statementIf($testValue, $returnIfTrue, $falseValueException);

            if ($result !== $falseValueException) {
                return $result;
            }
        }

        return ExcelError::NA();
    }
}
