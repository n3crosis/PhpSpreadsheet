<?php

namespace PhpOffice\PhpSpreadsheet\Calculation\Logical;

use PhpOffice\PhpSpreadsheet\Calculation\ArrayEnabled;
use PhpOffice\PhpSpreadsheet\Calculation\Calculation;
use PhpOffice\PhpSpreadsheet\Calculation\Functions;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ErrorValue;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ExcelError;

class Conditional
{
    use ArrayEnabled;

    /**
     * Coerce a logical condition value (for IF / IFS) to bool, or return/propagate an Excel error string.
     */
    public static function coerceCondition(mixed $condition): bool|string
    {
        $condition = Functions::flattenSingleValue($condition);

        if ($condition === null) {
            return false;
        }
        if (is_bool($condition)) {
            return $condition;
        }
        if (is_int($condition) || is_float($condition)) {
            if (is_float($condition) && (is_nan($condition) || is_infinite($condition))) {
                return ExcelError::NAN();
            }

            return $condition != 0;
        }
        if (is_string($condition)) {
            if (ErrorValue::isError($condition, true)) {
                return $condition;
            }
            $upper = mb_strtoupper($condition, 'UTF-8');
            if ($upper === 'TRUE' || $upper === mb_strtoupper(Calculation::getTRUE(), 'UTF-8')) {
                return true;
            }
            if ($upper === 'FALSE' || $upper === mb_strtoupper(Calculation::getFALSE(), 'UTF-8')) {
                return false;
            }

            return ExcelError::VALUE();
        }

        return ExcelError::VALUE();
    }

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
        if (is_array($condition) && self::hasMoreThanOneElement($condition)) {
            return self::evaluateArrayIf($condition, $returnIfTrue, $returnIfFalse);
        }

        $coerced = self::coerceCondition($condition);
        if (is_string($coerced)) {
            return $coerced;
        }

        return $coerced ? $returnIfTrue : $returnIfFalse;
    }

    /**
     * True depth-first early-exit check for whether a possibly nested array contains more than one leaf value.
     *
     * @param mixed[] $value
     */
    private static function hasMoreThanOneElement(array $value, int &$count = 0): bool
    {
        foreach ($value as $item) {
            if (is_array($item)) {
                if (self::hasMoreThanOneElement($item, $count)) {
                    return true;
                }
            } elseif (++$count > 1) {
                return true;
            }
        }

        return false;
    }

    /**
     * Evaluate IF() element-by-element across 1, 2, or 3 array arguments using positional broadcasting.
     *
     * @param mixed[] $condition
     *
     * @return mixed[]
     */
    private static function evaluateArrayIf(array $condition, mixed $returnIfTrue, mixed $returnIfFalse): array
    {
        $prepared = self::prepareBroadcastArguments([$condition, $returnIfTrue, $returnIfFalse]);
        if ($prepared === null) {
            return [];
        }
        [$is1dOnly, $matrices, $dimensions, $rows, $cols] = $prepared;

        $result = [];
        for ($r = 0; $r < $rows; ++$r) {
            $rowResult = [];
            for ($c = 0; $c < $cols; ++$c) {
                $condVal = self::matrixElementAt($matrices[0], $dimensions[0][0], $dimensions[0][1], $r, $c);
                $coerced = self::coerceCondition($condVal);
                if (is_string($coerced)) {
                    $cellResult = $coerced;
                } elseif ($coerced) {
                    $cellResult = self::matrixElementAt($matrices[1], $dimensions[1][0], $dimensions[1][1], $r, $c) ?? 0;
                } else {
                    $cellResult = self::matrixElementAt($matrices[2], $dimensions[2][0], $dimensions[2][1], $r, $c) ?? 0;
                }
                $rowResult[$c] = $cellResult;
            }
            $result[$r] = $rowResult;
        }

        return $is1dOnly ? $result[0] : $result;
    }

    /**
     * Evaluate IFS() element-by-element across array arguments using positional broadcasting.
     *
     * @param array<int, mixed> $arguments
     *
     * @return mixed[]
     */
    private static function evaluateArrayIfs(array $arguments): array
    {
        $prepared = self::prepareBroadcastArguments($arguments);
        if ($prepared === null) {
            return [];
        }
        [$is1dOnly, $matrices, $dimensions, $rows, $cols] = $prepared;
        $argumentCount = count($arguments);

        $result = [];
        for ($r = 0; $r < $rows; ++$r) {
            $rowResult = [];
            for ($c = 0; $c < $cols; ++$c) {
                $cellResult = ExcelError::NA();
                for ($i = 0; $i < $argumentCount; $i += 2) {
                    $condVal = self::matrixElementAt($matrices[$i], $dimensions[$i][0], $dimensions[$i][1], $r, $c);
                    $coerced = self::coerceCondition($condVal);
                    if (is_string($coerced)) {
                        $cellResult = $coerced;

                        break;
                    }
                    if ($coerced) {
                        $cellResult = self::matrixElementAt($matrices[$i + 1], $dimensions[$i + 1][0], $dimensions[$i + 1][1], $r, $c) ?? 0;

                        break;
                    }
                }
                $rowResult[$c] = $cellResult;
            }
            $result[$r] = $rowResult;
        }

        return $is1dOnly ? $result[0] : $result;
    }

    /**
     * Normalize all arguments into 2D matrices and compute broadcasted dimensions.
     *
     * @param array<int, mixed> $arguments
     *
     * @return ?array{bool, array<int, array<int, array<int, mixed>>>, array<int, array{int, int}>, int, int}
     */
    private static function prepareBroadcastArguments(array $arguments): ?array
    {
        $is1dOnly = true;
        $matrices = [];
        $dimensions = [];
        $rows = 0;
        $cols = 0;

        foreach ($arguments as $index => $argument) {
            if (is_array($argument) && !self::isFlatArray($argument)) {
                $is1dOnly = false;
            }
            $matrix = self::normalizeTo2dArray($argument);
            [$argRows, $argCols] = self::matrixDimensions($matrix);
            $matrices[$index] = $matrix;
            $dimensions[$index] = [$argRows, $argCols];
            $rows = max($rows, $argRows);
            $cols = max($cols, $argCols);
        }

        if ($rows === 0 || $cols === 0) {
            return null;
        }

        return [$is1dOnly, $matrices, $dimensions, $rows, $cols];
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

    /** @return array<int, array<int, mixed>> */
    private static function normalizeTo2dArray(mixed $value): array
    {
        if (!is_array($value)) {
            return [[$value]];
        }
        if ($value === []) {
            return [];
        }
        if (self::isFlatArray($value)) {
            return [array_values($value)];
        }

        $matrix = [];
        foreach ($value as $row) {
            $matrix[] = is_array($row) ? array_values($row) : [$row];
        }

        return $matrix;
    }

    /**
     * @param array<int, array<int, mixed>> $matrix
     *
     * @return array{int, int}
     */
    private static function matrixDimensions(array $matrix): array
    {
        $rows = count($matrix);
        if ($rows === 0) {
            return [0, 0];
        }
        $cols = 0;
        foreach ($matrix as $row) {
            $rowCols = count($row);
            if ($rowCols > $cols) {
                $cols = $rowCols;
            }
        }

        return [$rows, $cols];
    }

    /** @param array<int, array<int, mixed>> $matrix */
    private static function matrixElementAt(array $matrix, int $rows, int $cols, int $r, int $c): mixed
    {
        if ($rows === 0 || $cols === 0) {
            return ExcelError::NA();
        }
        $rowIndex = ($rows === 1) ? 0 : $r;
        $colIndex = ($cols === 1) ? 0 : $c;
        if (!array_key_exists($rowIndex, $matrix) || !array_key_exists($colIndex, $matrix[$rowIndex])) {
            return ExcelError::NA();
        }

        return $matrix[$rowIndex][$colIndex];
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
            return self::evaluateArrayIfError($testValue, $errorpart, false);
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
            return self::evaluateArrayIfError($testValue, $napart, true);
        }

        $napart = $napart ?? '';
        $testValue = $testValue ?? 0; // this is how Excel handles empty cell

        return self::statementIf(ErrorValue::isNa($testValue), $napart, $testValue);
    }

    /**
     * Evaluate IFERROR()/IFNA() element-by-element across array arguments using positional broadcasting.
     *
     * @param mixed[] $testValue
     *
     * @return mixed[]
     */
    private static function evaluateArrayIfError(array $testValue, mixed $fallback, bool $naOnly): array
    {
        $prepared = self::prepareBroadcastArguments([$testValue, $fallback]);
        if ($prepared === null) {
            return [];
        }
        [$is1dOnly, $matrices, $dimensions, $rows, $cols] = $prepared;

        $result = [];
        for ($r = 0; $r < $rows; ++$r) {
            $rowResult = [];
            for ($c = 0; $c < $cols; ++$c) {
                $elemVal = self::matrixElementAt($matrices[0], $dimensions[0][0], $dimensions[0][1], $r, $c) ?? 0;
                $isErr = $naOnly ? ErrorValue::isNa($elemVal) : ErrorValue::isError($elemVal);
                if ($isErr) {
                    $rowResult[$c] = self::matrixElementAt($matrices[1], $dimensions[1][0], $dimensions[1][1], $r, $c) ?? '';
                } else {
                    $rowResult[$c] = $elemVal;
                }
            }
            $result[$r] = $rowResult;
        }

        return $is1dOnly ? $result[0] : $result;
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
            if (is_array($arguments[$i]) && self::hasMoreThanOneElement($arguments[$i])) {
                // An array condition is evaluated element by element
                return self::evaluateArrayIfs(array_values($arguments));
            }
        }
        for ($i = 0; $i < $argumentCount; $i += 2) {
            $coerced = self::coerceCondition($arguments[$i]);
            if (is_string($coerced)) {
                return $coerced;
            }
            if ($coerced) {
                return $arguments[$i + 1];
            }
        }

        return ExcelError::NA();
    }
}
