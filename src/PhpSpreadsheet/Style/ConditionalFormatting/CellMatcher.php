<?php

namespace PhpOffice\PhpSpreadsheet\Style\ConditionalFormatting;

use PhpOffice\PhpSpreadsheet\Calculation\BinaryComparison;
use PhpOffice\PhpSpreadsheet\Calculation\Calculation;
use PhpOffice\PhpSpreadsheet\Calculation\Functions;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ErrorValue;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ExcelError;
use PhpOffice\PhpSpreadsheet\Cell\AddressRange;
use PhpOffice\PhpSpreadsheet\Cell\Cell;
use PhpOffice\PhpSpreadsheet\Cell\Coordinate;
use PhpOffice\PhpSpreadsheet\Cell\DataType;
use PhpOffice\PhpSpreadsheet\Shared\StringHelper;
use PhpOffice\PhpSpreadsheet\Style\Conditional;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;
use Throwable;

class CellMatcher
{
    public const COMPARISON_OPERATORS = [
        Conditional::OPERATOR_EQUAL => '=',
        Conditional::OPERATOR_GREATERTHAN => '>',
        Conditional::OPERATOR_GREATERTHANOREQUAL => '>=',
        Conditional::OPERATOR_LESSTHAN => '<',
        Conditional::OPERATOR_LESSTHANOREQUAL => '<=',
        Conditional::OPERATOR_NOTEQUAL => '<>',
    ];

    public const COMPARISON_RANGE_OPERATORS = [
        Conditional::OPERATOR_BETWEEN => 'IF(AND(A1>=%s,A1<=%s),TRUE,FALSE)',
        Conditional::OPERATOR_NOTBETWEEN => 'IF(AND(A1>=%s,A1<=%s),FALSE,TRUE)',
    ];

    public const COMPARISON_DUPLICATES_OPERATORS = [
        Conditional::CONDITION_DUPLICATES => "COUNTIF('%s'!%s,%s)>1",
        Conditional::CONDITION_UNIQUE => "COUNTIF('%s'!%s,%s)=1",
    ];

    protected Cell $cell;

    protected int $cellRow;

    protected Worksheet $worksheet;

    protected int $cellColumn;

    protected string $conditionalRange;

    protected string $referenceCell;

    protected int $referenceRow;

    protected int $referenceColumn;

    protected Calculation $engine;

    public function __construct(Cell $cell, string $conditionalRange)
    {
        $this->cell = $cell;
        $this->worksheet = $cell->getWorksheet();
        [$this->cellColumn, $this->cellRow] = Coordinate::indexesFromString($this->cell->getCoordinate());
        $this->setReferenceCellForExpressions($conditionalRange);

        $this->engine = Calculation::getInstance($this->worksheet->getParent());
    }

    protected function setReferenceCellForExpressions(string $conditionalRange): void
    {
        $conditionalRange = Coordinate::splitRange(str_replace('$', '', strtoupper($conditionalRange)));
        [$this->referenceCell] = $conditionalRange[0];

        [$this->referenceColumn, $this->referenceRow] = Coordinate::indexesFromString($this->referenceCell);

        // Convert our conditional range to an absolute conditional range, so it can be used  "pinned" in formulae
        $rangeSets = [];
        foreach ($conditionalRange as $rangeSet) {
            $absoluteRangeSet = array_map(
                [Coordinate::class, 'absoluteCoordinate'],
                $rangeSet
            );
            $rangeSets[] = implode(':', $absoluteRangeSet);
        }
        $this->conditionalRange = implode(',', $rangeSets);
    }

    public function evaluateConditional(Conditional $conditional): bool
    {
        // Some calculations may modify the stored cell; so reset it before every evaluation.
        $cellColumn = Coordinate::stringFromColumnIndex($this->cellColumn);
        $cellAddress = "{$cellColumn}{$this->cellRow}";
        $this->cell = $this->worksheet->getCell($cellAddress);

        return match ($conditional->getConditionType()) {
            Conditional::CONDITION_CELLIS => $this->processOperatorComparison($conditional),
            Conditional::CONDITION_DUPLICATES, Conditional::CONDITION_UNIQUE => $this->processDuplicatesComparison($conditional),
            // Expression is NOT(ISERROR(SEARCH("<TEXT>",<Cell Reference>)))
            Conditional::CONDITION_CONTAINSTEXT,
            // Expression is ISERROR(SEARCH("<TEXT>",<Cell Reference>))
            Conditional::CONDITION_NOTCONTAINSTEXT,
            // Expression is LEFT(<Cell Reference>,LEN("<TEXT>"))="<TEXT>"
            Conditional::CONDITION_BEGINSWITH,
            // Expression is RIGHT(<Cell Reference>,LEN("<TEXT>"))="<TEXT>"
            Conditional::CONDITION_ENDSWITH,
            // Expression is LEN(TRIM(<Cell Reference>))=0
            Conditional::CONDITION_CONTAINSBLANKS,
            // Expression is LEN(TRIM(<Cell Reference>))>0
            Conditional::CONDITION_NOTCONTAINSBLANKS,
            // Expression is ISERROR(<Cell Reference>)
            Conditional::CONDITION_CONTAINSERRORS,
            // Expression is NOT(ISERROR(<Cell Reference>))
            Conditional::CONDITION_NOTCONTAINSERRORS,
            // Expression varies, depending on specified timePeriod value, e.g.
            // Yesterday FLOOR(<Cell Reference>,1)=TODAY()-1
            // Today FLOOR(<Cell Reference>,1)=TODAY()
            // Tomorrow FLOOR(<Cell Reference>,1)=TODAY()+1
            // Last 7 Days AND(TODAY()-FLOOR(<Cell Reference>,1)<=6,FLOOR(<Cell Reference>,1)<=TODAY())
            Conditional::CONDITION_TIMEPERIOD,
            Conditional::CONDITION_EXPRESSION => $this->processExpression($conditional),
            Conditional::CONDITION_COLORSCALE => $this->processColorScale($conditional),
            default => false,
        };
    }

    /** @return array{0: mixed, 1: bool} */
    private static function unwrapScalarValue(mixed $value): array
    {
        while (is_array($value)) {
            if ($value === []) {
                return [null, true];
            }
            $value = array_shift($value);
        }

        return [$value, false];
    }

    private function beginUnsuppressedEvaluation(): bool
    {
        $previousSuppress = $this->engine->getSuppressFormulaErrors();
        if ($previousSuppress) {
            $this->engine->setSuppressFormulaErrors(false);
        }

        return $previousSuppress;
    }

    private function endUnsuppressedEvaluation(bool $previousSuppress): void
    {
        if ($previousSuppress) {
            $this->engine->setSuppressFormulaErrors(true);
        }
    }

    private static function isTextCell(Cell $cell): bool
    {
        return in_array(
            $cell->getDataType(),
            [DataType::TYPE_STRING, DataType::TYPE_STRING2, DataType::TYPE_INLINE],
            true
        );
    }

    private static function isQuotedStringLiteral(string $condition): bool
    {
        $length = strlen($condition);
        if ($length < 2 || $condition[0] !== '"') {
            return false;
        }
        for ($i = 1; $i < $length; ++$i) {
            if ($condition[$i] === '"') {
                if ($i + 1 < $length && $condition[$i + 1] === '"') {
                    ++$i;
                } else {
                    return $i === $length - 1;
                }
            }
        }

        return false;
    }

    private static function wrapComparisonOperand(mixed $value, bool $isLiteralString): mixed
    {
        if ($isLiteralString && is_string($value)) {
            return Calculation::FORMULA_STRING_QUOTE . $value . Calculation::FORMULA_STRING_QUOTE;
        }

        return Calculation::wrapResult($value);
    }

    protected function wrapValue(mixed $value): float|int|string
    {
        [$value, $isEmpty] = self::unwrapScalarValue($value);
        if ($isEmpty) {
            return ExcelError::VALUE();
        }
        if (is_bool($value)) {
            return $value ? 'TRUE' : 'FALSE';
        }
        if ($value === null) {
            return 'NULL';
        }
        if (is_int($value)) {
            return $value;
        }
        if (is_float($value)) {
            if (!is_finite($value)) {
                return ExcelError::NAN();
            }

            return $value === 0.0 ? '0' : sprintf('%.17H', $value);
        }

        return '"' . str_replace('"', '""', StringHelper::convertToString($value)) . '"';
    }

    protected function wrapCellValue(): float|int|string
    {
        $this->cell = $this->worksheet->getCell([$this->cellColumn, $this->cellRow]);

        return $this->wrapCellReferenceValue($this->cell);
    }

    private static function isExcelErrorValue(mixed $value): bool
    {
        return is_string($value) && ErrorValue::isError($value, true) === true;
    }

    /** @param mixed[] $conditions */
    private static function allConditionsHaveBalancedDelimiters(array $conditions): bool
    {
        foreach ($conditions as $condition) {
            if (is_string($condition) && !self::hasBalancedDelimiters($condition)) {
                return false;
            }
        }

        return true;
    }

    private function wrapCellReferenceValue(Cell $cell): float|int|string
    {
        $raw = $cell->getCalculatedValue();
        [$value, $isEmpty] = self::unwrapScalarValue($raw);
        if (!$isEmpty && !self::isTextCell($cell) && self::isExcelErrorValue($value)) {
            /** @var string $value */
            return $value;
        }

        return $this->wrapValue($raw);
    }

    /** @param string[] $matches */
    protected function conditionCellAdjustment(array $matches): float|int|string
    {
        $column = $matches[6];
        $row = $matches[7];
        if (!str_contains($column, '$')) {
            //            $column = Coordinate::stringFromColumnIndex($this->cellColumn);
            $column = Coordinate::columnIndexFromString($column);
            $column += $this->cellColumn - $this->referenceColumn;
            $column = Coordinate::stringFromColumnIndex($column);
        }

        if (!str_contains($row, '$')) {
            $row = (int) $row + $this->cellRow - $this->referenceRow;
        }

        $sheetName = $matches[2];
        if ($sheetName !== '') {
            if (strlen($sheetName) >= 2 && str_starts_with($sheetName, "'") && str_ends_with($sheetName, "'")) {
                $sheetName = str_replace("''", "'", substr($sheetName, 1, -1));
            }
            $worksheet = $this->worksheet->getParentOrThrow()->getSheetByName($sheetName);
            if ($worksheet === null) {
                return ExcelError::REF();
            }

            return $this->wrapCellReferenceValue(
                $worksheet->getCell(str_replace('$', '', "{$column}{$row}"))
            );
        }

        return $this->wrapCellReferenceValue(
            $this->worksheet->getCell(str_replace('$', '', "{$column}{$row}"))
        );
    }

    protected function cellConditionCheck(string $condition): string
    {
        $splitCondition = explode(Calculation::FORMULA_STRING_QUOTE, $condition);
        $i = false;
        foreach ($splitCondition as &$value) {
            //    Only count/replace in alternating array entries (ie. not in quoted strings)
            $i = $i === false;
            if ($i) {
                $value = (string) preg_replace_callback(
                    '/' . Calculation::CALCULATION_REGEXP_CELLREF_RELATIVE . '/i',
                    [$this, 'conditionCellAdjustment'],
                    $value
                );
            }
        }
        unset($value);

        //    Then rebuild the condition string to return it
        return implode(Calculation::FORMULA_STRING_QUOTE, $splitCondition);
    }

    /**
     * @param mixed[] $conditions
     *
     * @return mixed[]
     */
    protected function adjustConditionsForCellReferences(array $conditions): array
    {
        return array_map(
            fn (mixed $condition): string => $this->cellConditionCheck(
                is_float($condition)
                    ? (!is_finite($condition) ? ExcelError::NAN() : ($condition === 0.0 ? '0' : sprintf('%.17H', $condition)))
                    : StringHelper::convertToString($condition)
            ),
            $conditions
        );
    }

    /**
     * Adjust relative cell references in a condition string without replacing them with values,
     * preserving reference-taking arguments (e.g. OFFSET(B3,-1,0), INDEX(B2:B3,1,1)) and text-cell provenance.
     */
    private function adjustConditionCellReferences(string $condition): string
    {
        $splitCondition = explode(Calculation::FORMULA_STRING_QUOTE, $condition);
        $outsideQuotes = false;
        foreach ($splitCondition as &$segment) {
            $outsideQuotes = $outsideQuotes === false;
            if ($outsideQuotes) {
                $segment = (string) preg_replace_callback(
                    '/' . Calculation::CALCULATION_REGEXP_CELLREF_RELATIVE . '/i',
                    function (array $matches): string {
                        $column = $matches[6];
                        if (!str_contains($column, '$')) {
                            $colIdx = Coordinate::columnIndexFromString($column) + $this->cellColumn - $this->referenceColumn;
                            if ($colIdx < 1 || $colIdx > AddressRange::MAX_COLUMN_INT) {
                                return ExcelError::REF();
                            }
                            $column = Coordinate::stringFromColumnIndex($colIdx);
                        }

                        $row = $matches[7];
                        if (!str_contains($row, '$')) {
                            $rowNum = (int) $row + $this->cellRow - $this->referenceRow;
                            if ($rowNum < 1 || $rowNum > AddressRange::MAX_ROW) {
                                return ExcelError::REF();
                            }
                            $row = (string) $rowNum;
                        }

                        return $matches[1] . $column . $row;
                    },
                    $segment
                );
            }
        }
        unset($segment);

        return implode(Calculation::FORMULA_STRING_QUOTE, $splitCondition);
    }

    /**
     * @param mixed[] $conditions
     *
     * @return string[]
     */
    private function adjustFormulaConditions(array $conditions): array
    {
        return array_map(
            fn (mixed $condition): string => $this->adjustConditionCellReferences(
                is_float($condition)
                    ? (!is_finite($condition) ? ExcelError::NAN() : ($condition === 0.0 ? '0' : sprintf('%.17H', $condition)))
                    : StringHelper::convertToString($condition)
            ),
            $conditions
        );
    }

    private static function stripOuterParentheses(string $expression): string
    {
        $trimmed = trim($expression);
        while (strlen($trimmed) >= 2 && $trimmed[0] === '(' && str_ends_with($trimmed, ')')) {
            $inner = substr($trimmed, 1, -1);
            if (!self::hasBalancedDelimiters($inner)) {
                break;
            }
            $trimmed = trim($inner);
        }

        return $trimmed;
    }

    protected function processOperatorComparison(Conditional $conditional): bool
    {
        if (array_key_exists($conditional->getOperatorType(), self::COMPARISON_RANGE_OPERATORS)) {
            return $this->processRangeOperator($conditional);
        }

        $operator = self::COMPARISON_OPERATORS[$conditional->getOperatorType()];
        $previousSuppress = $this->beginUnsuppressedEvaluation();

        try {
            $this->cell = $this->worksheet->getCell([$this->cellColumn, $this->cellRow]);
            $cellIsFormula = $this->cell->getDataType() === DataType::TYPE_FORMULA;
            [$cellValue, $isEmpty] = self::unwrapScalarValue($this->cell->getCalculatedValue());
            $cellIsText = self::isTextCell($this->cell) || ($cellIsFormula && $this->engine->wasLastFormulaResultTextCell());
            if ($isEmpty || (is_float($cellValue) && !is_finite($cellValue)) || (!$cellIsText && self::isExcelErrorValue($cellValue))) {
                return false;
            }

            $wrappedCellValue = self::wrapComparisonOperand($cellValue, $cellIsText);
            $rawConditions = $conditional->getConditions();
            if (!self::allConditionsHaveBalancedDelimiters($rawConditions)) {
                return false;
            }
            $conditions = $this->adjustFormulaConditions($rawConditions);
            if ($conditions === []) {
                return false;
            }
            $operandStr = StringHelper::convertToString(array_pop($conditions));
            [$operandVal, $operandIsLiteral] = $this->evaluateConditionOperand($operandStr);
            if ((is_float($operandVal) && !is_finite($operandVal)) || (!$operandIsLiteral && self::isExcelErrorValue($operandVal))) {
                return false;
            }

            return BinaryComparison::compare(
                $wrappedCellValue,
                self::wrapComparisonOperand($operandVal, $operandIsLiteral),
                $operator,
                $cellIsText,
                $operandIsLiteral
            ) === true;
        } catch (Throwable) {
            return false;
        } finally {
            $this->endUnsuppressedEvaluation($previousSuppress);
        }
    }

    protected function processColorScale(Conditional $conditional): bool
    {
        $previousSuppress = $this->beginUnsuppressedEvaluation();

        try {
            $wrapped = $this->wrapCellValue();
        } catch (Throwable) {
            return false;
        } finally {
            $this->endUnsuppressedEvaluation($previousSuppress);
        }

        if (is_numeric($wrapped) && $conditional->getColorScale()?->colorScaleReadyForUse()) {
            return true;
        }

        return false;
    }

    protected function processRangeOperator(Conditional $conditional): bool
    {
        $previousSuppress = $this->beginUnsuppressedEvaluation();

        try {
            $this->cell = $this->worksheet->getCell([$this->cellColumn, $this->cellRow]);
            $cellIsFormula = $this->cell->getDataType() === DataType::TYPE_FORMULA;
            [$cellValue, $isEmpty] = self::unwrapScalarValue($this->cell->getCalculatedValue());
            $cellIsText = self::isTextCell($this->cell) || ($cellIsFormula && $this->engine->wasLastFormulaResultTextCell());
            if ($isEmpty || (is_float($cellValue) && !is_finite($cellValue)) || (!$cellIsText && self::isExcelErrorValue($cellValue))) {
                return false;
            }

            $wrappedCellValue = self::wrapComparisonOperand($cellValue, $cellIsText);
            $rawConditions = $conditional->getConditions();
            if (!self::allConditionsHaveBalancedDelimiters($rawConditions)) {
                return false;
            }
            $conditions = $this->adjustFormulaConditions($rawConditions);
            $evaluated = [];
            foreach ($conditions as $condition) {
                $conditionStr = StringHelper::convertToString($condition);
                [$val, $isLiteral] = $this->evaluateConditionOperand($conditionStr);
                if ((is_float($val) && !is_finite($val)) || (!$isLiteral && self::isExcelErrorValue($val))) {
                    return false;
                }
                $evaluated[] = [self::wrapComparisonOperand($val, $isLiteral), $isLiteral];
            }
        } catch (Throwable) {
            return false;
        } finally {
            $this->endUnsuppressedEvaluation($previousSuppress);
        }

        if (count($evaluated) < 2) {
            return false;
        }
        usort(
            $evaluated,
            static function (array $a, array $b): int {
                if (BinaryComparison::compare($a[0], $b[0], '<', $a[1], $b[1]) === true) {
                    return -1;
                }
                if (BinaryComparison::compare($a[0], $b[0], '>', $a[1], $b[1]) === true) {
                    return 1;
                }

                return 0;
            }
        );

        [$low, $lowIsLiteral] = $evaluated[0];
        [$high, $highIsLiteral] = $evaluated[1];
        if ($conditional->getOperatorType() === Conditional::OPERATOR_NOTBETWEEN) {
            return BinaryComparison::compare($wrappedCellValue, $low, '<', $cellIsText, $lowIsLiteral) === true
                || BinaryComparison::compare($wrappedCellValue, $high, '>', $cellIsText, $highIsLiteral) === true;
        }

        return BinaryComparison::compare($wrappedCellValue, $low, '>=', $cellIsText, $lowIsLiteral) === true
            && BinaryComparison::compare($wrappedCellValue, $high, '<=', $cellIsText, $highIsLiteral) === true;
    }

    /** @return array{0: mixed, 1: bool} */
    private function evaluateConditionOperand(string $operand): array
    {
        $trimmed = self::stripOuterParentheses($operand);
        if ($trimmed === '' || !self::hasBalancedDelimiters($operand)) {
            return [ExcelError::VALUE(), false];
        }
        if (self::isQuotedStringLiteral($trimmed)) {
            return [str_replace('""', '"', substr($trimmed, 1, -1)), true];
        }
        $arrayFirstQuoted = false;
        if (self::isSingleArrayConstant($trimmed)) {
            $rows = self::splitArrayConstantParts(substr($trimmed, 1, -1), ';');
            $firstElem = trim(self::splitArrayConstantParts($rows[0], ',')[0]);
            $arrayFirstQuoted = self::isQuotedStringLiteral($firstElem);
        }

        try {
            $this->cell = $this->worksheet->getCell([$this->cellColumn, $this->cellRow]);
            $rawResult = $this->engine->calculateFormulaValue('=' . $operand, null, $this->cell, true);
            $isArrayResult = is_array($rawResult);
            $isRawCellScalar = !$isArrayResult && $this->engine->wasLastFormulaResultUnwrappedCell();
            [$rawScalar, $isEmpty] = self::unwrapScalarValue($rawResult);
            if ($isEmpty) {
                return [ExcelError::VALUE(), false];
            }
            $isQuotedResult = $arrayFirstQuoted || $this->engine->wasLastFormulaResultTextCell() || (
                !$isArrayResult
                && !$isRawCellScalar
                && is_string($rawScalar)
                && strlen($rawScalar) >= 2
                && $rawScalar[0] === Calculation::FORMULA_STRING_QUOTE
                && str_ends_with($rawScalar, Calculation::FORMULA_STRING_QUOTE)
                && substr($rawScalar, 1, -1) !== Functions::NOT_YET_IMPLEMENTED
            );
            $result = ($isArrayResult || $isRawCellScalar) ? $rawScalar : Calculation::unwrapResult($rawScalar);
            if (is_float($result) && !is_finite($result)) {
                return [ExcelError::NAN(), false];
            }
            if (!$isQuotedResult && self::isExcelErrorValue($result)) {
                return [$result, false];
            }

            return [$result, $isQuotedResult];
        } catch (Throwable) {
            return [ExcelError::VALUE(), false];
        }
    }

    private static function isSingleArrayConstant(string $trimmed): bool
    {
        $length = strlen($trimmed);
        if ($length < 2 || $trimmed[0] !== '{' || $trimmed[$length - 1] !== '}') {
            return false;
        }
        $inQuotes = false;
        for ($i = 1; $i < $length; ++$i) {
            $char = $trimmed[$i];
            if ($inQuotes) {
                if ($char === '"') {
                    if ($i + 1 < $length && $trimmed[$i + 1] === '"') {
                        ++$i;
                    } else {
                        $inQuotes = false;
                    }
                }

                continue;
            }
            if ($char === '"') {
                $inQuotes = true;
            } elseif ($char === '}') {
                return $i === $length - 1;
            }
        }

        return false;
    }

    private static function hasBalancedDelimiters(string $operand): bool
    {
        $parenDepth = 0;
        $braceDepth = 0;
        $arrayStart = null;
        $inDoubleQuotes = false;
        $inSingleQuotes = false;
        $length = strlen($operand);
        for ($i = 0; $i < $length; ++$i) {
            $char = $operand[$i];
            if ($inDoubleQuotes) {
                if ($char === '"') {
                    if ($i + 1 < $length && $operand[$i + 1] === '"') {
                        ++$i;
                    } else {
                        $inDoubleQuotes = false;
                    }
                }

                continue;
            }
            if ($inSingleQuotes) {
                if ($char === "'") {
                    if ($i + 1 < $length && $operand[$i + 1] === "'") {
                        ++$i;
                    } else {
                        $inSingleQuotes = false;
                    }
                }

                continue;
            }
            if ($char === '"') {
                $inDoubleQuotes = true;
            } elseif ($char === "'") {
                $inSingleQuotes = true;
            } elseif ($char === '(') {
                ++$parenDepth;
            } elseif ($char === ')') {
                --$parenDepth;
                if ($parenDepth < 0) {
                    return false;
                }
            } elseif ($char === '{') {
                if ($braceDepth > 0) {
                    return false;
                }
                $braceDepth = 1;
                $arrayStart = $i + 1;
            } elseif ($char === '}') {
                if ($braceDepth !== 1 || $arrayStart === null) {
                    return false;
                }
                if (!self::isValidArrayConstant(substr($operand, $arrayStart, $i - $arrayStart))) {
                    return false;
                }
                $braceDepth = 0;
                $arrayStart = null;
            } elseif ($char === ',' && $parenDepth === 0 && $braceDepth === 0) {
                return false;
            }
        }

        return !$inDoubleQuotes && !$inSingleQuotes && $parenDepth === 0 && $braceDepth === 0;
    }

    private static function isValidArrayConstant(string $content): bool
    {
        if (trim($content) === '') {
            return false;
        }
        $rows = self::splitArrayConstantParts($content, ';');
        $expectedColumns = null;
        foreach ($rows as $row) {
            $elements = self::splitArrayConstantParts($row, ',');
            $columnCount = count($elements);
            if ($expectedColumns === null) {
                $expectedColumns = $columnCount;
            } elseif ($columnCount !== $expectedColumns) {
                return false;
            }
            foreach ($elements as $element) {
                if (!self::isValidArrayConstantElement(trim($element))) {
                    return false;
                }
            }
        }

        return true;
    }

    /** @return list<string> */
    private static function splitArrayConstantParts(string $text, string $delimiter): array
    {
        $parts = [];
        $current = '';
        $inQuotes = false;
        $length = strlen($text);
        for ($i = 0; $i < $length; ++$i) {
            $char = $text[$i];
            if ($inQuotes) {
                $current .= $char;
                if ($char === '"') {
                    if ($i + 1 < $length && $text[$i + 1] === '"') {
                        $current .= '"';
                        ++$i;
                    } else {
                        $inQuotes = false;
                    }
                }

                continue;
            }
            if ($char === '"') {
                $inQuotes = true;
                $current .= $char;
            } elseif ($char === $delimiter) {
                $parts[] = $current;
                $current = '';
            } else {
                $current .= $char;
            }
        }
        $parts[] = $current;

        return $parts;
    }

    private static function isValidArrayConstantElement(string $item): bool
    {
        if ($item === '') {
            return false;
        }
        if (self::isQuotedStringLiteral($item)) {
            return true;
        }
        if (strcasecmp($item, 'TRUE') === 0 || strcasecmp($item, 'FALSE') === 0) {
            return true;
        }
        if (ErrorValue::isError(strtoupper($item), true)) {
            return true;
        }

        return preg_match('/^-?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?$/', $item) === 1
            && is_finite((float) $item);
    }

    protected function processDuplicatesComparison(Conditional $conditional): bool
    {
        $previousSuppress = $this->beginUnsuppressedEvaluation();

        try {
            $this->cell = $this->worksheet->getCell([$this->cellColumn, $this->cellRow]);
            $worksheetName = $this->cell->getWorksheet()->getTitle();
            [$cellValue, $isEmpty] = self::unwrapScalarValue($this->cell->getCalculatedValue());
            if ($isEmpty || (is_float($cellValue) && !is_finite($cellValue))) {
                return false;
            }
            $criterion = is_float($cellValue)
                ? ($cellValue === 0.0 ? '0' : sprintf('%.17H', $cellValue))
                : $this->cellConditionCheck($this->cell->getCalculatedValueString());

            $expression = sprintf(
                self::COMPARISON_DUPLICATES_OPERATORS[$conditional->getConditionType()],
                str_replace("'", "''", $worksheetName),
                $this->conditionalRange,
                $criterion
            );

            return $this->evaluateExpression($expression);
        } catch (Throwable) {
            return false;
        } finally {
            $this->endUnsuppressedEvaluation($previousSuppress);
        }
    }

    protected function processExpression(Conditional $conditional): bool
    {
        $previousSuppress = $this->beginUnsuppressedEvaluation();

        try {
            $this->cell = $this->worksheet->getCell([$this->cellColumn, $this->cellRow]);
            $rawConditions = $conditional->getConditions();
            if (!self::allConditionsHaveBalancedDelimiters($rawConditions)) {
                return false;
            }
            $conditions = $this->adjustFormulaConditions($rawConditions);
            if ($conditions === []) {
                return false;
            }
            $expression = array_pop($conditions);

            return $this->evaluateExpression($expression);
        } catch (Throwable) {
            return false;
        } finally {
            $this->endUnsuppressedEvaluation($previousSuppress);
        }
    }

    protected function evaluateExpression(string $expression): bool
    {
        if (!self::hasBalancedDelimiters($expression)) {
            return false;
        }

        $expression = "={$expression}";
        $previousSuppress = $this->beginUnsuppressedEvaluation();

        try {
            $this->cell = $this->worksheet->getCell([$this->cellColumn, $this->cellRow]);
            $result = Calculation::unwrapResult(
                $this->engine->calculateFormulaValue($expression, null, $this->cell, true)
            );
            [$result, $isEmpty] = self::unwrapScalarValue($result);
            if ($isEmpty || (is_float($result) && !is_finite($result)) || self::isExcelErrorValue($result)) {
                return false;
            }
            $result = (bool) $result;
        } catch (Throwable) {
            return false;
        } finally {
            $this->endUnsuppressedEvaluation($previousSuppress);
        }

        return $result;
    }
}
