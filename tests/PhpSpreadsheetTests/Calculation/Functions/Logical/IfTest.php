<?php

declare(strict_types=1);

namespace PhpOffice\PhpSpreadsheetTests\Calculation\Functions\Logical;

use PhpOffice\PhpSpreadsheet\Calculation\Calculation;
use PhpOffice\PhpSpreadsheet\Calculation\Exception as CalcException;
use PhpOffice\PhpSpreadsheet\Calculation\Logical\Conditional;
use PhpOffice\PhpSpreadsheet\Calculation\MathTrig\Operations;
use PhpOffice\PhpSpreadsheet\Cell\DataType;
use PhpOffice\PhpSpreadsheet\NamedFormula;
use PhpOffice\PhpSpreadsheet\NamedRange;
use PhpOffice\PhpSpreadsheet\Shared\Date;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Worksheet\Table;
use PHPUnit\Framework\Attributes\DataProvider;

class IfTest extends AllSetupTeardown
{
    #[DataProvider('providerIF')]
    public function testIF(mixed $expectedResult, mixed ...$args): void
    {
        $this->runTestCase('IF', $expectedResult, ...$args);
    }

    public static function providerIF(): array
    {
        return require 'tests/data/Calculation/Logical/IF.php';
    }

    public function testUnlikeTypes(): void
    {
        $sheet = $this->getSheet();
        $sheet->setCellValue('A1', '=IF("something" > 0, TRUE, FALSE)');
        self::assertTrue($sheet->getCell('A1')->getCalculatedValue());
    }

    /** @return array<string, array{mixed, string}> */
    public static function providerArrayCondition(): array
    {
        return [
            'SUM of IF' => [15, '=SUM(IF(A1:A4>3,A1:A4,0))'],
            'COUNT of IF with empty string' => [2, '=COUNT(IF(A1:A4>3,A1:A4,""))'],
            'SUMPRODUCT of IF' => [15, '=SUMPRODUCT(IF(A1:A4>3,A1:A4,0))'],
            'SUM of IFS' => [15, '=SUM(IFS(A1:A4>3,A1:A4,TRUE,0))'],
            'IF returns array' => [[[0], [1], [1], [0]], '=IF(A1:A4>3,1,0)'],
            'IFS returns array' => [[[0], [1], [1], [0]], '=IFS(A1:A4>3,1,TRUE,0)'],
            'IFS without match' => [[['#N/A'], [5], [10], ['#N/A']], '=IFS(A1:A4>3,A1:A4)'],
        ];
    }

    #[DataProvider('providerArrayCondition')]
    public function testArrayCondition(mixed $expected, string $formula): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $spreadsheet->returnArrayAsArray();
        $sheet = $this->getSheet();
        $sheet->fromArray([[1], [5], [10], [2]], null, 'A1');
        $sheet->getCell('C1')->setValue($formula);
        $result = $sheet->getCell('C1')->getCalculatedValue();
        self::assertSame($expected, $result);
    }

    /** @return array<string, array{mixed, string}> */
    public static function providerConditionCoercionAndPruning(): array
    {
        return [
            'unset blank cell condition' => [2, '=IF(A1, 1, 2)'],
            'explicit null cell condition' => [2, '=IF(A2, 1, 2)'],
            'empty argument condition' => [2, '=IF(, 1, 2)'],
            'empty condition and empty then with omitted else' => [false, '=IF(, )'],
            'all three arguments empty' => [0, '=IF(, , )'],
            'omitted 3rd arg with false condition' => [false, '=IF(FALSE, 1)'],
            'omitted 3rd arg with blank condition' => [false, '=IF(A1, 1)'],
            'blank unset 3rd arg with false condition' => [0, '=IF(FALSE, 1, A1)'],
            'blank null 3rd arg with false condition' => [0, '=IF(FALSE, 1, A2)'],
            'empty 3rd arg with false condition' => [0, '=IF(FALSE, 1, )'],
            'blank unset 2nd arg with true condition' => [0, '=IF(TRUE, A1, 2)'],
            'blank null 2nd arg with true condition' => [0, '=IF(TRUE, A2, 2)'],
            'empty 2nd arg with true condition' => [0, '=IF(TRUE, , 2)'],
            'numeric zero cell' => [2, '=IF(A11, 1, 2)'],
            'numeric negative cell' => [1, '=IF(A12, 1, 2)'],
            'float zero cell' => [2, '=IF(A13, 1, 2)'],
            'float positive cell' => [1, '=IF(A14, 1, 2)'],
            'string literal TRUE' => [1, '=IF("TRUE", 1, 2)'],
            'string literal FALSE' => [2, '=IF("FALSE", 1, 2)'],
            'string literal lowercase true' => [1, '=IF("true", 1, 2)'],
            'string literal lowercase false' => [2, '=IF("false", 1, 2)'],
            'empty string literal' => ['#VALUE!', '=IF("", 1, 2)'],
            'numeric string literal 0' => ['#VALUE!', '=IF("0", 1, 2)'],
            'numeric string literal 1' => ['#VALUE!', '=IF("1", 1, 2)'],
            'arbitrary text literal' => ['#VALUE!', '=IF("hello", 1, 2)'],
            'concatenated empty strings' => ['#VALUE!', '=IF("" & "", 1, 2)'],
            'concatenated TRUE string' => [1, '=IF("TR" & "UE", 1, 2)'],
            'concatenated FALSE string' => [2, '=IF("FA" & "LSE", 1, 2)'],
            'literal string matching internal marker' => ['#VALUE!', '=IF("Pruned branch", 1, 2)'],
            'quoted TRUE string via CONCAT' => ['#VALUE!', '=IF(CONCAT("""","TRUE",""""), 1, 2)'],
            'cell containing empty string' => ['#VALUE!', '=IF(A3, 1, 2)'],
            'cell containing string 0' => ['#VALUE!', '=IF(A4, 1, 2)'],
            'cell containing string 1' => ['#VALUE!', '=IF(A5, 1, 2)'],
            'cell containing hello' => ['#VALUE!', '=IF(A6, 1, 2)'],
            'cell containing string TRUE' => [1, '=IF(A7, 1, 2)'],
            'cell containing string FALSE' => [2, '=IF(A8, 1, 2)'],
            'cell containing string true' => [1, '=IF(A9, 1, 2)'],
            'cell containing string false' => [2, '=IF(A10, 1, 2)'],
            'unary negation of string 0' => [2, '=IF(-"0", 1, 2)'],
            'unary negation of string 1' => [1, '=IF(-"1", 1, 2)'],
            'unary negation of 0' => [2, '=IF(-0, 1, 2)'],
            'percentage of 0' => [2, '=IF(0%, 1, 2)'],
            'percentage of 100' => [1, '=IF(100%, 1, 2)'],
            'unary negation of non-numeric text' => ['#VALUE!', '=IF(-"abc", 1, 2)'],
            'division by zero condition' => ['#DIV/0!', '=IF(1/0, 1, B2)'],
            'arithmetic error condition' => ['#VALUE!', '=IF(1+"x", 1, 2)'],
            'NA error condition' => ['#N/A', '=IF(NA(), 1, 2)'],
            'nested IF with blank conditions' => [40, '=IF(A1, IF(TRUE, 10, 20), IF(A2, 30, 40))'],
            'nested IF returning string FALSE in condition' => [20, '=IF(IF(A1, "TRUE", "FALSE"), 10, 20)'],
            'nested IF returning unary expression in condition' => [10, '=IF(IF(A1, -"0", -"1"), 10, 20)'],
            'nested IF with error outer condition' => ['#DIV/0!', '=IF(1/0, IF(1/0, 1, 2), IF("bad", 3, 4))'],
            'nested IF with text outer condition' => ['#VALUE!', '=IF("hello", IF(TRUE, 1, 2), IF(FALSE, 3, 4))'],
            'OFFSET of IF with blank condition' => [200, '=OFFSET(IF(A1, C1, D1), 0, 0)'],
            'OFFSET of IF with explicit null condition' => [200, '=OFFSET(IF(A2, C1, D1), 0, 0)'],
            'OFFSET of IF with string TRUE condition' => [100, '=OFFSET(IF(A7, C1, D1), 0, 0)'],
            'OFFSET of IF with string FALSE condition' => [200, '=OFFSET(IF(A8, C1, D1), 0, 0)'],
        ];
    }

    #[DataProvider('providerConditionCoercionAndPruning')]
    public function testConditionCoercionWithAndWithoutBranchPruning(mixed $expected, string $formula): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $sheet = $this->getSheet();
        // A1 intentionally left unset
        $sheet->setCellValue('A2', null);
        $sheet->setCellValue('A3', '');
        $sheet->setCellValueExplicit('A4', '0', DataType::TYPE_STRING);
        $sheet->setCellValueExplicit('A5', '1', DataType::TYPE_STRING);
        $sheet->setCellValue('A6', 'hello');
        $sheet->setCellValue('A7', 'TRUE');
        $sheet->setCellValue('A8', 'FALSE');
        $sheet->setCellValue('A9', 'true');
        $sheet->setCellValue('A10', 'false');
        $sheet->setCellValue('A11', 0);
        $sheet->setCellValue('A12', -5);
        $sheet->setCellValue('A13', 0.0);
        $sheet->setCellValue('A14', 1.5);
        $sheet->setCellValue('B2', '=1/0');
        $sheet->setCellValue('C1', 100);
        $sheet->setCellValue('D1', 200);
        $sheet->setCellValue('E1', $formula);

        $calculation = Calculation::getInstance($spreadsheet);

        $calculation->enableBranchPruning();
        $calculation->clearCalculationCache();
        $prunedResult = $sheet->getCell('E1')->getCalculatedValue();
        self::assertSame($expected, $prunedResult, 'with branch pruning enabled');
        if (is_string($prunedResult)) {
            self::assertStringNotContainsString('Pruned branch', $prunedResult);
        }

        $calculation->disableBranchPruning();
        $calculation->clearCalculationCache();
        $unprunedResult = $sheet->getCell('E1')->getCalculatedValue();
        self::assertSame($expected, $unprunedResult, 'with branch pruning disabled');
    }

    public function testDirectStatementIfOmittedVsNullReturnIfFalse(): void
    {
        self::assertFalse(Conditional::statementIf(false, 1));
        self::assertNull(Conditional::statementIf(false, 1, null));
        self::assertNull(Conditional::statementIf(true, null, 2));
        self::assertSame(2, Conditional::statementIf(null, 1, 2));
        self::assertFalse(Conditional::statementIf(null, 1));
        self::assertSame([[1, 2], ['#N/A', '#N/A']], Conditional::statementIf([[true, false], []], 1, 2));
        self::assertSame([10, '#N/A'], Conditional::IFS([true, false], [10, 20], [], [30, 40]));
        $sentinelLike = "\0__OMITTED_RETURN_IF_FALSE__";
        self::assertSame($sentinelLike, Conditional::statementIf(false, 'a', $sentinelLike));
        self::assertSame($sentinelLike, Conditional::IFERROR($sentinelLike, 'fallback'));
        self::assertSame($sentinelLike, Conditional::IFNA($sentinelLike, 'fallback'));
        self::assertSame('#NUM!', Conditional::coerceCondition(NAN));
        self::assertSame('#NUM!', Conditional::coerceCondition(INF));
        self::assertSame('#NUM!', Conditional::coerceCondition(-INF));
    }

    public function testMultiArrayIfAndSingleElementArrayPruningAgreement(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $spreadsheet->returnArrayAsArray();
        $sheet = $this->getSheet();
        $sheet->fromArray([
            [1, 11, 21],
            [2, 12, 22],
            [null, 13, 23],
        ], null, 'A1', true);

        $calculation = Calculation::getInstance($spreadsheet);
        $sheet->setCellValue('D1', '=SUM(IF(A1:A2,A1:A2,B1:B2))');
        foreach ([true, false] as $prune) {
            $calculation->setBranchPruningEnabled($prune);
            $calculation->clearCalculationCache();
            self::assertSame(3, $sheet->getCell('D1')->getCalculatedValue());
        }

        $sheet->fromArray([
            [true, 11, 21],
            [false, 12, 22],
            [null, 13, 23],
        ], null, 'A1', true);
        // E1:E2 intentionally left blank

        $cases = [
            'three array args' => [[[11], [22]], '=IF(A1:A2,B1:B2,C1:C2)'],
            'array cond + array true + scalar false' => [[[11], [9]], '=IF(A1:A2,B1:B2,9)'],
            'array cond + scalar true + array false' => [[[9], [22]], '=IF(A1:A2,9,C1:C2)'],
            'array cond + array true + omitted false' => [[[11], [false]], '=IF(A1:A2,B1:B2)'],
            'array cond + array true + empty false' => [[[11], [0]], '=IF(A1:A2,B1:B2,)'],
            'array cond + blank return range' => [[[0], [22]], '=IF(A1:A2,E1:E2,C1:C2)'],
            'row cond broadcast with col arrays' => [[[11, 21], [12, 22]], '=IF({TRUE,FALSE},B1:B2,C1:C2)'],
            'unequal array heights pad with #N/A' => [[[11], [22], ['#N/A']], '=IF(A1:A2,B1:B3,C1:C2)'],
            'single-element TRUE array literal agrees pruned/unpruned' => [1, '=SUM(IF({TRUE},1,B1:B2))'],
            'single-element FALSE string array agrees pruned/unpruned' => [1, '=SUM(IF({"FALSE"},B1:B2,1))'],
            'single-cell blank range agrees pruned/unpruned' => [1, '=SUM(IF(A3:A3,B1:B2,1))'],
        ];

        foreach ($cases as $label => [$expected, $formula]) {
            $sheet->setCellValue('D1', $formula);
            $calculation->enableBranchPruning();
            $calculation->clearCalculationCache();
            $pruned = $sheet->getCell('D1')->getCalculatedValue();
            self::assertSame($expected, $pruned, "$label (pruning enabled)");

            $calculation->disableBranchPruning();
            $calculation->clearCalculationCache();
            $unpruned = $sheet->getCell('D1')->getCalculatedValue();
            self::assertSame($expected, $unpruned, "$label (pruning disabled)");
        }
    }

    public function testLocalizedBooleanTextConditions(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $sheet = $this->getSheet();
        $calculation = Calculation::getInstance($spreadsheet);
        $previousLocale = $calculation->getLocale();

        try {
            $calculation->setLocale('de');
            $sheet->setCellValue('A1', '=IF("WAHR", 1, 2)');
            $sheet->setCellValue('A2', '=IF("falsch", 1, 2)');
            $sheet->setCellValue('A3', '=IFS("falsch", 1, "WAHR", 2)');
            foreach ([true, false] as $prune) {
                $calculation->setBranchPruningEnabled($prune);
                $calculation->clearCalculationCache();
                self::assertSame(1, $sheet->getCell('A1')->getCalculatedValue());
                self::assertSame(2, $sheet->getCell('A2')->getCalculatedValue());
                self::assertSame(2, $sheet->getCell('A3')->getCalculatedValue());
            }
        } finally {
            $calculation->setLocale($previousLocale);
        }
    }

    public function testCellContainingLiteralQuotedBooleanReturnsValueError(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $sheet = $spreadsheet->getActiveSheet();
        $sheet->setCellValueExplicit('A1', '"TRUE"', DataType::TYPE_STRING);
        $sheet->setCellValue('B1', '=IF(A1, 1, 2)');

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calculation->setInstanceArrayReturnType($arrayMode);
            foreach ([true, false] as $prune) {
                $calculation->setBranchPruningEnabled($prune);
                $calculation->clearCalculationCache();
                self::assertSame('#VALUE!', $sheet->getCell('B1')->getCalculatedValue());
            }
        }
    }

    public function testBlankReturnValuesPreserveBlanknessInExpressionsAndRanges(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $sheet = $this->getSheet();
        $sheet->setCellValue('A1', false);
        $sheet->setCellValue('B1', null);
        $sheet->setCellValue('D1', 100);
        $sheet->setCellValue('C1', '=IF(A1, 5, B1)');
        $sheet->setCellValue('C2', '=IFS(TRUE, B1)');
        $sheet->setCellValue('C3', '=IFS(TRUE, )');
        $sheet->setCellValue('C4', '=IF(TRUE, B1, 2)&"x"');
        $sheet->setCellValue('C5', '=IFS(TRUE, B1)&"x"');
        $sheet->setCellValue('C6', '=IFERROR(1/0, B1)&"x"');
        $sheet->setCellValue('C7', '=IFNA(NA(), B1)&"x"');
        $sheet->setCellValue('C8', '=AVERAGE(IF(TRUE, B1:B1, D1:D1))');
        $sheet->setCellValue('C9', '=COUNT(IF(TRUE, B1:B1, D1:D1))');
        $sheet->setCellValue('C10', '=COUNTBLANK(IF(TRUE, B1:B1, D1:D1))');
        $sheet->setCellValue('C11', '=AVERAGE(IFS(TRUE, B1:B1))');
        $sheet->setCellValue('C12', '=AVERAGE(IFERROR(1/0, B1:B1))');
        $sheet->setCellValue('C13', '=AVERAGE(IFNA(NA(), B1:B1))');

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calculation->setInstanceArrayReturnType($arrayMode);
            foreach ([true, false] as $prune) {
                $calculation->setBranchPruningEnabled($prune);
                $calculation->clearCalculationCache();
                $context = "$arrayMode, prune=" . ($prune ? 'true' : 'false');
                self::assertSame(0, $sheet->getCell('C1')->getCalculatedValue(), "IF cell display ($context)");
                self::assertSame(0, $sheet->getCell('C2')->getCalculatedValue(), "IFS cell display ($context)");
                self::assertSame(0, $sheet->getCell('C3')->getCalculatedValue(), "IFS empty arg ($context)");
                self::assertSame('x', $sheet->getCell('C4')->getCalculatedValue(), "IF&x ($context)");
                self::assertSame('x', $sheet->getCell('C5')->getCalculatedValue(), "IFS&x ($context)");
                self::assertSame('x', $sheet->getCell('C6')->getCalculatedValue(), "IFERROR&x ($context)");
                self::assertSame('x', $sheet->getCell('C7')->getCalculatedValue(), "IFNA&x ($context)");
                self::assertSame('#DIV/0!', $sheet->getCell('C8')->getCalculatedValue(), "AVG IF B1:B1 ($context)");
                self::assertSame(0, $sheet->getCell('C9')->getCalculatedValue(), "COUNT IF B1:B1 ($context)");
                self::assertSame(1, $sheet->getCell('C10')->getCalculatedValue(), "COUNTBLANK IF B1:B1 ($context)");
                self::assertSame('#DIV/0!', $sheet->getCell('C11')->getCalculatedValue(), "AVG IFS B1:B1 ($context)");
                self::assertSame('#DIV/0!', $sheet->getCell('C12')->getCalculatedValue(), "AVG IFERROR B1:B1 ($context)");
                self::assertSame('#DIV/0!', $sheet->getCell('C13')->getCalculatedValue(), "AVG IFNA B1:B1 ($context)");
            }
        }
    }

    public function testRangeAndArrayConditionsDoNotLeakPrunedBranch(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $spreadsheet->returnArrayAsArray();
        $sheet = $this->getSheet();
        $sheet->setCellValue('A1', true);
        $sheet->setCellValue('A2', false);
        // A3 intentionally left blank
        $sheet->setCellValue('A4', 'hello');
        $sheet->setCellValue('A5', 5);
        $sheet->setCellValue('A6', '=1/0');
        $sheet->setCellValue('A7', 'TRUE');
        $sheet->setCellValue('A8', 'FALSE');
        $sheet->setCellValue('B1', null);

        $cases = [
            'two-cell boolean range' => [[[1], [2]], '=IF(A1:A2, 1, 2)'],
            'range with omitted 3rd arg' => [[[1], [false]], '=IF(A1:A2, 1)'],
            'range with blank cell 3rd arg' => [[[1], [0]], '=IF(A1:A2, 1, B1)'],
            'range with empty 3rd arg' => [[[1], [0]], '=IF(A1:A2, 1, )'],
            'range with blank 2nd arg' => [[[0], [2]], '=IF(A1:A2, B1, 2)'],
            'mixed types range' => [
                [[1], [2], [2], ['#VALUE!'], [1], ['#DIV/0!'], [1], [2]],
                '=IF(A1:A8, 1, 2)',
            ],
            'nested IF inside range IF' => [[[10], [40]], '=IF(A1:A2, IF(TRUE, 10, 20), IF(FALSE, 30, 40))'],
            'scalar blank 3rd arg in array mode' => [0, '=IF(FALSE, 1, B1)'],
            'scalar omitted 3rd arg in array mode' => [false, '=IF(FALSE, 1)'],
        ];

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ($cases as $label => [$expected, $formula]) {
            $sheet->setCellValue('D1', $formula);

            $calculation->enableBranchPruning();
            $calculation->clearCalculationCache();
            $pruned = $sheet->getCell('D1')->getCalculatedValue();
            self::assertSame($expected, $pruned, "$label (pruning enabled)");

            $calculation->disableBranchPruning();
            $calculation->clearCalculationCache();
            $unpruned = $sheet->getCell('D1')->getCalculatedValue();
            self::assertSame($expected, $unpruned, "$label (pruning disabled)");
        }
    }

    public function testStructuredReferenceAndDefinedNameConditions(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $spreadsheet->returnArrayAsArray();
        $sheet = $this->getSheet();
        $sheet->fromArray([
            ['Flag', 'Result'],
            [true, '=IF(Tbl[@Flag], 10, 20)'],
            [false, '=IF(Tbl[@Flag], 10, 20)'],
            [null, '=IF(Tbl[@Flag], 10, 20)'],
            ['FALSE', '=IF(Tbl[@Flag], 10, 20)'],
            ['"FALSE"', '=IF(Tbl[@Flag], 10, 20)'],
            ['hello', '=IF(Tbl[@Flag], 10, 20)'],
        ], null, 'A1', true);
        $sheet->addTable(new Table('A1:B7', 'Tbl'));
        $spreadsheet->addNamedRange(new NamedRange('FlagRange', $sheet, '$A$2:$A$3'));
        $spreadsheet->addNamedFormula(new NamedFormula('FalseStr', $sheet, '="FALSE"'));
        $spreadsheet->addNamedFormula(new NamedFormula('DivErr', $sheet, '=1/0'));

        $sheet->setCellValue('D1', '=IF(Tbl[Flag], 1, 2)');
        $sheet->setCellValue('E1', '=IF(FlagRange, 1, 2)');
        $sheet->setCellValue('F1', '=IF(FalseStr, 1, 2)');
        $sheet->setCellValue('G1', '=IF(DivErr, 1, 2)');

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ([true, false] as $prune) {
            $calculation->setBranchPruningEnabled($prune);
            $calculation->clearCalculationCache();
            $mode = $prune ? 'pruning enabled' : 'pruning disabled';

            self::assertSame(10, $sheet->getCell('B2')->getCalculatedValue(), "row 2 ($mode)");
            self::assertSame(20, $sheet->getCell('B3')->getCalculatedValue(), "row 3 ($mode)");
            self::assertSame(20, $sheet->getCell('B4')->getCalculatedValue(), "row 4 ($mode)");
            self::assertSame(20, $sheet->getCell('B5')->getCalculatedValue(), "row 5 ($mode)");
            self::assertSame('#VALUE!', $sheet->getCell('B6')->getCalculatedValue(), "row 6 quoted FALSE ($mode)");
            self::assertSame('#VALUE!', $sheet->getCell('B7')->getCalculatedValue(), "row 7 ($mode)");
            self::assertSame([[1], [2], [2], [2], ['#VALUE!'], ['#VALUE!']], $sheet->getCell('D1')->getCalculatedValue(), "table column ($mode)");
            self::assertSame([[1], [2]], $sheet->getCell('E1')->getCalculatedValue(), "named range ($mode)");
            self::assertSame(2, $sheet->getCell('F1')->getCalculatedValue(), "named formula FALSE ($mode)");
            self::assertSame('#DIV/0!', $sheet->getCell('G1')->getCalculatedValue(), "named formula DIV0 ($mode)");
        }
    }

    public function testScalarConditionPreservesBlanksInSelectedMultiCellRange(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $sheet = $this->getSheet();
        $sheet->setCellValue('A1', 10);
        // A2 intentionally left blank
        $sheet->setCellValue('A3', 20);
        $sheet->setCellValue('B1', 100);
        $sheet->setCellValue('B2', 200);
        $sheet->setCellValue('B3', 300);

        $sheet->setCellValue('D1', '=AVERAGE(IF(TRUE,A1:A3,B1:B3))');
        $sheet->setCellValue('D2', '=COUNT(IF(TRUE,A1:A3,B1:B3))');
        $sheet->setCellValue('D3', '=MIN(IF(TRUE,A1:A3,B1:B3))');
        $sheet->setCellValue('D4', '=COUNTA(IF(TRUE,A1:A3,B1:B3))');
        $sheet->setCellValue('D5', '=COUNTBLANK(IF(TRUE,A1:A3,B1:B3))');
        $sheet->setCellValue('D6', '=AVERAGE(IFS(TRUE,A1:A3))');
        $sheet->setCellValue('D7', '=AVERAGE(IFERROR(1/0,A1:A3))');
        $sheet->setCellValue('D8', '=AVERAGE(IFNA(NA(),A1:A3))');

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calculation->setInstanceArrayReturnType($arrayMode);
            foreach ([true, false] as $prune) {
                $calculation->setBranchPruningEnabled($prune);
                $calculation->clearCalculationCache();
                $context = "$arrayMode / prune=" . ($prune ? 'true' : 'false');

                self::assertEquals(15, $sheet->getCell('D1')->getCalculatedValue(), "AVERAGE(IF range) ($context)");
                self::assertSame(2, $sheet->getCell('D2')->getCalculatedValue(), "COUNT(IF range) ($context)");
                self::assertEquals(10, $sheet->getCell('D3')->getCalculatedValue(), "MIN(IF range) ($context)");
                self::assertSame(2, $sheet->getCell('D4')->getCalculatedValue(), "COUNTA(IF range) ($context)");
                self::assertSame(1, $sheet->getCell('D5')->getCalculatedValue(), "COUNTBLANK(IF range) ($context)");
                self::assertEquals(15, $sheet->getCell('D6')->getCalculatedValue(), "AVERAGE(IFS range) ($context)");
                self::assertEquals(15, $sheet->getCell('D7')->getCalculatedValue(), "AVERAGE(IFERROR range) ($context)");
                self::assertEquals(15, $sheet->getCell('D8')->getCalculatedValue(), "AVERAGE(IFNA range) ($context)");
            }
        }
    }

    public function testArrayIfDownstreamPositionalAlignmentAndNoKeyLeak(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $sheet = $this->getSheet();
        $sheet->setCellValue('A1', 2);
        $sheet->setCellValue('A2', 3);
        $sheet->setCellValue('B1', 11);
        $sheet->setCellValue('B2', 12);
        // B3 intentionally left blank
        $sheet->setCellValue('F1', false);
        $sheet->setCellValue('F2', false);

        $sheet->setCellValue('C1', '=SUM(POWER(IF(A1:A2>0,A1:A2,0),A1:A2))');
        $sheet->setCellValue('C2', '=SUM(POWER(IF({TRUE;FALSE},A1:A2,0),A1:A2))');
        $sheet->setCellValue('C3', '=SUM(POWER(IF(A1:A2>0,2,3),{2;3}))');
        $sheet->setCellValue('C4', '=SUM(POWER(IF(A1:A2>0,2,3),{1,2;2,3}))');
        $sheet->setCellValue('C5', '=SUM(POWER({1,2;2,3},IF(A1:A2>0,2,3)))');
        $sheet->setCellValue('C6', '=SUM(IF(F1:F2,B1:B2,10))');
        $sheet->setCellValue('C7', '=SUM(DATE({2023;2024},1,{1;2}))');
        $sheet->setCellValue('C8', '=SUM(DAYS(B1:B3,B1:B3))');
        $sheet->setCellValue('D5', '=CONCATENATE(IF(A1:A2>0,"yes","no"),"!")');

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calculation->setInstanceArrayReturnType($arrayMode);
            foreach ([true, false] as $prune) {
                $calculation->setBranchPruningEnabled($prune);
                $calculation->clearCalculationCache();
                $context = "$arrayMode / prune=" . ($prune ? 'true' : 'false');

                self::assertEquals(31, $sheet->getCell('C1')->getCalculatedValue(), "POWER IF range ($context)");
                self::assertEquals(4, $sheet->getCell('C2')->getCalculatedValue(), "POWER IF literal+range ($context)");
                self::assertEquals(12, $sheet->getCell('C3')->getCalculatedValue(), "POWER IF range+literal ($context)");
                self::assertEquals(18, $sheet->getCell('C4')->getCalculatedValue(), "POWER IF vec+mat ($context)");
                self::assertEquals(18, $sheet->getCell('C5')->getCalculatedValue(), "POWER mat+IF vec ($context)");
                self::assertEquals(20, $sheet->getCell('C6')->getCalculatedValue(), "SUM IF false range ($context)");
                self::assertEquals(44927 + 45293, $sheet->getCell('C7')->getCalculatedValue(), "DATE non-adjacent arrays ($context)");
                self::assertEquals(0, $sheet->getCell('C8')->getCalculatedValue(), "DAYS with blank cell ($context)");
                $expectedConcat = ($arrayMode === Calculation::RETURN_ARRAY_AS_VALUE) ? 'yes!' : [['yes!'], ['yes!']];
                self::assertSame($expectedConcat, $sheet->getCell('D5')->getCalculatedValue(), "CONCATENATE IF ($context)");

                $sheet->setCellValue('E1', '=COUNTIF(IF(A1:A2>0,2,3),2)');
                $threw = false;

                try {
                    $sheet->getCell('E1')->getCalculatedValue();
                } catch (CalcException) {
                    $threw = true;
                }
                self::assertTrue($threw, "COUNTIF rejects calculated IF array ($context)");
            }
        }
    }

    public function testMatrixPairingBlanksJaggedKeysVlookupAndBlankConsumers(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $sheet = $this->getSheet();
        // A1 intentionally blank
        $sheet->setCellValue('B1', 2);
        // B2 intentionally blank
        $sheet->setCellValue('C1', 2);
        $sheet->setCellValue('C2', 3);
        // VLOOKUP table in J1:K3, lookup values in M1:M2, column indexes in N1:N2
        $sheet->fromArray([['k1', 100], ['k2', 200], ['k3', 300]], null, 'J1');
        $sheet->fromArray([['k1'], ['k3']], null, 'M1');
        $sheet->fromArray([[2], [2]], null, 'N1');

        $sheet->setCellValue('D1', '=SUM(DAYS(B1:B2,C1:C2))');
        $sheet->setCellValue('D2', '=SUM(POWER(C1:C2,B1:B2))');
        $sheet->setCellValue('D3', '=SUM(POWER(C1:C2,{2;0}))');
        $sheet->setCellValue('D4', '=SUM(EDATE({45000,45001;45002,45003},B1:B2))');
        $sheet->setCellValue('D5', '=SUM(EOMONTH({45000,45001;45002,45003},B1:B2))');
        $sheet->setCellValue('D6', '=COUNT(IFS(TRUE,A1))');
        $sheet->setCellValue('D7', '=COUNT(IF(TRUE,A1,1))');
        $sheet->setCellValue('D8', '=COUNTA(IFS(TRUE,A1))');
        $sheet->setCellValue('D9', '=EDATE(45000,IF(TRUE,A1,1))');
        $sheet->setCellValue('D10', '=EOMONTH(45000,IF(TRUE,A1,1))');
        $sheet->setCellValue('D11', '=DATE(2024,1,IF(TRUE,A1,1))');
        $sheet->setCellValue('D12', '=DELTA(IF(TRUE,A1,1),0)');
        $sheet->setCellValue('D13', '=WORKDAY(45000,IF(TRUE,A1,1))');
        $sheet->setCellValue('D14', '=SUM(VLOOKUP(M1:M2,J1:K3,N1:N2,FALSE))');
        $sheet->setCellValue('F1', '=CONCATENATE(POWER(C1:C2,IF({TRUE;FALSE},2,3)),"!")');

        self::assertSame(
            [[4.0, '#N/A'], [27.0, 256.0]],
            Operations::power([[2], [3, 4]], [[2, 3], [3, 4]])
        );

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calculation->setInstanceArrayReturnType($arrayMode);
            foreach ([true, false] as $prune) {
                $calculation->setBranchPruningEnabled($prune);
                $calculation->clearCalculationCache();
                $context = "$arrayMode / prune=" . ($prune ? 'true' : 'false');

                self::assertSame(-3, $sheet->getCell('D1')->getCalculatedValue(), "DAYS blank ($context)");
                self::assertEquals(5.0, $sheet->getCell('D2')->getCalculatedValue(), "POWER blank exponent ($context)");
                self::assertEquals(5.0, $sheet->getCell('D3')->getCalculatedValue(), "POWER literal zero exponent ($context)");
                self::assertEquals(45061 + 45062 + 45002 + 45003, $sheet->getCell('D4')->getCalculatedValue(), "EDATE vector+matrix blank ($context)");
                self::assertEquals(45077 + 45077 + 45016 + 45016, $sheet->getCell('D5')->getCalculatedValue(), "EOMONTH vector+matrix blank ($context)");
                self::assertSame(0, $sheet->getCell('D6')->getCalculatedValue(), "COUNT(IFS blank) ($context)");
                self::assertSame(0, $sheet->getCell('D7')->getCalculatedValue(), "COUNT(IF blank) ($context)");
                self::assertSame(0, $sheet->getCell('D8')->getCalculatedValue(), "COUNTA(IFS blank) ($context)");
                self::assertEquals(45000.0, $sheet->getCell('D9')->getCalculatedValue(), "EDATE(IF blank) ($context)");
                self::assertEquals(45016.0, $sheet->getCell('D10')->getCalculatedValue(), "EOMONTH(IF blank) ($context)");
                self::assertEquals(45291.0, $sheet->getCell('D11')->getCalculatedValue(), "DATE(IF blank) ($context)");
                self::assertSame(1, $sheet->getCell('D12')->getCalculatedValue(), "DELTA(IF blank) ($context)");
                self::assertEquals(45000.0, $sheet->getCell('D13')->getCalculatedValue(), "WORKDAY(IF blank) ($context)");
                $expectedPowerConcat = ($arrayMode === Calculation::RETURN_ARRAY_AS_VALUE) ? '4!' : [['4!'], ['27!']];
                self::assertSame($expectedPowerConcat, $sheet->getCell('F1')->getCalculatedValue(), "CONCATENATE(POWER) no key leak ($context)");
                self::assertEquals(400, $sheet->getCell('D14')->getCalculatedValue(), "VLOOKUP non-adjacent arrays ($context)");

                $sheet->setCellValue('E2', '=COUNTIF(POWER(C1:C2,IF({TRUE;FALSE},2,3)),4)');
                $threw = false;

                try {
                    $sheet->getCell('E2')->getCalculatedValue();
                } catch (CalcException) {
                    $threw = true;
                }
                self::assertTrue($threw, "COUNTIF rejects calculated POWER array ($context)");
            }
        }
    }

    public function testBlankConsumersDaysZeroAndUnequalArrayNaPadding(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $sheet = $spreadsheet->getActiveSheet();
        // A1 and B2 intentionally blank
        $sheet->setCellValue('B1', 1);
        $sheet->setCellValue('C1', 3.14);
        $sheet->setCellValue('C2', 2.71);
        $sheet->setCellValue('D1', 2);
        $sheet->setCellValue('D2', 3);
        $sheet->setCellValue('D3', 4);
        $sheet->setCellValue('E1', 'Val');
        $sheet->setCellValue('E2', null);
        $sheet->addTable(new Table('E1:E2', 'BlankTbl'));

        $sheet->setCellValue('G1', '=SUM(TRUNC(C1:C2,B1:B2))');
        $sheet->setCellValue('G2', '=TRUNC(3.14,IF(TRUE,A1,2))');
        $sheet->setCellValue('G3', '=DATEDIF(45000,45100,IF(TRUE,A1,"D"))');
        $sheet->setCellValue('G4', '=IFERROR(DATEDIF(1,10,IFS(TRUE,A1)),9)');
        $sheet->setCellValue('G5', '=IFERROR(IMPOWER("2",IF(TRUE,A1,1)),9)');
        $sheet->setCellValue('G6', '=IFERROR(IMABS(IF(TRUE,A1,1)),9)');
        $sheet->setCellValue('G7', '=IMPOWER("1+i",IF(TRUE,A1,2))');
        $sheet->setCellValue('G8', '=CONVERT(1,"m",IF(TRUE,A1,"cm"))');
        $sheet->setCellValue('G9', '=CONVERT(1,IF(TRUE,A1,"m"),"cm")');
        $sheet->setCellValue('G10', '=ARRAYTOTEXT(D1:D2,IF(TRUE,A1,1))');
        $sheet->setCellValue('G11', '=SUM(CEILING(C1:C2,B1:B2))');
        $sheet->setCellValue('G12', '=CEILING(5,IF(TRUE,A1,2))');
        $sheet->setCellValue('G13', '=SUM(FLOOR(C1:C2,B1:B2))');
        $sheet->setCellValue('G14', '=FLOOR(5,IF(TRUE,A1,2))');
        $sheet->setCellValue('G15', '=DAYS(3,IF(TRUE,A1,1))');
        $sheet->setCellValue('G16', '=DAYS(45000,IF(TRUE,A1,1))');
        $sheet->setCellValue('G17', '=SUM(POWER(IF({TRUE;FALSE},2,3),D1:D3))');
        $sheet->setCellValue('H1', '=POWER(IF({TRUE;FALSE},2,3),D1:D3)');
        $sheet->setCellValue('I1', '=TEXTSPLIT("a,,b",",",,IF(TRUE,A1,1))');
        $sheet->setCellValue('I5', '=TEXTSPLIT("a,b",",",,FALSE,IF(TRUE,A1,1))');
        $sheet->setCellValue('I9', '=RANDARRAY(2,2,1,10,IF(TRUE,A1,1))');
        $sheet->setCellValue('M1', '=IMPOWER(B1:B2,B1:B2)');
        $sheet->setCellValue('N1', '=IMPOWER(IF({TRUE;FALSE},"2","3"),B1:B2)');
        $sheet->setCellValue('O1', '=IMSUB({"1+i";"2+i"},B1:B2)');
        $sheet->setCellValue('P1', '=IMDIV(B1:B2,{"1+i";"2+i"})');
        $sheet->setCellValue('Q1', '=CONVERT({1;2},B1:B2,"cm")');
        $sheet->setCellValue('R1', '=DATEDIF(45000,{45100;45200},B1:B2)');
        $sheet->setCellValue('F2', '=COUNT(IF(TRUE,BlankTbl[@Val],1))');

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calculation->setInstanceArrayReturnType($arrayMode);
            foreach ([true, false] as $prune) {
                $calculation->setBranchPruningEnabled($prune);
                $calculation->clearCalculationCache();
                $context = "$arrayMode / prune=" . ($prune ? 'true' : 'false');

                self::assertEqualsWithDelta(5.1, $sheet->getCell('G1')->getCalculatedValue(), 1E-12, "TRUNC pair ($context)");
                self::assertSame(3.0, $sheet->getCell('G2')->getCalculatedValue(), "TRUNC blank ($context)");
                self::assertSame('#VALUE!', $sheet->getCell('G3')->getCalculatedValue(), "DATEDIF blank ($context)");
                self::assertSame(9, $sheet->getCell('G4')->getCalculatedValue(), "IFERROR DATEDIF ($context)");
                self::assertSame('1', $sheet->getCell('G5')->getCalculatedValue(), "IMPOWER blank ($context)");
                self::assertSame(0.0, $sheet->getCell('G6')->getCalculatedValue(), "IMABS blank ($context)");
                self::assertSame('1', $sheet->getCell('G7')->getCalculatedValue(), "IMPOWER 1+i blank ($context)");
                self::assertSame('#N/A', $sheet->getCell('G8')->getCalculatedValue(), "CONVERT to blank ($context)");
                self::assertSame('#N/A', $sheet->getCell('G9')->getCalculatedValue(), "CONVERT from blank ($context)");
                self::assertSame('2, 3', $sheet->getCell('G10')->getCalculatedValue(), "ARRAYTOTEXT blank ($context)");
                self::assertSame(4.0, $sheet->getCell('G11')->getCalculatedValue(), "CEILING pair ($context)");
                self::assertSame(0.0, $sheet->getCell('G12')->getCalculatedValue(), "CEILING blank ($context)");
                self::assertSame('#DIV/0!', $sheet->getCell('G13')->getCalculatedValue(), "FLOOR pair ($context)");
                self::assertSame('#DIV/0!', $sheet->getCell('G14')->getCalculatedValue(), "FLOOR blank ($context)");
                self::assertSame(3, $sheet->getCell('G15')->getCalculatedValue(), "DAYS(3, blank) ($context)");
                self::assertSame(45000, $sheet->getCell('G16')->getCalculatedValue(), "DAYS(45000, blank) ($context)");
                self::assertSame('#N/A', $sheet->getCell('G17')->getCalculatedValue(), "SUM(POWER unequal) ($context)");
                self::assertSame(0, $sheet->getCell('F2')->getCalculatedValue(), "COUNT(Tbl[@Val] blank) ($context)");

                if ($arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY) {
                    self::assertEquals([[4], [27], ['#N/A']], $sheet->getCell('H1')->getCalculatedValue(), "POWER unequal array ($context)");
                    self::assertSame([['a', '', 'b']], $sheet->getCell('I1')->getCalculatedValue(), "TEXTSPLIT blank ignoreEmpty ($context)");
                    self::assertSame([['a', 'b']], $sheet->getCell('I5')->getCalculatedValue(), "TEXTSPLIT blank matchMode ($context)");
                    self::assertIsArray($sheet->getCell('I9')->getCalculatedValue(), "RANDARRAY blank wholeNumber ($context)");
                    self::assertSame([['2'], ['1']], $sheet->getCell('N1')->getCalculatedValue(), "IMPOWER IF+blank range ($context)");
                    self::assertSame([['1'], ['#NUM!']], $sheet->getCell('M1')->getCalculatedValue(), "IMPOWER blank base^0 ($context)");
                } else {
                    self::assertSame('a', $sheet->getCell('I1')->getCalculatedValue(), "TEXTSPLIT value mode ($context)");
                    self::assertSame('a', $sheet->getCell('I5')->getCalculatedValue(), "TEXTSPLIT matchMode value mode ($context)");
                    self::assertIsFloat($sheet->getCell('I9')->getCalculatedValue(), "RANDARRAY value mode ($context)");
                    self::assertSame('1', $sheet->getCell('M1')->getCalculatedValue(), "IMPOWER blank base^0 value mode ($context)");
                }
                // Verify paired blank ranges do not throw TypeError in any mode
                self::assertNotNull($sheet->getCell('O1')->getCalculatedValue());
                self::assertNotNull($sheet->getCell('P1')->getCalculatedValue());
                self::assertNotNull($sheet->getCell('Q1')->getCalculatedValue());
                self::assertNotNull($sheet->getCell('R1')->getCalculatedValue());
            }
        }
    }

    public function testStructuredReferenceRowContextTextSplitImDivOptionsAndDaysBounds(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $sheet = $spreadsheet->getActiveSheet();
        $sheet->setCellValue('A1', 'Val');
        // A2 intentionally blank
        $sheet->setCellValue('A3', 9);
        $sheet->setCellValue('B1', 2);
        // B2 intentionally blank
        $sheet->setCellValue('C2', 3);
        $sheet->setCellValue('C3', 7);
        // D1 intentionally blank
        $sheet->addTable(new Table('A1:A3', 'RowCtxTbl'));

        $sheet->setCellValue('F2', '=IF("FALSE",C3,RowCtxTbl[@Val])');
        $sheet->setCellValue('G2', '=COUNT(IF("FALSE",C3,RowCtxTbl[@Val]))');
        $sheet->setCellValue('H2', '=COUNTA(IF("FALSE",C3,RowCtxTbl[@Val]))');
        $sheet->setCellValue('I2', '=ISBLANK(IF("FALSE",C3,RowCtxTbl[@Val]))');
        $sheet->setCellValue('F3', '=IF("FALSE",C2,RowCtxTbl[@Val])');
        $sheet->setCellValue('G3', '=COUNT(IF("FALSE",C2,RowCtxTbl[@Val]))');
        $sheet->setCellValue('J1', '=TEXTSPLIT("a,b",IF(TRUE,D1,1),",")');
        $sheet->setCellValue('K1', '=TEXTSPLIT("a,b",IF(TRUE,D1,","))');
        $sheet->setCellValue('L1', '=TEXTSPLIT("a;b",,";")');
        $sheet->setCellValue('F7', '=ARRAYTOTEXT(IF(TRUE,D1,1),0)');
        $sheet->setCellValue('F8', '=IFERROR(ARRAYTOTEXT(C2:C3,IF("bad",1,0)),99)');
        $sheet->setCellValue('F9', '=IFERROR(TEXTSPLIT("a,b",",",,IF("bad",1,0)),99)');
        $sheet->setCellValue('F10', '=IFERROR(TEXTSPLIT("a,b",",",,,IF("bad",1,0)),99)');
        $sheet->setCellValue('F11', '=IFERROR(RANDARRAY(1,1,1,2,IF("bad",1,0)),99)');
        $sheet->setCellValue('F12', '=IFERROR(IMDIV("1",IF(TRUE,D1,1)),99)');
        $sheet->setCellValue('F13', '=IMDIV("1",IF(TRUE,D1,1))');
        $sheet->setCellValue('M1', '=IFERROR(IMDIV(B1:B2,B1:B2),99)');
        $sheet->setCellValue('F15', '=DAYS(2958465,1)');
        $sheet->setCellValue('F16', '=DAYS(2958466,1)');
        $sheet->setCellValue('F17', '=DAYS(1,2958466)');

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calculation->setInstanceArrayReturnType($arrayMode);
            foreach ([true, false] as $prune) {
                $calculation->setBranchPruningEnabled($prune);
                $calculation->clearCalculationCache();
                $context = "$arrayMode / prune=" . ($prune ? 'true' : 'false');

                self::assertSame(0, $sheet->getCell('F2')->getCalculatedValue(), "IF C3 Tbl[@Val] ($context)");
                self::assertSame(0, $sheet->getCell('G2')->getCalculatedValue(), "COUNT IF C3 Tbl[@Val] ($context)");
                self::assertSame(0, $sheet->getCell('H2')->getCalculatedValue(), "COUNTA IF C3 Tbl[@Val] ($context)");
                self::assertTrue($sheet->getCell('I2')->getCalculatedValue(), "ISBLANK IF C3 Tbl[@Val] ($context)");
                self::assertSame(9, $sheet->getCell('F3')->getCalculatedValue(), "IF C2 Tbl[@Val] row 3 ($context)");
                self::assertSame(1, $sheet->getCell('G3')->getCalculatedValue(), "COUNT IF C2 Tbl[@Val] row 3 ($context)");
                self::assertSame('', $sheet->getCell('F7')->getCalculatedValue(), "ARRAYTOTEXT scalar blank ($context)");
                self::assertSame(99, $sheet->getCell('F8')->getCalculatedValue(), "ARRAYTOTEXT error format ($context)");
                self::assertSame(99, $sheet->getCell('F9')->getCalculatedValue(), "TEXTSPLIT error ignoreEmpty ($context)");
                self::assertSame(99, $sheet->getCell('F10')->getCalculatedValue(), "TEXTSPLIT error matchMode ($context)");
                self::assertSame(99, $sheet->getCell('F11')->getCalculatedValue(), "RANDARRAY error wholeNumber ($context)");
                self::assertSame(99, $sheet->getCell('F12')->getCalculatedValue(), "IFERROR IMDIV blank divisor ($context)");
                self::assertSame('#NUM!', $sheet->getCell('F13')->getCalculatedValue(), "IMDIV blank divisor ($context)");
                self::assertSame(2958464, $sheet->getCell('F15')->getCalculatedValue(), "DAYS max valid 1900 ($context)");
                self::assertSame('#NUM!', $sheet->getCell('F16')->getCalculatedValue(), "DAYS above max 1900 ($context)");
                self::assertSame('#NUM!', $sheet->getCell('F17')->getCalculatedValue(), "DAYS start above max 1900 ($context)");

                if ($arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY) {
                    self::assertSame([['a'], ['b']], $sheet->getCell('J1')->getCalculatedValue(), "TEXTSPLIT blank col delim + row delim ($context)");
                    self::assertSame([['a,b']], $sheet->getCell('K1')->getCalculatedValue(), "TEXTSPLIT blank col delim only ($context)");
                    self::assertSame([['a'], ['b']], $sheet->getCell('L1')->getCalculatedValue(), "TEXTSPLIT omitted col delim ($context)");
                    self::assertSame([['1'], [99]], $sheet->getCell('M1')->getCalculatedValue(), "IFERROR IMDIV array blank divisor ($context)");
                } else {
                    self::assertSame('a', $sheet->getCell('J1')->getCalculatedValue(), "TEXTSPLIT value mode ($context)");
                    self::assertSame('a,b', $sheet->getCell('K1')->getCalculatedValue(), "TEXTSPLIT blank col delim value mode ($context)");
                    self::assertSame('a', $sheet->getCell('L1')->getCalculatedValue(), "TEXTSPLIT omitted col delim value mode ($context)");
                    self::assertSame('1', $sheet->getCell('M1')->getCalculatedValue(), "IFERROR IMDIV array value mode ($context)");
                }
            }
        }
    }

    public function testDefinedNameRowContextZTestBlankNumericCoercionImPowerZeroAndTextValidation(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $sheet = $spreadsheet->getActiveSheet();
        $sheet->setCellValue('B1', 2);
        // B2 and D1 intentionally blank
        $sheet->setCellValue('C3', 7);
        $spreadsheet->addNamedFormula(new NamedFormula('MyRow', $sheet, '=ROW()'));

        $sheet->setCellValue('F2', '=IF("FALSE",C3,MyRow)');
        $sheet->setCellValue('F4', '=ROUNDUP(3.14,IF(TRUE,D1,1))');
        $sheet->setCellValue('F5', '=ROUNDDOWN(3.14,IF(TRUE,D1,1))');
        $sheet->setCellValue('F6', '=CONVERT(IF(TRUE,D1,1),"C","F")');
        $sheet->setCellValue('F7', '=PMT(IF(TRUE,D1,1),12,1200)');
        $sheet->setCellValue('F8', '=DATEDIF(IF(TRUE,D1,1),10,"D")');
        $sheet->setCellValue('F9', '=IFERROR(IMPOWER(IF(TRUE,D1,1),0),99)');
        $sheet->setCellValue('F10', '=IFERROR(IMPOWER(IF(TRUE,D1,1),-1),99)');
        $sheet->setCellValue('F11', '=IFERROR(ARRAYTOTEXT(7,IF(TRUE,2,0)),99)');
        $sheet->setCellValue('F12', '=IFERROR(TEXTSPLIT("a,b",IF("bad",1,0)),99)');
        $sheet->setCellValue('J1', '=TEXTSPLIT("aXb",IF(TRUE,D1,1),"x")');
        $sheet->setCellValue('K1', '=IFERROR(Z.TEST({2;4},IF({TRUE;FALSE},1,2),{2;0}),99)');
        $sheet->setCellValue('L1', '=IFERROR(Z.TEST(B1:B2,IF({TRUE;FALSE},1,2),B1:B2),99)');

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calculation->setInstanceArrayReturnType($arrayMode);
            foreach ([true, false] as $prune) {
                $calculation->setBranchPruningEnabled($prune);
                $calculation->clearCalculationCache();
                $context = "$arrayMode / prune=" . ($prune ? 'true' : 'false');

                self::assertSame(2, $sheet->getCell('F2')->getCalculatedValue(), "DefinedName MyRow ($context)");
                self::assertSame(4.0, $sheet->getCell('F4')->getCalculatedValue(), "ROUNDUP blank digits ($context)");
                self::assertSame(3.0, $sheet->getCell('F5')->getCalculatedValue(), "ROUNDDOWN blank digits ($context)");
                self::assertSame(32.0, $sheet->getCell('F6')->getCalculatedValue(), "CONVERT blank value ($context)");
                self::assertEqualsWithDelta(-100.0, $sheet->getCell('F7')->getCalculatedValue(), 1E-12, "PMT blank rate ($context)");
                self::assertSame(10, $sheet->getCell('F8')->getCalculatedValue(), "DATEDIF blank start ($context)");
                self::assertSame(99, $sheet->getCell('F9')->getCalculatedValue(), "IMPOWER 0^0 ($context)");
                self::assertSame(99, $sheet->getCell('F10')->getCalculatedValue(), "IMPOWER 0^-1 ($context)");
                self::assertSame(99, $sheet->getCell('F11')->getCalculatedValue(), "ARRAYTOTEXT format=2 ($context)");
                self::assertSame(99, $sheet->getCell('F12')->getCalculatedValue(), "TEXTSPLIT error delimiter ($context)");

                if ($arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY) {
                    self::assertSame([['aXb']], $sheet->getCell('J1')->getCalculatedValue(), "TEXTSPLIT case-sensitive default ($context)");
                    $zZero = $sheet->getCell('K1')->getCalculatedValue();
                    self::assertIsArray($zZero);
                    self::assertIsArray($zZero[1]);
                    self::assertSame(99, $zZero[1][0], "Z.TEST zero sigma ($context)");
                    $zBlank = $sheet->getCell('L1')->getCalculatedValue();
                    self::assertIsArray($zBlank);
                    self::assertIsArray($zBlank[1]);
                    self::assertSame(99, $zBlank[1][0], "Z.TEST blank sigma ($context)");
                } else {
                    self::assertSame('aXb', $sheet->getCell('J1')->getCalculatedValue(), "TEXTSPLIT case-sensitive default value mode ($context)");
                    self::assertIsFloat($sheet->getCell('K1')->getCalculatedValue(), "Z.TEST zero sigma value mode ($context)");
                    self::assertIsFloat($sheet->getCell('L1')->getCalculatedValue(), "Z.TEST blank sigma value mode ($context)");
                }
            }
        }

        // 1904 calendar max date serial bounds for DAYS
        $ss1904 = new Spreadsheet();
        $ss1904->setExcelCalendar(Date::CALENDAR_MAC_1904);
        $s1904 = $ss1904->getActiveSheet();
        $s1904->setCellValue('A1', '=DAYS(2957003,1)');
        $s1904->setCellValue('A2', '=DAYS(2957004,1)');
        self::assertSame(2957002, $s1904->getCell('A1')->getCalculatedValue());
        self::assertSame('#NUM!', $s1904->getCell('A2')->getCalculatedValue());
        $ss1904->disconnectWorksheets();

        // Round 6: financial zero guards, DATEDIF non-D units on blank, Z.TEST #NUM!, ARRAYTOTEXT fractional, TEXTSPLIT literal/precedence, RANDARRAY precedence
        $r6 = new Spreadsheet();
        $r6Sheet = $r6->getActiveSheet();
        // A1 intentionally blank
        $r6Cases = [
            'B1' => ['=IFERROR(PMT(0,IFS(TRUE,A1),1200),99)', 99],
            'B2' => ['=PMT(0,A1,1200)', '#DIV/0!'],
            'B3' => ['=IFERROR(PMT(0.05,A1,1200),99)', 99],
            'B4' => ['=IFERROR(DB(100,10,A1,1),99)', 99],
            'B5' => ['=IFERROR(AMORDEGRC(100,44001,44366,10,1,A1),99)', 99],
            'B6' => ['=IFERROR(AMORLINC(100,44001,44366,10,1,A1),99)', 99],
            'B7' => ['=IFERROR(AMORLINC(A1,44001,44366,10,1,0.15),99)', 99],
            'B8' => ['=TBILLYIELD(44001,44360,A1)', '#NUM!'],
            'B9' => ['=IFERROR(YIELDDISC(44001,44360,A1,100),99)', 99],
            'B10' => ['=DATEDIF(A1,10,"Y")', 0],
            'B11' => ['=DATEDIF(A1,10,"M")', 0],
            'B12' => ['=DATEDIF(A1,10,"YM")', 0],
            'B13' => ['=DATEDIF(A1,DATE(2024,1,1),"Y")', 124],
            'B14' => ['=DATEDIF(A1,45000,"Y")', 123],
            'B15' => ['=DATEDIF(A1,45000,"M")', 1478],
            'B16' => ['=DATEDIF(IFS(TRUE,A1),10,"Y")', 0],
            'B17' => ['=ZTEST({2;4},1,0)', '#NUM!'],
            'B18' => ['=Z.TEST({2;4},1,0)', '#NUM!'],
            'B19' => ['=Z.TEST({2;2},1)', '#DIV/0!'],
            'B20' => ['=ARRAYTOTEXT(7,0.5)', '#VALUE!'],
            'B21' => ['=ARRAYTOTEXT(7,1.5)', '#VALUE!'],
            'B22' => ['=TEXTSPLIT("a,b",NA())', '#N/A'],
            'B23' => ['=TEXTSPLIT(1/0,",",,NA())', '#DIV/0!'],
            'B24' => ['=TEXTSPLIT("a,b",1/0,,NA())', '#DIV/0!'],
            'B25' => ['=RANDARRAY(1/0,1,1,2,NA())', '#DIV/0!'],
        ];
        foreach ($r6Cases as $coord => [$formula]) {
            $r6Sheet->setCellValue($coord, $formula);
        }
        $r6Sheet->setCellValue('E1', '=TEXTSPLIT("a#N/Ab","#N/A")');

        $r6Calc = Calculation::getInstance($r6);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $r6Calc->setInstanceArrayReturnType($arrayMode);
            foreach ([true, false] as $prune) {
                $r6Calc->setBranchPruningEnabled($prune);
                $r6Calc->clearCalculationCache();
                $context = "$arrayMode / prune=" . ($prune ? 'true' : 'false');
                foreach ($r6Cases as $coord => [$formula, $expected]) {
                    self::assertSame($expected, $r6Sheet->getCell($coord)->getCalculatedValue(), "$formula ($context)");
                }
                self::assertSame(
                    $arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY ? [['a', 'b']] : 'a',
                    $r6Sheet->getCell('E1')->getCalculatedValue(),
                    "TEXTSPLIT literal #N/A delimiter ($context)"
                );
            }
        }
        $r6->disconnectWorksheets();
    }

    public function testRoundSevenFinancialTextSplitBlankMathAndZTestRegressions(): void
    {
        $spreadsheet = new Spreadsheet();
        $sheet = $spreadsheet->getActiveSheet();
        // A1 intentionally blank
        $sheet->setCellValue('A2', '=NA()');
        $sheet->setCellValue('A3', '=1/0');
        $sheet->setCellValue('A4', ',');
        $sheet->setCellValue('C1', true);

        $scalarCases = [
            // Financial zero-division guards
            'B1' => ['=IFERROR(YIELDMAT(45321,45322,45000,IFS(TRUE,A1),95),99)', 99],
            'B2' => ['=IFERROR(TBILLYIELD(IFS(TRUE,A1),IFS(TRUE,A1),95),99)', 99],
            'B3' => ['=IFERROR(YIELDDISC(45321,45322,95,100),99)', 99],
            'B4' => ['=TBILLEQ(45000,45000,0.05)', '#NUM!'],
            'B5' => ['=TBILLPRICE(45000,45000,0.05)', '#NUM!'],
            'B6' => ['=TBILLYIELD(45000,45000,95)', '#NUM!'],
            // ISREF on all 7 quoted Excel error literals
            'B7' => ['=ISREF("#N/A")', false],
            'B8' => ['=ISREF("#DIV/0!")', false],
            'B9' => ['=ISREF("#VALUE!")', false],
            'B10' => ['=ISREF("#REF!")', false],
            'B11' => ['=ISREF("#NAME?")', false],
            'B12' => ['=ISREF("#NUM!")', false],
            'B13' => ['=ISREF("#NULL!")', false],
            'B14' => ['=IF(ISREF("#N/A"),1,2)', 2],
            // TEXTSPLIT error provenance & precedence across cell refs, ranges, and arrays
            'B15' => ['=TEXTSPLIT("a,b",A3)', '#DIV/0!'],
            'B16' => ['=TEXTSPLIT("a,b",A2)', '#N/A'],
            'B17' => ['=TEXTSPLIT("a,b",,A3)', '#DIV/0!'],
            'B18' => ['=TEXTSPLIT("a,b",IF(TRUE,A3,","))', '#DIV/0!'],
            'B19' => ['=TEXTSPLIT(A3,NA())', '#DIV/0!'],
            'B20' => ['=TEXTSPLIT("a,b",A3,,NA())', '#DIV/0!'],
            'B21' => ['=TEXTSPLIT("a,b",",",A3,NA())', '#DIV/0!'],
            'B22' => ['=TEXTSPLIT("a,b",IF(TRUE,A3,","),,NA())', '#DIV/0!'],
            'B23' => ['=TEXTSPLIT(A3:A3,NA())', '#DIV/0!'],
            'B24' => ['=TEXTSPLIT("a,b",A2:A2)', '#N/A'],
            'B25' => ['=TEXTSPLIT("a,b",A3:A4)', '#DIV/0!'],
            'B26' => ['=TEXTSPLIT("a,b",A3:A3,,NA())', '#DIV/0!'],
            'B27' => ['=TEXTSPLIT("a,b",{#N/A,","})', '#N/A'],
            'B28' => ['=TEXTSPLIT("a,b",{NA(),","})', '#N/A'],
            'B29' => ['=TEXTSPLIT("a,b",,{";",1/0})', '#DIV/0!'],
            'B30' => ['=TEXTSPLIT("a,b",IF({TRUE,FALSE},"#N/A",A3))', '#DIV/0!'],
            // Blank IF in FLOOR/CEILING/RANDARRAY
            'B31' => ['=FLOOR.PRECISE(5,IF(TRUE,A1,2))', 0.0],
            'B32' => ['=CEILING.PRECISE(5,IF(TRUE,A1,2))', 0.0],
            'B33' => ['=FLOOR.MATH(5,IF(TRUE,A1,2))', 0.0],
            'B34' => ['=CEILING.MATH(5,IF(TRUE,A1,2))', 0.0],
            'B35' => ['=FLOOR.MATH(5)', 5.0],
            'B36' => ['=CEILING.MATH(5)', 5.0],
            'B37' => ['=FLOOR.MATH(-5,2,IF(TRUE,A1,1))', -6.0],
            'B38' => ['=CEILING.MATH(-5,2,IF(TRUE,A1,1))', -4.0],
            'B39' => ['=COUNT(RANDARRAY(1,1,IF(TRUE,A1,2),1,TRUE))', 1],
            // Explicit blank IF Z.TEST sigma vs omitted & strict ARRAYTOTEXT quote escaping
            'B40' => ['=IFERROR(Z.TEST({2;4},1,IF(TRUE,A1,2)),99)', 99],
            'B41' => ['=IFERROR(Z.TEST({2;4},1,IFS(TRUE,A1)),99)', 99],
            'B42' => ['=ARRAYTOTEXT("a""b",1)', '{"a""b"}'],
        ];
        foreach ($scalarCases as $coord => [$formula]) {
            $sheet->setCellValue($coord, $formula);
        }

        // Quoted error delimiters preserved through IF, IFS, CHOOSE, IFERROR, MKMATRIX, and &
        $splitCells = [
            'F1' => '=TEXTSPLIT("a#N/Ab",IF(TRUE,"#N/A",","))',
            'F5' => '=TEXTSPLIT("a#N/Ab",IF(C1,"#N/A",","))',
            'F9' => '=TEXTSPLIT("a#N/Ab",IFS(TRUE,"#N/A"))',
            'F13' => '=TEXTSPLIT("a#N/Ab",CHOOSE(1,"#N/A",","))',
            'F17' => '=TEXTSPLIT("a#N/Ab",IFERROR(1/0,"#N/A"))',
            'F21' => '=TEXTSPLIT("a#N/Ab",{"#N/A",","})',
            'F25' => '=TEXTSPLIT("a#N/Ab","#"&"N/A")',
        ];
        foreach ($splitCells as $coord => $formula) {
            $sheet->setCellValue($coord, $formula);
        }
        $sheet->setCellValue('J1', '=IFERROR(Z.TEST({2;4},1,{2;0}),99)');
        $sheet->setCellValue('J5', '=Z.TEST({2;4},1)');

        $calc = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calc->setInstanceArrayReturnType($arrayMode);
            foreach ([true, false] as $prune) {
                $calc->setBranchPruningEnabled($prune);
                $calc->clearCalculationCache();
                $context = "$arrayMode / prune=" . ($prune ? 'true' : 'false');
                foreach ($scalarCases as $coord => [$formula, $expected]) {
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($context)");
                }
                $expectedSplit = $arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY ? [['a', 'b']] : 'a';
                foreach ($splitCells as $coord => $formula) {
                    self::assertSame($expectedSplit, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($context)");
                }
                self::assertEqualsWithDelta(0.02275013194817932, $sheet->getCell('J5')->getCalculatedValue(), 1E-12, "Z.TEST omitted sigma ($context)");
                $zArray = $sheet->getCell('J1')->getCalculatedValue();
                if ($arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY) {
                    self::assertIsArray($zArray);
                    self::assertIsArray($zArray[0] ?? null);
                    self::assertIsArray($zArray[1] ?? null);
                    self::assertEqualsWithDelta(0.07864960352514261, $zArray[0][0], 1E-12, "Z.TEST array sigma row 0 ($context)");
                    self::assertSame(99, $zArray[1][0], "Z.TEST array sigma row 1 ($context)");
                } else {
                    self::assertEqualsWithDelta(0.07864960352514261, $zArray, 1E-12, "Z.TEST array sigma value mode ($context)");
                }
            }
        }
        $spreadsheet->disconnectWorksheets();
    }

    public function testRoundEightDivisionGuardsTextProvenanceQuotedIfAndArrayToTextRegressions(): void
    {
        $spreadsheet = new Spreadsheet();
        $sheet = $spreadsheet->getActiveSheet();
        // A1 intentionally blank
        $sheet->setCellValue('A3', '=1/0');
        $sheet->setCellValueExplicit('A6', '#N/A', DataType::TYPE_STRING);
        $sheet->setCellValue('A7', '="#N/A"');
        $sheet->setCellValueExplicit('A9', 'a"b', DataType::TYPE_STRING);

        $scalarCases = [
            // Division-by-zero guards on IFS(TRUE,) and blank IF/IFS
            'B1' => ['=IFERROR(PV(-1,1,IFS(TRUE,)),99)', 99],
            'B2' => ['=IFERROR(PV(-1,1,IFS(TRUE,A1)),99)', 99],
            'B3' => ['=IFERROR(NPER(0.1,-10,100,IFS(TRUE,)),99)', 99],
            'B4' => ['=IFERROR(NPER(0.1,-10,100,IFS(TRUE,A1)),99)', 99],
            'B5' => ['=IFERROR(DISC(45321,45322,95,100,IFS(TRUE,)),99)', 99],
            'B6' => ['=IFERROR(DISC(45321,45322,95,100,IFS(TRUE,A1)),99)', 99],
            'B7' => ['=IFERROR(INTRATE(45321,45322,95,100,IFS(TRUE,)),99)', 99],
            'B8' => ['=IFERROR(INTRATE(45321,45322,95,100,IFS(TRUE,A1)),99)', 99],
            'B9' => ['=IFERROR(RECEIVED(45000,45366,100,1,IFS(TRUE,)),99)', 99],
            'B10' => ['=IFERROR(RECEIVED(45000,45366,100,1,IFS(TRUE,A1)),99)', 99],
            'B11' => ['=IFERROR(NORM.DIST(0,0,IFS(TRUE,),TRUE),99)', 99],
            'B12' => ['=IFERROR(NORM.DIST(0,0,IF(A1,1,0),TRUE),99)', 99],
            'B13' => ['=IFERROR(T.INV(IFS(TRUE,),1),99)', 99],
            'B14' => ['=IFERROR(PERCENTRANK.INC({1},1,IFS(TRUE,)),99)', 99],
            // Explicit blank numeric args in NORM.S.DIST, COMBIN, REPT, RANDARRAY
            'B15' => ['=NORM.S.DIST(IF(TRUE,A1,1),TRUE)', 0.5],
            'B16' => ['=COMBIN(5,IF(TRUE,A1,2))', 1.0],
            'B17' => ['=REPT("abc",IF(TRUE,A1,2))', ''],
            'B18' => ['=COUNT(RANDARRAY(1,1,0.5,IF(TRUE,A1,2)))', 0],
            'B19' => ['=COUNT(RANDARRAY(1,1,0.5,))', 1],
            // ARRAYTOTEXT strict quote escaping & quoted error preservation
            'B20' => ['=ARRAYTOTEXT(A9,1)', '{"a""b"}'],
            'B21' => ['=ARRAYTOTEXT(IF(TRUE,A9,1),1)', '{"a""b"}'],
            'B22' => ['=ARRAYTOTEXT(A9:A9,1)', '{"a""b"}'],
            'B23' => ['=ARRAYTOTEXT("#N/A",1)', '{"#N/A"}'],
            'B24' => ['=ARRAYTOTEXT(NA(),1)', '{#N/A}'],
            'B25' => ['=ARRAYTOTEXT({"#N/A",NA()},1)', '{"#N/A",#N/A}'],
            'B26' => ['=ARRAYTOTEXT(A6,1)', '{"#N/A"}'],
            // Quoted error strings in IF/IFS conditions return #VALUE!, real NA() returns #N/A
            'B27' => ['=IF("#N/A",1,2)', '#VALUE!'],
            'B28' => ['=IF("#N/A",1/0,2)', '#VALUE!'],
            'B29' => ['=IFS("#N/A",1,TRUE,2)', '#VALUE!'],
            'B30' => ['=IF(NA(),1,2)', '#N/A'],
            'B31' => ['=IFS(NA(),1,TRUE,2)', '#N/A'],
            'B32' => ['=IF(A6,1,2)', '#VALUE!'],
            // TEXTSPLIT error precedence and nested array/CHOOSE/IFERROR/IFNA/out-of-bounds error propagation
            'B33' => ['=TEXTSPLIT("a#N/Ab",IF({TRUE,FALSE},"#N/A",1/0)&"")', '#DIV/0!'],
            'B34' => ['=TEXTSPLIT("a#N/Ab",CHOOSE(1,{"#N/A",A3},","))', '#DIV/0!'],
            'B35' => ['=TEXTSPLIT("a#N/Ab",IFERROR({1/0,1/0},{"#N/A",A3}))', '#DIV/0!'],
            'B36' => ['=TEXTSPLIT("a#N/Ab",IFERROR({1/0,1/0},{";",A3}))', '#DIV/0!'],
            'B37' => ['=TEXTSPLIT("a#N/Ab",IFNA({NA(),NA()},{"#N/A",A3}))', '#DIV/0!'],
            'B38' => ['=TEXTSPLIT("a#N/Ab",CHOOSE({1,2},{"#N/A",A3},"x"))', '#DIV/0!'],
            'B39' => ['=TEXTSPLIT("a#N/Ab",CHOOSE({1,2},{";",A3},"x"))', '#DIV/0!'],
            'B40' => ['=TEXTSPLIT("a#N/Ab",IF({TRUE,FALSE},{",",",",","},","))', '#N/A'],
            'B41' => ['=TEXTSPLIT("a#N/Ab",IF({TRUE,FALSE},{2,3,4},"#N/A"))', '#N/A'],
            'B42' => ['=TEXTSPLIT("a#N/Ab",IF({TRUE;FALSE},{",";",";","},","))', '#N/A'],
            'B43' => ['=TEXTSPLIT("a#N/Ab",IFS({FALSE,FALSE},";",{TRUE,FALSE},{",",",",","},TRUE,"#N/A"))', '#N/A'],
        ];
        foreach ($scalarCases as $coord => [$formula]) {
            $sheet->setCellValue($coord, $formula);
        }

        $splitCells = [
            'F1' => '=TEXTSPLIT("a#N/Ab",A6)',
            'F5' => '=TEXTSPLIT("a#N/Ab",IF(TRUE,A6,","))',
            'F9' => '=TEXTSPLIT("a#N/Ab",A7)',
            'F13' => '=TEXTSPLIT("a#N/Ab",IF(TRUE,A7,","))',
            'F17' => '=TEXTSPLIT("a#N/Ab",CONCAT("#","N/A"))',
            'F21' => '=TEXTSPLIT("a#N/Ab","#N/A"&"")',
            'F25' => '=TEXTSPLIT("a#N/Ab",CHOOSE(1,{"#N/A",","},","))',
            'F29' => '=TEXTSPLIT("a#N/Ab",IFERROR({2,1/0},{2,"#N/A"}))',
            'F33' => '=TEXTSPLIT("a#N/Ab",IFNA({2,NA()},{2,"#N/A"}))',
            'F37' => '=TEXTSPLIT("a#N/Ab",CHOOSE({1,2},{2,"#N/A"},"x"))',
        ];
        foreach ($splitCells as $coord => $formula) {
            $sheet->setCellValue($coord, $formula);
        }

        $calc = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calc->setInstanceArrayReturnType($arrayMode);
            foreach ([true, false] as $prune) {
                $calc->setBranchPruningEnabled($prune);
                $calc->clearCalculationCache();
                $context = "$arrayMode / prune=" . ($prune ? 'true' : 'false');
                foreach ($scalarCases as $coord => [$formula, $expected]) {
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($context)");
                }
                $expectedSplit = $arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY ? [['a', 'b']] : 'a';
                foreach ($splitCells as $coord => $formula) {
                    self::assertSame($expectedSplit, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($context)");
                }
            }
        }
        $spreadsheet->disconnectWorksheets();
    }

    public function testRoundNineExplicitBlanksDivZeroOpenIntervalAndQuotedProvenance(): void
    {
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            foreach ([true, false] as $prune) {
                $context = "$arrayMode / prune=" . ($prune ? 'true' : 'false');
                $spreadsheet = new Spreadsheet();
                $calc = Calculation::getInstance($spreadsheet);
                $calc->setInstanceArrayReturnType($arrayMode);
                $calc->setBranchPruningEnabled($prune);

                $sheet = $spreadsheet->getActiveSheet();
                $sheet->setTitle('Worksheet');
                // A1 intentionally blank
                $sheet->setCellValueExplicit('A6', '#N/A', DataType::TYPE_STRING);
                $sheet->setCellValue('A7', '="#N/A"');
                $sheet->setCellValueExplicit('A9', 'a""b', DataType::TYPE_STRING);
                $sheet->setCellValue('C1', '=IF({TRUE,FALSE},"#N/A","x")');
                $sheet->setCellValue('E10', '=IF({TRUE,FALSE},"#N/A",1)');
                $sheet->setCellValue('F1', 'Flag');
                $sheet->setCellValueExplicit('F2', '#N/A', DataType::TYPE_STRING);
                $sheet->addTable(new Table('F1:F2', 'Tbl'));
                $spreadsheet->addNamedRange(new NamedRange('FlagSingle', $sheet, '$A$7'));
                $spreadsheet->addNamedRange(new NamedRange('NR_RANGE', $sheet, '$A$6:$A$7'));

                $isArr = ($arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY);
                $splitAB = $isArr ? [['a', 'b']] : 'a';
                $splitNA = $isArr ? [['#N', 'A']] : '#N';

                $cases = [
                    // Explicit blank significance / parValue parity across array modes
                    'Z1' => ['=IFERROR(PERCENTRANK.INC({1},1,IFS(TRUE,A1)),99)', 99],
                    'Z2' => ['=IFERROR(PERCENTRANK.INC({1,2,3},2,IFS(TRUE,A1)),99)', 99],
                    'Z3' => ['=IFERROR(PERCENTRANK.INC({1,2,3},2,IF(TRUE,A1,3)),99)', 99],
                    'Z4' => ['=PERCENTRANK.INC({1,2,3},2,)', 0.5],
                    'Z5' => ['=PERCENTRANK.INC({1,2,3},2)', 0.5],
                    'Z6' => ['=ACCRINT(DATE(2020,1,1),DATE(2020,7,1),DATE(2020,4,1),0.1,IFS(TRUE,A1),2)', 0.0],
                    'Z7' => ['=ACCRINTM(DATE(2020,1,1),DATE(2020,7,1),0.1,IFS(TRUE,A1))', 0.0],
                    // Additional DivisionByZeroError guards & open-interval inverse normal
                    'Z8' => ['=IFERROR(NPV(-1,IFS(TRUE,)),99)', 99],
                    'Z9' => ['=IFERROR(NPER(1E-16,-100,100,IFS(TRUE,)),99)', 99],
                    'Z10' => ['=IFERROR(NORM.S.INV(IFS(TRUE,A1)),99)', 99],
                    'Z11' => ['=IFERROR(NORM.INV(IFS(TRUE,A1),0,1),99)', 99],
                    'Z12' => ['=IFERROR(LOGNORM.INV(IFS(TRUE,A1),0,1),99)', 99],
                    'Z13' => ['=IFERROR(NORM.S.INV(IFS(TRUE,)),99)', 99],
                    'Z14' => ['=IFERROR(NORM.INV(IFS(TRUE,),0,1),99)', 99],
                    'Z15' => ['=IFERROR(LOGNORM.INV(IFS(TRUE,),0,1),99)', 99],
                    // Quoted-error provenance via text functions, NamedRange, array CONCATENATE/TEXTJOIN
                    'Z16' => ['=TEXTSPLIT("a#N/Ab",LEFT("#N/Ab",4))', $splitAB],
                    'Z17' => ['=TEXTSPLIT("a#N/Ab",UPPER("#n/a"))', $splitAB],
                    'Z18' => ['=TEXTSPLIT("a#N/Ab",FlagSingle)', $splitAB],
                    'Z19' => ['=TEXTSPLIT("a#N/Ab",NR_RANGE)', $splitAB],
                    'Z20' => ['=IF(LEFT("#N/Ab",4),1,2)', '#VALUE!'],
                    'Z21' => ['=IF(UPPER("#n/a"),1,2)', '#VALUE!'],
                    'Z22' => ['=IF(FlagSingle,1,2)', '#VALUE!'],
                    'Z23' => ['=ARRAYTOTEXT(FlagSingle,1)', '{"#N/A"}'],
                    'Z24' => ['=ARRAYTOTEXT(LEFT("#N/Ab",4),1)', '{"#N/A"}'],
                    'Z25' => ['=IF(NR_RANGE,1,2)', $isArr ? [['#VALUE!'], ['#VALUE!']] : '#VALUE!'],
                    'Z26' => ['=TEXTSPLIT("a#N/Ab",CONCATENATE({"#","#"},{"N/A","x"}))', $splitAB],
                    'Z27' => ['=ARRAYTOTEXT(CONCATENATE({"#","#"},{"N/A","x"}),1)', '{"#N/A","#x"}'],
                    'Z28' => ['=TEXTSPLIT("a#N/Ab",TEXTJOIN({"",""},TRUE,"#","N/A"))', $splitAB],
                    // TEXTSPLIT text/options and ARRAYTOTEXT format with quoted error text
                    'Z29' => ['=TEXTSPLIT("#N/A","/")', $splitNA],
                    'Z30' => ['=TEXTSPLIT(A6,"/")', $splitNA],
                    'Z31' => ['=TEXTSPLIT("a,b",",",,"#N/A")', '#VALUE!'],
                    'Z32' => ['=TEXTSPLIT("a,b",",",,,"#N/A")', '#VALUE!'],
                    'Z33' => ['=ARRAYTOTEXT({1,2},"#N/A")', '#VALUE!'],
                    'Z34' => ['=ARRAYTOTEXT(A6,"#N/A")', '#VALUE!'],
                    // 2D MKMATRIX & 1D row broadcast quoted masks
                    'Z35' => ['=TEXTSPLIT("a#N/Ab",IF({FALSE;TRUE},CHOOSE(1,{"#N/A",","},","),";"))', $splitAB],
                    'Z36' => ['=TEXTSPLIT("a#N/Ab",{"x";"#N/A"}&"")', $splitAB],
                    'Z37' => ['=TEXTSPLIT("a#N/Ab",IF({TRUE;TRUE},{"x";"#N/A"},"z"))', $splitAB],
                    'Z38' => ['=TEXTSPLIT("a#N/Ab",IF({TRUE,FALSE},{"x";"#N/A"},","))', $splitAB],
                    'Z39' => ['=TEXTSPLIT("a#N/Ab",IFS({TRUE,FALSE},{"x";"#N/A"},TRUE,","))', $splitAB],
                    'Z40' => ['=TEXTSPLIT("a#N/Ab",CHOOSE(1,{"#N/A",","})&{"";""})', $splitAB],
                    'Z41' => ['=TEXTSPLIT("a#N/Ab",IF({TRUE;TRUE},CHOOSE(1,{"#N/A",","}),"z"))', $splitAB],
                    'Z42' => ['={"x";"#N/A"}&"y"', $isArr ? [['xy'], ['#N/Ay']] : 'xy'],
                    'Z43' => ['={"x","y";"z","#N/A"}&"!"', $isArr ? [['x!', 'y!'], ['z!', '#N/A!']] : 'x!'],
                    'Z44' => ['=CHOOSE(1,{"#N/A",","})&{"x";"y"}', $isArr ? [['#N/Ax'], ['#N/Ay']] : '#N/Ax'],
                    'Z45' => ['=ARRAYTOTEXT({"x";"#N/A"}&"",1)', '{"x";"#N/A"}'],
                    'Z46' => ['=ARRAYTOTEXT(IF({TRUE,FALSE},{"x";"#N/A"},","),1)', '{"x",",";"#N/A",","}'],
                    'Z47' => ['=ARRAYTOTEXT(IF({TRUE;TRUE},CHOOSE(1,{"#N/A",","}),"z"),1)', '{"#N/A",",";"#N/A",","}'],
                    // 1-element array condition & nested IFERROR/CHOOSE masks in IF/IFS
                    'Z48' => ['=TEXTSPLIT("a#N/Ab",IF({TRUE},IFERROR({2,1/0},{2,"#N/A"}),"x"))', $splitAB],
                    'Z49' => ['=TEXTSPLIT("a#N/Ab",IFS({TRUE},IFERROR({2,1/0},{2,"#N/A"})))', $splitAB],
                    'Z50' => ['=TEXTSPLIT("a#N/Ab",IF({TRUE;TRUE},IFERROR({2,1/0},{2,"#N/A"}),"x"))', $splitAB],
                    'Z51' => ['=TEXTSPLIT("a#N/Ab",IF({TRUE},CHOOSE({1,2},{2,"#N/A"},"x"),"z"))', $splitAB],
                    // Array-returning formula cell scalarization & range mask
                    'Z52' => ['=TEXTSPLIT("a#N/Ab",C1)', $splitAB],
                    'Z53' => ['=IF(C1,1,2)', '#VALUE!'],
                    'Z54' => ['=ARRAYTOTEXT(C1,1)', '{"#N/A"}'],
                    'Z55' => ['=TEXTSPLIT("a#N/Ab",C1:C1)', $splitAB],
                    'Z56' => ['=IF(C1:C1,1,2)', '#VALUE!'],
                    'Z57' => ['=ARRAYTOTEXT(C1:C1,1)', '{"#N/A"}'],
                    'Z58' => ['=IF(E10,1,2)', '#VALUE!'],
                    // Consecutive literal quotes preserved in scalar concatenation
                    'Z59' => ['=LEN(IF(TRUE,A9,1)&"")', 4],
                    'Z60' => ['=LEN(A9&"")', 4],
                ];
                $rowOffset = 1;
                foreach ($cases as [$formula, $expected]) {
                    $coord = 'Z' . $rowOffset;
                    $sheet->setCellValue($coord, $formula);
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($context)");
                    $rowOffset += 4;
                }

                // NORM.DIST tiny stdDev underflow does not throw DivisionByZeroError
                $sheet->setCellValue('Y1', '=IFERROR(NORM.DIST(IFS(TRUE,),0,1E-170,FALSE),99)');
                self::assertEqualsWithDelta(1.0 / (sqrt(2 * M_PI) * 1E-170), $sheet->getCell('Y1')->getCalculatedValue(), 1E+158, "NORM.DIST tiny stdDev ($context)");

                // StructuredReference quoted-error provenance (evaluated on row 2)
                $sheet->setCellValue('G2', '=TEXTSPLIT("a#N/Ab",Tbl[@Flag])');
                $sheet->setCellValue('K2', '=IF(Tbl[@Flag],1,2)');
                $sheet->setCellValue('M2', '=ARRAYTOTEXT(Tbl[@Flag],1)');
                self::assertSame($splitAB, $sheet->getCell('G2')->getCalculatedValue(), "TEXTSPLIT Tbl[@Flag] ($context)");
                self::assertSame('#VALUE!', $sheet->getCell('K2')->getCalculatedValue(), "IF Tbl[@Flag] ($context)");
                self::assertSame('{"#N/A"}', $sheet->getCell('M2')->getCalculatedValue(), "ARRAYTOTEXT Tbl[@Flag] ($context)");

                // Worksheet cache clear removes both value cache and quotedMaskCache consistently
                $sheet->setCellValue('J1', '=IF(A7,1,2)');
                $sheet->getCell('A7')->getCalculatedValue();
                $calc->clearCalculationCacheForWorksheet($sheet->getTitle());
                self::assertSame('#VALUE!', $sheet->getCell('J1')->getCalculatedValue(), "clearCalculationCacheForWorksheet ($context)");

                $spreadsheet->disconnectWorksheets();
            }
        }
    }

    public function testRoundTenEmptyArrayUnderflowSpillAndProvenance(): void
    {
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            foreach ([true, false] as $prune) {
                $spreadsheet = new Spreadsheet();
                $calc = $spreadsheet->getCalculationEngine();
                $calc->setInstanceArrayReturnType($arrayMode);
                $calc->setBranchPruningEnabled($prune);
                $isArr = $arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY;
                $context = "$arrayMode / prune=" . ($prune ? 'true' : 'false');

                $sheet = $spreadsheet->getActiveSheet();
                $sheet->setTitle('Sheet1');
                // A1 blank
                $sheet->setCellValue('C1', '=IF({TRUE,FALSE},"#N/A","x")');
                $sheet->setCellValue('D1', 'blocker');
                $sheet->setCellValue('C5', '=IF({TRUE,FALSE},"#N/A","x")');

                $sheet->setCellValue('E1', 'Flag');
                $sheet->setCellValue('F1', 'Block');
                $sheet->setCellValue('E2', '=IF({TRUE,FALSE},"#N/A","x")');
                $sheet->setCellValue('F2', '=1');
                $sheet->addTable(new Table('E1:F2', 'Tbl'));

                $data = $spreadsheet->createSheet();
                $data->setTitle('Data');
                $data->setCellValue('A1', '=NA()');
                $data->setCellValueExplicit('B1', '#N/A', DataType::TYPE_STRING);
                $spreadsheet->addNamedRange(new NamedRange('WordCell', $data, 'Data!$B$1'));

                // Empty-array recursion & underflow DivisionByZeroError guards
                $sheet->setCellValue('M1', '=IFERROR(TEXTSPLIT(IF(A1,"x",""),",",,TRUE),99)');
                $sheet->setCellValue('M2', '=IFERROR(LOGNORM.DIST(1,IFS(TRUE,),1E-170,FALSE),99)');
                $sheet->setCellValue('M3', '=IFERROR(WEIBULL.DIST(0.1,500,0.1,IFS(TRUE,)),99)');
                $sheet->setCellValue('M4', '=IFERROR(RATE(1,-10,5,IFS(TRUE,),0,1E-170),99)');
                $sheet->setCellValue('M5', '=IFERROR(AMORLINC(1E-200,1,2,IFS(TRUE,),1,1E-140),99)');
                self::assertSame(99, $sheet->getCell('M1')->getCalculatedValue(), "empty array recursion ($context)");
                self::assertEqualsWithDelta(1.0 / (sqrt(2 * M_PI) * 1E-170), $sheet->getCell('M2')->getCalculatedValue(), 1E+158, "LOGNORM.DIST ($context)");
                self::assertEqualsWithDelta(5000.0 * exp(-1.0), $sheet->getCell('M3')->getCalculatedValue(), 1E-6, "WEIBULL.DIST ($context)");
                self::assertSame(99, $sheet->getCell('M4')->getCalculatedValue(), "RATE ($context)");
                self::assertSame(99, $sheet->getCell('M5')->getCalculatedValue(), "AMORLINC ($context)");

                // Cross-sheet named range does not clobber Data!A1 provenance cache
                $sheet->setCellValue('M6', '=IF(Data!A1,1,2)');
                $sheet->setCellValue('M7', '=WordCell');
                $sheet->setCellValue('M8', '=IF(Data!A1,1,2)');
                $sheet->setCellValue('M9', '=ARRAYTOTEXT(Data!A1,1)');
                self::assertSame('#N/A', $sheet->getCell('M6')->getCalculatedValue(), "Data!A1 first ($context)");
                self::assertSame('#N/A', $sheet->getCell('M7')->getCalculatedValue(), "WordCell ($context)");
                self::assertSame('#N/A', $sheet->getCell('M8')->getCalculatedValue(), "Data!A1 second ($context)");
                self::assertSame('{#N/A}', $sheet->getCell('M9')->getCalculatedValue(), "Data!A1 ARRAYTOTEXT ($context)");

                // Text-function provenance, TEXTSPLIT ragged padding, 1-element CHOOSE/IFERROR/IFNA, and arg precedence
                $cases = [
                    ['=IF(TEXTBEFORE("x#N/Ay","z"),1,2)', '#N/A'],
                    ['=IF(TEXTAFTER("x#N/Ay","z"),1,2)', '#N/A'],
                    ['=TEXTSPLIT("a#N/Ab",TEXTSPLIT("#N/A,x",","))', $isArr ? [['a', 'b']] : 'a'],
                    ['=ARRAYTOTEXT(LEFT({"TRUE","FALSE"},{5,5,5}),1)', '{"TRUE","FALSE",#N/A}'],
                    ['=ARRAYTOTEXT(LEFT({"#N/Ab","cd","ef"},{4,1}),1)', '{"#N/A","c",#N/A}'],
                    ['=IF(LEFT({"#N/Ab","cd","ef"},{4,1}),1,2)', $isArr ? [['#VALUE!', '#VALUE!', '#N/A']] : '#VALUE!'],
                    ['=TEXTSPLIT("a#N/Ab",LEFT({"#N/Ab","cd","ef"},{4,1}))', '#N/A'],
                    ['=ARRAYTOTEXT(SUBSTITUTE("abc","a","x",TRUE),1)', '{#VALUE!}'],
                    ['=ARRAYTOTEXT(DOLLAR(1,128),1)', '{#VALUE!}'],
                    ['=ARRAYTOTEXT(FIXED(1,-101),1)', '{#VALUE!}'],
                    ['=IF(ARRAYTOTEXT(1/0,0),1,2)', '#VALUE!'],
                    ['=TEXTSPLIT(ARRAYTOTEXT(1/0,0),"/")', $isArr ? [['#DIV', '0!']] : '#DIV'],
                    ['=ARRAYTOTEXT(ARRAYTOTEXT(1/0,0),1)', '{"#DIV/0!"}'],
                    ['=IF(VALUETOTEXT(NA(),0),1,2)', '#VALUE!'],
                    ['=TEXTSPLIT(VALUETOTEXT(NA(),0),"/")', $isArr ? [['#N', 'A']] : '#N'],
                    ['=IF(TEXTSPLIT("#N/A,x",","),1,2)', $isArr ? [['#VALUE!', '#VALUE!']] : '#VALUE!'],
                    ['=ARRAYTOTEXT(TEXTSPLIT("#N/A,x",","),1)', '{"#N/A","x"}'],
                    ['=ARRAYTOTEXT(TEXTSPLIT("#N/A,b;c",",",";"),1)', '{"#N/A","b";"c",#N/A}'],
                    ['=TEXTSPLIT(TEXTSPLIT("#N/A,x",","),"/")', $isArr ? [['#N', 'A']] : '#N'],
                    ['=TEXTSPLIT("a#N/Ab",CHOOSE({1},{"#N/A",","},"y"))', $isArr ? [['a', 'b']] : 'a'],
                    ['=ARRAYTOTEXT(CHOOSE({1},{"#N/A",","},"y"),1)', '{"#N/A",","}'],
                    ['=IF(CHOOSE({1},{"#N/A","x"},"y"),1,2)', $isArr ? [['#VALUE!', '#VALUE!']] : '#VALUE!'],
                    ['=TEXTSPLIT("a#N/Ab",IFERROR({1/0},{"#N/A",","}))', $isArr ? [['a', 'b']] : 'a'],
                    ['=IF(IFERROR({1/0},{"#N/A",2}),1,2)', $isArr ? [['#VALUE!', 1]] : '#VALUE!'],
                    ['=TEXTSPLIT("a#N/Ab",IFNA({NA()},{"#N/A",","}))', $isArr ? [['a', 'b']] : 'a'],
                    ['=TEXTSPLIT("a,b",",",,1/0,"#N/A")', '#DIV/0!'],
                    ['=TEXTSPLIT("a,b",",",,NA(),"#N/A")', '#N/A'],
                    ['=TEXTSPLIT("a,b",",",,"abc")', '#VALUE!'],
                ];
                $r = 1;
                foreach ($cases as [$formula, $expected]) {
                    $coord = 'Z' . $r;
                    $sheet->setCellValue($coord, $formula);
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($context)");
                    $r += 4;
                }

                if ($isArr) {
                    // Genuine #SPILL! errors never inherit stale quotedMaskCache
                    $sheet->setCellValue('M20', '=IF(C1,1,2)');
                    $sheet->setCellValue('M24', '=IF(C1:C1,1,2)');
                    $sheet->setCellValue('M28', '=ARRAYTOTEXT(C1,1)');
                    $sheet->setCellValue('M32', '=ARRAYTOTEXT(C1:C1,1)');
                    $sheet->setCellValue('M36', '=TEXTSPLIT("a#SPILL!b",C1)');
                    $sheet->setCellValue('G2', '=IF(Tbl[@Flag],1,2)');
                    $sheet->setCellValue('H2', '=ARRAYTOTEXT(Tbl[@Flag],1)');
                    self::assertSame('#SPILL!', $sheet->getCell('M20')->getCalculatedValue(), "SPILL IF C1 ($context)");
                    self::assertSame('#SPILL!', $sheet->getCell('M24')->getCalculatedValue(), "SPILL IF C1:C1 ($context)");
                    self::assertSame('{#SPILL!}', $sheet->getCell('M28')->getCalculatedValue(), "SPILL ARRAYTOTEXT C1 ($context)");
                    self::assertSame('{#SPILL!}', $sheet->getCell('M32')->getCalculatedValue(), "SPILL ARRAYTOTEXT C1:C1 ($context)");
                    self::assertSame('#SPILL!', $sheet->getCell('M36')->getCalculatedValue(), "SPILL TEXTSPLIT C1 ($context)");
                    self::assertSame('#SPILL!', $sheet->getCell('G2')->getCalculatedValue(), "SPILL Tbl[@Flag] IF ($context)");
                    self::assertSame('{#SPILL!}', $sheet->getCell('H2')->getCalculatedValue(), "SPILL Tbl[@Flag] ARRAYTOTEXT ($context)");

                    // ANCHORARRAY C5# preserves quoted-error provenance
                    $sheet->setCellValue('M44', '=IF(C5#,1,2)');
                    $sheet->setCellValue('M48', '=ARRAYTOTEXT(C5#,1)');
                    $sheet->setCellValue('M52', '=TEXTSPLIT("a#N/Ab",C5#)');
                    self::assertSame([['#VALUE!', '#VALUE!']], $sheet->getCell('M44')->getCalculatedValue(), "ANCHORARRAY IF ($context)");
                    self::assertSame('{"#N/A","x"}', $sheet->getCell('M48')->getCalculatedValue(), "ANCHORARRAY ARRAYTOTEXT ($context)");
                    self::assertSame([['a', 'b']], $sheet->getCell('M52')->getCalculatedValue(), "ANCHORARRAY TEXTSPLIT ($context)");
                }

                $spreadsheet->disconnectWorksheets();
            }
        }
    }

    public function testRoundElevenUnderflowProvenanceSpillAndTextSplitRegressions(): void
    {
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            foreach ([true, false] as $prune) {
                $spreadsheet = new Spreadsheet();
                $calc = Calculation::getInstance($spreadsheet);
                $calc->setInstanceArrayReturnType($arrayMode);
                $calc->setBranchPruningEnabled($prune);
                $isArr = $arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY;
                $context = "$arrayMode / prune=" . ($prune ? 'true' : 'false');
                $sheet = $spreadsheet->getActiveSheet();
                // A1 intentionally blank
                $sheet->setCellValue('E2', '=NA()');

                $cases = [
                    ['=IFERROR(IMDIV(IFS(TRUE,),1E-200),99)', 99],
                    ['=IF("TRUE",42,IMDIV(IFS(TRUE,),1E-200))', 42],
                    ['=IFERROR(Z.TEST({1,2,3,4,5},IFS(TRUE,),1E-200*5E-124),99)', 99],
                    ['=IFERROR(ZTEST({1,2,3,4,5},IFS(TRUE,),1E-200*5E-124),99)', 99],
                    ['=IFERROR(WEIBULL.DIST(IFS(TRUE,),0.5,1,FALSE),99)', 99],
                    ['=WEIBULL.DIST(0,1,2,FALSE)', 0.5],
                    ['=WEIBULL.DIST(0,2,1,FALSE)', 0.0],
                    ['=IFERROR(RATE(IFS(TRUE,),-10,5,0,0,-1),99)', 99],
                    ['=ROUND(IFERROR(PPMT(1E-20,1,1,10,IFS(TRUE,)),99),6)', -10.0],
                    ['=TEXTSPLIT("a#N/Ab",INDEX({"#N/A","x"},1,1))', $isArr ? [['a', 'b']] : 'a'],
                    ['=TEXTSPLIT("a#N/Ab",VALUETOTEXT({#N/A},0))', $isArr ? [['a', 'b']] : 'a'],
                    ['=TEXTSPLIT("a#N/Ab",TEXTBEFORE("#N/A:x",":",1,0,0,NA()))', $isArr ? [['a', 'b']] : 'a'],
                    ['=TEXTSPLIT("a#N/Ab",TEXTAFTER("x:#N/A",":",1,0,0,NA()))', $isArr ? [['a', 'b']] : 'a'],
                    ['=IF(VALUETOTEXT(E2,0),1,2)', '#VALUE!'],
                    ['=TEXTSPLIT("a#DIV/0!b",VALUETOTEXT({1/0,2},0))', $isArr ? [['a', 'b']] : 'a'],
                    ['=ARRAYTOTEXT(VALUETOTEXT({1/0,2},0),1)', '{"#DIV/0!","2"}'],
                    ['=IF(VALUETOTEXT({1/0,2},0),1,2)', $isArr ? [['#VALUE!', '#VALUE!']] : '#VALUE!'],
                    ['=TEXTSPLIT("a#VALUE!b",VALUETOTEXT("#VALUE!",""))', $isArr ? [['a', 'b']] : 'a'],
                    ['=ARRAYTOTEXT(VALUETOTEXT("#VALUE!",""),1)', '{"#VALUE!"}'],
                    ['=ARRAYTOTEXT(ARRAYTOTEXT("#VALUE!",A1:A1),1)', '{"#VALUE!"}'],
                    ['=TEXTSPLIT("a#VALUE!b",ARRAYTOTEXT("#VALUE!",A1:A1))', $isArr ? [['a', 'b']] : 'a'],
                    ['=ARRAYTOTEXT(TEXTBEFORE("#N/A,y",",",A1),1)', '{#VALUE!}'],
                    ['=TEXTSPLIT("a#VALUE!b",TEXTBEFORE("#N/A,y",",",A1))', '#VALUE!'],
                    ['=TEXTSPLIT("a#N/Ab",TEXTBEFORE("#N/A,y",",",1,0,0,1/0))', $isArr ? [['a', 'b']] : 'a'],
                    ['=IF(TEXTBEFORE("#N/A,y",",",1,0,0,1/0),1,2)', '#VALUE!'],
                    ['=ARRAYTOTEXT(TEXTBEFORE("#N/A,y",",",1,0,0,1/0),1)', '{"#N/A"}'],
                    ['=ARRAYTOTEXT(TEXTBEFORE({"#N/A,y","z"},",",1,0,0,1/0),1)', '{"#N/A",#DIV/0!}'],
                    ['=TEXTSPLIT("a,,b",",",,"0.0")', $isArr ? [['a', '', 'b']] : 'a'],
                    ['=TEXTSPLIT("a,,b",",",,"-0")', $isArr ? [['a', '', 'b']] : 'a'],
                    ['=TEXTSPLIT("aXb","x",,,"0.0")', $isArr ? [['aXb']] : 'aXb'],
                    ['=ARRAYTOTEXT(SUBSTITUTE("aaa","aa",REPT("x",32767),2),1)', '{#VALUE!}'],
                ];
                $r = 1;
                foreach ($cases as [$formula, $expected]) {
                    $coord = 'Z' . $r;
                    $sheet->setCellValue($coord, $formula);
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($context)");
                    $r += 3;
                }
                $sheet->setCellValue('W1', '=WEIBULL.DIST(1E-200,0.5,1E+200,FALSE)');
                self::assertEqualsWithDelta(0.5, $sheet->getCell('W1')->getCalculatedValue(), 1E-12, "WEIBULL underflow PDF ($context)");

                if ($isArr) {
                    // Spilled neighbor cell preserves quoted error-shaped string as TYPE_STRING
                    $sheet->setCellValue('C6', '=IF({FALSE,TRUE},"#N/A","x")');
                    $sheet->getCell('C6')->getCalculatedValue();
                    $sheet->setCellValue('M10', '=ARRAYTOTEXT(C6#,1)');
                    $sheet->setCellValue('M14', '=ARRAYTOTEXT(C6:D6,1)');
                    $sheet->setCellValue('M18', '=IF(D6,1,2)');
                    $sheet->setCellValue('M22', '=TEXTSPLIT("a#N/Ab",D6)');
                    self::assertSame('{"x","#N/A"}', $sheet->getCell('M10')->getCalculatedValue(), "spill anchor ($context)");
                    self::assertSame('{"x","#N/A"}', $sheet->getCell('M14')->getCalculatedValue(), "spill range ($context)");
                    self::assertSame('#VALUE!', $sheet->getCell('M18')->getCalculatedValue(), "spill neighbor IF ($context)");
                    self::assertSame([['a', 'b']], $sheet->getCell('M22')->getCalculatedValue(), "spill neighbor TEXTSPLIT ($context)");

                    // Blocked C1: C1 is genuine #SPILL!, C1# keeps provenance (cold & warm), removing blocker without cache clear restores #VALUE!
                    $sheet->setCellValue('C1', '=IF({TRUE,FALSE},"#N/A","x")');
                    $sheet->setCellValue('D1', 'blocker');
                    $sheet->setCellValue('M30', '=TEXTSPLIT("a#N/Ab",C1#)');
                    $sheet->setCellValue('M34', '=IF(C1#,1,2)');
                    $sheet->setCellValue('M38', '=ARRAYTOTEXT(C1#,1)');
                    $sheet->setCellValue('M42', '=IF(C1,1,2)');
                    self::assertSame([['a', 'b']], $sheet->getCell('M30')->getCalculatedValue(), "cold blocked C1# TEXTSPLIT ($context)");
                    self::assertSame([['#VALUE!', '#VALUE!']], $sheet->getCell('M34')->getCalculatedValue(), "blocked C1# IF ($context)");
                    self::assertSame('{"#N/A","x"}', $sheet->getCell('M38')->getCalculatedValue(), "blocked C1# ARRAYTOTEXT ($context)");
                    self::assertSame('#SPILL!', $sheet->getCell('M42')->getCalculatedValue(), "blocked C1 IF ($context)");
                    // Warm C1# after C1 returned #SPILL!
                    $sheet->setCellValue('M46', '=TEXTSPLIT("a#N/Ab",C1#)');
                    self::assertSame([['a', 'b']], $sheet->getCell('M46')->getCalculatedValue(), "warm blocked C1# TEXTSPLIT ($context)");
                    // Remove blocker without clearing calculation cache
                    $sheet->setCellValue('D1', null);
                    $sheet->setCellValue('M50', '=IF(C1,1,2)');
                    self::assertSame('#VALUE!', $sheet->getCell('M50')->getCalculatedValue(), "unblocked C1 without cache clear ($context)");
                    // Unblocked spilled quoted "#SPILL!" literal stays quoted string (not confused with real #SPILL! error)
                    $sheet->setCellValue('C8', '=IF({TRUE,FALSE},"#SPILL!","x")');
                    $sheet->getCell('C8')->getCalculatedValue();
                    $sheet->setCellValue('M54', '=ARRAYTOTEXT(C8:D8,1)');
                    $sheet->setCellValue('M58', '=IF(C8,1,2)');
                    self::assertSame('{"#SPILL!","x"}', $sheet->getCell('M54')->getCalculatedValue(), "unblocked quoted #SPILL! range ($context)");
                    self::assertSame('#VALUE!', $sheet->getCell('M58')->getCalculatedValue(), "unblocked quoted #SPILL! IF ($context)");
                }

                $spreadsheet->disconnectWorksheets();
            }
        }
    }

    public function testRoundTwelveFinancialParityIndexIfnaOverflowAndTextSplitRegressions(): void
    {
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            foreach ([true, false] as $prune) {
                $spreadsheet = new Spreadsheet();
                $calc = Calculation::getInstance($spreadsheet);
                $calc->setInstanceArrayReturnType($arrayMode);
                $calc->setBranchPruningEnabled($prune);
                $isArr = $arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY;
                $context = "$arrayMode / prune=" . ($prune ? 'true' : 'false');
                $sheet = $spreadsheet->getActiveSheet();
                // A1 intentionally blank
                $sheet->setCellValue('B1', 1);
                $sheet->setCellValue('B2', 2);
                $sheet->setCellValueExplicit('C1', '#DIV/0!', DataType::TYPE_STRING);
                $sheet->setCellValueExplicit('D1', '#N/A', DataType::TYPE_STRING);
                $sheet->setCellValue('H1', '=IF({TRUE;FALSE},"#N/A",1)');
                $sheet->setCellValue('I1', '=IF({TRUE;FALSE},NA(),"#N/A")');

                $cases = [
                    // Financial & array-typed consumer exceptions / branch-pruning parity
                    ['=IFERROR(NPV(IF("bad",0.1,0.2),100),99)', 99],
                    ['=IF(TRUE,42,NPV(IF("bad",0.1,0.2),100))', 42],
                    ['=IFERROR(MIRR({-100,110},0,IF("FALSE",0,-1)),99)', 99],
                    ['=IFERROR(PMT(-1,IFS(TRUE,)-1,1000),99)', 99],
                    ['=IFERROR(SLOPE(IF("bad",B1:B2,B1:B2),B1:B2),99)', 99],
                    ['=IFERROR(FVSCHEDULE(100,IF("bad",{0.1},{0.2})),99)', 99],
                    ['=IFERROR(CHISQ.TEST(IF("bad",B1:B2,B1:B2),B1:B2),99)', 99],
                    ['=IFERROR(SUMX2MY2(IF("bad",B1:B2,B1:B2),B1:B2),99)', 99],
                    ['=IF(TRUE,42,SLOPE(IF("bad",B1:B2,B1:B2),B1:B2))', 42],
                    ['=IF(TRUE,42,CHISQ.TEST(IF("bad",B1:B2,B1:B2),B1:B2))', 42],
                    // INDEX quoted-error provenance (scalar, OOB, 1-row transpose, array selectors)
                    ['=IF(INDEX({"#N/A"},2,1),1,2)', '#REF!'],
                    ['=IF(INDEX("#N/A",1,2),1,2)', '#REF!'],
                    ['=ARRAYTOTEXT(INDEX("#N/A",1,2),1)', '{#REF!}'],
                    ['=TEXTSPLIT("a#REF!b",INDEX("#N/A",1,2))', '#REF!'],
                    ['=IF(INDEX("#N/A",1,1/0),1,2)', '#DIV/0!'],
                    ['=ARRAYTOTEXT(INDEX("#N/A",1,1/0),1)', '{#DIV/0!}'],
                    ['=ARRAYTOTEXT(INDEX("#N/A",1,"abc"),1)', '{#VALUE!}'],
                    ['=IF(INDEX({"#N/A","x"},5,1),1,2)', '#REF!'],
                    ['=ARRAYTOTEXT(INDEX({"#N/A","x"},5,1),1)', '{#REF!}'],
                    ['=IF(INDEX({"#N/A";"x"},1,5),1,2)', '#REF!'],
                    ['=ARRAYTOTEXT(INDEX({"#N/A";"x"},1,5),1)', '{#REF!}'],
                    ['=IF(INDEX({"#N/A"},2),1,2)', '#REF!'],
                    ['=ARRAYTOTEXT(INDEX({"x","#N/A"},2),1)', '{"#N/A"}'],
                    ['=IF(INDEX({"x","#N/A"},2),1,2)', '#VALUE!'],
                    ['=TEXTSPLIT("a#N/Ab",INDEX({"x","#N/A"},2))', $isArr ? [['a', 'b']] : 'a'],
                    ['=IF(INDEX({"#N/A",1/0},2),1,2)', '#DIV/0!'],
                    ['=ARRAYTOTEXT(INDEX({"#N/A",1/0},2),1)', '{#DIV/0!}'],
                    ['=ARRAYTOTEXT(INDEX({"#N/A";"x"},{1;2},1),1)', '{"#N/A";"x"}'],
                    ['=TEXTSPLIT("a#N/Ab",INDEX({"#N/A";"x"},{1;2},1))', $isArr ? [['a', 'b']] : 'a'],
                    // Value-mode formula reference row-key collision
                    ['=IF(H1,1,2)', '#VALUE!'],
                    ['=IF(I1,1,2)', '#N/A'],
                    // Singleton IFNA & VALUETOTEXT OOB padding
                    ['=ARRAYTOTEXT(IFNA({"#DIV/0!"},99),1)', '{"#DIV/0!"}'],
                    ['=IF(IFNA({"#DIV/0!"},"ok"),1,2)', '#VALUE!'],
                    ['=TEXTSPLIT("a#DIV/0!b",IFNA({"#DIV/0!"},99))', $isArr ? [['a', 'b']] : 'a'],
                    ['=ARRAYTOTEXT(IFNA(C1:C1,"ok"),1)', '{"#DIV/0!"}'],
                    ['=IF(IFNA(C1:C1,"ok"),1,2)', '#VALUE!'],
                    ['=TEXTSPLIT("a#DIV/0!b",IFNA(C1:C1,"ok"))', $isArr ? [['a', 'b']] : 'a'],
                    ['=ARRAYTOTEXT(VALUETOTEXT({1,2},{0,0,0}),1)', '{"1","2",#N/A}'],
                    // SUBSTITUTE/REPLACE/REPT/TEXTJOIN/CONCATENATE overflow checks
                    ['=ARRAYTOTEXT(SUBSTITUTE("abc","",REPT("x",32767),1),1)', '{#VALUE!}'],
                    ['=TEXTSPLIT("a#VALUE!b",SUBSTITUTE("abc","",REPT("x",32767),1))', '#VALUE!'],
                    ['=ARRAYTOTEXT(SUBSTITUTE(TRUE,"E",REPT("x",32765)),1)', '{#VALUE!}'],
                    ['=ARRAYTOTEXT(SUBSTITUTE(REPT("x",32764),"x",FALSE,1),1)', '{#VALUE!}'],
                    ['=ARRAYTOTEXT(REPLACE(TRUE,1,1,REPT("x",32765)),1)', '{#VALUE!}'],
                    ['=ARRAYTOTEXT(REPLACE(REPT("x",32764),1,1,FALSE),1)', '{#VALUE!}'],
                    ['=ARRAYTOTEXT(REPT(TRUE,8192),1)', '{#VALUE!}'],
                    ['=ARRAYTOTEXT(REPT(FALSE,6554),1)', '{#VALUE!}'],
                    ['=ARRAYTOTEXT(TEXTJOIN("",TRUE,REPT(" ",20000),REPT(" ",20000),"#CALC!"),1)', '{"#CALC!"}'],
                    ['=TEXTSPLIT("a#CALC!b",TEXTJOIN("",TRUE,REPT(" ",20000),REPT(" ",20000),"#CALC!"))', $isArr ? [['a', 'b']] : 'a'],
                    ['=ARRAYTOTEXT(CONCATENATE({"#CALC!",REPT("a",20000)},{"",REPT("b",10000)}),1)', '{"#CALC!","' . str_repeat('a', 20000) . str_repeat('b', 10000) . '"}'],
                    ['=ARRAYTOTEXT(CONCATENATE({"#CALC!",REPT("a",20000)},{"",REPT("b",20000)}),1)', '{#CALC!}'],
                    // TEXTSPLIT $padding cell flattening & explicit blank cell parity
                    ['=IF(INDEX(TEXTSPLIT("a,b;c",",",";",FALSE,0,D1),2,2),1,2)', '#VALUE!'],
                    ['=ARRAYTOTEXT(TEXTSPLIT("a,b;c",",",";",FALSE,0,D1),1)', '{"a","b";"c","#N/A"}'],
                    ['=ARRAYTOTEXT(TEXTSPLIT("a,b;c",",",";",FALSE,0,B1),1)', '{"a","b";"c",1}'],
                    ['=ARRAYTOTEXT(TEXTSPLIT("a,b;c",",",";",FALSE,0,A1),1)', '{"a","b";"c",}'],
                ];
                $r = 1;
                foreach ($cases as [$formula, $expected]) {
                    $coord = 'P' . $r;
                    $sheet->setCellValue($coord, $formula);
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($context)");
                    $r += 3;
                }

                // Sub-epsilon financial accuracy (expm1 / log1p)
                $sheet->setCellValue('W1', '=PMT(1.2E-16,10,1000)');
                $sheet->setCellValue('W2', '=PV(1E-20,10,100)');
                $sheet->setCellValue('W3', '=IPMT(1E-20,1,10,1000)');
                $sheet->setCellValue('W4', '=IFERROR(PDURATION(IFS(TRUE,)+1E-20,1,2),99)');
                self::assertEqualsWithDelta(-100.0, $sheet->getCell('W1')->getCalculatedValue(), 1E-10, "PMT 1.2E-16 ($context)");
                self::assertEqualsWithDelta(-1000.0, $sheet->getCell('W2')->getCalculatedValue(), 1E-10, "PV 1E-20 ($context)");
                self::assertEqualsWithDelta(0.0, $sheet->getCell('W3')->getCalculatedValue(), 1E-12, "IPMT 1E-20 ($context)");
                self::assertEqualsWithDelta((log(2) - log(1)) / log1p(1E-20), $sheet->getCell('W4')->getCalculatedValue(), 1E+6, "PDURATION 1E-20 ($context)");

                $spreadsheet->disconnectWorksheets();
            }
        }
    }

    public function testRound13FinancialRequiredArraysIfErrorIndexAndQuotedText(): void
    {
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            foreach ([true, false] as $prune) {
                $isArr = $arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY;
                $context = "$arrayMode/prune=" . ($prune ? '1' : '0');
                $spreadsheet = new Spreadsheet();
                $calc = Calculation::getInstance($spreadsheet);
                $calc->setInstanceArrayReturnType($arrayMode);
                $calc->setBranchPruningEnabled($prune);
                $sheet = $spreadsheet->getActiveSheet();
                $sheet->setCellValue('A1', null);
                $sheet->setCellValue('B1', 10);
                $sheet->setCellValue('B2', 20);
                $sheet->setCellValueExplicit('C1', '#REF!', DataType::TYPE_STRING);
                $sheet->setCellValueExplicit('C2', '#N/A', DataType::TYPE_STRING);

                // Negative-rate financial precision (exp + expm1) and FV
                $sheet->setCellValue('E1', '=PV(-0.5,60,0,1)');
                $sheet->setCellValue('E2', '=PMT(-0.5,60,1E18)');
                $sheet->setCellValue('E3', '=PV(-0.1,360,100)');
                $sheet->setCellValue('E4', '=IFERROR(FV(1E-20,10,100),99)');
                $sheet->setCellValue('E5', '=IFERROR(FVSCHEDULE(100,IF("FALSE",B1:B2,0.1)),99)');
                self::assertEqualsWithDelta(-1.152921504606847E18, $sheet->getCell('E1')->getCalculatedValue(), 1E12, "PV -0.5 ($context)");
                self::assertEqualsWithDelta(-0.4336808689942018, $sheet->getCell('E2')->getCalculatedValue(), 1E-9, "PMT -0.5 ($context)");
                self::assertEqualsWithDelta(-2.969590750610146E19, $sheet->getCell('E3')->getCalculatedValue(), 1E13, "PV -0.1 ($context)");
                self::assertEqualsWithDelta(-1000.0, $sheet->getCell('E4')->getCalculatedValue(), 1E-9, "FV 1E-20 ($context)");
                self::assertEqualsWithDelta(110.0, $sheet->getCell('E5')->getCalculatedValue(), 1E-9, "FVSCHEDULE scalar ($context)");

                $cases = [
                    // Financial/statistical guards & required-array consumers
                    ['=IFERROR(FV(-1,IFS(TRUE,)-1,1,100),99)', 99],
                    ['=IFERROR(FV(-1,IFS(TRUE,)-1,100),99)', 99],
                    ['=IFERROR(SLOPE(IF("FALSE",B1:B2,1),B1:B2),99)', 99],
                    ['=IF(TRUE,42,SLOPE(IF("FALSE",B1:B2,1),B1:B2))', 42],
                    ['=IFERROR(CHISQ.TEST(IF({"bad";TRUE},2,1),{2;1}),99)', 99],
                    ['=IFERROR(MIRR(IF({"bad";TRUE},120,-100),0.1,0.1),99)', 99],
                    ['=IFERROR(XNPV(IFS(TRUE,)-1,{-100;120},{44000;44100}),99)', 99],
                    ['=IFERROR(XIRR({-100;120},{44000;44100},IFS(TRUE,)-1),99)', 99],
                    ['=IFERROR(SLOPE(B1:B2,IF("FALSE",C1:C2,{1;1})),99)', 99],
                    ['=SLOPE({5;5},{1;2})', 0.0],
                    ['=IFERROR(MIRR({-100,120},IFS(TRUE,)-1,0.1),99)', 99],
                    ['=IFERROR(MIRR({1,-1E-300},1E14,-0.999999999999),99)', 99],
                    ['=IFERROR(NPV(0.1,IF("bad",B1:B2,B1:B2)),99)', 99],
                    // dataTestReference 1D quotedMask reduction & IFERROR/IFNA array broadcasting
                    ['=IFNA({"#DIV/0!"},99)&"x"', $isArr ? [['#DIV/0!x']] : '#DIV/0!x'],
                    ['="x"&IFNA({"#DIV/0!"},99)', $isArr ? [['x#DIV/0!']] : 'x#DIV/0!'],
                    ['=IFERROR({1/0},"#N/A")&"x"', $isArr ? [['#N/Ax']] : '#N/Ax'],
                    ['=CHOOSE(1,{"#N/A",","})&"x"', '#N/Ax'],
                    ['=TEXTJOIN("",A1:A1,REPT(" ",20000),REPT(" ",20000),"#CALC!")&"x"', '#CALC!x'],
                    ['=SUBSTITUTE("a","a","#VALUE!",A1)&"x"', '#VALUE!x'],
                    ['=VALUETOTEXT(C1,0)&"x"', '#REF!x'],
                    ['=IFNA(NA(),{"#N/A",1/0})&"x"', $isArr ? [['#N/Ax', '#DIV/0!']] : '#N/Ax'],
                    ['=IFERROR(1/0,{"#N/A",NA()})&"x"', $isArr ? [['#N/Ax', '#N/A']] : '#N/Ax'],
                    ['=IFERROR(1/0,{"x","#N/A"})&"x"', $isArr ? [['xx', '#N/Ax']] : 'xx'],
                    ['=ARRAYTOTEXT(IFERROR(1/0,{"x","#N/A"}),1)', '{"x","#N/A"}'],
                    ['=TEXTSPLIT("a#N/Ab",IFERROR({1/0},{"x","#N/A"}))', $isArr ? [['a', 'b']] : 'a'],
                    ['=TEXTSPLIT("a#N/Ab",IFERROR({1/0},{"#N/A",NA()}))', '#N/A'],
                    ['=IFERROR(IF({TRUE;"bad"},10,20),{30;40})', $isArr ? [[10], [40]] : 10],
                    // INDEX explicit column OOB, area_num, and OOB selector padding
                    ['=INDEX({"#REF!","#N/A"},2,1)&"x"', '#REF!'],
                    ['=INDEX({"a","b"},2,1)&"x"', '#REF!'],
                    ['=INDEX({"#REF!","#N/A"},2)&"x"', '#N/Ax'],
                    ['=INDEX({"#DIV/0!"},1,1,0)&"x"', '#VALUE!'],
                    ['=INDEX({"#DIV/0!"},1,1,1/0)&"x"', '#DIV/0!'],
                    ['=INDEX({"#DIV/0!"},1,1,2)&"x"', '#REF!'],
                    ['=INDEX({"#DIV/0!"},1,1,1)&"x"', '#DIV/0!x'],
                    ['=ARRAYTOTEXT(INDEX({"#REF!","b"},{1,1},{1,2,1}),1)', '{"#REF!","b",#N/A}'],
                    // Provenance-aware quoted text functions & CHAR/UNICHAR/DOLLAR/FIXED error propagation
                    ['=SUBSTITUTE(TRUE,"T","#N/A")&"x"', '#N/ARUEx'],
                    ['=TEXTJOIN(" ",TRUE,"A","#N/A","Z")&"x"', 'A #N/A Zx'],
                    ['=REPT("#N/A",2)&"x"', '#N/A#N/Ax'],
                    ['=CONCAT("a","#N/A","b")&"x"', 'a#N/Abx'],
                    ['=CONCATENATE("a","#N/A","b")&"x"', 'a#N/Abx'],
                    ['=LEFT("#REF!",2)&"x"', '#Rx'],
                    ['=SUBSTITUTE("#REF!","R","X")&"x"', '#XEF!x'],
                    ['=LOWER("#REF!")&"x"', '#ref!x'],
                    ['=TEXT("#REF!","@")&"x"', '#REF!x'],
                    ['=LEFT({"#REF!",1/0},2)&"x"', $isArr ? [['#Rx', '#DIV/0!']] : '#Rx'],
                    ['=CHAR("#REF!")&"x"', '#REF!'],
                    ['=UNICHAR("#DIV/0!")&"x"', '#DIV/0!'],
                    ['=DOLLAR("#REF!",2)&"x"', '#REF!'],
                    ['=FIXED("#REF!",2)&"x"', '#REF!'],
                    ['=ARRAYTOTEXT(C1:C2,1)', '{"#REF!";"#N/A"}'],
                    ['=INDEX(C1:C2,2,1)', '#N/A'],
                ];
                $r = 1;
                foreach ($cases as [$formula, $expected]) {
                    $coord = 'P' . $r;
                    $sheet->setCellValue($coord, $formula);
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($context)");
                    $r += 3;
                }

                if ($isArr) {
                    $sheet->setCellValue('H1', '=IFERROR(1/0,{"#N/A",#REF!})');
                    $sheet->getCell('H1')->getCalculatedValue();
                    self::assertSame(DataType::TYPE_ERROR, $sheet->getCell('I1')->getDataType(), "I1 spill type ($context)");
                    $sheet->setCellValue('J1', '=I1&"x"');
                    self::assertSame('#REF!', $sheet->getCell('J1')->getCalculatedValue(), "J1 dependent concat ($context)");
                }

                $spreadsheet->disconnectWorksheets();
            }
        }
    }

    public function testRound14Regressions(): void
    {
        $modes = [
            Calculation::RETURN_ARRAY_AS_VALUE,
            Calculation::RETURN_ARRAY_AS_ARRAY,
        ];
        foreach ($modes as $arrayMode) {
            foreach ([true, false] as $prune) {
                $isArr = $arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY;
                $context = ($isArr ? 'ARR' : 'VAL') . '/prune=' . ($prune ? '1' : '0');

                $spreadsheet = new Spreadsheet();
                $calc = $spreadsheet->getCalculationEngine();
                $calc->setInstanceArrayReturnType($arrayMode);
                $calc->setBranchPruningEnabled($prune);
                $sheet = $spreadsheet->getActiveSheet();
                $sheet->setCellValue('A1', null);
                $sheet->setCellValue('B1', 10);
                $sheet->setCellValue('B2', 20);
                $sheet->setCellValueExplicit('C1', '#REF!', DataType::TYPE_STRING);
                $sheet->setCellValue('C2', 100);
                $sheet->setCellValue('D1', 1);
                $sheet->setCellValueExplicit('M1', '#REF!', DataType::TYPE_STRING);
                $sheet->setCellValue('M2', '=1/0');
                $sheet->setCellValueExplicit('O1', '#REF!', DataType::TYPE_STRING);
                $sheet->setCellValueExplicit('O2', '#N/A', DataType::TYPE_STRING);

                // CORREL/RSQ cancellation-free precision, PMT tiny-rate precision, NPV/MIRR quoted text
                $sheet->setCellValue('E1', '=CORREL({1;2},{100000000;100000001})');
                $sheet->setCellValue('E2', '=RSQ({1;2},{100000000;100000001})');
                $sheet->setCellValue('E3', '=PMT(1E-20,10,1E20,-1E20)');
                $sheet->setCellValue('E4', '=NPV(0.1,{"#REF!",100})');
                $sheet->setCellValue('E5', '=NPV(0.1,C1:C2)');
                $sheet->setCellValue('E6', '=MIRR({"#REF!",-100,120},0.1,0.1)');
                $sheet->setCellValue('E7', '=MIRR({"abc",-100,120},0.1,0.1)');
                self::assertEqualsWithDelta(1.0, $sheet->getCell('E1')->getCalculatedValue(), 1E-12, "CORREL huge offset ($context)");
                self::assertEqualsWithDelta(1.0, $sheet->getCell('E2')->getCalculatedValue(), 1E-12, "RSQ huge offset ($context)");
                self::assertEqualsWithDelta(-1.0, $sheet->getCell('E3')->getCalculatedValue(), 1E-9, "PMT tiny rate ($context)");
                self::assertEqualsWithDelta(100.0 / (1.1 ** 2), $sheet->getCell('E4')->getCalculatedValue(), 1E-9, "NPV quoted error ($context)");
                self::assertEqualsWithDelta(100.0 / (1.1 ** 2), $sheet->getCell('E5')->getCalculatedValue(), 1E-9, "NPV text cell error ($context)");
                $expectedMirr = $sheet->getCell('E7')->getCalculatedValue();
                self::assertIsFloat($expectedMirr);
                self::assertEqualsWithDelta($expectedMirr, $sheet->getCell('E6')->getCalculatedValue(), 1E-9, "MIRR quoted error ($context)");

                // CONCATENATE implicit intersection in VALUE mode vs ARRAY mode
                $sheet->setCellValue('N1', '=CONCATENATE(M1:M2)&"x"');
                $sheet->setCellValue('N2', '=CONCATENATE(M1:M2)&"x"');
                $sheet->setCellValue('N5', '=CONCATENATE(M1:M2)&"x"');
                $sheet->setCellValue('Q1', '=CONCATENATE(O1:O2)&"x"');
                self::assertSame($isArr ? '#DIV/0!' : '#REF!x', $sheet->getCell('N1')->getCalculatedValue(), "CONCATENATE row 1 ($context)");
                self::assertSame('#DIV/0!', $sheet->getCell('N2')->getCalculatedValue(), "CONCATENATE row 2 ($context)");
                self::assertSame($isArr ? '#DIV/0!' : '#VALUE!', $sheet->getCell('N5')->getCalculatedValue(), "CONCATENATE row 5 ($context)");
                self::assertSame($isArr ? [['#REF!x'], ['#N/Ax']] : '#REF!x', $sheet->getCell('Q1')->getCalculatedValue(), "CONCATENATE quoted range ($context)");

                $cases = [
                    // Required-array consumers: CHISQ.TEST, GROWTH, TREND, DSUM
                    ['=IFERROR(CHISQ.TEST(IF("FALSE",B1:B2,1),B1:B2),99)', 99],
                    ['=IFERROR(CHISQ.TEST(B1:B2,IF("FALSE",B1:B2,1)),99)', 99],
                    ['=IFERROR(CHISQ.TEST(IF("bad",B1:B2,B1:B2),B1:B2),99)', 99],
                    ['=IFERROR(GROWTH(IF("FALSE",B1:B2,1),B1:B2),99)', 99],
                    ['=IFERROR(GROWTH(IF("bad",B1:B2,B1:B2),B1:B2),99)', 99],
                    ['=IFERROR(TREND(IF("FALSE",B1:B2,1),B1:B2),99)', 99],
                    ['=IFERROR(TREND(IF("bad",B1:B2,B1:B2),B1:B2),99)', 99],
                    ['=IFERROR(DSUM(IF("FALSE",B1:B2,1),1,B1:B2),99)', 99],
                    ['=IFERROR(DSUM(A1,1,A1),99)', 99],
                    ['=IFERROR(DSUM(B1:B2,1,A1),99)', 99],
                    ['=IFERROR(GROWTH({1;2},{1;1}),99)', 99],
                    ['=IFERROR(GROWTH({-1;2},{1;2}),99)', 99],
                    ['=IFERROR(GROWTH({1;2},{1;2;3}),99)', 99],
                    ['=IFERROR(TREND({1;2},{1;1}),99)', 99],
                    ['=IFERROR(TREND({1;2},{1;2;3}),99)', 99],
                    ['=IFERROR(TREND({"x";2},{1;2}),99)', 99],
                    // CORREL & RSQ constant series vs SLOPE
                    ['=CORREL({5;5},{1;2})', '#DIV/0!'],
                    ['=RSQ({5;5},{1;2})', '#DIV/0!'],
                    ['=CORREL({1;2},{5;5})', '#DIV/0!'],
                    ['=RSQ({1;2},{5;5})', '#DIV/0!'],
                    ['=SLOPE({5;5},{1;2})', 0.0],
                    // NPV/MIRR genuine unquoted error propagation
                    ['=NPV(0.1,{1/0,"#REF!",100})', '#DIV/0!'],
                    ['=MIRR({1/0,"#REF!",-100,120},0.1,0.1)', '#DIV/0!'],
                    // INDEX area_num, 1x1 blank column, and float overflow guards
                    ['=INDEX({10,20},{1;1},{1,2},{1})', $isArr ? [[10, 20], [10, 20]] : 10],
                    ['=INDEX({10,20},1,2,{1})', 20],
                    ['=INDEX({10,20},1,2,1E30)', '#REF!'],
                    ['=INDEX({10,20},1,2,-1E30)', '#VALUE!'],
                    ['=INDEX({10,20},1E30,1)', '#VALUE!'],
                    ['=INDEX({10,20},1,1E30)', '#VALUE!'],
                    ['=INDEX({"#REF!","#N/A"},2,A1)&"x"', '#N/Ax'],
                    ['=INDEX({"#REF!","#N/A"},2,A1:A1)&"x"', '#N/Ax'],
                    ['=INDEX({"#REF!","#N/A"},1,2,D1)&"x"', '#N/Ax'],
                    ['=INDEX({"#REF!","#N/A"},1,2,{1,2})&"x"', $isArr ? [['#N/Ax', '#REF!']] : '#N/Ax'],
                    // TEXTBEFORE / TEXTAFTER quoted error strings & mixed arrays
                    ['=TEXTBEFORE("#REF!#N/A","#N/A")&"x"', '#REF!x'],
                    ['=TEXTAFTER("#N/A#REF!","#N/A")&"x"', '#REF!x'],
                    ['=TEXTBEFORE("#REF!","z",1,0,0,"#N/A")&"x"', '#N/Ax'],
                    ['=TEXTBEFORE("#REF!","z",1,0,0,1/0)&"x"', '#DIV/0!'],
                    ['=TEXTBEFORE("a#REF!b",{"#REF!",","})&"x"', 'ax'],
                    ['=TEXTBEFORE("a#REF!b",{"#REF!",1/0})&"x"', '#DIV/0!'],
                    ['=TEXTBEFORE({"#REF!#N/A",1/0},"#N/A")&"x"', $isArr ? [['#REF!x', '#DIV/0!']] : '#REF!x'],
                    ['=TEXTAFTER({"#N/A#REF!",1/0},"#N/A")&"x"', $isArr ? [['#REF!x', '#DIV/0!']] : '#REF!x'],
                    ['=TEXTBEFORE("#REF!#N/A","#N/A",1,0,0,1/0)&"x"', '#REF!x'],
                    ['=TEXTBEFORE("x",{"z","#N/A"})&"x"', '#N/A'],
                    // REPT float overflow guard
                    ['=IFERROR(REPT("#REF!",1E19),99)', 99],
                    ['=IFERROR(REPT("a",1E19),99)', 99],
                    ['=REPT("#REF!",1E19)&"x"', '#VALUE!'],
                    ['=REPT("a",1E19)&"x"', '#VALUE!'],
                ];
                $r = 1;
                foreach ($cases as [$formula, $expected]) {
                    $coord = 'T' . $r;
                    $sheet->setCellValue($coord, $formula);
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($context)");
                    $r += 3;
                }

                // Worksheet names containing '!' must not collide on cache clear or rename
                $sheet->setTitle('Data');
                $backup = $spreadsheet->createSheet();
                $backup->setTitle('Data!Backup');
                $sheet->setCellValue('A2', '="#REF!"');
                $sheet->setCellValue('A3', '=A2&"x"');
                $backup->setCellValue('A2', '="#N/A"');
                $backup->setCellValue('A3', '=A2&"x"');
                self::assertSame('#REF!x', $sheet->getCell('A3')->getCalculatedValue(), "Data A3 before clear ($context)");
                self::assertSame('#N/Ax', $backup->getCell('A3')->getCalculatedValue(), "Data!Backup A3 before clear ($context)");
                $calc->clearCalculationCacheForWorksheet('Data');
                self::assertSame('#N/Ax', $backup->getCell('A3')->getCalculatedValue(), "Data!Backup A3 intact after clearing Data ($context)");
                $calc->renameCalculationCacheForWorksheet('Data', 'Data2');
                $sheet->setTitle('Data2');
                self::assertSame('#N/Ax', $backup->getCell('A3')->getCalculatedValue(), "Data!Backup A3 intact after renaming Data ($context)");
                $calc->renameCalculationCacheForWorksheet('Data2', 'Data2');
                self::assertSame('#REF!x', $sheet->getCell('A3')->getCalculatedValue(), "Data2 A3 intact after self-rename ($context)");

                $spreadsheet->disconnectWorksheets();
            }
        }
    }

    public function testRound15Regressions(): void
    {
        $modes = [
            Calculation::RETURN_ARRAY_AS_VALUE,
            Calculation::RETURN_ARRAY_AS_ARRAY,
        ];
        foreach ($modes as $arrayMode) {
            foreach ([true, false] as $prune) {
                $isArr = $arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY;
                $context = ($isArr ? 'ARR' : 'VAL') . '/prune=' . ($prune ? '1' : '0');

                $spreadsheet = new Spreadsheet();
                $calc = $spreadsheet->getCalculationEngine();
                $calc->setInstanceArrayReturnType($arrayMode);
                $calc->setBranchPruningEnabled($prune);
                $sheet = $spreadsheet->getActiveSheet();
                $sheet->setCellValue('A1', null);
                $sheet->setCellValue('A2', null);
                $sheet->setCellValue('B1', 10);
                $sheet->setCellValue('B2', 20);
                $sheet->setCellValueExplicit('E1', '#REF!', DataType::TYPE_STRING);
                $sheet->setCellValue('E2', '=1/0');
                $sheet->setCellValue('F1', '=1/0');
                $sheet->setCellValueExplicit('F2', '#REF!', DataType::TYPE_STRING);

                $cases = [
                    // Flat 1D array normalization in INDEX (LINEST / CHOOSE)
                    ['=IFERROR(INDEX(IF("FALSE",{1,0},LINEST({1;2},{1;2})),1,1),99)', 1.0],
                    ['=IF(FALSE,INDEX(IF("FALSE",{1,0},LINEST({1;2},{1;2})),1,1),99)', 99],
                    ['=INDEX(CHOOSE(1,B1:B2),1,1)', 10],
                    ['=INDEX(CHOOSE(1,B1:B2),1,2)', 20],
                    // DSUM blank 2-row criteria and database safety & pruning parity
                    ['=IFERROR(DSUM({"A";10},1,IF("FALSE",{"A";">0"},A1:A2)),99)', 0.0],
                    ['=IF(FALSE,DSUM({"A";10},1,IF("FALSE",{"A";">0"},A1:A2)),99)', 99],
                    ['=IFERROR(DSUM(IF("FALSE",{"A";10},A1:A2),1,{"A";">0"}),99)', 0.0],
                    ['=IF(FALSE,DSUM(IF("FALSE",{"A";10},A1:A2),1,{"A";">0"}),99)', 99],
                    // Constant series 0.1 & cancellation-free RSQ
                    ['=CORREL({0.1;0.1;0.1},{1;2;3})', '#DIV/0!'],
                    ['=RSQ({0.1;0.1;0.1},{1;2;3})', '#DIV/0!'],
                    ['=SLOPE({0.1;0.1;0.1},{1;2;3})', 0.0],
                    ['=CORREL({1;2;1},{100000000;100000001;100000002})', 0.0],
                    ['=RSQ({1;2;1},{100000000;100000001;100000002})', 0.0],
                    // NPV/MIRR rate error propagation consistency
                    ['=IFNA(NPV(NA(),"abc",100),99)', 99],
                    ['=IFNA(NPV(NA(),"#N/A",100),99)', 99],
                    ['=NPV(1/0,100)', '#DIV/0!'],
                    ['=NPV(1/0,"#REF!",100)', '#DIV/0!'],
                    ['=NPV("#REF!",100)', '#VALUE!'],
                    ['=MIRR({-100,120},1/0,0.1)', '#DIV/0!'],
                    ['=MIRR({"#REF!",-100,120},1/0,0.1)', '#DIV/0!'],
                    ['=MIRR({-100,120},0.1,1/0)', '#DIV/0!'],
                    ['=MIRR({"#REF!",-100,120},0.1,1/0)', '#DIV/0!'],
                    ['=MIRR({-100,120},"#REF!",0.1)', '#VALUE!'],
                    // INDEX area_num reference propagation
                    ['=INDEX(B1:B2,1,1,2)', '#REF!'],
                    ['=OFFSET(INDEX(B1:B2,1,1,2),1,0)', $isArr ? null : 0],
                    ['=OFFSET(INDEX(B1:B2,1,1,1),1,0)', 20],
                    // & 1D-mask column orientation matching getMatrixDimensions
                    ['=CHOOSE(1,E1:E2)&"x"', $isArr ? [['#REF!x'], ['#DIV/0!']] : '#REF!x'],
                    ['=CHOOSE(1,F1:F2)&"x"', $isArr ? [['#DIV/0!'], ['#REF!x']] : '#DIV/0!'],
                    ['="x"&CHOOSE(1,E1:E2)', $isArr ? [['x#REF!'], ['#DIV/0!']] : 'x#REF!'],
                    ['="x"&CHOOSE(1,F1:F2)', $isArr ? [['#DIV/0!'], ['x#REF!']] : '#DIV/0!'],
                    ['=IF(TRUE,CHOOSE(1,E1:E2),"z")&"x"', $isArr ? [['#REF!x'], ['#DIV/0!']] : '#REF!x'],
                    // resolveIndexQuotedMask area_num array slices & multi-cell blank col_num
                    ['=INDEX({"#REF!","#N/A"},1,0,{1,1})&"x"', $isArr ? [['#REF!x', '#N/Ax']] : '#REF!x'],
                    ['=INDEX({"#REF!","#N/A";"#VALUE!","#DIV/0!"},1,0,{1,2})&"x"', $isArr ? [['#REF!x', '#REF!']] : '#REF!x'],
                    ['=INDEX({"#REF!","#N/A";"#VALUE!","#DIV/0!"},0,1,{1;2})&"x"', $isArr ? [['#REF!x'], ['#REF!']] : '#REF!x'],
                    ['=INDEX({"#REF!","#N/A"},0,0,{1,2})&"x"', $isArr ? [['#REF!x', '#REF!']] : '#REF!x'],
                    ['=INDEX(E1:E2,0,1,{1;2})&"x"', $isArr ? [['#REF!x'], ['#REF!']] : '#REF!x'],
                    ['=INDEX({"#REF!","#N/A"},2,A1:A2)&"x"', $isArr ? [['#N/Ax'], ['#N/Ax']] : '#N/Ax'],
                    ['=ARRAYTOTEXT(INDEX({"#REF!","#N/A"},2,A1:A2),1)', '{"#N/A";"#N/A"}'],
                ];
                $r = 1;
                foreach ($cases as [$formula, $expected]) {
                    $coord = 'T' . $r;
                    $sheet->setCellValue($coord, $formula);
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($context)");
                    $r += 3;
                }

                $spreadsheet->disconnectWorksheets();
            }
        }
    }

    public function testRound16Regressions(): void
    {
        $modes = [
            Calculation::RETURN_ARRAY_AS_VALUE,
            Calculation::RETURN_ARRAY_AS_ARRAY,
        ];
        foreach ($modes as $arrayMode) {
            foreach ([true, false] as $prune) {
                $isArr = $arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY;
                $context = ($isArr ? 'ARR' : 'VAL') . '/prune=' . ($prune ? '1' : '0');

                $spreadsheet = new Spreadsheet();
                $calc = $spreadsheet->getCalculationEngine();
                $calc->setInstanceArrayReturnType($arrayMode);
                $calc->setBranchPruningEnabled($prune);
                $sheet = $spreadsheet->getActiveSheet();
                $sheet->setCellValue('A1', null);
                $sheet->setCellValue('A2', null);
                $sheet->setCellValue('B1', 10);
                $sheet->setCellValue('B2', 20);
                $sheet->setCellValueExplicit('E1', '#REF!', DataType::TYPE_STRING);
                $sheet->setCellValue('E2', '=1/0');
                $sheet->setCellValue('F1', '=1/0');
                $sheet->setCellValueExplicit('F2', '#REF!', DataType::TYPE_STRING);
                $sheet->setCellValue('G1', null);
                $sheet->setCellValue('G2', 10);

                $cases = [
                    // 2x1 INDEX column-vector shape & quotedMask preservation
                    ['=SUM(INDEX(B1:B2,{1;2},1)+0)', 30],
                    ['=SUM(IF(INDEX(B1:B2,{1;2},1)>15,1,0))', 1],
                    ['=SUM(IFERROR(B1:B2,INDEX(B1:B2,{1;2},1)))', 30],
                    ['=INDEX({10,20;30,40},{1;2},1)', $isArr ? [[10], [30]] : 10],
                    ['=INDEX({10,20;30,40},{1;2},1)+1', $isArr ? [[11], [31]] : 11],
                    ['=ARRAYTOTEXT(INDEX(E1:E2,{1;2},1),1)', '{"#REF!";#DIV/0!}'],
                    ['=ARRAYTOTEXT(INDEX(F1:F2,{1;2},1),1)', '{#DIV/0!;"#REF!"}'],
                    ['=IF(INDEX(E1:E2,{1;2},1),1,2)', $isArr ? [['#VALUE!'], ['#DIV/0!']] : '#VALUE!'],
                    ['=IF(INDEX(F1:F2,{1;2},1),1,2)', $isArr ? [['#DIV/0!'], ['#VALUE!']] : '#DIV/0!'],
                    ['=INDEX(E1:E2,{1;2},1,{1;2})&"x"', $isArr ? [['#REF!x'], ['#REF!']] : '#REF!x'],
                    // 1-row omitted/blank col_num with row_num = 1 & jagged pruning parity
                    ['=INDEX({"#REF!","#N/A"},1,A1:A2)&"x"', $isArr ? [['#REF!x'], ['#REF!x']] : '#REF!x'],
                    ['=IF(FALSE,INDEX({"#REF!","#N/A"},1,A1:A2)&"x",99)', 99],
                    ['=INDEX({"#REF!","#N/A"},{1,2})&"x"', $isArr ? [['#REF!x', '#N/Ax']] : '#REF!x'],
                    ['=INDEX({"#REF!","#N/A"},{1;2},A1:A2)&"x"', $isArr ? [['#REF!x'], ['#N/Ax']] : '#REF!x'],
                    ['=IF(FALSE,INDEX({1,2},{1;2})&"x",99)', 99],
                    // Flat 1D database criteria & negated wildcard unmatched header
                    ['=IFERROR(DSUM({"A";10},1,IF("FALSE",{"A";">0"},CHOOSE(1,A1:A2))),99)', 99],
                    ['=IFERROR(DSUM({"A";10},1,CHOOSE(1,A1:A2)),99)', 99],
                    ['=IF(FALSE,DSUM({"A";10},1,CHOOSE(1,A1:A2)),99)', 99],
                    ['=DSUM(G1:G2,1,{"A";"<>*x*"})', 0.0],
                    // INDEX(CHOOSE(1,E1:E2),0,0) quotedMask alignment
                    ['=ARRAYTOTEXT(INDEX(CHOOSE(1,E1:E2),0,0),1)', '{"#REF!",#DIV/0!}'],
                    ['=NPV(0,INDEX(CHOOSE(1,E1:E2),0,0))', '#DIV/0!'],
                    ['=NPV(0,INDEX(CHOOSE(1,E1:E2),1,0))', '#DIV/0!'],
                    // NPV / MIRR / IRR rate-vs-value error precedence consistency
                    ['=IFNA(MIRR({#DIV/0!,"abc",-100,120},NA(),0.1),99)', 99],
                    ['=IFNA(MIRR({#DIV/0!,"#REF!",-100,120},NA(),0.1),99)', 99],
                    ['=NPV("abc",1/0)', '#VALUE!'],
                    ['=NPV("#REF!",1/0)', '#VALUE!'],
                    ['=MIRR(NA(),"abc",0.1)', '#DIV/0!'],
                    ['=MIRR(NA(),"#REF!",0.1)', '#DIV/0!'],
                    ['=ROUND(IRR({"abc",-100,120}),6)', 0.2],
                    ['=ROUND(IRR({"#REF!",-100,120}),6)', 0.2],
                    // CHOOSE range mask in VAL/ARR & indexReference multi-element area_num & LOGEST zero-Y
                    ['=CHOOSE({1,2},E1:E2,F1:F2)&"x"', $isArr ? [['#REF!x', '#DIV/0!']] : '#REF!x'],
                    ['=OFFSET(INDEX(B1:B2,1,1,{1,2}),1,0)', $isArr ? null : 0],
                    ['=IFERROR(LOGEST({0;1;2},{1;2;3}),99)', 99],
                    ['=LOGEST({0;1;2},{1;2;3})', '#NUM!'],
                ];
                $r = 1;
                foreach ($cases as [$formula, $expected]) {
                    $coord = 'T' . $r;
                    $sheet->setCellValue($coord, $formula);
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($context)");
                    $r += 4;
                }

                // Overflow/underflow-safe scale-normalized RSQ & CORREL
                $scaleFormulas = [
                    '=RSQ({1E80;2E80},{1E80;2E80})',
                    '=RSQ({1E-90;2E-90},{1E-90;2E-90})',
                    '=RSQ({1E200;2E200},{1E200;2E200})',
                    '=RSQ({1E-200;2E-200},{1E-200;2E-200})',
                    '=CORREL({1E100;2E100;3E100},{1E100;2E100;3E100})',
                    '=CORREL({1E-100;2E-100;3E-100},{1E-100;2E-100;3E-100})',
                ];
                foreach ($scaleFormulas as $idx => $formula) {
                    $coord = 'W' . ($idx + 1);
                    $sheet->setCellValue($coord, $formula);
                    self::assertEqualsWithDelta(1.0, $sheet->getCell($coord)->getCalculatedValue(), 1E-12, "$formula ($context)");
                }

                // Vertical spill direction & TYPE_ERROR on INDEX(E1:E2,{1;2},1) in ARR mode
                if ($isArr) {
                    $sheet->setCellValue('M1', '=INDEX(E1:E2,{1;2},1)');
                    self::assertSame([['#REF!'], ['#DIV/0!']], $sheet->getCell('M1')->getCalculatedValue(), "M1 spill ($context)");
                    self::assertSame('#DIV/0!', $sheet->getCell('M2')->getValue(), "M2 value ($context)");
                    self::assertSame(DataType::TYPE_ERROR, $sheet->getCell('M2')->getDataType(), "M2 type ($context)");
                    self::assertNull($sheet->getCell('N1')->getValue(), "N1 untouched ($context)");

                    // Flat 1D CHOOSE selector broadcast as N×1 column in INDEX
                    $sheet->setCellValue('O1', '=INDEX(F1:F2,CHOOSE(1,{1;2}),{1,1})');
                    self::assertSame([['#DIV/0!', '#DIV/0!'], ['#REF!', '#REF!']], $sheet->getCell('O1')->getCalculatedValue(), "O1 spill ($context)");
                    self::assertSame(DataType::TYPE_ERROR, $sheet->getCell('P1')->getDataType(), "P1 type ($context)");
                    self::assertSame(DataType::TYPE_STRING, $sheet->getCell('O2')->getDataType(), "O2 type ($context)");
                    self::assertSame(DataType::TYPE_STRING, $sheet->getCell('P2')->getDataType(), "P2 type ($context)");
                }

                $spreadsheet->disconnectWorksheets();
            }
        }
    }

    public function testRound17Regressions(): void
    {
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $isArr = $arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY;
            foreach ([true, false] as $prune) {
                $spreadsheet = new Spreadsheet();
                $sheet = $spreadsheet->getActiveSheet();
                $sheet->setCellValue('B1', 10);
                $sheet->setCellValue('B2', 20);
                $sheet->setCellValue('B3', 30);
                $sheet->setCellValueExplicit('E1', '#REF!', DataType::TYPE_STRING);
                $sheet->setCellValue('E2', '=1/0');
                $sheet->setCellValue('F1', '=1/0');
                $sheet->setCellValueExplicit('F2', '#REF!', DataType::TYPE_STRING);
                $sheet->setCellValue('G1', 'Val');
                $sheet->setCellValue('G2', 10);

                $calculation = Calculation::getInstance($spreadsheet);
                $calculation->setInstanceArrayReturnType($arrayMode);
                $calculation->setBranchPruningEnabled($prune);
                $context = "$arrayMode / prune=" . ($prune ? 'true' : 'false');

                $cases = [
                    // Range-consuming conditional functions propagate genuine errors & keep pruning parity
                    ['=IF(FALSE,SUMIF(IF("bad",B1:B2,B1:B2),">0"),99)', 99],
                    ['=IF(FALSE,COUNTIF(IF("bad",B1:B2,B1:B2),">0"),99)', 99],
                    ['=IF(FALSE,AVERAGEIF(IF("bad",B1:B2,B1:B2),">0"),99)', 99],
                    ['=IF(FALSE,COUNTBLANK(IF("bad",B1:B2,B1:B2)),99)', 99],
                    ['=SUMIF(IF("bad",B1:B2,B1:B2),">0")', '#VALUE!'],
                    ['=COUNTBLANK(IF("bad",B1:B2,B1:B2))', '#VALUE!'],
                    // Compound database unmatched wildcard criteria preserve enclosing parens
                    ['=DSUM({"A";10},1,{"B";">0";"*x*"})', 0.0],
                    ['=DSUM(G1:G2,1,{"A";"*x*";"*y*"})', 0.0],
                    ['=DSUM({"B";10},1,{"B","A";">0","*x*"})', 0.0],
                    ['=DSUM({"B";10},1,{"B","A";">0","<>*x*";">0","*y*"})', 0.0],
                    ['=IF(FALSE,DSUM(G1:G2,1,{"A";"*x*";"*y*"}),99)', 99],
                    // INDEX quoted-error provenance (1D CHOOSE selector, scalar matrix with array selector, full slices, omitted col)
                    ['=IF(INDEX(E1,{1},1),1,2)', '#VALUE!'],
                    ['=INDEX(E1,{1},1)&"x"', '#REF!x'],
                    ['=INDEX(E1:F2,1,A1:A2)&"x"', $isArr ? [['#REF!x'], ['#REF!x']] : '#REF!x'],
                    ['=INDEX(E1:E2,0,A1:A2)&"x"', $isArr ? [['#REF!x'], ['#REF!x']] : '#REF!x'],
                    ['=INDEX(E1:F2,{1;2},0)&"x"', $isArr ? [['#REF!x'], ['#DIV/0!']] : '#REF!x'],
                    ['=INDEX(E1:F2,0,{1,2})&"x"', $isArr ? [['#REF!x', '#DIV/0!']] : '#REF!x'],
                    ['=INDEX(B1:B2,{1;2})', $isArr ? [[10], [20]] : 10],
                    ['=IF(FALSE,ARRAYTOTEXT(INDEX(E1:E2,{1;2}),1),99)', 99],
                    ['=ARRAYTOTEXT(INDEX(E1:E2,{1;2}),1)', '{"#REF!";#DIV/0!}'],
                    // LOOKUP flat 1D vector & string column increment (PHP 8.6)
                    ['=IF(FALSE,LOOKUP(10,IF("FALSE",B1:B2,CHOOSE(1,B1:B2))),99)', 99],
                    ['=IF(FALSE,LOOKUP(10,IF("FALSE",B1:B2,B1:B3)),99)', 99],
                    ['=LOOKUP(10,CHOOSE(1,B1:B3))', 10],
                    ['=LOOKUP(10,B1:B3)', 10],
                    // IRR / MIRR genuine error propagation & ignored text not consuming a period
                    ['=IFNA(IRR({-100,#N/A,120}),99)', 99],
                    ['=IRR({#DIV/0!,-100,120})', '#DIV/0!'],
                    ['=IRR(E1:E2)', '#DIV/0!'],
                    ['=IRR({-100,120},NA())', '#N/A'],
                    ['=IRR({-100,120},1/0)', '#DIV/0!'],
                    ['=IRR(1/0)', '#DIV/0!'],
                    ['=IFNA(IRR({#DIV/0!,"abc",-100,120},NA()),99)', 99],
                    ['=IFNA(IRR({#DIV/0!,"#REF!",-100,120},NA()),99)', 99],
                    ['=ROUND(IRR({-100,"#REF!",120}),6)', 0.2],
                    ['=ROUND(MIRR({-100,"#REF!",120},0,0),6)', 0.2],
                    // BestFit $const=FALSE scaling and residual underflow
                    ['=RSQ({0;0;3E-162;0;0},{1;2;3;4;5})', 0.0],
                    ['=CORREL({0;0;3E-162;0;0},{1;2;3;4;5})', 0.0],
                    ['=TREND({1E200;2E200},{1E200;2E200},,FALSE)', $isArr ? [[1E200], [2E200]] : 1E200],
                    ['=TREND({1E-200;2E-200},{1E-200;2E-200},,FALSE)', $isArr ? [[1E-200], [2E-200]] : 1E-200],
                    ['=LINEST({1E200;2E200},{1E200;2E200},FALSE)', $isArr ? [1.0, 0.0] : 1.0],
                    ['=LINEST({1E-200;2E-200},{1E-200;2E-200},FALSE)', $isArr ? [1.0, 0.0] : 1.0],
                    // PHP 8.6 float-to-int overflow guards
                    ['=IF(FALSE,TRUNC(3.1,IF("FALSE",1,1E30)),99)', 99],
                    ['=IF(FALSE,ROUND(3.1,IF("FALSE",1,1E30)),99)', 99],
                    ['=IF(FALSE,RANDARRAY(IF("FALSE",1,1E30),1),99)', 99],
                    ['=IF(FALSE,CHOOSE(IF("FALSE",1,1E30),1),99)', 99],
                    ['=IF(FALSE,PMT(0.1,IF("FALSE",1,1E30),1000),99)', 99],
                ];
                $r = 1;
                foreach ($cases as [$formula, $expected]) {
                    $coord = 'T' . $r;
                    $sheet->setCellValue($coord, $formula);
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($context)");
                    $r += 3;
                }

                $sheet->setCellValue('Z1', '=SLOPE({1E-200;2E-200},{1E-150;2E-150})');
                self::assertEqualsWithDelta(1E-50, $sheet->getCell('Z1')->getCalculatedValue(), 1E-62, "SLOPE underflow ($context)");

                $spreadsheet->disconnectWorksheets();
            }
        }
    }
}
