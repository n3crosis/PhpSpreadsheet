<?php

declare(strict_types=1);

namespace PhpOffice\PhpSpreadsheetTests\Calculation\Functions\MathTrig;

use PhpOffice\PhpSpreadsheet\Calculation\Calculation;
use PhpOffice\PhpSpreadsheet\Calculation\Engine\ArrayArgumentHelper;
use PhpOffice\PhpSpreadsheet\Calculation\Functions;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ExcelError;
use PhpOffice\PhpSpreadsheet\Calculation\MathTrig\Sum;
use PhpOffice\PhpSpreadsheet\Cell\DataType;
use PhpOffice\PhpSpreadsheet\NamedFormula;
use PhpOffice\PhpSpreadsheet\NamedRange;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Worksheet\Table;
use PHPUnit\Framework\Attributes\DataProvider;

class SumTest extends AllSetupTeardown
{
    #[DataProvider('providerSUM')]
    public function testSUM(mixed $expectedResult, mixed ...$args): void
    {
        $this->setArrayAsValue();
        $sheet = $this->getSheet();
        $row = 0;
        foreach ($args as $arg) {
            ++$row;
            $sheet->getCell("A$row")->setValue($arg);
        }
        $sheet->getCell('B1')->setValue("=SUM(A1:A$row)");
        $result = $sheet->getCell('B1')->getCalculatedValue();
        self::assertEqualsWithDelta($expectedResult, $result, 1E-12);
    }

    public static function providerSUM(): array
    {
        return require 'tests/data/Calculation/MathTrig/SUM.php';
    }

    #[DataProvider('providerSUMLiterals')]
    public function testSUMLiterals(mixed $expectedResult, string $args): void
    {
        $sheet = $this->getSheet();
        $sheet->getCell('B1')->setValue("=SUM($args)");
        $result = $sheet->getCell('B1')->getCalculatedValue();
        self::assertEqualsWithDelta($expectedResult, $result, 1E-12);
    }

    public static function providerSUMLiterals(): array
    {
        return require 'tests/data/Calculation/MathTrig/SUMLITERALS.php';
    }

    #[DataProvider('providerSUMCellArguments')]
    public function testSUMCellArguments(mixed $expectedResult, string $formula, string $arrayReturnType): void
    {
        $spreadsheet = $this->getSpreadsheet();
        Calculation::getInstance($spreadsheet)->setInstanceArrayReturnType($arrayReturnType);
        $sheet = $this->getSheet();
        $sheet->getCell('A1')->setValue('N/A');
        $sheet->getCell('A2')->setValue(5);
        $sheet->getCell('A3')->setValue(7);
        $sheet->getCell('A4')->setValueExplicit('10', DataType::TYPE_STRING);
        $sheet->getCell('A5')->setValue(true);
        $sheet->getCell('A6')->setValue(false);
        $sheet->getCell('A7')->setValue('=1/0');
        $sheet->getCell('A8')->setValue('="10"');
        $other = $spreadsheet->createSheet();
        $other->setTitle('Other');
        $other->getCell('A1')->setValue('text');
        $sheet->getCell('B1')->setValue($formula);
        self::assertSame($expectedResult, $sheet->getCell('B1')->getCalculatedValue());
    }

    public static function providerSUMCellArguments(): array
    {
        $formulas = [
            'text in a single-cell reference is ignored' => [5, '=SUM(A1,A2)'],
            'text in the only argument is ignored' => [0, '=SUM(A1)'],
            'numeric text in a single-cell reference is ignored' => [0, '=SUM(A4)'],
            'formula-returned numeric text in a single-cell reference is ignored' => [0, '=SUM(A8)'],
            'numeric text cell paired with number is ignored' => [5, '=SUM(A2,A4)'],
            'boolean TRUE in a single-cell reference is ignored' => [0, '=SUM(A5)'],
            'boolean TRUE cell paired with number is ignored' => [5, '=SUM(A2,A5)'],
            'text in a reference to another sheet is ignored' => [12, '=SUM(Other!A1,A2,A3)'],
            'text, numeric text, and booleans in a range are ignored' => [12, '=SUM(A1:A6)'],
            'mixed cell numeric text and literal numeric text and boolean' => [11, '=SUM(A4,"10",TRUE)'],
            'inline array constant ignores text and booleans' => [5, '=SUM({5,"10",TRUE})'],
            'single-element inline text array is ignored' => [0, '=SUM({"5"})'],
            'nonexistent single-cell reference yields 0' => [0, '=SUM(Z99)'],
            'scalar comparison expression coerces boolean' => [1, '=SUM(A2>0)'],
            'scalar comparison expression with number' => [6, '=SUM(5,A2>0)'],
            'unary negation comparison coerces boolean' => [1, '=SUM((-A2)<0)'],
            'unary negation concatenation coerces number' => [-5, '=SUM((-A2)&"")'],
            'unary percent concatenation coerces number' => [0.05, '=SUM((A2%)&"")'],
            'scalar concatenation expression coerces numeric text' => [5, '=SUM(A2&"")'],
            'scalar TEXT() expression coerces numeric text' => [5, '=SUM(TEXT(A2,"0"))'],
            'scalar ISNUMBER() expression coerces boolean' => [1, '=SUM(ISNUMBER(A2))'],
            'scalar IF returning single-cell ref concatenated with empty string coerces' => [5, '=SUM(IF(TRUE,A2,0)&"")'],
            'scalar IF returning numeric text coerces' => [5, '=SUM(IF(A2>0,"5","6"))'],
            'IF returning numeric-text cell ref is ignored' => [0, '=SUM(IF(TRUE,A4,0))'],
            'TRANSPOSE of single text array stays array and is ignored' => [0, '=SUM(TRANSPOSE({"abc"}))'],
            'INDEX returning single numeric-text cell ref is ignored' => [0, '=SUM(INDEX(A4:A5,1,1))'],
            'INDEX with integral float row index is ignored' => [0, '=SUM(INDEX(A4:A5,1.0,1))'],
            'INDEX with numeric-string row index is ignored' => [0, '=SUM(INDEX(A4:A5,"1",1))'],
            'INDEX returning single-column slice is ignored' => [0, '=SUM(INDEX(A4:A5,1))'],
            'error in a single-cell reference propagates' => [ExcelError::DIV0(), '=SUM(A7)'],
            'error in a range propagates' => [ExcelError::DIV0(), '=SUM(A1:A7)'],
            'text typed as an argument is an error' => [ExcelError::VALUE(), '=SUM("N/A",A2)'],
        ];
        $cases = [];
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayReturnType) {
            foreach ($formulas as $name => [$expectedResult, $formula]) {
                $cases["$name, $arrayReturnType"] = [$expectedResult, $formula, $arrayReturnType];
            }
        }

        return $cases;
    }

    #[DataProvider('providerSUMWITHINDEXMATCH')]
    public function testSumWithIndexMatch(mixed $expectedResult, string $formula): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $this->setArrayAsValue();
        $sheet1 = $spreadsheet->getActiveSheet();
        $sheet1->setTitle('Formula');
        $sheet1->fromArray(
            [
                ['Number', 'Formula'],
                [83, $formula],
            ]
        );
        $sheet2 = $spreadsheet->createSheet();
        $sheet2->setTitle('Lookup');
        $sheet2->fromArray(
            [
                ['Lookup', 'Match'],
                [83, 16],
            ]
        );
        self::assertSame($expectedResult, $sheet1->getCell('B2')->getCalculatedValue());
    }

    public static function providerSUMWITHINDEXMATCH(): array
    {
        return require 'tests/data/Calculation/MathTrig/SUMWITHINDEXMATCH.php';
    }

    public function testSumWithIndexMatchMoved(): void
    {
        $spreadsheet = new Spreadsheet();
        $sheet1 = $spreadsheet->getActiveSheet();
        $sheet1->setTitle('Formula');
        $sheet1->getCell('G5')->setValue('Number');
        $sheet1->getCell('H5')->setValue('Formula');
        $sheet1->getCell('G6')->setValue(83);
        $sheet1->getCell('H6')->setValue('=SUM(4 * INDEX(Lookup!D4:D6, MATCH(G6, Lookup!C4:C6, 0)))');
        $sheet2 = $spreadsheet->createSheet();
        $sheet2->setTitle('Lookup');
        $sheet2->getCell('C3')->setValue('Lookup');
        $sheet2->getCell('D3')->setValue('Match');
        $sheet2->getCell('C4')->setValue(82);
        $sheet2->getCell('D4')->setValue(15);
        $sheet2->getCell('C5')->setValue(83);
        $sheet2->getCell('D5')->setValue(16);
        $sheet2->getCell('C6')->setValue(84);
        $sheet2->getCell('D6')->setValue(17);
        self::assertSame(64, $sheet1->getCell('H6')->getCalculatedValue());
        $spreadsheet->disconnectWorksheets();
    }

    public function testSumOpenOfficeBooleansAndDeepArrays(): void
    {
        self::assertSame(5, Sum::sumErroringStrings([[[2, 3]]]));

        $previousMode = Functions::getCompatibilityMode();

        try {
            Functions::setCompatibilityMode(Functions::COMPATIBILITY_OPENOFFICE);
            $sheet = $this->getSheet();
            $sheet->getCell('D1')->setValue(true);
            $sheet->getCell('D2')->setValue(5);
            $sheet->getCell('E1')->setValue('=SUM(D1:D2)');
            $sheet->getCell('E2')->setValue('=SUM(D1)');
            self::assertSame(6, $sheet->getCell('E1')->getCalculatedValue());
            self::assertSame(1, $sheet->getCell('E2')->getCalculatedValue());
        } finally {
            Functions::setCompatibilityMode($previousMode);
        }
    }

    public function testSumDefinedNameAndStructuredReference(): void
    {
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $previousMode = Calculation::getArrayReturnType();
            Calculation::setArrayReturnType($arrayMode);

            try {
                $spreadsheet = new Spreadsheet();
                $sheet = $spreadsheet->getActiveSheet();
                $sheet->setCellValue('A1', 'Data');
                $sheet->setCellValue('B1', 'Out');
                $sheet->setCellValueExplicit('A2', '10', DataType::TYPE_STRING);
                $sheet->addTable(new Table('A1:B2', 'SumTable'));
                $spreadsheet->addNamedRange(new NamedRange('SumTextRef', $sheet, '$A$2'));
                $spreadsheet->addNamedRange(new NamedRange('SumNumRef', $sheet, '$D$2'));
                $spreadsheet->addNamedRange(new NamedRange('SumDataRange', $sheet, '$A$2:$A$3'));
                $spreadsheet->addNamedFormula(new NamedFormula('SumScalarText', $sheet, '=$D$2&""'));
                $sheet->setCellValue('A3', 5);
                $sheet->setCellValue('D2', 5);
                $sheet->setCellValue('B2', '=SUM(SumTable[@Data],5)');
                $sheet->setCellValue('C2', '=SUM(SumTextRef)');
                $sheet->setCellValue('E2', '=SUM(SumScalarText)');
                $sheet->setCellValue('F2', '=MAX(3,TRANSPOSE({"10"}))');
                $sheet->setCellValue('G2', '=SUM(IF(TRUE,SumScalarText,"3"))');
                $sheet->setCellValue('H2', '=SUM(IF(TRUE,SumTextRef,"3"))');
                $sheet->setCellValue('I2', '=SUM(INDEX(SumDataRange,1,1))');
                $sheet->setCellValue('J2', '=SUM(TEXT(SumNumRef,"0"))');
                $sheet->setCellValue('K2', '=SUM(ISNUMBER(SumNumRef))');
                $sheet->setCellValue('A4', 1);
                $sheet->setCellValue('A5', 2);
                $sheet->setCellValue('A6', '');
                $sheet->setCellValue('A7', 'hello "world"');
                $sheet->setCellValue('A8', 99.99);
                $sheet->setCellValue('A9', '=1/0');
                $sheet->setCellValue('A10', '=NA()');
                $sheet->setCellValue('O2', '=SUM(INDEX(A2:A3,A4,1)&"")');
                $sheet->setCellValue('P2', '=SUM(INDEX(A2:A3,A4,1))');
                $sheet->setCellValue('Q2', '=SUM(TEXTJOIN(A6,TRUE,A3,A2))');
                $sheet->setCellValue('R2', '=SUM(IFERROR(A2,A2:A3))');
                $sheet->setCellValue('S2', '=SUM(CHOOSE(A5,A2:A3,"6"))');
                $sheet->setCellValue('U2', '=A8&""');
                $sheet->setCellValue('V2', '=SUM(CHOOSE(1,A3,0)>0)');
                $sheet->setCellValue('W2', '=SUM(CHOOSE(1,A3,0)&"")');
                $sheet->setCellValue('X2', '=SUM(IFERROR(A9,A2))');
                $sheet->setCellValue('Y2', '=SUM(IFNA(A10,A2))');
                self::assertSame(5, $sheet->getCell('B2')->getCalculatedValue(), "structured ref ($arrayMode)");
                self::assertSame(0, $sheet->getCell('C2')->getCalculatedValue(), "named range ($arrayMode)");
                self::assertSame(5, $sheet->getCell('E2')->getCalculatedValue(), "named scalar formula ($arrayMode)");
                self::assertSame(3, $sheet->getCell('F2')->getCalculatedValue(), "MAX(TRANSPOSE) ($arrayMode)");
                self::assertSame(5, $sheet->getCell('G2')->getCalculatedValue(), "IF returning named formula ($arrayMode)");
                self::assertSame(0, $sheet->getCell('H2')->getCalculatedValue(), "IF returning named range ($arrayMode)");
                self::assertSame(0, $sheet->getCell('I2')->getCalculatedValue(), "INDEX over named range ($arrayMode)");
                self::assertSame(5, $sheet->getCell('J2')->getCalculatedValue(), "TEXT over named range ($arrayMode)");
                self::assertSame(1, $sheet->getCell('K2')->getCalculatedValue(), "ISNUMBER over named range ($arrayMode)");
                self::assertSame(10, $sheet->getCell('O2')->getCalculatedValue(), "INDEX with cell index concatenated ($arrayMode)");
                self::assertSame(0, $sheet->getCell('P2')->getCalculatedValue(), "INDEX with cell index preserves ref origin ($arrayMode)");
                self::assertSame(510, $sheet->getCell('Q2')->getCalculatedValue(), "TEXTJOIN single-cell delimiter ($arrayMode)");
                self::assertSame(10, $sheet->getCell('R2')->getCalculatedValue(), "IFERROR single-cell text ($arrayMode)");
                self::assertSame(6, $sheet->getCell('S2')->getCalculatedValue(), "CHOOSE single-cell index ($arrayMode)");
                self::assertSame('99.99', $sheet->getCell('U2')->getCalculatedValue(), "concat float lessFloatPrecision ($arrayMode)");
                self::assertSame(1, $sheet->getCell('V2')->getCalculatedValue(), "CHOOSE single-cell comparison ($arrayMode)");
                self::assertSame(5, $sheet->getCell('W2')->getCalculatedValue(), "CHOOSE single-cell concat ($arrayMode)");
                self::assertSame(10, $sheet->getCell('X2')->getCalculatedValue(), "IFERROR fallback single-cell text ($arrayMode)");
                self::assertSame(10, $sheet->getCell('Y2')->getCalculatedValue(), "IFNA fallback single-cell text ($arrayMode)");
                if ($arrayMode === Calculation::RETURN_ARRAY_AS_VALUE) {
                    $sheet->setCellValue('L2', '=VLOOKUP(5,D2,1,FALSE)');
                    $sheet->setCellValue('M2', '=HLOOKUP(5,D2,1,FALSE)');
                    $sheet->setCellValue('N2', '=COUNTIF(IF(TRUE,D2,0),5)');
                    $sheet->setCellValue('T2', '=A7&{"x","y"}');
                    self::assertSame(5, $sheet->getCell('L2')->getCalculatedValue(), 'VLOOKUP single cell (value)');
                    self::assertSame(5, $sheet->getCell('M2')->getCalculatedValue(), 'HLOOKUP single cell (value)');
                    self::assertSame(1, $sheet->getCell('N2')->getCalculatedValue(), 'COUNTIF(IF) single cell (value)');
                    self::assertSame('hello "world"x', $sheet->getCell('T2')->getCalculatedValue(), 'concat array preserves quotes (value)');
                }
                $spreadsheet->disconnectWorksheets();
            } finally {
                Calculation::setArrayReturnType($previousMode);
            }
        }
    }

    public function testSingleCellRangeOperatorsNestedLookupsAndConcatenate(): void
    {
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $previousMode = Calculation::getArrayReturnType();
            Calculation::setArrayReturnType($arrayMode);

            try {
                $spreadsheet = new Spreadsheet();
                $sheet = $spreadsheet->getActiveSheet();
                $sheet->setCellValue('A1', 5);
                $sheet->setCellValue('A2', 7);
                $sheet->setCellValue('B1', 1);
                $sheet->setCellValueExplicit('C1', 'a""b', DataType::TYPE_STRING);
                $sheet->setCellValueExplicit('C2', '"3"', DataType::TYPE_STRING);
                $sheet->setCellValueExplicit('E1', '10', DataType::TYPE_STRING);
                $sheet->setCellValueExplicit('E2', 'abc', DataType::TYPE_STRING);
                $sheet->setCellValue('D1', true);
                $sheet->setCellValueExplicit('F1', 'Hdr', DataType::TYPE_STRING);
                $sheet->setCellValueExplicit('F2', '10', DataType::TYPE_STRING);
                $sheet->addTable(new Table('F1:F2', 'TinySumTable'));
                $spreadsheet->addNamedRange(new NamedRange('SingleTextRange', $sheet, '$E$1:$E$1'));

                $sheet->setCellValue('G1', '=SUM(CONCATENATE(A1,"0"))');
                $sheet->setCellValue('G2', '=PRODUCT(2,CONCATENATE(A1,"0"))');
                $sheet->setCellValue('G3', '=GEOMEAN(2,CONCATENATE(A1,"0"))');
                $sheet->setCellValue('G4', '=SUM(SWITCH(1,1,E1))');
                $sheet->setCellValue('G6', '=-C2');
                $sheet->setCellValue('G7', '=C2%');
                $sheet->setCellValue('G8', '=SUM(IF(D1,E1:E1,0))');
                $sheet->setCellValue('G9', '=SUM(IF(D1,E2:E2,0))');
                $sheet->setCellValue('G10', '=SUM(IF(D1,SingleTextRange,0))');
                $sheet->setCellValue('G11', '=SUM(IF(D1,TinySumTable,0))');
                $sheet->setCellValue('G12', '=SUM(IF(TRUE,{"abc"},0))');
                $sheet->setCellValue('G13', '=SUM(IFERROR(1/0,{"abc"}))');
                $sheet->setCellValue('G14', '=SUM(IFERROR(1/0,E1:E1))');
                $sheet->setCellValue('G15', '=SUM(TEXT(A1:A1,"0"))');
                $sheet->setCellValue('H1', '=FILTER(A1:A1,B1:B1>0)');
                $sheet->setCellValue('H2', '=ROWS(A1:A1>0)');
                $sheet->setCellValue('H3', '=ROWS(A1:A1&"")');
                $sheet->setCellValue('H4', '=ROWS(-A1:A1)');
                $sheet->setCellValue('H5', '=ROWS((A1:A1)%)');
                $sheet->setCellValue('H6', '=FILTER(A1:A1,ISNUMBER(B1:B1))');
                $sheet->setCellValue('H7', '=ROWS(ISNUMBER(B1:B1))');
                $sheet->setCellValue('H8', '=ROWS(TEXT(B1:B1,"0"))');
                $sheet->setCellValue('H9', '=ROWS(IFERROR(1/0,E1:E1))');

                self::assertSame(50, $sheet->getCell('G1')->getCalculatedValue(), "SUM(CONCATENATE) ($arrayMode)");
                self::assertSame(100.0, $sheet->getCell('G2')->getCalculatedValue(), "PRODUCT(CONCATENATE) ($arrayMode)");
                self::assertEqualsWithDelta(10.0, $sheet->getCell('G3')->getCalculatedValue(), 1E-12, "GEOMEAN(CONCATENATE) ($arrayMode)");
                self::assertSame(10, $sheet->getCell('G4')->getCalculatedValue(), "SUM(SWITCH) ($arrayMode)");
                self::assertSame('#VALUE!', $sheet->getCell('G6')->getCalculatedValue(), "unary minus quoted cell ($arrayMode)");
                self::assertSame('#VALUE!', $sheet->getCell('G7')->getCalculatedValue(), "unary percent quoted cell ($arrayMode)");
                self::assertSame(0, $sheet->getCell('G8')->getCalculatedValue(), "SUM(IF degenerate 1x1 text range) ($arrayMode)");
                self::assertSame(0, $sheet->getCell('G9')->getCalculatedValue(), "SUM(IF degenerate 1x1 alpha range) ($arrayMode)");
                self::assertSame(0, $sheet->getCell('G10')->getCalculatedValue(), "SUM(IF 1x1 named range) ($arrayMode)");
                self::assertSame(0, $sheet->getCell('G11')->getCalculatedValue(), "SUM(IF 1-row table) ($arrayMode)");
                self::assertSame(0, $sheet->getCell('G12')->getCalculatedValue(), "SUM(IF matrix literal) ($arrayMode)");
                self::assertSame(0, $sheet->getCell('G13')->getCalculatedValue(), "SUM(IFERROR matrix literal) ($arrayMode)");
                self::assertSame(0, $sheet->getCell('G14')->getCalculatedValue(), "SUM(IFERROR 1x1 range) ($arrayMode)");
                self::assertSame(0, $sheet->getCell('G15')->getCalculatedValue(), "SUM(TEXT 1x1 range) ($arrayMode)");

                $expectedFilter = ($arrayMode === Calculation::RETURN_ARRAY_AS_VALUE) ? 5 : [[5]];
                self::assertSame($expectedFilter, $sheet->getCell('H1')->getCalculatedValue(), "FILTER 1x1 comparison ($arrayMode)");
                self::assertSame(1, $sheet->getCell('H2')->getCalculatedValue(), "ROWS 1x1 comparison ($arrayMode)");
                self::assertSame(1, $sheet->getCell('H3')->getCalculatedValue(), "ROWS 1x1 concat ($arrayMode)");
                self::assertSame(1, $sheet->getCell('H4')->getCalculatedValue(), "ROWS 1x1 unary minus ($arrayMode)");
                self::assertSame(1, $sheet->getCell('H5')->getCalculatedValue(), "ROWS 1x1 unary percent ($arrayMode)");
                self::assertSame($expectedFilter, $sheet->getCell('H6')->getCalculatedValue(), "FILTER 1x1 ISNUMBER ($arrayMode)");
                self::assertSame(1, $sheet->getCell('H7')->getCalculatedValue(), "ROWS 1x1 ISNUMBER ($arrayMode)");
                self::assertSame(1, $sheet->getCell('H8')->getCalculatedValue(), "ROWS 1x1 TEXT ($arrayMode)");
                self::assertSame(1, $sheet->getCell('H9')->getCalculatedValue(), "ROWS 1x1 IFERROR ($arrayMode)");

                if ($arrayMode === Calculation::RETURN_ARRAY_AS_VALUE) {
                    $sheet->setCellValue('I1', '=INDEX(CHOOSE(B1,A1,A2),1,1)');
                    $sheet->setCellValue('I2', '=VLOOKUP(5,CHOOSE(B1,A1,A2),1,FALSE)');
                    $sheet->setCellValue('I3', '=HLOOKUP(5,INDEX(A1:A2,B1,1),1,FALSE)');
                    $sheet->setCellValue('I4', '=ROWS(INDEX(A1:A2,B1,1))');
                    $sheet->setCellValue('I5', '=COUNTIF(IF(B1,A1,A2),5)');
                    $sheet->setCellValue('I6', '=SUMIF(CHOOSE(B1,A1,A2),5)');
                    $sheet->setCellValue('I7', '="x"&C1&"y"');
                    self::assertSame(5, $sheet->getCell('I1')->getCalculatedValue(), 'INDEX(CHOOSE) (value)');
                    self::assertSame(5, $sheet->getCell('I2')->getCalculatedValue(), 'VLOOKUP(CHOOSE) (value)');
                    self::assertSame(5, $sheet->getCell('I3')->getCalculatedValue(), 'HLOOKUP(INDEX) (value)');
                    self::assertSame(1, $sheet->getCell('I4')->getCalculatedValue(), 'ROWS(INDEX) (value)');
                    self::assertSame(1, $sheet->getCell('I5')->getCalculatedValue(), 'COUNTIF(IF) (value)');
                    self::assertSame(5.0, $sheet->getCell('I6')->getCalculatedValue(), 'SUMIF(CHOOSE) (value)');
                    self::assertSame('xa""by', $sheet->getCell('I7')->getCalculatedValue(), 'concat preserves cell quotes (value)');
                } else {
                    $sheet->setCellValue('J1', '=A1:A1&""');
                    $sheet->setCellValue('J2', '=-A1:A1');
                    $sheet->setCellValue('J3', '=(A1:A1)%');
                    $sheet->setCellValue('J4', '=UNIQUE(A1:A1&"")');
                    self::assertSame([['5']], $sheet->getCell('J1')->getCalculatedValue(), '1x1 range concat (array)');
                    self::assertSame([[-5]], $sheet->getCell('J2')->getCalculatedValue(), '1x1 range negate (array)');
                    self::assertSame([[0.05]], $sheet->getCell('J3')->getCalculatedValue(), '1x1 range percent (array)');
                    self::assertSame(['5'], $sheet->getCell('J4')->getCalculatedValue(), 'UNIQUE 1x1 concat (array)');
                }

                $spreadsheet->disconnectWorksheets();
            } finally {
                Calculation::setArrayReturnType($previousMode);
            }
        }
    }

    public function testScalarLookupMatrixInferenceOffsetIndirectNamedFormulasAndOperators(): void
    {
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $previousMode = Calculation::getArrayReturnType();
            Calculation::setArrayReturnType($arrayMode);

            try {
                $spreadsheet = new Spreadsheet();
                $sheet = $spreadsheet->getActiveSheet();
                $sheet->setCellValue('A1', 2);
                $sheet->setCellValue('A2', 3);
                $sheet->setCellValueExplicit('B1', '10', DataType::TYPE_STRING);
                $sheet->setCellValueExplicit('B2', 'abc', DataType::TYPE_STRING);
                $sheet->setCellValue('C1', true);
                $sheet->setCellValue('C2', '');
                $sheet->setCellValue('D1', 1);
                $sheet->setCellValue('E1', 2);
                $sheet->setCellValue('E2', 10);
                $sheet->setCellValueExplicit('E3', '10', DataType::TYPE_STRING);
                $sheet->setCellValue('F1', '=1/0');
                $sheet->setCellValue('F2', '=NA()');
                $sheet->setCellValue('G1', 5);

                $spreadsheet->addNamedFormula(new NamedFormula('NF_CellRef', $sheet, '=$B$1'));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_ArrAlpha', $sheet, '={"abc"}'));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_ArrNum', $sheet, '={"10"}'));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_Transpose', $sheet, '=TRANSPOSE({"10"})'));

                $cases = [
                    'J1' => ['=SUM(VLOOKUP(A1,A1:B2,2,FALSE))', 10],
                    'J2' => ['=SUM(VLOOKUP(A2,A1:B2,2,FALSE))', '#VALUE!'],
                    'J3' => ['=SUM(VLOOKUP(A1,A1:C2,3,FALSE))', 1],
                    'J4' => ['=PRODUCT(2,VLOOKUP(A1,A1:B2,2,FALSE))', 20.0],
                    'J5' => ['=SUM(HLOOKUP(A1,E1:E3,3,FALSE))', 10],
                    'J6' => ['=SUM(LOOKUP(A1,A1:A2,B1:B2))', 10],
                    'J7' => ['=SUM(XLOOKUP(999,A1:A2,A1:A2,B1))', 10],
                    'J8' => ['=SUM(INDEX({"10","20"},D1,1))', 10],
                    'J9' => ['=SUM(INDEX({"abc","20"},D1,1))', '#VALUE!'],
                    'J10' => ['=SUM(SWITCH(A1,3,B1:B2,B1))', 10],
                    'J11' => ['=SUM(SWITCH(1,1,B1,2,B1:B2))', 10],
                    'J12' => ['=SUM(IFS(FALSE,B1:B2,TRUE,B1))', 10],
                    'J13' => ['=SUM(TEXTJOIN(C2,TRUE,A1:A2))', 23],
                    'J14' => ['=SUM(ISTEXT(VLOOKUP(A1,A1:B2,2,FALSE)))', 1],
                    'J15' => ['=SUM(TEXT(VLOOKUP(A1,A1:B2,2,FALSE),"0"))', 10],
                    'J16' => ['=SUM(IFERROR(1/0,IF(TRUE,B2:B2,0)),5)', 5],
                    'J17' => ['=SUM(IFNA(NA(),IF(TRUE,B2:B2,0)),5)', 5],
                    'K1' => ['=SUM(OFFSET(B2,0,0),5)', 5],
                    'K2' => ['=SUM(INDIRECT("B2"),5)', 5],
                    'K3' => ['=SUM(INDIRECT("B1"))', 0],
                    'K4' => ['=SUM(OFFSET(B1,0,0))', 0],
                    'K5' => ['=PRODUCT(4,OFFSET(B1,0,0))', 4.0],
                    'K6' => ['=GEOMEAN(4,INDIRECT("B1"))', 4.0],
                    'K7' => ['=SUM({"abc"}&"",5)', 5],
                    'K8' => ['=SUM(B2:B2&"",5)', 5],
                    'K9' => ['=SUM(G1:G1>0)', 0],
                    'K10' => ['=SUM({1}>0)', 0],
                    'K11' => ['=PRODUCT(4,G1:G1<0)', 4.0],
                    'K12' => ['=GEOMEAN(4,G1:G1>0)', 4.0],
                    'K13' => ['=SUM(A1:A1&"")', 0],
                    'L1' => ['=SUM(VSTACK("abc"))', 0],
                    'L2' => ['=SUM(TOCOL("abc"))', 0],
                    'L3' => ['=SUM(TEXTSPLIT("abc",","))', 0],
                    'L4' => ['=SUM(VSTACK(B1))', 0],
                    'L5' => ['=SUM(HSTACK(B1))', 0],
                    'L6' => ['=SUM(IF(C1:C1,"10","20"))', 0],
                    'L7' => ['=SUM(IF({TRUE},"10","20"))', 0],
                    'L8' => ['=SUM(IFERROR(F1:F1,"10"))', 0],
                    'L9' => ['=SUM(IFNA(F2:F2,"10"))', 0],
                    'L10' => ['=SUM(CHOOSE(D1:D1,"10","20"))', 0],
                    'L11' => ['=SUM(IF({TRUE},"abc","20"))', 0],
                    'M1' => ['=SUM(NF_CellRef)', 0],
                    'M2' => ['=SUM(NF_ArrAlpha)', 0],
                    'M3' => ['=SUM(IF(TRUE,NF_ArrAlpha,0))', 0],
                    'M4' => ['=SUM(CHOOSE(1,NF_ArrAlpha,0))', 0],
                    'M5' => ['=SUM(NF_ArrNum)', 0],
                    'M6' => ['=SUM(NF_Transpose)', 0],
                    'M7' => ['=SUBTOTAL(9,B1,G1)', 5],
                    'M8' => ['=ISREF({1,2})', false],
                    'M9' => ['=ISREF(SEQUENCE(2))', false],
                ];
                foreach ($cases as $coord => [$formula]) {
                    $sheet->setCellValue($coord, $formula);
                }
                foreach ($cases as $coord => [$formula, $expected]) {
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($arrayMode)");
                }

                $spreadsheet->disconnectWorksheets();
            } finally {
                Calculation::setArrayReturnType($previousMode);
            }
        }
    }

    public function testRound3IndirectBlankArrayModeExpressionsAliasesSelectorsUnaryAndRelativeOrder(): void
    {
        foreach (['value', 'array', 'instance_array'] as $mode) {
            $previousMode = Calculation::getArrayReturnType();
            Calculation::setArrayReturnType(
                $mode === 'array' ? Calculation::RETURN_ARRAY_AS_ARRAY : Calculation::RETURN_ARRAY_AS_VALUE
            );

            try {
                $spreadsheet = new Spreadsheet();
                $sheet = $spreadsheet->getActiveSheet();
                if ($mode === 'instance_array') {
                    Calculation::getInstance($spreadsheet)->setInstanceArrayReturnType(Calculation::RETURN_ARRAY_AS_ARRAY);
                }

                $sheet->setCellValue('A1', 2);
                $sheet->setCellValue('A2', 3);
                $sheet->setCellValue('B1', 10);
                $sheet->setCellValue('B2', 20);
                $sheet->setCellValue('C1', true);
                $sheet->setCellValue('D1', 1);
                $sheet->setCellValueExplicit('E1', '10', DataType::TYPE_STRING);
                $sheet->setCellValue('G1', 5);
                $sheet->setCellValue('H1', 'Hdr');
                $sheet->setCellValueExplicit('H2', '10', DataType::TYPE_STRING);
                $sheet->addTable(new Table('H1:H2', 'TinyTable'));

                $spreadsheet->addNamedRange(new NamedRange('NR_Text', $sheet, '$E$1'));
                $spreadsheet->addNamedRange(new NamedRange('NR_Range1x1', $sheet, '$E$1:$E$1'));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_ScalarText', $sheet, '=$G$1&""'));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_ArrAlpha', $sheet, '={"abc"}'));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_ArrNum', $sheet, '={"10"}'));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_AliasScalar', $sheet, '=NF_ScalarText'));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_AliasArr', $sheet, '=NF_ArrAlpha'));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_AliasArrNum', $sheet, '=NF_ArrNum'));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_AliasRange', $sheet, '=NR_Text'));

                $cases = [
                    'M1' => ['=INDIRECT(Z99)', '#REF!'],
                    'M2' => ['=IFERROR(INDIRECT(Z99),5)', 5],
                    'M3' => ['=INDIRECT(,)', '#REF!'],
                    'M4' => ['=SUM(INDIRECT("A1")&"")', 2],
                    'M5' => ['=SUM(OFFSET(A1,0,0)>0)', 1],
                    'M6' => ['=PRODUCT(4,INDIRECT("A1")&"")', 8.0],
                    'M7' => ['=GEOMEAN(8,OFFSET(A1,0,0)&"")', 4.0],
                    'M8' => ['=SUM(INDEX({"10";"20"},2))', 20],
                    'M9' => ['=SUM(INDEX(A1:A2,1)>0)', 1],
                    'M10' => ['=SUM(OFFSET(E1,0,0)&"")', 10],
                    'M11' => ['=SUM(INDIRECT("E1")&"")', 10],
                    'M12' => ['=SUM(TEXT(OFFSET(A1,0,0),"0"))', 2],
                    'M13' => ['=SUM(ISNUMBER(INDIRECT("A1")))', 1],
                    'M14' => ['=SUM(IFERROR(1/0,INDIRECT("E1")))', 10],
                    'M15' => ['=SUM(CONCATENATE(INDIRECT("A1"),"0"))', 20],
                    'M16' => ['=SUM(NF_ScalarText)', 5],
                    'M17' => ['=SUM(NF_AliasScalar)', 5],
                    'M18' => ['=SUM(IFERROR(1/0,NF_AliasArr))', 0],
                    'M19' => ['=SUM(IFERROR(1/0,NF_AliasArrNum))', 0],
                    'M20' => ['=SUM(NF_AliasArrNum&"")', 0],
                    'M21' => ['=SUM(NF_AliasRange)', 0],
                    'M22' => ['=SUM(NR_Range1x1&"")', 0],
                    'M23' => ['=SUM(IFERROR(1/0,NR_Range1x1))', 0],
                    'M24' => ['=SUM(IF(TRUE,NR_Range1x1,0)&"")', 0],
                    'M25' => ['=SUM(TinyTable&"")', 0],
                    'M26' => ['=SUM(IFERROR(1/0,TinyTable))', 0],
                    'M27' => ['=ISREF(NR_Text)', true],
                    'M28' => ['=ISREF(NR_Range1x1)', true],
                    'M29' => ['=ISREF(NF_AliasRange)', true],
                    'M30' => ['=SUM(IF({TRUE},TRUE,0))', 0],
                    'M31' => ['=SUM(CHOOSE({1},TRUE,0))', 0],
                    'M32' => ['=PRODUCT(4,IF({TRUE},FALSE,0))', 4.0],
                    'M33' => ['=SUM(IF({TRUE},NF_ScalarText,0))', 0],
                    'M34' => ['=SUM(IF(C1:C1,NF_ScalarText,0))', 0],
                    'M35' => ['=SUM(CHOOSE(D1:D1,NF_ScalarText,0))', 0],
                    'M36' => ['=SUM(IF({TRUE},G1,0)&"")', 0],
                    'M37' => ['=SUM(CHOOSE({1},G1,0)&"")', 0],
                    'M38' => ['=SUM(INDEX(B1:B2,{1},1)&"")', 0],
                    'M39' => ['=SUM(INDEX(B1:B2,D1:D1,1)&"")', 0],
                    'M40' => ['=SUM(INDEX(E1:E1,0)&"")', 0],
                    'M41' => ['=ISREF(IF({TRUE},A1,0))', false],
                    'M42' => ['=ISREF(CHOOSE({1},A1,0))', false],
                    'M43' => ['=ISREF(INDEX(A1:A2,{1},1))', false],
                    'M44' => ['=SUM((-A1:A1)<0)', 0],
                    'M45' => ['=SUM((-A1:A1)&"")', 0],
                    'M46' => ['=SUM(((A1:A1)%)&"")', 0],
                    'M47' => ['=SUM(((A1:A1)%)>0)', 0],
                    'M48' => ['=SUM((-{5})<0)', 0],
                    'M49' => ['=SUM((-{5})&"")', 0],
                    'M50' => ['=SUM(({5}%)&"")', 0],
                    'M51' => ['=SUM(({5}%)>0)', 0],
                    'M52' => ['=SUM((A1:A1+0)&"")', 0],
                    'M53' => ['=SUM(({5}+1)>0)', 0],
                    'M54' => ['=ISREF(-A1:A2)', false],
                    'M55' => ['=ISREF({1,2}+1)', false],
                    'M56' => ['=ISREF(A1:A2+1)', false],
                ];
                foreach ($cases as $coord => [$formula]) {
                    $sheet->setCellValue($coord, $formula);
                }
                foreach ($cases as $coord => [$formula, $expected]) {
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($mode)");
                }
                $spreadsheet->disconnectWorksheets();

                $relSpreadsheet = new Spreadsheet();
                $relSheet = $relSpreadsheet->getActiveSheet();
                if ($mode === 'instance_array') {
                    Calculation::getInstance($relSpreadsheet)->setInstanceArrayReturnType(Calculation::RETURN_ARRAY_AS_ARRAY);
                }
                $relSheet->setCellValue('B1', 1);
                $relSheet->setCellValue('B4', 99);
                $relSheet->getRowDimension(1)->setVisible(false);
                $relSpreadsheet->addNamedRange(new NamedRange('RelLocal', $relSheet, '$B1'));
                $relSheet->setCellValue('D4', '=SUBTOTAL(109,RelLocal,B1:B1)');
                $relSheet->setCellValue('E4', '=SUBTOTAL(109,B1:B1,RelLocal)');
                $relSheet->setCellValue('F4', '=SUM(B1:B1,RelLocal)');
                self::assertSame(99, $relSheet->getCell('D4')->getCalculatedValue(), "SUBTOTAL RelLocal first ($mode)");
                self::assertSame(99, $relSheet->getCell('E4')->getCalculatedValue(), "SUBTOTAL RelLocal second ($mode)");
                self::assertSame(100, $relSheet->getCell('F4')->getCalculatedValue(), "SUM RelLocal second ($mode)");
                $relSpreadsheet->disconnectWorksheets();
            } finally {
                Calculation::setArrayReturnType($previousMode);
            }
        }
    }

    public function testInstanceNamedRangeRowStructuredRefHorizontalIndexAnchorArrayIntersectMatrixAndXLookup(): void
    {
        foreach (['global_value', 'global_array', 'instance_array'] as $mode) {
            $previousMode = Calculation::getArrayReturnType();
            Calculation::setArrayReturnType($mode === 'global_array' ? Calculation::RETURN_ARRAY_AS_ARRAY : Calculation::RETURN_ARRAY_AS_VALUE);

            try {
                $spreadsheet = new Spreadsheet();
                $sheet = $spreadsheet->getActiveSheet();
                $sheet->setTitle('Sheet1');
                if ($mode === 'instance_array') {
                    Calculation::getInstance($spreadsheet)->setInstanceArrayReturnType(Calculation::RETURN_ARRAY_AS_ARRAY);
                }

                $sheet->setCellValue('A1', 2);
                $sheet->setCellValue('A2', 7);
                $sheet->setCellValue('B1', 3);
                $sheet->setCellValue('B2', 5);
                $sheet->setCellValue('C1', 2);
                $sheet->setCellValue('C2', 3);
                $sheet->setCellValue('D1', 10);
                $sheet->setCellValueExplicit('E1', '10', DataType::TYPE_STRING);
                $sheet->setCellValueExplicit('E2', 'abc', DataType::TYPE_STRING);

                $sheet->fromArray([
                    ['Input', 'Flag', 'Idx', 'Out'],
                    [7, true, 1, null],
                    [8, false, 2, null],
                ], null, 'F1');
                $sheet->addTable(new Table('F1:I3', 'DataTbl'));

                $sheet->setCellValue('J1', 'Txt');
                $sheet->setCellValueExplicit('J2', '10', DataType::TYPE_STRING);
                $sheet->addTable(new Table('J1:J2', 'OneRowTbl'));

                $sheet->setCellValue('K1', '=VSTACK("10")');
                $sheet->setCellValue('K2', '=VSTACK("abc")');
                $sheet->setCellValue('K5', '=SEQUENCE(1)');

                $other = $spreadsheet->createSheet();
                $other->setTitle('Other');
                $other->setCellValue('A1', 100);
                $other->setCellValue('A2', 6);
                $other->getRowDimension(2)->setVisible(false);

                $spreadsheet->addNamedRange(new NamedRange('MyVal', $sheet, '$A$2'));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_OnOther_Offset', $other, '=OFFSET($A$1,0,0,2,1)'));

                $cases = [
                    'I2' => ['=SUM(DataTbl[@Input]&"")', 7],
                    'I3' => ['=SUM(DataTbl[@Input]>0)', 1],
                    'N2' => ['=SUM(IF(DataTbl[@Flag],"10","20"))', 10],
                    'O2' => ['=SUM(CHOOSE(DataTbl[@Idx],"10","20"))', 10],
                    'P2' => ['=SUM(INDEX(A1:A2,DataTbl[@Idx],1)&"")', 2],
                    'Q2' => ['=ISREF(IF(DataTbl[@Flag],A1,0))', true],
                    'R2' => ['=OFFSET(IF(DataTbl[@Flag],A1,B1),1,0)', 7],
                    'S2' => ['=SUM(OneRowTbl[Txt]&"")', 0],
                    'T2' => ['=SUM(OneRowTbl[@Txt]&"")', 10],
                    'M7' => ['=SUM(INDEX(C1:D1,2)&"")', 10],
                    'M8' => ['=SUM(INDEX(C1:D1,,2)&"")', 10],
                    'M9' => ['=PRODUCT(4,INDEX(C1:D1,2)&"")', 40.0],
                    'M10' => ['=SUM(INDEX(C1:D1,1,2)&"")', 10],
                    'M11' => ['=SUM(INDEX(E1:E1,0)&"")', 0],
                    'M12' => ['=SUM(INDEX({2,10},,2)&"")', 10],
                    'M17' => ['=SUM(NF_OnOther_Offset)', 9],
                    'M18' => ['=SUBTOTAL(109,NF_OnOther_Offset)', 9],
                    'M19' => ['=SUM(OFFSET(NF_OnOther_Offset,0,0))', 9],
                    'M20' => ['=SUM((A1:B1 B1:B2)&"")', 3],
                    'M21' => ['=SUM(ISNUMBER({1}+0))', 0],
                    'M22' => ['=SUM(TEXT(C1:C1+0,"0"))', 0],
                    'M23' => ['=GEOMEAN(4,ISNUMBER({1}+0))', 4.0],
                    'M24' => ['=SUM(NOT(CHOOSE({1},C1,0)<0))', 0],
                    'M25' => ['=SUM(AND({1}+0))', 1],
                    'M26' => ['=SUM(COUNT({1}+0)&"")', 1],
                    'M27' => ['=SUM(ROWS({1}+0)&"")', 1],
                    'M28' => ['=ISREF(XLOOKUP(2,C1:C2,E1:E2))', true],
                    'M29' => ['=SUM(XLOOKUP(2,C1:C2,E1:E2))', 0],
                    'M30' => ['=SUM(XLOOKUP(3,C1:C2,E1:E2))', 0],
                    'M31' => ['=SUBTOTAL(109,XLOOKUP(3,C1:C2,Other!A1:A2))', 0],
                    'M32' => ['=SUM(XLOOKUP(999,C1:C2,C1:C2,E1))', 10],
                    'M33' => ['=SUM(XLOOKUP(2,C1:C2,E1:E2)&"")', 10],
                    'M34' => ['=OFFSET(XLOOKUP(2,C1:C2,E1:E2),1,0)', 'abc'],
                    'M35' => ['=ISREF(XLOOKUP(999,C1:C2,C1:C2,E1))', false],
                    'M36' => ['=SUM(XLOOKUP({2},C1:C2,E1:E2))', 0],
                    'M37' => ['=SUM(XLOOKUP({2}+0,C1:C2,E1:E2))', 0],
                    'M38' => ['=SUM(XLOOKUP(C1:C1,C1:C2,E1:E2))', 0],
                    'M39' => ['=SUM(XLOOKUP(2,C1:C2,{"10";"20"},{"99"}))', 10],
                    'M40' => ['=SUM(XLOOKUP(999,C1:C2,E1:E2,{"10"}))', 0],
                ];
                if ($mode !== 'global_array') {
                    $cases['M1'] = ['=COUNTIF(MyVal,7)', 1];
                    $cases['M2'] = ['=SUMIF(MyVal,7)', 7.0];
                    $cases['M3'] = ['=ROWS(MyVal)', 1];
                    $cases['M4'] = ['=VLOOKUP(7,MyVal,1,FALSE)', 7];
                }
                if ($mode !== 'global_value') {
                    $cases['M13'] = ['=SUM(K1#)', 0];
                    $cases['M14'] = ['=SUM(K2#)', 0];
                    $cases['M15'] = ['=SUM(K5#&"")', 0];
                    $cases['M16'] = ['=PRODUCT(4,K1#)', 4.0];
                }

                foreach ($cases as $coord => [$formula]) {
                    $sheet->setCellValue($coord, $formula);
                }
                foreach ($cases as $coord => [$formula, $expected]) {
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($mode)");
                }
                $spreadsheet->disconnectWorksheets();
            } finally {
                Calculation::setArrayReturnType($previousMode);
            }
        }
    }

    public function testMatrixArgsSpillRefCrossSheetIntersectHorizontalIndexMissingOffsetAndErrors(): void
    {
        $modes = [
            'global_value' => [Calculation::RETURN_ARRAY_AS_VALUE, null],
            'global_array' => [Calculation::RETURN_ARRAY_AS_ARRAY, null],
            'instance_array' => [Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY],
            'instance_value' => [Calculation::RETURN_ARRAY_AS_ARRAY, Calculation::RETURN_ARRAY_AS_VALUE],
        ];

        foreach ($modes as $mode => [$globalMode, $instanceMode]) {
            $previousMode = Calculation::getArrayReturnType();
            Calculation::setArrayReturnType($globalMode);

            try {
                $spreadsheet = new Spreadsheet();
                if ($instanceMode !== null) {
                    Calculation::getInstance($spreadsheet)->setInstanceArrayReturnType($instanceMode);
                }
                $isArrayMode = ($instanceMode ?? $globalMode) === Calculation::RETURN_ARRAY_AS_ARRAY;

                $sheet = $spreadsheet->getActiveSheet();
                $sheet->setTitle('Sheet1');
                $sheet->setCellValue('A1', 2);
                $sheet->setCellValue('A2', 7);
                $sheet->setCellValue('A3', 2);
                $sheet->setCellValue('B1', 10);
                $sheet->setCellValue('B2', 20);
                $sheet->setCellValue('B3', 30);
                $sheet->setCellValue('C1', 1);
                $sheet->setCellValue('C2', 3);
                $sheet->setCellValueExplicit('E1', '10', DataType::TYPE_STRING);
                $sheet->setCellValue('F1', 2);
                $sheet->setCellValue('G1', 10);

                $sheet->setCellValue('H1', 'Num');
                $sheet->setCellValue('H2', 5);
                $sheet->addTable(new Table('H1:H2', 'OneRowNumTbl'));

                $sheet->setCellValue('I1', 'Txt');
                $sheet->setCellValueExplicit('I2', '10', DataType::TYPE_STRING);
                $sheet->addTable(new Table('I1:I2', 'OneRowTbl'));

                $sheet->setCellValue('J1', 'Val');
                $sheet->setCellValue('J2', 11);
                $sheet->setCellValue('J3', 99);
                $totTbl = new Table('J1:J3', 'TotTbl');
                $totTbl->setShowTotalsRow(true);
                $sheet->addTable($totTbl);

                $sheet->setCellValue('K5', '=SEQUENCE(2)');
                $sheet->getRowDimension(5)->setVisible(false);

                $other = $spreadsheet->createSheet();
                $other->setTitle('Other');
                $other->setCellValue('A1', 100);
                $other->setCellValue('B1', 30);
                $other->setCellValue('A2', 6);
                $other->setCellValue('B2', 50);
                $other->getRowDimension(2)->setVisible(false);

                $spreadsheet->addNamedRange(new NamedRange('NR_Union', $sheet, '$A$1,$A$2'));
                $spreadsheet->addNamedRange(new NamedRange('MyVal', $sheet, '$A$2'));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_ScalarText', $sheet, '="10"'));
                $spreadsheet->addNamedRange(new NamedRange('NF_AliasScalar', $sheet, 'NF_ScalarText'));

                $cases = [
                    // Scalarized 1x1 Matrix args must not break strict/non-broadcast functions
                    'M1' => ['=ARRAYTOTEXT(A1:A2,C1:C1-1)', '2, 7'],
                    'P1' => ['=TEXTSPLIT("a,b",",",,({1}+0)>0)', $isArrayMode ? [['a', 'b']] : 'a'],
                    'M3' => ['=ROWS(RANDARRAY(1,1,1,5,({1}+0)>0))', 1],
                    'P5' => ['=SORT(A1:B3,1,1,({1}+0)>9)', $isArrayMode ? [[2, 10], [2, 30], [7, 20]] : 2],
                    'P10' => ['=UNIQUE(A1:A3,({1}+0)>9,({1}+0)>9)', $isArrayMode ? [[2], [7]] : 2],
                    'M6' => ['=MATCH(7,A1:A2,{0}+0)', 2],
                    'M7' => ['=MATCH(7,A1:A2,C1:C1-1)', 2],
                    'M8' => ['=XLOOKUP(7,A1:A2,B1:B2,"no",C1:C1-1,1)', 20],
                    'M9' => ['=XLOOKUP(7,A1:A2,B1:B2,"no",0,{1}+0)', 20],
                    'P15' => ['=TAKE(A1:A2,C1:C1+0)', $isArrayMode ? [[2]] : 2],
                    'M11' => ['=ENCODEURL(({1}+0)&" b")', '1%20b'],
                    'M12' => ['=SUM(INDEX(A1:A2,{1}+0)&"")', 0],
                    // Union NamedRange & formula alias across all 4 modes
                    'M13' => ['=SUM(NR_Union)', 9],
                    'M14' => ['=SUM(NF_ScalarText)', 10],
                    'M15' => ['=SUM(NF_AliasScalar)', 10],
                    // One-row whole-column StructuredReference & single-cell [#Totals]
                    'M16' => ['=SUM(ISNUMBER(OneRowNumTbl[Num]))', 0],
                    'M17' => ['=SUM(TEXT(OneRowNumTbl[Num],"0"))', 0],
                    'M18' => ['=SUM(ISTEXT(OneRowTbl[Txt]))', 0],
                    'M19' => ['=SUM(TEXT(OneRowTbl[Txt],"0"))', 0],
                    'M20' => ['=SUM(IF(TRUE,OneRowTbl[Txt],0)&"")', 0],
                    'M21' => ['=SUM(CHOOSE(1,OneRowTbl[Txt],0)&"")', 0],
                    'M22' => ['=ROWS(OneRowNumTbl[Num])', 1],
                    'P20' => ['=FILTER(OneRowNumTbl[Num],OneRowNumTbl[Num]>0)', $isArrayMode ? [[5]] : 5],
                    'M24' => ['=COUNTIF(OneRowNumTbl[Num],5)', 1],
                    'M25' => ['=SUM(TotTbl[[#Totals],[Val]]&"")', 99],
                    // Cross-sheet intersection preserves worksheet qualifier
                    'M26' => ['=SUBTOTAL(109,Other!A1:B2 Other!A1:A2)', 100],
                    'M27' => ['=SUBTOTAL(109,Other!A2:B2 Other!A1:A2)', 0],
                    'M28' => ['=SUBTOTAL(109,Other!A1:B2 Other!B2:B2)', 0],
                    'M29' => ['=OFFSET(Other!A1:B1 Other!B1:B2,1,0)', 50],
                    // Horizontal INDEX 2-arg vs 3-arg omitted column & 1x1 omitted slice
                    'M30' => ['=SUM(INDEX(F1:G1,1))', 2],
                    'M31' => ['=SUM(INDEX(F1:G1,1)&"")', 2],
                    'M32' => ['=SUM(INDEX(F1:G1,,1))', 2],
                    'M33' => ['=SUM(OFFSET(INDEX(F1:G1,1),0,0))', 2],
                    'M34' => ['=SUM(INDEX(F1:G1,1,))', 12],
                    'M35' => ['=SUM(OFFSET(INDEX(F1:G1,1,),0,0))', 12],
                    'M36' => ['=SUM(INDEX(E1:E1,,)&"")', 0],
                    'M37' => ['=SUM(INDEX(F1:G1,{1,2}))', 12],
                    // Missing-sheet OFFSET & 1x1 matrix arithmetic error provenance
                    'M38' => ['=SUM(OFFSET(Missing!A2,0,0))', '#REF!'],
                    'M39' => ['=SUM(IFERROR({1}/0,"10"))', 0],
                    'M40' => ['=PRODUCT(4,IFERROR({1}/0,"10"))', 4.0],
                    'M41' => ['=GEOMEAN(4,IFERROR({1}/0,"10"))', 4.0],
                    'M42' => ['=SUM(ISERROR({1}/0))', 0],
                    'M43' => ['=SUM(ISERROR(C1:C1/0))', 0],
                    'M44' => ['=SUM(IFERROR(C1:C1/0,"10"))', 0],
                    'M45' => ['=SUM(IFERROR(1/0,"10"))', 10],
                    'M46' => ['=SUM({1}/0)', '#DIV/0!'],
                    'M47' => ['=OFFSET({1}/0,0,0)', '#DIV/0!'],
                    'M48' => ['=ISREF({1}/0)', false],
                    'M49' => ['=COUNTIF(MyVal,7)', 1],
                    'M50' => ['=ROWS(MyVal)', 1],
                    'M51' => ['=VLOOKUP(7,MyVal,1,FALSE)', 7],
                ];
                if ($isArrayMode) {
                    $cases['M52'] = ['=ISREF(K5#)', true];
                    $cases['M53'] = ['=SUBTOTAL(109,K5#)', 2];
                }

                foreach ($cases as $coord => [$formula]) {
                    $sheet->setCellValue($coord, $formula);
                }
                foreach ($cases as $coord => [$formula, $expected]) {
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($mode)");
                }
                $spreadsheet->disconnectWorksheets();
            } finally {
                Calculation::setArrayReturnType($previousMode);
            }
        }
    }

    public function testRoundSixOriginSpillUnionAndTableRegressions(): void
    {
        $modes = [
            'global_value' => [Calculation::RETURN_ARRAY_AS_VALUE, null],
            'global_array' => [Calculation::RETURN_ARRAY_AS_ARRAY, null],
            'instance_array' => [Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY],
            'instance_value' => [Calculation::RETURN_ARRAY_AS_ARRAY, Calculation::RETURN_ARRAY_AS_VALUE],
        ];

        foreach ($modes as $mode => [$globalMode, $instanceMode]) {
            $previousMode = Calculation::getArrayReturnType();
            Calculation::setArrayReturnType($globalMode);

            try {
                $spreadsheet = new Spreadsheet();
                $calc = $spreadsheet->getCalculationEngine();
                if ($instanceMode !== null) {
                    $calc->setInstanceArrayReturnType($instanceMode);
                }
                $isArrayMode = ($instanceMode ?? $globalMode) === Calculation::RETURN_ARRAY_AS_ARRAY;

                $sheet = $spreadsheet->getActiveSheet();
                $sheet->setCellValue('A1', 2);
                $sheet->setCellValue('A2', 7);
                $sheet->setCellValue('A6', 42);
                $sheet->setCellValue('A8', 35);
                $sheet->getRowDimension(8)->setVisible(false);
                $sheet->setCellValue('B1', 10);
                $sheet->setCellValue('B2', 20);
                $sheet->setCellValue('B3', 30);
                $sheet->setCellValue('C1', 1);
                $sheet->setCellValue('C2', 3);
                $sheet->setCellValueExplicit('E1', '10', DataType::TYPE_STRING);
                $sheet->setCellValueExplicit('E2', 'abc', DataType::TYPE_STRING);

                $sheet->setCellValue('H1', 'Num');
                $sheet->setCellValue('H2', 1);
                $sheet->addTable(new Table('H1:H2', 'OneRowNumTbl'));

                $sheet->setCellValue('I1', 'Txt');
                $sheet->setCellValueExplicit('I2', '10', DataType::TYPE_STRING);
                $sheet->addTable(new Table('I1:I2', 'OneRowTbl'));

                $sheet->setCellValue('K5', '=A1:A2');
                $sheet->setCellValue('N5', '=TOROW({10;20})');
                $sheet->setCellValue('N6', 99);
                $sheet->setCellValue('K10', '=TOROW(A1:A2)');
                $sheet->setCellValue('K12', '=UNIQUE(A1:B1,TRUE)');
                $sheet->getRowDimension(5)->setVisible(false);
                $sheet->getRowDimension(10)->setVisible(false);
                $sheet->getRowDimension(12)->setVisible(false);

                $other = $spreadsheet->createSheet();
                $other->setTitle('Other');
                $other->setCellValue('A1', 3);
                $other->setCellValue('A2', 6);
                $other->setCellValue('A3', 50);
                $other->setCellValue('A8', 60);
                $other->setCellValue('A9', '=1/0');
                $other->getRowDimension(2)->setVisible(false);
                $other->getRowDimension(8)->setVisible(false);
                $other->getRowDimension(9)->setVisible(false);

                $spreadsheet->addNamedRange(new NamedRange('Parts', $sheet, '$A$6,$A$8'));
                $spreadsheet->addNamedRange(new NamedRange('DupParts', $sheet, '$A$6,$A$6'));
                $spreadsheet->addNamedRange(new NamedRange('OtherParts', $other, '$A$2,$A$3'));
                $spreadsheet->addNamedRange(new NamedRange('NR_Missing', $sheet, 'Missing!$A$2'));
                $spreadsheet->addNamedRange(new NamedRange('NR_OtherHidDup', $other, '$A$8,$A$8'));
                $spreadsheet->addNamedRange(new NamedRange('NR_OtherHidErrDup', $other, '$A$9,$A$9'));
                $spreadsheet->addNamedRange(new NamedRange('NR_DisjointRange', $sheet, '$A$1:$A$2 $B$1:$B$2'));

                $cases = [
                    // 1-row whole-column StructuredReference must remain scalar for strict scalar arguments
                    'R1' => ['=ARRAYTOTEXT(A1:A2,OneRowNumTbl[Num])', '{2;7}'],
                    'U1' => ['=TEXTSPLIT("a,b",",",,OneRowNumTbl[Num])', $isArrayMode ? [['a', 'b']] : 'a'],
                    'R3' => ['=ROWS(RANDARRAY(1,1,1,5,OneRowNumTbl[Num]))', 1],
                    'R4' => ['=MATCH(7,A1:A2,OneRowNumTbl[Num])', 2],
                    'R5' => ['=XLOOKUP(7,A1:A2,A1:A2,,0,OneRowNumTbl[Num])', 7],
                    'U5' => ['=TAKE(A1:A2,OneRowNumTbl[Num])', $isArrayMode ? [[2]] : 2],
                    'U9' => ['=DROP(A1:A2,OneRowNumTbl[Num])', $isArrayMode ? [[7]] : 7],
                    'U13' => ['=EXPAND(A1:A2,2,OneRowNumTbl[Num],0)', $isArrayMode ? [[2], [7]] : 2],
                    'U17' => ['=TOCOL(A1:A2,OneRowNumTbl[Num])', $isArrayMode ? [[2], [7]] : 2],
                    'U21' => ['=TOROW(A1:A2,OneRowNumTbl[Num])', $isArrayMode ? [2, 7] : 2],
                    'U25' => ['=SORTBY(A1:A2,B1:B2,OneRowNumTbl[Num])', $isArrayMode ? [[2], [7]] : 2],
                    'R6' => ['=ENCODEURL(OneRowTbl[Txt])', '10'],
                    'R7' => ['=COUNTIF(OneRowNumTbl[Num],1)', 1],
                    'R8' => ['=SUM(UNIQUE(OneRowTbl[Txt]))', 0],
                    // Union NamedRange preserves row keys for SUBTOTAL and rejects OFFSET
                    'R9' => ['=SUM(Parts)', 77],
                    'R10' => ['=SUBTOTAL(109,Parts)', 42],
                    'R11' => ['=SUBTOTAL(109,A6,A8)', 42],
                    'R12' => ['=SUM(OFFSET(Parts,0,0))', '#VALUE!'],
                    'R13' => ['=SUM(DupParts)', 84],
                    'R14' => ['=SUBTOTAL(109,OtherParts)', 50],
                    // XLOOKUP scalarized 1x1 Matrix fallback provenance
                    'R15' => ['=SUM(XLOOKUP(9,{1},{1},IFERROR({1}/0,"10")))', 0],
                    'R16' => ['=PRODUCT(4,XLOOKUP(9,{1},{1},IFERROR({1}/0,"10")))', 4.0],
                    'R17' => ['=GEOMEAN(4,XLOOKUP(9,{1},{1},IFERROR({1}/0,"10")))', 4.0],
                    'R18' => ['=SUM(XLOOKUP(999,C1:C2,E1:E2,TEXT(C1:C1+0,"0")))', 0],
                    'R19' => ['=SUM(XLOOKUP(999,C1:C2,E1:E2,({1}+0)&""))', 0],
                    'R20' => ['=SUM(XLOOKUP(999,C1:C2,E1:E2,ISNUMBER({1}+0)))', 0],
                    'R21' => ['=SUM(XLOOKUP(1,C1:C2,{"10";"20"},IFERROR({1}/0,"99")))', 10],
                    'R22' => ['=SUM(IFERROR(XLOOKUP(1,A1:A2,B1:B3,{"99"}),"10"))', 10],
                    'R23' => ['=SUM(IFERROR(XLOOKUP(1,A1:A2,B1:B3,IFERROR({1}/0,"#VALUE!")),"10"))', 10],
                    // Missing-sheet NamedRange in OFFSET returns #REF! without hanging under IFERROR
                    'R24' => ['=OFFSET(NR_Missing,0,0)', '#REF!'],
                    'R25' => ['=SUM(OFFSET(NR_Missing,0,0))', '#REF!'],
                    'R26' => ['=SUM(OFFSET(IF(TRUE,NR_Missing,A1),0,0))', '#REF!'],
                    'R27' => ['=SUM(IFERROR(OFFSET(NR_Missing,0,0),"10"))', 10],
                    'R28' => ['=ISREF(NR_Missing)', true],
                    // IFS error condition must not leak Matrix provenance from unevaluated branch
                    'R29' => ['=SUM(IFERROR(IFS(1/0,E1:E1,TRUE,5),"10"))', 10],
                    'R30' => ['=SUM(IFERROR(IFS(1/0,{"10"},TRUE,5),"10"))', 10],
                    'R31' => ['=SUM(ISERROR(IFS(1/0,E1:E1,TRUE,5)))', 1],
                    // ROWS/COLUMNS on 1x1 Matrix errors & MAX/MIN on scalarized 1x1 Matrix
                    'R32' => ['=ROWS({1}/0)', 1],
                    'R33' => ['=COLUMNS({1}/0)', 1],
                    'R34' => ['=ROWS(C1:C1/0)', 1],
                    'R35' => ['=ROWS({"abc"}+1)', 1],
                    'R36' => ['=MAX(3,IFERROR({1}/0,"10"))', 3],
                    'R37' => ['=MIN(20,IFERROR({1}/0,"10"))', 20],
                    'R38' => ['=MAX(0,ISNUMBER({1}+0))', 0],
                    'R39' => ['=MIN(5,ISNUMBER({1}+0))', 5],
                    'R40' => ['=MAX(3,({1}+0)&"0")', 3],
                    // 2-arg INDEX array broadcasting & horizontal 2-arg INDEX range consumers
                    'R41' => ['=SUM(INDEX(A1:A2,{1})&"")', 0],
                    'R42' => ['=SUM(INDEX(A1:A2,{1,2})&"")', 0],
                    'R50' => ['=ARRAYTOTEXT(INDEX(A1:B1,2))', '10'],
                    'R51' => ['=COUNTIF(INDEX(A1:B1,2),10)', 1],
                    'R52' => ['=SUMIF(INDEX(A1:B1,2),10)', 10.0],
                    'R53' => ['=ROWS(INDEX(A1:B1,2))', 1],
                    'R54' => ['=COLUMNS(INDEX(A1:B1,2))', 1],
                    // 1-row StructuredReference in ROW/COLUMN for strict scalar consumers and IF/CHOOSE propagation
                    'R55' => ['=SUM(TAKE(A1:A2,ROW(OneRowNumTbl[Num])))', 9],
                    'R56' => ['=SUM(TAKE(A1:A2,COLUMN(OneRowNumTbl[Num])))', 9],
                    'R57' => ['=SUM(IF(TRUE,OneRowTbl[Txt],0)&"")', 0],
                    'R58' => ['=SUM(CHOOSE(1,OneRowTbl[Txt],0)&"")', 0],
                    // UNIQUE array origin across single-cell references and scalarized 1x1 Matrix inputs
                    'R59' => ['=SUM(UNIQUE(E1))', 0],
                    'R60' => ['=PRODUCT(4,UNIQUE(E1))', 4.0],
                    'R61' => ['=GEOMEAN(4,UNIQUE(E1))', 4.0],
                    'R62' => ['=SUBTOTAL(9,UNIQUE(E1))', 0],
                    'R63' => ['=SUM(UNIQUE(IFERROR({1}/0,"10")))', 0],
                    'R64' => ['=ROWS(UNIQUE(1/0))', '#DIV/0!'],
                    // Union references in CHOOSE/IF/ISREF/SUBTOTAL and nested duplicate cross-sheet unions
                    'R65' => ['=SUBTOTAL(109,CHOOSE(1,Parts,A1))', 42],
                    'R66' => ['=SUBTOTAL(109,CHOOSE(1,(A6,A8),A1))', 42],
                    'R67' => ['=ISREF((A1:A2,B1:B2))', true],
                    'R68' => ['=ISREF(IF(TRUE,(A1:A2,B1:B2),A1))', true],
                    'R69' => ['=ISREF((A6,A8))', true],
                    'R70' => ['=ISREF(IF(TRUE,Parts,A1))', true],
                    'R71' => ['=ISREF(CHOOSE(1,Parts,A1))', true],
                    'R72' => ['=OFFSET(CHOOSE(1,Parts,A1),0,0)', '#VALUE!'],
                    'R73' => ['=SUBTOTAL(109,(NR_OtherHidDup,NR_OtherHidDup))', 0],
                    'R74' => ['=SUBTOTAL(9,(NR_OtherHidDup,NR_OtherHidDup))', 240],
                    'R75' => ['=SUBTOTAL(109,(NR_OtherHidErrDup,NR_OtherHidErrDup))', 0],
                    // XLOOKUP scalarized search_mode preserves reference & SUBTOTAL hidden-row context
                    'R76' => ['=SUBTOTAL(109,XLOOKUP(7,A1:A2,Other!A1:A2,,0,OneRowNumTbl[Num]))', 0],
                    'R77' => ['=SUBTOTAL(109,XLOOKUP(2,A1:A2,Other!A1:A2,,0,OneRowNumTbl[Num]))', 3],
                    // SUBTOTAL scalarized 1x1 Matrix wrapping
                    'R78' => ['=SUBTOTAL(9,IFERROR({1}/0,"abc"))', 0],
                    'R79' => ['=SUBTOTAL(109,IFERROR({1}/0,"abc"))', 0],
                    'R80' => ['=SUBTOTAL(9,ISNUMBER({1}+0))', 0],
                    'R81' => ['=SUBTOTAL(9,IFERROR({1}/0,"10"))', 0],
                    'R82' => ['=SUBTOTAL(6,4,IFERROR({1}/0,"10"))', 4.0],
                    'R83' => ['=SUBTOTAL(9,XLOOKUP(9,{1},{1},IFERROR({1}/0,"10")))', 0],
                    'R84' => ['=SUBTOTAL(4,3,IFERROR({1}/0,"10"))', 3],
                    'R85' => ['=SUBTOTAL(5,20,IFERROR({1}/0,"10"))', 20],
                    'R86' => ['=SUBTOTAL(9,({1}+0)&"")', 0],
                    'R87' => ['=SUBTOTAL(9,TEXT(C1:C1+0,"0"))', 0],
                    // Disjoint-range NamedRange error in OFFSET
                    'R88' => ['=OFFSET(NR_DisjointRange,0,0)', '#NULL!'],
                    'R89' => ['=SUM(IFERROR(OFFSET(NR_DisjointRange,0,0),"10"))', 10],
                ];
                if ($isArrayMode) {
                    $cases['R43'] = ['=SUM(N5#)', 30];
                    $cases['R44'] = ['=SUM(OFFSET(N5#,0,0))', 30];
                    $cases['R45'] = ['=SUBTOTAL(109,N5#)', 0];
                    $cases['R46'] = ['=SUBTOTAL(109,K5#)', 7];
                    $cases['R47'] = ['=SUBTOTAL(109,K5:K6)', 7];
                    $cases['R48'] = ['=SUBTOTAL(109,K10#)', 0];
                    $cases['R49'] = ['=SUBTOTAL(109,K12#)', 0];
                }

                foreach ($cases as $coord => [$formula]) {
                    $sheet->setCellValue($coord, $formula);
                }
                foreach ($cases as $coord => [$formula, $expected]) {
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($mode)");
                }
                $spreadsheet->disconnectWorksheets();
            } finally {
                Calculation::setArrayReturnType($previousMode);
            }
        }
    }

    public function testRoundEightUniqueByColumnUnionAliasesDynamicRangesAndScalarSubtotalParity(): void
    {
        $modes = [
            'global_value' => [Calculation::RETURN_ARRAY_AS_VALUE, null],
            'global_array' => [Calculation::RETURN_ARRAY_AS_ARRAY, null],
            'instance_array' => [Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY],
            'instance_value' => [Calculation::RETURN_ARRAY_AS_ARRAY, Calculation::RETURN_ARRAY_AS_VALUE],
        ];
        foreach ($modes as $mode => [$globalMode, $instanceMode]) {
            $previousMode = Calculation::getArrayReturnType();
            Calculation::setArrayReturnType($globalMode);

            try {
                $spreadsheet = new Spreadsheet();
                if ($instanceMode !== null) {
                    Calculation::getInstance($spreadsheet)->setInstanceArrayReturnType($instanceMode);
                }
                $isArrayMode = ($instanceMode ?? $globalMode) === Calculation::RETURN_ARRAY_AS_ARRAY;

                $sheet = $spreadsheet->getActiveSheet();
                $sheet->setTitle('Sheet1');
                $sheet->setCellValue('A1', 2);
                $sheet->setCellValue('A2', 7);
                $sheet->setCellValue('B1', 10);
                $sheet->setCellValue('C1', 1);
                $sheet->setCellValueExplicit('E1', '10', DataType::TYPE_STRING);
                $sheet->setCellValueExplicit('E2', 'abc', DataType::TYPE_STRING);
                $sheet->setCellValue('F1', '=1/0');
                $sheet->setCellValue('A6', 42);
                $sheet->setCellValue('A8', 35);
                $sheet->setCellValue('A9', '=1/0');
                $sheet->getRowDimension(5)->setVisible(false);
                $sheet->getRowDimension(8)->setVisible(false);
                $sheet->getRowDimension(9)->setVisible(false);
                $sheet->setCellValue('K5', '=A1:A2');

                $other = $spreadsheet->createSheet();
                $other->setTitle('Other');
                $other->setCellValue('A1', 3);
                $other->setCellValue('A2', 6);
                $other->setCellValue('A3', 50);
                $other->setCellValue('B1', 30);
                $other->setCellValue('B2', 60);
                $other->getRowDimension(2)->setVisible(false);

                $spreadsheet->addNamedRange(new NamedRange('Parts', $sheet, '$A$6,$A$8'));
                $spreadsheet->addNamedRange(new NamedRange('AliasParts', $sheet, 'Parts'));
                $spreadsheet->addNamedRange(new NamedRange('OtherParts', $other, '$A$2,$A$3'));
                $spreadsheet->addNamedRange(new NamedRange('AliasOtherParts', $sheet, 'OtherParts'));
                $spreadsheet->addNamedRange(new NamedRange('LocalParts', $sheet, '$A$6,$A$8', true));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_ChooseUnion', $sheet, '=CHOOSE(1,Parts,A1)'));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_IfUnion', $sheet, '=IF(TRUE,Parts,A1)'));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_Union', $sheet, '=($A$6,$A$8)'));

                $cases = [
                    // UNIQUE by column preserves float and numeric-string types
                    'U1' => ['=SUM(UNIQUE({1.5,2.5},TRUE))', 4.0],
                    'U2' => ['=PRODUCT(UNIQUE({1.5,2.5},TRUE))', 3.75],
                    'U3' => ['=ROUND(GEOMEAN(UNIQUE({1.5,2.5},TRUE)),6)', 1.936492],
                    'U4' => ['=SUM(UNIQUE({"10","20"},TRUE))', 0],
                    'U5' => ['=SUM(UNIQUE({1.5,1.5,2.5},TRUE,TRUE))', 2.5],
                    // IF calculated condition preserves union keys
                    'U6' => ['=SUBTOTAL(109,IF(A1>0,Parts,A1))', 42],
                    'U7' => ['=SUBTOTAL(109,IF(A1>0,(A6,A9),A1))', 42],
                    'U8' => ['=SUBTOTAL(109,IF(A1<0,A1,Parts))', 42],
                    // Dynamic ranges inside unions re-key coordinates and tag cross-sheet rows
                    'U9' => ['=SUBTOTAL(109,(INDEX(A6:A8,0,1),B1))', 52],
                    'U10' => ['=SUBTOTAL(109,(CHOOSE(1,A6:A8,A1),B1))', 52],
                    'U11' => ['=SUBTOTAL(109,(INDEX(A6:A9,0,1),B1))', 52],
                    'U12' => ['=SUBTOTAL(109,(INDEX(Other!A1:A2,0,1),A6))', 45],
                    'U13' => ['=SUBTOTAL(109,(CHOOSE(1,Other!A1:A2,A1),A6))', 45],
                    'U14' => ['=SUBTOTAL(109,(CHOOSE(1,A6:A8,A1),A1))', 44],
                    'U15' => ['=SUBTOTAL(109,(XLOOKUP(7,A1:A2,Other!A1:B2),A6))', 42],
                    // Chained NamedRange aliases and NamedFormulas preserve Union Reference
                    'U16' => ['=OFFSET(AliasParts,0,0)', '#VALUE!'],
                    'U17' => ['=IFERROR(OFFSET(AliasParts,0,0),99)', 99],
                    'U18' => ['=OFFSET(NF_ChooseUnion,0,0)', '#VALUE!'],
                    'U19' => ['=OFFSET(NF_IfUnion,0,0)', '#VALUE!'],
                    'U20' => ['=SUBTOTAL(109,CHOOSE(1,AliasParts,A1))', 42],
                    'U21' => ['=SUBTOTAL(109,CHOOSE(1,NF_ChooseUnion,A1))', 42],
                    'U22' => ['=SUBTOTAL(109,CHOOSE(1,NF_IfUnion,A1))', 42],
                    'U23' => ['=SUBTOTAL(109,CHOOSE(1,AliasOtherParts,A1))', 50],
                    // SUBTOTAL / MAX / MIN scalar-expression unwrapping parity across all 4 modes
                    'U24' => ['=SUBTOTAL(9,A1&"0")', 20],
                    'U25' => ['=SUBTOTAL(109,A1&"0")', 20],
                    'U26' => ['=SUBTOTAL(9,E1&"")', 10],
                    'U27' => ['=SUBTOTAL(9,E2&"")', '#VALUE!'],
                    'U28' => ['=SUBTOTAL(9,A1>0)', 1],
                    'U29' => ['=SUBTOTAL(9,TEXT(A1,"0"))', 2],
                    'U30' => ['=SUBTOTAL(9,CONCATENATE(A1,"0"))', 20],
                    'U31' => ['=SUBTOTAL(9,IFERROR(1/0,E1))', 10],
                    'U32' => ['=SUBTOTAL(6,4,A1&"0")', 80.0],
                    'U33' => ['=SUBTOTAL(6,4,A1>10)', 0.0],
                    'U34' => ['=SUBTOTAL(6,4,E2&"")', '#VALUE!'],
                    'U35' => ['=MAX(1,TEXT(A1,"0"))', 2],
                    'U36' => ['=MAX(3,A1&"0")', 20],
                    'U37' => ['=MIN(30,CONCATENATE(A1,"0"))', 20],
                    'U38' => ['=MAX(3,IFERROR(1/0,E1))', 10],
                    'U39' => ['=SUBTOTAL(9,INDEX({"10","20"},2))', 20],
                    'U40' => ['=SUBTOTAL(6,4,INDEX({"10","20"},2))', 80.0],
                    'U41' => ['=MAX(3,INDEX({"10","20"},2))', 20],
                    'U42' => ['=MAX(3,INDEX({"abc","20"},1))', '#VALUE!'],
                    'U43' => ['=MIN(30,INDEX({"10","20"},2))', 20],
                    'U44' => ['=SUBTOTAL(9,OFFSET(E1,0,0)&"")', 10],
                    'U45' => ['=MAX(3,OFFSET(E1,0,0)&"")', 10],
                    // ISREF on sheet-local union NamedRange and NamedFormula unions
                    'U46' => ['=ISREF(LocalParts)', true],
                    'U47' => ['=ISREF(IF(TRUE,LocalParts,A1))', true],
                    'U48' => ['=ISREF(CHOOSE(1,LocalParts,A1))', true],
                    'U49' => ['=ISREF(NF_Union)', true],
                    'U50' => ['=ISREF(IF(TRUE,NF_Union,A1))', true],
                    'U51' => ['=ISREF(CHOOSE(1,NF_Union,A1))', true],
                    // Horizontal 2-arg and 3-arg INDEX in both scalar and range positions
                    'U52' => ['=ARRAYTOTEXT(A1:A2,INDEX({2,1},2))', '{2;7}'],
                    'U53' => ['=SUM(TAKE(A1:A2,INDEX({2,1},2)))', 2],
                    'U54' => ['=ARRAYTOTEXT(INDEX(A1:B1,2))', '10'],
                    'U55' => ['=ARRAYTOTEXT(INDEX(A1:B1,1,2))', '10'],
                    'U56' => ['=COUNTIF(INDEX(A1:B1,2),10)', 1],
                    'U57' => ['=COUNTIF(INDEX(A1:B1,1,2),10)', 1],
                    'U58' => ['=SUMIF(INDEX(A1:B1,2),10)', 10.0],
                    'U59' => ['=SUMIF(INDEX(A1:B1,1,2),10)', 10.0],
                    'U60' => ['=ROWS(INDEX(A1:B1,2))', 1],
                    'U61' => ['=ROWS(INDEX(A1:B1,1,2))', 1],
                    'U62' => ['=COLUMNS(INDEX(A1:B1,2))', 1],
                    'U63' => ['=COLUMNS(INDEX(A1:B1,1,2))', 1],
                    // UNIQUE single error cell provenance & XLOOKUP cell mode argument
                    'U64' => ['=ROWS(UNIQUE(F1))', 1],
                    'U65' => ['=SUM(IFERROR(UNIQUE(F1),"10"))', 0],
                    'U66' => ['=ROWS(UNIQUE(1/0))', '#DIV/0!'],
                    'U67' => ['=SUBTOTAL(109,XLOOKUP(7,A1:A2,Other!A1:A2,,0,C1))', 0],
                ];
                if ($isArrayMode) {
                    $cases['U68'] = ['=SUBTOTAL(109,(K5#,A6))', 49];
                }

                foreach ($cases as $coord => [$formula]) {
                    $sheet->setCellValue($coord, $formula);
                }
                foreach ($cases as $coord => [$formula, $expected]) {
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($mode)");
                }
                $spreadsheet->disconnectWorksheets();
            } finally {
                Calculation::setArrayReturnType($previousMode);
            }
        }
    }

    public function testRoundNineIndexFilterNamedAndUnionRegressions(): void
    {
        $modes = [
            'global_value' => [Calculation::RETURN_ARRAY_AS_VALUE, null],
            'global_array' => [Calculation::RETURN_ARRAY_AS_ARRAY, null],
            'instance_array' => [Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY],
            'instance_value' => [Calculation::RETURN_ARRAY_AS_ARRAY, Calculation::RETURN_ARRAY_AS_VALUE],
        ];

        foreach ($modes as $mode => [$globalMode, $instanceMode]) {
            $previousMode = Calculation::getArrayReturnType();
            Calculation::setArrayReturnType($globalMode);

            try {
                $spreadsheet = new Spreadsheet();
                $calc = $spreadsheet->getCalculationEngine();
                if ($instanceMode !== null) {
                    $calc->setInstanceArrayReturnType($instanceMode);
                }
                $isArrayMode = ($instanceMode ?? $globalMode) === Calculation::RETURN_ARRAY_AS_ARRAY;

                $sheet = $spreadsheet->getActiveSheet();
                $sheet->setTitle('Sheet1');
                $sheet->setCellValue('A1', 2);
                $sheet->setCellValue('A2', 7);
                $sheet->setCellValue('B1', 10);
                // C1 intentionally empty
                $sheet->setCellValue('D1', 1);
                $sheet->setCellValueExplicit('E1', '10', DataType::TYPE_STRING);
                $sheet->setCellValue('F1', '=1/0');
                $sheet->setCellValue('G1', 1);
                $sheet->setCellValue('A6', 42);
                $sheet->setCellValue('A8', 35);
                $sheet->getRowDimension(8)->setVisible(false);

                $other = $spreadsheet->createSheet();
                $other->setTitle('Other');
                $other->setCellValue('A1', 3);
                $other->setCellValue('B1', 30);
                $other->setCellValue('A2', 6);
                $other->setCellValue('B2', 60);
                $other->getRowDimension(2)->setVisible(false);

                $spreadsheet->addNamedRange(new NamedRange('MyErr', $sheet, '$F$1'));
                $spreadsheet->addNamedRange(new NamedRange('MyVal', $sheet, '$A$2'));
                $spreadsheet->addNamedRange(new NamedRange('NR_Missing', $sheet, 'Missing!$A$2'));
                $spreadsheet->addNamedRange(new NamedRange('NR_Disjoint', $sheet, '$A$1:$A$2 $B$1:$B$2'));
                $spreadsheet->addNamedFormula(new NamedFormula('OtherLocalNF_Sheet1Union', $other, '=(Sheet1!$A$6,Sheet1!$A$8)', true));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_ScalarText', $sheet, '="10"'));
                $spreadsheet->addNamedRange(new NamedRange('NF_AliasScalar', $sheet, 'NF_ScalarText'));

                $cases = [
                    'M10' => ['=SUM(INDEX(INDEX(A1:B1,A1),1))', 10],
                    'M11' => ['=SUM(INDEX(INDEX(A1:A2,A1),1))', 7],
                    'M12' => ['=SUM(FILTER(INDEX(A1:B1,A1),{TRUE}))', 10],
                    'M13' => ['=SUM(SORT(INDEX(A1:B1,A1)))', 10],
                    'M14' => ['=ARRAYTOTEXT(A1:A2,INDEX({2,1},A1))', '{2;7}'],
                    'M15' => ['=SUM(TAKE(A1:A2,INDEX({2,1},A1)))', 2],
                    'M16' => ['=AVERAGE(4,INDEX(D1:E1,2))', 4],
                    'M17' => ['=COUNT(INDEX(D1:E1,2))', 0],
                    'M18' => ['=COUNTA(INDEX(B1:C1,2))', 0],
                    'M19' => ['=SUBTOTAL(109,IF(A1>0,INDEX(Other!A1:B2,A1,0),A1))', 0],
                    'M20' => ['=SUM(UNIQUE({100000000000000,100000000000000.0},TRUE))', 100000000000000],
                    'M21' => ['=COUNTA(UNIQUE({1.00000000000001,1.00000000000002},TRUE,TRUE))', 2],
                    'M22' => ['=SUM(INDEX(A1:B1,1,{1,2}))', 12],
                    'M23' => ['=ROWS(FILTER(INDEX(A1:B1,2),INDEX(A1:B1,2)>0))', 1],
                    'M24' => ['=ROWS(UNIQUE(MyErr))', 1],
                    'M25' => ['=SUM(IFERROR(UNIQUE(MyErr),"10"))', 0],
                    'M26' => ['=COUNTIF(MyVal,7)', 1],
                    'M27' => ['=ROWS(MyVal)', 1],
                    'M28' => ['=COLUMNS(MyVal)', 1],
                    'M29' => ['=VLOOKUP(10,INDEX(A1:B1,2),1,FALSE)', 10],
                    'M30' => ['=OFFSET(IF(A1>0,NR_Missing,A1),0,0)', '#REF!'],
                    'M31' => ['=OFFSET(IF(A1>0,NR_Disjoint,A1),0,0)', '#NULL!'],
                    'M32' => ['=OFFSET(IF(A1>0,Missing!A2,A1),0,0)', '#REF!'],
                    'M33' => ['=OFFSET(IF(A1>0,1/0,A1),0,0)', '#DIV/0!'],
                    'M34' => ['=OFFSET(CHOOSE(G1,NR_Missing,A1),0,0)', '#REF!'],
                    'M35' => ['=OFFSET(CHOOSE(G1,1/0,A1),0,0)', '#DIV/0!'],
                    'M36' => ['=SUBTOTAL(109,Other!OtherLocalNF_Sheet1Union)', 42],
                    'M37' => ['=SUBTOTAL(109,(Other!OtherLocalNF_Sheet1Union,B1))', 52],
                    'M38' => ['=ISREF(NF_ScalarText)', false],
                    'M39' => ['=ISREF(NF_AliasScalar)', false],
                    'M40' => ['=ISREF(IF(TRUE,NF_AliasScalar,A1))', false],
                    'M41' => ['=ISREF(CHOOSE(1,NF_AliasScalar,A1))', false],
                ];
                $sheet->setCellValue('P10', '=FILTER(INDEX(A1:B1,2),INDEX(A1:B1,2)>0)');
                foreach ($cases as $coord => [$formula]) {
                    $sheet->setCellValue($coord, $formula);
                }
                foreach ($cases as $coord => [$formula, $expected]) {
                    self::assertEquals($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($mode)");
                }
                self::assertSame($isArrayMode ? [[10]] : 10, $sheet->getCell('P10')->getCalculatedValue(), "FILTER(INDEX) ($mode)");

                $other->setCellValue('B2', '=1/0');
                $calc->clearCalculationCache();
                self::assertSame(0, $sheet->getCell('M19')->getCalculatedValue(), "hidden-row error leak ($mode)");
                $spreadsheet->disconnectWorksheets();
            } finally {
                Calculation::setArrayReturnType($previousMode);
            }
        }
    }

    public function testRound10ArrayConsumersNestedIndexFilterSortUniqueAndAliases(): void
    {
        $modes = [
            'gv' => [Calculation::RETURN_ARRAY_AS_VALUE, null],
            'ga' => [Calculation::RETURN_ARRAY_AS_ARRAY, null],
            'ia' => [Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY],
            'iv' => [Calculation::RETURN_ARRAY_AS_ARRAY, Calculation::RETURN_ARRAY_AS_VALUE],
        ];
        foreach ($modes as $label => [$globalMode, $instanceMode]) {
            $previousMode = Calculation::getArrayReturnType();
            Calculation::setArrayReturnType($globalMode);

            try {
                $spreadsheet = new Spreadsheet();
                $calc = Calculation::getInstance($spreadsheet);
                if ($instanceMode !== null) {
                    $calc->setInstanceArrayReturnType($instanceMode);
                }
                $isArrayMode = ($instanceMode ?? $globalMode) === Calculation::RETURN_ARRAY_AS_ARRAY;
                $sheet = $spreadsheet->getActiveSheet();
                $sheet->setTitle('Sheet1');
                $sheet->setCellValue('A1', 2);
                $sheet->setCellValue('A2', 7);
                $sheet->setCellValue('B1', 10);
                // C1 intentionally blank
                $sheet->setCellValue('D1', 120349875619283.0);
                $sheet->setCellValue('E1', true);

                $other = $spreadsheet->createSheet();
                $other->setTitle('Other');
                $spreadsheet->addNamedFormula(new NamedFormula('NF_AvgExpr', $other, '=AVERAGE(4,Sheet1!$A$1&"0")', true));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_SingleA1', $other, '=INDEX({2,1},IFERROR(1/0,Sheet1!$A$1))', true));
                $spreadsheet->addNamedRange(new NamedRange('NR_Alias_AvgExpr', $sheet, 'Other!NF_AvgExpr'));
                $spreadsheet->addNamedRange(new NamedRange('NR_Alias_SingleA1', $sheet, 'Other!NF_SingleA1'));

                $scalarCases = [
                    'M10' => ['=SUMXMY2(INDEX(A1:B1,2),{3})', 49],
                    'M11' => ['=SUMX2MY2(INDEX(A1:B1,2),{3})', 91],
                    'M12' => ['=SUMX2PY2({3},INDEX(A1:B1,2))', 109],
                    'M13' => ['=COVAR(INDEX(A1:B1,2),{3})', '#DIV/0!'],
                    'M14' => ['=SUM(INDEX(INDEX(A1:B1,2),0))', 10],
                    'M15' => ['=SUM(INDEX(INDEX(B1:C1,2),1))', 0],
                    'M16' => ['=COUNTA(INDEX(INDEX(B1:C1,2),1))', 0],
                    'M17' => ['=SUM(INDEX(INDEX(B1:C1,2),1,1))', 0],
                    'M18' => ['=COUNTA(INDEX(INDEX(B1:C1,2),1,1))', 0],
                    'M19' => ['=SUM(FILTER(TOROW({2}),1))', 2],
                    'M20' => ['=SUM(FILTER(UNIQUE({2,2},TRUE),TRUE))', 2],
                    'M21' => ['=SUM(FILTER(INDEX(A1:B1,IFERROR(1/0,A1)),{TRUE}))', 10],
                    'M22' => ['=ARRAYTOTEXT(INDEX(A1:B1,1,{2}))', '10'],
                    'M23' => ['=ARRAYTOTEXT(A1:A2,INDEX({2,1},IFERROR(1/0,A1)))', '{2;7}'],
                    'M24' => ['=SUM(TAKE(A1:A2,INDEX({2,1},IFERROR(1/0,A1))))', 2],
                    'M25' => ['=SUM(UNIQUE(D1)-D1)', 0],
                    'M26' => ['=SUM(--ISLOGICAL(UNIQUE(E1)))', 1],
                    'M27' => ['=SUM(SORT(UNIQUE(A1)))', 2],
                    'M28' => ['=SUM(UNIQUE(UNIQUE(A1)))', 2],
                    'M29' => ['=COUNTA(UNIQUE({10000000000000000,10000000000000000.0},TRUE))', 1],
                    'M30' => ['=COUNTA(UNIQUE({1E16,10000000000000000},TRUE))', 1],
                    'M31' => ['=COUNTA(UNIQUE({9007199254740994,9007199254740994.0},TRUE))', 1],
                    'M32' => ['=Other!NF_AvgExpr', 12],
                    'M33' => ['=NR_Alias_AvgExpr', 12],
                    'M34' => ['=Other!NF_SingleA1', 1],
                    'M35' => ['=NR_Alias_SingleA1', 1],
                ];
                foreach ($scalarCases as $coord => [$formula]) {
                    $sheet->setCellValue($coord, $formula);
                }
                foreach ($scalarCases as $coord => [$formula, $expected]) {
                    self::assertEquals($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($label)");
                }

                $arrayCases = [
                    'P10' => ['=FILTER(A1,TRUE)', $isArrayMode ? [[2]] : 2],
                    'P13' => ['=FILTER(UNIQUE({10},TRUE),TRUE)', $isArrayMode ? [[10]] : 10],
                    'P16' => ['=FILTER(UNIQUE({10},TRUE),UNIQUE({10},TRUE)>0)', $isArrayMode ? [[10]] : 10],
                    'P19' => ['=FILTER(TOROW(A1:A1),TRUE)', $isArrayMode ? [[2]] : 2],
                    'P22' => ['=FILTER(TOROW(A1:A1),TOROW(A1:A1)>0)', $isArrayMode ? [[2]] : 2],
                    'P25' => ['=FILTER(INDEX(A1:B1,{2}),TRUE)', $isArrayMode ? [[10]] : 10],
                    'P28' => ['=FILTER(INDEX(A1:B1,{2}),{TRUE})', $isArrayMode ? [[10]] : 10],
                    'P31' => ['=FILTER(INDEX(A1:B1,{2}),INDEX(A1:B1,{2})>0)', $isArrayMode ? [[10]] : 10],
                    'P34' => ['=FILTER(INDEX(A1:A2,{2}),{TRUE})', $isArrayMode ? [[7]] : 7],
                    'P37' => ['=SORT(INDEX(A1:B1,{2}))', $isArrayMode ? [[10]] : 10],
                    'P40' => ['=SORT(INDEX(A1:A2,{2}))', $isArrayMode ? [[7]] : 7],
                    'P43' => ['=SORT(INDEX(A1:B1,IFERROR(1/0,A1)))', $isArrayMode ? [[10]] : 10],
                    'P46' => ['=FILTER(INDEX(A1:B1,1,{2}),{TRUE})', $isArrayMode ? [[10]] : 10],
                    'P49' => ['=SORT(INDEX(A1:B1,1,{2}))', $isArrayMode ? [[10]] : 10],
                    'P52' => ['=UNIQUE(INDEX(A1:B1,1,{2}))', $isArrayMode ? [10] : 10],
                ];
                foreach ($arrayCases as $coord => [$formula]) {
                    $sheet->setCellValue($coord, $formula);
                }
                foreach ($arrayCases as $coord => [$formula, $expected]) {
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($label)");
                }
                $spreadsheet->disconnectWorksheets();
            } finally {
                Calculation::setArrayReturnType($previousMode);
            }
        }
    }

    public function testRound11CalculatedIndexHorizontalXlookupAnd1DNormalization(): void
    {
        $modes = [
            'gv' => [Calculation::RETURN_ARRAY_AS_VALUE, null],
            'ga' => [Calculation::RETURN_ARRAY_AS_ARRAY, null],
            'ia' => [Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY],
            'iv' => [Calculation::RETURN_ARRAY_AS_ARRAY, Calculation::RETURN_ARRAY_AS_VALUE],
        ];

        foreach ($modes as $label => [$globalMode, $instanceMode]) {
            $previousMode = Calculation::getArrayReturnType();
            Calculation::setArrayReturnType($globalMode);

            try {
                $spreadsheet = new Spreadsheet();
                $calc = Calculation::getInstance($spreadsheet);
                if ($instanceMode !== null) {
                    $calc->setInstanceArrayReturnType($instanceMode);
                }
                $isArrayMode = ($instanceMode ?? $globalMode) === Calculation::RETURN_ARRAY_AS_ARRAY;

                $sheet = $spreadsheet->getActiveSheet();
                $sheet->setTitle('Sheet1');
                $sheet->setCellValue('A1', 2);
                $sheet->setCellValue('A2', 7);
                $sheet->setCellValue('B1', 10);
                $sheet->setCellValue('D1', 4);
                $sheet->setCellValueExplicit('E1', '10', DataType::TYPE_STRING);
                $sheet->setCellValueExplicit('F1', 'TRUE', DataType::TYPE_STRING);
                $sheet->setCellValue('G1', true);
                $sheet->setCellValueExplicit('H1', 'FALSE', DataType::TYPE_STRING);
                $sheet->setCellValue('I1', 2);
                $sheet->setCellValue('J1', 2);
                $sheet->setCellValue('K1', '=1/0');

                $other = $spreadsheet->createSheet();
                $other->setTitle('Other');
                $other->setCellValue('A1', 3);
                $other->setCellValue('B1', 30);
                $other->setCellValue('A2', 30);
                $other->setCellValue('B2', 0);
                $other->getRowDimension(2)->setVisible(false);

                $other2 = $spreadsheet->createSheet();
                $other2->setTitle('Other2');
                $other2->setCellValue('A1', 3);
                $other2->setCellValue('B1', 30);
                $other2->setCellValue('A2', 99);
                $other2->setCellValue('B2', 100);
                $other2->getRowDimension(2)->setVisible(false);

                $spreadsheet->addNamedFormula(new NamedFormula('NF_AvgExpr', $other, '=AVERAGE(4,Sheet1!$A$1&"0")', true, $other));
                $spreadsheet->addNamedRange(new NamedRange('NR_LocalAliasOnOther', $other, 'NF_AvgExpr', true, $other));
                $spreadsheet->addNamedRange(new NamedRange('NR_GlobalOnOther', $other, 'NF_AvgExpr', false));
                $spreadsheet->addNamedRange(new NamedRange('NR_Sheet1AliasToOtherNR', $sheet, 'Other!NR_LocalAliasOnOther', true, $sheet));

                $cases = [
                    // Horizontal INDEX over calculated arrays
                    'M1' => ['=SUMXMY2(INDEX({2,10},2),{3})', 49],
                    'M2' => ['=SUMX2MY2(INDEX({2,10},2),{3})', 91],
                    'M3' => ['=SUMX2PY2({3},INDEX({2,10},2))', 109],
                    'M4' => ['=ARRAYTOTEXT(INDEX({2,10},2))', '10'],
                    'M5' => ['=SUM(INDEX(INDEX({2,10},2),0))', 10],
                    'M6' => ['=SUM(FILTER(INDEX({2,10},2),{TRUE}))', 10],
                    'M7' => ['=SUMXMY2(INDEX(A1:B1+0,2),{3})', 49],
                    'M8' => ['=ARRAYTOTEXT(INDEX(A1:B1+0,2))', '10'],
                    'M9' => ['=SUM(INDEX({"10","20"},2))', 20],
                    // FILTER 1D include arrays and error include propagation
                    'M10' => ['=SUM(FILTER(A1:A1,INDEX(A1:B1,{2})))', 2],
                    'M11' => ['=SUM(FILTER(A1:A1,INDEX(F1:G1,{2})))', 2],
                    'M12' => ['=SUM(FILTER({2},INDEX({FALSE,TRUE},{2})))', 2],
                    'M13' => ['=SUM(FILTER(A1,K1))', '#DIV/0!'],
                    // Horizontal XLOOKUP cross-sheet SUBTOTAL
                    'M14' => ['=SUBTOTAL(109,XLOOKUP(10,A1:B1,Other!A1:B2))', 30],
                    'M15' => ['=SUBTOTAL(109,XLOOKUP(10,A1:B1,Other2!A1:B2))', 30],
                    'M16' => ['=SUBTOTAL(9,XLOOKUP(10,A1:B1,Other2!A1:B2))', 130],
                    // Row-wise UNIQUE on flat horizontal arrays
                    'M17' => ['=SUM(UNIQUE({2,2}))', 4],
                    'M18' => ['=SUM(UNIQUE(TOROW({2,2})))', 4],
                    'M19' => ['=SUM(UNIQUE(UNIQUE({2,2})))', 4],
                    'M20' => ['=SUM(UNIQUE(TOROW({2,2}),FALSE,TRUE))', 4],
                    'M21' => ['=SUM(UNIQUE(UNIQUE(I1:J1)))', 4],
                    'M22' => ['=SUM(UNIQUE(TOROW(I1:J1)))', 4],
                    // INDEX on flat horizontal arrays
                    'M23' => ['=INDEX(TOROW({2,7}),1,2)', 7],
                    'M24' => ['=SUM(INDEX(TOROW({2,7}),1,0))', 9],
                    'M25' => ['=INDEX(TOROW({2,7}),2,1)', '#REF!'],
                    'M26' => ['=INDEX(UNIQUE({2,7}),1,2)', 7],
                    // Untyped array consumers and cell-origin-sensitive aggregates
                    'M27' => ['=CHITEST(INDEX(A1:B1,2),{3})', '#NUM!'],
                    'M28' => ['=CHISQ.TEST(INDEX(A1:B1,2),{3})', '#NUM!'],
                    'M29' => ['=CORREL(INDEX(A1:B1,2),{3})', '#DIV/0!'],
                    'M30' => ['=PEARSON(INDEX(A1:B1,2),{3})', '#DIV/0!'],
                    'M31' => ['=CORREL({3},INDEX(A1:B1,2))', '#DIV/0!'],
                    'M32' => ['=PEARSON({3},INDEX(A1:B1,2))', '#DIV/0!'],
                    'M33' => ['=AND(INDEX(E1:F1,2))', '#VALUE!'],
                    'M34' => ['=OR(INDEX(E1:F1,2))', '#VALUE!'],
                    'M35' => ['=XOR(INDEX(E1:F1,2))', '#VALUE!'],
                    'M36' => ['=AND(TRUE,INDEX(G1:H1,2))', true],
                    'M37' => ['=AVEDEV(4,INDEX(D1:E1,2))', 0.0],
                    'M38' => ['=AVEDEV(4,INDEX(F1:G1,2))', 0.0],
                    'M39' => ['=DEVSQ(4,6,INDEX(F1:G1,2))', 2.0],
                    'M40' => ['=ROUND(KURT(1,2,3,4,INDEX(D1:E1,2)),4)', -1.2],
                    'M41' => ['=ROUND(KURT(1,2,3,4,INDEX(F1:G1,2)),4)', -1.2],
                    'M42' => ['=SKEW(1,2,3,INDEX(D1:E1,2))', 0.0],
                    'M43' => ['=ZTEST(INDEX(D1:E1,2),5,1)', '#DIV/0!'],
                    'M44' => ['=Z.TEST(INDEX(D1:E1,2),5,1)', '#DIV/0!'],
                    'M45' => ['=ZTEST(INDEX(F1:G1,2),5,1)', '#DIV/0!'],
                    // VSTACK, CHOOSECOLS, and LOOKUP on 1D outputs
                    'M46' => ['=SUM(VSTACK(UNIQUE(A1),5))', 7],
                    'M47' => ['=SUM(VSTACK(INDEX(A1:B1,{2}),5))', 15],
                    'M48' => ['=SUM(VSTACK(INDEX(A1:A2,{2}),5))', 12],
                    'M49' => ['=SUM(CHOOSECOLS(UNIQUE(A1),1))', 2],
                    'M50' => ['=SUM(CHOOSECOLS(INDEX(A1:B1,{2}),1))', 10],
                    'M51' => ['=SUM(CHOOSECOLS(INDEX(A1:A2,{2}),1))', 7],
                    'M52' => ['=LOOKUP(2,UNIQUE(A1),{99})', 99],
                    // Cross-sheet NamedRange -> local NamedFormula aliases
                    'M53' => ['=Other!NR_LocalAliasOnOther', 12],
                    'M54' => ['=NR_Sheet1AliasToOtherNR', 12],
                    'M55' => ['=NR_GlobalOnOther', 12],
                    // Round 12: ISREF, calculated-INDEX error elements, selector propagation, LOOKUP, flat horizontal XLOOKUP, array selector origin, FILTER text, VLOOKUP/HLOOKUP/SORTBY 1D
                    'M56' => ['=ISREF(INDEX({2,10},1,2))', false],
                    'M57' => ['=ISREF(INDEX({2,10},2))', false],
                    'M58' => ['=ISREF(INDEX({"A1","B1"},2))', false],
                    'M59' => ['=ISREF(INDEX(A1:B1+0,2))', false],
                    'M60' => ['=ISREF(INDEX(A1:B1,2))', true],
                    'M61' => ['=ARRAYTOTEXT(INDEX({2,#N/A},2))', '#N/A'],
                    'M62' => ['=SUM(FILTER(INDEX({2,#N/A},2),{TRUE}))', '#N/A'],
                    'M63' => ['=ARRAYTOTEXT(INDEX(J1:K1+0,2))', '#DIV/0!'],
                    'M64' => ['=SUMXMY2(INDEX(J1:K1+0,2),{3})', 0],
                    'M65' => ['=COVAR(INDEX(J1:K1+0,2),{3})', '#N/A'],
                    'M66' => ['=CHITEST(INDEX(J1:K1+0,2),{3})', '#NUM!'],
                    'M67' => ['=SUM(FILTER(INDEX(J1:K1+0,2),{TRUE}))', '#DIV/0!'],
                    'M68' => ['=CORREL(INDEX(J1:K1+0,2),{3})', '#N/A'],
                    'M69' => ['=VLOOKUP(10,INDEX(J1:K1+0,2),1,FALSE)', '#N/A'],
                    'M70' => ['=ROWS(INDEX({2,10},99))', '#REF!'],
                    'M71' => ['=ROWS(INDEX({2,#N/A},2))', '#N/A'],
                    'M72' => ['=SUMXMY2(IF(TRUE,INDEX({2,10},2),0),{3})', 49],
                    'M73' => ['=ARRAYTOTEXT(IF(TRUE,INDEX({2,10},2),0))', '10'],
                    'M74' => ['=SUMXMY2(CHOOSE(1,INDEX({2,10},2)),{3})', 49],
                    'M75' => ['=SUMXMY2(IFERROR(INDEX({2,10},2),{5}),{3})', 49],
                    'M76' => ['=SUMXMY2(IFNA(INDEX({2,10},2),{5}),{3})', 49],
                    'M77' => ['=SUMXMY2(SWITCH(1,1,INDEX({2,10},2)),{3})', 49],
                    'M78' => ['=SUMXMY2(IFS(TRUE,INDEX({2,10},2)),{3})', 49],
                    'M79' => ['=SUM(FILTER(IF(TRUE,INDEX({2,10},2),{5}),{TRUE}))', 10],
                    'M80' => ['=SUMXMY2(IFERROR(INDEX(A1:B1,2),A1),{3})', 49],
                    'M81' => ['=SUMXMY2(SWITCH(1,1,INDEX(A1:B1,2)),{3})', 49],
                    'M82' => ['=SUMXMY2(IFS(TRUE,INDEX(A1:B1,2)),{3})', 49],
                    'M83' => ['=LOOKUP(10,{10},INDEX(A1:B1,2))', 10],
                    'M84' => ['=LOOKUP(2,{2},INDEX({2,10},2))', 10],
                    'M85' => ['=LOOKUP(10,INDEX({2,10},2),{99})', 99],
                    'M86' => ['=LOOKUP(10,INDEX(A1:B1,2),{99})', 99],
                    'M87' => ['=LOOKUP(2,A1:A1,B1)', 10],
                    'M88' => ['=SUBTOTAL(109,XLOOKUP(10,TOROW(A1:B1),Other2!A1:B2))', 30],
                    'M89' => ['=SUBTOTAL(9,XLOOKUP(10,TOROW(A1:B1),Other2!A1:B2))', 130],
                    'M90' => ['=SUBTOTAL(109,XLOOKUP(10,UNIQUE(A1:B1),Other2!A1:B2))', 30],
                    'M91' => ['=SUBTOTAL(9,XLOOKUP(10,UNIQUE(A1:B1),Other2!A1:B2))', 130],
                    'M92' => ['=SUBTOTAL(109,XLOOKUP(10,UNIQUE({2,10},TRUE),Other2!A1:B2))', 30],
                    'M93' => ['=AVERAGE(4,INDEX(D1:E1,{2}))', 4],
                    'M94' => ['=COUNT(INDEX(D1:E1,{2}))', 0],
                    'M95' => ['=AVERAGE(4,INDEX(F1:G1,{2}))', 4],
                    'M96' => ['=COUNT(INDEX(F1:G1,{2}))', 0],
                    'M97' => ['=SUM(FILTER(A1,INDEX({FALSE,"abc"},{2})))', '#VALUE!'],
                    'M98' => ['=VLOOKUP(2,UNIQUE(A1),1,FALSE)', 2],
                    'M99' => ['=VLOOKUP(2,TOROW(A1:B1),2,FALSE)', 10],
                    'M100' => ['=VLOOKUP(10,INDEX(A1:B1,{2}),1,FALSE)', 10],
                    'M101' => ['=HLOOKUP(10,TOROW(A1:B1),1,FALSE)', 10],
                    'M102' => ['=INDEX(SORTBY({10,2},TOROW({2,1})),1,1)', 2],
                ];
                $spreadsheet->addNamedFormula(new NamedFormula('NF_IdxScalar', $sheet, '=INDEX({2,10},2)'));
                $cases['M103'] = ['=SUMXMY2(NF_IdxScalar,{3})', 49];
                $cases['M104'] = ['=ISREF(NF_IdxScalar)', false];
                foreach ($cases as $coord => [$formula]) {
                    $sheet->setCellValue($coord, $formula);
                }
                foreach ($cases as $coord => [$formula, $expected]) {
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($label)");
                }

                $arrayShapeCases = [
                    'P10' => ['=UNIQUE(TOROW(A1:A2))', $isArrayMode ? [2, 7] : 2],
                    'P14' => ['=UNIQUE(UNIQUE(A1:B1))', $isArrayMode ? [2, 10] : 2],
                    'P18' => ['=UNIQUE(TOROW({2,2}),FALSE,TRUE)', $isArrayMode ? [2, 2] : 2],
                    'P22' => ['=VSTACK(UNIQUE(A1),5)', $isArrayMode ? [[2], [5]] : 2],
                    'P26' => ['=CHOOSECOLS(UNIQUE(A1),1)', $isArrayMode ? [[2]] : 2],
                ];
                foreach ($arrayShapeCases as $coord => [$formula]) {
                    $sheet->setCellValue($coord, $formula);
                }
                foreach ($arrayShapeCases as $coord => [$formula, $expected]) {
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($label)");
                }
                $spreadsheet->disconnectWorksheets();
            } finally {
                Calculation::setArrayReturnType($previousMode);
            }
        }
    }

    public function testRoundThirteenSwitchIfIndexScalarXLookupPairedArrayAndFilterRegressions(): void
    {
        $helper = new ArrayArgumentHelper();
        $helper->initialise([1 => 3, 2 => [[1, 2]], 3 => [[1, 2]]]);
        self::assertSame([2, 3], $helper->getMatrixPair());

        $modes = [
            'gv' => [Calculation::RETURN_ARRAY_AS_VALUE, null],
            'ga' => [Calculation::RETURN_ARRAY_AS_ARRAY, null],
            'ia' => [Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY],
            'iv' => [Calculation::RETURN_ARRAY_AS_ARRAY, Calculation::RETURN_ARRAY_AS_VALUE],
        ];
        foreach ($modes as $label => [$globalMode, $instanceMode]) {
            $previousMode = Calculation::getArrayReturnType();
            Calculation::setArrayReturnType($globalMode);

            try {
                $spreadsheet = new Spreadsheet();
                if ($instanceMode !== null) {
                    Calculation::getInstance($spreadsheet)->setInstanceArrayReturnType($instanceMode);
                }
                $sheet = $spreadsheet->getActiveSheet();
                $sheet->fromArray([[2, 10], [7, 20]], null, 'A1');
                $sheet->fromArray([[1, 2], [2, 1]], null, 'C1');
                $sheet->setCellValueExplicit('H1', '10', DataType::TYPE_STRING);
                $other = $spreadsheet->createSheet();
                $other->setTitle('OtherAsym');
                $other->fromArray([[10, 30], [99, 100]], null, 'A1');
                $other->getRowDimension(2)->setVisible(false);
                $spreadsheet->addNamedFormula(new NamedFormula('NF_SwitchIdx', $sheet, '=SWITCH($A$1,2,INDEX({2,10},2),0)'));

                $cases = [
                    'Z1' => ['=SUMXMY2(SWITCH(A1,2,INDEX({2,10},2),0),{3})', 49],
                    'Z2' => ['=SUMXMY2(SWITCH(A1,99,0,INDEX({2,10},2)),{3})', 49],
                    'Z3' => ['=SUMXMY2(SWITCH(A1,2,INDEX(A1:B1,2),0),{3})', 49],
                    'Z4' => ['=SUMXMY2(NF_SwitchIdx,{3})', 49],
                    'Z5' => ['=ARRAYTOTEXT(SWITCH(A1,2,INDEX(A1:B1,2),0))', '10'],
                    'Z6' => ['=ARRAYTOTEXT(SWITCH(A1,2,INDEX({2,10},2)))', '10'],
                    'Z7' => ['=CHITEST(SWITCH(A1,2,INDEX({2,10},2)),{3})', '#NUM!'],
                    'Z8' => ['=COVAR(SWITCH(A1,2,INDEX({2,10},2)),{3})', '#DIV/0!'],
                    'Z9' => ['=SUM(FILTER(SWITCH(A1,2,INDEX({2,10},2),0),{TRUE}))', 10],
                    'Z10' => ['=ROWS(SWITCH(A1,2,INDEX({2,10},2)))', 1],
                    'Z11' => ['=VLOOKUP(10,SWITCH(A1,2,INDEX({2,10},2)),1,FALSE)', 10],
                    'Z12' => ['=LOOKUP(10,SWITCH(A1,2,INDEX({2,10},2)),{99})', 99],
                    'Z13' => ['=CORREL(SWITCH(A1,2,INDEX({2,10},2)),{3})', '#DIV/0!'],
                    'Z14' => ['=ARRAYTOTEXT(SWITCH(A1,2,INDEX({2,#N/A},2)))', '#N/A'],
                    'Z15' => ['=SUMXMY2(IF("TRUE",INDEX({2,10},2),0),{3})', 49],
                    'Z16' => ['=SUMXMY2(IF("abc",INDEX({2,10},2),0),{3})', 49],
                    'Z17' => ['=SUMXMY2(IF(C9,INDEX({2,10},2),0),{3})', 49],
                    'Z18' => ['=ARRAYTOTEXT(IF(C9,INDEX({2,10},2),0))', '10'],
                    'Z19' => ['=SUM(FILTER(IF(C9,INDEX({2,10},2),{5}),{TRUE}))', 10],
                    'Z20' => ['=ROWS(IF(C9,INDEX({2,10},2),0))', 1],
                    'Z21' => ['=VLOOKUP(10,IF(C9,INDEX({2,10},2),0),1,FALSE)', 10],
                    'Z22' => ['=LOOKUP(10,IF(C9,INDEX({2,10},2),0),{99})', 99],
                    'Z23' => ['=SUM(IF(C9,{"10"},0))', 0],
                    'Z24' => ['=SUBTOTAL(109,IF(C9,OtherAsym!A2,A1))', 0],
                    'Z25' => ['=SUM(IF(C9,H1,0))', 0],
                    'Z26' => ['=ROWS(INDEX(1/0,1))', '#DIV/0!'],
                    'Z27' => ['=ROWS(INDEX(1/0,1,1))', '#DIV/0!'],
                    'Z28' => ['=ROWS(INDEX(NA(),1))', '#N/A'],
                    'Z29' => ['=ROWS(INDEX(5,1))', '#VALUE!'],
                    'Z30' => ['=COLUMNS(INDEX(5,1))', '#VALUE!'],
                    'Z31' => ['=ROWS(INDEX({2,10},0,99))', '#REF!'],
                    'Z32' => ['=COLUMNS(INDEX(A1:B1,99,0))', '#REF!'],
                    'Z33' => ['=SUM(IFERROR(INDEX(A1:B1,0,99),"10"))', 10],
                    'Z34' => ['=ROWS(INDEX(A1:B1,-1,0))', '#VALUE!'],
                    'Z35' => ['=ROWS(XLOOKUP(A1:A2,A1:A2,B1:B2))', 2],
                    'Z36' => ['=COLUMNS(XLOOKUP(A1:A2,A1:A2,B1:B2))', 1],
                    'Z37' => ['=SUM(XLOOKUP(20,XLOOKUP(A1:A2,A1:A2,B1:B2),OtherAsym!A1:A2))', 99],
                    'Z38' => ['=SUBTOTAL(9,XLOOKUP(20,XLOOKUP(A1:A2,A1:A2,B1:B2),OtherAsym!A1:B2))', 199],
                    'Z39' => ['=SUBTOTAL(109,XLOOKUP(20,XLOOKUP(A1:A2,A1:A2,B1:B2),OtherAsym!A1:B2))', 0],
                    'Z40' => ['=SUM(INDEX(A1:B2,C1:C2,D1:D2))', 17],
                    'Z41' => ['=SUM(INDEX(A1:B2,C1:C2+0,D1:D2+0))', 17],
                    'Z42' => ['=SUM(INDEX(A1:B2,{1;2},{2;1}))', 17],
                    'Z43' => ['=SUM(INDEX(A1:B2,C1:D2,C1:C2))', 39],
                    'Z44' => ['=SUM(INDEX(A1:B2,TOROW({1,2}),TOROW({2,1})))', 17],
                    'Z45' => ['=SUM(FILTER(A1:B2,C1))', '#VALUE!'],
                    'Z46' => ['=SUM(FILTER(A1:B2,TRUE))', '#VALUE!'],
                    'Z47' => ['=SUM(FILTER(A1:B2,C1:D2))', '#VALUE!'],
                    'Z48' => ['=INDEX(SORTBY({10,2;20,4},TOROW({2,1})),1,1)', 2],
                    'Z49' => ['=INDEX(SORTBY({10,2;20,4;30,6},TOROW({2,1})),1,1)', 2],
                    'Z50' => ['=INDEX(SORTBY({10,2;20,4},UNIQUE({2,1})),1,1)', 2],
                    'Z51' => ['=INDEX(SORTBY(A1:B2,TOROW({2,1})),1,1)', 10],
                ];
                foreach ($cases as $coord => [$formula]) {
                    $sheet->setCellValue($coord, $formula);
                }
                foreach ($cases as $coord => [$formula, $expected]) {
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($label)");
                }
                $spreadsheet->disconnectWorksheets();
            } finally {
                Calculation::setArrayReturnType($previousMode);
            }
        }
    }

    public function testRound14XLookupFilterTorowChooseRowsAndAggregates(): void
    {
        $modes = [
            'gv' => [Calculation::RETURN_ARRAY_AS_VALUE, null],
            'ga' => [Calculation::RETURN_ARRAY_AS_ARRAY, null],
            'ia' => [Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY],
            'iv' => [Calculation::RETURN_ARRAY_AS_ARRAY, Calculation::RETURN_ARRAY_AS_VALUE],
        ];
        foreach ($modes as $label => [$globalMode, $instanceMode]) {
            $previousMode = Calculation::getArrayReturnType();
            Calculation::setArrayReturnType($globalMode);

            try {
                $spreadsheet = new Spreadsheet();
                $calc = Calculation::getInstance($spreadsheet);
                if ($instanceMode !== null) {
                    $calc->setInstanceArrayReturnType($instanceMode);
                }
                $sheet = $spreadsheet->getActiveSheet();
                $sheet->fromArray([[2, 10], [7, 20]], null, 'A1');
                $sheet->fromArray([[1, 2], [2, 1]], null, 'C1');
                $sheet->fromArray([[1, 10], [2, 20], [3, 30]], null, 'E1');
                $sheet->fromArray([[1, 2], [2, 3], [3, 1]], null, 'K1');
                $sheet->setCellValueExplicit('H1', '10', DataType::TYPE_STRING);
                $sheet->setCellValue('I1', '=1/0');
                $sheet->setCellValue('C9', true);

                $other = $spreadsheet->createSheet();
                $other->setTitle('OtherAsym');
                $other->fromArray([[10, 30], [99, 100]], null, 'A1');

                $cases = [
                    'Z1' => ['=SUM(IF(A1,INDEX({2,"10"},2),0))', 10],
                    'Z2' => ['=PRODUCT(IF(A1,INDEX({2,"10"},2),0),3)', 30.0],
                    'Z3' => ['=GEOMEAN(IF(A1,INDEX({2,"10"},2),0),40)', 20.0],
                    'Z4' => ['=SUBTOTAL(9,IF(A1,INDEX({2,"10"},2),0))', 10],
                    'Z5' => ['=SUM(IF(C9,INDEX({2,"10"},2),0))', 10],
                    'Z6' => ['=SUM(CHOOSE(C1,INDEX({2,"10"},2),0))', 10],
                    'Z7' => ['=SUM(IFS(A1,INDEX({2,"10"},2)))', 10],
                    'Z8' => ['=ARRAYTOTEXT(XLOOKUP(A1:A2,A1:A2,OtherAsym!A1:B2))', '10, 30, 99, 100'],
                    'Z9' => ['=COLUMNS(XLOOKUP(A1:A2,A1:A2,OtherAsym!A1:B2))', 2],
                    'Z10' => ['=INDEX(XLOOKUP(A1:A2,A1:A2,OtherAsym!A1:B2),1,2)', 30],
                    'Z11' => ['=INDEX(XLOOKUP(A1:A2,A1:A2,OtherAsym!A1:B2),1,1)', 10],
                    'Z12' => ['=SUM(INDEX(XLOOKUP(A1:A2,A1:A2,OtherAsym!A1:B2),2,1))', 99],
                    'Z13' => ['=SUM(INDEX(XLOOKUP(A1:A2,A1:A2,OtherAsym!A1:B2),2,2))', 100],
                    'Z14' => ['=ROWS(INDEX(A1:B2,TOROW({1,2}),TOROW({2,1})))', 1],
                    'Z15' => ['=COLUMNS(INDEX(A1:B2,TOROW({1,2}),TOROW({2,1})))', 2],
                    'Z16' => ['=ARRAYTOTEXT(INDEX(A1:B2,TOROW({1,2}),TOROW({2,1})),1)', '{10,7}'],
                    'Z17' => ['=SUM(INDEX(A1:B2,C1:C2,TOROW({2,1})))', 39],
                    'Z18' => ['=SUM(INDEX(A1:B2,TOROW({1,2}),{1;2}))', 39],
                    'Z19' => ['=SUM(INDEX(A1:B2,TOROW({1,2}),{1,2}))', 22],
                    'Z20' => ['=INDEX(INDEX(A1:B2,C1:D2,TOROW({1,2})),1,2)', 20],
                    'Z21' => ['=SUM(INDEX(E1:F3,K1:L3,TOROW({1,2})))', 66],
                    'Z22' => ['=SUM(INDEX(E1:F3,TOROW({1,2,3}),{1;2}))', 66],
                    'Z23' => ['=COUNT(IF(A1,INDEX(H1:I1,1),0))', 0],
                    'Z24' => ['=AVERAGE(4,IF(A1,INDEX(H1:I1,1),0))', 4],
                    'Z25' => ['=SUMXMY2(XLOOKUP(999,A1:A2,B1:B2,INDEX({2,10},2)),{3})', 49],
                    'Z26' => ['=ARRAYTOTEXT(XLOOKUP(999,A1:A2,B1:B2,INDEX({2,10},2)))', '10'],
                    'Z27' => ['=COVAR(XLOOKUP(999,A1:A2,B1:B2,INDEX({2,10},2)),{3})', '#DIV/0!'],
                    'Z28' => ['=CHITEST(XLOOKUP(999,A1:A2,B1:B2,INDEX({2,10},2)),{3})', '#NUM!'],
                    'Z29' => ['=SUM(FILTER(XLOOKUP(999,A1:A2,B1:B2,INDEX({2,10},2)),{TRUE}))', 10],
                    'Z30' => ['=ROWS(XLOOKUP(999,A1:A2,B1:B2,INDEX({2,10},2)))', 1],
                    'Z31' => ['=VLOOKUP(10,XLOOKUP(999,A1:A2,B1:B2,INDEX({2,10},2)),1,FALSE)', 10],
                    'Z32' => ['=LOOKUP(10,XLOOKUP(999,A1:A2,B1:B2,INDEX({2,10},2)),{99})', 99],
                    'Z33' => ['=SUMXMY2(FILTER(A1:A2,{FALSE;FALSE},INDEX({2,10},2)),{3})', 49],
                    'Z34' => ['=ARRAYTOTEXT(FILTER(A1:A2,{FALSE;FALSE},INDEX({2,10},2)))', '10'],
                    'Z35' => ['=ROWS(FILTER(A1:A2,{FALSE;FALSE},INDEX({2,10},2)))', 1],
                    'Z36' => ['=SUM(FILTER(A1:A2,{FALSE;FALSE},H1))', 10],
                    'Z37' => ['=INDEX(SORTBY({10;20;30},CHOOSE(1,{3;1;2},0)),1,1)', 20],
                    'Z38' => ['=INDEX(SORTBY({10,100;20,200;30,300},CHOOSE(1,{3;1;2},0)),1,1)', 20],
                    'Z39' => ['=INDEX(SORTBY({10,100;20,200},CHOOSE(1,{2;1},0)),1,1)', 20],
                    'Z40' => ['=ROWS(CHOOSE(1,{2;1},0))', 2],
                    'Z41' => ['=COLUMNS(CHOOSE(1,{2;1},0))', 1],
                    'Z42' => ['=ROWS(INDEX({#DIV/0!},1,1))', '#DIV/0!'],
                    'Z43' => ['=ROWS(SWITCH(A1,2,I1))', '#DIV/0!'],
                    'Z44' => ['=ROWS(IFNA(I1,0))', '#DIV/0!'],
                    'Z45' => ['=ROWS(IFERROR(1/0,I1))', '#DIV/0!'],
                    'Z46' => ['=ROWS(IFS(TRUE,I1))', '#DIV/0!'],
                    'Z47' => ['=ROWS(IF(TRUE,I1,0))', 1],
                    'Z48' => ['=ROWS({#DIV/0!})', 1],
                    'Z49' => ['=ARRAYTOTEXT(SWITCH(A1,2,INDEX({2,#N/A},2)))', '#N/A'],
                    'Z50' => ['=SUM(FILTER(A1:A2,TRUE))', 9],
                    'Z51' => ['=SUM(FILTER(A1:B1,TRUE))', 12],
                    'Z52' => ['=ROWS(INDEX(H1:I1,2))', 1],
                    'Z53' => ['=ROWS(INDEX(H1:I1,1,2))', 1],
                    'Z54' => ['=COLUMNS(INDEX({2,#N/A},2))', '#N/A'],
                    'Z55' => ['=ROWS(INDEX({2,#N/A},1,2))', '#N/A'],
                ];
                foreach ($cases as $coord => [$formula]) {
                    $sheet->setCellValue($coord, $formula);
                }
                foreach ($cases as $coord => [$formula, $expected]) {
                    self::assertEquals($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($label)");
                }
                $spreadsheet->disconnectWorksheets();
            } finally {
                Calculation::setArrayReturnType($previousMode);
            }
        }
    }

    public function testRound15XlookupRectangularDataTestRefIfErrorAndAggregateParity(): void
    {
        $modes = [
            'gv' => [Calculation::RETURN_ARRAY_AS_VALUE, null],
            'ga' => [Calculation::RETURN_ARRAY_AS_ARRAY, null],
            'ia' => [Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY],
            'iv' => [Calculation::RETURN_ARRAY_AS_ARRAY, Calculation::RETURN_ARRAY_AS_VALUE],
        ];
        foreach ($modes as $label => [$globalMode, $instanceMode]) {
            $previousMode = Calculation::getArrayReturnType();
            Calculation::setArrayReturnType($globalMode);

            try {
                $spreadsheet = new Spreadsheet();
                $calc = Calculation::getInstance($spreadsheet);
                if ($instanceMode !== null) {
                    $calc->setInstanceArrayReturnType($instanceMode);
                }
                $sheet = $spreadsheet->getActiveSheet();
                $sheet->setTitle('Sheet');
                $sheet->setCellValue('A1', 2);
                $sheet->setCellValue('A2', 7);
                $sheet->setCellValue('B1', 10);
                $sheet->setCellValue('B2', 20);
                $sheet->setCellValue('C1', 1);
                $sheet->setCellValue('E1', 1);
                $sheet->setCellValue('F1', 10);
                $sheet->setCellValue('E2', 2);
                $sheet->setCellValue('F2', 20);
                $sheet->setCellValue('E3', 3);
                $sheet->setCellValue('F3', 30);
                $sheet->setCellValueExplicit('H1', '10', DataType::TYPE_STRING);
                $sheet->setCellValue('I1', '=1/0');
                $sheet->setCellValue('J1', '=NA()');
                $sheet->setCellValue('J4', false);
                $sheet->setCellValue('N1', null);

                $other = $spreadsheet->createSheet();
                $other->setTitle('OtherAsym');
                $other->setCellValue('A1', 10);
                $other->setCellValue('B1', 30);
                $other->setCellValue('A2', 99);
                $other->setCellValue('B2', 100);

                $spreadsheet->addNamedFormula(new NamedFormula('NF_IFERR_I1', $sheet, '=IFERROR(1/0,$I$1)'));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_IFNA_I1', $sheet, '=IFNA($I$1,0)'));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_SWITCH_I1', $sheet, '=SWITCH($A$1,2,$I$1)'));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_IFS_I1', $sheet, '=IFS($A$1,$I$1)'));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_IFERR_CELL_I1', $sheet, '=IFERROR($I$1,$I$1)'));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_INDEX_VERT_ERR', $sheet, '=INDEX({2;#N/A},2)'));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_IFERR_H1', $sheet, '=IFERROR(1/0,$H$1)'));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_XLOOKUP_H1', $sheet, '=XLOOKUP(999,$A$1:$A$2,$B$1:$B$2,$H$1)'));
                $spreadsheet->addNamedFormula(new NamedFormula('NF_FILTER_H1', $sheet, '=FILTER($A$1:$A$2,{FALSE;FALSE},$H$1)'));

                $cases = [
                    // Horizontal XLOOKUP column-binding & rectangular mixed hit/miss matrices
                    ['=INDEX(XLOOKUP(A1:B1,A1:B1,OtherAsym!A1:B2),1,2)', 30],
                    ['=INDEX(XLOOKUP(A1:B1,A1:B1,OtherAsym!A1:B2),2,1)', 99],
                    ['=INDEX(XLOOKUP(A1:B1,A1:B1,OtherAsym!A1:B2),2,2)', 100],
                    ['=ARRAYTOTEXT(XLOOKUP(A1:B1,A1:B1,OtherAsym!A1:B2),1)', '{10,30;99,100}'],
                    ['=ARRAYTOTEXT(XLOOKUP({2,999},A1:A2,B1:B2,H1),1)', '{10,"10"}'],
                    ['=ARRAYTOTEXT(XLOOKUP(A1:B1,A1:A2,OtherAsym!A1:B2))', '10, 30, #N/A, #N/A'],
                    ['=ARRAYTOTEXT(XLOOKUP({2,999},A1:A2,OtherAsym!A1:B2,0),1)', '{10,30;0,0}'],
                    ['=ARRAYTOTEXT(XLOOKUP({999,2},A1:A2,OtherAsym!A1:B2))', '#N/A, #N/A, 10, 30'],
                    ['=ARRAYTOTEXT(XLOOKUP(TOROW({2,999}),A1:A2,OtherAsym!A1:B2),1)', '{10,30;#N/A,#N/A}'],
                    ['=ARRAYTOTEXT(XLOOKUP({2,999},A1:B1,OtherAsym!A1:B2),1)', '{10,#N/A;99,#N/A}'],
                    ['=ARRAYTOTEXT(XLOOKUP({2,999},A1:B1,OtherAsym!A1:B2,0),1)', '{10,0;99,0}'],
                    ['=INDEX(XLOOKUP({2;999},A1:A2,OtherAsym!A1:B2),2,2)', '#N/A'],
                    ['=INDEX(XLOOKUP({2;999},A1:A2,OtherAsym!A1:B2,0),2,2)', 0],
                    ['=INDEX(XLOOKUP({999;2},A1:A2,OtherAsym!A1:B2),2,2)', 30],
                    // Horizontal 1D array arithmetic preservation in dataTestReference
                    ['=SUM(XLOOKUP({999,2},A1:A2,B1:B2,A1))', 12],
                    ['=SUM(XLOOKUP({999,2},A1:A2,B1:B2,A1)+0)', 12],
                    ['=SUM(TOROW({2,7})+0)', 9],
                    ['=ROWS(TOROW({2,7})+0)', 1],
                    ['=COLUMNS(TOROW({2,7})+0)', 2],
                    // IFERROR/IFNA/IFS fallback shape restoration in value mode
                    ['=ARRAYTOTEXT(IFERROR(I1,A1))', '2'],
                    ['=ARRAYTOTEXT(IFERROR(I1,H1))', '10'],
                    ['=ARRAYTOTEXT(IFNA(J1,A1))', '2'],
                    ['=ARRAYTOTEXT(UNIQUE(IFERROR(I1,A1)))', '2'],
                    ['=VLOOKUP(2,IFERROR(I1,A1),1,FALSE)', 2],
                    ['=VLOOKUP(2,IFNA(J1,A1),1,FALSE)', 2],
                    ['=ROWS(IFERROR(I1,{3;1;2}))', 3],
                    ['=ROWS(IFNA(J1,{3;1;2}))', 3],
                    ['=ROWS(IFS(A1,{3;1;2}))', 3],
                    ['=INDEX(SORTBY({10;20;30},IFERROR(I1,{3;1;2})),1,1)', 20],
                    ['=INDEX(SORTBY({10;20;30},IFNA(J1,{3;1;2})),1,1)', 20],
                    ['=ROWS(IFERROR(I1,OtherAsym!A1:B2))', 2],
                    ['=INDEX(IFERROR(I1,OtherAsym!A1:B2),1,2)', 30],
                    ['=INDEX(IFNA(J1,OtherAsym!A1:B2),1,2)', 30],
                    ['=INDEX(IFS(A1,OtherAsym!A1:B2),1,2)', 30],
                    // *IF/*IFS/COUNTBLANK single-cell reference preservation & ROWS(I1)/COUNTIF(A1,2)
                    ['=COUNTIF(IF(A1,INDEX(A1:B1,2),A1),10)', 1],
                    ['=SUMIF(IF(A1,INDEX(A1:B1,2),A1),10)', 10.0],
                    ['=AVERAGEIF(IF(A1,INDEX(A1:B1,2),A1),10)', 10],
                    ['=COUNTBLANK(IF(A1,INDEX(A1:B1,2),A1))', 0],
                    ['=COUNTIFS(IF(A1,INDEX(A1:B1,2),A1),10)', 1],
                    ['=SUMIFS(IF(A1,INDEX(A1:B1,2),A1),IF(A1,INDEX(A1:B1,2),A1),10)', 10.0],
                    ['=COUNTIF(CHOOSE(C1,INDEX(A1:B1,2),A1),10)', 1],
                    ['=COUNTIF(IF(A1,XLOOKUP(2,A1:A2,B1:B2),A1),10)', 1],
                    ['=COUNTIF(CHOOSE(C1,XLOOKUP(2,A1:A2,B1:B2),A1),10)', 1],
                    ['=ROWS(I1)', 1],
                    ['=COUNTIF(A1,2)', 1],
                    // ROWS/COLUMNS error-scalar propagation through NamedFormulas
                    ['=ROWS(NF_IFERR_I1)', '#DIV/0!'],
                    ['=COLUMNS(NF_IFERR_I1)', '#DIV/0!'],
                    ['=ROWS(NF_IFNA_I1)', '#DIV/0!'],
                    ['=ROWS(NF_SWITCH_I1)', '#DIV/0!'],
                    ['=ROWS(NF_IFS_I1)', '#DIV/0!'],
                    ['=ROWS(NF_IFERR_CELL_I1)', '#DIV/0!'],
                    ['=ROWS(NF_INDEX_VERT_ERR)', '#N/A'],
                    ['=ROWS(INDEX({2;#N/A},2))', '#N/A'],
                    // Statistical aggregate parity & 2-arg vertical INDEX scalar unwrapping
                    ['=COUNT(A1&"0")', 1],
                    ['=AVERAGE(4,A1&"0")', 12],
                    ['=COUNT(IFERROR(1/0,H1))', 1],
                    ['=COUNT(IFERROR(I1,H1))', 1],
                    ['=COUNT(IFNA(J1,H1))', 1],
                    ['=COUNT(SWITCH(A1,2,H1))', 1],
                    ['=COUNT(XLOOKUP(999,A1:A2,B1:B2,H1))', 1],
                    ['=COUNT(FILTER(A1:A2,{FALSE;FALSE},H1))', 1],
                    ['=COUNT(NF_IFERR_H1)', 1],
                    ['=COUNT(NF_XLOOKUP_H1)', 1],
                    ['=COUNT(NF_FILTER_H1)', 1],
                    ['=AVERAGE(4,IFERROR(1/0,H1))', 7],
                    ['=AVERAGE(4,XLOOKUP(999,A1:A2,B1:B2,H1))', 7],
                    ['=AVERAGE(4,FILTER(A1:A2,{FALSE;FALSE},H1))', 7],
                    ['=COUNT(INDEX({2;"10"},2))', 1],
                    ['=COUNT(INDEX({2,"10"},2))', 1],
                    ['=AVERAGE(4,INDEX({"2";"10"},2))', 7],
                    ['=COUNT(IF(A1,INDEX({2;"10"},2),0))', 1],
                    ['=COUNT(CHOOSE(C1,INDEX({2;"10"},2),0))', 1],
                    // FILTER explicit blank if_empty
                    ['=FILTER(A1:A2,{FALSE;FALSE},N1)', 0],
                    ['=ARRAYTOTEXT(FILTER(A1:A2,{FALSE;FALSE},N1))', '0'],
                ];
                $r = 1;
                foreach ($cases as [$formula, $expected]) {
                    $coord = 'P' . $r;
                    $sheet->setCellValue($coord, $formula);
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($label)");
                    $r += 2;
                }

                // COUNTIF on calculated vertical 2-arg INDEX must reject non-reference consistently
                $sheet->setCellValue('Q1', '=COUNTIF(INDEX({2;10},2),10)');
                $threw = false;

                try {
                    $sheet->getCell('Q1')->getCalculatedValue();
                } catch (\PhpOffice\PhpSpreadsheet\Calculation\Exception) {
                    $threw = true;
                }
                self::assertTrue($threw, "COUNTIF(INDEX({2;10},2),10) must reject non-reference ($label)");

                $spreadsheet->disconnectWorksheets();
            } finally {
                Calculation::setArrayReturnType($previousMode);
            }
        }
    }

    public function testRound16RowOrientationSubtotalBranchAndParityRegressions(): void
    {
        $configs = [
            'gv' => [Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_VALUE],
            'ga' => [Calculation::RETURN_ARRAY_AS_ARRAY, Calculation::RETURN_ARRAY_AS_ARRAY],
            'ia' => [Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY],
            'iv' => [Calculation::RETURN_ARRAY_AS_ARRAY, Calculation::RETURN_ARRAY_AS_VALUE],
        ];

        foreach ($configs as $label => [$globalMode, $instanceMode]) {
            $previousMode = Calculation::getArrayReturnType();
            Calculation::setArrayReturnType($globalMode);

            try {
                $spreadsheet = new Spreadsheet();
                Calculation::getInstance($spreadsheet)->setInstanceArrayReturnType($instanceMode);
                $sheet = $spreadsheet->getActiveSheet();
                $sheet->setCellValue('A1', 2);
                $sheet->setCellValue('A2', 7);
                $sheet->setCellValue('B1', 10);
                $sheet->setCellValue('B2', 20);
                $sheet->setCellValue('C1', 1);
                $sheet->fromArray([[1, 10], [2, 20], [3, 30]], null, 'E1');
                $sheet->setCellValueExplicit('H1', '10', DataType::TYPE_STRING);
                $sheet->setCellValue('I1', '=1/0');
                $sheet->setCellValue('I2', 5);
                $sheet->setCellValue('J1', '=NA()');
                $sheet->setCellValue('J4', false);
                $sheet->setCellValue('J2', 5);
                $sheet->setCellValue('N1', null);

                $other = $spreadsheet->createSheet();
                $other->setTitle('OtherAsym');
                $other->fromArray([[10, 30], [99, 100]], null, 'A1');
                $spreadsheet->setActiveSheetIndex(0);
                $spreadsheet->addNamedFormula(new NamedFormula('NF_N1', $sheet, '=IFERROR(1/0,$N$1)'));

                $cases = [
                    // 1xN reference-bearing XLOOKUP & unary -/% orientation
                    ['=SUM(XLOOKUP(2,A1:A2,OtherAsym!A1:B2)*{1,2})', 70],
                    ['=ROWS(XLOOKUP(2,A1:A2,OtherAsym!A1:B2))', 1],
                    ['=COLUMNS(XLOOKUP(2,A1:A2,OtherAsym!A1:B2))', 2],
                    ['=ROWS(IF(A1,XLOOKUP(2,A1:A2,OtherAsym!A1:B2),A1))', 1],
                    ['=ARRAYTOTEXT(XLOOKUP(2,A1:A2,OtherAsym!A1:B2)+0,1)', '{10,30}'],
                    ['=INDEX(XLOOKUP(2,A1:A2,OtherAsym!A1:B2)+0,1,2)', 30],
                    ['=INDEX(XLOOKUP(2,A1:A2,OtherAsym!A1:B2),1,2)', 30],
                    ['=ARRAYTOTEXT(XLOOKUP(2,A1:A2,OtherAsym!A1:B2)&"x",1)', '{"10x","30x"}'],
                    ['=SUM(-TOROW({2,7})*{1,2})', -16],
                    ['=ROWS(-TOROW({2,7}))', 1],
                    ['=COLUMNS(-TOROW({2,7}))', 2],
                    ['=INDEX(-TOROW({2,7}),1,2)', -7],
                    ['=ARRAYTOTEXT(-TOROW({2,7}),1)', '{-2,-7}'],
                    ['=ROWS(TOROW({2,7})%)', 1],
                    ['=COLUMNS(TOROW({2,7})%)', 2],
                    ['=ARRAYTOTEXT(TOROW({2,7})%,1)', '{0.02,0.07}'],
                    ['=ROWS(-UNIQUE({2,7},TRUE))', 1],
                    ['=ROWS(-XLOOKUP({999,2},A1:A2,B1:B2,A1))', 1],
                    // SUBTOTAL visible error propagation across non-count codes
                    ['=SUBTOTAL(1,INDEX(I1:I2,1,1),A1)', '#DIV/0!'],
                    ['=SUBTOTAL(101,XLOOKUP(2,A1:A2,I1:I2),A1)', '#DIV/0!'],
                    ['=SUBTOTAL(8,INDEX(I1:I2,1,1),A1)', '#DIV/0!'],
                    ['=SUBTOTAL(111,XLOOKUP(2,A1:A2,I1:I2),A1)', '#DIV/0!'],
                    ['=SUBTOTAL(2,INDEX(I1:I2,1,1),A1)', 1],
                    ['=SUBTOTAL(3,INDEX(I1:I2,1,1),A1)', 2],
                    // IFS unselected broadcast & scalar branch restoration
                    ['=SUM(IFS(FALSE,E1:F3,A1,5))', 5],
                    ['=PRODUCT(IFS(FALSE,E1:F3,A1,5))', 5.0],
                    ['=COUNT(IFS(FALSE,E1:F3,A1,5))', 1],
                    ['=SUM(IFS(FALSE,E1:F3,A1,"10"))', 10],
                    ['=SUM(IFS(N1,OtherAsym!A1:B2,TRUE,5))', 5],
                    ['=ROWS(IF(A1,5,6))', '#VALUE!'],
                    ['=ROWS(CHOOSE(C1,5,6))', '#VALUE!'],
                    ['=ROWS(IFERROR(I1,5))', '#VALUE!'],
                    ['=ROWS(IFNA(J1,5))', '#VALUE!'],
                    ['=ROWS(IFS(A1,5))', '#VALUE!'],
                    ['=IFERROR(A1,E1:F3)', 2],
                    // Blank N1 4-mode parity
                    ['=IF(A1,N1,0)', 0],
                    ['=PRODUCT(4,IF(A1,N1,0))', 4.0],
                    ['=GEOMEAN(4,IF(A1,N1,0))', 4.0],
                    ['=AVERAGE(4,IF(A1,N1,0))', 4],
                    ['=COUNTA(IF(A1,N1,1))', 0],
                    ['=ISBLANK(IF(A1,N1,1))', true],
                    ['=PRODUCT(4,IF(A1,,0))', 0.0],
                    ['=IFERROR(1/0,N1)', ''],
                    ['=IFERROR(I1,N1)', ''],
                    ['=IFNA(J1,N1)', ''],
                    ['=IFS(A1,N1)', ''],
                    ['=SUM(4,IFERROR(1/0,N1))', '#VALUE!'],
                    ['=SUM(4,IFERROR(I1,N1))', '#VALUE!'],
                    ['=SUM(4,IFNA(J1,N1))', '#VALUE!'],
                    ['=SUM(4,IFS(A1,N1))', '#VALUE!'],
                    ['=AVERAGE(4,IFERROR(1/0,N1))', '#VALUE!'],
                    ['=AVERAGE(4,IFERROR(I1,N1))', '#VALUE!'],
                    ['=AVERAGE(4,IFNA(J1,N1))', '#VALUE!'],
                    ['=AVERAGE(4,IFS(A1,N1))', '#VALUE!'],
                    ['=COUNT(IFERROR(1/0,N1))', 0],
                    ['=COUNT(NF_N1)', 0],
                    ['=IFERROR(N1,99)', 0],
                    ['=IFNA(N1,99)', 0],
                    // Single-cell VLOOKUP/HLOOKUP, ZTEST, and ARRAYTOTEXT scalar parity
                    ['=VLOOKUP(2,A1,1,FALSE)', 2],
                    ['=HLOOKUP(2,A1,1,FALSE)', 2],
                    ['=ARRAYTOTEXT(A1&"0",1)', '{"20"}'],
                    ['=ARRAYTOTEXT(IF(A1,10,20))', '10'],
                    ['=ARRAYTOTEXT(XLOOKUP(2,A1:A2,{10;20}))', '10'],
                    ['=ARRAYTOTEXT(SWITCH(A1,2,10))', '10'],
                    ['=ARRAYTOTEXT(FILTER(A1:A2,{FALSE;FALSE},10))', '10'],
                ];
                $r = 1;
                foreach ($cases as [$formula, $expected]) {
                    $coord = 'P' . $r;
                    $sheet->setCellValue($coord, $formula);
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($label)");
                    $r += 2;
                }

                $sheet->setCellValue('Q1', '=ZTEST(IFERROR(1/0,H1),5,1)');
                self::assertEqualsWithDelta(2.866515718125129e-7, $sheet->getCell('Q1')->getCalculatedValue(), 1e-12, "ZTEST ($label)");

                // Value-only selectors & 3-arg omitted-col calculated INDEX must reject range-required args in all 4 modes
                $rejectCases = [
                    '=COUNTIF(IFERROR(I1,A1),2)',
                    '=COUNTIF(IFNA(J1,A1),2)',
                    '=SUMIF(IFS(A1,A1),2)',
                    '=COUNTBLANK(IFERROR(I1,A1))',
                    '=COUNTIF(FILTER(A1:A2,{FALSE;FALSE},A1),2)',
                    '=COUNTIF(IFERROR(1/0,A1),2)',
                    '=COUNTIF(XLOOKUP(999,A1:A2,B1:B2,A1),2)',
                    '=COUNTIF(SWITCH(A1,2,A1),2)',
                    '=COUNTIF(IFERROR(1/0,IF(A1,A1,0)),2)',
                    '=SUMIF(IFERROR(1/0,A1),2)',
                    '=COUNTBLANK(IFERROR(1/0,N1))',
                    '=COUNTIF(INDEX({2;10},2,),10)',
                ];
                foreach ($rejectCases as $idx => $formula) {
                    $coord = 'R' . ($idx + 1);
                    $sheet->setCellValue($coord, $formula);
                    $threw = false;

                    try {
                        $sheet->getCell($coord)->getCalculatedValue();
                    } catch (\PhpOffice\PhpSpreadsheet\Calculation\Exception) {
                        $threw = true;
                    }
                    self::assertTrue($threw, "$formula must reject non-reference ($label)");
                }

                // ANCHORARRAY horizontal spills preserve 1xN row orientation in array mode
                if ($instanceMode === Calculation::RETURN_ARRAY_AS_ARRAY) {
                    $sheet->setCellValue('K5', '=TOROW({2,7})');
                    $sheet->setCellValue('K6', '=UNIQUE({2,7},TRUE)');
                    $sheet->setCellValue('K7', '=XLOOKUP(2,A1:A2,OtherAsym!A1:B2)');
                    $sheet->getCell('K5')->getCalculatedValue();
                    $sheet->getCell('K6')->getCalculatedValue();
                    $sheet->getCell('K7')->getCalculatedValue();
                    $anchorCases = [
                        ['=ROWS(K5#)', 1],
                        ['=COLUMNS(K5#)', 2],
                        ['=ARRAYTOTEXT(K5#+0,1)', '{2,7}'],
                        ['=INDEX(K5#+0,1,2)', 7],
                        ['=ROWS(K6#)', 1],
                        ['=COLUMNS(K6#)', 2],
                        ['=ROWS(K7#)', 1],
                        ['=COLUMNS(K7#)', 2],
                        ['=INDEX(K7#+0,1,2)', 30],
                    ];
                    foreach ($anchorCases as $idx => [$formula, $expected]) {
                        $coord = 'S' . ($idx + 1);
                        $sheet->setCellValue($coord, $formula);
                        self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($label)");
                    }
                }

                // Hidden row 1 is ignored by SUBTOTAL(101) while visible SUBTOTAL(1) propagates #DIV/0!
                $sheet->getRowDimension(1)->setVisible(false);
                $sheet->setCellValue('T1', '=SUBTOTAL(101,I1:I2,A2)');
                $sheet->setCellValue('T2', '=SUBTOTAL(1,I1:I2,A2)');
                Calculation::getInstance($spreadsheet)->clearCalculationCache();
                self::assertSame(6, $sheet->getCell('T1')->getCalculatedValue(), "hidden SUBTOTAL(101) ($label)");
                self::assertSame('#DIV/0!', $sheet->getCell('T2')->getCalculatedValue(), "visible SUBTOTAL(1) ($label)");

                $spreadsheet->disconnectWorksheets();
            } finally {
                Calculation::setArrayReturnType($previousMode);
            }
        }
    }

    public function testRound17SubtotalIfsOrientationAndRangeValidationParity(): void
    {
        $modes = [
            'gv' => [Calculation::RETURN_ARRAY_AS_VALUE, null],
            'ga' => [Calculation::RETURN_ARRAY_AS_ARRAY, null],
            'ia' => [Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY],
            'iv' => [Calculation::RETURN_ARRAY_AS_ARRAY, Calculation::RETURN_ARRAY_AS_VALUE],
        ];

        foreach ($modes as $label => [$globalMode, $instanceMode]) {
            $previousMode = Calculation::getArrayReturnType();

            try {
                Calculation::setArrayReturnType($globalMode);
                $spreadsheet = new Spreadsheet();
                $calc = Calculation::getInstance($spreadsheet);
                if ($instanceMode !== null) {
                    $calc->setInstanceArrayReturnType($instanceMode);
                }
                $effectiveIsArray = ($instanceMode ?? $globalMode) === Calculation::RETURN_ARRAY_AS_ARRAY;
                $sheet = $spreadsheet->getActiveSheet();
                $sheet->setCellValue('A1', 2);
                $sheet->setCellValue('A2', 7);
                $sheet->setCellValue('B1', 10);
                $sheet->setCellValue('B2', 20);
                $sheet->setCellValue('C1', 1);
                $sheet->setCellValueExplicit('D2', '', DataType::TYPE_STRING);
                $sheet->fromArray([[1, 2], [3, 4], [5, 6]], null, 'E1');
                // G1 intentionally blank, H1/H2 explicit text numbers
                $sheet->setCellValueExplicit('H1', '10', DataType::TYPE_STRING);
                $sheet->setCellValueExplicit('H2', '20', DataType::TYPE_STRING);
                $sheet->setCellValue('I1', '=1/0');
                $sheet->setCellValue('J1', '=NA()');
                $sheet->setCellValue('J4', false);
                // G3 explicit error-shaped text string, I3 genuine TYPE_ERROR
                $sheet->setCellValueExplicit('G3', '#N/A', DataType::TYPE_STRING);
                $sheet->setCellValueExplicit('I3', '#N/A', DataType::TYPE_ERROR);

                $other = $spreadsheet->createSheet();
                $other->setTitle('OtherAsym');
                $other->fromArray([[10, 30], [99, 100]], null, 'A1');

                $cases = [
                    // SUBTOTAL ignores explicit error-shaped text cells while propagating genuine errors
                    ['=SUBTOTAL(1,G3:H3,A1)', 2],
                    ['=SUBTOTAL(2,G3:H3,A1)', 1],
                    ['=SUBTOTAL(3,G3:H3,A1)', 2],
                    ['=SUBTOTAL(4,G3:H3,A1)', 2],
                    ['=SUBTOTAL(5,G3:H3,A1)', 2],
                    ['=SUBTOTAL(6,G3:H3,A1)', 2.0],
                    ['=SUBTOTAL(9,G3:H3,A1)', 2],
                    ['=SUBTOTAL(1,I3:H3,A1)', '#N/A'],
                    ['=SUBTOTAL(9,I3:H3,A1)', '#N/A'],
                    ['=SUBTOTAL(1,I1:H3,A1)', '#DIV/0!'],
                    // Horizontal XLOOKUP preserves cell-origin semantics in all aggregates
                    ['=COUNT(XLOOKUP(2,A1:A2,G1:H2))', 0],
                    ['=COUNTA(XLOOKUP(2,A1:A2,G1:H2))', 1],
                    ['=AVERAGE(4,XLOOKUP(2,A1:A2,G1:H2))', 4],
                    ['=SUM(XLOOKUP(2,A1:A2,G1:H2))', 0],
                    // IFS single-cell conditions do not broadcast over unselected array branches
                    ['=SUM(IFS(A1,5,FALSE,E1:F3,FALSE,E1:F3,FALSE,E1:F3))', 5],
                    ['=IFS(A1,5,FALSE,A1:A2,FALSE,B1:B2,FALSE,E1:F3)', 5],
                    ['=SUM(IFS(H1,5,FALSE,E1:F3))', 5],
                    ['=SUM(IFS(D2,E1:F3,TRUE,5))', 5],
                    ['=SUM(IFS(D2,E1:F3,TRUE,"10"))', 10],
                    ['=ROWS(IFS(H1,5))', '#VALUE!'],
                    ['=ROWS(IFS(I1,E1:F3,TRUE,5))', '#DIV/0!'],
                    ['=ROWS(IFS(FALSE,E1:F3,I1,5))', '#DIV/0!'],
                    ['=COUNTA(IFS(I1,E1:F3,TRUE,5))', 1],
                    ['=ROWS(IFS(N1,E1:F3,FALSE,5))', '#N/A'],
                    ['=ROWS(IFS(A1=99,E1:F3,FALSE,5))', '#N/A'],
                    ['=COUNTA(IFS(N1,E1:F3,FALSE,5))', 1],
                    ['=ROWS(IF(I1,E1:F3,5))', '#DIV/0!'],
                    ['=COUNTA(IF(I1,E1:F3,5))', 1],
                    ['=SUM(IFERROR(I1,E1:F3))', 21],
                    ['=SUM(IFNA(J1,E1:F3))', 21],
                    // ARRAYTOTEXT format cell-reference parity
                    ['=ARRAYTOTEXT(A1&"0",C1)', '{"20"}'],
                    ['=ARRAYTOTEXT(A1&"0",C1:C1)', '{"20"}'],
                    ['=ARRAYTOTEXT(A1&"0",{1})', '{"20"}'],
                    // IFERROR/IFNA/IFS explicit 1x1 Matrix / Cell Reference preservation
                    ['=IFERROR(1/0,{10})', $effectiveIsArray ? [[10]] : 10],
                    ['=IFNA(J1,{10})', $effectiveIsArray ? [[10]] : 10],
                    ['=IFS(TRUE,{10})', $effectiveIsArray ? [[10]] : 10],
                    ['=ISNUMBER(IFERROR(1/0,{10}))', $effectiveIsArray ? [[true]] : true],
                    ['=COUNTA(IFERROR(1/0,N1:N1))', 0],
                    ['=IFERROR(1/0,N1)', ''],
                    ['=IFERROR(N1,5)', 0],
                    // SORTBY & MMULT 1xN horizontal orientation
                    ['=SORTBY(OtherAsym!A1:B1,{20;10})', '#VALUE!'],
                    ['=SORTBY({2,7},{20;10})', '#VALUE!'],
                    ['=SORTBY(TOROW({2,7}),{20;10})', '#VALUE!'],
                    ['=SORTBY(XLOOKUP(2,A1:A2,OtherAsym!A1:B2),{20;10})', '#VALUE!'],
                    ['=SORTBY(TOROW({2,7}),TOROW({20,10}))', $effectiveIsArray ? [[7, 2]] : 7],
                    ['=SORTBY(OtherAsym!A1:B2,TOROW({20,10}))', $effectiveIsArray ? [[30, 10], [100, 99]] : 30],
                    ['=MMULT(XLOOKUP(2,A1:A2,OtherAsym!A1:B2),{1;2})', $effectiveIsArray ? [[70]] : 70],
                    ['=MMULT(TOROW({2,7}),{1;2})', $effectiveIsArray ? [[16]] : 16],
                    ['=MMULT(UNIQUE({2,7},TRUE),{1;2})', $effectiveIsArray ? [[16]] : 16],
                    ['=MMULT({1,2},XLOOKUP(2,A1:A2,OtherAsym!A1:B2))', '#VALUE!'],
                    // Reference-bearing XLOOKUP horizontal range works in COUNTIF
                    ['=COUNTIF(XLOOKUP(2,A1:A2,OtherAsym!A1:B2),30)', 1],
                    // Array-valued IFERROR/IFNA fallbacks broadcast element-wise
                    ['=SUM(IFERROR({#N/A;2},{10;20}))', 12],
                    ['=SUM(IFNA({#N/A;2},{10;20}))', 12],
                    ['=SUM(IFERROR({#N/A;#N/A},{10;20}))', 30],
                    ['=PRODUCT(IFERROR({#N/A;2},{10;20}))', 20.0],
                    ['=SUM(IFERROR({#N/A;2},{10;#DIV/0!}))', 12],
                    // Cell-wrapped scalar options in SORTBY/TAKE/UNIQUE across all 4 modes
                    ['=SORTBY(TOROW({2,7}),TOROW({20,10}),C1)', $effectiveIsArray ? [[7, 2]] : 7],
                    ['=SUM(TAKE(TOROW({2,7}),C1))', 9],
                    ['=SUM(UNIQUE(TOROW({2,2,7}),J4))', 11],
                    // SUBTOTAL cell re-attachment & cross-sheet IFERROR + multiple SUBTOTALs
                    ['=SUBTOTAL(9,IFERROR(1/0,OtherAsym!A1:A2))', 109],
                    ['=SUBTOTAL(9,A1:A2)+SUBTOTAL(9,A1:A2)', 18],
                    // PHP 8.6 float-to-int overflow guards in INDEX/CHOOSE/SUBTOTAL & 3-arg omitted-row INDEX
                    ['=SUM(INDEX(A1:A2,1E100))', '#REF!'],
                    ['=SUM(CHOOSE(1E100,A1,A2))', '#VALUE!'],
                    ['=SUBTOTAL(1E100,A1:A2)', '#VALUE!'],
                    ['=INDEX({10,20},,2)', 20],
                    // Genuine blank cell references continue to count as 1 in COUNTBLANK
                    ['=COUNTBLANK(N1)', 1],
                    ['=COUNTBLANK(N1:N1)', 1],
                    ['=COUNTBLANK(IF(A1,N1,A1))', 1],
                    ['=COUNTBLANK(OFFSET(N1,0,0))', 1],
                    ['=COUNTBLANK(INDIRECT("N1"))', 1],
                    ['=COUNTBLANK(INDEX(N1:N2,1))', 1],
                ];
                foreach ($cases as $idx => [$formula, $expected]) {
                    $coord = 'P' . ($idx + 1);
                    $sheet->setCellValue($coord, $formula);
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($label)");
                }

                // Direct calculateCellValue shape verification for 1x1 Cell Reference in array mode
                if ($effectiveIsArray) {
                    $sheet->setCellValue('Q1', '=IFERROR(1/0,A1:A1)');
                    $sheet->setCellValue('Q2', '=IFERROR(1/0,N1:N1)');
                    self::assertSame([1 => ['A' => 2]], $calc->calculateCellValue($sheet->getCell('Q1'), true), "IFERROR A1:A1 ($label)");
                    self::assertSame([1 => ['N' => null]], $calc->calculateCellValue($sheet->getCell('Q2'), true), "IFERROR N1:N1 ($label)");

                    $sheet->setCellValue('K5', '=TOROW({2,7})');
                    $sheet->getCell('K5')->getCalculatedValue();
                    $sheet->setCellValue('Q3', '=MMULT(K5#,{1;2})');
                    $sheet->setCellValue('Q4', '=COUNTIF(K5#,7)');
                    self::assertSame([[16]], $sheet->getCell('Q3')->getCalculatedValue(), "MMULT K5# ($label)");
                    self::assertSame(1, $sheet->getCell('Q4')->getCalculatedValue(), "COUNTIF K5# ($label)");
                }

                // Value-only ranges (including single-blank COUNTBLANK & multi-criterion *IFS) must be rejected
                $rejectCases = [
                    '=COUNTIF(IFS(A1,A1:A2),2)',
                    '=SUMIF(IFNA(J1,A1:A2),2)',
                    '=COUNTIF(IFERROR(1/0,A1:A2),2)',
                    '=AVERAGEIF(IFS(A1,A1:A2),2)',
                    '=COUNTBLANK(IFS(A1,A1:A2))',
                    '=SUMIF(SWITCH(1,1,A1:A2),2)',
                    '=COUNTIF(FILTER(A1:A2,A1:A2>0),2)',
                    '=COUNTBLANK(IFERROR(1/0,N1:N1))',
                    '=COUNTBLANK(IFNA(J1,N1:N1))',
                    '=COUNTBLANK(IFS(TRUE,N1:N1))',
                    '=COUNTBLANK(SWITCH(1,1,N1:N1))',
                    '=COUNTBLANK(SWITCH(1,1,N1))',
                    '=COUNTBLANK(XLOOKUP(999,A1:A2,A1:A2,N1:N1))',
                    '=COUNTBLANK(XLOOKUP(999,A1:A2,A1:A2,N1))',
                    '=COUNTBLANK(FILTER(N1:N2,{TRUE;FALSE}))',
                    '=COUNTBLANK(FILTER(N1:N1,{TRUE}))',
                    '=COUNTBLANK(UNIQUE(N1:N2))',
                    '=COUNTBLANK(INDEX(IFERROR(1/0,N1:N2),1))',
                    '=COUNTBLANK(CHOOSE(1,,5))',
                    '=COUNTIFS(IFS(A1,A1:A2),2)',
                    '=COUNTIFS(IFS(A1,A1:A2),2,A1:A2,2)',
                    '=SUMIFS(A1:A2,IFS(A1,A1:A2),2,A1:A2,2)',
                    '=MAXIFS(A1:A2,IFS(A1,A1:A2),2)',
                    '=MINIFS(A1:A2,IFS(A1,A1:A2),2)',
                ];
                foreach ($rejectCases as $idx => $formula) {
                    $coord = 'R' . ($idx + 1);
                    $sheet->setCellValue($coord, $formula);
                    $threw = false;

                    try {
                        $sheet->getCell($coord)->getCalculatedValue();
                    } catch (\PhpOffice\PhpSpreadsheet\Calculation\Exception) {
                        $threw = true;
                    }
                    self::assertTrue($threw, "$formula must reject value-only range ($label)");
                }

                $spreadsheet->disconnectWorksheets();
            } finally {
                Calculation::setArrayReturnType($previousMode);
            }
        }

        // Direct Sort::sortBy flat 1D horizontal sortArray normalization
        self::assertSame([[7, 2]], \PhpOffice\PhpSpreadsheet\Calculation\LookupRef\Sort::sortBy([2, 7], [20, 10]));
        self::assertSame([[30, 10], [100, 99]], \PhpOffice\PhpSpreadsheet\Calculation\LookupRef\Sort::sortBy([[10, 30], [99, 100]], [[20, 10]]));
    }
}
