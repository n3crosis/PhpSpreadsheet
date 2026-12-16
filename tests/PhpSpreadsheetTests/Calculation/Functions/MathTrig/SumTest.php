<?php

declare(strict_types=1);

namespace PhpOffice\PhpSpreadsheetTests\Calculation\Functions\MathTrig;

use PhpOffice\PhpSpreadsheet\Calculation\Calculation;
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
}
