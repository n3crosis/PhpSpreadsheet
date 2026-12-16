<?php

declare(strict_types=1);

namespace PhpOffice\PhpSpreadsheetTests\Calculation\Functions\LookupRef;

use PhpOffice\PhpSpreadsheet\Calculation\Calculation;
use PhpOffice\PhpSpreadsheet\Calculation\Exception as CalcException;
use PhpOffice\PhpSpreadsheet\Calculation\LookupRef;
use PhpOffice\PhpSpreadsheet\NamedFormula;
use PhpOffice\PhpSpreadsheet\NamedRange;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Worksheet\Table;
use PHPUnit\Framework\Attributes\DataProvider;

class OffsetTest extends AllSetupTeardown
{
    #[DataProvider('providerOFFSET')]
    public function testOFFSET(mixed $expectedResult, null|string $cellReference = null): void
    {
        $result = LookupRef\Offset::OFFSET($cellReference);
        self::assertSame($expectedResult, $result);
    }

    public static function providerOFFSET(): array
    {
        return require 'tests/data/Calculation/LookupRef/OFFSET.php';
    }

    public function testOffsetSpreadsheet(): void
    {
        $sheet = $this->getSheet();
        $sheet->getCell('B6')->setValue(4);
        $sheet->getCell('B7')->setValue(8);
        $sheet->getCell('B8')->setValue(3);
        $sheet->getCell('D6')->setValue(10);
        $sheet->getCell('D7')->setValue(3);
        $sheet->getCell('D8')->setValue(6);

        $sheet->getCell('A1')->setValue('=OFFSET(D3,3,-2,1,1)');
        self::assertSame(4, $sheet->getCell('A1')->getCalculatedValue());
        $sheet->getCell('A2')->setValue('=SUM(OFFSET(D3:F5,3,-2, 3, 3))');
        self::assertSame(34, $sheet->getCell('A2')->getCalculatedValue());
        $sheet->getCell('A3')->setValue('=OFFSET(D3, -3, -3)');
        self::assertSame('#REF!', $sheet->getCell('A3')->getCalculatedValue());

        $sheet->getCell('C1')->setValue(5);
        $sheet->getCell('A4')->setValue('=OFFSET(C1, 0, 0, 0, 0)');
        self::assertSame('#REF!', $sheet->getCell('A4')->getCalculatedValue());
        $sheet->getCell('A5')->setValue('=OFFSET(C1, 0, 0)');
        self::assertSame(5, $sheet->getCell('A5')->getCalculatedValue());
    }

    public function testOffsetNamedRange(): void
    {
        $workSheet = $this->getSheet();
        $workSheet->setCellValue('A1', 1);
        $workSheet->setCellValue('A2', 2);

        $this->getSpreadsheet()->addNamedRange(new NamedRange('demo', $workSheet, '=$A$1'));

        $workSheet->setCellValue('B1', '=demo');
        $workSheet->setCellValue('B2', '=OFFSET(demo, 1, 0)');

        self::assertSame(2, $workSheet->getCell('B2')->getCalculatedValue());
    }

    public function testOffsetNamedRangeApostropheSheet(): void
    {
        $workSheet = $this->getSheet();
        $workSheet->setTitle("apo'strophe");
        $workSheet->setCellValue('A1', 1);
        $workSheet->setCellValue('A2', 2);

        $this->getSpreadsheet()->addNamedRange(new NamedRange('demo', $workSheet, '=$A$1'));

        $workSheet->setCellValue('B1', '=demo');
        $workSheet->setCellValue('B2', '=OFFSET(demo, 1, 0)');

        self::assertSame(2, $workSheet->getCell('B2')->getCalculatedValue());
    }

    public function testOffsetMultiCellNamedRange(): void
    {
        $sheet = $this->getSheet();
        $sheet->setCellValue('D13', 'Hello');
        $this->getSpreadsheet()
            ->addNamedRange(new NamedRange('CELLAREA', $sheet, '$B$6:$F$22'));
        $sheet->setCellValue('D1', '=OFFSET(CELLAREA,7,2,1,1)');
        self::assertSame('Hello', $sheet->getCell('D1')->getCalculatedValue());
    }

    /** @return array<string, array{mixed, string}> */
    public static function providerFunctionReference(): array
    {
        return [
            'INDEX single cell' => [37, '=OFFSET(INDEX(Data!A1:A5,2),1,0)'],
            'INDEX with column' => [41, '=OFFSET(INDEX(Data!A1:B5,4,2),0,-1)'],
            'INDEX across a row' => [9, '=OFFSET(INDEX(Data!A7:C7,2),0,1)'],
            'INDEX whole column' => [11 + 23 + 37, '=SUM(OFFSET(INDEX(Data!A1:A5,2),-1,0,3,1))'],
            'CHOOSE' => [37, '=OFFSET(CHOOSE(1,Data!A2),1,0)'],
            'CHOOSE second' => [41, '=OFFSET(CHOOSE(2,Data!A1,Data!A3),1,0)'],
            'IF true' => [37, '=OFFSET(IF(TRUE,Data!A2,Data!A1),1,0)'],
            'IF false' => [23, '=OFFSET(IF(FALSE,Data!A2,Data!A1),1,0)'],
            'direct reference' => [37, '=OFFSET(Data!A2,1,0)'],
            'range with height' => [78, '=SUM(OFFSET(INDEX(Data!A1:A5,2),1,0,2,1))'],
        ];
    }

    #[DataProvider('providerFunctionReference')]
    public function testOffsetOfFunctionReturningReferenceOnOtherSheet(int $expected, string $formula): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $calc = $this->getSheet();
        $calc->setTitle('Calc');
        $data = $spreadsheet->createSheet();
        $data->setTitle('Data');
        $data->fromArray([[11, 1], [23, 2], [37, 3], [41, 4], [59, 5]], null, 'A1');
        $data->fromArray([[7, 8, 9]], null, 'A7');
        $calc->getCell('A1')->setValue($formula);
        self::assertSame($expected, $calc->getCell('A1')->getCalculatedValue());
    }

    /** @return array<string, array{string, string}> */
    public static function providerInvalidOffsetAnchors(): array
    {
        return [
            'IF omitted false branch' => ['#VALUE!', '=OFFSET(IF(FALSE,B1),1,0)'],
            'IF error condition' => ['#DIV/0!', '=OFFSET(IF(1/0,B1,C1),1,0)'],
            'IF empty false branch' => ['#VALUE!', '=OFFSET(IF(FALSE,B1,),1,0)'],
            'IF boolean literal branch' => ['#VALUE!', '=OFFSET(IF(TRUE,TRUE,C1),1,0)'],
            'direct boolean literal' => ['#VALUE!', '=OFFSET(TRUE,1,0)'],
            'direct empty anchor' => ['#VALUE!', '=OFFSET(,1,0)'],
            'concatenated error text anchor' => ['#VALUE!', '=OFFSET("#"&"DIV/0!",1,0)'],
            'IF cell-comparison error branch' => ['#DIV/0!', '=OFFSET(IF(B1>0,1/0,C1),1,0)'],
            'IF cell-comparison missing sheet branch' => ['#REF!', '=OFFSET(IF(B1>0,Missing!B1,C1),1,0)'],
            'IF named formula error branch' => ['#DIV/0!', '=OFFSET(IF(FALSE,B1,DivErr),1,0)'],
            'IF named formula constant branch' => ['#VALUE!', '=OFFSET(IF(FALSE,B1,ConstVal),1,0)'],
            'IF missing worksheet branch' => ['#REF!', '=OFFSET(IF(TRUE,Missing!B1,C1),1,0)'],
            'IF missing worksheet range branch' => ['#REF!', '=SUM(OFFSET(IF(TRUE,Missing!B1:B2,C1),0,0))'],
            'direct missing worksheet range' => ['#REF!', '=SUM(OFFSET(Missing!B1:B2,0,0))'],
        ];
    }

    #[DataProvider('providerInvalidOffsetAnchors')]
    public function testOffsetInvalidAnchorsDoNotFallbackToSelf(string $expectedError, string $formula): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $sheet = $this->getSheet();
        $sheet->setCellValue('B1', 10);
        $sheet->setCellValue('B2', 12);
        $sheet->setCellValue('C1', 20);
        $sheet->setCellValue('E2', 999);
        $spreadsheet->addNamedFormula(new NamedFormula('DivErr', $sheet, '=1/0'));
        $spreadsheet->addNamedFormula(new NamedFormula('ConstVal', $sheet, '=42'));
        $sheet->setCellValue('E1', $formula);

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calculation->setInstanceArrayReturnType($arrayMode);
            $calculation->clearCalculationCache();
            self::assertSame($expectedError, $sheet->getCell('E1')->getCalculatedValue(), "$formula ($arrayMode)");
        }
    }

    public function testValidRangeContainingRefErrorCellAndNullNamedRange(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $sheet = $this->getSheet();
        $sheet->setTitle('Sheet1');
        $sheet->setCellValue('A1', '#REF!');
        $sheet->setCellValue('A2', 2);
        $sheet->setCellValue('C1', 100);
        $sheet->setCellValue('C2', 200);
        $spreadsheet->addNamedRange(new NamedRange('NULL', $sheet, '$C$1'));
        $spreadsheet->addNamedFormula(new NamedFormula('ConstVal', $sheet, '=42'));
        $spreadsheet->addNamedFormula(new NamedFormula('NF_Num2', $sheet, '=2'));

        $sheet->setCellValue('B1', '=INDEX(A1:A2,1)');
        $sheet->setCellValue('B2', '=INDEX(A1:A2,2)');
        $sheet->setCellValue('B3', '=COUNT(A1:A2)');
        $sheet->setCellValue('B4', '=ROWS(A1:A2)');
        $sheet->setCellValue('D1', '=OFFSET(Sheet1!NULL,1,0)');
        $sheet->setCellValue('D2', '=OFFSET(IF(TRUE,Sheet1!NULL,A1),1,0)');
        $sheet->setCellValue('D3', '=OFFSET(NULL,1,0)');
        $sheet->setCellValue('D4', '=OFFSET(,1,0)');
        $sheet->setCellValue('D5', '=FORMULATEXT(IF(TRUE,TRUE,C1))');
        $sheet->setCellValue('D6', '=ROW(IF(TRUE,TRUE,C1))');
        $sheet->setCellValue('D7', '=ROWS(A1:IF(TRUE,ConstVal,C1))');

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calculation->setInstanceArrayReturnType($arrayMode);
            $calculation->clearCalculationCache();
            self::assertSame('#REF!', $sheet->getCell('B1')->getCalculatedValue(), "INDEX #REF! first cell ($arrayMode)");
            self::assertSame(2, $sheet->getCell('B2')->getCalculatedValue(), "INDEX valid second cell ($arrayMode)");
            self::assertSame(1, $sheet->getCell('B3')->getCalculatedValue(), "COUNT range with #REF! first cell ($arrayMode)");
            self::assertSame(2, $sheet->getCell('B4')->getCalculatedValue(), "ROWS range with #REF! first cell ($arrayMode)");
            self::assertSame(200, $sheet->getCell('D1')->getCalculatedValue(), "OFFSET qualified NULL NamedRange ($arrayMode)");
            self::assertSame(200, $sheet->getCell('D2')->getCalculatedValue(), "OFFSET IF NULL NamedRange ($arrayMode)");
            self::assertSame(200, $sheet->getCell('D3')->getCalculatedValue(), "OFFSET unqualified NULL NamedRange ($arrayMode)");
            self::assertSame('#VALUE!', $sheet->getCell('D4')->getCalculatedValue(), "OFFSET empty arg with NULL NamedRange ($arrayMode)");
            self::assertSame('#N/A', $sheet->getCell('D5')->getCalculatedValue(), "FORMULATEXT does not fallback to self ($arrayMode)");
            self::assertSame('#NAME?', $sheet->getCell('D6')->getCalculatedValue(), "ROW does not fallback to self ($arrayMode)");
            self::assertSame('#REF!', $sheet->getCell('D7')->getCalculatedValue(), "ROWS does not fabricate coordinate ($arrayMode)");

            $sheet->setCellValue('D9', '=_xlfn.SINGLE(IF(TRUE,TRUE,C1))');
            $threw = false;

            try {
                $sheet->getCell('D9')->getCalculatedValue();
            } catch (CalcException) {
                $threw = true;
            }
            self::assertTrue($threw, "Expected CalcException for _xlfn.SINGLE(IF(TRUE,TRUE,C1)) ($arrayMode)");
        }
    }

    public function testRangeErrorPropagationValidReferenceAnchorsAndQuotedErrorText(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $sheet = $this->getSheet();
        $sheet->setTitle('Sheet1');
        $sheet->setCellValue('A1', 2);
        $sheet->setCellValue('A2', 3);
        $sheet->setCellValue('A3', 4);
        $sheet->setCellValue('B1', 10);
        $sheet->setCellValue('B2', 12);
        $sheet->setCellValue('C1', 20);
        $sheet->setCellValue('C2', 22);
        $sheet->setCellValue('G1', '#REF!');
        $sheet->setCellValue('G2', 99);
        $spreadsheet->addNamedFormula(new NamedFormula('NF_Num2', $sheet, '=2'));

        $sheet2 = $spreadsheet->createSheet();
        $sheet2->setTitle('Sheet2');
        $sheet2->fromArray([[1000, 3000], [2000, 4000]], null, 'A1');

        $cases = [
            'D1' => ['=SUM(A1:IF(TRUE,NF_Num2,C2))', '#REF!'],
            'D2' => ['=SUM(IF(TRUE,Missing!A1,B1):INDEX(A1:A2,2))', '#REF!'],
            'D3' => ['=SUM(CHOOSE(1,Missing!A1,B1):(A2))', '#REF!'],
            'D4' => ['=SUM(INDEX(Missing!A1:A2,1):INDEX(A1:A2,2))', '#REF!'],
            'D5' => ['=SUM(OFFSET(A1:IF(TRUE,Missing!A2,B1),0,0))', '#REF!'],
            'D6' => ['=SUM(Sheet2!A1:IF(TRUE,Missing!B2,C2))', '#REF!'],
            'D7' => ['=ROWS(IF(TRUE,Missing!A1,B1):IF(TRUE,B2,C2))', '#REF!'],
            'D8' => ['=OFFSET(IF(A1>0,B1,C1),1,0)', 12],
            'D9' => ['=OFFSET(CHOOSE(A1,A1,B1),1,0)', 12],
            'D10' => ['=OFFSET(INDEX(A1:A2,A1),1,0)', 4],
            'D11' => ['=OFFSET(IF(A1>0,G1,C1),1,0)', 99],
            'D12' => ['=OFFSET(INDIRECT("A1"),1,0)', 3],
            'D13' => ['=OFFSET(OFFSET(A1,0,0),1,0)', 3],
            'D14' => ['=OFFSET(INDIRECT("Sheet2!A1"),1,0)', 2000],
            'D15' => ['=OFFSET(OFFSET(Sheet2!A1,0,0),1,0)', 2000],
            'D16' => ['=OFFSET("#DIV/0!",1,0)', '#VALUE!'],
            'D17' => ['=OFFSET(IF(TRUE,"#"&"DIV/0!",C1),1,0)', '#VALUE!'],
            'D18' => ['=OFFSET(CHOOSE(1,"#"&"DIV/0!",C1),1,0)', '#VALUE!'],
            'D19' => ['=OFFSET(IF(1/0,"#DIV/0!",C1),1,0)', '#DIV/0!'],
        ];
        foreach ($cases as $coord => [$formula]) {
            $sheet->setCellValue($coord, $formula);
        }

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calculation->setInstanceArrayReturnType($arrayMode);
            $calculation->clearCalculationCache();
            foreach ($cases as $coord => [$formula, $expected]) {
                self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($arrayMode)");
            }
        }
    }

    public function testIndirectBlankMissingSheetQuotedProvenanceAndIndexMetadata(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $sheet = $spreadsheet->getActiveSheet();
        $sheet->setCellValue('A1', 2);
        $sheet->setCellValue('A2', 3);
        $sheet->setCellValue('A3', 4);
        $sheet->setCellValue('C1', 20);
        $sheet->setCellValue('H1', '=1/0');
        $sheet->setCellValue('H2', '=NA()');
        $sheet->setCellValue('H3', 1);
        $sheet->setCellValue('I1', null);
        $sheet->setCellValue('J2', '2');
        $sheet->setCellValue('K1', '#');
        $spreadsheet->addNamedRange(new NamedRange('MyIndexRange', $sheet, '$A$1:$A$2'));

        $sheet2 = $spreadsheet->createSheet();
        $sheet2->setTitle('Sheet2');
        $sheet2->setCellValue('A1', 100);
        $sheet2->setCellValue('A2', 200);
        $sheet2->setCellValue('A3', 300);
        $spreadsheet->addNamedRange(new NamedRange('OtherIndexRange', $sheet2, '$A$1:$A$2'));

        $cases = [
            'D1' => ['=INDIRECT(Z1)', '#REF!'],
            'D2' => ['=INDIRECT(,TRUE)', '#REF!'],
            'D3' => ['=IFNA(1/0,"#DIV/0!")&"x"', '#DIV/0!'],
            'D4' => ['=OFFSET(IFNA(1/0,"#DIV/0!"),1,0)', '#DIV/0!'],
            'D5' => ['=IFNA(H1,"#DIV/0!")&"x"', '#DIV/0!'],
            'D6' => ['=OFFSET(IFNA(H1,"#DIV/0!"),1,0)', '#DIV/0!'],
            'D7' => ['=OFFSET(INDIRECT("Missing!A1"),1,0)', '#REF!'],
            'D8' => ['=ROWS(A1:INDIRECT("Missing!A2"))', '#REF!'],
            'D9' => ['=ROWS(INDIRECT("Missing!A1"):A2)', '#REF!'],
            'D10' => ['=OFFSET(IF(A1>0,"#DIV/0!",C1),1,0)', '#VALUE!'],
            'D11' => ['=OFFSET(IF(A1>0,"#"&"DIV/0!",C1),1,0)', '#VALUE!'],
            'D12' => ['=OFFSET(CHOOSE(A1,C1,"#DIV/0!"),1,0)', '#VALUE!'],
            'D13' => ['=OFFSET(CHOOSE(H3,"#DIV/0!",C1),1,0)', '#VALUE!'],
            'D14' => ['=OFFSET(IFERROR(H1,"#DIV/0!"),1,0)', '#VALUE!'],
            'D15' => ['=OFFSET(IFNA(H2,"#N/A"),1,0)', '#VALUE!'],
            'D16' => ['=OFFSET(IF(A1:A1>0,"#DIV/0!",C1),1,0)', '#VALUE!'],
            'D17' => ['=OFFSET((K1:K1)&"DIV/0!",1,0)', '#VALUE!'],
            'D18' => ['=IF(I1,1/0,"#DIV/0!")&"x"', '#DIV/0!'],
            'D19' => ['=OFFSET(IF(I1,1/0,"#DIV/0!"),1,0)', '#DIV/0!'],
            'D20' => ['=OFFSET(IF(I1,"#DIV/0!",C1),1,0)', '#VALUE!'],
            'D21' => ['=ISREF(INDEX(A1:A2,-0.5))', false],
            'D22' => ['=SUM(OFFSET(INDEX(A1:A2,-0.5),1,0))', '#VALUE!'],
            'D23' => ['=OFFSET(INDEX(MyIndexRange,2),1,0)', 4],
            'D24' => ['=OFFSET(INDEX(OtherIndexRange,2),1,0)', 300],
            'D25' => ['=OFFSET(INDEX(A1:A3,"2"),1,0)', 4],
            'D26' => ['=OFFSET(INDEX(A1:A3,J2),1,0)', 4],
        ];
        foreach ($cases as $coord => [$formula]) {
            $sheet->setCellValue($coord, $formula);
        }

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calculation->setInstanceArrayReturnType($arrayMode);
            $calculation->clearCalculationCache();
            foreach ($cases as $coord => [$formula, $expected]) {
                self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($arrayMode)");
            }
        }
    }

    public function testOffsetBoundsRelativeIndexArrayConcatBlankIfAndRangeErrors(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $sheet = $spreadsheet->getActiveSheet();
        $sheet->setCellValue('A1', 1);
        $sheet->setCellValue('A2', 2);
        $sheet->setCellValue('B1', 11);
        $sheet->setCellValue('B2', 12);
        $sheet->setCellValue('C1', 21);
        $sheet->setCellValue('C2', 22);
        $sheet->setCellValue('D1', 101);
        $sheet->setCellValue('D2', 102);
        $sheet->setCellValue('H1', '=1/0');
        $sheet->setCellValue('H2', 555);
        $sheet->setCellValue('K1', '#');
        $sheet->setCellValue('K2', '');
        $sheet->setCellValue('K3', '');
        $sheet->setCellValue('L1', '');
        $spreadsheet->addNamedRange(new NamedRange('RelCol', $sheet, 'A$1:A$2'));

        $cases = [
            'F1' => ['=OFFSET(OFFSET(A1,1048576,0),-1048576,0)', '#REF!'],
            'F2' => ['=OFFSET(INDIRECT("XFD1"),0,1)', '#REF!'],
            'F3' => ['=OFFSET(A1,1048575,0,2,1)', '#REF!'],
            'F4' => ['=OFFSET(A1,0,16383,1,2)', '#REF!'],
            'D6' => ['=COLUMN(INDEX(RelCol,1))', 4],
            'D7' => ['=OFFSET(INDEX(RelCol,1),1,0)', 102],
            'F5' => ['=OFFSET("#DIV/0!"&(L1:L1),1,0)', '#VALUE!'],
            'F6' => ['=OFFSET((K3:K3)&"#DIV/0!",1,0)', '#VALUE!'],
            'F7' => ['=OFFSET(("#"&"DIV/0!")&(K3:K3),1,0)', '#VALUE!'],
            'F8' => ['=OFFSET(IF(TRUE,"#DIV/0!","ok")&(K3:K3),1,0)', '#VALUE!'],
            'F9' => ['=OFFSET(IFS(TRUE,"#DIV/0!"),1,0)', '#VALUE!'],
            'F10' => ['=OFFSET(SWITCH(1,1,"#DIV/0!"),1,0)', '#VALUE!'],
            'F11' => ['=OFFSET(IF(I1,B1,C1),1,0)', 12],
            'F12' => ['=OFFSET(IF(I1:I1,B1,C1),1,0)', 12],
            'F13' => ['=OFFSET(IF(I1,H1,C1),1,0)', 555],
            'F14' => ['=ROWS(A1:IF(I1,B2,C2))', 2],
            'F15' => ['=ROWS(A1:INDEX({#REF!},1))', '#REF!'],
            'F16' => ['=ROWS(A1:TRANSPOSE(H1:H1))', '#DIV/0!'],
            'F17' => ['=ROWS(A1:TRANSPOSE(INDIRECT("Missing!A2")))', '#REF!'],
            'F18' => ['=ROWS(A1:IF(TRUE,(H1:H1)&"",A2))', '#DIV/0!'],
            'F19' => ['=ROWS(A1:IF(TRUE,(K1:K1)&"DIV/0!",A2))', '#REF!'],
            'F20' => ['=ROWS(A1:((K1:K1)&"DIV/0!"))', '#REF!'],
            'F21' => ['=ROWS(A1:("#DIV/0!"&(L1:L1)))', '#REF!'],
            'F22' => ['=ROWS(A1:((K2:K2)&"#DIV/0!"))', '#REF!'],
        ];
        foreach ($cases as $coord => [$formula]) {
            $sheet->setCellValue($coord, $formula);
        }

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calculation->setInstanceArrayReturnType($arrayMode);
            $calculation->clearCalculationCache();
            foreach ($cases as $coord => [$formula, $expected]) {
                self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($arrayMode)");
            }
        }
    }

    public function testIndirectBoundsCrossSheetQualifiersNonRefRangesRelativeOffsetAndQuotedProvenance(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $s1 = $spreadsheet->getActiveSheet()->setTitle('Sheet1');
        $s2 = $spreadsheet->createSheet()->setTitle('Sheet2');
        $s1->fromArray([[1, 11], [2, 12]], null, 'A1');
        $s1->setCellValue('D1', 101)->setCellValue('D2', 102);
        $s1->setCellValue('K1', '#')->setCellValue('K2', '');
        $s2->fromArray([[901, 911], [902, 912]], null, 'A1');
        $s2->setCellValue('D1', 991)->setCellValue('D2', 992);
        $spreadsheet->addNamedRange(new NamedRange('AbsRng', $s1, '$A$1:$A$2'));
        $spreadsheet->addNamedRange(new NamedRange('S2Rng', $s2, '$A$1:$A$2'));
        $spreadsheet->addNamedRange(new NamedRange('RelCol', $s1, 'A$1:A$2'));
        $spreadsheet->addNamedFormula(new NamedFormula('DivErr', $s1, '=1/0'));

        $cases = [
            'F1' => ['=OFFSET(INDIRECT("A0"),1,0)', '#REF!'],
            'F2' => ['=OFFSET(INDIRECT("XFE1"),0,-1)', '#REF!'],
            'F3' => ['=INDIRECT("A1048577")', '#REF!'],
            'F4' => ['=SUM(Sheet2!A1:INDIRECT("Sheet1!A2"))', '#REF!'],
            'F5' => ['=SUM(Sheet2!A1:OFFSET(Sheet1!A2,0,0))', '#REF!'],
            'F6' => ['=SUM(INDEX(AbsRng,2):INDEX(S2Rng,1))', '#REF!'],
            'F7' => ['=SUM(INDEX(S2Rng,1):INDEX(AbsRng,2))', '#REF!'],
            'F8' => ['=SUM(Sheet2!A1:OFFSET(A1,1,0))', '#REF!'],
            'F9' => ['=SUM(Sheet2!A1:INDIRECT("A2"))', '#REF!'],
            'F10' => ['=SUM(Sheet2!A1:INDEX(AbsRng,2))', '#REF!'],
            'D6' => ['=SUM(Sheet2!A1:INDEX(RelCol,2))', '#REF!'],
            'F11' => ['=ROWS(A1:CONCAT("#","DIV/0!"))', '#REF!'],
            'F12' => ['=ROWS(A1:INDEX((K1:K1)&"DIV/0!",1,1))', '#REF!'],
            'F13' => ['=OFFSET(INDEX((K1:K1)&"DIV/0!",1,1),1,0)', '#VALUE!'],
            'F14' => ['=OFFSET(INDEX((K1:K1)&"DIV/0!",99,1),1,0)', '#REF!'],
            'F15' => ['=OFFSET(SWITCH(A1:A2,1,"#DIV/0!"),1,0)', '#VALUE!'],
            'F16' => ['=OFFSET(SWITCH(1,A1:A2,"#DIV/0!"),1,0)', '#VALUE!'],
            'F17' => ['=OFFSET(SWITCH(A1:A2,99,"ok","#DIV/0!"),1,0)', '#VALUE!'],
            'F18' => ['=ROWS(A1:SWITCH(A1:A2,1,"#DIV/0!"))', '#REF!'],
            'D7' => ['=ROWS(A1:IF(FALSE,B2))', '#REF!'],
            'D8' => ['=ROWS(A1:IF(TRUE,42,B2))', '#REF!'],
            'D9' => ['=OFFSET(A1:IF(FALSE,B2),1,0,1,1)', '#REF!'],
            'D10' => ['=COLUMN(OFFSET(RelCol,0,0,1,1))', 4],
            'D11' => ['=OFFSET(RelCol,1,0,1,1)', 102],
            'D12' => ['=OFFSET(INDEX(RelCol,1),1,0)', 102],
            'F19' => ['=ROWS(A1:DivErr)', '#DIV/0!'],
            'F20' => ['=ROWS(A1:IF(TRUE,DivErr,A2))', '#DIV/0!'],
            'F21' => ['=OFFSET(A1,1/0,0)', '#DIV/0!'],
            'F22' => ['=OFFSET(B2,0,0,0,1)', '#REF!'],
            'F23' => ['=ISREF((K2:K2)&"A1")', false],
            'F24' => ['=ISREF((K2:K2)&"#DIV/0!")', false],
        ];
        foreach ($cases as $coord => [$formula]) {
            $s1->setCellValue($coord, $formula);
        }

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calculation->setInstanceArrayReturnType($arrayMode);
            $calculation->clearCalculationCache();
            foreach ($cases as $coord => [$formula, $expected]) {
                self::assertSame($expected, $s1->getCell($coord)->getCalculatedValue(), "$formula ($arrayMode)");
            }
        }
    }

    public function testElementQuotedMasksConcatErrorsSheetZeroAndOffsetValidation(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $s0 = $this->getSheet();
        $s0->setTitle('0');
        $s0->setCellValue('A1', 1);
        $s0->setCellValue('A2', 2);
        $s0->setCellValue('C2', 22);
        $s0->setCellValue('C3', 33);
        $s0->setCellValue('D2', 102);
        $s0->setCellValue('K1', '#');

        $s2 = $spreadsheet->createSheet();
        $s2->setTitle('Sheet2');
        $s2->setCellValue('A1', 901);
        $s2->setCellValue('A2', 902);

        $spreadsheet->addNamedRange(new NamedRange('RelCol', $s0, 'A$1:A$2'));

        $bothModeCases = [
            'D6' => ['=OFFSET(INDIRECT("RelCol"),1,0,1,1)', 102],
            'F1' => ['=INDEX({"#"}&"REF!",2,1)&"x"', '#REF!'],
            'F2' => ['=OFFSET(INDEX({"#"}&"REF!",2,1),0,0)', '#REF!'],
            'F3' => ['=INDEX((K1:K1)&"REF!",99,1)&"x"', '#REF!'],
            'F4' => ['=OFFSET(INDEX((K1:K1)&"REF!",99,1),1,0)', '#REF!'],
            'F5' => ['=OFFSET(INDEX((K1:K1)&"REF!",1,99),1,0)', '#REF!'],
            'F6' => ['=INDEX((K1:K1)&"VALUE!",-1,1)&"x"', '#VALUE!'],
            'F7' => ['=INDEX((K1:K1)&"VALUE!","bad",1)&"x"', '#VALUE!'],
            'F8' => ['=ROWS(A1:INDEX((K1:K1)&"VALUE!",-1,1))', '#VALUE!'],
            'F9' => ['=ROWS(A1:INDEX({"#DIV/0!"},1,1))', '#REF!'],
            'F10' => ['=OFFSET(INDEX({"#DIV/0!"},1,1),0,0)', '#VALUE!'],
            'F11' => ['=OFFSET(INDEX({"#";#N/A}&"DIV/0!",1,1),0,0)', '#VALUE!'],
            'F12' => ['=OFFSET(INDEX({"#";#N/A}&"DIV/0!",2,1),0,0)', '#N/A'],
            'F13' => ['=CONCAT(REPT("a",30000),REPT("a",30000))&"x"', '#CALC!'],
            'F14' => ['=CONCATENATE(REPT("a",30000),REPT("a",30000))&"x"', '#CALC!'],
            'F15' => ['=OFFSET(CONCAT(REPT("a",30000),REPT("a",30000)),1,0)', '#CALC!'],
            'F16' => ['=ROWS(A1:CONCAT(REPT("a",30000),REPT("a",30000)))', '#CALC!'],
            'F17' => ['=SUM(Sheet2!A1:INDIRECT("A2"))', '#REF!'],
            'F18' => ['=SUM(Sheet2!A1:OFFSET(A1,1,0))', '#REF!'],
            'F19' => ['=SUM(Sheet2!A1:INDEX(A1:A2,2))', '#REF!'],
            'F20' => ['=INDIRECT("XFE:XFE")', '#REF!'],
            'F21' => ['=INDIRECT("0:0")', '#REF!'],
            'F22' => ['=INDIRECT("0:1")', '#REF!'],
            'F23' => ['=INDIRECT("A01")', '#REF!'],
            'F24' => ['=ROW(OFFSET(A1,1/0,0))', '#DIV/0!'],
            'F25' => ['=COLUMN(INDIRECT("XFE1"))', '#REF!'],
            'F26' => ['=OFFSET(A1,"x",0)', '#VALUE!'],
            'F27' => ['=OFFSET(C3,0,0,-1,1)', 33],
            'F28' => ['=SUM(OFFSET(C3,0,0,-2,1))', 55],
            'F29' => ['=OFFSET(C1,0,0,-2,1)', '#REF!'],
            'F30' => ['=OFFSET(A1,1.9,0)', 2],
        ];
        foreach ($bothModeCases as $coord => [$formula]) {
            $s0->setCellValue($coord, $formula);
        }
        $s0->setCellValue('G5', '=CONCATENATE(A1:A2,"x")&"y"');
        $s0->setCellValue('G6', '=ROWS(A1:CONCATENATE(A1:A2,"x"))');

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calculation->setInstanceArrayReturnType($arrayMode);
            $calculation->clearCalculationCache();
            foreach ($bothModeCases as $coord => [$formula, $expected]) {
                self::assertSame($expected, $s0->getCell($coord)->getCalculatedValue(), "$formula ($arrayMode)");
            }
            if ($arrayMode === Calculation::RETURN_ARRAY_AS_VALUE) {
                self::assertSame('#VALUE!', $s0->getCell('G5')->getCalculatedValue(), 'CONCATENATE single error concat');
                self::assertSame('#VALUE!', $s0->getCell('G6')->getCalculatedValue(), 'CONCATENATE single error range');
            }
        }
    }

    public function testRoundSevenMixedIfnaMixedRangesIndirectOverflowAndTextQuotedMask(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $s = $spreadsheet->getActiveSheet()->setTitle('Sheet1');
        $s->fromArray([[1, 2, 3]], null, 'A1');
        $s->setCellValue('A2', 20);
        $s->setCellValue('A3', 30);
        $s->setCellValue('B2', 1);
        $s->setCellValue('D1', '=1/0');
        $s->setCellValue('D2', 2);
        $s->setCellValue('L1', '#CA');
        $s->setCellValue('L2', str_repeat('a', 32768));
        $s->setCellValue('M1', '#D');
        $s->setCellValue('M2', '=1/0');

        $s2 = $spreadsheet->createSheet()->setTitle('Sheet2');
        $s2->setCellValue('A1', 100);
        $s2->setCellValue('A2', 200);

        $spreadsheet->addNamedRange(new NamedRange('Mixed', $s, 'A$1:$B$1'));
        $spreadsheet->addNamedRange(new NamedRange('BadSheetNR', $s, 'NoSuchSheet!$A$1'));
        $spreadsheet->addNamedRange(new NamedRange('CrossRange2', $s, 'Sheet2!$A$1:Sheet2!$A$2'));
        $spreadsheet->addNamedRange(new NamedRange('MultiArea', $s, '$A$1,$C$1'));
        $spreadsheet->addNamedRange(new NamedRange('WholeRow', $s, '$1:$1'));
        $spreadsheet->addNamedRange(new NamedRange('WholeCol', $s, '$A:$A'));

        $cases = [
            // Mixed-array IFNA preserves genuine errors
            'Z10' => ['=INDEX(IFNA({#DIV/0!;1},""),1,1)&"x"', '#DIV/0!'],
            'Z13' => ['=OFFSET(INDEX(IFNA({#DIV/0!;1},""),1,1),0,0)', '#DIV/0!'],
            'Z16' => ['=ROWS(A1:INDEX(IFNA({#DIV/0!;1},""),1,1))', '#DIV/0!'],
            'Z19' => ['=INDEX(IFNA({1/0;2},"ok"),1,1)&"x"', '#DIV/0!'],
            'Z22' => ['=INDEX(IFNA({1/0;#N/A},"#"&"REF!"),1,1)&"x"', '#DIV/0!'],
            'Z25' => ['=INDEX(IFNA({1/0;#N/A},"#"&"REF!"),2,1)&"x"', '#REF!x'],
            'Z28' => ['=IFERROR("#VALUE!","Error")', 'Error'],
            // INDIRECT missing-sheet NamedRange, dual-sheet range, newline rejection, reversed range
            'Z31' => ['=INDIRECT("BadSheetNR")', '#REF!'],
            'Z34' => ['=ROWS(INDIRECT("BadSheetNR"))', '#REF!'],
            'Z37' => ['=ROW(INDIRECT("BadSheetNR"))', '#REF!'],
            'Z40' => ['=COLUMN(INDIRECT("BadSheetNR"))', '#REF!'],
            'Z43' => ['=OFFSET(INDIRECT("CrossRange2"),1,0,1,1)', 200],
            'Z46' => ['=INDIRECT("A1"&CHAR(10))', '#REF!'],
            'Z49' => ['=SUM(INDIRECT("B1:A1"))', 3],
            // INDEX with 1x1 cell/range/array row_num & col_num
            'Z52' => ['=OFFSET(INDEX({"#DIV/0!"},A1:A1,1),0,0)', '#VALUE!'],
            'Z55' => ['=INDEX({"#DIV/0!"},A1:A1,1)&"x"', '#DIV/0!x'],
            'Z58' => ['=ROWS(A1:INDEX({"#DIV/0!"},A1:A1,1))', '#REF!'],
            'Z61' => ['=ROWS(A1:INDEX({"#"}&"DIV/0!",B2,1))', '#REF!'],
            'Z64' => ['=OFFSET(INDEX({"#"}&"DIV/0!",B2,1),0,0)', '#VALUE!'],
            'Z67' => ['=INDEX({"#"}&"DIV/0!",B2,1)&"x"', '#DIV/0!x'],
            'Z70' => ['=INDEX({"#"}&"DIV/0!",1,B2)&"x"', '#DIV/0!x'],
            'Z73' => ['=OFFSET(INDEX({"#"}&"DIV/0!",Z99,1),0,0)', '#VALUE!'],
            'Z76' => ['=INDEX({"#"}&"DIV/0!",{1},1)&"x"', '#DIV/0!x'],
            'Z79' => ['=INDEX({"#"}&"DIV/0!",B2:B2,1)&"x"', '#DIV/0!x'],
            // Extreme numeric OFFSET & INDEX float-to-int overflow guards
            'Z82' => ['=OFFSET(A1,1E100,0)', '#REF!'],
            'Z85' => ['=OFFSET(A1,0,1E100)', '#REF!'],
            'Z88' => ['=OFFSET(A1,-1E+100,0)', '#REF!'],
            'Z91' => ['=OFFSET(A1,"1E+100",0)', '#REF!'],
            'Z94' => ['=OFFSET(A1,18446744073709551616,0)', '#REF!'],
            'Z97' => ['=OFFSET(A1,0,0,18446744073709551616+4096,1)', '#REF!'],
            'Z100' => ['=OFFSET(A1,0,0,9223372036854775807,1)', '#REF!'],
            'Z103' => ['=OFFSET(B1,0,0,1,9223372036854775807)', '#REF!'],
            'Z106' => ['=OFFSET(INDEX(A1:A3,1E+100,1),0,0)', '#REF!'],
            'Z109' => ['=OFFSET(A1,"#DIV/0!",0)', '#VALUE!'],
            'Z112' => ['=OFFSET(A1,1/0,0)', '#DIV/0!'],
            'Z115' => ['=OFFSET(MultiArea,0,0)', '#VALUE!'],
            'Z118' => ['=OFFSET(WholeRow,0,0)', '#VALUE!'],
            'Z121' => ['=OFFSET(WholeCol,0,0)', '#VALUE!'],
            // Broadened text functions, array results, CHOOSE 1D flatten, ROW/COLUMN missing sheet
            'Z124' => ['=ROWS(A1:LEFT("#DIV/0!abc",7))', '#REF!'],
            'Z127' => ['=OFFSET(LEFT("#DIV/0!abc",7),0,0)', '#VALUE!'],
            'Z130' => ['=OFFSET(RIGHT("abc#DIV/0!",7),0,0)', '#VALUE!'],
            'Z133' => ['=OFFSET(MID("x#DIV/0!y",2,7),0,0)', '#VALUE!'],
            'Z136' => ['=OFFSET(TEXTJOIN("",TRUE,"#","DIV/0!"),0,0)', '#VALUE!'],
            'Z139' => ['=OFFSET(SUBSTITUTE("#DIV/1!","1","0"),0,0)', '#VALUE!'],
            'Z142' => ['=OFFSET(REPT("#REF!",1),0,0)', '#VALUE!'],
            'Z145' => ['=LEFT("abc",-1)&"x"', '#VALUE!'],
            'Z148' => ['=INDEX(UPPER({"#div/0!";"#ref!"}),1,1)&"x"', '#DIV/0!x'],
            'Z151' => ['=OFFSET(INDEX(UPPER({"#div/0!";"#ref!"}),1,1),0,0)', '#VALUE!'],
            'Z154' => ['=INDEX(TRIM({"#DIV/0!";"#REF!"}),1,1)&"x"', '#DIV/0!x'],
            'Z157' => ['=INDEX(CLEAN({"#DIV/0!";"#REF!"}),1,1)&"x"', '#DIV/0!x'],
            'Z160' => ['=INDEX(CONCATENATE({"#";"#"},"DIV/0!"),1,1)&"x"', '#DIV/0!x'],
            'Z163' => ['=INDEX(UPPER({"#div/0!";1/0}),1,1)&"x"', '#DIV/0!x'],
            'Z166' => ['=INDEX(UPPER({"#div/0!";1/0}),2,1)&"x"', '#DIV/0!'],
            'Z169' => ['=CHOOSE(1,{"#",#N/A}&"DIV/0!","ok")&"x"', '#DIV/0!x'],
        ];
        foreach ($cases as $coord => [$formula]) {
            $s->setCellValue($coord, $formula);
        }
        $s->setCellValue('Z178', '=IFNA({1/0;2},"ok")&"x"');
        $s->setCellValue('Z181', '=IFNA(D1:D2,"ok")&"x"');
        $s->setCellValue('Z184', '=INDEX({"#"}&"DIV/0!",Z99,1)&"x"');
        // Row-1 CONCATENATE implicit intersection in value mode
        $s->setCellValue('F1', '=CONCATENATE(L1:L2,"LC!")&"x"');
        $s->setCellValue('G1', '=OFFSET(CONCATENATE(L1:L2,"LC!"),0,0)');
        $s->setCellValue('H1', '=CONCATENATE(M1:M2,"IV/0!")&"x"');
        $s->setCellValue('I1', '=OFFSET(CONCATENATE(M1:M2,"IV/0!"),0,0)');
        $s->setCellValue('J1', '=ROWS(A1:CONCATENATE(M1:M2,"IV/0!"))');

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calculation->setInstanceArrayReturnType($arrayMode);
            $calculation->clearCalculationCache();
            $isArr = $arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY;
            foreach ($cases as $coord => [$formula, $expected]) {
                self::assertSame($expected, $s->getCell($coord)->getCalculatedValue(), "$formula ($arrayMode)");
            }
            self::assertSame($isArr ? [['#DIV/0!'], ['2x']] : '#DIV/0!', $s->getCell('Z178')->getCalculatedValue(), "IFNA array ($arrayMode)");
            self::assertSame($isArr ? [['#DIV/0!'], ['2x']] : '#DIV/0!', $s->getCell('Z181')->getCalculatedValue(), "IFNA range ($arrayMode)");
            self::assertSame($isArr ? [['#DIV/0!x']] : '#DIV/0!x', $s->getCell('Z184')->getCalculatedValue(), "INDEX blank row ($arrayMode)");
            if (!$isArr) {
                self::assertSame('#CALC!x', $s->getCell('F1')->getCalculatedValue());
                self::assertSame('#VALUE!', $s->getCell('G1')->getCalculatedValue());
                self::assertSame('#DIV/0!x', $s->getCell('H1')->getCalculatedValue());
                self::assertSame('#VALUE!', $s->getCell('I1')->getCalculatedValue());
                self::assertSame('#REF!', $s->getCell('J1')->getCalculatedValue());
            }
        }

        // Mixed relative/absolute NamedRange ('A$1:$B$1') evaluated in C3 -> normalized B1:C1
        $mixedCases = [
            '=SUM(Mixed)' => 5,
            '=SUM(INDIRECT("Mixed"))' => 5,
            '=SUM(OFFSET(Mixed,0,0))' => 5,
            '=OFFSET(INDEX(Mixed,1,1),0,0)' => 2,
        ];
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            foreach ($mixedCases as $formula => $expected) {
                $calculation->setInstanceArrayReturnType($arrayMode);
                $s->setCellValue('C3', $formula);
                $calculation->clearCalculationCache();
                self::assertSame($expected, $s->getCell('C3')->getCalculatedValue(), "C3 $formula ($arrayMode)");
            }
        }
    }

    public function testRoundEightIndexBoundsTextErrorsCommaSheetArrayOffsetAndUnionRegressions(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $s = $spreadsheet->getActiveSheet();
        $s->setTitle('Sheet1');
        $s->setCellValue('A1', 1);
        $s->setCellValue('A2', 2);
        $s->setCellValue('B2', 20);
        $s->setCellValue('C3', 30);
        $s->setCellValue('D1', 'ok');
        $s->setCellValue('D2', '=1/0');
        $s->setCellValue('E1', '=1/0');
        $s->setCellValue('E2', 2);
        for ($i = 1; $i <= 40; ++$i) {
            $s->setCellValue("K{$i}", 'x');
        }

        $s2 = $spreadsheet->createSheet();
        $s2->setTitle('Sheet2');
        $s2->setCellValue('A1', 100);
        $s2->setCellValue('A2', 200);

        $sComma = $spreadsheet->createSheet();
        $sComma->setTitle('A,B');
        $sComma->setCellValue('A1', 100);
        $sComma->setCellValue('A2', 200);

        $spreadsheet->addNamedRange(new NamedRange('CrossRange2', $s2, 'Sheet2!$A$1:Sheet2!$A$2'));
        $spreadsheet->addNamedRange(new NamedRange('CommaName', $s, "'A,B'!" . '$A$2:$A$1'));

        $cases = [
            'Z1' => ['=IFERROR(INDEX(XFE1,1.0,1),"ok")', 'ok'],
            'Z2' => ['=IFERROR(INDEX(XFE1,"1",1),"ok")', 'ok'],
            'Z3' => ['=UNICHAR(55296)&"x"', '#N/A'],
            'Z4' => ['=UNICHAR(1114110)&"x"', '#N/A'],
            'Z5' => ['=INDEX(UNICHAR({55296;65}),1,1)&"x"', '#N/A'],
            'Z6' => ['=OFFSET(UNICHAR(55296),0,0)', '#N/A'],
            'Z7' => ['=ROWS(A1:UNICHAR(55296))', '#N/A'],
            'Z8' => ['=ROW(UNICHAR(55296))', '#N/A'],
            'Z9' => ['=IFNA(UNICHAR(55296)&"x","handled")', 'handled'],
            'Z10' => ['=REPT("x",-0.5)&"x"', '#VALUE!'],
            'Z11' => ['=TEXTJOIN(REPT("a",17000),TRUE,"a","b","c")&"x"', '#CALC!'],
            'Z12' => ['=TEXTJOIN(REPT("a",1000),TRUE,K1:K40)&"x"', '#CALC!'],
            'Z13' => ['=REPLACE(REPT("a",32767),1,0,"b")&"x"', '#VALUE!'],
            'Z14' => ['=SUBSTITUTE(REPT("a",20000),"a","bb")&"x"', '#VALUE!'],
            'Z15' => ['=INDEX(TEXTJOIN({"a";"b"},TRUE,{1;#N/A}),1,1)&"x"', '#N/A'],
            'Z16' => ['=INDEX(TEXTJOIN({"-";"_"},TRUE,D1:D2),1,1)&"x"', '#DIV/0!'],
            'Z17' => ['=INDEX(TEXTJOIN("",{TRUE;FALSE},E1:E2),2,1)&"x"', '#DIV/0!'],
            'Z18' => ['=INDEX(TEXTBEFORE({"a-b","c-d"},{1/0,"-"}),1,2)&"x"', '#DIV/0!'],
            'Z19' => ['=INDEX(TEXTAFTER({"a-b","c-d"},{1/0,"-"}),1,2)&"x"', '#DIV/0!'],
            'Z20' => ['=SUM(INDIRECT("CommaName"))', 300],
            'Z21' => ['=SUM(INDIRECT("\'A,B\'!A2:A1"))', 300],
            'Z22' => ['=INDEX(CrossRange2,2,1)', 200],
            'Z23' => ['=OFFSET(INDEX(CrossRange2,1,1),0,0)', 100],
            'Z24' => ['=OFFSET(INDEX(CrossRange2,2,1),0,0)', 200],
            'Z25' => ['=ROW(INDEX(CrossRange2,2,1))', 2],
            'Z26' => ['=ROWS(Sheet2!A1:INDEX(CrossRange2,2,1))', 2],
            'Z27' => ['=OFFSET(A1,{"#DIV/0!"},0)', '#VALUE!'],
            'Z28' => ['=OFFSET(A1,INDEX({"#DIV/0!"},0,1),0)', '#VALUE!'],
            'Z29' => ['=OFFSET(A1,0,0,1,{"#DIV/0!"})', '#VALUE!'],
            'Z30' => ['=OFFSET(A1,{"#"}&"DIV/0!",0)', '#VALUE!'],
            'Z31' => ['=OFFSET(A1,{"#DIV/0!",1},0)', '#VALUE!'],
            'Z32' => ['=OFFSET(A1,0,0,{"#DIV/0!"},1)', '#VALUE!'],
            'Z33' => ['=OFFSET(A1,INDEX({"#DIV/0!"},A1:A1,1),0)', '#VALUE!'],
            'Z34' => ['=OFFSET(A1,{1/0},0)', '#DIV/0!'],
            'Z35' => ['=ROWS(A1:CHOOSE(1,{"#",#N/A}&"DIV/0!","ok"))', '#REF!'],
            'Z36' => ['=ROWS(CHOOSE(1,{"#",#N/A}&"DIV/0!","ok"):A1)', '#REF!'],
            'Z37' => ['=INDEX(IF({TRUE;FALSE},"#DIV/0!",1/0),1,1)&"x"', '#DIV/0!x'],
            'Z38' => ['=INDEX(IF({TRUE;FALSE},"#DIV/0!",1/0),2,1)&"x"', '#DIV/0!'],
            'Z39' => ['=TEXTBEFORE("#N/A|abc","|")&"x"', '#N/Ax'],
            'Z40' => ['=TEXTBEFORE("abc","|")&"x"', '#N/A'],
            'Z41' => ['=TEXTBEFORE("abc","|",1,0,0,"#N/A")&"x"', '#N/Ax'],
            'Z42' => ['=SUM(INDIRECT("A1:A2:garbage"))', '#REF!'],
            'Z43' => ['=INDIRECT("R1C1"&CHAR(10),FALSE)', '#REF!'],
            'Z44' => ['=MID("#VALUE!",TRUE,7)&"x"', '#VALUE!x'],
            'Z45' => ['=REPLACE("#VALUE!",TRUE,0,"")&"x"', '#VALUE!x'],
            'Z46' => ['=VALUETOTEXT("#VALUE!",FALSE)&"x"', '#VALUE!x'],
            'Z47' => ['=TEXT("#VALUE!","@")&"x"', '#VALUE!x'],
            'Z48' => ['=OFFSET((C3,B2),0,0)', '#VALUE!'],
            'Z49' => ['=ISREF((C3,B2))', true],
        ];
        foreach ($cases as $coord => [$formula]) {
            $s->setCellValue($coord, $formula);
        }
        $s->setCellValue('Z55', '=INDEX(IFNA({2;#N/A},{1/0;"#REF!"}),2,1)&"x"');

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calculation->setInstanceArrayReturnType($arrayMode);
            $calculation->clearCalculationCache();
            $isArr = $arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY;
            foreach ($cases as $coord => [$formula, $expected]) {
                self::assertSame($expected, $s->getCell($coord)->getCalculatedValue(), "$formula ($arrayMode)");
            }
            self::assertSame($isArr ? [['#DIV/0!'], ['#REF!x']] : '#DIV/0!', $s->getCell('Z55')->getCalculatedValue(), "IFNA nested array ($arrayMode)");
        }
    }

    public function testRound9UnionsQuotedConcatAndIndirectEdges(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $s = $spreadsheet->getActiveSheet();
        $s->setTitle('Sheet1');
        $s->setCellValue('A1', 2);
        $s->setCellValue('A2', 3);
        $s->setCellValue('A3', 4);
        $s->setCellValue('B1', 10);
        $s->setCellValue('B2', 20);
        $s->setCellValue('C3', 30);
        $s->setCellValue('H4', '=1/0');

        $s2 = $spreadsheet->createSheet();
        $s2->setTitle('Sheet2');
        $s2->setCellValue('A1', 100);
        $s2->setCellValue('A2', 200);

        $spreadsheet->addNamedRange(new NamedRange('HalfSheetNR', $s, '$A$1:Sheet2!$A$2'));

        $cases = [
            'M10' => ['=SUM((A1,B2,C3))', 52],
            'M11' => ['=COUNT((A1,B2,C3))', 3],
            'M12' => ['=SUM((A1,H4,C3))', '#DIV/0!'],
            'M13' => ['=IFERROR(INDEX((A1,B2),1,1),"ok")', 2],
            'M14' => ['=OFFSET((C3,B2),0,0)', '#VALUE!'],
            'M15' => ['=REPT("#DIV/0!",2)&"x"', '#DIV/0!#DIV/0!x'],
            'M16' => ['=REPT("#VALUE!",1E+100)&"x"', '#VALUE!'],
            'M17' => ['=REPT("#VALUE!",1E+19)&"x"', '#VALUE!'],
            'M18' => ['=REPT(H4,2)&"x"', '#DIV/0!'],
            'M19' => ['=CONCAT("#REF!","txt")&"x"', '#REF!txtx'],
            'M20' => ['=CONCAT("#REF!",H4)&"x"', '#DIV/0!'],
            'M21' => ['=CONCATENATE("#REF!","txt")&"x"', '#REF!txtx'],
            'M22' => ['=CONCATENATE("#REF!",H4)&"x"', '#DIV/0!'],
            'M23' => ['=TEXTJOIN("-",TRUE,"#N/A","txt")&"x"', '#N/A-txtx'],
            'M24' => ['=TEXTJOIN("",TRUE,"#N/A","")&"x"', '#N/Ax'],
            'M25' => ['=TEXTJOIN("-",TRUE,"#N/A",H4)&"x"', '#DIV/0!'],
            'M26' => ['=REPLACE("#VAL",5,Z99,"UE!")&"x"', '#VALUE!x'],
            'M27' => ['=REPLACE("#VAL",5,,"UE!")&"x"', '#VALUE!x'],
            'M28' => ['=ROWS(A1:REPLACE("#VAL",5,Z99,"UE!"))', '#REF!'],
            'M29' => ['=SUM(INDIRECT("A:B"))', 39],
            'M30' => ['=SUM(INDIRECT("B:A"))', 39],
            'M31' => ['=SUM(INDIRECT("$B:$A"))', 39],
            'M32' => ['=SUM(INDIRECT("1:2"))', 35],
            'M33' => ['=SUM(INDIRECT("2:1"))', 35],
            'M34' => ['=SUM(INDIRECT("HalfSheetNR"))', '#REF!'],
            'M35' => ['=ROW(OFFSET(A1,1048575.9,0))', 1048576],
            'M36' => ['=TEXTBEFORE("x#N/Ay","z")&"x"', '#N/A'],
            'M37' => ['=TEXTAFTER("x#N/Ay","z")&"x"', '#N/A'],
        ];
        foreach ($cases as $coord => [$formula]) {
            $s->setCellValue($coord, $formula);
        }
        $s->setCellValue('M40', '=REPT({"#DIV/0!";"a"},2)&"x"');
        $s->setCellValue('M44', '=CONCATENATE({"#REF!";"a"},"txt")&"x"');
        $s->setCellValue('M48', '=TEXTJOIN({"-";","},TRUE,"#N/A","txt")&"x"');
        $s->setCellValue('M52', '=IF({TRUE;FALSE},"first",{"a";"#REF!"})&"x"');
        $s->setCellValue('M56', '=LEFT({"#N/A",H4},{4,4})&"x"');
        $s->setCellValue('M60', '=CONCATENATE({"#REF!","a"},{"1","2","3"})');

        self::assertSame("'Sheet1'!A1:A1048576", LookupRef\Offset::resolveReference('A1', 0, 0, 1048576.9, 1, $s->getCell('M70')));
        self::assertNull(LookupRef\Offset::resolveReference('A1', 0, 0, 1048577.0, 1, $s->getCell('M70')));

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calculation->setInstanceArrayReturnType($arrayMode);
            $calculation->clearCalculationCache();
            $isArr = $arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY;
            foreach ($cases as $coord => [$formula, $expected]) {
                self::assertSame($expected, $s->getCell($coord)->getCalculatedValue(), "$formula ($arrayMode)");
            }
            self::assertSame($isArr ? [['#DIV/0!#DIV/0!x'], ['aax']] : '#DIV/0!#DIV/0!x', $s->getCell('M40')->getCalculatedValue());
            self::assertSame($isArr ? [['#REF!txtx'], ['atxtx']] : '#REF!txtx', $s->getCell('M44')->getCalculatedValue());
            self::assertSame($isArr ? [['#N/A-txtx'], ['#N/A,txtx']] : '#N/A-txtx', $s->getCell('M48')->getCalculatedValue());
            self::assertSame($isArr ? [['#N/Ax', '#DIV/0!']] : '#N/Ax', $s->getCell('M56')->getCalculatedValue());
            self::assertSame($isArr ? [['#REF!1', 'a2', '3']] : '#REF!1', $s->getCell('M60')->getCalculatedValue());
            if (!$isArr) {
                self::assertSame('fx', $s->getCell('M52')->getCalculatedValue());
            } else {
                try {
                    $s->getCell('M52')->getCalculatedValue();
                    self::fail('Expected CalculationException for unstringable nested array in array mode');
                } catch (CalcException $e) {
                    self::assertStringContainsString('Unable to bind unstringable array', $e->getMessage());
                }
            }
        }
    }

    public function testRound10UnionIndexQuotedTextAndIndirectLinearScan(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $s = $spreadsheet->getActiveSheet();
        $s->setTitle('Sheet1');
        $s->setCellValue('A1', 2);
        $s->setCellValue('A2', 3);
        $s->setCellValue('B1', 10);
        $s->setCellValue('B2', 20);
        $s->setCellValue('C3', 30);
        $s->setCellValue('H4', '=1/0');
        $s->setCellValue('XFD2', 99);

        $cases = [
            'M15' => ['=OFFSET(INDEX((A1:A2,B1:B2),1,1),1,0)', 3],
            'M16' => ['=ISREF(INDEX((A1:A2,B1:B2),1,1))', true],
            'M17' => ['=ROW(INDEX((A1:A2,B1:B2),1,1))', 1],
            'M18' => ['=IFERROR(INDEX((A1,B2),2,1),"caught")', 'caught'],
            'M19' => ['=INDEX((A1,B2),1,1)', 2],
            'M20' => ['=INDEX((A1:A2,B1:B2),2,1,2)', 20],
            'M21' => ['=OFFSET(INDEX((A1:A2,B1:B2),1,1,2),1,0)', 20],
            'M22' => ['=INDEX((A1:A2,B1:B2),1,1,)', 2],
            'M23' => ['=INDEX((A1:A2,B1:B2),1,1,3)', '#REF!'],
            'M24' => ['=INDEX((A1:A2,B1:B2),1,1,0)', '#VALUE!'],
            'M25' => ['=ROW((C3,B2))', '#VALUE!'],
            'M26' => ['=COLUMN((C3,B2))', '#VALUE!'],
            'M27' => ['=FORMULATEXT((C3,B2))', '#N/A'],
            'M28' => ['=ROWS(REPT({"#REF!","a";"b","c";"d","e"},{1;1}))', 2],
            'M29' => ['=ROWS(CONCATENATE({"#REF!","a";"b","c";"d","e"},{"1";"2"}))', 3],
            'M30' => ['=ROWS(TEXTJOIN({"#REF!","a";"b","c";"d","e"},{TRUE;FALSE},"1","2"))', 2],
            'M31' => ['=CONCATENATE({"x";"a"},{"x";H4})&"x"', '#DIV/0!'],
            'M32' => ['=CONCATENATE({"#REF!";"a"},{"x";H4})&"x"', '#DIV/0!'],
            'M33' => ['=CONCATENATE({"#REF!";H4},{"x";"y"})&"x"', '#DIV/0!'],
            'M34' => ['=IFERROR(LEFT("#REF!",-1)&"x","caught")', 'caught'],
            'M35' => ['=LEFT("#REF!",1)&"x"', '#x'],
            'M36' => ['=RIGHT("#REF!",1)&"x"', '!x'],
            'M37' => ['=MID("#REF!",2,3)&"x"', 'REFx'],
            'M38' => ['=SUBSTITUTE("abc","b","#REF!")&"x"', 'a#REF!cx'],
            'M39' => ['=REPLACE("abc",2,1,"#REF!")&"x"', 'a#REF!cx'],
            'M40' => ['=SUBSTITUTE("#VALUE!","!",REPT("x",32767),2)&"y"', '#VALUE!y'],
            'M41' => ['=SUBSTITUTE("#VALUE!","!",REPT("x",32767),1)&"y"', '#VALUE!'],
            'M42' => ['=SUM(INDIRECT("XFD:XFC"))', 99],
            'M43' => ['=SUM(INDIRECT("XFD:XFD"))', 99],
        ];
        foreach ($cases as $coord => [$formula]) {
            $s->setCellValue($coord, $formula);
        }
        $s->setCellValue('M50', '=REPT({"#DIV/0!";H4},2)&"x"');
        $s->setCellValue('M54', '=REPT({"#DIV/0!";"a"},{2,3})');
        $s->setCellValue('M58', '=REPT({"#DIV/0!","a"},{2;3})');
        $s->setCellValue('M62', '=REPT({"#DIV/0!","a"},{2,3,4})');
        $s->setCellValue('M66', '=TEXTJOIN({"-";","},{TRUE,FALSE},"#N/A","","txt")');
        $s->setCellValue('M70', '=TEXTJOIN({"-";","},{TRUE;FALSE;TRUE},"#N/A","txt")');

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calculation->setInstanceArrayReturnType($arrayMode);
            $calculation->clearCalculationCache();
            $isArr = $arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY;
            foreach ($cases as $coord => [$formula, $expected]) {
                self::assertSame($expected, $s->getCell($coord)->getCalculatedValue(), "$formula ($arrayMode)");
            }
            self::assertSame($isArr ? [['#DIV/0!#DIV/0!x'], ['#DIV/0!']] : '#DIV/0!#DIV/0!x', $s->getCell('M50')->getCalculatedValue());
            self::assertSame($isArr ? [['#DIV/0!#DIV/0!', '#DIV/0!#DIV/0!#DIV/0!'], ['aa', 'aaa']] : '#DIV/0!#DIV/0!', $s->getCell('M54')->getCalculatedValue());
            self::assertSame($isArr ? [['#DIV/0!#DIV/0!', 'aa'], ['#DIV/0!#DIV/0!#DIV/0!', 'aaa']] : '#DIV/0!#DIV/0!', $s->getCell('M58')->getCalculatedValue());
            self::assertSame($isArr ? [['#DIV/0!#DIV/0!', 'aaa']] : '#DIV/0!#DIV/0!', $s->getCell('M62')->getCalculatedValue());
            self::assertSame($isArr ? [['#N/A-txt', '#N/A--txt'], ['#N/A,txt', '#N/A,,txt']] : '#N/A-txt', $s->getCell('M66')->getCalculatedValue());
            self::assertSame($isArr ? [['#N/A-txt'], ['#N/A,txt']] : '#N/A-txt', $s->getCell('M70')->getCalculatedValue());
        }
    }

    public function testRound11UnionValidationSparseIndirectAndTextRegressions(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $s = $spreadsheet->getActiveSheet();
        $s->setTitle('Sheet1');
        $s->setCellValue('A1', 2);
        $s->setCellValue('B1', 10);
        $s->setCellValue('A2', 20);
        $s->setCellValue('B2', 30);
        $s->setCellValue('C3', 50);

        $s2 = $spreadsheet->createSheet();
        $s2->setTitle('Sheet2');
        $s2->setCellValue('A1', 100);
        $s2->setCellValue('B1', 200);

        $cases = [
            'M10' => ['=IFERROR(REPLACE("#REF!",1,9223372036854775807,"X"),"caught")', 'X'],
            'M11' => ['=REPLACE("#REF!",9223372036854775807,1,"X")', '#REF!X'],
            'M12' => ['=IFERROR(SUBSTITUTE("aaa","aa",REPT("x",32767),2)&"x","caught")', 'caught'],
            'M13' => ['=SUBSTITUTE("###","##",REPT("x",32767),2)&"y"', '#VALUE!'],
            'M14' => ['=IFERROR(SUBSTITUTE("###","##",REPT("x",32767),2)&"y","caught")', 'caught'],
            'M15' => ['=SUBSTITUTE("aaa","aa",REPT("x",32767),2)&"y"', '#VALUE!'],
            'M16' => ['=TEXTBEFORE("a|b","|",Z99)&"x"', '#VALUE!'],
            'M17' => ['=IFERROR(TEXTBEFORE("a|b","|",Z99)&"x","caught")', 'caught'],
            'M18' => ['=TEXTAFTER("a|b","|",Z99)&"x"', '#VALUE!'],
            'M19' => ['=TEXTBEFORE("#REF!","!")&"x"', '#REFx'],
            'M20' => ['=TEXTBEFORE("#REF!|a","|")&"x"', '#REF!x'],
            'M21' => ['=TEXTAFTER("a|#REF!","|")&"x"', '#REF!x'],
            'M22' => ['=TEXTBEFORE("#REF!","z")&"x"', '#N/A'],
            'M23' => ['=TEXTBEFORE("#N/A,y",",",1,0,0,1/0)&"x"', '#N/Ax'],
            'M24' => ['=IFNA(LEFT("#REF!",NA()),"caught")', 'caught'],
            'M25' => ['=IFNA(LEFT("#REF!","#N/A"),"caught")', '#VALUE!'],
            'M26' => ['=INDEX((Sheet2!A1,B1),1,1,2)', '#VALUE!'],
            'M27' => ['=INDEX((Sheet2!A1,Sheet2!B1),1,1,2)', 200],
            'M28' => ['=INDEX((A1:B1,A2:B2),2,1,2)', '#REF!'],
            'M29' => ['=IFERROR(INDEX((XFE1,A1),1,1),"caught")', 'caught'],
            'M30' => ['=IFNA(INDEX((A1:A2,B1:B2),2,1,NA()),"caught")', 'caught'],
            'M31' => ['=INDEX((A1:A2,B1:B2),2,1,1/0)', '#DIV/0!'],
            'M32' => ['=INDEX((A1:A2,B1:B2),2,1,0)', '#VALUE!'],
            'M33' => ['=INDEX((A1:A2,B1:B2),2,1,"bad")', '#VALUE!'],
            'M34' => ['=INDEX((A1:A2,B1:B2),0,0,1/0)', '#DIV/0!'],
            'M35' => ['=INDEX((A1:A2,B1:B2),1,1,1E+100)', '#REF!'],
            'M36' => ['=INDEX((A1:A2,B1:B2),1,1,"#DIV/0!")', '#VALUE!'],
            'M37' => ['=INDEX((A1:A2,B1:B2),2,1,2)', 30],
            'M38' => ['=INDEX(A1:B1,1,1,2)', '#REF!'],
            'M39' => ['=TEXTJOIN("",TRUE,"#CALC!",REPT(" ",32760),REPT(" ",100))&"x"', '#CALC!x'],
            'M40' => ['=OFFSET(TEXTJOIN("",TRUE,"#CALC!",REPT(" ",32760),REPT(" ",100)),0,0)', '#VALUE!'],
            'M41' => ['=TEXTJOIN("",TRUE,"#VALUE!",REPT(" ",32760),REPT(" ",100))&"x"', '#VALUE!x'],
            'M42' => ['=ISFORMULA((C3,B2))', '#VALUE!'],
            'M43' => ['=FORMULATEXT((C3,B2))', '#N/A'],
            'M44' => ['=FORMULATEXT(OFFSET(A1,1/0,0))', '#DIV/0!'],
            'M45' => ['=ISFORMULA(OFFSET(A1,1/0,0))', '#DIV/0!'],
        ];
        foreach ($cases as $coord => [$formula]) {
            $s->setCellValue($coord, $formula);
        }
        $s->setCellValue('M50', '=SUBSTITUTE({"###";"#VALUE!"},"##",REPT("x",32767),2)&"y"');
        $s->setCellValue('M55', '={"#REF!","a";"b","c";"d","e"}&{"1";"2"}');

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calculation->setInstanceArrayReturnType($arrayMode);
            $calculation->clearCalculationCache();
            $isArr = $arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY;
            foreach ($cases as $coord => [$formula, $expected]) {
                self::assertSame($expected, $s->getCell($coord)->getCalculatedValue(), "$formula ($arrayMode)");
            }
            self::assertSame($isArr ? [['#VALUE!'], ['#VALUE!y']] : '#VALUE!', $s->getCell('M50')->getCalculatedValue());
            self::assertSame($isArr ? [['#REF!1', 'a1'], ['b2', 'c2'], ['d', 'e']] : '#REF!1', $s->getCell('M55')->getCalculatedValue());
        }

        // Sparse whole-range INDIRECT must not materialize 8M empty coordinates or exhaust memory
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $sparse = new Spreadsheet();
            Calculation::getInstance($sparse)->setInstanceArrayReturnType($arrayMode);
            $sparseSheet = $sparse->getActiveSheet();
            $sparseSheet->setCellValue('A1', 1);
            $sparseSheet->setCellValue('ADT10000', 1);
            $sparseSheet->setCellValue('XFD10001', '=SUM(INDIRECT("1:10000"))');
            $sparseSheet->setCellValue('XFD10002', '=SUM(INDIRECT("A:ADT"))');
            self::assertSame(2, $sparseSheet->getCell('XFD10001')->getCalculatedValue(), "sparse 1:10000 ($arrayMode)");
            self::assertSame(2, $sparseSheet->getCell('XFD10002')->getCalculatedValue(), "sparse A:ADT ($arrayMode)");
            $sparse->disconnectWorksheets();
        }
    }

    public function testRound12SparsePositionalOffsetPreallocIndexAndTextRegressions(): void
    {
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $isArr = $arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY;

            // Positional consumers over sparse whole-column / whole-row INDIRECT ranges
            $posBook = new Spreadsheet();
            Calculation::getInstance($posBook)->setInstanceArrayReturnType($arrayMode);
            $posSheet = $posBook->getActiveSheet();
            $posSheet->setCellValue('A1', 10);
            $posSheet->setCellValue('B500', 999);
            $posSheet->setCellValue('A20000', 20);
            $posSheet->setCellValue('B20000', 200);
            $posSheet->setCellValue('D1', '=SUMPRODUCT(INDIRECT("A:A"),INDIRECT("B:B"))');
            $posSheet->setCellValue('D2', '=SUMIF(INDIRECT("A:A"),20,INDIRECT("B:B"))');
            $posSheet->setCellValue('D3', '=VLOOKUP(10,INDIRECT("A:B"),2,FALSE)');
            $posSheet->setCellValue('D4', '=VLOOKUP(20,INDIRECT("A:B"),2,FALSE)');
            $posSheet->setCellValue('D5', '=MATCH(20,INDIRECT("A:A"),0)');
            $posSheet->setCellValue('D6', '=INDEX(INDIRECT("A:A"),20000)');
            $posSheet->setCellValue('D7', '=INDEX(INDIRECT("A:A"),2)');
            $posSheet->setCellValue('D8', '=INDEX(INDIRECT("A:A"),2,1)');
            $posSheet->setCellValue('D9', '=ROWS(INDIRECT("1:20000"))');
            $posSheet->setCellValue('D10', '=COUNTBLANK(INDIRECT("A:A"))');
            self::assertSame(4000, $posSheet->getCell('D1')->getCalculatedValue(), "SUMPRODUCT ($arrayMode)");
            self::assertEquals(200, $posSheet->getCell('D2')->getCalculatedValue(), "SUMIF ($arrayMode)");
            self::assertSame(0, $posSheet->getCell('D3')->getCalculatedValue(), "VLOOKUP 10 ($arrayMode)");
            self::assertSame(200, $posSheet->getCell('D4')->getCalculatedValue(), "VLOOKUP 20 ($arrayMode)");
            self::assertSame(20000, $posSheet->getCell('D5')->getCalculatedValue(), "MATCH ($arrayMode)");
            self::assertSame(20, $posSheet->getCell('D6')->getCalculatedValue(), "INDEX 20000 ($arrayMode)");
            self::assertSame($isArr ? null : 0, $posSheet->getCell('D7')->getCalculatedValue(), "INDEX 2 ($arrayMode)");
            self::assertSame(0, $posSheet->getCell('D8')->getCalculatedValue(), "INDEX 2,1 ($arrayMode)");
            self::assertSame(20000, $posSheet->getCell('D9')->getCalculatedValue(), "ROWS ($arrayMode)");
            self::assertSame(19998, $posSheet->getCell('D10')->getCalculatedValue(), "COUNTBLANK ($arrayMode)");
            $posSheet->setCellValue('B1', 100);
            Calculation::getInstance($posBook)->clearCalculationCache();
            $posSheet->setCellValue('D11', '=XLOOKUP(20,INDIRECT("A:A"),INDIRECT("B:B"))');
            $posSheet->setCellValue('D12', '=LOOKUP(20,INDIRECT("A:A"),INDIRECT("B:B"))');
            self::assertSame(200, $posSheet->getCell('D11')->getCalculatedValue(), "XLOOKUP ($arrayMode)");
            self::assertSame(200, $posSheet->getCell('D12')->getCalculatedValue(), "LOOKUP ($arrayMode)");
            $posBook->disconnectWorksheets();

            // 8M-cell sparse INDIRECT composed with OFFSET, INDEX, ROWS, COLUMNS, COUNTBLANK, MATCH, IF
            $sparse = new Spreadsheet();
            Calculation::getInstance($sparse)->setInstanceArrayReturnType($arrayMode);
            $sparseSheet = $sparse->getActiveSheet();
            $sparseSheet->setCellValue('A1', 1);
            $sparseSheet->setCellValue('ADT10000', 1);
            $sparseSheet->setCellValue('XFD10001', '=SUM(OFFSET(INDIRECT("1:10000"),0,0))');
            $sparseSheet->setCellValue('XFD10002', '=SUM(OFFSET(INDIRECT("A:ADT"),0,0))');
            $sparseSheet->setCellValue('XFD10003', '=INDEX(INDIRECT("1:10000"),2,1)');
            $sparseSheet->setCellValue('XFD10004', '=INDEX(INDIRECT("1:10000"),10000,800)');
            $sparseSheet->setCellValue('XFD10005', '=ROWS(INDIRECT("1:10000"))');
            $sparseSheet->setCellValue('XFD10006', '=COLUMNS(INDIRECT("1:10000"))');
            $sparseSheet->setCellValue('XFD10007', '=COUNTBLANK(INDIRECT("1:10000"))');
            $sparseSheet->setCellValue('XFD10008', '=ROWS(OFFSET(INDIRECT("1:10000"),0,0))');
            $sparseSheet->setCellValue('XFD10009', '=INDEX(OFFSET(INDIRECT("1:10000"),0,0),2,1)');
            $sparseSheet->setCellValue('XFD10010', '=SUM(IF(TRUE,INDIRECT("1:10000"),0))');
            $sparseSheet->setCellValue('XFD10011', '=MATCH(1,INDIRECT("1:10000"),0)');
            self::assertSame(2, $sparseSheet->getCell('XFD10001')->getCalculatedValue(), "OFFSET 1:10000 ($arrayMode)");
            self::assertSame(2, $sparseSheet->getCell('XFD10002')->getCalculatedValue(), "OFFSET A:ADT ($arrayMode)");
            self::assertSame(0, $sparseSheet->getCell('XFD10003')->getCalculatedValue(), "INDEX 2,1 ($arrayMode)");
            self::assertSame(1, $sparseSheet->getCell('XFD10004')->getCalculatedValue(), "INDEX 10000,800 ($arrayMode)");
            self::assertSame(10000, $sparseSheet->getCell('XFD10005')->getCalculatedValue(), "ROWS 1:10000 ($arrayMode)");
            self::assertSame(800, $sparseSheet->getCell('XFD10006')->getCalculatedValue(), "COLUMNS 1:10000 ($arrayMode)");
            self::assertSame(7999998, $sparseSheet->getCell('XFD10007')->getCalculatedValue(), "COUNTBLANK 1:10000 ($arrayMode)");
            self::assertSame(10000, $sparseSheet->getCell('XFD10008')->getCalculatedValue(), "ROWS OFFSET ($arrayMode)");
            self::assertSame(0, $sparseSheet->getCell('XFD10009')->getCalculatedValue(), "INDEX OFFSET ($arrayMode)");
            self::assertSame(2, $sparseSheet->getCell('XFD10010')->getCalculatedValue(), "SUM IF ($arrayMode)");
            self::assertSame('#N/A', $sparseSheet->getCell('XFD10011')->getCalculatedValue(), "MATCH 2D ($arrayMode)");
            $sparse->disconnectWorksheets();
        }

        // Pre-allocation guards, INDEX area_num/provenance, TEXTBEFORE/AFTER, IFERROR/IFNA fallbacks
        $book = new Spreadsheet();
        $s = $book->getActiveSheet();
        $s->setCellValue('A1', 10);
        $s->setCellValue('A2', 20);
        $s->setCellValue('B1', 30);
        $s->setCellValue('B2', 40);
        $s->setCellValue('D1', '|');
        $cases = [
            'F1' => ['=IFERROR(SUBSTITUTE(REPT("#REF!",5000),"#REF!",REPT("x",32767)),"caught")', 'caught', 'caught'],
            'F4' => ['=IFERROR(TEXTJOIN(REPT("x",32767),FALSE,"#N/A",A1:A5000),"caught")', 'caught', 'caught'],
            'F7' => ['=IFERROR(INDEX({"a","b"},2,1)&"x","caught")', 'caught', 'caught'],
            'F10' => ['=IFERROR(INDEX({"a","b"},1,1,1/0)&"x","caught")', 'caught', 'caught'],
            'F13' => ['=INDEX({"#REF!","#N/A"},2,1)&"x"', '#REF!', '#REF!'],
            'F16' => ['=OFFSET(INDEX({"#REF!","#N/A"},2,1),0,0)', '#REF!', '#REF!'],
            'F19' => ['=INDEX({"#REF!","a"},1,1,2)&"x"', '#REF!', '#REF!'],
            'F22' => ['=INDEX({"#DIV/0!"},1,1,1/0)&"x"', '#DIV/0!', '#DIV/0!'],
            'F25' => ['=INDEX({"#VALUE!"},1,1,0)&"x"', '#VALUE!', '#VALUE!'],
            'F28' => ['=IFERROR(LEFT("#REF!",-1E+100)&"x","caught")', 'caught', 'caught'],
            'F31' => ['=IFERROR(REPLACE("#REF!",1,-1E+100,"a")&"x","caught")', 'caught', 'caught'],
            'F34' => ['=IFERROR(TEXTBEFORE("#REF!","!",1,"#N/A")&"x","caught")', 'caught', 'caught'],
            'F37' => ['=IFERROR(TEXTAFTER("#REF!","R",1,0,"#DIV/0!")&"x","caught")', 'caught', 'caught'],
            'F40' => ['=TEXTBEFORE({"#N/A#REF!";"#DIV/0!#REF!"},"#REF!")&"x"', '#N/Ax', [['#N/Ax'], ['#DIV/0!x']]],
            'F44' => ['=TEXTAFTER({"b#REF!#N/A";"d#REF!#DIV/0!"},"#REF!")&"x"', '#N/Ax', [['#N/Ax'], ['#DIV/0!x']]],
            'F48' => ['=TEXTBEFORE("#DIV/0!|a",{"#REF!",D1})&"x"', '#DIV/0!x', '#DIV/0!x'],
            'F52' => ['=TEXTBEFORE({"#N/A|a";"#DIV/0!|b"},{"#REF!","|"})&"x"', '#N/Ax', [['#N/Ax'], ['#DIV/0!x']]],
            'F56' => ['=INDEX(A1:A2,1,1,TRUE)', 10, 10],
            'F59' => ['=INDEX((A1:A2,B1:B2),1,1,TRUE)', 10, 10],
            'F62' => ['=INDEX((A1:A2,B1:B2),1,1,FALSE)', '#VALUE!', '#VALUE!'],
            'F65' => ['=INDEX((A1:A2,B1:B2),1,1,Z99)', '#VALUE!', '#VALUE!'],
            'F68' => ['=INDEX((A1:A2,B1:B2),1,1,)', 10, 10],
            'F71' => ['=IFERROR({1/0;2},"#REF!")&"x"', '#REF!x', [['#REF!x'], ['2x']]],
            'F75' => ['=IFNA({NA();2},"#REF!")&"x"', '#REF!x', [['#REF!x'], ['2x']]],
            'F79' => ['=IFERROR(1/0,{"#REF!";"ok"})&"x"', '#REF!x', [['#REF!x'], ['okx']]],
            'F83' => ['=IFNA(NA(),{"#REF!";"ok"})&"x"', '#REF!x', [['#REF!x'], ['okx']]],
            'F87' => ['=INDEX({"#REF!";"#N/A"},{1;2},1)&"x"', '#REF!x', [['#REF!x'], ['#N/Ax']]],
            'F91' => ['=INDEX({"#REF!";"#N/A"},{1;99},1)&"x"', '#REF!x', [['#REF!x'], ['#REF!']]],
        ];
        foreach ($cases as $coord => [$formula]) {
            $s->setCellValue($coord, $formula);
        }
        $calc = Calculation::getInstance($book);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calc->setInstanceArrayReturnType($arrayMode);
            $calc->clearCalculationCache();
            foreach ($cases as $coord => [$formula, $expVal, $expArr]) {
                $expected = $arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY ? $expArr : $expVal;
                self::assertSame($expected, $s->getCell($coord)->getCalculatedValue(), "$formula ($arrayMode)");
            }
        }
        $book->disconnectWorksheets();
    }

    public function testRound13ReentrantSparseChooseBlankIfIsFormulaAndPreallocRegressions(): void
    {
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            // Re-entrant OFFSET inside sparse OFFSET & sparse CHOOSE / blank-IF / missing-sheet ref functions
            $book = new Spreadsheet();
            Calculation::getInstance($book)->setInstanceArrayReturnType($arrayMode);
            $sheet = $book->getActiveSheet();
            $sheet->setCellValue('C1', 7);
            $sheet->setCellValue('A1', 1);
            $sheet->setCellValue('A20000', '=OFFSET(C1,0,0)');
            $sheet->setCellValue('B1', '=1+1');
            $sheet->setCellValue('F1', '=OFFSET(C1,0,0)');
            $sheet->setCellValue('F20000', 42);

            $cases = [
                'H10' => ['=ROWS(OFFSET(A1,0,0,20000,1))', 20000],
                'H11' => ['=COUNTBLANK(OFFSET(A1,0,0,20000,1))', 19998],
                'H12' => ['=INDEX(OFFSET(A1,0,0,20000,1),2,1)', 0],
                'H13' => ['=MATCH(7,OFFSET(A1,0,0,20000,1),0)', 20000],
                'H14' => ['=ROWS(CHOOSE(1,INDIRECT("F:F"),0))', 20000],
                'H15' => ['=MATCH(42,CHOOSE(1,INDIRECT("F:F"),0),0)', 20000],
                'H16' => ['=ROWS(CHOOSE(1,OFFSET(F1,0,0,20000,1),0))', 20000],
                'H17' => ['=MATCH(42,CHOOSE(1,OFFSET(F1,0,0,20000,1),0),0)', 20000],
                'H18' => ['=ROWS(IF(Z99,INDIRECT("F:F"),0))', 20000],
                'H19' => ['=INDEX(IF(Z99,INDIRECT("F:F"),0),2,1)', 0],
                'H20' => ['=COUNTBLANK(IF(Z99,INDIRECT("F:F"),0))', 19998],
                'H21' => ['=ISFORMULA(1/0)', '#DIV/0!'],
                'H22' => ['=ISFORMULA(Missing!B1)', '#REF!'],
                'H23' => ['=FORMULATEXT(Missing!B1)', '#REF!'],
                'H24' => ['=ISFORMULA(IF(TRUE,Missing!B1,A1))', '#REF!'],
                'H25' => ['=FORMULATEXT(IF(TRUE,Missing!B1,A1))', '#REF!'],
                'H26' => ['=ISFORMULA(ABCDEFG)', true],
                'H27' => ['=IFERROR(SUBSTITUTE(REPT("#REF!",5000),"#",REPT("x",32767)),"caught")', 'caught'],
                'H28' => ['=IFERROR(TEXTJOIN(REPT("x",32767),FALSE,LEFT("#REF!",1),A1:A5000),"caught")', 'caught'],
                'H29' => ['=VALUETOTEXT("#VALUE!",5)&"x"', '#VALUE!x'],
                'H30' => ['=CHAR("#REF!")&"x"', '#REF!'],
            ];
            foreach ($cases as $coord => [$formula, $expected]) {
                $sheet->setCellValue($coord, $formula);
                self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($arrayMode)");
            }
            $book->disconnectWorksheets();

            // Re-entrant OFFSET with calculation cache disabled
            $noCache = new Spreadsheet();
            $noCacheCalc = Calculation::getInstance($noCache);
            $noCacheCalc->setInstanceArrayReturnType($arrayMode);
            $noCacheCalc->disableCalculationCache();
            $noCacheSheet = $noCache->getActiveSheet();
            $noCacheSheet->setCellValue('C1', 7);
            $noCacheSheet->setCellValue('A1', '=OFFSET(C1,0,0)');
            $noCacheSheet->setCellValue('A20000', 42);
            $noCacheSheet->setCellValue('H1', '=ROWS(OFFSET(INDIRECT("A:A"),0,0))');
            $noCacheSheet->setCellValue('H2', '=INDEX(OFFSET(INDIRECT("A:A"),0,0),2,1)');
            $noCacheSheet->setCellValue('H3', '=COUNTBLANK(OFFSET(INDIRECT("A:A"),0,0))');
            self::assertSame(20000, $noCacheSheet->getCell('H1')->getCalculatedValue(), "nocache ROWS ($arrayMode)");
            self::assertSame(0, $noCacheSheet->getCell('H2')->getCalculatedValue(), "nocache INDEX ($arrayMode)");
            self::assertSame(19998, $noCacheSheet->getCell('H3')->getCalculatedValue(), "nocache COUNTBLANK ($arrayMode)");
            $noCache->disconnectWorksheets();

            // Huge 163M-cell sparse blank-IF and range operator ':' stay within 128M memory_limit
            $huge = new Spreadsheet();
            Calculation::getInstance($huge)->setInstanceArrayReturnType($arrayMode);
            $hugeSheet = $huge->getActiveSheet();
            $hugeSheet->setCellValue('XFD1', 5);
            $hugeSheet->setCellValue('A10000', 7);
            $hugeSheet->setCellValue('B10001', '=ROWS(IF(Z99,INDIRECT("1:10000"),0))');
            $hugeSheet->setCellValue('B10002', '=SUM(A1:INDIRECT("1:10000"))');
            $hugeSheet->setCellValue('B10003', '=ROWS(A1:INDIRECT("1:10000"))');
            self::assertSame(10000, $hugeSheet->getCell('B10001')->getCalculatedValue(), "huge IF(Z99) ($arrayMode)");
            self::assertSame(12, $hugeSheet->getCell('B10002')->getCalculatedValue(), "huge SUM A1:INDIRECT ($arrayMode)");
            self::assertSame(10000, $hugeSheet->getCell('B10003')->getCalculatedValue(), "huge ROWS A1:INDIRECT ($arrayMode)");
            $huge->disconnectWorksheets();
        }
    }

    public function testRound14SparseCrossSheetNamedFormulaUnionDirectApiTextJoinAndIndexRegressions(): void
    {
        // Direct PHP API calls must return dense materialized arrays preserving cell positions
        $apiBook = new Spreadsheet();
        $apiWs = $apiBook->getActiveSheet();
        $apiWs->setCellValue('F1', 7);
        $apiWs->setCellValue('F20000', 42);
        $offRes = LookupRef\Offset::OFFSET('F1', 0, 0, 20000, 1, $apiWs->getCell('A1'));
        self::assertNull(LookupRef\Matrix::index($offRes, 2, 1));
        self::assertSame(42, LookupRef\Matrix::index($offRes, 20000, 1));
        $indRes = LookupRef\Indirect::INDIRECT('F:F', true, $apiWs->getCell('A1'));
        self::assertNull(LookupRef\Matrix::index($indRes, 2, 1));
        self::assertSame(42, LookupRef\Matrix::index($indRes, 20000, 1));
        $apiBook->disconnectWorksheets();

        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $isArr = $arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY;

            // Range ':' with scalar INDEX endpoint over 1:10000 stays sparse
            $huge = new Spreadsheet();
            Calculation::getInstance($huge)->setInstanceArrayReturnType($arrayMode);
            $hugeWs = $huge->getActiveSheet();
            $hugeWs->setCellValue('XFD1', 5);
            $hugeWs->setCellValue('A10000', 7);
            $hugeWs->setCellValue('B10001', '=SUM(A1:INDEX(INDIRECT("1:10000"),10000,16384))');
            self::assertSame(12, $hugeWs->getCell('B10001')->getCalculatedValue(), "A1:INDEX sparse ($arrayMode)");
            $huge->disconnectWorksheets();

            // Cross-sheet sparse ':' preserves worksheet qualification (including apostrophes)
            $cross = new Spreadsheet();
            Calculation::getInstance($cross)->setInstanceArrayReturnType($arrayMode);
            $main = $cross->getActiveSheet();
            $main->setTitle('Main');
            $main->setCellValue('A1', '=1+1');
            $main->setCellValue('F1', 7);
            $main->setCellValue('F20000', 888);
            $main->setCellValue('A10000', 666);
            $main->setCellValue('XFD1', 777);
            $data = $cross->createSheet();
            $data->setTitle('Data');
            $data->setCellValue('A1', '=5+5');
            $data->setCellValue('F1', 100);
            $data->setCellValue('F20000', 200);
            $data->setCellValue('A10000', 7);
            $data->setCellValue('XFD1', 5);
            $apos = $cross->createSheet();
            $apos->setTitle("O'Brien");
            $apos->setCellValue('F1', 111);
            $apos->setCellValue('F20000', 222);

            $crossCases = [
                'H10001' => ['=OFFSET(Data!F1:INDIRECT("Data!F:F"),0,0,1,1)', 100],
                'H10002' => ['=SUM(OFFSET(Data!A1:INDIRECT("Data!F:F"),0,0))', 317],
                'H10003' => ['=OFFSET(INDEX(Data!A1:INDIRECT("Data!F:F"),20000,6),0,0)', 200],
                'H10004' => ['=FORMULATEXT(INDEX(Data!A1:INDIRECT("Data!F:F"),1,1))', '=5+5'],
                'H10005' => ['=SUM(OFFSET(Data!A1:OFFSET(Data!F1,0,0,20000,1),0,0))', 317],
                'H10006' => ['=SUM(OFFSET(Data!A1:INDIRECT("Data!1:10000"),0,0))', 122],
                'H10007' => ["=OFFSET('O''Brien'!F1:INDIRECT(\"'O''Brien'!F:F\"),0,0,1,1)", 111],
            ];
            foreach ($crossCases as $coord => [$formula, $expected]) {
                $main->setCellValue($coord, $formula);
                self::assertSame($expected, $main->getCell($coord)->getCalculatedValue(), "$formula ($arrayMode)");
            }
            $cross->disconnectWorksheets();

            // NamedFormula sparse propagation, sparse union ROWS, dual-sheet NamedRange in union,
            // TEXTJOIN blank scalars, text int overflow errors, 2-arg array INDEX &, IFS array mask, IFERROR 1x1 shape
            $book = new Spreadsheet();
            Calculation::getInstance($book)->setInstanceArrayReturnType($arrayMode);
            $ws = $book->getActiveSheet();
            $ws->setCellValue('F1', 7);
            $ws->setCellValue('F20000', 42);
            $ws->setCellValue('B1', 1);
            $ws->setCellValue('B2', 2);
            $ws->setCellValue('C2', 123);
            $book->addNamedFormula(new NamedFormula('BigFoo', $ws, '=OFFSET($F$1,0,0,20000,1)'));
            $sh2 = $book->createSheet();
            $sh2->setTitle('Sheet2');
            $sh2->setCellValue('A1', 100);
            $sh2->setCellValue('A2', 200);
            $sh2->setCellValue('B1', 300);
            $sh2->setCellValue('B2', 400);
            $book->addNamedRange(new NamedRange('DualNR', $sh2, '=Sheet2!$A$1:Sheet2!$A$2'));

            $miscCases = [
                'K4' => ['=SUM(BigFoo)', 49],
                'K8' => ['=ROWS(BigFoo)', 20000],
                'K12' => ['=INDEX(BigFoo,20000,1)', 42],
                'K16' => ['=ROWS((OFFSET(F1,0,0,20000,1),B1:B2))', 20002],
                'K20' => ['=TEXTJOIN("|",FALSE,"#REF!",Z99,"ok")', '#REF!||ok'],
                'K24' => ['=IFERROR(TEXTJOIN(REPT("x",32767),FALSE,"a",Z98)&"x","caught")', 'caught'],
                'K28' => ['=IFERROR(MID("x",1E+100,1)&"x","caught")', 'caught'],
                'K32' => ['=IFERROR(LEFT("x",1E+100)&"x","caught")', 'caught'],
                'K36' => ['=IFERROR(SUBSTITUTE("x","x","y",1E+100)&"x","caught")', 'caught'],
                'K40' => ['=INDEX({"a";#DIV/0!},{1;2})&"x"', $isArr ? [['ax'], ['#DIV/0!']] : 'ax'],
                'K44' => ['=INDEX({"#REF!";"#N/A"},{1;2})&"x"', $isArr ? [['#REF!x'], ['#N/Ax']] : '#REF!x'],
                'K48' => ['="x"&INDEX({"#REF!";"#N/A"},{1;2})', $isArr ? [['x#REF!'], ['x#N/A']] : 'x#REF!'],
                'K52' => ['=INDEX((Sheet2!B1:B2,DualNR),1,1,2)', 100],
                'K56' => ['=INDEX((Sheet2!B1:B2,DualNR),1,1,1)', 300],
                'K60' => ['=IFS({TRUE,FALSE},"#REF!",TRUE,"ok")&"x"', $isArr ? [['#REF!x', 'okx']] : '#REF!x'],
                'K64' => ['=IFERROR(C2:C2,OFFSET(F1,0,0,20000,1))', $isArr ? [123] : 123],
            ];
            foreach ($miscCases as $coord => [$formula, $expected]) {
                $ws->setCellValue($coord, $formula);
                self::assertSame($expected, $ws->getCell($coord)->getCalculatedValue(), "$formula ($arrayMode)");
            }
            $book->disconnectWorksheets();
        }
    }

    public function testRound15SparseUnionsIndexSelectorsQuotedIntAndControlArrayRegressions(): void
    {
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $isArr = $arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY;

            // Explicit large A1/R1C1 INDIRECT ranges stay sparse
            $cleanBook = new Spreadsheet();
            Calculation::getInstance($cleanBook)->setInstanceArrayReturnType($arrayMode);
            $cleanWs = $cleanBook->getActiveSheet();
            $cleanWs->setCellValue('A1', 1);
            $cleanWs->setCellValue('XFD10000', 53);
            $cleanWs->setCellValue('F1', 7);
            $cleanWs->setCellValue('F20000', 42);
            $cleanWs->setCellValue('A10001', '=SUM(INDIRECT("A1:XFD10000"))');
            $cleanWs->setCellValue('A10002', '=SUM(INDIRECT("F1:F20000"))');
            $cleanWs->setCellValue('A10003', '=SUM(INDIRECT("R1C6:R20000C6",FALSE))');
            self::assertSame(61, $cleanWs->getCell('A10001')->getCalculatedValue(), "A1:XFD10000 ($arrayMode)");
            self::assertSame(49, $cleanWs->getCell('A10002')->getCalculatedValue(), "F1:F20000 ($arrayMode)");
            self::assertSame(49, $cleanWs->getCell('A10003')->getCalculatedValue(), "R1C6:R20000C6 ($arrayMode)");
            $cleanBook->disconnectWorksheets();

            // Sparse unions (> 262,144 cells), quoted int overflow, nested 2-arg INDEX errors,
            // array-selector INDEX error mask, and IFS/IF 1x1 array shape with unselected sparse branch
            $book = new Spreadsheet();
            Calculation::getInstance($book)->setInstanceArrayReturnType($arrayMode);
            $ws = $book->getActiveSheet();
            $ws->setCellValue('A1', 1);
            $ws->setCellValue('B1', 1);
            $ws->setCellValue('B2', 2);
            $ws->setCellValue('C1', 1);
            $ws->setCellValue('C2', true);
            $ws->setCellValue('C3', false);
            $ws->setCellValue('F1', 7);
            $ws->setCellValue('F4097', 42);

            $cases = [
                'D5000' => ['=ROWS((OFFSET(F1,0,0,4097,64),B1:B2))', 4099],
                'D5001' => ['=COLUMNS((F1:BQ4097,B1:B2))', 64],
                'D5002' => ['=ROWS((F1:BQ4096,B1:B2))', 4098],
                'D5003' => ['=SUM((OFFSET(F1,0,0,262144,1),B1:B2))', 52],
                'D5004' => ['=COUNTBLANK((OFFSET(F1,0,0,4097,64),B1:B2))', 4097 * 64 - 2],
                'D5005' => ['=ROWS((F1:BQ4097,B1:B2,A1:A1))', 4100],
                'D5006' => ['=LEFT("#REF!",1E+100)', '#VALUE!'],
                'D5007' => ['=IFERROR(LEFT("#REF!",1E+100)&"x","caught")', 'caught'],
                'D5008' => ['=MID("#REF!",1E+100,1)', '#VALUE!'],
                'D5009' => ['=MID("#REF!",1,1E+100)', '#VALUE!'],
                'D5010' => ['=IFERROR(MID("#REF!",1E+100,1)&"x","caught")', 'caught'],
                'D5011' => ['=SUBSTITUTE("#REF!","#","y",1E+100)', '#VALUE!'],
                'D5012' => ['=IFERROR(SUBSTITUTE("x","x","#REF!",1E+100)&"x","caught")', 'caught'],
                'D5013' => ['=REPLACE("#REF!",1E+100,1,"y")', '#VALUE!'],
                'D5014' => ['=REPLACE("#REF!",1,1E+100,"y")', '#VALUE!'],
                'D5015' => ['=LEFT("#VALUE!",1E+100)&"x"', '#VALUE!'],
                'D5016' => ['=LEFT("#REF!",1E+100)&"x"', '#VALUE!'],
                'D5017' => ['=IFERROR(LEFT(INDEX({#DIV/0!;"ok"},{1;2}),2)&"x","caught")', $isArr ? [['caught'], ['okx']] : 'caught'],
                'D5020' => ['=INDEX({"#REF!","a";"b","c"},{1;2},{1;2})&"x"', '#VALUE!'],
                'D5021' => ['=IFERROR(INDEX({"#REF!","a";"b","c"},{1;2},{1;2})&"x","caught")', 'caught'],
                'D5022' => ['=ROWS(A1:INDEX({"#REF!","a";"b","c"},{1;2},{1;2}))', '#VALUE!'],
                'D5023' => ['=INDEX({"#VALUE!","a";"b","c"},{1;2},{1;2})&"x"', '#VALUE!'],
                'D5024' => ['=INDEX({"#REF!","a";"b","c"},{1,2},{1,2})&"x"', '#VALUE!'],
                'D5025' => ['=IFS(C3:C3,F1:F20000,TRUE,99)', $isArr ? [99] : 99],
                'D5026' => ['=IFS(C3:C3,OFFSET(F1,0,0,20000,1),TRUE,99)', $isArr ? [99] : 99],
                'D5027' => ['=IF(Z99:Z99,99,F1:F20000)', $isArr ? [99] : 99],
                'D5028' => ['=IF(C2:C2,99,F1:F20000)', $isArr ? [99] : 99],
            ];
            foreach ($cases as $coord => [$formula, $expected]) {
                $ws->setCellValue($coord, $formula);
                self::assertSame($expected, $ws->getCell($coord)->getCalculatedValue(), "$formula ($arrayMode)");
            }
            Calculation::getInstance($book)->setBranchPruningEnabled(false);
            Calculation::getInstance($book)->clearCalculationCache();
            $ws->setCellValue('D5100', '=IF(C2:C2,99,F1:F20000)');
            $ws->setCellValue('D5102', '=SUM(IF(C2:C2,F1:F20000,99))');
            self::assertSame($isArr ? [99] : 99, $ws->getCell('D5100')->getCalculatedValue(), "prune=false IF ($arrayMode)");
            self::assertSame(49, $ws->getCell('D5102')->getCalculatedValue(), "prune=false SUM(IF) ($arrayMode)");
            $book->disconnectWorksheets();

            // Sparse INDEX with 1x1 cell/range selectors preserves leading blanks and full column
            $idxBook = new Spreadsheet();
            Calculation::getInstance($idxBook)->setInstanceArrayReturnType($arrayMode);
            $idxWs = $idxBook->getActiveSheet();
            $idxWs->setCellValue('F20000', 42);
            $idxWs->setCellValue('C1', 1);
            $idxWs->setCellValue('AA1', '=INDEX(INDIRECT("F:F"),0,C1)');
            $idxWs->setCellValue('AB1', '=INDEX(INDIRECT("F:F"),0,C1:C1)');
            $idxWs->setCellValue('AC1', '=SUM(INDEX(INDIRECT("F:F"),0,C1))');
            $idxWs->setCellValue('AD1', '=SUM(INDEX(INDIRECT("F:F"),0,C1:C1))');
            $idxWs->setCellValue('AE1', '=ROWS(INDEX(INDIRECT("F:F"),0,C1))');
            $idxWs->setCellValue('AF1', '=ROWS(INDEX(INDIRECT("F:F"),0,C1:C1))');
            self::assertSame(42, $idxWs->getCell('AC1')->getCalculatedValue(), "SUM INDEX C1 ($arrayMode)");
            self::assertSame(42, $idxWs->getCell('AD1')->getCalculatedValue(), "SUM INDEX C1:C1 ($arrayMode)");
            self::assertSame(20000, $idxWs->getCell('AE1')->getCalculatedValue(), "ROWS INDEX C1 ($arrayMode)");
            self::assertSame(20000, $idxWs->getCell('AF1')->getCalculatedValue(), "ROWS INDEX C1:C1 ($arrayMode)");
            if (!$isArr) {
                self::assertSame(0, $idxWs->getCell('AA1')->getCalculatedValue(), 'VALUE INDEX C1');
                self::assertSame(0, $idxWs->getCell('AB1')->getCalculatedValue(), 'VALUE INDEX C1:C1');
            } else {
                $colC1 = $idxWs->getCell('AA1')->getCalculatedValue();
                $colC1Range = $idxWs->getCell('AB1')->getCalculatedValue();
                self::assertIsArray($colC1);
                self::assertCount(20000, $colC1);
                self::assertSame([null], $colC1[0] ?? null);
                self::assertSame([42], $colC1[19999] ?? null);
                self::assertIsArray($colC1Range);
                self::assertCount(20000, $colC1Range);
                self::assertSame([null], $colC1Range[0] ?? null);
                self::assertSame([42], $colC1Range[19999] ?? null);
            }
            $idxBook->disconnectWorksheets();
        }

        // RETURN_ARRAY_AS_ERROR avoids materializing top-level sparse ranges/unions
        $errBook = new Spreadsheet();
        Calculation::getInstance($errBook)->setInstanceArrayReturnType(Calculation::RETURN_ARRAY_AS_ERROR);
        $errWs = $errBook->getActiveSheet();
        $errWs->setCellValue('Z1', '=INDIRECT("1:10000")');
        $errWs->setCellValue('Z2', '=A1:XFD10000');
        $errWs->setCellValue('Z3', '=(OFFSET(F1,0,0,262144,1),B1:B2)');
        self::assertSame('#VALUE!', $errWs->getCell('Z1')->getCalculatedValue());
        self::assertSame('#VALUE!', $errWs->getCell('Z2')->getCalculatedValue());
        self::assertSame('#VALUE!', $errWs->getCell('Z3')->getCalculatedValue());
        $errBook->disconnectWorksheets();
    }

    public function testRound16SparseUnionsControlMatchChooseAndTextRegressions(): void
    {
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $isArr = $arrayMode === Calculation::RETURN_ARRAY_AS_ARRAY;
            $book = new Spreadsheet();
            Calculation::getInstance($book)->setInstanceArrayReturnType($arrayMode);
            $ws = $book->getActiveSheet();
            $ws->setCellValue('A1', 10);
            $ws->setCellValue('B1', 1);
            $ws->setCellValue('B2', 2);
            $ws->setCellValue('C1', 1);
            $ws->setCellValue('F1', 7);
            $ws->setCellValue('F4097', 42);
            $ws->setCellValue('F20000', 42);

            $dataSheet = $book->createSheet();
            $dataSheet->setTitle('Data');
            $dataSheet->setCellValue('A1', 100);
            $dataSheet->setCellValue('A2', 200);
            $dataSheet->setCellValue('B1', 300);
            $dataSheet->setCellValue('B2', 400);

            $commaSheet = $book->createSheet();
            $commaSheet->setTitle('A,B');
            $commaSheet->setCellValue('A1', 11);
            $commaSheet->setCellValue('A2', 22);
            $commaSheet->setCellValue('B1', 33);
            $commaSheet->setCellValue('B2', 44);

            $book->setActiveSheetIndex(0);
            $book->addNamedFormula(new NamedFormula('BigUnion', $ws, '=(OFFSET($F$1,0,0,20000,1),$B$1:$B$2)'));
            $book->addNamedFormula(new NamedFormula('HugeUnion', $ws, '=(OFFSET($F$1,0,0,262144,1),$B$1:$B$2)'));

            $cases = [
                'D10001' => ['=ROWS((F1:F20000,B1:B2)+1)', 20002],
                'D10002' => ['=SUM((F1:F20000,B1:B2)+1)', 20096],
                'D10003' => ['=ROWS(0+(OFFSET(F1,0,0,20000,1),B1:B2))', 20002],
                'D10004' => ['=ROWS(""&(OFFSET(F1,0,0,20000,1),B1:B2))', 20002],
                'D10005' => ['=SUM(BigUnion)', 94],
                'D10006' => ['=ROWS(BigUnion)', 20002],
                'D10007' => ['=COUNTBLANK(BigUnion)', 19997],
                'D10008' => ['=SUM(HugeUnion)', 94],
                'D10009' => ['=ROWS(HugeUnion)', 262146],
                'D10010' => ['=OFFSET(BigUnion,0,0)', '#VALUE!'],
                'D10011' => ['=ROWS(SWITCH(C1:C1,1,INDIRECT("F:F"),0))', 20000],
                'D10012' => ['=INDEX(SWITCH(C1:C1,1,F1:F20000,0),20000,1)', 42],
                'D10013' => ['=COUNTBLANK(SWITCH(C1:C1,1,F1:F20000,0))', 19997],
                'D10014' => ['=IFERROR(LEFT(INDEX({"#REF!";#DIV/0!},{1;2}),2)&"x","caught")', $isArr ? [['#Rx'], ['caught']] : '#Rx'],
                'D10015' => ['=SUM(CHOOSE(1,9,F1:XFD1000))', 9],
                'D10016' => ['=SUM(CHOOSE(2,INDIRECT("1:10000"),A1))', 10],
                'D10017' => ['=ROWS(CHOOSE(1,F1:XFD1000,0))', 1000],
                'D10018' => ['=ROWS(CHOOSE(1,OFFSET(F1,0,0,4097,64),A1))', 4097],
                'D10019' => ['=ROWS(IFERROR(F1:XFD1000,0))', 1000],
                'D10020' => ['=ROWS(IFNA(F1:XFD1000,0))', 1000],
                'D10021' => ['=SUM(IFERROR(INDIRECT("1:10000"),0))', 63],
                'D10022' => ['=COUNTBLANK(IFERROR(F1:XFD1000,0))', 0],
                'D10023' => ['=COUNT(IFERROR(F1:XFD1000,0))', 16379000],
                'D10024' => ['=COUNTA(IFERROR(F1:XFD1000,0))', 16379000],
                'D10025' => ['=MIN(IFERROR(F1:XFD1000,0))', 0],
                'D10026' => ['=MAX(IFERROR(F1:XFD1000,0))', 7],
                'D10027' => ['=PRODUCT(IFERROR(F1:XFD1000,0))', 0.0],
                'D10028' => ['=ROWS(IF(TRUE,(F1:XFD1000,B1:B2),0))', 1002],
                'D10029' => ['=ROWS(IFERROR((F1:XFD1000,B1:B2),0))', 1002],
                'D10030' => ['=SUM(IFERROR((F1:XFD1000,B1:B2),0))', 10],
                'D10031' => ['=MATCH(42,INDIRECT("F:F"),0)', 4097],
                'D10032' => ['=MATCH(42,F1:F1048576,1)', 20000],
                'D10033' => ['=MATCH(999,F1:F1048576,0)', '#N/A'],
                'D10034' => ['=MATCH(7,INDIRECT("1:1"),0)', 6],
                'D10035' => ['=MATCH(7,INDEX(INDIRECT("1:10000"),1,0),0)', 6],
                'D10037' => ['=IFERROR(CHOOSE(1E+100,7,42),"caught")', 'caught'],
                'D10038' => ['=CHOOSE(1E+100,"x","a")', '#VALUE!'],
                'D10039' => ['=CHOOSE(1E+100,"#REF!","a")&"x"', '#VALUE!'],
                'D10040' => ['=OFFSET(CHOOSE(1E+100,A1,B1),0,0)', '#VALUE!'],
                'D10041' => ['=IFERROR(REPLACE("abc",1,9223372036854775807,"y"),"caught")', 'y'],
                'D10042' => ['=IFERROR(SUBSTITUTE("abc","","x",5),"caught")', 'abc'],
                'D10043' => ['=INDEX((Data!A1:A2,Data!B1:B2),2,1,2)', 400],
                'D10044' => ['=INDEX((OFFSET(F1,0,0,2,1),B1:B2),2,1,2)', 2],
                'D10045' => ["=INDEX(('A,B'!A1:A2,'A,B'!B1:B2),2,1,2)", 44],
            ];
            foreach ($cases as $coord => [$formula, $expected]) {
                $ws->setCellValue($coord, $formula);
                self::assertSame($expected, $ws->getCell($coord)->getCalculatedValue(), "$formula ($arrayMode)");
            }
            $book->disconnectWorksheets();
        }

        // NamedFormula sparse union works in RETURN_ARRAY_AS_ERROR mode too
        $errBook = new Spreadsheet();
        Calculation::getInstance($errBook)->setInstanceArrayReturnType(Calculation::RETURN_ARRAY_AS_ERROR);
        $errWs = $errBook->getActiveSheet();
        $errWs->setCellValue('B1', 1);
        $errWs->setCellValue('B2', 2);
        $errWs->setCellValue('F1', 7);
        $errWs->setCellValue('F4097', 42);
        $errBook->addNamedFormula(new NamedFormula('HugeUnion', $errWs, '=(OFFSET($F$1,0,0,262144,1),$B$1:$B$2)'));
        $errWs->setCellValue('D5000', '=SUM(HugeUnion)');
        $errWs->setCellValue('D5001', '=ROWS(HugeUnion)');
        $errWs->setCellValue('D5002', '=HugeUnion');
        self::assertSame(52, $errWs->getCell('D5000')->getCalculatedValue());
        self::assertSame(262146, $errWs->getCell('D5001')->getCalculatedValue());
        self::assertSame('#VALUE!', $errWs->getCell('D5002')->getCalculatedValue());
        $errBook->disconnectWorksheets();
    }

    public function testRound17SparseStructuredRefSwitchUnionMasksAggregatesAndOverflow(): void
    {
        // StructuredReference sparse table range works in VALUE, ARRAY, and ERROR modes
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY, Calculation::RETURN_ARRAY_AS_ERROR] as $mode) {
            $tblBook = new Spreadsheet();
            Calculation::getInstance($tblBook)->setInstanceArrayReturnType($mode);
            $tblWs = $tblBook->getActiveSheet();
            $tblWs->setCellValue('H1', 'Amount');
            $tblWs->setCellValue('H2', 5);
            $tblWs->setCellValue('H20001', 11);
            $tblWs->addTable(new Table('H1:H20001', 'Sales'));
            $tblWs->setCellValue('A1', '=SUM(Sales[Amount])');
            $tblWs->setCellValue('A2', '=ROWS(Sales[Amount])');
            self::assertSame(16, $tblWs->getCell('A1')->getCalculatedValue(), "SUM(Sales[Amount]) ($mode)");
            self::assertSame(20000, $tblWs->getCell('A2')->getCalculatedValue(), "ROWS(Sales[Amount]) ($mode)");
            $tblBook->disconnectWorksheets();
        }

        // Independent COLUMNS(INDEX(INDIRECT("1:10000"),1,0)) without relying on side-effects
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $mode) {
            $colBook = new Spreadsheet();
            Calculation::getInstance($colBook)->setInstanceArrayReturnType($mode);
            $colWs = $colBook->getActiveSheet();
            $colWs->setCellValue('F1', 7);
            $colWs->setCellValue('D10001', '=COLUMNS(INDEX(INDIRECT("1:10000"),1,0))');
            self::assertSame(6, $colWs->getCell('D10001')->getCalculatedValue(), "independent highest col ($mode)");
            $colWs->setCellValue('XFD1', 1);
            $colWs->setCellValue('D10002', '=COLUMNS(INDEX(INDIRECT("1:10000"),1,0))');
            self::assertSame(16384, $colWs->getCell('D10002')->getCalculatedValue(), "explicit XFD1 col ($mode)");
            $colBook->disconnectWorksheets();
        }

        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $mode) {
            $book = new Spreadsheet();
            Calculation::getInstance($book)->setInstanceArrayReturnType($mode);
            $ws = $book->getActiveSheet();
            $ws->setCellValue('A1', 10);
            $ws->setCellValue('A2', 20);
            $ws->setCellValue('B1', 1);
            $ws->setCellValue('B2', 2);
            $ws->setCellValue('F1', 7);
            $ws->setCellValue('F4097', 42);
            $book->addNamedFormula(new NamedFormula('SmallUnion', $ws, '=($A$1:$A$2,$B$1:$B$2)'));

            $cleanCases = [
                // Multi-element SWITCH preserves sparse metadata
                ['=ROWS(SWITCH({1;1},1,F1:F20000,0))', 20000],
                ['=INDEX(SWITCH({1;1},1,F1:F20000,0),4097,1)', 42],
                // INDEX over value-transformed sparse union
                ['=INDEX(IFERROR((F1:F20000,B1:B2),0),4097,1)', 42],
                ['=INDEX(IFERROR((F1:F20000,B1:B2),0),20001,1)', 1],
                ['=INDEX(IFERROR((F1:F20000,B1:B2),0),1,1,2)', '#REF!'],
                // Sparse IFERROR/IFNA union aggregates, SUBTOTAL, MATCH, and unselected-branch broadcasts within 128M
                ['=COUNT(IFERROR((F1:XFD1000,B1:B2),0))', 16379002],
                ['=COUNTA(IFERROR((F1:XFD1000,B1:B2),0))', 16379002],
                ['=MIN(IFERROR((F1:XFD1000,B1:B2),0))', 0],
                ['=MAX(IFERROR((F1:XFD1000,B1:B2),0))', 7],
                ['=PRODUCT(IFERROR((F1:XFD1000,B1:B2),0))', 0.0],
                ['=COUNT(IFNA((F1:XFD1000,B1:B2),0))', 16379002],
                ['=SUBTOTAL(9,IFERROR(F1:XFD1000,0))', 7],
                ['=SUBTOTAL(2,IFERROR(F1:XFD1000,0))', 16379000],
                ['=SUBTOTAL(4,IFERROR(F1:XFD1000,0))', 7],
                ['=SUBTOTAL(5,IFERROR(F1:XFD1000,0))', 0],
                ['=SUBTOTAL(6,IFERROR(F1:XFD1000,0))', 0.0],
                ['=MATCH(42,IFERROR(F1:F1048576,0),0)', 4097],
                ['=MATCH(0,IFERROR(F1:F1048576,0),0)', 2],
                ['=ROWS(CHOOSE({1;1},7,F1:XFD1000))', 2],
                ['=ROWS(IFERROR({1;2},F1:XFD1000))', 2],
                ['=ROWS(IF({TRUE;TRUE},7,F1:XFD1000))', 2],
                ['=ROWS(IFNA({1;1/0},F1:XFD1000))', 2],
                // Non-sparse unions preserve Union Reference metadata across IF/CHOOSE/NamedFormula
                ['=ROW(IF(TRUE,(A1:A2,B1:B2),0))', '#VALUE!'],
                ['=COLUMN(IF(TRUE,(A1:A2,B1:B2),0))', '#VALUE!'],
                ['=FORMULATEXT(IF(TRUE,(A1:A2,B1:B2),0))', '#N/A'],
                ['=ISFORMULA(IF(TRUE,(A1:A2,B1:B2),0))', '#VALUE!'],
                ['=INDEX(IF(TRUE,(A1:A2,B1:B2),0),2,1,2)', 2],
                ['=INDEX(CHOOSE(1,(A1:A2,B1:B2),0),2,1,2)', 2],
                ['=INDEX(SmallUnion,2,1,2)', 2],
                ['=ISFORMULA(SmallUnion)', '#VALUE!'],
                // R1C1 overflow guard in AddressHelper::convertToA1 (no PHP 8.6 warning)
                ['=INDIRECT("R1C[9223372036854775807]",FALSE)', '#REF!'],
            ];
            foreach ($cleanCases as $idx => [$formula, $expected]) {
                $coord = 'M' . (2000 + $idx);
                $ws->setCellValue($coord, $formula);
                self::assertSame($expected, $ws->getCell($coord)->getCalculatedValue(), "$formula ($mode)");
            }
            $ws->setCellValue('M2100', '=AVERAGE(IFERROR((F1:XFD1000,B1:B2),0))');
            self::assertEqualsWithDelta(10 / 16379002, $ws->getCell('M2100')->getCalculatedValue(), 1e-12, "AVERAGE union ($mode)");

            // Sparse quotedMask alignment & INDEX sparse coordinate lookup
            $maskSheet = $book->createSheet();
            $maskSheet->setTitle('MaskTest');
            $maskSheet->setCellValue('B1', 1);
            $maskSheet->setCellValue('B2', 2);
            $maskSheet->setCellValue('F1', 7);
            $maskSheet->setCellValue('F3', '=1/0');
            $maskSheet->setCellValue('F10', '=NA()');
            $maskSheet->setCellValue('F20000', '=1/0');
            $maskSheet->setCellValue('H3', '=1/0');
            $maskSheet->setCellValue('H4', '=NA()');
            $maskSheet->setCellValue('XFD1000', '=1/0');
            $maskCases = [
                ['=IFERROR(INDEX(IFNA(H1:H20000,"#REF!"),3,1)&"x","caught")', 'caught'],
                ['=IFERROR(INDEX(IFNA(H1:H20000,"#REF!"),4,1)&"x","caught")', '#REF!x'],
                ['=INDEX(IFNA(F1:F20000,"#REF!")&"x",3,1)', '#DIV/0!'],
                ['=INDEX(LEFT(IFNA(F1:F20000,"#REF!"),4)&"x",3,1)', '#DIV/0!'],
                ['=INDEX(IFNA(INDIRECT("F1:F20000"),"#REF!")&"x",3,1)', '#DIV/0!'],
                ['=INDEX(IFERROR(F1:F20000,"#REF!"),20000,1)&"x"', '#REF!x'],
                ['=LEFT(INDEX(IFERROR(F1:F20000,"#REF!"),20000,1),2)&"x"', '#Rx'],
                ['=INDEX(IFERROR(F1:F20000,"#REF!")&"x",20000,1)', '#REF!x'],
                ['=INDEX(IFERROR((OFFSET(F1,0,0,20000,1),B1:B2),"#REF!")&"x",20000,1)', '#REF!x'],
                ['=INDEX(IFERROR((OFFSET(F1,0,0,20000,1),B1:B2),"#REF!"),20000,1)&"x"', '#REF!x'],
                ['=INDEX(IFERROR(F1:XFD1000,"#REF!"),1000,16379)&"x"', '#REF!x'],
            ];
            foreach ($maskCases as $idx => [$formula, $expected]) {
                $coord = 'M' . (2000 + $idx);
                $maskSheet->setCellValue($coord, $formula);
                self::assertSame($expected, $maskSheet->getCell($coord)->getCalculatedValue(), "$formula ($mode)");
            }
            $book->disconnectWorksheets();
        }
    }
}
