<?php

declare(strict_types=1);

namespace PhpOffice\PhpSpreadsheetTests\Calculation\Functions\MathTrig;

use PhpOffice\PhpSpreadsheet\Calculation\Calculation;
use PhpOffice\PhpSpreadsheet\Calculation\Functions;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ExcelError;
use PhpOffice\PhpSpreadsheet\Calculation\MathTrig\Operations;
use PhpOffice\PhpSpreadsheet\Cell\DataType;
use PhpOffice\PhpSpreadsheet\NamedRange;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Worksheet\Table;
use PHPUnit\Framework\Attributes\DataProvider;

class ProductTest extends AllSetupTeardown
{
    #[DataProvider('providerPRODUCT')]
    public function testPRODUCT(mixed $expectedResult, mixed ...$args): void
    {
        $sheet = $this->getSheet();
        $row = 0;
        foreach ($args as $arg) {
            ++$row;
            $sheet->getCell("A$row")->setValue($arg);
        }
        $sheet->getCell('B1')->setValue("=PRODUCT(A1:A$row)");
        $result = $sheet->getCell('B1')->getCalculatedValue();
        self::assertEqualsWithDelta($expectedResult, $result, 1E-12);
    }

    public static function providerPRODUCT(): array
    {
        return require 'tests/data/Calculation/MathTrig/PRODUCT.php';
    }

    #[DataProvider('providerPRODUCTLiterals')]
    public function testPRODUCTLiterals(mixed $expectedResult, string $args): void
    {
        $sheet = $this->getSheet();
        $sheet->getCell('B1')->setValue("=PRODUCT($args)");
        $result = $sheet->getCell('B1')->getCalculatedValue();
        self::assertEqualsWithDelta($expectedResult, $result, 1E-12);
    }

    public static function providerPRODUCTLiterals(): array
    {
        return [
            'non-numeric literal string errors' => [ExcelError::VALUE(), '1, "y", 3'],
            'empty literal string errors' => [ExcelError::VALUE(), '1, "", 3'],
            'numeric string and TRUE literal' => [10.0, '5, "2", TRUE'],
            'FALSE literal multiplies by zero' => [0.0, '5, FALSE'],
            'TRUE literal multiplies by one' => [5.0, '5, TRUE'],
            'only TRUE literal' => [1.0, 'TRUE'],
            'only FALSE literal' => [0.0, 'FALSE'],
            'numeric string literals' => [12.0, '"3", "4"'],
            'omitted argument is ignored' => [10.0, '5, , 2'],
            'error literal propagates' => [ExcelError::DIV0(), '5, #DIV/0!, 2'],
            'inline array ignores text and booleans' => [5.0, '{5, "10", TRUE}'],
            'inline array with only text and booleans' => [0.0, '{"text", "10", TRUE}'],
            'inline array error propagates' => [ExcelError::DIV0(), '{5, #DIV/0!}'],
        ];
    }

    #[DataProvider('providerPRODUCTCellArguments')]
    public function testPRODUCTCellArguments(mixed $expectedResult, string $formula, string $arrayReturnType): void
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

    public static function providerPRODUCTCellArguments(): array
    {
        $formulas = [
            'text in a single-cell reference is ignored' => [5.0, '=PRODUCT(A1,A2)'],
            'text in the only argument yields 0' => [0.0, '=PRODUCT(A1)'],
            'numeric text in a single-cell reference is ignored' => [0.0, '=PRODUCT(A4)'],
            'formula-returned numeric text in a single-cell reference is ignored' => [0.0, '=PRODUCT(A8)'],
            'numeric text cell paired with number is ignored' => [5.0, '=PRODUCT(A2,A4)'],
            'boolean TRUE in a single-cell reference is ignored' => [0.0, '=PRODUCT(A5)'],
            'boolean TRUE cell paired with number is ignored' => [5.0, '=PRODUCT(A2,A5)'],
            'boolean FALSE cell paired with number is ignored' => [5.0, '=PRODUCT(A2,A6)'],
            'text in a reference to another sheet is ignored' => [35.0, '=PRODUCT(Other!A1,A2,A3)'],
            'text, numeric text, and booleans in a range are ignored' => [35.0, '=PRODUCT(A1:A6)'],
            'range of only text and booleans yields 0' => [0.0, '=PRODUCT(A4:A6)'],
            'mixed cell numeric text and literal numeric text and boolean' => [10.0, '=PRODUCT(A4,"2",TRUE,A2)'],
            'single-element inline text array yields 0' => [0.0, '=PRODUCT({"5"})'],
            'nonexistent single-cell reference yields 0' => [0.0, '=PRODUCT(Z99)'],
            'scalar comparison expression FALSE yields 0' => [0.0, '=PRODUCT(5,A2>10)'],
            'scalar concatenation expression coerces numeric text' => [25.0, '=PRODUCT(5,A2&"")'],
            'SUBTOTAL product ignores single-cell numeric text' => [0.0, '=SUBTOTAL(6,A4)'],
            'SUBTOTAL product ignores single-cell text' => [0.0, '=SUBTOTAL(6,A1)'],
            'SUBTOTAL product ignores single-cell boolean' => [0.0, '=SUBTOTAL(6,A5)'],
            'SUBTOTAL product combines single-cell refs' => [5.0, '=SUBTOTAL(6,A4,A2)'],
            'error in a single-cell reference propagates' => [ExcelError::DIV0(), '=PRODUCT(A7)'],
            'error in a range propagates' => [ExcelError::DIV0(), '=PRODUCT(A1:A7)'],
            'text typed as an argument is an error' => [ExcelError::VALUE(), '=PRODUCT("N/A",A2)'],
        ];
        $cases = [];
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayReturnType) {
            foreach ($formulas as $name => [$expectedResult, $formula]) {
                $cases["$name, $arrayReturnType"] = [$expectedResult, $formula, $arrayReturnType];
            }
        }

        return $cases;
    }

    public function testSubtotalProductIgnoresNonNumericCells(): void
    {
        $sheet = $this->getSheet();
        $sheet->getCell('A1')->setValue(2);
        $sheet->getCell('A2')->setValue('text');
        $sheet->getCell('A3')->setValueExplicit('10', DataType::TYPE_STRING);
        $sheet->getCell('A4')->setValue(false);
        $sheet->getCell('A5')->setValue(3);
        $sheet->getCell('B1')->setValue('=SUBTOTAL(6, A1:A5)');
        self::assertSame(6.0, $sheet->getCell('B1')->getCalculatedValue());
    }

    public function testProductNormalizesNegativeZeroAndDeepArrays(): void
    {
        self::assertSame(6.0, Operations::product([[[2, 3]]]));

        $sheet = $this->getSheet();
        $sheet->getCell('A1')->setValue('=PRODUCT(-5, 0)');
        $sheet->getCell('A2')->setValue('=PRODUCT(-5, FALSE)');
        $result1 = $sheet->getCell('A1')->getCalculatedValue();
        $result2 = $sheet->getCell('A2')->getCalculatedValue();
        self::assertSame(0.0, $result1);
        self::assertSame('0', sprintf('%g', $result1));
        self::assertSame(0.0, $result2);
        self::assertSame('0', sprintf('%g', $result2));
    }

    public function testProductOpenOfficeBooleansAndReferences(): void
    {
        $previousCompat = Functions::getCompatibilityMode();

        try {
            Functions::setCompatibilityMode(Functions::COMPATIBILITY_OPENOFFICE);
            $sheet = $this->getSheet();
            $sheet->getCell('D1')->setValue(true);
            $sheet->getCell('D2')->setValue(5);
            $sheet->getCell('D3')->setValue(false);
            $sheet->getCell('E1')->setValue('=PRODUCT(D2:D3)');
            $sheet->getCell('E2')->setValue('=PRODUCT(D1)');
            self::assertSame(0.0, $sheet->getCell('E1')->getCalculatedValue());
            self::assertSame(1.0, $sheet->getCell('E2')->getCalculatedValue());
        } finally {
            Functions::setCompatibilityMode($previousCompat);
        }

        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $previousArrayMode = Calculation::getArrayReturnType();
            Calculation::setArrayReturnType($arrayMode);

            try {
                $spreadsheet = new Spreadsheet();
                $sheet = $spreadsheet->getActiveSheet();
                $sheet->setCellValue('A1', 'Data');
                $sheet->setCellValue('B1', 'Out');
                $sheet->setCellValueExplicit('A2', '10', DataType::TYPE_STRING);
                $sheet->addTable(new Table('A1:B2', 'ProdTable'));
                $spreadsheet->addNamedRange(new NamedRange('ProdTextRef', $sheet, '$A$2'));
                $sheet->setCellValue('B2', '=PRODUCT(ProdTable[@Data],5)');
                $sheet->setCellValue('C2', '=PRODUCT(ProdTextRef,5)');
                $sheet->setCellValue('A5', 7);
                $sheet->getRowDimension(5)->setVisible(false);
                $spreadsheet->addNamedRange(new NamedRange('LocalHiddenProd', $sheet, '$A$5', true));
                $sheet->setCellValue('D2', '=SUBTOTAL(106,LocalHiddenProd)');
                $other = $spreadsheet->createSheet();
                $other->setTitle('OtherProd');
                $other->setCellValue('A2', 'Val');
                $other->setCellValue('A3', 17);
                $other->setCellValue('A4', 19);
                $other->setCellValue('A5', '=1/0');
                $other->setCellValueExplicit('A6', '10', DataType::TYPE_STRING);
                $other->getRowDimension(4)->setVisible(false);
                $other->getRowDimension(5)->setVisible(false);
                $other->addTable(new Table('A2:A4', 'RemoteProdTable'));
                $spreadsheet->addNamedRange(new NamedRange('LocalToMainPointingRemote', $other, '$A$3:$A$4', true, $sheet));
                $spreadsheet->addNamedRange(new NamedRange('LocalTextPointingRemote', $other, '$A$6', true, $sheet));
                $sheet->setCellValue('A3', '=SUBTOTAL(9,A5)');
                $sheet->setCellValue('A4', 1);
                $sheet->setCellValue('E2', '=SUBTOTAL(6,OtherProd!A3)');
                $sheet->setCellValue('F2', '=SUBTOTAL(106,OtherProd!A4)');
                $sheet->setCellValue('G2', '=SUBTOTAL(106,OtherProd!A3:A4)');
                $sheet->setCellValue('H2', '=SUBTOTAL(106,OtherProd!A5)');
                $sheet->setCellValue('I2', '=SUBTOTAL(106,INDEX(OtherProd!A3:A4,0,1))');
                $sheet->getRowDimension(8)->setVisible(false);
                $sheet->setCellValue('J2', '=SUBTOTAL(106,IF(TRUE,Sheet99!A8,0))');
                $sheet->setCellValue('K2', '=SUBTOTAL(106,INDEX(OtherProd!A4:A5,TRUE,1))');
                $sheet->setCellValue('L2', '=SUBTOTAL(106,INDEX(OtherProd!A4:A4,0,1))');
                $sheet->setCellValue('M2', '=SUBTOTAL(106,CHOOSE(1,A5,A3:A4))');
                $sheet->setCellValue('N2', '=SUBTOTAL(106,INDEX(OtherProd!A3:A4,0,A4))');
                $sheet->setCellValue('O2', '=SUBTOTAL(106,LocalToMainPointingRemote)');
                $sheet->setCellValue('P2', '=SUM(LocalTextPointingRemote)');
                $sheet->setCellValue('Q2', '=SUBTOTAL(106,RemoteProdTable)');
                self::assertSame(5.0, $sheet->getCell('B2')->getCalculatedValue(), "structured ref ($arrayMode)");
                self::assertSame(5.0, $sheet->getCell('C2')->getCalculatedValue(), "named range ($arrayMode)");
                self::assertSame(0.0, $sheet->getCell('D2')->getCalculatedValue(), "local hidden named range ($arrayMode)");
                self::assertSame(17.0, $sheet->getCell('E2')->getCalculatedValue(), "cross-sheet SUBTOTAL ignores local subtotal ($arrayMode)");
                self::assertSame(0.0, $sheet->getCell('F2')->getCalculatedValue(), "cross-sheet SUBTOTAL respects remote hidden row ($arrayMode)");
                self::assertSame(17.0, $sheet->getCell('G2')->getCalculatedValue(), "cross-sheet SUBTOTAL range respects remote hidden row ($arrayMode)");
                self::assertSame(0.0, $sheet->getCell('H2')->getCalculatedValue(), "cross-sheet SUBTOTAL ignores hidden error cell ($arrayMode)");
                self::assertSame(17.0, $sheet->getCell('I2')->getCalculatedValue(), "cross-sheet SUBTOTAL over INDEX slice respects remote hidden row ($arrayMode)");
                self::assertSame('#REF!', $sheet->getCell('J2')->getCalculatedValue(), "SUBTOTAL over IF missing sheet propagates #REF! ($arrayMode)");
                self::assertSame('#VALUE!', $sheet->getCell('K2')->getCalculatedValue(), "SUBTOTAL over INDEX with bool row propagates #VALUE! ($arrayMode)");
                self::assertSame(0.0, $sheet->getCell('L2')->getCalculatedValue(), "SUBTOTAL over single-cell INDEX slice respects remote hidden row ($arrayMode)");
                self::assertSame(0.0, $sheet->getCell('M2')->getCalculatedValue(), "SUBTOTAL over CHOOSE single-cell respects local hidden row ($arrayMode)");
                self::assertSame(17.0, $sheet->getCell('N2')->getCalculatedValue(), "SUBTOTAL over INDEX slice with cell col index ($arrayMode)");
                self::assertSame(17.0, $sheet->getCell('O2')->getCalculatedValue(), "SUBTOTAL over local-scoped remote named range ($arrayMode)");
                self::assertSame(0, $sheet->getCell('P2')->getCalculatedValue(), "SUM over local-scoped remote text named range ($arrayMode)");
                self::assertSame(17.0, $sheet->getCell('Q2')->getCalculatedValue(), "SUBTOTAL over bare remote table name ($arrayMode)");
                $spreadsheet->disconnectWorksheets();
            } finally {
                Calculation::setArrayReturnType($previousArrayMode);
            }
        }
    }

    public function testSubtotalRelativeNamedRanges2dChooseAndDegenerateRanges(): void
    {
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $previousArrayMode = Calculation::getArrayReturnType();
            Calculation::setArrayReturnType($arrayMode);

            try {
                $spreadsheet = new Spreadsheet();
                $sheet = $spreadsheet->getActiveSheet();
                $other = $spreadsheet->createSheet();
                $other->setTitle('OtherRel');

                $sheet->setCellValue('A1', 100);
                $sheet->setCellValue('A2', 200);
                $sheet->setCellValue('A3', 3);
                $sheet->setCellValue('A4', 4);
                $sheet->getRowDimension(4)->setVisible(false);
                $sheet->setCellValue('D1', true);
                $spreadsheet->addNamedRange(new NamedRange('RelLocalVals', $sheet, '$A1:$A2'));

                $other->setCellValue('A3', 3);
                $other->setCellValue('B3', 30);
                $other->setCellValue('A4', 4);
                $other->setCellValue('B4', 40);
                $other->setCellValue('D4', 99);
                $other->getRowDimension(4)->setVisible(false);
                $spreadsheet->addNamedRange(new NamedRange('RelRemoteCell', $other, 'A1'));

                $sheet->setCellValue('B3', '=SUBTOTAL(109,RelLocalVals)');
                $sheet->setCellValue('C3', '=SUBTOTAL(106,RelLocalVals)');
                $sheet->setCellValue('D4', '=SUBTOTAL(106,RelRemoteCell)');
                $sheet->setCellValue('E1', '=SUBTOTAL(109,CHOOSE(1,OtherRel!A3:B4,0))');
                $sheet->setCellValue('E2', '=SUBTOTAL(106,CHOOSE(1,OtherRel!A3:B4,0))');
                $sheet->setCellValue('E3', '=SUBTOTAL(109,IF(D1,OtherRel!A4:A4,0))');
                $sheet->setCellValue('E4', '=SUBTOTAL(106,IF(D1,OtherRel!A4:A4,0))');
                $sheet->setCellValue('E5', '=SUBTOTAL(109,OFFSET(OtherRel!A3,0,0,2,1))');
                $sheet->setCellValue('E6', '=SUBTOTAL(106,INDIRECT("OtherRel!A3:A4"))');

                $sheet->getRowDimension(1)->setVisible(false);
                $sheet->setCellValue('F1', 1);
                $sheet->setCellValue('F5', 99);
                $spreadsheet->addNamedRange(new NamedRange('RelLocalSingle', $sheet, '$F1'));
                $sheet->setCellValue('G5', '=SUBTOTAL(109,RelLocalSingle,F1:F1)');

                self::assertSame(3, $sheet->getCell('B3')->getCalculatedValue(), "SUBTOTAL 109 relative NamedRange ($arrayMode)");
                self::assertSame(3.0, $sheet->getCell('C3')->getCalculatedValue(), "SUBTOTAL 106 relative NamedRange ($arrayMode)");
                self::assertSame(0.0, $sheet->getCell('D4')->getCalculatedValue(), "SUBTOTAL 106 relative remote single-cell NamedRange ($arrayMode)");
                self::assertSame(33, $sheet->getCell('E1')->getCalculatedValue(), "SUBTOTAL 109 2D CHOOSE cross-sheet ($arrayMode)");
                self::assertSame(90.0, $sheet->getCell('E2')->getCalculatedValue(), "SUBTOTAL 106 2D CHOOSE cross-sheet ($arrayMode)");
                self::assertSame(0, $sheet->getCell('E3')->getCalculatedValue(), "SUBTOTAL 109 degenerate 1x1 remote IF ($arrayMode)");
                self::assertSame(0.0, $sheet->getCell('E4')->getCalculatedValue(), "SUBTOTAL 106 degenerate 1x1 remote IF ($arrayMode)");
                self::assertSame(3, $sheet->getCell('E5')->getCalculatedValue(), "SUBTOTAL 109 cross-sheet OFFSET ($arrayMode)");
                self::assertSame(3.0, $sheet->getCell('E6')->getCalculatedValue(), "SUBTOTAL 106 cross-sheet INDIRECT ($arrayMode)");
                self::assertSame(99, $sheet->getCell('G5')->getCalculatedValue(), "SUBTOTAL 109 multi-arg relative NamedRange preserves caller coordinate ($arrayMode)");

                $spreadsheet->disconnectWorksheets();
            } finally {
                Calculation::setArrayReturnType($previousArrayMode);
            }
        }
    }
}
