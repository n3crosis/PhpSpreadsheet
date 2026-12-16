<?php

declare(strict_types=1);

namespace PhpOffice\PhpSpreadsheetTests\Calculation\Functions\Statistical;

use PhpOffice\PhpSpreadsheet\Calculation\Exception as CalcException;
use PhpOffice\PhpSpreadsheet\Cell\DataType;
use PHPUnit\Framework\Attributes\DataProvider;

class CountIfTest extends AllSetupTeardown
{
    #[DataProvider('providerCOUNTIF')]
    public function testCOUNTIF(mixed $expectedResult, mixed ...$args): void
    {
        $this->runTestCaseNoBracket('COUNTIF', $expectedResult, ...$args);
    }

    public function testMultipleRows(): void
    {
        $sheet = $this->getSheet();
        $sheet->fromArray([
            ['apples', 'oranges', 'peaches', 'apples'],
            ['bananas', 'mangoes', 'grapes', 'cherries'],
        ]);
        $sheet->getCell('Z99')->setValue('=COUNTIF(A1:D2,"*p*e*")');
        self::assertSame(4, $sheet->getCell('Z99')->getCalculatedValue());
    }

    public function testLiteralLogicalCriterion(): void
    {
        $sheet = $this->getSheet();
        $sheet->fromArray([[true], [false], [true], [1]], null, 'A1', true);
        $sheet->getCell('Z98')->setValue('=COUNTIF(A1:A4,TRUE)');
        $sheet->getCell('Z99')->setValue('=COUNTIF(A1:A4,FALSE)');
        self::assertSame(2, $sheet->getCell('Z98')->getCalculatedValue());
        self::assertSame(1, $sheet->getCell('Z99')->getCalculatedValue());
    }

    public static function providerCOUNTIF(): array
    {
        return require 'tests/data/Calculation/Statistical/COUNTIF.php';
    }

    public function testOutliers(): void
    {
        $sheet = $this->getSheet();
        $sheet->getCell('A1')->setValue('=COUNTIF(5,"<32")');

        try {
            $sheet->getCell('A1')->getCalculatedValue();
            self::fail('Should receive exception for non-array arg');
        } catch (CalcException $e) {
            self::assertStringContainsString('Must specify range of cells', $e->getMessage());
        }

        $sheet->getCell('A4')->setValue('=COUNTIF(#REF!,1)');
        self::assertSame('#REF!', $sheet->getCell('A4')->getCalculatedValue());
    }

    public function testNumericStringEqualityCriteria(): void
    {
        $sheet = $this->getSheet();
        $sheet->setCellValueExplicit('A1', '123', DataType::TYPE_STRING);
        $sheet->setCellValue('A2', 123);
        $sheet->setCellValueExplicit('A3', '0123', DataType::TYPE_STRING);
        $sheet->setCellValue('A4', 'abc');
        $sheet->fromArray([[1], [2], [4], [8]], null, 'B1', true);

        $sheet->setCellValue('D1', '=COUNTIF(A1:A3,123)');
        $sheet->setCellValue('D2', '=COUNTIF(A1:A3,"000123")');
        $sheet->setCellValue('D3', '=COUNTIF(A1:A3,"<>123")');
        $sheet->setCellValue('D4', '=COUNTIF(A1:A4,"<>123")');
        $sheet->setCellValue('D5', '=COUNTIF(A1:A3,">0")');
        $sheet->setCellValue('D6', '=SUMIF(A1:A3,123,B1:B3)');
        $sheet->setCellValue('D7', '=SUMIFS(B1:B3,A1:A3,123)');
        $sheet->setCellValue('D8', '=AVERAGEIF(A1:A3,123,B1:B3)');
        $sheet->setCellValueExplicit('A5', '0.123456789012345', DataType::TYPE_STRING);
        $sheet->setCellValue('A6', 0.123456789012345);
        $sheet->setCellValue('A7', '=1/3');
        $sheet->setCellValue('B6', 10);
        $sheet->setCellValue('B7', 20);
        $sheet->setCellValue('D9', '=COUNTIF(A5:A5,"0.123456789012345")');
        $sheet->setCellValue('D10', '=COUNTIF(A5:A5,"<>0.123456789012345")');
        $sheet->setCellValue('D11', '=COUNTIF(A5:A6,"0.123456789012345")');
        $sheet->setCellValue('D12', '=COUNTIF(A5:A6,0.123456789012345)');
        $sheet->setCellValue('D13', '=AVERAGEIF(A6:A6,0.123456789012345)');
        $sheet->setCellValue('D14', '=AVERAGEIF(A7:A7,1/3)');
        $sheet->setCellValue('D15', '=AVERAGEIFS(B6:B7,A6:A7,1/3)');
        $sheet->setCellValue('D16', '=COUNTIF(A7:A7,"=33.33333333333333%")');

        self::assertSame(3, $sheet->getCell('D1')->getCalculatedValue());
        self::assertSame(3, $sheet->getCell('D2')->getCalculatedValue());
        self::assertSame(0, $sheet->getCell('D3')->getCalculatedValue());
        self::assertSame(1, $sheet->getCell('D4')->getCalculatedValue());
        self::assertSame(1, $sheet->getCell('D5')->getCalculatedValue());
        self::assertSame(7.0, $sheet->getCell('D6')->getCalculatedValue());
        self::assertSame(7.0, $sheet->getCell('D7')->getCalculatedValue());
        self::assertEqualsWithDelta(7 / 3, $sheet->getCell('D8')->getCalculatedValue(), 1E-12);
        self::assertSame(1, $sheet->getCell('D9')->getCalculatedValue());
        self::assertSame(0, $sheet->getCell('D10')->getCalculatedValue());
        self::assertSame(2, $sheet->getCell('D11')->getCalculatedValue());
        self::assertSame(2, $sheet->getCell('D12')->getCalculatedValue());
        self::assertEqualsWithDelta(0.123456789012345, $sheet->getCell('D13')->getCalculatedValue(), 1E-15);
        self::assertEqualsWithDelta(1 / 3, $sheet->getCell('D14')->getCalculatedValue(), 1E-15);
        self::assertEqualsWithDelta(20.0, $sheet->getCell('D15')->getCalculatedValue(), 1E-12);
        self::assertSame(1, $sheet->getCell('D16')->getCalculatedValue());
    }
}
