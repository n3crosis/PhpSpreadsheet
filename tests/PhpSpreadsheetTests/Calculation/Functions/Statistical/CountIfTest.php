<?php

declare(strict_types=1);

namespace PhpOffice\PhpSpreadsheetTests\Calculation\Functions\Statistical;

use PhpOffice\PhpSpreadsheet\Calculation\Exception as CalcException;
use PhpOffice\PhpSpreadsheet\Cell\DataType;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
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

    public function testConcatenatedFloatCriteriaPrecisionAndPlaceholderLiteral(): void
    {
        $sheet = $this->getSheet();
        $sheet->setCellValue('A1', 0.123456789012345);
        $sheet->setCellValue('B1', 10);
        $sheet->setCellValue('C1', '=2/3');
        $sheet->setCellValue('C2', '=2/3');
        $sheet->setCellValue('C3', '=2/3');
        $sheet->setCellValue('E1', '[NE:CONDITION]');
        $sheet->setCellValue('E2', '[N:CONDITION]>0');
        $sheet->setCellValue('E3', '[N:CONDITION]>0,x');
        $sheet->setCellValue('E4', 5);
        $sheet->setCellValue('F1', 'VALUE');
        $sheet->setCellValue('G1', 'AMT');
        $sheet->setCellValue('F2', '[NE:VALUE]');
        $sheet->setCellValue('G2', 42);
        $sheet->setCellValue('F3', '[N:VALUE]>0');
        $sheet->setCellValue('G3', 7);
        $sheet->setCellValue('F4', 'VALUE');
        $sheet->setCellValue('F5', '[NE:VALUE]');
        $sheet->setCellValue('F6', 'VALUE');
        $sheet->setCellValue('F7', '[N:VALUE]>0');
        $sheet->setCellValue('H1', 'Cost "USD"');
        $sheet->setCellValue('I1', 'AMT');
        $sheet->setCellValue('H2', 1);
        $sheet->setCellValue('I2', 42);
        $sheet->setCellValue('H4', 'Cost "USD"');
        $sheet->setCellValue('H5', 1);
        $sheet->setCellValue('J1', '=2^1023*(2-2^-52)');

        $sheet->setCellValue('D1', '=COUNTIF(A1:A1,"="&A1)');
        $sheet->setCellValue('D2', '=COUNTIF(A1:A1,"<>"&A1)');
        $sheet->setCellValue('D3', '=COUNTIF(A1:A1,"<="&A1)');
        $sheet->setCellValue('D4', '=SUMIF(A1:A1,"="&A1,B1:B1)');
        $sheet->setCellValue('D5', '=AVERAGEIF(A1:A1,"="&A1,B1:B1)');
        $sheet->setCellValue('D6', '=COUNTIF(C1:C3,">="&AVERAGE(C1:C3))');
        $sheet->setCellValue('D7', '=COUNTIF(C1:C3,CONCATENATE(">=",C1))');
        $sheet->setCellValue('D8', '=COUNTIF(C1:C3,CONCAT(">=",C1))');
        $sheet->setCellValue('D9', '=VALUE(""&C1)=C1');
        $sheet->setCellValue('D10', '=COUNTIF(E1:E1,"[NE:CONDITION]")');
        $sheet->setCellValue('D11', '=DSUM(F1:G3,"AMT",F4:F5)');
        $sheet->setCellValue('D12', '=COUNTIF(E2:E2,"[N:CONDITION]>0")');
        $sheet->setCellValue('D13', '=COUNTIF(E3:E3,"[N:CONDITION]>0,x")');
        $sheet->setCellValue('D14', '=COUNTIF(E4:E4,"[T:CONDITION]>A")');
        $sheet->setCellValue('D15', '=DSUM(F1:G3,"AMT",F6:F7)');
        $sheet->setCellValue('D16', '=DSUM(H1:I2,"AMT",H4:H5)');
        $sheet->setCellValue('D17', '=VALUE(""&J1)=J1');
        $sheet->setCellValue('D18', '=COUNTIF(J1:J1,"="&J1)');
        $sheet->setCellValue('D19', '=COUNTIF(C1:C3,TEXTJOIN("",TRUE,"=",C1))');

        self::assertSame(1, $sheet->getCell('D1')->getCalculatedValue());
        self::assertSame(0, $sheet->getCell('D2')->getCalculatedValue());
        self::assertSame(1, $sheet->getCell('D3')->getCalculatedValue());
        self::assertSame(10.0, $sheet->getCell('D4')->getCalculatedValue());
        self::assertEqualsWithDelta(10.0, $sheet->getCell('D5')->getCalculatedValue(), 1E-12);
        self::assertSame(3, $sheet->getCell('D6')->getCalculatedValue());
        self::assertSame(3, $sheet->getCell('D7')->getCalculatedValue());
        self::assertSame(3, $sheet->getCell('D8')->getCalculatedValue());
        self::assertTrue($sheet->getCell('D9')->getCalculatedValue());
        self::assertSame(1, $sheet->getCell('D10')->getCalculatedValue());
        self::assertEqualsWithDelta(42.0, $sheet->getCell('D11')->getCalculatedValue(), 1E-12);
        self::assertSame(1, $sheet->getCell('D12')->getCalculatedValue());
        self::assertSame(1, $sheet->getCell('D13')->getCalculatedValue());
        self::assertSame(0, $sheet->getCell('D14')->getCalculatedValue());
        self::assertEqualsWithDelta(7.0, $sheet->getCell('D15')->getCalculatedValue(), 1E-12);
        self::assertEqualsWithDelta(42.0, $sheet->getCell('D16')->getCalculatedValue(), 1E-12);
        self::assertTrue($sheet->getCell('D17')->getCalculatedValue());
        self::assertSame(1, $sheet->getCell('D18')->getCalculatedValue());
        self::assertSame(3, $sheet->getCell('D19')->getCalculatedValue());
    }

    public function testFloatTextFunctionsAgreeWithConcatUnderPrecision14And17(): void
    {
        $previousPrecision = ini_get('precision');

        try {
            foreach (['14', '17'] as $precision) {
                ini_set('precision', $precision);
                $spreadsheet = new Spreadsheet();
                $sheet = $spreadsheet->getActiveSheet();
                $sheet->setCellValue('A1', '=1/3');
                $sheet->setCellValue('A2', '=1.333+1.225-1.333-1.225');
                $sheet->setCellValue('B1', '=LEN(A1)');
                $sheet->setCellValue('B2', '=LEN(""&A1)');
                $sheet->setCellValue('B3', '=EXACT(A1,""&A1)');
                $sheet->setCellValue('B4', '=COUNTIF(A1:A1,LEFT(A1,99))');
                $sheet->setCellValue('B5', '=COUNTIF(A1:A1,VALUETOTEXT(A1))');
                $sheet->setCellValue('B6', '=COUNTIF(A1:A1,ARRAYTOTEXT(A1:A1))');
                $sheet->setCellValue('B7', '=COUNTIF(A1:A1,TEXTSPLIT(A1,";"))');
                $sheet->setCellValue('B8', '=EXACT(VALUETOTEXT(A1),TEXT(A1,"General"))');
                $sheet->setCellValue('B9', '=EXACT(ARRAYTOTEXT(A1:A1),""&A1)');
                $sheet->setCellValue('B10', '=TEXTAFTER("p"&A1&"q",A1)');
                $sheet->setCellValue('B11', '=INDEX(TEXTSPLIT(A1,"."),1,2)');
                $sheet->setCellValue('B12', '=INDEX(TEXTSPLIT("a0.333333333333333b",A1),1,2)');
                $sheet->setCellValue('B13', '=A2=0');
                $sheet->setCellValue('B14', '=COUNTIF(A2:A2,0)');
                $sheet->setCellValue('B15', '=1E-14=0');
                $sheet->setCellValue('B16', '=1/(2^50+1-2^50)');
                $sheet->setCellValue('B17', '=1/(2.0^50+1-2.0^50)');
                $sheet->setCellValue('B18', '=1/(1E14+0.125-1E14)');
                $sheet->setCellValue('B19', '=TEXTAFTER("x"&(1/3)&"y",1/3)');
                $sheet->setCellValue('B20', '=TEXTBEFORE("x"&(2/3)&"y",2/3)');
                $sheet->setCellValue('B21', '=TEXTAFTER("x"&(2/3)&"y",2/3)');
                $sheet->setCellValue('B22', '=TEXTBEFORE((1/3)&"y",1/3)');
                $sheet->setCellValue('B23', '=TEXTAFTER((1/3)&"y",1/3)');
                $sheet->setCellValue('B24', '=0.1+0.1+0.1+0.1+0.1+0.1+0.1+0.1+0.1+0.1-TRUE');
                $sheet->setCellValue('B25', '=COUNTIF(A1:A1,TEXTAFTER("a","b",1,0,0,A1))');
                $sheet->setCellValue('B26', '=COUNTIF(A1:A1,TEXTBEFORE("a","b",1,0,0,A1))');
                $sheet->setCellValue('B27', '=TEXTAFTER("a","b",1,0,0,A1)=A1');
                $sheet->setCellValue('B28', '=TEXTBEFORE("a","b",1,0,0,A1)=A1');
                $sheet->setCellValue('B29', '=2^52+1-2^52');
                $sheet->setCellValue('B30', '=2.0^52+1-2.0^52');
                $sheet->setCellValue('B31', '=1+3*2^-52-1');
                $sheet->setCellValue('B32', '=1+4*2^-52-1');
                $sheet->setCellValue('B33', '=2^50+1-2^50');
                $sheet->setCellValue('B34', '=1/(2^52+1-2^52)');
                $sheet->setCellValue('B35', '=1/(2.0^52+1-2.0^52)');
                $sheet->setCellValue('B36', '="ok"<>"#N/A"');
                $sheet->setCellValue('B37', '="#N/A"="#N/A"');
                $sheet->setCellValue('B38', '=IF(TRUE,"#n/a","x")="#n/a"');
                $sheet->setCellValue('B39', '=IF(TRUE,#n/a,"x")="#n/a"');
                $sheet->setCellValue('B40', '="x"&#n/a');
                $sheet->setCellValue('B41', '="x"&"#n/a"');
                $sheet->setCellValue('B42', '=EXACT(10^15&"",1E15&"")');
                $sheet->setCellValue('B43', '=LEN(10^15)=LEN(1E15)');
                $sheet->setCellValue('B44', '=EXACT(2^52&"",2.0^52&"")');
                $sheet->setCellValue('B45', '=EXACT(CONCAT(10^15),CONCAT(1E15))');
                $sheet->setCellValue('B46', '=EXACT(VALUETOTEXT(10^15),VALUETOTEXT(1E15))');
                $sheet->setCellValueExplicit('C1', '#N/A', DataType::TYPE_STRING);
                $sheet->setCellValueExplicit('C2', '#N/A', DataType::TYPE_STRING);
                $sheet->setCellValue('C3', '="#N/A"');
                $sheet->setCellValue('B47', '=C1=C2');
                $sheet->setCellValue('B48', '=IF(TRUE,"#N/A",0)="#N/A"');
                $sheet->setCellValue('B49', '=C1="#N/A"');
                $sheet->setCellValue('B50', '="x"&C1');
                $sheet->setCellValue('B51', '="x"&IF(TRUE,"#N/A","y")');
                $sheet->setCellValue('B52', '=C3="#N/A"');

                self::assertSame(17, $sheet->getCell('B1')->getCalculatedValue());
                self::assertSame(17, $sheet->getCell('B2')->getCalculatedValue());
                self::assertTrue($sheet->getCell('B3')->getCalculatedValue());
                self::assertSame(1, $sheet->getCell('B4')->getCalculatedValue());
                self::assertSame(1, $sheet->getCell('B5')->getCalculatedValue());
                self::assertSame(1, $sheet->getCell('B6')->getCalculatedValue());
                self::assertSame(1, $sheet->getCell('B7')->getCalculatedValue());
                self::assertTrue($sheet->getCell('B8')->getCalculatedValue());
                self::assertTrue($sheet->getCell('B9')->getCalculatedValue());
                self::assertSame('q', $sheet->getCell('B10')->getCalculatedValue());
                self::assertSame('333333333333333', $sheet->getCell('B11')->getCalculatedValue());
                self::assertSame('b', $sheet->getCell('B12')->getCalculatedValue());
                self::assertSame(0.0, $sheet->getCell('A2')->getCalculatedValue());
                self::assertTrue($sheet->getCell('B13')->getCalculatedValue());
                self::assertSame(1, $sheet->getCell('B14')->getCalculatedValue());
                self::assertFalse($sheet->getCell('B15')->getCalculatedValue());
                self::assertEquals(1.0, $sheet->getCell('B16')->getCalculatedValue());
                self::assertEquals(1.0, $sheet->getCell('B17')->getCalculatedValue());
                self::assertEquals(8.0, $sheet->getCell('B18')->getCalculatedValue());
                self::assertSame('y', $sheet->getCell('B19')->getCalculatedValue());
                self::assertSame('x', $sheet->getCell('B20')->getCalculatedValue());
                self::assertSame('y', $sheet->getCell('B21')->getCalculatedValue());
                self::assertSame('', $sheet->getCell('B22')->getCalculatedValue());
                self::assertSame('y', $sheet->getCell('B23')->getCalculatedValue());
                self::assertSame(0.0, $sheet->getCell('B24')->getCalculatedValue());
                self::assertSame(1, $sheet->getCell('B25')->getCalculatedValue());
                self::assertSame(1, $sheet->getCell('B26')->getCalculatedValue());
                self::assertTrue($sheet->getCell('B27')->getCalculatedValue());
                self::assertTrue($sheet->getCell('B28')->getCalculatedValue());
                self::assertSame(0.0, $sheet->getCell('B29')->getCalculatedValue());
                self::assertSame(0.0, $sheet->getCell('B30')->getCalculatedValue());
                self::assertSame(0.0, $sheet->getCell('B31')->getCalculatedValue());
                self::assertGreaterThan(0.0, $sheet->getCell('B32')->getCalculatedValue());
                self::assertEquals(1.0, $sheet->getCell('B33')->getCalculatedValue());
                self::assertEquals(1.0, $sheet->getCell('B34')->getCalculatedValue());
                self::assertEquals(1.0, $sheet->getCell('B35')->getCalculatedValue());
                self::assertTrue($sheet->getCell('B36')->getCalculatedValue());
                self::assertTrue($sheet->getCell('B37')->getCalculatedValue());
                self::assertTrue($sheet->getCell('B38')->getCalculatedValue());
                self::assertSame('#N/A', $sheet->getCell('B39')->getCalculatedValue());
                self::assertSame('#N/A', $sheet->getCell('B40')->getCalculatedValue());
                self::assertSame('x#n/a', $sheet->getCell('B41')->getCalculatedValue());
                self::assertTrue($sheet->getCell('B42')->getCalculatedValue());
                self::assertTrue($sheet->getCell('B43')->getCalculatedValue());
                self::assertTrue($sheet->getCell('B44')->getCalculatedValue());
                self::assertTrue($sheet->getCell('B45')->getCalculatedValue());
                self::assertTrue($sheet->getCell('B46')->getCalculatedValue());
                self::assertTrue($sheet->getCell('B47')->getCalculatedValue());
                self::assertTrue($sheet->getCell('B48')->getCalculatedValue());
                self::assertTrue($sheet->getCell('B49')->getCalculatedValue());
                self::assertSame('x#N/A', $sheet->getCell('B50')->getCalculatedValue());
                self::assertSame('x#N/A', $sheet->getCell('B51')->getCalculatedValue());
                self::assertTrue($sheet->getCell('B52')->getCalculatedValue());
                $spreadsheet->disconnectWorksheets();
            }
        } finally {
            if (is_string($previousPrecision)) {
                ini_set('precision', $previousPrecision);
            }
        }
    }
}
