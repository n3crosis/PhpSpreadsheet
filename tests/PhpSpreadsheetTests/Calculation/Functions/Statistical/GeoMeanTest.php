<?php

declare(strict_types=1);

namespace PhpOffice\PhpSpreadsheetTests\Calculation\Functions\Statistical;

use PhpOffice\PhpSpreadsheet\Calculation\Calculation;
use PhpOffice\PhpSpreadsheet\Calculation\Functions;
use PhpOffice\PhpSpreadsheet\Cell\DataType;

class GeoMeanTest extends AllSetupTeardown
{
    #[\PHPUnit\Framework\Attributes\DataProvider('providerGEOMEAN')]
    public function testGEOMEAN(mixed $expectedResult, mixed ...$args): void
    {
        $this->runTestCases('GEOMEAN', $expectedResult, ...$args);
    }

    public static function providerGEOMEAN(): array
    {
        return require 'tests/data/Calculation/Statistical/GEOMEAN.php';
    }

    public function testGeoMeanLiteralsAndCellReferences(): void
    {
        $sheet = $this->getSheet();
        $sheet->setCellValue('A1', 4);
        $sheet->setCellValueExplicit('A2', '2', DataType::TYPE_STRING);
        $sheet->setCellValue('A3', 9);
        $sheet->setCellValue('B1', 4);
        $sheet->setCellValue('B2', true);
        $sheet->setCellValue('B3', 9);

        $cases = [
            ['=GEOMEAN(4,"9")', 6.0],
            ['=GEOMEAN(4,"4")', 4.0],
            ['=GEOMEAN(4,"2",9)', 72 ** (1 / 3)],
            ['=GEOMEAN(4,"0")', '#NUM!'],
            ['=GEOMEAN(4,FALSE)', '#NUM!'],
            ['=GEOMEAN(4,"abc")', '#VALUE!'],
            ['=GEOMEAN(A1:A3)', 6.0],
            ['=GEOMEAN(B1:B3)', 6.0],
            ['=GEOMEAN(1E-200,1E-200)', 1.0e-200],
            ['=GEOMEAN(1E-200,1E-200,1E200,1E200)', 1.0],
            ['=GEOMEAN(1E-200,1E200,1E-200,1E200)', 1.0],
        ];

        $calc = Calculation::getInstance($this->getSpreadsheet());
        foreach ($cases as [$formula, $expected]) {
            $sheet->setCellValue('E1', $formula);
            $calc->clearCalculationCache();
            $actual = $sheet->getCell('E1')->getCalculatedValue();
            if (is_float($expected)) {
                $delta = abs($expected) * 1E-12;
                self::assertEqualsWithDelta($expected, $actual, $delta, $formula);
            } else {
                self::assertSame($expected, $actual, $formula);
            }
        }

        $sheet->setCellValue('F1', '=GEOMEAN(5)');
        $sheet->setCellValue('F2', '=INT(GEOMEAN(5))');
        $sheet->setCellValue('F3', '=INT(GEOMEAN(2,50))');
        $sheet->setCellValue('F4', '=INT(GEOMEAN(1,25))');
        self::assertSame(5.0, $sheet->getCell('F1')->getCalculatedValue());
        self::assertSame(5, $sheet->getCell('F2')->getCalculatedValue());
        self::assertSame(10, $sheet->getCell('F3')->getCalculatedValue());
        self::assertSame(5, $sheet->getCell('F4')->getCalculatedValue());

        // Subnormal product underflow must fall back to log-space
        $sheet->setCellValue('F5', '=GEOMEAN(2E-162,2E-162)');
        $sheet->setCellValue('F6', '=GEOMEAN(1.6E-162,1.6E-162)');
        $sheet->setCellValue('F7', '=GEOMEAN(2E-162,2E-162,5E161,5E161)');
        $sheet->setCellValue('F8', '=GEOMEAN(1.6E-162,1.6E-162,1E300)');
        self::assertEqualsWithDelta(2E-162, $sheet->getCell('F5')->getCalculatedValue(), 1E-174);
        self::assertEqualsWithDelta(1.6E-162, $sheet->getCell('F6')->getCalculatedValue(), 1E-174);
        self::assertEqualsWithDelta(1.0, $sheet->getCell('F7')->getCalculatedValue(), 1E-12);
        self::assertEqualsWithDelta(1.367980757341357E-8, $sheet->getCell('F8')->getCalculatedValue(), 1E-20);

        // 100 identical near-PHP_FLOAT_MAX values must not overflow log-space exp()
        for ($row = 1; $row <= 100; ++$row) {
            $sheet->setCellValue("H{$row}", 1.79769313486231e308);
        }
        $sheet->setCellValue('F9', '=GEOMEAN(H1:H100)');
        self::assertEqualsWithDelta(1.79769313486231e308, $sheet->getCell('F9')->getCalculatedValue(), 1E296);

        $previousCompat = Functions::getCompatibilityMode();

        try {
            Functions::setCompatibilityMode(Functions::COMPATIBILITY_OPENOFFICE);
            $sheet->setCellValue('E2', '=GEOMEAN(B1:B3)');
            $calc->clearCalculationCache();
            self::assertEqualsWithDelta(36 ** (1 / 3), $sheet->getCell('E2')->getCalculatedValue(), 1E-12);
        } finally {
            Functions::setCompatibilityMode($previousCompat);
        }
    }
}
