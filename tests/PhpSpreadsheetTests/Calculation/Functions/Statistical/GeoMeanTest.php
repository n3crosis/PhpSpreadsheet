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
