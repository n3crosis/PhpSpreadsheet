<?php

declare(strict_types=1);

namespace PhpOffice\PhpSpreadsheetTests\Calculation\Functions\Logical;

use PhpOffice\PhpSpreadsheet\Calculation\Calculation;
use PHPUnit\Framework\Attributes\DataProvider;

class IfsTest extends AllSetupTeardown
{
    #[DataProvider('providerIFS')]
    public function testIFS(mixed $expectedResult, mixed ...$args): void
    {
        $this->runTestCase('IFS', $expectedResult, ...$args);
    }

    public static function providerIFS(): array
    {
        return require 'tests/data/Calculation/Logical/IFS.php';
    }

    #[DataProvider('providerIfsArray')]
    public function testIfsArray(array $expectedResult, string $bool1, string $argument1, string $bool2, string $argument2): void
    {
        $calculation = Calculation::getInstance();

        $formula = "=IFS($bool1, {" . "$argument1}, $bool2, {" . "$argument2})";
        $result = $calculation->calculateFormula($formula);
        self::assertSame($expectedResult, $result);
    }

    public static function providerIfsArray(): array
    {
        return [
            'array return first item' => [
                [[1, 2, 3]],
                'true',
                '1, 2, 3',
                'true',
                '4, 5, 6',
            ],
            'array return second item' => [
                [[4, 5, 6]],
                'false',
                '1, 2, 3',
                'true',
                '4, 5, 6',
            ],
        ];
    }

    public function testIfsArrayConditionsWithBlankReturnRangeAndDownstreamKeyAlignment(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $sheet = $this->getSheet();
        $sheet->setCellValue('A1', 1);
        $sheet->setCellValue('A2', 0);
        // B1:B2 intentionally left blank
        $sheet->setCellValue('C1', 2);
        $sheet->setCellValue('C2', 3);
        $sheet->setCellValue('D1', '=AVERAGE(IFS(A1:A2,B1:B2,TRUE,2))');
        $sheet->setCellValue('D2', '=SUM(POWER(IFS(C1:C2>0,C1:C2,TRUE,0),C1:C2))');
        $sheet->setCellValue('D3', '=SUM(IFS(A1:A2,C1:C2,C1:C2>2,10,TRUE,0))');
        $sheet->setCellValue('D4', '=SUM(POWER(IFS(C1:C2>0,2,TRUE,3),{2;3}))');
        $sheet->setCellValue('D5', '=SUM(POWER(IFS(C1:C2>0,2,TRUE,3),{1,2;2,3}))');
        $sheet->setCellValue('D6', '=SUM(POWER({1,2;2,3},IFS(C1:C2>0,2,TRUE,3)))');

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calculation->setInstanceArrayReturnType($arrayMode);
            foreach ([true, false] as $prune) {
                $calculation->setBranchPruningEnabled($prune);
                $calculation->clearCalculationCache();
                $context = "$arrayMode / prune=" . ($prune ? 'true' : 'false');

                self::assertEquals(1, $sheet->getCell('D1')->getCalculatedValue(), "IFS blank return range ($context)");
                self::assertEquals(31, $sheet->getCell('D2')->getCalculatedValue(), "IFS preserves keys ($context)");
                self::assertEquals(12, $sheet->getCell('D3')->getCalculatedValue(), "IFS 3 array arguments ($context)");
                self::assertEquals(12, $sheet->getCell('D4')->getCalculatedValue(), "IFS range cond + literal array downstream ($context)");
                self::assertEquals(18, $sheet->getCell('D5')->getCalculatedValue(), "IFS vector + 2D matrix downstream ($context)");
                self::assertEquals(18, $sheet->getCell('D6')->getCalculatedValue(), "2D matrix + IFS vector downstream ($context)");
            }
        }
    }
}
