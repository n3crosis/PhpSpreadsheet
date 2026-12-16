<?php

declare(strict_types=1);

namespace PhpOffice\PhpSpreadsheetTests\Calculation\Functions\Logical;

use PhpOffice\PhpSpreadsheet\Calculation\Calculation;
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

    public function testMultiArrayIfBroadcasting(): void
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
            [1, 11, 21],
            [0, 12, 22],
            [null, 13, 23],
        ], null, 'A1', true);
        // E1:E2 intentionally left blank

        $cases = [
            'three array args' => [[[11], [22]], '=IF(A1:A2>0,B1:B2,C1:C2)'],
            'array cond + array true + scalar false' => [[[11], [9]], '=IF(A1:A2>0,B1:B2,9)'],
            'array cond + scalar true + array false' => [[[9], [22]], '=IF(A1:A2>0,9,C1:C2)'],
            'array cond + array true + omitted false' => [[[11], [false]], '=IF(A1:A2>0,B1:B2)'],
            'array cond + array true + empty false' => [[[11], [0]], '=IF(A1:A2>0,B1:B2,)'],
            'array cond + blank return range' => [[[0], [22]], '=IF(A1:A2>0,E1:E2,C1:C2)'],
            'col literal cond + 3 arrays' => [[[11], [22]], '=IF({TRUE;FALSE},B1:B2,C1:C2)'],
            'row cond broadcast with col arrays' => [[[11, 21], [12, 22]], '=IF({TRUE,FALSE},B1:B2,C1:C2)'],
            'unequal array heights pad with #N/A' => [[[11], [22], ['#N/A']], '=IF(A1:A2>0,B1:B3,C1:C2)'],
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

    public function testArrayIfPreservesKeysForDownstreamFunctions(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $sheet = $this->getSheet();
        $sheet->setCellValue('A1', 2);
        $sheet->setCellValue('A2', 3);
        $sheet->setCellValue('C1', '=SUM(POWER(IF(A1:A2>0,A1:A2,0),A1:A2))');
        $sheet->setCellValue('C2', '=SUM(POWER(IF({TRUE;FALSE},A1:A2,0),A1:A2))');
        $sheet->setCellValue('C3', '=SUM(POWER(IF(A1:A2>0,2,3),{2;3}))');
        $sheet->setCellValue('C4', '=SUM(POWER(IF(A1:A2>0,2,3),{1,2;2,3}))');
        $sheet->setCellValue('C5', '=SUM(POWER({1,2;2,3},IF(A1:A2>0,2,3)))');

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calculation->setInstanceArrayReturnType($arrayMode);
            foreach ([true, false] as $prune) {
                $calculation->setBranchPruningEnabled($prune);
                $calculation->clearCalculationCache();
                $context = "$arrayMode / prune=" . ($prune ? 'true' : 'false');

                self::assertEquals(31, $sheet->getCell('C1')->getCalculatedValue(), "IF range keys ($context)");
                self::assertEquals(4, $sheet->getCell('C2')->getCalculatedValue(), "IF array literal + range keys ($context)");
                self::assertEquals(12, $sheet->getCell('C3')->getCalculatedValue(), "IF range cond + literal array downstream ($context)");
                self::assertEquals(18, $sheet->getCell('C4')->getCalculatedValue(), "IF vector + 2D matrix downstream ($context)");
                self::assertEquals(18, $sheet->getCell('C5')->getCalculatedValue(), "2D matrix + IF vector downstream ($context)");
            }
        }
    }
}
