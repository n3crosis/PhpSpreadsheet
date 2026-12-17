<?php

declare(strict_types=1);

namespace PhpOffice\PhpSpreadsheetTests\Calculation\Functions\Logical;

use PhpOffice\PhpSpreadsheet\Calculation\Calculation;
use PhpOffice\PhpSpreadsheet\Cell\DataType;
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

    /** @return array<string, array{mixed, string}> */
    public static function providerIfsConditionCoercion(): array
    {
        return [
            'unset blank cell condition falls through' => [2, '=IFS(A1, 1, TRUE, 2)'],
            'explicit null cell condition falls through' => [2, '=IFS(A2, 1, TRUE, 2)'],
            'empty argument condition falls through' => [2, '=IFS(, 1, TRUE, 2)'],
            'blank condition with no fallback returns #N/A' => ['#N/A', '=IFS(A1, 1)'],
            'blank unset return value returns 0' => [0, '=IFS(TRUE, A1)'],
            'blank null return value returns 0' => [0, '=IFS(TRUE, A2)'],
            'empty return value returns 0' => [0, '=IFS(TRUE, )'],
            'explicit empty string return value preserved' => ['', '=IFS(TRUE, "")'],
            'string TRUE condition' => [1, '=IFS("TRUE", 1, TRUE, 2)'],
            'string FALSE condition falls through' => [2, '=IFS("FALSE", 1, TRUE, 2)'],
            'lowercase string false then true' => [2, '=IFS("false", 1, "true", 2)'],
            'empty string literal returns #VALUE!' => ['#VALUE!', '=IFS("", 1, TRUE, 2)'],
            'numeric string literal returns #VALUE!' => ['#VALUE!', '=IFS("0", 1, TRUE, 2)'],
            'text literal returns #VALUE!' => ['#VALUE!', '=IFS("hello", 1, TRUE, 2)'],
            'cell with empty string returns #VALUE!' => ['#VALUE!', '=IFS(A3, 1, TRUE, 2)'],
            'cell with string 0 returns #VALUE!' => ['#VALUE!', '=IFS(A4, 1, TRUE, 2)'],
            'earlier TRUE short-circuits before invalid text condition' => [1, '=IFS(TRUE, 1, "hello", 2)'],
            'error condition propagates' => ['#DIV/0!', '=IFS(1/0, 1, TRUE, 2)'],
            'numeric zero then non-zero' => [2, '=IFS(0, 1, -2, 2)'],
        ];
    }

    #[DataProvider('providerIfsConditionCoercion')]
    public function testIfsConditionCoercion(mixed $expected, string $formula): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $sheet = $this->getSheet();
        // A1 intentionally left unset
        $sheet->setCellValue('A2', null);
        $sheet->setCellValue('A3', '');
        $sheet->setCellValueExplicit('A4', '0', DataType::TYPE_STRING);
        $sheet->setCellValue('B1', $formula);

        self::assertSame($expected, $sheet->getCell('B1')->getCalculatedValue());
    }

    public function testIfsBlankReturnAndArrayCoercionInArrayMode(): void
    {
        $spreadsheet = $this->getSpreadsheet();
        $spreadsheet->returnArrayAsArray();
        $sheet = $this->getSheet();
        // A1 intentionally left unset
        $sheet->setCellValue('A2', 'hello');
        $sheet->setCellValue('A3', 5);
        $sheet->setCellValue('A4', false);
        $sheet->setCellValue('B1', '=IFS(A1:A4, 1, TRUE, 2)');
        $sheet->setCellValue('C1', '=IFS(TRUE, A1)');

        self::assertSame([[2], ['#VALUE!'], [1], [2]], $sheet->getCell('B1')->getCalculatedValue());
        self::assertSame(0, $sheet->getCell('C1')->getCalculatedValue());
    }

    public function testIfsArrayConditionsWithBlankReturnRangeAndDownstreamAlignment(): void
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
        $sheet->setCellValue('D7', '=IFS(B1:B1,11,TRUE,22)');
        $sheet->setCellValue('D8', '=IFS(B1:B1,11)');

        $calculation = Calculation::getInstance($spreadsheet);
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $arrayMode) {
            $calculation->setInstanceArrayReturnType($arrayMode);
            foreach ([true, false] as $prune) {
                $calculation->setBranchPruningEnabled($prune);
                $calculation->clearCalculationCache();
                $context = "$arrayMode / prune=" . ($prune ? 'true' : 'false');

                self::assertEquals(1, $sheet->getCell('D1')->getCalculatedValue(), "IFS blank return range ($context)");
                self::assertEquals(31, $sheet->getCell('D2')->getCalculatedValue(), "IFS POWER range ($context)");
                self::assertEquals(12, $sheet->getCell('D3')->getCalculatedValue(), "IFS 3 array arguments ($context)");
                self::assertEquals(12, $sheet->getCell('D4')->getCalculatedValue(), "IFS range cond + literal array downstream ($context)");
                self::assertEquals(18, $sheet->getCell('D5')->getCalculatedValue(), "IFS vector + 2D matrix downstream ($context)");
                self::assertEquals(18, $sheet->getCell('D6')->getCalculatedValue(), "2D matrix + IFS vector downstream ($context)");
                self::assertSame(22, $sheet->getCell('D7')->getCalculatedValue(), "IFS 1x1 blank range falls through ($context)");
                self::assertSame('#N/A', $sheet->getCell('D8')->getCalculatedValue(), "IFS 1x1 blank range no match ($context)");
            }
        }
    }
}
