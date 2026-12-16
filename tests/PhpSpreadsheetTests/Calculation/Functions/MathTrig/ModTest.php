<?php

declare(strict_types=1);

namespace PhpOffice\PhpSpreadsheetTests\Calculation\Functions\MathTrig;

use PhpOffice\PhpSpreadsheet\Calculation\Calculation;

class ModTest extends AllSetupTeardown
{
    #[\PHPUnit\Framework\Attributes\DataProvider('providerMOD')]
    public function testMOD(mixed $expectedResult, mixed $dividend = 'omitted', mixed $divisor = 'omitted'): void
    {
        $this->mightHaveException($expectedResult);
        $sheet = $this->getSheet();
        if ($dividend !== null) {
            $sheet->getCell('A1')->setValue($dividend);
        }
        if ($divisor !== null) {
            $sheet->getCell('A2')->setValue($divisor);
        }
        if ($dividend === 'omitted') {
            $sheet->getCell('B1')->setValue('=MOD()');
        } elseif ($divisor === 'omitted') {
            $sheet->getCell('B1')->setValue('=MOD(A1)');
        } else {
            $sheet->getCell('B1')->setValue('=MOD(A1,A2)');
        }
        $result = $sheet->getCell('B1')->getCalculatedValue();
        self::assertEqualsWithDelta($expectedResult, $result, 1E-12);
    }

    public static function providerMOD(): array
    {
        return require 'tests/data/Calculation/MathTrig/MOD.php';
    }

    #[\PHPUnit\Framework\Attributes\DataProvider('providerModArray')]
    public function testModArray(array $expectedResult, string $argument1, string $argument2): void
    {
        $calculation = Calculation::getInstance();

        $formula = "=MOD({$argument1}, {$argument2})";
        $result = $calculation->calculateFormula($formula);
        self::assertEqualsWithDelta($expectedResult, $result, 1.0e-14);
    }

    public static function providerModArray(): array
    {
        return [
            'matrix' => [[[4, 3, 2], [1, 0, 4], [3, 2, 1]], '{9, 8, 7; 6, 5, 4; 3, 2, 1}', '5'],
            'exact negative and positive multiples' => [[[0.0, 1.0, 0.0, 0.0, 1.0]], '{-6, -5, -3, 0, 4}', '3'],
            'negative divisor multiples' => [[[0.0, -2.0, 0.0, -1.0]], '{-6, -5, 6, 5}', '-3'],
        ];
    }

    #[\PHPUnit\Framework\Attributes\DataProvider('providerModExactMultiples')]
    public function testModExactMultiplesReturnPositiveZero(float|int $dividend, float|int $divisor): void
    {
        $sheet = $this->getSheet();
        $sheet->getCell('A1')->setValue($dividend);
        $sheet->getCell('A2')->setValue($divisor);
        $sheet->getCell('B1')->setValue('=MOD(A1, A2)');
        $result = $sheet->getCell('B1')->getCalculatedValue();
        self::assertSame(0.0, $result);
        // Ensure -0.0 is normalized to +0.0
        self::assertSame('0', sprintf('%g', $result));
    }

    public static function providerModExactMultiples(): array
    {
        return [
            'negative dividend, positive divisor' => [-6, 3],
            'positive dividend, negative divisor' => [6, -3],
            'negative dividend, negative divisor' => [-6, -3],
            'zero dividend, negative divisor' => [0, -3],
            'negative float multiple' => [-7.5, 2.5],
            'positive float multiple with negative divisor' => [7.5, -2.5],
        ];
    }

    public function testModTinyOppositeSignRemainder(): void
    {
        $sheet = $this->getSheet();
        $sheet->getCell('A1')->setValue('=MOD(-1E-17, 1)');
        self::assertSame(1.0, $sheet->getCell('A1')->getCalculatedValue());
    }
}
