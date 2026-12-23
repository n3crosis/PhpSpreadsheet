<?php

declare(strict_types=1);

namespace PhpOffice\PhpSpreadsheetTests\Calculation;

use PhpOffice\PhpSpreadsheet\Calculation\Calculation;
use PhpOffice\PhpSpreadsheet\NamedRange;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;
use PHPUnit\Framework\Attributes\DataProvider;
use PHPUnit\Framework\TestCase;

class QuotedWorksheetTest extends TestCase
{
    /** @return array<string, array{string, string}> */
    public static function titles(): array
    {
        return [
            'cell-like suffix' => ['Sales!Q1', "'Sales!Q1'"],
            'address in title' => ['Sales!A1', "'Sales!A1'"],
            'leading' => ['!Lead', "'!Lead'"],
            'trailing' => ['Trail!', "'Trail!'"],
            'after apostrophe' => ["O'!Brien", "'O''!Brien'"],
            'last after apostrophe' => ["O'!", "'O''!'"],
        ];
    }

    #[DataProvider('titles')]
    public function testReferences(string $title, string $quoted): void
    {
        $book = new Spreadsheet();
        $sheet = $book->getActiveSheet()->setTitle($title);
        $sheet->fromArray([['=2+3', 6], [7, 8]]);
        $book->addNamedRange(new NamedRange('MyName', $sheet, '$B$2', true));
        $book->addNamedRange(new NamedRange('MyFormula', $sheet, '$A$1', true));
        $book->addNamedRange(new NamedRange('GlobalName', $sheet, $quoted . '!$A$1'));
        $results = $book->createSheet();
        $prefix = $quoted . '!';
        $literal = str_replace('"', '""', $prefix);

        try {
            self::assertSame([$quoted, 'A1:B2'], Worksheet::extractSheetTitle($prefix . 'A1:B2', true));
            self::assertSame([$title, 'B2'], Worksheet::extractSheetTitle($prefix . 'B2', true, true));
            self::assertSame('A1', Worksheet::extractSheetTitle($prefix . 'A1'));
            $formulas = [
                "={$prefix}A1" => 5,
                "={$prefix}B2" => 8,
                "=SUM({$prefix}A1:B2)" => 26,
                "=SUM({$prefix}A1:{$prefix}B2)" => 26,
                "=SUM({$prefix}A:B)" => 26,
                "=SUM({$prefix}1:2)" => 26,
                "={$prefix}MyName" => 8,
                "=FORMULATEXT({$prefix}A1)" => '=2+3',
                "=ISFORMULA({$prefix}A1)" => true,
                "=ISFORMULA({$prefix}B2)" => false,
                "=ISFORMULA({$prefix}MyFormula)" => true,
                '=ISFORMULA(GlobalName)' => true,
                '=OFFSET(GlobalName,1,1)' => 8,
                "=FORMULATEXT({$prefix}MyFormula)" => '=2+3',
                "=OFFSET({$prefix}MyFormula,1,1)" => 8,
                "=ROW({$prefix}MyName)" => 2,
                "=INDIRECT(\"{$literal}B2\")" => 8,
                "=INDIRECT(\"{$literal}MyName\")" => 8,
                "=OFFSET({$prefix}A1,1,1)" => 8,
                "=ROW({$prefix}B2)" => 2,
                "=COLUMN({$prefix}B2)" => 2,
                "=INDEX({$prefix}A1:B2,2,2)" => 8,
            ];
            $array = $book->getCalculationEngine()->calculateFormula("=ISFORMULA({$prefix}A1:B2)", 'D1', $results->getCell('D1'));
            self::assertSame([true, false, false, false], $array);

            $row = 1;
            foreach ($formulas as $formula => $expected) {
                $cell = $results->getCell('C' . $row++);
                $cell->setValue($formula);
                self::assertSame($expected, $cell->getCalculatedValue(), $formula);
            }
        } finally {
            $book->disconnectWorksheets();
        }
    }

    public function testCapturePositions(): void
    {
        foreach (['Sheet' => 3, "'O''!A1'" => 4, '"Sales!A1"' => 5] as $title => $index) {
            $prefix = $title . '!';
            $parts = [$prefix, $title, '', '', ''];
            $parts[$index - 1] = $title;
            $patterns = [
                [Calculation::CALCULATION_REGEXP_CELLREF, '$B$2', [...$parts, 'B', '2']],
                [Calculation::CALCULATION_REGEXP_CELLREF_RELATIVE, '$B$2', [...$parts, '$B', '$2']],
                [Calculation::CALCULATION_REGEXP_COLUMN_RANGE, '$B:', [$prefix . '$B', ...$parts, '$B']],
                [Calculation::CALCULATION_REGEXP_ROW_RANGE, '$2:', [$prefix . '$2', ...$parts, '$2']],
                [Calculation::CALCULATION_REGEXP_DEFINEDNAME, 'MyName', [...$parts, 'MyName']],
            ];
            foreach ($patterns as [$pattern, $address, $expected]) {
                self::assertSame(1, preg_match('/' . $pattern . '/iu', $prefix . $address, $matches));
                self::assertSame([$prefix . $address, ...$expected], $matches);
            }
            self::assertSame(1, preg_match(Calculation::CALCULATION_REGEXP_CELLREF_SPILL, $prefix . 'B2#', $matches));
            self::assertSame([$prefix . 'B2#', ...$parts, 'B', '2'], $matches);
        }
    }

    public function testQuotedPrefixAfterOperators(): void
    {
        self::assertSame(1, preg_match('/' . Calculation::CALCULATION_REGEXP_CELLREF . '/iu', "=@'Sales!A1'!B2", $matches));
        self::assertSame("'Sales!A1'!B2", $matches[0]);
        self::assertSame(1, preg_match('/' . Calculation::CALCULATION_REGEXP_CELLREF . '/iu', "={'Sales!A1'!B2}", $matches));
        self::assertSame("'Sales!A1'!B2", $matches[0]);
        self::assertSame(1, preg_match('/' . Calculation::CALCULATION_REGEXP_DEFINEDNAME . '/iu', "=A1:'Sales!A1'!MyName", $matches));
        self::assertSame('A1', $matches[0]);
        self::assertSame(1, preg_match('/' . Calculation::CALCULATION_REGEXP_DEFINEDNAME . '/iu', "=@'Sales!A1'!MyName", $matches));
        self::assertSame("'Sales!A1'!MyName", $matches[0]);
    }
}
