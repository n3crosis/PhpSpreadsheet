<?php

declare(strict_types=1);

namespace PhpOffice\PhpSpreadsheetTests\Style\ConditionalFormatting;

use PhpOffice\PhpSpreadsheet\Calculation\Calculation;
use PhpOffice\PhpSpreadsheet\Calculation\TextData\Concatenate;
use PhpOffice\PhpSpreadsheet\Calculation\TextData\Format;
use PhpOffice\PhpSpreadsheet\Calculation\TextData\Helpers as TextHelpers;
use PhpOffice\PhpSpreadsheet\Calculation\TextData\Text;
use PhpOffice\PhpSpreadsheet\Cell\Cell;
use PhpOffice\PhpSpreadsheet\Cell\DataType;
use PhpOffice\PhpSpreadsheet\Exception as ssException;
use PhpOffice\PhpSpreadsheet\IOFactory;
use PhpOffice\PhpSpreadsheet\NamedRange;
use PhpOffice\PhpSpreadsheet\Shared\File;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Style\Conditional;
use PhpOffice\PhpSpreadsheet\Style\ConditionalFormatting\CellMatcher;
use PhpOffice\PhpSpreadsheet\Style\ConditionalFormatting\Wizard;
use PhpOffice\PhpSpreadsheet\Style\ConditionalFormatting\Wizard\CellValue;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;
use PHPUnit\Framework\Attributes\DataProvider;
use PHPUnit\Framework\TestCase;

class CellMatcherTest extends TestCase
{
    protected ?Spreadsheet $spreadsheet = null;

    protected function loadSpreadsheet(): Spreadsheet
    {
        $filename = 'tests/data/Style/ConditionalFormatting/CellMatcher.xlsx';
        $reader = IOFactory::createReader('Xlsx');

        return $reader->load($filename);
    }

    protected function tearDown(): void
    {
        if ($this->spreadsheet !== null) {
            $this->spreadsheet->disconnectWorksheets();
            $this->spreadsheet = null;
        }
    }

    private function confirmString(Worksheet $worksheet, Cell $cell, string $cellAddress): string
    {
        $cfRange = $worksheet->getConditionalRange($cell->getCoordinate()) ?? '';
        if ($cfRange === '') {
            self::fail("{$cellAddress} is not in a Conditional Format range");
        }

        return $cfRange;
    }

    /** @param mixed[] $expectedMatches */
    #[DataProvider('basicCellIsComparisonDataProvider')]
    public function testBasicCellIsComparison(string $sheetname, string $cellAddress, array $expectedMatches): void
    {
        $this->spreadsheet = $this->loadSpreadsheet();
        $worksheet = $this->spreadsheet->getSheetByNameOrThrow($sheetname);
        $cell = $worksheet->getCell($cellAddress);

        $cfRange = $this->confirmString($worksheet, $cell, $cellAddress);
        $cfStyles = $worksheet->getConditionalStyles($cell->getCoordinate());

        $matcher = new CellMatcher($cell, $cfRange);

        foreach ($cfStyles as $cfIndex => $cfStyle) {
            $match = $matcher->evaluateConditional($cfStyle);
            self::assertSame($expectedMatches[$cfIndex], $match);
        }
    }

    public static function basicCellIsComparisonDataProvider(): array
    {
        return [
            // Less than/Equal/Greater than with Literal
            'A2' => ['cellIs Comparison', 'A2', [false, false, true]],
            'C3' => ['cellIs Comparison', 'C3', [false, true, false]],
            'E6' => ['cellIs Comparison', 'E6', [true, false, false]],
            // Less than/Equal/Greater than with Cell Reference
            'A12' => ['cellIs Comparison', 'A12', [false, false, true]],
            'C12' => ['cellIs Comparison', 'C12', [false, true, false]],
            'E12' => ['cellIs Comparison', 'E12', [true, false, false]],
            // Compare Text with Cell containing Formula
            'A20' => ['cellIs Comparison', 'A20', [true]],
            'B20' => ['cellIs Comparison', 'B20', [false]],
            // Compare Text with Formula referencing relative cells
            'A24' => ['cellIs Comparison', 'A24', [true]],
            'B24' => ['cellIs Comparison', 'B24', [false]],
            'A25' => ['cellIs Comparison', 'A25', [false]],
            'B25' => ['cellIs Comparison', 'B25', [true]],
            // Compare Cell Greater/Less with Vertical Cell Reference
            'A30' => ['cellIs Comparison', 'A30', [false, true]],
            'A31' => ['cellIs Comparison', 'A31', [true, false]],
            'A32' => ['cellIs Comparison', 'A32', [false, true]],
            'A33' => ['cellIs Comparison', 'A33', [true, false]],
            'A34' => ['cellIs Comparison', 'A34', [false, false]],
            'A35' => ['cellIs Comparison', 'A35', [false, true]],
            'A36' => ['cellIs Comparison', 'A36', [true, false]],
            'A37' => ['cellIs Comparison', 'A37', [true, false]],
        ];
    }

    public function testNotInRange(): void
    {
        $this->spreadsheet = $this->loadSpreadsheet();
        $sheetname = 'cellIs Comparison';
        $worksheet = $this->spreadsheet->getSheetByNameOrThrow($sheetname);
        $cell = $worksheet->getCell('J20');

        $cfRange = $worksheet->getConditionalRange($cell->getCoordinate());
        self::assertNull($cfRange);
    }

    public function testUnknownSheet(): void
    {
        $this->expectException(ssException::class);
        $this->spreadsheet = $this->loadSpreadsheet();
        $sheetname = 'cellIs Comparisonxxx';
        $this->spreadsheet->getSheetByNameOrThrow($sheetname);
    }

    #[DataProvider('rangeCellIsComparisonDataProvider')]
    public function testRangeCellIsComparison(string $sheetname, string $cellAddress, bool $expectedMatch): void
    {
        $this->spreadsheet = $this->loadSpreadsheet();
        $worksheet = $this->spreadsheet->getSheetByNameOrThrow($sheetname);
        $cell = $worksheet->getCell($cellAddress);

        $cfRange = $this->confirmString($worksheet, $cell, $cellAddress);
        $cfStyle = $worksheet->getConditionalStyles($cell->getCoordinate());

        $matcher = new CellMatcher($cell, $cfRange);

        $match = $matcher->evaluateConditional($cfStyle[0]);
        self::assertSame($expectedMatch, $match);
    }

    public static function rangeCellIsComparisonDataProvider(): array
    {
        return [
            // Range between Literals
            'A2' => ['cellIs Range Comparison', 'A2', false],
            'A3' => ['cellIs Range Comparison', 'A3', true],
            'A4' => ['cellIs Range Comparison', 'A4', true],
            'A5' => ['cellIs Range Comparison', 'A5', true],
            'A6' => ['cellIs Range Comparison', 'A6', false],
            // Range between Cell References
            'A11' => ['cellIs Range Comparison', 'A11', false],
            'A12' => ['cellIs Range Comparison', 'A12', false],
            'A13' => ['cellIs Range Comparison', 'A13', true],
            // Range between unordered Cell References
            'A17' => ['cellIs Range Comparison', 'A17', true],
            'A18' => ['cellIs Range Comparison', 'A18', true],
            // Range between with Formula
            'A22' => ['cellIs Range Comparison', 'A22', false],
            'A23' => ['cellIs Range Comparison', 'A23', true],
            'A24' => ['cellIs Range Comparison', 'A24', false],
        ];
    }

    /** @param mixed[] $expectedMatches */
    #[DataProvider('cellIsExpressionMultipleDataProvider')]
    public function testCellIsMultipleExpression(string $sheetname, string $cellAddress, array $expectedMatches): void
    {
        $this->spreadsheet = $this->loadSpreadsheet();
        $worksheet = $this->spreadsheet->getSheetByNameOrThrow($sheetname);
        $cell = $worksheet->getCell($cellAddress);

        $cfRange = $this->confirmString($worksheet, $cell, $cellAddress);
        $cfStyles = $worksheet->getConditionalStyles($cell->getCoordinate());

        $matcher = new CellMatcher($cell, $cfRange);

        foreach ($cfStyles as $cfIndex => $cfStyle) {
            $match = $matcher->evaluateConditional($cfStyle);
            self::assertSame($expectedMatches[$cfIndex], $match);
        }
    }

    public static function cellIsExpressionMultipleDataProvider(): array
    {
        return [
            // Odd/Even
            'A2' => ['cellIs Expression', 'A2', [false, true]],
            'A3' => ['cellIs Expression', 'A3', [true, false]],
            'B3' => ['cellIs Expression', 'B3', [false, true]],
            'C3' => ['cellIs Expression', 'C3', [true, false]],
            'E4' => ['cellIs Expression', 'E4', [false, true]],
            'E5' => ['cellIs Expression', 'E5', [true, false]],
            'E6' => ['cellIs Expression', 'E6', [false, true]],
        ];
    }

    #[DataProvider('cellIsExpressionDataProvider')]
    public function testCellIsExpression(string $sheetname, string $cellAddress, bool $expectedMatch): void
    {
        $this->spreadsheet = $this->loadSpreadsheet();
        $worksheet = $this->spreadsheet->getSheetByNameOrThrow($sheetname);
        $cell = $worksheet->getCell($cellAddress);

        $cfRange = $this->confirmString($worksheet, $cell, $cellAddress);
        $cfStyle = $worksheet->getConditionalStyles($cell->getCoordinate());

        $matcher = new CellMatcher($cell, $cfRange);

        $match = $matcher->evaluateConditional($cfStyle[0]);
        self::assertSame($expectedMatch, $match);
    }

    public static function cellIsExpressionDataProvider(): array
    {
        return [
            // Sales Grid for Country
            ['cellIs Expression', 'A12', false],
            ['cellIs Expression', 'B12', false],
            ['cellIs Expression', 'C12', false],
            ['cellIs Expression', 'D12', false],
            ['cellIs Expression', 'B13', true],
            ['cellIs Expression', 'C13', true],
            ['cellIs Expression', 'B15', true],
            ['cellIs Expression', 'B16', true],
            ['cellIs Expression', 'C17', false],
            // Sales Grid for Country and Quarter
            ['cellIs Expression', 'A22', false],
            ['cellIs Expression', 'B22', false],
            ['cellIs Expression', 'C22', false],
            ['cellIs Expression', 'D22', false],
            ['cellIs Expression', 'B23', true],
            ['cellIs Expression', 'C23', true],
            ['cellIs Expression', 'B25', false],
            ['cellIs Expression', 'B26', true],
            ['cellIs Expression', 'C27', false],
        ];
    }

    #[DataProvider('textExpressionsDataProvider')]
    public function testTextExpressions(string $sheetname, string $cellAddress, bool $expectedMatch): void
    {
        $this->spreadsheet = $this->loadSpreadsheet();
        $worksheet = $this->spreadsheet->getSheetByNameOrThrow($sheetname);
        $cell = $worksheet->getCell($cellAddress);

        $cfRange = $this->confirmString($worksheet, $cell, $cellAddress);
        $cfStyle = $worksheet->getConditionalStyles($cell->getCoordinate());

        $matcher = new CellMatcher($cell, $cfRange);

        $match = $matcher->evaluateConditional($cfStyle[0]);
        self::assertSame($expectedMatch, $match);
    }

    public static function textExpressionsDataProvider(): array
    {
        return [
            // Text Begins With Literal
            ['Text Expressions', 'A2', true],
            ['Text Expressions', 'B2', false],
            ['Text Expressions', 'A3', false],
            ['Text Expressions', 'B3', false],
            ['Text Expressions', 'A4', false],
            ['Text Expressions', 'B4', true],
            // Text Ends With Literal
            ['Text Expressions', 'A8', false],
            ['Text Expressions', 'B8', false],
            ['Text Expressions', 'A9', true],
            ['Text Expressions', 'B9', true],
            ['Text Expressions', 'A10', false],
            ['Text Expressions', 'B10', true],
            // Text Contains Literal
            ['Text Expressions', 'A14', true],
            ['Text Expressions', 'B14', false],
            ['Text Expressions', 'A15', true],
            ['Text Expressions', 'B15', true],
            ['Text Expressions', 'A16', false],
            ['Text Expressions', 'B16', true],
            // Text Doesn't Contain Literal
            ['Text Expressions', 'A20', true],
            ['Text Expressions', 'B20', true],
            ['Text Expressions', 'A21', true],
            ['Text Expressions', 'B21', true],
            ['Text Expressions', 'A22', false],
            ['Text Expressions', 'B22', true],
            // Text Begins With Cell Reference
            ['Text Expressions', 'D2', true],
            ['Text Expressions', 'E2', false],
            ['Text Expressions', 'D3', false],
            ['Text Expressions', 'E3', false],
            ['Text Expressions', 'D4', false],
            ['Text Expressions', 'E4', true],
            // Text Ends With Cell Reference
            ['Text Expressions', 'D8', false],
            ['Text Expressions', 'E8', false],
            ['Text Expressions', 'D9', true],
            ['Text Expressions', 'E9', true],
            ['Text Expressions', 'D10', false],
            ['Text Expressions', 'E10', true],
            // Text Contains Cell Reference
            ['Text Expressions', 'D14', true],
            ['Text Expressions', 'E14', false],
            ['Text Expressions', 'D15', true],
            ['Text Expressions', 'E15', true],
            ['Text Expressions', 'D16', false],
            ['Text Expressions', 'E16', true],
            // Text Doesn't Contain Cell Reference
            ['Text Expressions', 'D20', true],
            ['Text Expressions', 'E20', true],
            ['Text Expressions', 'D21', true],
            ['Text Expressions', 'E21', true],
            ['Text Expressions', 'D22', false],
            ['Text Expressions', 'E22', true],
            // Text Begins With Formula
            ['Text Expressions', 'G2', true],
            ['Text Expressions', 'H2', false],
            ['Text Expressions', 'G3', false],
            ['Text Expressions', 'H3', false],
            ['Text Expressions', 'G4', false],
            ['Text Expressions', 'H4', true],
            // Text Ends With Formula
            ['Text Expressions', 'G8', false],
            ['Text Expressions', 'H8', false],
            ['Text Expressions', 'G9', true],
            ['Text Expressions', 'H9', true],
            ['Text Expressions', 'G10', false],
            ['Text Expressions', 'H10', true],
            // Text Contains Formula
            ['Text Expressions', 'G14', true],
            ['Text Expressions', 'H14', false],
            ['Text Expressions', 'G15', true],
            ['Text Expressions', 'H15', true],
            ['Text Expressions', 'G16', false],
            ['Text Expressions', 'H16', true],
            // Text Doesn't Contain Formula
            ['Text Expressions', 'G20', true],
            ['Text Expressions', 'H20', true],
            ['Text Expressions', 'G21', true],
            ['Text Expressions', 'H21', true],
            ['Text Expressions', 'G22', false],
            ['Text Expressions', 'H22', true],
        ];
    }

    /** @param mixed[] $expectedMatches */
    #[DataProvider('blanksDataProvider')]
    public function testBlankExpressions(string $sheetname, string $cellAddress, array $expectedMatches): void
    {
        $this->spreadsheet = $this->loadSpreadsheet();
        $worksheet = $this->spreadsheet->getSheetByNameOrThrow($sheetname);
        $cell = $worksheet->getCell($cellAddress);

        $cfRange = $this->confirmString($worksheet, $cell, $cellAddress);
        $cfStyles = $worksheet->getConditionalStyles($cell->getCoordinate());

        $matcher = new CellMatcher($cell, $cfRange);

        foreach ($cfStyles as $cfIndex => $cfStyle) {
            $match = $matcher->evaluateConditional($cfStyle);
            self::assertSame($expectedMatches[$cfIndex], $match);
        }
    }

    public static function blanksDataProvider(): array
    {
        return [
            // Blank/Not Blank
            'A2' => ['Blank Expressions', 'A2', [false, true]],
            'B2' => ['Blank Expressions', 'B2', [true, false]],
            'A3' => ['Blank Expressions', 'A3', [true, false]],
            'B3' => ['Blank Expressions', 'B3', [false, true]],
        ];
    }

    /** @param mixed[] $expectedMatches */
    #[DataProvider('errorDataProvider')]
    public function testErrorExpressions(string $sheetname, string $cellAddress, array $expectedMatches): void
    {
        $this->spreadsheet = $this->loadSpreadsheet();
        $worksheet = $this->spreadsheet->getSheetByNameOrThrow($sheetname);
        $cell = $worksheet->getCell($cellAddress);

        $cfRange = $this->confirmString($worksheet, $cell, $cellAddress);
        $cfStyles = $worksheet->getConditionalStyles($cell->getCoordinate());

        $matcher = new CellMatcher($cell, $cfRange);

        foreach ($cfStyles as $cfIndex => $cfStyle) {
            $match = $matcher->evaluateConditional($cfStyle);
            self::assertSame($expectedMatches[$cfIndex], $match);
        }
    }

    public static function errorDataProvider(): array
    {
        return [
            // Error/Not Error
            'C2' => ['Error Expressions', 'C2', [false, true]],
            'C4' => ['Error Expressions', 'C4', [true, false]],
            'C5' => ['Error Expressions', 'C5', [false, true]],
        ];
    }

    #[DataProvider('dateOccurringDataProvider')]
    public function testDateOccurringExpressions(string $sheetname, string $cellAddress, bool $expectedMatch): void
    {
        $this->spreadsheet = $this->loadSpreadsheet();
        $worksheet = $this->spreadsheet->getSheetByNameOrThrow($sheetname);
        $cell = $worksheet->getCell($cellAddress);

        $cfRange = $this->confirmString($worksheet, $cell, $cellAddress);
        $cfStyle = $worksheet->getConditionalStyles($cell->getCoordinate());

        $matcher = new CellMatcher($cell, $cfRange);

        $match = $matcher->evaluateConditional($cfStyle[0]);
        self::assertSame($expectedMatch, $match);
    }

    public static function dateOccurringDataProvider(): array
    {
        return [
            // Today
            ['Date Expressions', 'B9', false],
            ['Date Expressions', 'B10', true],
            ['Date Expressions', 'B11', false],
            // Yesterday
            ['Date Expressions', 'C9', true],
            ['Date Expressions', 'C10', false],
            ['Date Expressions', 'C11', false],
            // Tomorrow
            ['Date Expressions', 'D9', false],
            ['Date Expressions', 'D10', false],
            ['Date Expressions', 'D11', true],
            // Last  Daye
            ['Date Expressions', 'E7', false],
            ['Date Expressions', 'E8', true],
            ['Date Expressions', 'E9', true],
            ['Date Expressions', 'E10', true],
            ['Date Expressions', 'E11', false],
        ];
    }

    /** @param mixed[] $expectedMatches */
    #[DataProvider('duplicatesDataProvider')]
    public function testDuplicatesExpressions(string $sheetname, string $cellAddress, array $expectedMatches): void
    {
        $this->spreadsheet = $this->loadSpreadsheet();
        $worksheet = $this->spreadsheet->getSheetByNameOrThrow($sheetname);
        $cell = $worksheet->getCell($cellAddress);

        $cfRange = $this->confirmString($worksheet, $cell, $cellAddress);
        $cfStyles = $worksheet->getConditionalStyles($cell->getCoordinate());

        $matcher = new CellMatcher($cell, $cfRange);

        foreach ($cfStyles as $cfIndex => $cfStyle) {
            $match = $matcher->evaluateConditional($cfStyle);
            self::assertSame($expectedMatches[$cfIndex], $match);
        }
    }

    public static function duplicatesDataProvider(): array
    {
        return [
            // Duplicate/Unique
            'A2' => ['Duplicates Expressions', 'A2', [true, false]],
            'B2' => ['Duplicates Expressions', 'B2', [false, true]],
            'A4' => ['Duplicates Expressions', 'A4', [true, false]],
            'A5' => ['Duplicates Expressions', 'A5', [false, true]],
            'B5' => ['Duplicates Expressions', 'B5', [true, false]],
            'A9' => ['Duplicates Expressions', 'A9', [true, false]],
            'B9' => ['Duplicates Expressions', 'B9', [false, true]],
        ];
    }

    #[DataProvider('textCrossWorksheetDataProvider')]
    public function testCrossWorksheetExpressions(string $sheetname, string $cellAddress, bool $expectedMatch): void
    {
        $this->spreadsheet = $this->loadSpreadsheet();
        $worksheet = $this->spreadsheet->getSheetByNameOrThrow($sheetname);
        $cell = $worksheet->getCell($cellAddress);

        $cfRange = $this->confirmString($worksheet, $cell, $cellAddress);
        $cfStyle = $worksheet->getConditionalStyles($cell->getCoordinate());

        $matcher = new CellMatcher($cell, $cfRange);

        $match = $matcher->evaluateConditional($cfStyle[0]);
        self::assertSame($expectedMatch, $match);
    }

    public static function textCrossWorksheetDataProvider(): array
    {
        return [
            // Relative Cell References in another Worksheet
            'A1' => ['CrossSheet References', 'A1', false],
            'A2' => ['CrossSheet References', 'A2', false],
            'A3' => ['CrossSheet References', 'A3', true],
            'A4' => ['CrossSheet References', 'A4', false],
            'A5' => ['CrossSheet References', 'A5', false],
        ];
    }

    public function testFloatPrecisionAndNumericStringCellIsAndDuplicates(): void
    {
        $this->spreadsheet = new Spreadsheet();
        $sheet = $this->spreadsheet->getActiveSheet();
        $sheet->setCellValueExplicit('A1', '10', DataType::TYPE_STRING);
        $sheet->setCellValue('B2', '=1/3');
        $sheet->setCellValue('B3', '=1/3');
        $sheet->setCellValue('B4', '=2/3');
        $sheet->setCellValue('B5', 2);

        $equalText10 = (new Conditional())
            ->setConditionType(Conditional::CONDITION_CELLIS)
            ->setOperatorType(Conditional::OPERATOR_EQUAL)
            ->setConditions(['"10"']);
        $equalNum10 = (new Conditional())
            ->setConditionType(Conditional::CONDITION_CELLIS)
            ->setOperatorType(Conditional::OPERATOR_EQUAL)
            ->setConditions(['10']);
        $equalOneThird = (new Conditional())
            ->setConditionType(Conditional::CONDITION_CELLIS)
            ->setOperatorType(Conditional::OPERATOR_EQUAL)
            ->setConditions(['1/3']);
        $betweenThirds = (new Conditional())
            ->setConditionType(Conditional::CONDITION_CELLIS)
            ->setOperatorType(Conditional::OPERATOR_BETWEEN)
            ->setConditions(['1/3', '2/3']);
        $duplicates = (new Conditional())->setConditionType(Conditional::CONDITION_DUPLICATES);
        $unique = (new Conditional())->setConditionType(Conditional::CONDITION_UNIQUE);
        $exprThird = (new Conditional())
            ->setConditionType(Conditional::CONDITION_EXPRESSION)
            ->setConditions(['B2=1/3']);

        $floatEqualOneThird = (new Conditional())
            ->setConditionType(Conditional::CONDITION_CELLIS)
            ->setOperatorType(Conditional::OPERATOR_EQUAL)
            ->setConditions([1 / 3]);
        $floatBetweenZeroAndOneThird = (new Conditional())
            ->setConditionType(Conditional::CONDITION_CELLIS)
            ->setOperatorType(Conditional::OPERATOR_BETWEEN)
            ->setConditions([0, 1 / 3]);
        $wizard = new Wizard('B2:B4');
        /** @var CellValue $wizardEq */
        $wizardEq = $wizard->newRule(Wizard::CELL_VALUE);
        $wizardEq->equals(1 / 3);
        /** @var CellValue $wizardBetween */
        $wizardBetween = $wizard->newRule(Wizard::CELL_VALUE);
        $wizardBetween->between(2 / 3)->and(5 / 6);

        self::assertTrue((new CellMatcher($sheet->getCell('A1'), 'A1:A1'))->evaluateConditional($equalText10));
        self::assertFalse((new CellMatcher($sheet->getCell('A1'), 'A1:A1'))->evaluateConditional($equalNum10));
        self::assertTrue((new CellMatcher($sheet->getCell('B2'), 'B2:B3'))->evaluateConditional($equalOneThird));
        self::assertTrue((new CellMatcher($sheet->getCell('B2'), 'B2:B4'))->evaluateConditional($betweenThirds));
        self::assertTrue((new CellMatcher($sheet->getCell('B4'), 'B2:B4'))->evaluateConditional($betweenThirds));
        self::assertTrue((new CellMatcher($sheet->getCell('B2'), 'B2:B3'))->evaluateConditional($floatEqualOneThird));
        self::assertTrue((new CellMatcher($sheet->getCell('B2'), 'B2:B4'))->evaluateConditional($floatBetweenZeroAndOneThird));
        self::assertTrue((new CellMatcher($sheet->getCell('B2'), 'B2:B4'))->evaluateConditional($wizardEq->getConditional()));
        self::assertTrue((new CellMatcher($sheet->getCell('B4'), 'B2:B4'))->evaluateConditional($wizardBetween->getConditional()));
        self::assertTrue((new CellMatcher($sheet->getCell('B2'), 'B2:B3'))->evaluateConditional($duplicates));
        self::assertFalse((new CellMatcher($sheet->getCell('B2'), 'B2:B5'))->evaluateConditional($unique));
        self::assertTrue((new CellMatcher($sheet->getCell('B4'), 'B2:B5'))->evaluateConditional($unique));
        self::assertTrue((new CellMatcher($sheet->getCell('B2'), 'B2:B3'))->evaluateConditional($exprThird));
    }

    public function testRound3ConditionalFormattingAndXlsxPrecision(): void
    {
        $previousPrecision = ini_get('precision');
        $tmpFile = File::temporaryFilename();

        try {
            foreach (['14', '17'] as $precision) {
                ini_set('precision', $precision);
                $this->assertConditionalFormattingAndXlsxPrecision($tmpFile);
            }
        } finally {
            if (is_string($previousPrecision)) {
                ini_set('precision', $previousPrecision);
            }
            @unlink($tmpFile);
        }
    }

    private function assertConditionalFormattingAndXlsxPrecision(string $tmpFile): void
    {
        $spreadsheet = new Spreadsheet();
        $sheet = $spreadsheet->getActiveSheet();
        $sheet->setCellValue('A1', 1 / 3);
        $sheet->setCellValue('A2', '=1/3');
        $eqThird = (new Conditional())
            ->setConditionType(Conditional::CONDITION_CELLIS)
            ->setOperatorType(Conditional::OPERATOR_EQUAL)
            ->setConditions([1 / 3]);
        $sheet->getStyle('A2')->setConditionalStyles([$eqThird]);
        (new Xlsx($spreadsheet))->save($tmpFile);
        $spreadsheet->disconnectWorksheets();

        $this->spreadsheet = IOFactory::load($tmpFile);
        $rsheet = $this->spreadsheet->getActiveSheet();
        $rsheet->setCellValue('C1', '=A1=1/3');
        $rsheet->setCellValue('C2', '=COUNTIF(A1:A1,1/3)');
        self::assertTrue($rsheet->getCell('C1')->getCalculatedValue());
        self::assertSame(1, $rsheet->getCell('C2')->getCalculatedValue());
        $reloadedConds = $rsheet->getStyle('A2')->getConditionalStyles();
        self::assertTrue((new CellMatcher($rsheet->getCell('A2'), 'A2'))->evaluateConditional($reloadedConds[0]));

            // Hyphen sorting in between / notBetween
            $rsheet->setCellValue('B1', 'ab');
            $rsheet->setCellValue('B2', 'a-b');
            /** @var CellValue $betweenWizard */
            $betweenWizard = (new Wizard('B1:B2'))->newRule(Wizard::CELL_VALUE);
            $betweenWizard->between('ab')->and('a-b');
            $betweenCond = $betweenWizard->getConditional();
            /** @var CellValue $notBetweenWizard */
            $notBetweenWizard = (new Wizard('B1:B2'))->newRule(Wizard::CELL_VALUE);
            $notBetweenWizard->notBetween('ab')->and('a-b');
            $notBetweenCond = $notBetweenWizard->getConditional();
            self::assertTrue((new CellMatcher($rsheet->getCell('B1'), 'B1:B2'))->evaluateConditional($betweenCond));
            self::assertTrue((new CellMatcher($rsheet->getCell('B2'), 'B1:B2'))->evaluateConditional($betweenCond));
            self::assertFalse((new CellMatcher($rsheet->getCell('B1'), 'B1:B2'))->evaluateConditional($notBetweenCond));
            self::assertFalse((new CellMatcher($rsheet->getCell('B2'), 'B1:B2'))->evaluateConditional($notBetweenCond));

            // Wizard numeric-text literals keep string type
            $rsheet->setCellValueExplicit('D1', '10', DataType::TYPE_STRING);
            $rsheet->setCellValue('D2', 10);
            $quotedText10 = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions(['"10"']);
            /** @var CellValue $wizardText10 */
            $wizardText10 = (new Wizard('D1:D2'))->newRule(Wizard::CELL_VALUE);
            $wizardText10->equals('10');
            $wizardFromQuoted = Wizard::fromConditional($quotedText10, 'D1:D2')->getConditional();
            self::assertTrue((new CellMatcher($rsheet->getCell('D1'), 'D1:D2'))->evaluateConditional($wizardText10->getConditional()));
            self::assertFalse((new CellMatcher($rsheet->getCell('D2'), 'D1:D2'))->evaluateConditional($wizardText10->getConditional()));
            self::assertTrue((new CellMatcher($rsheet->getCell('D1'), 'D1:D2'))->evaluateConditional($wizardFromQuoted));
            self::assertFalse((new CellMatcher($rsheet->getCell('D2'), 'D1:D2'))->evaluateConditional($wizardFromQuoted));

            // Non-finite conditions evaluate to error -> suppressed (false)
            $rsheet->setCellValue('E1', 42);
        foreach ([INF, -INF, NAN] as $nonFinite) {
            $cond = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions([$nonFinite]);
            self::assertFalse((new CellMatcher($rsheet->getCell('E1'), 'E1'))->evaluateConditional($cond));
        }

            // Range operators must not pollute A1 cache, must unwrap array bounds, and must reject error/non-finite bounds
            $cacheSpreadsheet = new Spreadsheet();
            $cacheSheet = $cacheSpreadsheet->getActiveSheet();
            $cacheSheet->setCellValue('A1', '=42');
            $cacheSheet->setCellValue('B1', '=A1');
            $cacheSheet->setCellValue('C1', 5);
            /** @var CellValue $betWiz */
            $betWiz = (new Wizard('A1:B1'))->newRule(Wizard::CELL_VALUE);
            $betWiz->between(1)->and(10);
            /** @var CellValue $notBetWiz */
            $notBetWiz = (new Wizard('A1:B1'))->newRule(Wizard::CELL_VALUE);
            $notBetWiz->notBetween(1)->and(10);
            self::assertFalse((new CellMatcher($cacheSheet->getCell('A1'), 'A1:B1'))->evaluateConditional($betWiz->getConditional()));
            self::assertTrue((new CellMatcher($cacheSheet->getCell('B1'), 'A1:B1'))->evaluateConditional($notBetWiz->getConditional()));
            self::assertFalse((new CellMatcher($cacheSheet->getCell('B1'), 'A1:B1'))->evaluateConditional($betWiz->getConditional()));
            self::assertSame(42, $cacheSheet->getCell('A1')->getCalculatedValue());

        foreach ([['SEQUENCE(1)', 10], ['TRANSPOSE(1)', 10]] as $arrayBounds) {
            $cond = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_BETWEEN)
                ->setConditions($arrayBounds);
            self::assertFalse((new CellMatcher($cacheSheet->getCell('A1'), 'A1'))->evaluateConditional($cond));
        }
        foreach ([['SQRT(-1)', 100], [0, -INF], [INF, 10], [10, INF], [NAN, 10], [10, NAN], [0, 'SEQUENCE(2)*10^400'], [0, 'SEQUENCE(2)*(10^400-10^400)']] as $errBounds) {
            foreach ([Conditional::OPERATOR_BETWEEN, Conditional::OPERATOR_NOTBETWEEN] as $op) {
                $cond = (new Conditional())
                    ->setConditionType(Conditional::CONDITION_CELLIS)
                    ->setOperatorType($op)
                    ->setConditions($errBounds);
                self::assertFalse((new CellMatcher($cacheSheet->getCell('A1'), 'A1'))->evaluateConditional($cond));
                self::assertFalse((new CellMatcher($cacheSheet->getCell('C1'), 'C1'))->evaluateConditional($cond));
            }
        }
            $exprNan = (new Conditional())
                ->setConditionType(Conditional::CONDITION_EXPRESSION)
                ->setConditions(['SEQUENCE(2)*(10^400-10^400)']);
            self::assertFalse((new CellMatcher($cacheSheet->getCell('C1'), 'C1'))->evaluateConditional($exprNan));

            // Volatile bounds evaluated once, quote-prefixed A1 ignored, percent text safe, array-ref bound unwrapped
            $cacheSheet->setCellValue('D1', 1);
            $betweenCondVolatile = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_BETWEEN)
                ->setConditions([1, 'RANDBETWEEN(0,2)']);
        for ($i = 0; $i < 10; ++$i) {
            self::assertTrue((new CellMatcher($cacheSheet->getCell('D1'), 'D1'))->evaluateConditional($betweenCondVolatile));
        }
            $cacheSheet->getStyle('A1')->setQuotePrefix(true);
            $between1020 = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_BETWEEN)
                ->setConditions([10, 20]);
            self::assertFalse((new CellMatcher($cacheSheet->getCell('D1'), 'D1'))->evaluateConditional($between1020));
            $betweenErr = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_BETWEEN)
                ->setConditions(['1/0', 20]);
            self::assertFalse((new CellMatcher($cacheSheet->getCell('D1'), 'D1'))->evaluateConditional($betweenErr));
            $cacheSheet->getStyle('A1')->setQuotePrefix(false);

            $cacheSheet->setCellValueExplicit('E1', '50%', DataType::TYPE_STRING);
            $betweenPct = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_BETWEEN)
                ->setConditions(['"0%"', '"99%"']);
            self::assertTrue((new CellMatcher($cacheSheet->getCell('E1'), 'E1'))->evaluateConditional($betweenPct));

            $cacheSheet->setCellValue('F1', '=SEQUENCE(1)');
            $cacheSpreadsheet->getCalculationEngine()->setInstanceArrayReturnType(Calculation::RETURN_ARRAY_AS_ARRAY);
            $betweenArrayRef = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_BETWEEN)
                ->setConditions(['F1', 10]);
            self::assertTrue((new CellMatcher($cacheSheet->getCell('C1'), 'C1'))->evaluateConditional($betweenArrayRef));
            $cacheSpreadsheet->disconnectWorksheets();

            // Target cell reacquisition, malformed/empty bounds, and literal quotation marks
            $edgeSpreadsheet = new Spreadsheet();
            $edgeSheet = $edgeSpreadsheet->getActiveSheet();
            $edgeSheet->setCellValue('B1', 1);
            $edgeSheet->setCellValue('A1', 5);
            $orderRule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_BETWEEN)
                ->setConditions(['B1', 10]);
            $orderMatcher = new CellMatcher($edgeSheet->getCell('A1'), 'A1');
            self::assertTrue($orderMatcher->evaluateConditional($orderRule));
            self::assertTrue($orderMatcher->evaluateConditional($orderRule));

            $edgeSheet->setCellValue('A2', 3);
            $edgeSheet->setCellValue('B2', 1);
            $colRule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_BETWEEN)
                ->setConditions([0, 'COLUMN()+B2']);
            self::assertFalse((new CellMatcher($edgeSheet->getCell('A2'), 'A2'))->evaluateConditional($colRule));

        foreach ([[0, 'SQRT()'], [0, 'COUNTIF(1,1)'], ['1+', 10], ['SUM(', 10], ['=1', '=10'], ['', 10], ['   ', 10]] as $badBounds) {
            foreach ([Conditional::OPERATOR_BETWEEN, Conditional::OPERATOR_NOTBETWEEN] as $op) {
                $badRule = (new Conditional())
                    ->setConditionType(Conditional::CONDITION_CELLIS)
                    ->setOperatorType($op)
                    ->setConditions($badBounds);
                self::assertFalse((new CellMatcher($edgeSheet->getCell('A2'), 'A2'))->evaluateConditional($badRule));
            }
        }
            $validCountIfBetween = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_BETWEEN)
                ->setConditions([0, 'COUNTIF(B2,1)']);
            self::assertFalse((new CellMatcher($edgeSheet->getCell('A2'), 'A2'))->evaluateConditional($validCountIfBetween));
            self::assertTrue((new CellMatcher($edgeSheet->getCell('B2'), 'B2'))->evaluateConditional($validCountIfBetween));
            $edgeSheet->setCellValueExplicit('A3', '2', DataType::TYPE_STRING);
            $badTextRule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_BETWEEN)
                ->setConditions(['1+', '"9"']);
            self::assertFalse((new CellMatcher($edgeSheet->getCell('A3'), 'A3'))->evaluateConditional($badTextRule));

            $edgeSheet->setCellValueExplicit('A4', '"abc"', DataType::TYPE_STRING);
            $quoteRule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_BETWEEN)
                ->setConditions(['"abc"', '"abc"']);
            self::assertFalse((new CellMatcher($edgeSheet->getCell('A4'), 'A4'))->evaluateConditional($quoteRule));

            $edgeSheet->setCellValueExplicit('A5', '"b"', DataType::TYPE_STRING);
            /** @var CellValue $betAC */
            $betAC = (new Wizard('A5'))->newRule(Wizard::CELL_VALUE);
            $betAC->between('a')->and('c');
            self::assertFalse((new CellMatcher($edgeSheet->getCell('A5'), 'A5'))->evaluateConditional($betAC->getConditional()));

            $edgeSheet->setCellValueExplicit('A6', 'x', DataType::TYPE_STRING);
            $edgeSheet->setCellValueExplicit('B6', '"z"', DataType::TYPE_STRING);
            $quoteBoundRule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_BETWEEN)
                ->setConditions(['B6', '"m"']);
            self::assertFalse((new CellMatcher($edgeSheet->getCell('A6'), 'A6'))->evaluateConditional($quoteBoundRule));

            $edgeSheet->setCellValueExplicit('A7', '"#DIV/0!"', DataType::TYPE_STRING);
            /** @var CellValue $betAscii */
            $betAscii = (new Wizard('A7'))->newRule(Wizard::CELL_VALUE);
            $betAscii->between('!')->and('~');
            self::assertTrue((new CellMatcher($edgeSheet->getCell('A7'), 'A7'))->evaluateConditional($betAscii->getConditional()));

            // Overflowing numeric bounds, suppressed formula errors, unmatched parens, and malformed referenced cells
            $overflowBetween = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_BETWEEN)
                ->setConditions([0, '1e309']);
            self::assertFalse((new CellMatcher($edgeSheet->getCell('A1'), 'A1'))->evaluateConditional($overflowBetween));
            self::assertFalse((new CellMatcher($edgeSheet->getCell('A1'), 'A1'))->evaluateConditional(Wizard::fromConditional($overflowBetween)->getConditional()));

            $overflowNotBetween = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_NOTBETWEEN)
                ->setConditions(['1e309', 10]);
            self::assertFalse((new CellMatcher($edgeSheet->getCell('A1'), 'A1'))->evaluateConditional($overflowNotBetween));
            self::assertFalse((new CellMatcher($edgeSheet->getCell('A1'), 'A1'))->evaluateConditional(Wizard::fromConditional($overflowNotBetween)->getConditional()));

            $quoteRtRule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_BETWEEN)
                ->setConditions(['"""z"""', '"m"']);
            self::assertFalse((new CellMatcher($edgeSheet->getCell('A6'), 'A6'))->evaluateConditional($quoteRtRule));
            self::assertFalse((new CellMatcher($edgeSheet->getCell('A6'), 'A6'))->evaluateConditional(Wizard::fromConditional($quoteRtRule)->getConditional()));

            $edgeSheet->setCellValue('C1', '=SQRT()');
            $edgeSheet->setCellValue('C2', '=FALSE()');
            $edgeSpreadsheet->getCalculationEngine()->setSuppressFormulaErrors(true);
            // Pre-cache both suppressed formula error and genuine FALSE() before matching
            $edgeSheet->getCell('C1')->getCalculatedValue();
            $edgeSheet->getCell('C2')->getCalculatedValue();
        foreach ([[0, 'SQRT()'], ['1+', 10], ['SUM(', 10], [0, '10)'], [0, '10,20'], [0, 'C1'], [0, '{}'], [0, '(10,20)']] as $malformedBounds) {
            foreach ([Conditional::OPERATOR_BETWEEN, Conditional::OPERATOR_NOTBETWEEN] as $op) {
                $malformedRule = (new Conditional())
                    ->setConditionType(Conditional::CONDITION_CELLIS)
                    ->setOperatorType($op)
                    ->setConditions($malformedBounds);
                self::assertFalse((new CellMatcher($edgeSheet->getCell('A1'), 'A1'))->evaluateConditional($malformedRule));
                self::assertFalse((new CellMatcher($edgeSheet->getCell('A1'), 'A1'))->evaluateConditional($malformedRule));
            }
        }
            $genuineFalseRule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_BETWEEN)
                ->setConditions([0, 'C2']);
            self::assertTrue((new CellMatcher($edgeSheet->getCell('A1'), 'A1'))->evaluateConditional($genuineFalseRule));
            self::assertTrue((new CellMatcher($edgeSheet->getCell('A1'), 'A1'))->evaluateConditional($genuineFalseRule));

            // Single-operator CELLIS, EXPRESSION, and NOTCONTAINSERRORS under suppression, overflow, empty array, malformed union, and precedence
        foreach ([Conditional::OPERATOR_NOTEQUAL, Conditional::OPERATOR_LESSTHAN, Conditional::OPERATOR_EQUAL] as $op) {
            foreach (['C1', '{}', '(10,20)', INF, '1e309', '1E308*10'] as $badSingle) {
                $singleRule = (new Conditional())
                    ->setConditionType(Conditional::CONDITION_CELLIS)
                    ->setOperatorType($op)
                    ->setConditions([$badSingle]);
                self::assertFalse((new CellMatcher($edgeSheet->getCell('A1'), 'A1'))->evaluateConditional($singleRule));
            }
        }
            $gtNegInfRule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_GREATERTHAN)
                ->setConditions(['-1e309']);
            self::assertFalse((new CellMatcher($edgeSheet->getCell('A1'), 'A1'))->evaluateConditional($gtNegInfRule));
            $errCellEqFalse = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions(['FALSE']);
            self::assertFalse((new CellMatcher($edgeSheet->getCell('C1'), 'C1'))->evaluateConditional($errCellEqFalse));
            $errExpr = (new Conditional())
                ->setConditionType(Conditional::CONDITION_EXPRESSION)
                ->setConditions(['A1<>C1']);
            self::assertFalse((new CellMatcher($edgeSheet->getCell('A1'), 'A1'))->evaluateConditional($errExpr));
            $notErrC1 = (new Conditional())
                ->setConditionType(Conditional::CONDITION_NOTCONTAINSERRORS)
                ->setConditions(['NOT(ISERROR(C1))']);
            self::assertFalse((new CellMatcher($edgeSheet->getCell('C1'), 'C1'))->evaluateConditional($notErrC1));
            self::assertTrue($edgeSpreadsheet->getCalculationEngine()->getSuppressFormulaErrors());
            $edgeSpreadsheet->getCalculationEngine()->setSuppressFormulaErrors(false);

            $edgeSheet->setCellValue('A8', false);
            $precEqRule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions(['1=2']);
            self::assertTrue((new CellMatcher($edgeSheet->getCell('A8'), 'A8'))->evaluateConditional($precEqRule));

            /** @var CellValue $minWizard */
            $minWizard = (new Wizard('A1'))->newRule(Wizard::CELL_VALUE);
            $minWizard->between(0)->and('MIN(1,2)', Wizard::VALUE_TYPE_FORMULA);
            $minRule = $minWizard->getConditional();
            self::assertFalse((new CellMatcher($edgeSheet->getCell('A1'), 'A1'))->evaluateConditional($minRule));
            self::assertFalse((new CellMatcher($edgeSheet->getCell('A1'), 'A1'))->evaluateConditional(Wizard::fromConditional($minRule, 'A1')->getConditional()));

            $parenSheet = $edgeSpreadsheet->createSheet();
            $parenSheet->setTitle('Sheet)1');
            $parenSheet->setCellValue('A1', 1);
            $parenSheetRule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_BETWEEN)
                ->setConditions([0, "'Sheet)1'!A1"]);
            self::assertFalse((new CellMatcher($edgeSheet->getCell('A1'), 'A1'))->evaluateConditional($parenSheetRule));
            $parenSheet->setCellValue('A1', 10);
            self::assertTrue((new CellMatcher($edgeSheet->getCell('A1'), 'A1'))->evaluateConditional($parenSheetRule));

            $aposSheet = $edgeSpreadsheet->createSheet();
            $aposSheet->setTitle("O'Brien)1");
            $aposSheet->setCellValue('A1', 1);
            $aposSheetRule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_BETWEEN)
                ->setConditions([0, "'O''Brien)1'!A1"]);
            self::assertFalse((new CellMatcher($edgeSheet->getCell('A1'), 'A1'))->evaluateConditional($aposSheetRule));
            $aposSheet->setCellValue('A1', 10);
            self::assertTrue((new CellMatcher($edgeSheet->getCell('A1'), 'A1'))->evaluateConditional($aposSheetRule));

            $missingSheetRule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_BETWEEN)
                ->setConditions([0, 'NoSuchSheet!A1']);
            self::assertFalse((new CellMatcher($edgeSheet->getCell('A1'), 'A1'))->evaluateConditional($missingSheetRule));

            // Round 9: identical volatile cell references in between bounds share cache within a single rule evaluation
        for ($i = 0; $i < 30; ++$i) {
            $volSpreadsheet = new Spreadsheet();
            $volSheet = $volSpreadsheet->getActiveSheet();
            $volSheet->setCellValue('A1', 5);
            $volSheet->setCellValue('B1', '=RANDBETWEEN(0,1)*10');
            $volSpreadsheet->addNamedRange(new NamedRange('VolB1', $volSheet, '$B$1'));
            foreach ([['INDIRECT("B1")', 'INDIRECT("B1")'], ['VolB1', 'VolB1'], ['B1', 'INDIRECT("B1")']] as $volBounds) {
                $volRule = (new Conditional())
                    ->setConditionType(Conditional::CONDITION_CELLIS)
                    ->setOperatorType(Conditional::OPERATOR_BETWEEN)
                    ->setConditions($volBounds);
                self::assertFalse((new CellMatcher($volSheet->getCell('A1'), 'A1'))->evaluateConditional($volRule));
            }
            $volSpreadsheet->disconnectWorksheets();
        }

            // Round 9: cached suppressed errors invalidated when setSuppressFormulaErrors(false) is called
        foreach (
            [
                [Conditional::OPERATOR_BETWEEN, [0, 'B1'], 'A1'],
                [Conditional::OPERATOR_NOTEQUAL, ['B1'], 'A1'],
                [Conditional::OPERATOR_LESSTHAN, ['B1'], 'A1'],
                [Conditional::OPERATOR_EQUAL, ['FALSE'], 'B1'],
            ] as [$op, $conds, $target]
        ) {
            $suppSpreadsheet = new Spreadsheet();
            $suppSheet = $suppSpreadsheet->getActiveSheet();
            $suppSheet->setCellValue('A1', 5);
            $suppSheet->setCellValue('B1', '=SQRT()');
            $suppEngine = $suppSpreadsheet->getCalculationEngine();
            $suppEngine->setSuppressFormulaErrors(true);
            $suppSheet->getCell('B1')->getCalculatedValue();
            $suppEngine->setSuppressFormulaErrors(false);
            $suppRule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType($op)
                ->setConditions($conds);
            $suppMatcher = new CellMatcher($suppSheet->getCell($target), $target);
            self::assertFalse($suppMatcher->evaluateConditional($suppRule));
            self::assertFalse($suppMatcher->evaluateConditional($suppRule));
            $suppSpreadsheet->disconnectWorksheets();
        }
            $suppExprSpreadsheet = new Spreadsheet();
            $suppExprSheet = $suppExprSpreadsheet->getActiveSheet();
            $suppExprSheet->setCellValue('A1', 5);
            $suppExprSheet->setCellValue('B1', '=SQRT()');
            $suppExprEngine = $suppExprSpreadsheet->getCalculationEngine();
            $suppExprEngine->setSuppressFormulaErrors(true);
            $suppExprSheet->getCell('B1')->getCalculatedValue();
            $suppExprEngine->setSuppressFormulaErrors(false);
            $suppExprRule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_EXPRESSION)
                ->setConditions(['A1<>B1']);
            $suppExprMatcher = new CellMatcher($suppExprSheet->getCell('A1'), 'A1');
            self::assertFalse($suppExprMatcher->evaluateConditional($suppExprRule));
            self::assertFalse($suppExprMatcher->evaluateConditional($suppExprRule));
            $suppExprSpreadsheet->disconnectWorksheets();

            // Round 9: Wizard reconstruction preserves malformed leading '=' conditions
            $malformedEqBetween = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_BETWEEN)
                ->setConditions(['=1', '=10']);
            $rebuiltEqBetween = Wizard::fromConditional($malformedEqBetween)->getConditional();
            self::assertSame(['=1', '=10'], $rebuiltEqBetween->getConditions());
            self::assertFalse((new CellMatcher($edgeSheet->getCell('A1'), 'A1'))->evaluateConditional($rebuiltEqBetween));
            $malformedEqSingle = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions(['=5']);
            $rebuiltEqSingle = Wizard::fromConditional($malformedEqSingle)->getConditional();
            self::assertSame(['=5'], $rebuiltEqSingle->getConditions());
            self::assertFalse((new CellMatcher($edgeSheet->getCell('A1'), 'A1'))->evaluateConditional($rebuiltEqSingle));

            // Round 9: literal error-shaped text vs genuine Excel error cells/constants
            $errTextSpreadsheet = new Spreadsheet();
            $errTextSheet = $errTextSpreadsheet->getActiveSheet();
            $errTextSheet->setCellValueExplicit('A1', '#N/A', DataType::TYPE_STRING);
            $errTextSheet->setCellValueExplicit('A2', 'ok', DataType::TYPE_STRING);
            $errTextSheet->setCellValue('A3', '=NA()');
            $errTextSheet->setCellValueExplicit('A4', '#N/A', DataType::TYPE_ERROR);
            $errTextSheet->setCellValueExplicit('B1', '#N/A', DataType::TYPE_STRING);
            $errTextSheet->setCellValue('B2', '=NA()');
            /** @var CellValue $naTextWizard */
            $naTextWizard = (new Wizard('A1'))->newRule(Wizard::CELL_VALUE);
            $naTextWizard->equals('#N/A');
            $naTextCond = $naTextWizard->getConditional();
            self::assertTrue((new CellMatcher($errTextSheet->getCell('A1'), 'A1'))->evaluateConditional($naTextCond));
            self::assertFalse((new CellMatcher($errTextSheet->getCell('A3'), 'A3'))->evaluateConditional($naTextCond));
            self::assertFalse((new CellMatcher($errTextSheet->getCell('A4'), 'A4'))->evaluateConditional($naTextCond));
            $neqQuotedNA = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_NOTEQUAL)
                ->setConditions(['"#N/A"']);
            $neqQuotedNaLower = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_NOTEQUAL)
                ->setConditions(['"#n/a"']);
            $neqRawNA = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_NOTEQUAL)
                ->setConditions(['#N/A']);
            self::assertTrue((new CellMatcher($errTextSheet->getCell('A2'), 'A2'))->evaluateConditional($neqQuotedNA));
            self::assertTrue((new CellMatcher($errTextSheet->getCell('A2'), 'A2'))->evaluateConditional($neqQuotedNaLower));
            self::assertFalse((new CellMatcher($errTextSheet->getCell('A2'), 'A2'))->evaluateConditional($neqRawNA));
            $eqRefTextNA = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions(['B1']);
            $eqRefErrNA = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions(['B2']);
            self::assertTrue((new CellMatcher($errTextSheet->getCell('A1'), 'A1'))->evaluateConditional($eqRefTextNA));
            self::assertFalse((new CellMatcher($errTextSheet->getCell('A1'), 'A1'))->evaluateConditional($eqRefErrNA));
            $eqArrQuotedNA = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions(['{"#N/A"}']);
            $neqArrRawNA = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_NOTEQUAL)
                ->setConditions(['{#N/A}']);
            self::assertTrue((new CellMatcher($errTextSheet->getCell('A1'), 'A1'))->evaluateConditional($eqArrQuotedNA));
            self::assertFalse((new CellMatcher($errTextSheet->getCell('A2'), 'A2'))->evaluateConditional($neqArrRawNA));
            $errTextSpreadsheet->disconnectWorksheets();

            // Round 9: malformed nonempty array constants rejected while valid array constants still match
        foreach (['{5,}', '{,5}', '{5,,6}', '{5,1+2}', '{5;10,20}', '{{5}}', '{5;}'] as $badArray) {
            foreach ([Conditional::OPERATOR_BETWEEN, Conditional::OPERATOR_NOTBETWEEN] as $op) {
                $badArrRule = (new Conditional())
                    ->setConditionType(Conditional::CONDITION_CELLIS)
                    ->setOperatorType($op)
                    ->setConditions([0, $badArray]);
                self::assertFalse((new CellMatcher($edgeSheet->getCell('A1'), 'A1'))->evaluateConditional($badArrRule));
            }
        }
            $validArrRule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_BETWEEN)
                ->setConditions([0, '{10,20;30,40}']);
            self::assertTrue((new CellMatcher($edgeSheet->getCell('A1'), 'A1'))->evaluateConditional($validArrRule));

            // Round 10: single unsuppressed scope for expression & duplicate volatile rules,
            // multi-array error classification, no outer quote stripping on array results,
            // raw array-constant validation before ref substitution, lowercase #n/a, and A1<>"#N/A"
            $r10Spreadsheet = new Spreadsheet();
            $r10Sheet = $r10Spreadsheet->getActiveSheet();
            $r10Sheet->setCellValueExplicit('A1', 'ok', DataType::TYPE_STRING);
            $r10Sheet->setCellValueExplicit('A2', '"hello"', DataType::TYPE_STRING);
            $r10Sheet->setCellValueExplicit('A3', 'hello', DataType::TYPE_STRING);
            $r10Sheet->setCellValueExplicit('A4', '#N/A', DataType::TYPE_STRING);
            $r10Sheet->setCellValueExplicit('A5', '"#N/A"', DataType::TYPE_STRING);
            $r10Sheet->setCellValueExplicit('A6', '#VALUE!', DataType::TYPE_STRING);
            $r10Sheet->setCellValueExplicit('B1', '"hello"', DataType::TYPE_STRING);
            $r10Sheet->setCellValueExplicit('B2', '"#N/A"', DataType::TYPE_STRING);
            $r10Sheet->setCellValue('C1', 5);
            $r10Sheet->setCellValue('D1', 5);
            $r10Sheet->setCellValue('E1', '=NA()');
            $r10Spreadsheet->addNamedRange(new NamedRange('NamedB1', $r10Sheet, '$B$1'));

        foreach (['#n/a', '{#n/a}', '{"1",2}/{0,1}', '{"a",1}+{1}', '{"a",1}&{#N/A}'] as $errCond) {
            $rule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_NOTEQUAL)
                ->setConditions([$errCond]);
            self::assertFalse((new CellMatcher($r10Sheet->getCell('A1'), 'A1'))->evaluateConditional($rule), $errCond);
        }
            $eqMultiErr = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions(['{"a",1}+{1}']);
            self::assertFalse((new CellMatcher($r10Sheet->getCell('A6'), 'A6'))->evaluateConditional($eqMultiErr));
            $exprQuotedNA = (new Conditional())
                ->setConditionType(Conditional::CONDITION_EXPRESSION)
                ->setConditions(['A1<>"#N/A"']);
            self::assertTrue((new CellMatcher($r10Sheet->getCell('A1'), 'A1'))->evaluateConditional($exprQuotedNA));
            $exprErrCellNA = (new Conditional())
                ->setConditionType(Conditional::CONDITION_EXPRESSION)
                ->setConditions(['E1<>"#N/A"']);
            self::assertFalse((new CellMatcher($r10Sheet->getCell('E1'), 'E1'))->evaluateConditional($exprErrCellNA));

        foreach (['INDIRECT("B1")', 'NamedB1', '{"""hello"""}'] as $quotedExpr) {
            $rule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions([$quotedExpr]);
            self::assertTrue((new CellMatcher($r10Sheet->getCell('A2'), 'A2'))->evaluateConditional($rule), $quotedExpr);
            self::assertFalse((new CellMatcher($r10Sheet->getCell('A3'), 'A3'))->evaluateConditional($rule), $quotedExpr);
        }
            $eqIndB2 = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions(['INDIRECT("B2")']);
            self::assertFalse((new CellMatcher($r10Sheet->getCell('A4'), 'A4'))->evaluateConditional($eqIndB2));
            self::assertTrue((new CellMatcher($r10Sheet->getCell('A5'), 'A5'))->evaluateConditional($eqIndB2));

        foreach (['{D1}', '{5,D1}', 'SUM({D1})', '{5,1e309}', '{5.}'] as $badArr) {
            $rule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions([$badArr]);
            self::assertFalse((new CellMatcher($r10Sheet->getCell('C1'), 'C1'))->evaluateConditional($rule), $badArr);
        }
            $badArrExpr = (new Conditional())
                ->setConditionType(Conditional::CONDITION_EXPRESSION)
                ->setConditions(['SUM({D1})=5']);
            self::assertFalse((new CellMatcher($r10Sheet->getCell('C1'), 'C1'))->evaluateConditional($badArrExpr));

            $r10VolEngine = $r10Spreadsheet->getCalculationEngine();
            $r10VolEngine->setCalculationCacheEnabled(true);
            $r10VolEngine->setSuppressFormulaErrors(true);
            $r10Sheet->setCellValue('G1', '=RANDBETWEEN(0,1)*10');
            $r10Sheet->setCellValue('G2', '=G1');
            $r10Sheet->setCellValue('H1', '=RANDBETWEEN(0,1)*10');
            $volExprNe = (new Conditional())
                ->setConditionType(Conditional::CONDITION_EXPRESSION)
                ->setConditions(['H1<>INDIRECT("H1")']);
            $volDup = (new Conditional())
                ->setConditionType(Conditional::CONDITION_DUPLICATES);
        for ($iter = 0; $iter < 25; ++$iter) {
            $r10VolEngine->clearCalculationCache();
            self::assertFalse((new CellMatcher($r10Sheet->getCell('C1'), 'C1'))->evaluateConditional($volExprNe));
            $r10VolEngine->clearCalculationCache();
            self::assertTrue((new CellMatcher($r10Sheet->getCell('G1'), 'G1:G2'))->evaluateConditional($volDup));
        }

            // Round 11: TYPE_STRING #N/A via INDIRECT/NamedRange/IF/CHOOSE, lowercase #n/a concat,
            // quote-aware expression ref substitution, and MS-XLSX unary + rejection in array constants
            $r10Sheet->setCellValueExplicit('B3', '#N/A', DataType::TYPE_STRING);
            $r10Sheet->setCellValueExplicit('B4', '#N/A', DataType::TYPE_ERROR);
            $r10Spreadsheet->addNamedRange(new NamedRange('NamedB3', $r10Sheet, '$B$3'));
            $r10Spreadsheet->addNamedRange(new NamedRange('NamedB4', $r10Sheet, '$B$4'));
            $r10Spreadsheet->addNamedRange(new NamedRange('NamedE1', $r10Sheet, '$E$1'));
        foreach (['B3', 'INDIRECT("B3")', 'NamedB3', 'IF(TRUE,B3,0)', 'CHOOSE(1,B3,0)', 'IFERROR(NA(),"#N/A")'] as $textNaCond) {
            $rule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions([$textNaCond]);
            self::assertTrue((new CellMatcher($r10Sheet->getCell('A4'), 'A4'))->evaluateConditional($rule), $textNaCond);
        }
        foreach (['B4', 'INDIRECT("B4")', 'NamedB4', 'E1', 'INDIRECT("E1")', 'NamedE1', 'IF(TRUE,NA(),"#N/A")'] as $errNaCond) {
            $rule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions([$errNaCond]);
            self::assertFalse((new CellMatcher($r10Sheet->getCell('A4'), 'A4'))->evaluateConditional($rule), $errNaCond);
        }
        foreach (['{"a",1}&{#n/a}', '"x"&#n/a'] as $lowerConcatErr) {
            $rule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_NOTEQUAL)
                ->setConditions([$lowerConcatErr]);
            self::assertFalse((new CellMatcher($r10Sheet->getCell('A1'), 'A1'))->evaluateConditional($rule), $lowerConcatErr);
        }
            $lowerConcatExpr = (new Conditional())
                ->setConditionType(Conditional::CONDITION_EXPRESSION)
                ->setConditions(['A1<>"x"&#n/a']);
            self::assertFalse((new CellMatcher($r10Sheet->getCell('A1'), 'A1'))->evaluateConditional($lowerConcatExpr));

            $volExprEq = (new Conditional())
                ->setConditionType(Conditional::CONDITION_EXPRESSION)
                ->setConditions(['H1=INDIRECT("H1")']);
        for ($iter = 0; $iter < 25; ++$iter) {
            $r10VolEngine->clearCalculationCache();
            self::assertTrue((new CellMatcher($r10Sheet->getCell('H1'), 'H1'))->evaluateConditional($volExprEq));
            $r10VolEngine->clearCalculationCache();
            self::assertFalse((new CellMatcher($r10Sheet->getCell('H1'), 'H1'))->evaluateConditional($volExprNe));
        }
            $quotedRefExpr = (new Conditional())
                ->setConditionType(Conditional::CONDITION_EXPRESSION)
                ->setConditions(['"C1"="5"']);
            self::assertFalse((new CellMatcher($r10Sheet->getCell('C1'), 'C1'))->evaluateConditional($quotedRefExpr));

        foreach (['{+5}', '{5,+1}'] as $unaryPlusArr) {
            $rule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions([$unaryPlusArr]);
            self::assertFalse((new CellMatcher($r10Sheet->getCell('C1'), 'C1'))->evaluateConditional($rule), $unaryPlusArr);
        }
            $r10Sheet->setCellValue('C2', -5);
            $negArrRule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions(['{-5}']);
            self::assertTrue((new CellMatcher($r10Sheet->getCell('C2'), 'C2'))->evaluateConditional($negArrRule));

            // Round 12: cross-sheet INDEX/OFFSET targetSheet tracking, nested 1x1 array IF/CHOOSE/IFERROR,
            // binary comparison & concat text-cell provenance, IFERROR/IFNA fallback error provenance,
            // reference-taking OFFSET/INDEX preservation, early-return flag reset (cmd|x), and ({"#N/A"})
            $r10Sheet->setCellValueExplicit('A7', '#DIV/0!', DataType::TYPE_STRING);
            $r10Sheet->setCellValueExplicit('A8', '#REF!', DataType::TYPE_STRING);
            $r10Sheet->setCellValue('B5', '="#N/A"');
            $r10Sheet->setCellValue('J1', 7);
            $r10Sheet->setCellValue('J2', 7);
            $r10Sheet->setCellValue('J3', 2);
            $otherSheet = $r10Spreadsheet->createSheet();
            $otherSheet->setTitle('Other Sheet');
            $otherSheet->setCellValueExplicit('B3', '#N/A', DataType::TYPE_ERROR);
            $otherSheet->setCellValue('B4', '=NA()');
            $otherSheet->setCellValueExplicit('C3', '#N/A', DataType::TYPE_STRING);
            $otherSheet->setCellValue('C4', 3);
            $r10Spreadsheet->addNamedRange(new NamedRange('OtherErrRange', $otherSheet, '$B$3:$B$4'));
            $r10Spreadsheet->addNamedRange(new NamedRange('OtherErrCell', $otherSheet, '$B$3'));
            $r10Spreadsheet->addNamedRange(new NamedRange('OtherTxtRange', $otherSheet, '$C$3:$C$4'));
            $r10Spreadsheet->addNamedRange(new NamedRange('OtherTxtCell', $otherSheet, '$C$3'));

        foreach (['INDEX(INDIRECT("\'Other Sheet\'!B3:B4"),1)', 'INDEX(INDIRECT("\'Other Sheet\'!B3:B4"),1,1)', 'INDEX(OtherErrRange,1)', 'INDEX(OtherErrRange,2)', 'OFFSET(OtherErrCell,0,0)'] as $remoteErrCond) {
            $rule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions([$remoteErrCond]);
            self::assertFalse((new CellMatcher($r10Sheet->getCell('A4'), 'A4'))->evaluateConditional($rule), $remoteErrCond);
        }
        foreach (['INDEX(INDIRECT("\'Other Sheet\'!C3:C4"),1)', 'INDEX(INDIRECT("\'Other Sheet\'!C3:C4"),1,1)', 'INDEX(OtherTxtRange,1)', 'INDEX(OtherTxtRange,1,1)', 'OFFSET(OtherTxtCell,0,0)', 'IF(TRUE,INDIRECT("B3"),0)', 'IF(TRUE,NamedB3,0)', 'CHOOSE(1,INDIRECT("B3"),0)', 'CHOOSE(1,NamedB3,0)', 'IFERROR(NA(),INDIRECT("B3"))', '({"#N/A"})', 'B5'] as $nestedTxtCond) {
            $rule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions([$nestedTxtCond]);
            self::assertTrue((new CellMatcher($r10Sheet->getCell('A4'), 'A4'))->evaluateConditional($rule), $nestedTxtCond);
        }
            $exprA4IndB3 = (new Conditional())
                ->setConditionType(Conditional::CONDITION_EXPRESSION)
                ->setConditions(['A4=INDIRECT("B3")']);
            self::assertTrue((new CellMatcher($r10Sheet->getCell('A4'), 'A4'))->evaluateConditional($exprA4IndB3));
            $exprA1IfNa = (new Conditional())
                ->setConditionType(Conditional::CONDITION_EXPRESSION)
                ->setConditions(['A1<>IF(TRUE,"#N/A","x")']);
            self::assertTrue((new CellMatcher($r10Sheet->getCell('A1'), 'A1'))->evaluateConditional($exprA1IfNa));

        foreach (['IFERROR("#N/A",1/0)', 'IFERROR(B3,1/0)', 'IFNA("#N/A",1/0)'] as $fallbackErrCond) {
            $eqDiv = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions([$fallbackErrCond]);
            $neOk = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_NOTEQUAL)
                ->setConditions([$fallbackErrCond]);
            self::assertFalse((new CellMatcher($r10Sheet->getCell('A7'), 'A7'))->evaluateConditional($eqDiv), $fallbackErrCond);
            self::assertFalse((new CellMatcher($r10Sheet->getCell('A1'), 'A1'))->evaluateConditional($neOk), $fallbackErrCond);
        }

        foreach (['OFFSET(J3,-1,0)', 'INDEX(J2:J3,1,1)'] as $refArgCond) {
            $rule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions([$refArgCond]);
            self::assertTrue((new CellMatcher($r10Sheet->getCell('J1'), 'J1'))->evaluateConditional($rule), $refArgCond);
        }

            // Prime lastFormulaResultIsTextCell = true, then verify cmd|x early return resets it
            $primeRule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions(['INDIRECT("B3")']);
            self::assertTrue((new CellMatcher($r10Sheet->getCell('A4'), 'A4'))->evaluateConditional($primeRule));
            $cmdNeRule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_NOTEQUAL)
                ->setConditions(['cmd|x']);
            $cmdEqRule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions(['cmd|x']);
            self::assertFalse((new CellMatcher($r10Sheet->getCell('A1'), 'A1'))->evaluateConditional($cmdNeRule));
            self::assertFalse((new CellMatcher($r10Sheet->getCell('A8'), 'A8'))->evaluateConditional($cmdEqRule));
            $r10Spreadsheet->disconnectWorksheets();

            $edgeSpreadsheet->disconnectWorksheets();
            $this->spreadsheet->disconnectWorksheets();
            $this->spreadsheet = null;
    }

    public function testRound13IndexErrorsArrayConcatCacheClearAndXlsxOffset(): void
    {
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $mode) {
            $isArr = $mode === Calculation::RETURN_ARRAY_AS_ARRAY;
            $s = new Spreadsheet();
            $calc = Calculation::getInstance($s);
            $calc->setInstanceArrayReturnType($mode);
            $ws = $s->getActiveSheet();
            $ws->setTitle('Sheet1');
            $ws->setCellValueExplicit('A1', '#N/A', DataType::TYPE_STRING);
            $ws->setCellValueExplicit('A2', 'ok', DataType::TYPE_STRING);
            $ws->setCellValueExplicit('A5', '#VALUE!', DataType::TYPE_STRING);
            $ws->setCellValueExplicit('A6', '#DIV/0!', DataType::TYPE_STRING);
            $ws->setCellValueExplicit('A7', '#Not Yet Implemented', DataType::TYPE_STRING);
            $ws->setCellValueExplicit('B1', 'ok', DataType::TYPE_STRING);
            $ws->setCellValue('B2', 1);
            $ws->setCellValueExplicit('C1', 'hello', DataType::TYPE_STRING);
            $ws->setCellValue('C2', '=NA()');
            $ws->setCellValueExplicit('F1', '#N/A', DataType::TYPE_STRING);
            $ws->setCellValue('F2', '=NA()');
            $ws->setCellValueExplicit('M1', '#N/A', DataType::TYPE_STRING);
            $ws->setCellValue('N1', '=NA()');
            $s->addNamedRange(new NamedRange('NamedF1F2', $ws, '$F$1:$F$2'));
            $s->addNamedRange(new NamedRange('NamedF1', $ws, '$F$1'));

            $other = $s->createSheet();
            $other->setTitle('Other Sheet');
            $other->setCellValueExplicit('C1', '#N/A', DataType::TYPE_STRING);
            $s->addNamedRange(new NamedRange('GlobalS2C1', $other, "'Other Sheet'!\$C\$1"));

            $cases = [
                'P1' => ['=INDEX(B1:B2,NA(),1)="#N/A"', '#N/A'],
                'P2' => ['="x"&INDEX(B1:B2,1/0,1)', '#DIV/0!'],
                'P3' => ['=INDEX(B1:B2,"oops",1)="#VALUE!"', '#VALUE!'],
                'P4' => ['=INDEX(C1:C2,-1)="#VALUE!"', '#VALUE!'],
                'P5' => ['=INDEX(C1:C2,"bad")="#VALUE!"', '#VALUE!'],
                'P6' => ['=INDEX(C1:C2,NA())="#N/A"', '#N/A'],
                'P7' => ['=INDEX(C1:C2,1/0)="#DIV/0!"', '#DIV/0!'],
                'P8' => ['=INDEX(C1:C2,1,-1)="#VALUE!"', '#VALUE!'],
                'P9' => ['="x"&INDEX(C1:C2,-1)', '#VALUE!'],
                'P10' => ['=INDEX(INDIRECT("F1:F2"),0,1)="#N/A"', $isArr ? [[true], ['#N/A']] : true],
                'P11' => ['="x"&INDEX(INDIRECT("F1:F2"),0,1)', $isArr ? [['x#N/A'], ['#N/A']] : 'x#N/A'],
                'P12' => ['=INDEX(NamedF1F2,0,1)="#N/A"', $isArr ? [[true], ['#N/A']] : true],
                'P13' => ['=INDEX(INDIRECT("M1:N1"),1)="#N/A"', $isArr ? [[true, '#N/A']] : true],
                'P14' => ['=INDEX(NamedF1,1,1)="#N/A"', true],
                'P15' => ['={"a",1}&"#N/A"', $isArr ? [['a#N/A', '1#N/A']] : 'a#N/A'],
                'P16' => ['="#N/A"&{"a",1}', $isArr ? [['#N/Aa', '#N/A1']] : '#N/Aa'],
                'P17' => ['=INDIRECT("B1")&"#N/A"', $isArr ? [['ok#N/A']] : 'ok#N/A'],
                'P18' => ['="x"&(INDIRECT("F1")&"")', $isArr ? [['x#N/A']] : 'x#N/A'],
                'P19' => ['=IF(Z1,1/0,"#N/A")="#DIV/0!"', '#DIV/0!'],
                'P20' => ['="x"&IF(Z1,1/0,"#N/A")', '#DIV/0!'],
                'P21' => ['=OFFSET(GlobalS2C1,0,0)="#N/A"', true],
            ];
            foreach ($cases as $coord => [$formula, $expected]) {
                $ws->setCellValue($coord, $formula);
                self::assertSame($expected, $ws->getCell($coord)->getCalculatedValue(), "$formula ($mode)");
            }

            self::assertSame('#Not Yet Implemented', $calc->calculateFormula('=IFERROR(ASC("a"),"fallback")<>"x"', 'Z99', $ws->getCell('Z99')));
            self::assertSame('#Not Yet Implemented', $calc->calculateFormula('="a"&IFERROR(ASC("a"),"fallback")', 'Z98', $ws->getCell('Z98')));

            $cmChecks = [
                ['A5', 'A1:Z100', Conditional::OPERATOR_EQUAL, 'INDEX(C1:C2,-1)', false],
                ['A2', 'A1:Z100', Conditional::OPERATOR_NOTEQUAL, 'INDEX(C1:C2,-1)', false],
                ['A1', 'A1:Z100', Conditional::OPERATOR_EQUAL, 'INDEX(C1:C2,NA())', false],
                ['A6', 'A1:Z100', Conditional::OPERATOR_EQUAL, 'INDEX(B1:B2,1/0,1)', false],
                ['A1', 'A1:Z100', Conditional::OPERATOR_EQUAL, 'OFFSET(GlobalS2C1,0,0)', true],
                ['A6', 'A1:Z100', Conditional::OPERATOR_EQUAL, 'IF(Z1,1/0,"#N/A")', false],
                ['A2', 'A1:Z100', Conditional::OPERATOR_NOTEQUAL, 'IF(Z1,1/0,"#N/A")', false],
                ['A2', 'A1:Z100', Conditional::OPERATOR_NOTEQUAL, 'IFERROR(ASC("a"),"fallback")', false],
                ['A7', 'A1:Z100', Conditional::OPERATOR_EQUAL, 'IFERROR(ASC("a"),"fallback")', false],
            ];
            foreach ($cmChecks as [$cellCoord, $range, $op, $cond, $expected]) {
                $rule = (new Conditional())
                    ->setConditionType(Conditional::CONDITION_CELLIS)
                    ->setOperatorType($op)
                    ->setConditions([$cond]);
                self::assertSame($expected, (new CellMatcher($ws->getCell($cellCoord), $range))->evaluateConditional($rule), "$cond ($mode)");
            }

            // Embedded double quotes under RETURN_ARRAY_AS_ARRAY
            $ws->setCellValueExplicit('Q1', 'hello"world', DataType::TYPE_STRING);
            $ws->setCellValueExplicit('R1', 'hello"world', DataType::TYPE_STRING);
            $ws->setCellValueExplicit('Q2', '"a"b"', DataType::TYPE_STRING);
            $ws->setCellValueExplicit('R2', '"a"b"', DataType::TYPE_STRING);
            $quoteRule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions(['R1']);
            self::assertTrue((new CellMatcher($ws->getCell('Q1'), 'Q1:Q2'))->evaluateConditional($quoteRule));
            self::assertTrue((new CellMatcher($ws->getCell('Q2'), 'Q1:Q2'))->evaluateConditional($quoteRule));

            // Worksheet-specific cache clearing preserves provenance
            $ws->setCellValue('S1', '="#N/A"');
            $ws->setCellValue('T1', '=S1="#N/A"');
            $ws->setCellValue('T2', '=S1="#N/A"');
            self::assertTrue($ws->getCell('T1')->getCalculatedValue());
            $calc->clearCalculationCacheForWorksheet($ws->getTitle());
            self::assertTrue($ws->getCell('T2')->getCalculatedValue());

            // Cache disabled + early return =cmd|x clears stale cellResultIsTextCache
            $calc->disableCalculationCache();
            $ws->setCellValue('U4', '="#N/A"');
            $ws->getCell('U4')->getCalculatedValue();
            $ws->setCellValueExplicit('U4', '=cmd|x', DataType::TYPE_FORMULA);
            $ws->setCellValue('V1', '=U4="#REF!"');
            $ws->setCellValue('V2', '="x"&U4');
            self::assertSame('#REF!', $ws->getCell('V1')->getCalculatedValue());
            self::assertSame('#REF!', $ws->getCell('V2')->getCalculatedValue());
            $calc->enableCalculationCache();

            // Actual XLSX round-trip for fully qualified cross-sheet OFFSET NamedRange
            $tmpFile = File::temporaryFilename();
            (new Xlsx($s))->save($tmpFile);
            $reloaded = IOFactory::load($tmpFile);
            unlink($tmpFile);
            Calculation::getInstance($reloaded)->setInstanceArrayReturnType($mode);
            $reloadedSheet = $reloaded->getSheetByName('Sheet1');
            self::assertNotNull($reloadedSheet);
            $rtRule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions(['OFFSET(GlobalS2C1,0,0)']);
            self::assertTrue((new CellMatcher($reloadedSheet->getCell('A1'), 'A1:Z100'))->evaluateConditional($rtRule), "XLSX RT ($mode)");
            $reloaded->disconnectWorksheets();
            $s->disconnectWorksheets();
        }
    }

    public function testRound14SpillCacheRenameQualifiedDollarIndexAndMultiCellProvenance(): void
    {
        // 1. Conditional formatting must not corrupt spilled array formulas in RETURN_ARRAY_AS_ARRAY mode
        $spillBook = new Spreadsheet();
        Calculation::getInstance($spillBook)->setInstanceArrayReturnType(Calculation::RETURN_ARRAY_AS_ARRAY);
        $spillWs = $spillBook->getActiveSheet();
        $spillWs->setCellValue('A1', 1);
        $spillWs->setCellValue('B1', '=SEQUENCE(2)');
        self::assertSame([[1], [2]], $spillWs->getCell('B1')->getCalculatedValue());
        $attrsBefore = $spillWs->getCell('B1')->getFormulaAttributes();
        self::assertSame('B1:B2', $attrsBefore['ref'] ?? null);
        $spillRule = (new Conditional())
            ->setConditionType(Conditional::CONDITION_CELLIS)
            ->setOperatorType(Conditional::OPERATOR_EQUAL)
            ->setConditions(['B1']);
        self::assertTrue((new CellMatcher($spillWs->getCell('A1'), 'A1'))->evaluateConditional($spillRule));
        $attrsAfter = $spillWs->getCell('B1')->getFormulaAttributes();
        self::assertSame('B1:B2', $attrsAfter['ref'] ?? null);
        Calculation::getInstance($spillBook)->clearCalculationCache();
        self::assertSame([[1], [2]], $spillWs->getCell('B1')->getCalculatedValue());
        $spillBook->disconnectWorksheets();

        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $mode) {
            $isArr = $mode === Calculation::RETURN_ARRAY_AS_ARRAY;

            // 2. Worksheet rename cache isolation when titles contain '!'
            $renameBook = new Spreadsheet();
            Calculation::getInstance($renameBook)->setInstanceArrayReturnType($mode);
            $ops = $renameBook->getActiveSheet();
            $ops->setTitle('Ops');
            $opsEast = $renameBook->createSheet();
            $opsEast->setTitle('Ops!East');
            $opsEast->setCellValue('A1', '=7');
            $newEast = $renameBook->createSheet();
            $newEast->setTitle('New!East');
            $newEast->setCellValue('A1', '=99');
            self::assertSame(7, $opsEast->getCell('A1')->getCalculatedValue());
            $ops->setTitle('New');
            self::assertSame(99, $newEast->getCell('A1')->getCalculatedValue());
            $renameBook->disconnectWorksheets();

            // 3. Qualified OFFSET NamedRange with '$' in worksheet title + XLSX round-trip
            $usdBook = new Spreadsheet();
            Calculation::getInstance($usdBook)->setInstanceArrayReturnType($mode);
            $usdDollar = $usdBook->getActiveSheet();
            $usdDollar->setTitle('USD$');
            $usdDollar->setCellValue('C1', 7);
            $usd = $usdBook->createSheet();
            $usd->setTitle('USD');
            $usd->setCellValue('C1', 99);
            $usdBook->addNamedRange(new NamedRange('GlobalCash', $usdDollar, "'USD$'!\$C\$1"));
            $usd->setCellValue('A1', '=GlobalCash');
            $usd->setCellValue('A2', '=OFFSET(GlobalCash,0,0)');
            self::assertSame(7, $usd->getCell('A1')->getCalculatedValue());
            self::assertSame(7, $usd->getCell('A2')->getCalculatedValue());
            $tmpFile = File::temporaryFilename();
            (new Xlsx($usdBook))->save($tmpFile);
            $reloadedUsd = IOFactory::load($tmpFile);
            unlink($tmpFile);
            Calculation::getInstance($reloadedUsd)->setInstanceArrayReturnType($mode);
            $reloadedUsdSheet = $reloadedUsd->getSheetByName('USD');
            self::assertNotNull($reloadedUsdSheet);
            self::assertSame(7, $reloadedUsdSheet->getCell('A1')->getCalculatedValue());
            self::assertSame(7, $reloadedUsdSheet->getCell('A2')->getCalculatedValue());
            $reloadedUsd->disconnectWorksheets();
            $usdBook->disconnectWorksheets();

            // 4. Array & scalar non-int INDEX provenance, multi-cell IF/CHOOSE/IFERROR/IFNA & formula-cell provenance
            $book = new Spreadsheet();
            Calculation::getInstance($book)->setInstanceArrayReturnType($mode);
            $ws = $book->getActiveSheet();
            $ws->setCellValueExplicit('F1', 'ok', DataType::TYPE_STRING);
            $ws->setCellValue('F2', '=NA()');
            $ws->setCellValue('G1', 1);
            $ws->setCellValue('G2', 2);
            $ws->setCellValueExplicit('H1', '#N/A', DataType::TYPE_STRING);
            $ws->setCellValue('H2', '=NA()');
            $ws->setCellValueExplicit('I1', '#N/A', DataType::TYPE_STRING);
            $ws->setCellValueExplicit('I2', 'ok', DataType::TYPE_STRING);
            $ws->setCellValueExplicit('A1', '#N/A', DataType::TYPE_STRING);
            $ws->setCellValueExplicit('A2', 'ok', DataType::TYPE_STRING);
            $ws->setCellValueExplicit('A3', '#REF!', DataType::TYPE_STRING);
            $ws->setCellValue('B1', '=INDEX(H1:H2,0,1)');
            $ws->setCellValue('B6', '=INDEX(I1:I2,0,1)');

            $formulaCases = [
                ['=INDEX(INDEX(F1:F2,G1:G2,1)="#N/A",2,1)', '#N/A', '#N/A'],
                ['=INDEX("x"&INDEX(F1:F2,G1:G2,1),2,1)', '#N/A', '#N/A'],
                ['=INDEX("x"&INDEX(F1:F2,{1;3},1),2,1)', '#REF!', '#REF!'],
                ['=INDEX("x"&INDEX(F1:F2,{1;-1},1),2,1)', '#VALUE!', '#VALUE!'],
                ['=INDEX("ok",1.0,1)="#REF!"', '#REF!', '#REF!'],
                ['="x"&INDEX("ok",1.0,1)', '#REF!', '#REF!'],
                ['=INDEX("#N/A",1.5,1)="#REF!"', '#REF!', '#REF!'],
                ['="x"&INDEX("#N/A",1.5,1)', '#REF!', '#REF!'],
                ['=INDEX("#N/A",2^64,1)="#REF!"', '#REF!', '#REF!'],
                ['=INDEX(H1:H2,{1;2},1)="#N/A"', true, [[true], ['#N/A']]],
                ['=INDEX(H1:H2,{1;-1},1)="#VALUE!"', false, [[false], ['#VALUE!']]],
                ['=INDEX(H1:H2,{1;99},1)="#REF!"', false, [[false], ['#REF!']]],
                ['="x"&INDEX(H1:H2,{1;2},1)', 'x#N/A', [['x#N/A'], ['#N/A']]],
                ['=INDEX(H1:H2,{2;1},1)="#N/A"', '#N/A', [['#N/A'], [true]]],
                ['=IF(TRUE,H1:H2,0)="#N/A"', true, [[true], ['#N/A']]],
                ['="x"&IF(TRUE,H1:H2,0)', 'x#N/A', [['x#N/A'], ['#N/A']]],
                ['=CHOOSE(1,H1:H2,0)="#N/A"', true, [[true], ['#N/A']]],
                ['="x"&CHOOSE(1,H1:H2,0)', 'x#N/A', [['x#N/A'], ['#N/A']]],
                ['=IFERROR(NA(),H1:H2)="#N/A"', true, [[true], ['#N/A']]],
                ['=IFNA(NA(),H1:H2)="#N/A"', true, [[true], ['#N/A']]],
                ['=IFERROR({1/0,2},"#N/A")="#N/A"', true, [[true, false]]],
                ['="x"&IFERROR({1/0,2},"#N/A")', 'x#N/A', [['x#N/A', 'x2']]],
                ['=IF({TRUE;FALSE},"#N/A",NA())="#N/A"', true, [[true], ['#N/A']]],
                ['=B1="#N/A"', true, true],
                ['="x"&B1', 'x#N/A', 'x#N/A'],
                ['=B6="#N/A"', true, true],
            ];
            foreach ($formulaCases as $idx => [$formula, $expVal, $expArr]) {
                $coord = 'L' . ($idx * 4 + 1);
                $ws->setCellValue($coord, $formula);
                self::assertSame($isArr ? $expArr : $expVal, $ws->getCell($coord)->getCalculatedValue(), "$formula ($mode)");
            }
            if ($isArr) {
                foreach (['=INDEX(H1,1.5,1)="#REF!"', '="x"&INDEX(H1,1.5,1)', '=INDEX(H1,"1",1)="#REF!"', '=INDEX(H1,0.5,1)="#REF!"', '=INDEX(H1,1.0,1)="#REF!"'] as $i => $f) {
                    $ws->setCellValue('P' . ($i + 1), $f);
                    self::assertSame('#REF!', $ws->getCell('P' . ($i + 1))->getCalculatedValue(), "$f ($mode)");
                }
            }

            $mkEq = static fn (string $c): Conditional => (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions([$c]);
            $mkNe = static fn (string $c): Conditional => (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_NOTEQUAL)
                ->setConditions([$c]);
            self::assertFalse((new CellMatcher($ws->getCell('A3'), 'A3'))->evaluateConditional($mkEq('INDEX("#N/A",1.5,1)')));
            self::assertFalse((new CellMatcher($ws->getCell('A2'), 'A2'))->evaluateConditional($mkNe('INDEX("#N/A",1.5,1)')));
            self::assertTrue((new CellMatcher($ws->getCell('A1'), 'A1'))->evaluateConditional($mkEq('B1')));
            self::assertTrue((new CellMatcher($ws->getCell('A1'), 'A1'))->evaluateConditional($mkEq('INDEX(H1:H2,0,1)')));
            self::assertTrue((new CellMatcher($ws->getCell('A1'), 'A1'))->evaluateConditional($mkEq('INDEX(INDIRECT("H1:H2"),0,1)')));
            self::assertTrue((new CellMatcher($ws->getCell('A1'), 'A1'))->evaluateConditional($mkEq('INDEX(I1:I2,0,1)')));
            self::assertTrue((new CellMatcher($ws->getCell('A1'), 'A1'))->evaluateConditional($mkEq('{"","b"}&"#N/A"')));
            self::assertTrue((new CellMatcher($ws->getCell('A2'), 'A2'))->evaluateConditional($mkNe('{"","b"}&"#N/A"')));
            self::assertTrue((new CellMatcher($ws->getCell('B1'), 'B1'))->evaluateConditional($mkEq('"#N/A"')));

            // 5. Expression rules with embedded quotes & COUNTIF in both array modes
            $exprBook = new Spreadsheet();
            Calculation::getInstance($exprBook)->setInstanceArrayReturnType($mode);
            $exprWs = $exprBook->getActiveSheet();
            $exprWs->setCellValueExplicit('A1', 'hello"world', DataType::TYPE_STRING);
            $exprWs->setCellValueExplicit('C1', 'hello"world', DataType::TYPE_STRING);
            $exprWs->setCellValueExplicit('A2', '"a"b"', DataType::TYPE_STRING);
            $exprWs->setCellValueExplicit('C2', '"a"b"', DataType::TYPE_STRING);
            $exprWs->setCellValue('B1', 1);
            foreach (['A1="hello""world"', 'LEN(A1)=11', 'COUNTIF(B1,1)=1'] as $expr) {
                $cond = (new Conditional())->setConditionType(Conditional::CONDITION_EXPRESSION)->setConditions([$expr]);
                self::assertTrue((new CellMatcher($exprWs->getCell('A1'), 'A1:B1'))->evaluateConditional($cond), "$expr ($mode)");
            }
            self::assertTrue((new CellMatcher($exprWs->getCell('A1'), 'A1:A2'))->evaluateConditional($mkEq('C1')));
            self::assertTrue((new CellMatcher($exprWs->getCell('A2'), 'A1:A2'))->evaluateConditional($mkEq('C1')));
            $exprBook->disconnectWorksheets();
            $book->disconnectWorksheets();
        }
    }

    public function testRound15OverflowOuterQuotesBooleanIndexCellSelectorsAndRename(): void
    {
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $mode) {
            $isArr = $mode === Calculation::RETURN_ARRAY_AS_ARRAY;
            $book = new Spreadsheet();
            $calc = Calculation::getInstance($book);
            $calc->setInstanceArrayReturnType($mode);
            $ws = $book->getActiveSheet();
            $ws->setCellValueExplicit('A1', '"hello"', DataType::TYPE_STRING);
            $ws->setCellValueExplicit('A2', 'hello', DataType::TYPE_STRING);
            $ws->setCellValueExplicit('D1', '"a"b"', DataType::TYPE_STRING);
            $ws->setCellValueExplicit('E1', 'hello"world', DataType::TYPE_STRING);
            $ws->setCellValueExplicit('Q3', '"#N/A"', DataType::TYPE_STRING);
            $ws->setCellValueExplicit('Q4', '"0"', DataType::TYPE_STRING);
            $ws->setCellValueExplicit('F1', '#N/A', DataType::TYPE_STRING);
            $ws->setCellValue('F2', '=NA()');
            $ws->setCellValue('G1', true);
            $ws->setCellValue('G2', 1);
            $ws->setCellValue('G3', '=NA()');
            $ws->setCellValue('G4', 0);
            $ws->setCellValueExplicit('J1', '#N/A', DataType::TYPE_STRING);
            $ws->setCellValue('K1', '=NA()');
            $ws->setCellValueExplicit('M1', '#VALUE!', DataType::TYPE_STRING);

            $cases = [
                ['=A1', '"hello"', '"hello"'],
                ['=D1', '"a"b"', '"a"b"'],
                ['=E1', 'hello"world', 'hello"world'],
                ['=LEN(A1)', 7, 7],
                ['=LEN(E1)', 11, 11],
                ['=E1="hello""world"', true, true],
                ['=A1&"!"', '"hello"!', '"hello"!'],
                ['=E1&"!"', 'hello"world!', 'hello"world!'],
                ['=A1&{1;2}', '"hello"1', [['"hello"1'], ['"hello"2']]],
                ['={1;2}&A1', '1"hello"', [['1"hello"'], ['2"hello"']]],
                ['=INDEX("#N/A",2^64,1)="#REF!"', '#REF!', '#REF!'],
                ['=INDEX("#N/A",2^63,1)="#REF!"', '#REF!', '#REF!'],
                ['=INDEX(F1:F2,2^64,1)', '#REF!', '#REF!'],
                ['=INDEX(F1:F2,2^63,1)', '#REF!', '#REF!'],
                ['=INDEX(F1:F2,2^64,1)="#REF!"', '#REF!', '#REF!'],
                ['=CHOOSE(2^64,F1)', '#VALUE!', '#VALUE!'],
                ['=CHOOSE(2^63,F1)', '#VALUE!', '#VALUE!'],
                ['=INDEX(F1:F2,TRUE,1)', '#VALUE!', '#VALUE!'],
                ['=INDEX(F1:F2,TRUE,1)="#VALUE!"', '#VALUE!', '#VALUE!'],
                ['="x"&INDEX(F1:F2,TRUE,1)', '#VALUE!', '#VALUE!'],
                ['=INDEX(F1:F2,FALSE,1)="#VALUE!"', '#VALUE!', '#VALUE!'],
                ['=INDEX(F1:F2,1,TRUE)="#VALUE!"', '#VALUE!', '#VALUE!'],
                ['=INDEX(F1:F2,{TRUE;FALSE},1)="#VALUE!"', '#VALUE!', [['#VALUE!'], ['#VALUE!']]],
                ['=IF(G1,F1:F2,0)="#N/A"', true, [[true], ['#N/A']]],
                ['=CHOOSE(G2,F1:F2,0)="#N/A"', true, [[true], ['#N/A']]],
                ['=IFERROR(G3,F1:F2)="#N/A"', true, [[true], ['#N/A']]],
                ['="x"&IFERROR(G3,F1:F2)', 'x#N/A', [['x#N/A'], ['#N/A']]],
                ['=IFERROR(F2,F1:F2)="#N/A"', true, [[true], ['#N/A']]],
                ['=IFNA(G3,F1:F2)="#N/A"', true, [[true], ['#N/A']]],
                ['="x"&IFNA(G3,F1:F2)', 'x#N/A', [['x#N/A'], ['#N/A']]],
                ['=INDEX(F1:F2,G2,G4)="#N/A"', true, true],
                ['=INDEX(F1:F2,G4,G4)="#N/A"', true, [[true], ['#N/A']]],
                ['=INDEX(J1:K1,G2,G4)="#N/A"', true, [[true, '#N/A']]],
                ['=INDEX(J1:K1,G2)="#N/A"', true, [[true, '#N/A']]],
                ['=CHOOSE({1;2},F1:F2,0)="#N/A"', true, [[[[true], ['#N/A']]], [false]]],
                ['=A1=A2', false, false],
                ['=A1="""hello"""', true, true],
                ['=Q3="#N/A"', false, false],
                ['=Q3="""#N/A"""', true, true],
                ['=A1:A1=A2:A2', false, [[false]]],
                ['=A1:A1="""hello"""', true, true],
                ['={"""hello"""}="hello"', false, [[false]]],
                ['={"""hello"""}="""hello"""', true, [[true]]],
                ['={"#N/A",#N/A}="#N/A"', true, [[true, '#N/A']]],
                ['={"#N/A",#N/A}&"x"', '#N/Ax', [['#N/Ax', '#N/A']]],
                ['=CHOOSE(-(2^64),F1)', '#VALUE!', '#VALUE!'],
                ['=CHOOSE(1E308,F1)', '#VALUE!', '#VALUE!'],
                ['=INDEX(CHOOSE(1,F1:F2,0)&{1,2;3,4},2,1)', '#N/A', '#N/A'],
                ['=INDEX(CHOOSE(1,F1:F2,0)={1,2;3,4},2,1)', '#N/A', '#N/A'],
                ['=INDEX(CHOOSE(1,F1:F2,0)&{1,2;3,4},1,2)', '#N/A2', '#N/A2'],
                ['=INDEX(CHOOSE(1,F1:F2,0)={1,2;3,4},1,2)', false, false],
            ];
            foreach ($cases as $i => [$formula, $expVal, $expArr]) {
                $coord = 'Z' . ($i * 4 + 1);
                $ws->setCellValue($coord, $formula);
                self::assertSame($isArr ? $expArr : $expVal, $ws->getCell($coord)->getCalculatedValue(), "$formula ($mode)");
            }
            if ($isArr) {
                self::assertSame('"hello"', $calc->calculateFormula('=A1'));
            }
            $exprQ4 = (new Conditional())->setConditionType(Conditional::CONDITION_EXPRESSION)->setConditions(['Q4']);
            self::assertTrue((new CellMatcher($ws->getCell('Q4'), 'Q4'))->evaluateConditional($exprQ4), "Q4 ($mode)");
            $exprOuterEq = (new Conditional())->setConditionType(Conditional::CONDITION_EXPRESSION)->setConditions(['A1=A2']);
            $exprOuterLit = (new Conditional())->setConditionType(Conditional::CONDITION_EXPRESSION)->setConditions(['A1="""hello"""']);
            self::assertFalse((new CellMatcher($ws->getCell('A1'), 'A1'))->evaluateConditional($exprOuterEq), "A1=A2 expr ($mode)");
            self::assertTrue((new CellMatcher($ws->getCell('A1'), 'A1'))->evaluateConditional($exprOuterLit), "A1=\"\"\"hello\"\"\" expr ($mode)");
            $boolIdxRule = (new Conditional())
                ->setConditionType(Conditional::CONDITION_CELLIS)
                ->setOperatorType(Conditional::OPERATOR_EQUAL)
                ->setConditions(['INDEX(F1:F2,TRUE,1)']);
            self::assertFalse((new CellMatcher($ws->getCell('M1'), 'M1'))->evaluateConditional($boolIdxRule), "bool INDEX ($mode)");
            $book->disconnectWorksheets();

            // Blocked dynamic-array spills must propagate #SPILL! rather than inheriting pre-spill text metadata
            if ($isArr) {
                foreach ([true, false] as $cacheEnabled) {
                    $spillBook = new Spreadsheet();
                    $spillCalc = Calculation::getInstance($spillBook);
                    $spillCalc->setInstanceArrayReturnType($mode);
                    $spillCalc->setCalculationCacheEnabled($cacheEnabled);
                    $spillWs = $spillBook->getActiveSheet();
                    $spillWs->setCellValue('B1', 'ok');
                    $spillWs->setCellValue('B2', 1);
                    $spillWs->setCellValue('C1', '=B1:B2');
                    $spillWs->setCellValue('C2', 5);
                    $spillWs->setCellValue('D1', '=C1=0');
                    $spillWs->setCellValue('D2', '="x"&C1');
                    $spillWs->setCellValue('D3', '=C1="#SPILL!"');
                    $spillWs->setCellValue('D4', '=INDEX(C1:C2,1,1)=0');
                    self::assertSame('#SPILL!', $spillWs->getCell('C1')->getCalculatedValue());
                    self::assertSame('#SPILL!', $spillWs->getCell('D1')->getCalculatedValue());
                    self::assertSame('#SPILL!', $spillWs->getCell('D2')->getCalculatedValue());
                    self::assertSame('#SPILL!', $spillWs->getCell('D3')->getCalculatedValue());
                    self::assertSame('#SPILL!', $spillWs->getCell('D4')->getCalculatedValue());
                    $spillRule = (new Conditional())
                        ->setConditionType(Conditional::CONDITION_CELLIS)
                        ->setOperatorType(Conditional::OPERATOR_EQUAL)
                        ->setConditions(['"#SPILL!"']);
                    self::assertFalse((new CellMatcher($spillWs->getCell('C1'), 'C1'))->evaluateConditional($spillRule));
                    $spillBook->disconnectWorksheets();
                }
            }

            // Sheet-qualified INDIRECT referencing a local named range targeting another worksheet
            $scopeBook = new Spreadsheet();
            Calculation::getInstance($scopeBook)->setInstanceArrayReturnType($mode);
            $scopeSheet = $scopeBook->getActiveSheet();
            $scopeSheet->setTitle('Scope');
            $scopeSheet->setCellValue('B1', 'ok');
            $dataSheet = $scopeBook->createSheet();
            $dataSheet->setTitle('Data');
            $dataSheet->setCellValue('B1', '=NA()');
            $scopeBook->addNamedRange(new NamedRange('LocalErr', $dataSheet, '$B$1', true, $scopeSheet));
            $scopeSheet->setCellValue('D1', '=INDIRECT("Scope!LocalErr")="#N/A"');
            $scopeSheet->setCellValue('D2', '=INDIRECT("LocalErr")="#N/A"');
            self::assertSame('#N/A', $scopeSheet->getCell('D1')->getCalculatedValue(), "Scope!LocalErr ($mode)");
            self::assertSame('#N/A', $scopeSheet->getCell('D2')->getCalculatedValue(), "LocalErr ($mode)");
            $scopeBook->disconnectWorksheets();

            // Renaming worksheet Ops!A1 -> New!A1 must not corrupt Ops!A1 or New!A1 cell caches
            $renameBook = new Spreadsheet();
            $renameCalc = Calculation::getInstance($renameBook);
            $renameCalc->setInstanceArrayReturnType($mode);
            $ops = $renameBook->getActiveSheet();
            $ops->setTitle('Ops');
            $ops->setCellValue('A1', '=7');
            $newSheet = $renameBook->createSheet();
            $newSheet->setTitle('New');
            $newSheet->setCellValue('A1', '=99');
            $opsBangA1 = $renameBook->createSheet();
            $opsBangA1->setTitle('Ops!A1');
            self::assertSame(7, $ops->getCell('A1')->getCalculatedValue());
            $renameCalc->renameCalculationCacheForWorksheet('Ops', 'Ops');
            self::assertSame(7, $ops->getCell('A1')->getCalculatedValue());
            $opsBangA1->setTitle('New!A1');
            self::assertSame(99, $newSheet->getCell('A1')->getCalculatedValue(), "Ops!A1 rename ($mode)");
            $renameBook->disconnectWorksheets();
        }
    }

    public function testRound17ChooseSingleCellNestedMaskMixedMkmatrixAndFormatFloatNan(): void
    {
        self::assertSame('NAN', Calculation::formatFloatForConcat(NAN));
        self::assertSame('INF', Calculation::formatFloatForConcat(INF));
        self::assertSame('-INF', Calculation::formatFloatForConcat(-INF));

        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $mode) {
            $isArr = $mode === Calculation::RETURN_ARRAY_AS_ARRAY;
            foreach ([true, false] as $cacheEnabled) {
                $spreadsheet = new Spreadsheet();
                $calc = Calculation::getInstance($spreadsheet);
                $calc->setInstanceArrayReturnType($mode);
                $calc->setCalculationCacheEnabled($cacheEnabled);
                $sheet = $spreadsheet->getActiveSheet();
                $sheet->setCellValue('B1', 1);
                $sheet->setCellValueExplicit('F1', '#N/A', DataType::TYPE_STRING);
                $sheet->setCellValue('F2', '=NA()');
                $sheet->setCellValue('G1', '=NA()');
                $sheet->setCellValueExplicit('G2', 'ok', DataType::TYPE_STRING);

                $cases = [
                    'M1' => ['=INDEX(CHOOSE(B1,F1:F2,0)&{1,2;3,4},2,1)', '#N/A'],
                    'M4' => ['=INDEX(CHOOSE(B1,F1:F2,0)={1,2;3,4},2,1)', '#N/A'],
                    'M7' => ['=INDEX(CHOOSE(B1,F1:F2,0)&{1,2;3,4},1,2)', '#N/A2'],
                    'M10' => ['=INDEX(CHOOSE(1,{"#N/A";#N/A},0)={1,2;3,4},2,1)', '#N/A'],
                    'M13' => ['=INDEX(CHOOSE(1,{"#N/A";#N/A},0)&{1,2;3,4},2,1)', '#N/A'],
                    'M16' => ['=INDEX(CHOOSE(1,{"#N/A";#N/A},0)&{1,2;3,4},1,2)', '#N/A2'],
                    'M19' => ['=INDEX(CHOOSE(1,{#N/A;"ok"},0)&{1,2;3,4},1,1)', '#N/A'],
                    'M22' => ['=INDEX(CHOOSE(1,{#N/A;"ok"},0)&{1,2;3,4},2,1)', 'ok3'],
                    'M25' => ['=INDEX({1,2;3,4}&CHOOSE(1,{#N/A;"ok"},0),2,1)', '3ok'],
                    'M28' => ['=INDEX({1;"#N/A"}&"x",2,1)', '#N/Ax'],
                    'M31' => ['=INDEX({1;"#N/A"}={"x";"#N/A"},2,1)', true],
                    'M34' => ['=INDEX(CHOOSE({1,1},G1:G2,0)&"x",1,2)', '#N/A'],
                    'M37' => ['=INDEX(CHOOSE({1,1},G1:G2,0)={1,2},1,2)', $isArr ? [['#N/A'], [false]] : '#N/A'],
                    'M40' => ['=INDEX(IF({TRUE,TRUE},CHOOSE({1,1},G1:G2,0),0)&"x",1,2)', '#N/A'],
                    'M43' => ['=INDEX(IFERROR({#N/A,#DIV/0!},{#N/A,"ok"})&"x",1,2)', '#N/A'],
                    'M46' => ['=INDEX(IFERROR({#N/A,#DIV/0!},{#N/A,"ok"})={1,2},1,2)', $isArr ? [['#N/A', false]] : '#N/A'],
                    'M49' => ['=INDEX(IFNA({#N/A,#N/A},{#N/A,"ok"})&"x",1,2)', '#N/A'],
                    'M52' => ['=INDEX(IFNA({#N/A,#N/A},{#N/A,"ok"})={1,2},1,2)', $isArr ? [['#N/A', false]] : '#N/A'],
                    'M55' => ['=INDEX(CHOOSE({1,1},{"#N/A";#N/A},0)={1,2},1,2)', $isArr ? [[false], ['#N/A']] : false],
                    'M58' => ['=INDEX(CHOOSE({1,1},F1:F2,0),1,1)="#N/A"', $isArr ? [[true], ['#N/A']] : true],
                    'M61' => ['=INDEX(CHOOSE({1,1},F1:F2,0),1,1)&"x"', $isArr ? [['#N/Ax'], ['#N/A']] : '#N/Ax'],
                    'M64' => ['=INDEX(IFERROR({#N/A,1},{"#N/A",#N/A}),1,1)="#N/A"', $isArr ? [[true, '#N/A']] : true],
                    'M67' => ['=INDEX(IFERROR({#N/A,1},{"#N/A",#N/A}),1,1)&"x"', $isArr ? [['#N/Ax', '#N/A']] : '#N/Ax'],
                    // Round 18: CHOOSE 2D range shape preservation & mixed multi-column MKMATRIX masks
                    'M70' => ['=INDEX(CHOOSE(1,{"#N/A","#N/A";1,1},0)={1,2;3,4},2,1)', false],
                    'M73' => ['=CHOOSE(1,{"#N/A","#N/A";1,1},0)="#N/A"', $isArr ? [[true, true], [false, false]] : true],
                    'M76' => ['=CHOOSE(1,{"#N/A","#N/A";1,1},0)&"x"', $isArr ? [['#N/Ax', '#N/Ax'], ['1x', '1x']] : '#N/Ax'],
                    'M79' => ['=INDEX(CHOOSE(1,{1,1;"#N/A",#N/A},0)={1,2;3,4},2,1)', false],
                    'M82' => ['=INDEX(CHOOSE(1,{1,1;"#N/A",#N/A},0)={1,2;3,4},2,2)', '#N/A'],
                ];
                $sheet->setCellValue('H1', 1);
                $sheet->setCellValue('H2', 2);
                $sheet->setCellValue('I1', 3);
                $sheet->setCellValue('I2', 4);
                $cases['M85'] = ['=INDEX(CHOOSE(B1,H1:H2,0),2,1)', 2];
                $cases['M88'] = ['=INDEX(CHOOSE(B1,H1:H2,0)=2,2,1)', true];
                $cases['M91'] = ['=INDEX(CHOOSE(B1,H1:I1,0)&{1,2},1,2)', '32'];
                $cases['M94'] = ['=INDEX(CHOOSE(B1,H1:I2,0)={1,3;2,4},1,2)', true];
                foreach ($cases as $coord => [$formula, $expected]) {
                    $sheet->setCellValue($coord, $formula);
                    self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($mode, cache=" . ($cacheEnabled ? '1' : '0') . ')');
                }
                $spreadsheet->disconnectWorksheets();
            }
        }
    }

    public function testRound19NestedChooseKeysVectorExpansionNanAndAnchorArray(): void
    {
        // PHP 8.6-safe NAN/INF formatting across all TextData callers of formatFloatForConcat()
        self::assertSame('NANa', Concatenate::CONCATENATE(NAN, 'a'));
        self::assertSame('NANa', Concatenate::actualCONCATENATE(NAN, 'a'));
        self::assertSame('INF-NAN', Concatenate::TEXTJOIN('-', true, INF, NAN));
        self::assertSame('NAN', TextHelpers::extractString(NAN));
        self::assertSame('NAN', Format::valueToText(NAN));
        self::assertSame('INF, NAN', Text::fromArray([[INF, NAN]]));
        self::assertSame('{INF,NAN}', Text::fromArray([[INF, NAN]], 1));

        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $mode) {
            $isArr = $mode === Calculation::RETURN_ARRAY_AS_ARRAY;
            foreach ([true, false] as $cacheEnabled) {
                $spreadsheet = new Spreadsheet();
                $calc = Calculation::getInstance($spreadsheet);
                $calc->setInstanceArrayReturnType($mode);
                $calc->setCalculationCacheEnabled($cacheEnabled);
                $sheet = $spreadsheet->getActiveSheet();
                $sheet->setCellValue('B1', 1);
                $sheet->setCellValue('B2', true);
                $sheet->setCellValueExplicit('E1', '#N/A', DataType::TYPE_STRING);
                $sheet->setCellValueExplicit('F1', '#N/A', DataType::TYPE_STRING);
                $sheet->setCellValue('F2', '=NA()');
                $sheet->setCellValue('G1', '=NA()');
                $sheet->setCellValueExplicit('G2', '#N/A', DataType::TYPE_STRING);
                $sheet->setCellValue('H1', 1);
                $sheet->setCellValue('H2', 2);
                $sheet->setCellValue('I1', 1);
                $sheet->setCellValue('I2', 2);
                $sheet->setCellValue('J1', 1);
                $sheet->setCellValue('J2', 2);
                $sheet->setCellValue('K1', 10);
                $sheet->setCellValue('L1', 30);
                $sheet->setCellValue('M1', 1);
                $sheet->setCellValue('N1', 3);

                $cases = [
                    ['=INDEX(CHOOSE({1,2},H1:H2,0)=CHOOSE({1,2},J1:J2,0),1,1)', $isArr ? [[true], [true]] : true],
                    ['=INDEX(CHOOSE({1,1},H1:H2,0)=CHOOSE({1,1},I1:I2,0),1,1)', $isArr ? [[true], [true]] : true],
                    ['=INDEX(CHOOSE({1,1},H1:H2,0)=CHOOSE({1,1},{1;2},0),1,1)', $isArr ? [[true], [true]] : true],
                    ['=INDEX(CHOOSE({1,1},F1:F2,0)=CHOOSE({1,1},G1:G2,0),1,1)', $isArr ? [['#N/A'], ['#N/A']] : '#N/A'],
                    ['=INDEX(IFERROR({#N/A,1},H1:H2)=IFERROR({#N/A,1},I1:I2),1,1)', $isArr ? [[true], [true]] : true],
                    ['=INDEX(IF({TRUE,FALSE},CHOOSE(1,M1:N1,0),0),1,1)', 1],
                    ['=INDEX(CHOOSE(1,{1;2},0)&{1,2},1,2)', '12'],
                    ['=INDEX(CHOOSE(1,{1;2},0)={1,2},1,2)', false],
                    ['=OFFSET(CHOOSE(B1,K1,L1),0,0)', 10],
                    ['=OFFSET(CHOOSE(B1,F1,G1),0,0)="#N/A"', true],
                    ['=OFFSET(IF(B2,F1,G1),0,0)="#N/A"', true],
                    ['=OFFSET(INDEX(F1:F2,B1,1),0,0)="#N/A"', true],
                    ['=INDEX(CHOOSE({1},H1:H2,0),2,1)', 2],
                    ['=CHOOSE({1},H1:H2,0)=2', $isArr ? [[false], [true]] : false],
                ];
                $tag = "$mode, cache=" . ($cacheEnabled ? '1' : '0');
                foreach ([1, 2] as $pass) {
                    foreach ($cases as $idx => [$formula, $expected]) {
                        $coord = 'Z' . ($idx * 3 + 1);
                        if ($pass === 1) {
                            $sheet->setCellValue($coord, $formula);
                        }
                        self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($tag, pass=$pass)");
                    }
                    $rule = (new Conditional())
                        ->setConditionType(Conditional::CONDITION_CELLIS)
                        ->setOperatorType(Conditional::OPERATOR_EQUAL)
                        ->setConditions(['OFFSET(CHOOSE(B1,F1,G1),0,0)']);
                    self::assertTrue((new CellMatcher($sheet->getCell('E1'), 'E1'))->evaluateConditional($rule), "CellMatcher OFFSET(CHOOSE(B1)) ($tag, pass=$pass)");
                }

                if ($isArr) {
                    // Unblocked and blocked dynamic anchor arrays propagate element-wise textMask
                    $sheet->setCellValue('A10', '={"#N/A",#N/A}');
                    $sheet->setCellValue('A12', '={"#N/A"}');
                    $sheet->setCellValue('A15', '=A10#="#N/A"');
                    $sheet->setCellValue('A16', '=A10#&"x"');
                    $sheet->setCellValue('A17', '=A12#="#N/A"');
                    $sheet->setCellValue('A1', '={"#N/A",#N/A}'); // blocked by B1=1
                    $sheet->setCellValue('A5', '=A1="#SPILL!"');
                    $sheet->setCellValue('A6', '=A1#="#N/A"');
                    foreach ([1, 2] as $pass) {
                        self::assertSame([[true, '#N/A']], $sheet->getCell('A15')->getCalculatedValue(), "A10# eq ($tag, pass=$pass)");
                        self::assertSame([['#N/Ax', '#N/A']], $sheet->getCell('A16')->getCalculatedValue(), "A10# concat ($tag, pass=$pass)");
                        self::assertSame([[true]], $sheet->getCell('A17')->getCalculatedValue(), "A12# eq ($tag, pass=$pass)");
                        self::assertSame('#SPILL!', $sheet->getCell('A5')->getCalculatedValue(), "blocked A1 eq ($tag, pass=$pass)");
                        self::assertSame([[true, '#N/A']], $sheet->getCell('A6')->getCalculatedValue(), "blocked A1# eq ($tag, pass=$pass)");
                    }
                }
                $spreadsheet->disconnectWorksheets();
            }
        }
    }

    public function testRound20AnchorResizeNestedMasksSpillTypesFloatIndexAndNanDelimiter(): void
    {
        foreach ([Calculation::RETURN_ARRAY_AS_VALUE, Calculation::RETURN_ARRAY_AS_ARRAY] as $mode) {
            $isArr = $mode === Calculation::RETURN_ARRAY_AS_ARRAY;
            foreach ([true, false] as $cacheEnabled) {
                $spreadsheet = new Spreadsheet();
                $calc = Calculation::getInstance($spreadsheet);
                $calc->setInstanceArrayReturnType($mode);
                $calc->setCalculationCacheEnabled($cacheEnabled);
                $sheet = $spreadsheet->getActiveSheet();

                $sheet->setCellValueExplicit('A1', 'hello', DataType::TYPE_STRING);
                $sheet->setCellValue('A2', '="#N/A"');
                $sheet->setCellValue('A3', '={"#N/A",#N/A}');
                $sheet->setCellValueExplicit('E1', '#REF!', DataType::TYPE_STRING);
                $sheet->setCellValueExplicit('F1', '#N/A', DataType::TYPE_STRING);
                $sheet->setCellValue('F2', '=NA()');
                $sheet->setCellValue('K1', 'ok');
                $sheet->setCellValue('K2', '=NA()');
                $sheet->setCellValueExplicit('B1', 1.0, DataType::TYPE_NUMERIC);
                $sheet->setCellValue('H1', 10);
                $sheet->setCellValue('H2', 20);
                $sheet->setCellValue('I1', 1);
                $sheet->setCellValue('E4', 999);
                $sheet->setCellValue('D4', '=OFFSET(INDEX(H1:H2,B1,1),0,1)');

                $tag = "$mode, cache=" . ($cacheEnabled ? '1' : '0');
                $cases = [
                    // ANCHORARRAY non-array #REF! must not be masked as text
                    ['=A1#="#REF!"', '#REF!'],
                    ['=A1#&"x"', '#REF!'],
                    ['=A2#="#REF!"', '#REF!'],
                    ['=A3#="#REF!"', $isArr ? [[false, '#N/A']] : '#REF!'],
                    ['=A3#="#N/A"', $isArr ? [[true, '#N/A']] : '#REF!'],
                    // resizeMatricesExtend pads new rows to max($matrix1Columns, $matrix2Columns)
                    ['={1,2,3;4,5,6}&{1,2;3,4;5,6}', $isArr ? [['11', '22', '3'], ['43', '54', '6'], ['5', '6', '']] : '11'],
                    ['={1,2,3;4,5,6}={1,2;3,4;5,6}', $isArr ? [[true, true, false], [false, false, false], [false, false, true]] : true],
                    ['={1,2;3,4;5,6}={1;2}', $isArr ? [[true, false], [false, false], [false, false]] : true],
                    ['={1,2;3,4;5,6}&{1;2}', $isArr ? [['11', '21'], ['32', '42'], ['5', '6']] : '11'],
                    ['=INDEX(CHOOSE(1,{1,2;3,4;5,6},0)={1;3},1,1)', true],
                    ['=INDEX(CHOOSE(1,{1,2;3,4;5,6},0)&{1;3},1,1)', '11'],
                ];

                $row = 10;
                foreach ($cases as [$formula, $expected]) {
                    $coord = 'Z' . $row;
                    $sheet->setCellValue($coord, $formula);
                    foreach ([1, 2] as $pass) {
                        self::assertSame($expected, $sheet->getCell($coord)->getCalculatedValue(), "$formula ($tag, pass=$pass)");
                    }
                    $row += 5;
                }

                // Float-valued integer selector in INDEX preserves cell reference for OFFSET
                foreach ([1, 2] as $pass) {
                    self::assertSame(1, $sheet->getCell('D4')->getCalculatedValue(), "OFFSET(INDEX(H1:H2,1.0,1),0,1) ($tag, pass=$pass)");
                }

                // CellMatcher A1# on E1 (TYPE_STRING '#REF!') must evaluate to false
                $anchorRule = (new Conditional())
                    ->setConditionType(Conditional::CONDITION_CELLIS)
                    ->setOperatorType(Conditional::OPERATOR_EQUAL)
                    ->setConditions(['A1#']);
                self::assertFalse((new CellMatcher($sheet->getCell('E1'), 'E1'))->evaluateConditional($anchorRule), "CellMatcher A1# on E1 ($tag)");

                // Nested array textMask recursion in IF, CHOOSE, IFERROR, IFNA
                $nestedCases = [
                    ['=IF(CHOOSE({1,2},{TRUE;FALSE},FALSE),"#N/A",NA())="#N/A"', $isArr ? [[[[true], ['#N/A']], '#N/A']] : true],
                    ['=IFNA(CHOOSE({1,2},F1:F2,#N/A),NA())="#N/A"', $isArr ? [[[['#N/A'], ['#N/A']], '#N/A']] : '#N/A'],
                    ['=IFNA(CHOOSE({1,2},K1:K2,#N/A),"#N/A")="#N/A"', $isArr ? [[[[false], [true]], true]] : false],
                    ['=IFERROR(CHOOSE({1,2},K1:K2,#N/A),F1:F2)="#N/A"', $isArr ? [[[[false], [[1 => ['F' => true], 2 => ['F' => '#N/A']]]], [1 => ['F' => true], 2 => ['F' => '#N/A']]]] : false],
                    ['=CHOOSE(CHOOSE({1,2},{1;2},2),"#N/A",NA())="#N/A"', $isArr ? [[[[true], ['#N/A']], '#N/A']] : true],
                ];
                foreach ($nestedCases as $idx => [$formula, $expected]) {
                    $cell = $sheet->getCell('AA' . ($idx + 1));
                    $cell->setValue($formula);
                    foreach ([1, 2] as $pass) {
                        self::assertSame($expected, $calc->calculateCellValue($cell, true), "$formula ($tag, pass=$pass)");
                    }
                }

                // Spill materialization preserves string types for numeric strings and error-shaped text
                if ($isArr) {
                    $spillSheet = $spreadsheet->createSheet();
                    $spillSheet->setTitle('SpillTypes');
                    $spillSheet->setCellValue('A1', '={1,"10","#N/A",#N/A}');
                    $spillSheet->getCell('A1')->getCalculatedValue();
                    $spillSheet->setCellValue('A3', '=B1="10"');
                    $spillSheet->setCellValue('A4', '=INDEX(A1#,1,2)="10"');
                    $spillSheet->setCellValue('A5', '=C1="#N/A"');
                    $spillSheet->setCellValue('A6', '=INDEX(A1#,1,3)="#N/A"');
                    $spillSheet->setCellValue('A7', '=D1="#N/A"');
                    $spillSheet->setCellValue('A8', '=INDEX(A1#,1,4)="#N/A"');
                    $spillSheet->setCellValue('A9', '=B1=10');
                    self::assertSame(DataType::TYPE_STRING, $spillSheet->getCell('B1')->getDataType(), "B1 type ($tag)");
                    self::assertSame(DataType::TYPE_STRING, $spillSheet->getCell('C1')->getDataType(), "C1 type ($tag)");
                    self::assertSame(DataType::TYPE_ERROR, $spillSheet->getCell('D1')->getDataType(), "D1 type ($tag)");
                    self::assertTrue($spillSheet->getCell('A3')->getCalculatedValue(), "B1=\"10\" ($tag)");
                    self::assertTrue($spillSheet->getCell('A4')->getCalculatedValue(), "INDEX(A1#,1,2)=\"10\" ($tag)");
                    self::assertTrue($spillSheet->getCell('A5')->getCalculatedValue(), "C1=\"#N/A\" ($tag)");
                    self::assertTrue($spillSheet->getCell('A6')->getCalculatedValue(), "INDEX(A1#,1,3)=\"#N/A\" ($tag)");
                    self::assertSame('#N/A', $spillSheet->getCell('A7')->getCalculatedValue(), "D1=\"#N/A\" ($tag)");
                    self::assertSame('#N/A', $spillSheet->getCell('A8')->getCalculatedValue(), "INDEX(A1#,1,4)=\"#N/A\" ($tag)");
                    self::assertFalse($spillSheet->getCell('A9')->getCalculatedValue(), "B1=10 ($tag)");
                }

                $spreadsheet->disconnectWorksheets();
            }
        }

        // Scalar NAN delimiter in Text::split must not emit PHP 8.6 NAN-to-array warning
        self::assertSame([['a', 'b']], Text::split('aNANb', NAN)); // @phpstan-ignore argument.type (intentionally testing scalar NAN delimiter)
    }
}
