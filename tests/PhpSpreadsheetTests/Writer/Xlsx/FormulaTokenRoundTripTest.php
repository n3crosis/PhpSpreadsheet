<?php

declare(strict_types=1);

namespace PhpOffice\PhpSpreadsheetTests\Writer\Xlsx;

use PhpOffice\PhpSpreadsheet\Calculation\Calculation;
use PhpOffice\PhpSpreadsheet\Cell\DataType;
use PhpOffice\PhpSpreadsheet\Cell\DataValidation;
use PhpOffice\PhpSpreadsheet\Reader\Xlsx as XlsxReader;
use PhpOffice\PhpSpreadsheet\Shared\File;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Style\Conditional;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;
use PhpOffice\PhpSpreadsheetTests\Functional\AbstractFunctional;
use PHPUnit\Framework\Attributes\DataProvider;
use ZipArchive;

class FormulaTokenRoundTripTest extends AbstractFunctional
{
    public function testLiteralsAndWorksheetReferencesSurviveRoundTrip(): void
    {
        $spreadsheet = new Spreadsheet();
        $sheet = $spreadsheet->getActiveSheet();
        $sheet->setTitle('Main');
        $spreadsheet->createSheet()->setTitle('_xlfn.Data')->setCellValue('A1', 17);
        $spreadsheet->createSheet()->setTitle('FILTER(')->setCellValue('A1', 23);
        $spreadsheet->createSheet()->setTitle('Sheet(1)')->setCellValue('A1', 29);
        $formulas = [
            'A1' => '="A1#"',
            'A2' => '="FILTER("',
            'A3' => '="_xlfn._xlws.marker"',
            'A4' => '="a""Sheet1!A1#"',
            'A5' => '=_xlfn.Data!A1',
            'A6' => "='FILTER('!A1",
            'A10' => "='Sheet(1)'!A1",
        ];
        foreach ($formulas as $coordinate => $formula) {
            $sheet->setCellValue($coordinate, $formula);
        }
        $sheet->setCellValueExplicit('A7', '=FILTER(A1#)', DataType::TYPE_STRING);
        $sheet->getDataValidation('A8')->setType(DataValidation::TYPE_LIST)
            ->setFormula1('"_xlfn.Pending,_xlws.FILTER(A1#)"');
        $sheet->getDataValidation('A9')->setType(DataValidation::TYPE_CUSTOM)
            ->setFormula1('_xlfn.Data!A1>0')->setFormula2('"_xlfn.marker"');
        $reloaded = null;

        try {
            $reloaded = $this->writeAndReload($spreadsheet, 'Xlsx', null, static function (Xlsx $writer): void {
                $writer->setPreCalculateFormulas(false);
            });
            $loadedSheet = $reloaded->getActiveSheet();
            foreach ($formulas as $coordinate => $formula) {
                self::assertSame($formula, $loadedSheet->getCell($coordinate)->getValue());
            }
            self::assertSame(17, $loadedSheet->getCell('A5')->getCalculatedValue());
            self::assertSame(23, $loadedSheet->getCell('A6')->getCalculatedValue());
            self::assertSame(29, $loadedSheet->getCell('A10')->getCalculatedValue());
            self::assertSame(DataType::TYPE_STRING, $loadedSheet->getCell('A7')->getDataType());
            self::assertSame('=FILTER(A1#)', $loadedSheet->getCell('A7')->getValue());
            self::assertSame('"_xlfn.Pending,_xlws.FILTER(A1#)"', $loadedSheet->getDataValidation('A8')->getFormula1());
            self::assertSame('_xlfn.Data!A1>0', $loadedSheet->getDataValidation('A9')->getFormula1());
            self::assertSame('"_xlfn.marker"', $loadedSheet->getDataValidation('A9')->getFormula2());
        } finally {
            $reloaded?->disconnectWorksheets();
            $spreadsheet->disconnectWorksheets();
        }
    }

    public function testQuotedTitlesAndConditionalFormattingSurviveRoundTrip(): void
    {
        $spreadsheet = new Spreadsheet();
        $sheet = $spreadsheet->getActiveSheet()->setTitle('Main');
        foreach (["O'Brien", 'Sales!Q1', '_xlfn.Data'] as $title) {
            $spreadsheet->createSheet()->setTitle($title);
        }
        $sheet->setCellValue('A1', "=SUM('O''Brien'!A1#,'Sales!Q1'!A1#)");
        $sheet->getDataValidation('C1')->setType(DataValidation::TYPE_CUSTOM)
            ->setFormula1('IFNA(_xlfn.Data!A1,"_xlfn.marker")');
        $condition = new Conditional();
        $condition->setConditionType(Conditional::CONDITION_EXPRESSION)
            ->addCondition('IFNA(_xlfn.Data!A1,"_xlfn._xlws.FILTER(A1#)")');
        $sheet->getStyle('B1')->setConditionalStyles([$condition]);
        $filename = File::temporaryFilename();
        $loaded = null;

        try {
            $writer = new Xlsx($spreadsheet);
            $writer->setPreCalculateFormulas(false)->save($filename);

            $zip = new ZipArchive();
            self::assertTrue($zip->open($filename));

            try {
                $xml = $zip->getFromName('xl/worksheets/sheet1.xml');
            } finally {
                $zip->close();
            }
            self::assertIsString($xml);
            self::assertStringContainsString("<f>SUM(_xlfn.ANCHORARRAY('O''Brien'!A1),_xlfn.ANCHORARRAY('Sales!Q1'!A1))</f>", $xml);
            self::assertStringContainsString('<formula>_xlfn.IFNA(_xlfn.Data!A1,&quot;_xlfn._xlws.FILTER(A1#)&quot;)</formula>', $xml);
            self::assertStringContainsString('<formula1>_xlfn.IFNA(_xlfn.Data!A1,&quot;_xlfn.marker&quot;)</formula1>', $xml);

            $loaded = (new XlsxReader())->load($filename);
            $loadedSheet = $loaded->getActiveSheet();
            self::assertSame("=SUM(ANCHORARRAY('O''Brien'!A1),ANCHORARRAY('Sales!Q1'!A1))", $loadedSheet->getCell('A1')->getValue());
            self::assertSame($condition->getConditions(), $loadedSheet->getStyle('B1')->getConditionalStyles()[0]->getConditions());
            self::assertSame('IFNA(_xlfn.Data!A1,"_xlfn.marker")', $loadedSheet->getDataValidation('C1')->getFormula1());
        } finally {
            unlink($filename);
            $loaded?->disconnectWorksheets();
            $spreadsheet->disconnectWorksheets();
        }
    }

    /** @return array<string, array{string, string}> */
    public static function sheetPrefixes(): array
    {
        return [
            'ordinary' => ['Sheet1', 'Sheet1!'],
            'parenthesized' => ['Sheet(1)', "'Sheet(1)'!"],
        ];
    }

    #[DataProvider('sheetPrefixes')]
    public function testQualifiedSpillStaysInsideFunction(string $title, string $prefix): void
    {
        $spreadsheet = new Spreadsheet();
        $sheet = $spreadsheet->getActiveSheet();
        $sheet->setTitle($title);
        $sheet->setCellValue('A1', '={1;2}');
        $sheet->getCell('A1')->setFormulaAttributes(['t' => 'array', 'ref' => 'A1:A2']);
        $sheet->setCellValue('B1', '=SUM(' . $prefix . 'A1#)');
        $reloaded = null;

        try {
            $reloaded = $this->writeAndReload($spreadsheet, 'Xlsx', null, static function (Xlsx $writer): void {
                $writer->setPreCalculateFormulas(false);
            });
            $calculation = Calculation::getInstance($reloaded);
            $calculation->setInstanceArrayReturnType(Calculation::RETURN_ARRAY_AS_ARRAY);
            self::assertSame('=SUM(ANCHORARRAY(' . $prefix . 'A1))', $reloaded->getActiveSheet()->getCell('B1')->getValue());
            self::assertSame(3, $reloaded->getActiveSheet()->getCell('B1')->getCalculatedValue());
        } finally {
            $reloaded?->disconnectWorksheets();
            $spreadsheet->disconnectWorksheets();
        }
    }
}
