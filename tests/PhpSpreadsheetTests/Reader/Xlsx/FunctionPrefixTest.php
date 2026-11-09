<?php

declare(strict_types=1);

namespace PhpOffice\PhpSpreadsheetTests\Reader\Xlsx;

use PhpOffice\PhpSpreadsheet\Cell\DataValidation;
use PhpOffice\PhpSpreadsheet\Reader\Xlsx;
use PhpOffice\PhpSpreadsheet\Shared\File;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Style\Conditional;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx as XlsxWriter;
use PHPUnit\Framework\Attributes\DataProvider;
use PHPUnit\Framework\TestCase;
use ZipArchive;

class FunctionPrefixTest extends TestCase
{
    #[DataProvider('prefixProvider')]
    public function testOnlyFunctionPrefixesAreRemoved(string $formula, string $expected): void
    {
        self::assertSame($expected, Xlsx::replacePrefixes($formula));
    }

    /** @return array<string, array{string, string}> */
    public static function prefixProvider(): array
    {
        return [
            'function' => ['_xlfn.ARABIC("X")', 'ARABIC("X")'],
            'paired prefixes' => ['_xlfn._xlws.FILTER(A1:A2,A1:A2>0)', 'FILTER(A1:A2,A1:A2>0)'],
            'worksheet prefix alone' => ['_xlws.SORT(A1)', 'SORT(A1)'],
            'mixed case function name' => ['_xlfn._xlws.filter(A1)', 'filter(A1)'],
            'uppercase compatibility prefixes preserved' => ['_XLFN.AGGREGATE(9,6,A1:A5)+_XLFN._XLWS.PY(0,0)', '_XLFN.AGGREGATE(9,6,A1:A5)+_XLFN._XLWS.PY(0,0)'],
            'reference intersection before parenthesis' => ['SUM(_xlfn.MyRange (A1:B2))', 'SUM(_xlfn.MyRange (A1:B2))'],
            'unknown future function' => ['_xlfn.FUTURE_FUNCTION(A1)', 'FUTURE_FUNCTION(A1)'],
            'implicit intersection and unary minus' => ['-@_xlfn._xlws.FILTER(A1)', '-@FILTER(A1)'],
            'string literal and escaped quote' => ['"_xlfn._xlws.marker"&"a""_xlfn.FILTER("', '"_xlfn._xlws.marker"&"a""_xlfn.FILTER("'],
            'unquoted and quoted sheets' => ["_xlfn.Data!A1+'_xlfn.O''Brien'!A1+'_xlfn.SHEET(1)'!A1", "_xlfn.Data!A1+'_xlfn.O''Brien'!A1+'_xlfn.SHEET(1)'!A1"],
            'quoted sheet with exclamation mark' => ["'_xlfn.Sales!Q1'!A1+_xlfn.SORT(B1)", "'_xlfn.Sales!Q1'!A1+SORT(B1)"],
            'quoted and unquoted 3d sheet ranges' => ["SUM('_xlfn.SHEET(1):End'!A1)+SUM(_xlfn.Sheet1:_xlfn.Sheet2!A1)", "SUM('_xlfn.SHEET(1):End'!A1)+SUM(_xlfn.Sheet1:_xlfn.Sheet2!A1)"],
            'external workbook qualifier' => ['[1]_xlfn.Data!A1+[1]!_xlfn.FILTER(A1)', '[1]_xlfn.Data!A1+[1]!_xlfn.FILTER(A1)'],
            'defined name and qualified user function' => ['_xlfn.MyName+Sheet1!_xlfn.FILTER(A1)+my_xlfn.FILTER(A1)', '_xlfn.MyName+Sheet1!_xlfn.FILTER(A1)+my_xlfn.FILTER(A1)'],
            'structured reference and escaped bracket' => ["Table1[_xlfn.FILTER(A1)]+Table1[Column']_xlfn.FILTER(A1)]+_xlfn.SORT(A1)", "Table1[_xlfn.FILTER(A1)]+Table1[Column']_xlfn.FILTER(A1)]+SORT(A1)"],
            'error constants' => ['_xlfn._xlws.SORT({#REF!;2})+_xlfn.IFNA(#DIV/0!,0)+Sheet1!#REF!', 'SORT({#REF!;2})+IFNA(#DIV/0!,0)+Sheet1!#REF!'],
            'inline validation list' => ['"_xlfn.Pending,_xlws.Approved"', '"_xlfn.Pending,_xlws.Approved"'],
        ];
    }

    public function testImportedCellsValidationsAndConditionalFormattingPreserveTokens(): void
    {
        $filename = File::temporaryFilename();

        try {
            $spreadsheet = new Spreadsheet();
            $sheet = $spreadsheet->getActiveSheet()->setTitle('Main');
            $spreadsheet->createSheet()->setTitle('_xlfn.Data');
            $sheet->setCellValue('A1', '=1');
            $sheet->getDataValidation('B1')->setType(DataValidation::TYPE_CUSTOM)->setFormula1('1')->setFormula2('2');
            $condition = new Conditional();
            $condition->setConditionType(Conditional::CONDITION_EXPRESSION)->addCondition('3');
            $sheet->getStyle('C1')->setConditionalStyles([$condition]);

            try {
                $writer = new XlsxWriter($spreadsheet);
                $writer->setPreCalculateFormulas(false)->save($filename);
            } finally {
                $spreadsheet->disconnectWorksheets();
            }

            $rawFormula = '_xlfn.IFNA(_xlfn.Data!A1,&quot;_xlfn._xlws.marker&quot;)';
            $expected = 'IFNA(_xlfn.Data!A1,"_xlfn._xlws.marker")';
            $zip = new ZipArchive();
            self::assertTrue($zip->open($filename));

            try {
                $xml = $zip->getFromName('xl/worksheets/sheet1.xml');
                self::assertIsString($xml);
                $xml = str_replace(
                    ['<f>1</f>', '<formula1>1</formula1>', '<formula2>2</formula2>', '<formula>3</formula>'],
                    ['<f>' . $rawFormula . '</f>', '<formula1>' . $rawFormula . '</formula1>', '<formula2>' . $rawFormula . '</formula2>', '<formula>' . $rawFormula . '</formula>'],
                    $xml
                );
                self::assertTrue($zip->addFromString('xl/worksheets/sheet1.xml', $xml));
            } finally {
                $zip->close();
            }

            $reader = new Xlsx();
            $reader->setLoadSheetsOnly('Main');
            $loaded = $reader->load($filename);

            try {
                self::assertSame(['Main'], $loaded->getSheetNames());
                self::assertSame('=' . $expected, $loaded->getActiveSheet()->getCell('A1')->getValue());
                self::assertSame($expected, $loaded->getActiveSheet()->getDataValidation('B1')->getFormula1());
                self::assertSame($expected, $loaded->getActiveSheet()->getDataValidation('B1')->getFormula2());
                self::assertSame([$expected], $loaded->getActiveSheet()->getStyle('C1')->getConditionalStyles()[0]->getConditions());
            } finally {
                $loaded->disconnectWorksheets();
            }
        } finally {
            unlink($filename);
        }
    }
}
