<?php

declare(strict_types=1);

namespace PhpOffice\PhpSpreadsheetTests\Functional;

use PhpOffice\PhpSpreadsheet\NamedRange;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PHPUnit\Framework\Attributes\TestWith;

class QuotedWorksheetTest extends AbstractFunctional
{
    #[TestWith(['Xls'])]
    #[TestWith(['Xlsx'])]
    #[TestWith(['Ods'])]
    public function testRoundTrip(string $format): void
    {
        $book = new Spreadsheet();
        $results = $book->getActiveSheet();
        $titles = [1 => 'Sales!A1', "O'!Brien"];
        foreach ($titles as $row => $title) {
            $sheet = $book->createSheet()->setTitle($title);
            $sheet->fromArray([[1, 2], [3, 4]]);
            $prefix = "'" . str_replace("'", "''", $title) . "'!";
            $book->addNamedRange(new NamedRange("Total_$row", $sheet, $prefix . '$B$2'));
            $results->setCellValue("A$row", "=SUM({$prefix}A1:B2)");
        }

        $reloaded = $this->writeAndReload($book, $format);
        foreach ($titles as $row => $title) {
            $cell = $reloaded->getSheet(0)->getCell("A$row");
            self::assertSame($results->getCell("A$row")->getValue(), $cell->getValue());
            self::assertSame(10, $cell->getCalculatedValue());
            self::assertSame($title, $reloaded->getDefinedName("Total_$row")?->getWorksheet()?->getTitle());
        }
        $reloaded->disconnectWorksheets();
        $book->disconnectWorksheets();
    }
}
