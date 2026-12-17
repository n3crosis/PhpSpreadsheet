<?php

declare(strict_types=1);

namespace PhpOffice\PhpSpreadsheetTests\Writer\Xlsx;

use PhpOffice\PhpSpreadsheet\Writer\Xlsx\FunctionPrefix;
use PHPUnit\Framework\Attributes\DataProvider;
use PHPUnit\Framework\TestCase;

class FunctionPrefixTest extends TestCase
{
    #[DataProvider('functionPrefixProvider')]
    public function testFunctionPrefix(string $expectedResult, string $functionString): void
    {
        $result = FunctionPrefix::addFunctionPrefix($functionString);
        self::assertSame($expectedResult, $result);
        $result = FunctionPrefix::addFunctionPrefixStripEquals("=$functionString");
        self::assertSame($expectedResult, $result);
    }

    /** @return array<string, array<int, string>> */
    public static function functionPrefixProvider(): array
    {
        return [
            'Basic Legacy Function' => ['SUM()', 'SUM()'],
            'New Function without Prefix' => ['_xlfn.ARABIC()', 'ARABIC()'],
            'New Function already Prefixed' => ['_xlfn.ARABIC()', '_xlfn.ARABIC()'],
            'New Function requiring Double-Prefix' => ['_xlfn._xlws.FILTER()', 'FILTER()'],
            'New Function requiring Double-Prefix already partially Prefixed' => ['_xlfn._xlws.FILTER()', '_xlfn.FILTER()'],
            'New Function requiring Double-Prefix already partially Prefixed #2' => ['_xlfn._xlws.FILTER()', '_xlws.FILTER()'],
            'New Function requiring Double-Prefix already Fully Prefixed' => ['_xlfn._xlws.FILTER()', '_xlfn._xlws.FILTER()'],
            'Multiple Functions' => ['_xlfn._xlws.SORT(_xlfn._xlws.FILTER(A:A, A:A<>""))', 'SORT(FILTER(A:A, A:A<>""))'],
            'DAYS/NETWORKDAYS 1' => ['_xlfn.DAYS(DATE(2023,1,1),TODAY())', 'DAYS(DATE(2023,1,1),TODAY())'],
            'DAYS/NETWORKDAYS 2' => ['_xlfn.DAYS(DATE(2023,1,1),TODAY())', '_xlfn.DAYS(DATE(2023,1,1),TODAY())'],
            'DAYS/NETWORKDAYS 3' => ['ABS(_xlfn.DAYS(DATE(2023,1,1),TODAY()))', 'ABS(DAYS(DATE(2023,1,1),TODAY()))'],
            'DAYS/NETWORKDAYS 4' => ['ABS(_xlfn.DAYS(DATE(2023,1,1),TODAY()))', 'ABS(_xlfn.DAYS(DATE(2023,1,1),TODAY()))'],
            'DAYS/NETWORKDAYS 5' => ['NETWORKDAYS(DATE(2023,1,1),TODAY(), C:C)', 'NETWORKDAYS(DATE(2023,1,1),TODAY(), C:C)'],
            'COUNTIFS reclassified as Legacy' => ['COUNTIFS()', 'COUNTIFS()'],
            'SUMIFS reclassified as Legacy' => ['SUMIFS()', 'SUMIFS()'],
            'BASE improperly classified by MS' => ['_xlfn.BASE()', 'BASE()'],
            'literal spill and escaped quote' => ['"A1# FILTER("&"a""Sheet1!A1#"&_xlfn._xlws.SORT(A1)', '"A1# FILTER("&"a""Sheet1!A1#"&SORT(A1)'],
            'quoted function-like and escaped-apostrophe sheets' => ["'FILTER('!A1+_xlfn.ANCHORARRAY('O''Brien FILTER('!\$A\$1)", "'FILTER('!A1+'O''Brien FILTER('!\$A\$1#"],
            'quoted sheet with punctuation and exclamation' => ["SUM(_xlfn.ANCHORARRAY('Sheet(1)'!A1))+_xlfn.ANCHORARRAY('Sales!Q1'!A1)", "SUM('Sheet(1)'!A1#)+'Sales!Q1'!A1#"],
            'nested and range qualified spills' => ['SUM(_xlfn.ANCHORARRAY(Sheet1!A1))+SUM(A1:_xlfn.ANCHORARRAY(Sheet1!B1))', 'SUM(Sheet1!A1#)+SUM(A1:Sheet1!B1#)'],
            'bang and implicit intersection spills' => ['SUM(_xlfn.ANCHORARRAY(!A1))+SUM(@_xlfn.ANCHORARRAY(Sheet1!B1))', 'SUM(!A1#)+SUM(@Sheet1!B1#)'],
            'quoted 3d sheet range spill' => ["SUM(_xlfn.ANCHORARRAY('Sheet 1:Sheet 2'!A1))", "SUM('Sheet 1:Sheet 2'!A1#)"],
            'external workbook spills and qualified function' => ['_xlfn.ANCHORARRAY([1]Sheet1!A1)+_xlfn.ANCHORARRAY([Book1.xlsx]Sheet1!A1)+[1]!FILTER(A1)', '[1]Sheet1!A1#+[Book1.xlsx]Sheet1!A1#+[1]!FILTER(A1)'],
            'unicode sheet spill' => ['_xlfn.ANCHORARRAY(📊!A1)', '📊!A1#'],
            'structured references and escaped bracket' => ["Table1[[#Headers],[FILTER(A1#)]]+Table1[Column']FILTER(A1#)]+Table1[Col#1]", "Table1[[#Headers],[FILTER(A1#)]]+Table1[Column']FILTER(A1#)]+Table1[Col#1]"],
            'qualified user function and name suffixes' => ['Sheet1!FILTER(A1)+MYFILTER(A1)+my.FILTER(A1)+\SORT(A1)+my?SORT(A1)', 'Sheet1!FILTER(A1)+MYFILTER(A1)+my.FILTER(A1)+\SORT(A1)+my?SORT(A1)'],
            'mixed case and whitespace normalization' => ['_xlfn._xlws.fIlTeR(A1)+SUM (A1:A3)', "fIlTeR \t(A1)+SUM (A1:A3)"],
            'reference intersection before spill' => ['SUM(MyRange (_xlfn.ANCHORARRAY(Sheet1!A1)))', 'SUM(MyRange (Sheet1!A1#))'],
            'error constants' => ['_xlfn._xlws.SORT(#REF!:_xlfn.ANCHORARRAY(A1))+Sheet1!#REF!+_xlfn.IFNA(#N/A,0)', 'SORT(#REF!:A1#)+Sheet1!#REF!+IFNA(#N/A,0)'],
            'grid boundary and invalid spill references' => ['_xlfn.ANCHORARRAY(XFD1048576)+XFE1#+A0#+A1048577#+NameA1#', 'XFD1048576#+XFE1#+A0#+A1048577#+NameA1#'],
            'semicolon separated arguments' => ['IF(A1;"Yes!";_xlfn._xlws.SORT(B1))+SUM(_xlfn._xlws.FILTER(_xlfn.ANCHORARRAY(A1));_xlfn.ANCHORARRAY(Sheet1!B1))', 'IF(A1;"Yes!";SORT(B1))+SUM(FILTER(A1#);Sheet1!B1#)'],
        ];
    }

    public function testWriterNormalizationIsIdempotent(): void
    {
        $cases = [
            'SUM(1,A1#:Sheet1!B1)' => 'SUM(1,_xlfn.ANCHORARRAY(A1):Sheet1!B1)',
            'SORT(FILTER(A1:A2,A1:A2>0))' => '_xlfn._xlws.SORT(_xlfn._xlws.FILTER(A1:A2,A1:A2>0))',
            "SUM('O''Brien'!A1#,Sheet1!B1#)" => "SUM(_xlfn.ANCHORARRAY('O''Brien'!A1),_xlfn.ANCHORARRAY(Sheet1!B1))",
        ];

        foreach ($cases as $input => $expected) {
            $firstPass = FunctionPrefix::addFunctionPrefix($input);
            self::assertSame($expected, $firstPass);
            self::assertSame($expected, FunctionPrefix::addFunctionPrefix($firstPass));
        }
    }

    public function testLegacyAliasesOnlyChangeFunctionTokens(): void
    {
        self::assertSame(
            '_xlfn.FLOOR.MATH(1,2)+CEILING(1,2)+FLOOR(1,2)+Sheet1!FLOOR.XCL(1,2)',
            FunctionPrefix::addFunctionPrefixStripEquals('=floor.ods(1,2)+Ceiling.Xcl(1,2)+FLOOR.XCL (1,2)+Sheet1!FLOOR.XCL(1,2)')
        );
        self::assertSame(
            '"CEILING.ODS( FLOOR.XCL("&_xlfn.CEILING.MATH(1,2)+FLOOR(1,2)',
            FunctionPrefix::addFunctionPrefixStripEquals('="CEILING.ODS( FLOOR.XCL("&CEILING.ODS (1,2)+FLOOR.XCL(1,2)')
        );
        self::assertSame(
            'CEILING.ODS(1,2)+FLOOR.XCL(1,2)',
            FunctionPrefix::addFunctionPrefix('CEILING.ODS(1,2)+FLOOR.XCL(1,2)')
        );
    }
}
