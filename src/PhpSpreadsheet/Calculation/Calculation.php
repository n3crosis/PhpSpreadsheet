<?php

namespace PhpOffice\PhpSpreadsheet\Calculation;

use Composer\Pcre\Preg; // many pregs in this program use u modifier, which has side-effects which make it unsuitable for this
use PhpOffice\PhpSpreadsheet\Calculation\Engine\BranchPruner;
use PhpOffice\PhpSpreadsheet\Calculation\Engine\CyclicReferenceStack;
use PhpOffice\PhpSpreadsheet\Calculation\Engine\Logger;
use PhpOffice\PhpSpreadsheet\Calculation\Engine\Operands;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ExcelError;
use PhpOffice\PhpSpreadsheet\Calculation\Token\Stack;
use PhpOffice\PhpSpreadsheet\Cell\AddressRange;
use PhpOffice\PhpSpreadsheet\Cell\Cell;
use PhpOffice\PhpSpreadsheet\Cell\Coordinate;
use PhpOffice\PhpSpreadsheet\Cell\DataType;
use PhpOffice\PhpSpreadsheet\DefinedName;
use PhpOffice\PhpSpreadsheet\Exception as SpreadsheetException;
use PhpOffice\PhpSpreadsheet\NamedRange;
use PhpOffice\PhpSpreadsheet\ReferenceHelper;
use PhpOffice\PhpSpreadsheet\Shared\StringHelper;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;
use ReflectionClassConstant;
use ReflectionMethod;
use ReflectionParameter;
use Throwable;
use TypeError;

class Calculation extends CalculationLocale
{
    /** Constants                */
    /** Regular Expressions        */
    //    Numeric operand
    const CALCULATION_REGEXP_NUMBER = '[-+]?\d*\.?\d+(e[-+]?\d+)?';
    //    String operand
    const CALCULATION_REGEXP_STRING = '"(?:[^"]|"")*"';
    //    Opening bracket
    const CALCULATION_REGEXP_OPENBRACE = '\(';
    //    Function (allow for the old @ symbol that could be used to prefix a function, but we'll ignore it)
    const CALCULATION_REGEXP_FUNCTION = '@?(?:_xlfn\.)?(?:_xlws\.)?((?:__xludf\.)?[\p{L}][\p{L}\p{N}\.]*)[\s]*\(';
    //    Cell reference, with or without a sheet reference)
    const CALCULATION_REGEXP_CELLREF = '((([^\s,!&%^\/\*\+<>=:`-]{0,255})|(\'(?:[^\']|\'[^!])+?\')|(\"(?:[^\"]|\"[^!])+?\"))!)?\$?\b([a-z]{1,3})\$?(\d{1,7})(?![\w.])';
    // Used only to detect spill operator #
    const CALCULATION_REGEXP_CELLREF_SPILL = '/' . self::CALCULATION_REGEXP_CELLREF . '#/i';
    //    Cell reference (with or without a sheet reference) ensuring absolute/relative
    const CALCULATION_REGEXP_CELLREF_RELATIVE = '((([^\s\(,!&%^\/\*\+<>=:`-]{0,255})|(\'(?:[^\']|\'[^!])+?\')|(\"(?:[^\"]|\"[^!])+?\"))!)?(\$?\b[a-z]{1,3})(\$?\d{1,7})(?![\w.(])';
    const CALCULATION_REGEXP_COLUMN_RANGE = '(((([^\s\(,!&%^\/\*\+<>=:`-]{0,255})|(\'(?:[^\']|\'[^!])+?\')|(\".(?:[^\"]|\"[^!])?\"))!)?(\$?[a-z]{1,3})):(?![.*])';
    const CALCULATION_REGEXP_ROW_RANGE = '(((([^\s\(,!&%^\/\*\+<>=:`-]{0,255})|(\'(?:[^\']|\'[^!])+?\')|(\"(?:[^\"]|\"[^!])+?\"))!)?(\$?[1-9][0-9]{0,6})):(?![.*])';
    //    Cell reference (with or without a sheet reference) ensuring absolute/relative
    //    Cell ranges ensuring absolute/relative
    const CALCULATION_REGEXP_COLUMNRANGE_RELATIVE = '(\$?[a-z]{1,3}):(\$?[a-z]{1,3})';
    const CALCULATION_REGEXP_ROWRANGE_RELATIVE = '(\$?\d{1,7}):(\$?\d{1,7})';
    //    Defined Names: Named Range of cells, or Named Formulae
    const CALCULATION_REGEXP_DEFINEDNAME = '((([^\s,!&%^\/\*\+<>=-]{0,255})|(\'(?:[^\']|\'[^!])+?\')|(\"(?:[^\"]|\"[^!])+?\"))!)?([_\p{L}][_\p{L}\p{N}\.]*)';
    // Structured Reference (Fully Qualified and Unqualified)
    const CALCULATION_REGEXP_STRUCTURED_REFERENCE = '([\p{L}_\\\][\p{L}\p{N}\._]+)?(\[(?:[^\d\]+-])?)';
    //    Error
    const CALCULATION_REGEXP_ERROR = '\#[A-Z][A-Z0_\/]*[!\?]?';

    /** constants */
    const RETURN_ARRAY_AS_ERROR = 'error';
    const RETURN_ARRAY_AS_VALUE = 'value';
    const RETURN_ARRAY_AS_ARRAY = 'array';

    // https://support.microsoft.com/en-us/excel/excel-specifications-and-limits
    // specifies maximum length of formula (8192)
    const MAX_FORMULA_LENGTH = 8192;

    /** Preferable to use instance variable instanceArrayReturnType rather than this static property. */
    private static string $returnArrayAsType = self::RETURN_ARRAY_AS_VALUE;

    /** Preferable to use this instance variable rather than static returnArrayAsType */
    private ?string $instanceArrayReturnType = null;

    /**
     * Instance of this class.
     */
    private static ?Calculation $instance = null;

    /**
     * Instance of the spreadsheet this Calculation Engine is using.
     */
    private ?Spreadsheet $spreadsheet;

    /**
     * Calculation cache.
     *
     * @var mixed[]
     */
    private array $calculationCache = [];

    /**
     * Calculation cache enabled.
     */
    private bool $calculationCacheEnabled = true;

    /**
     * Maximum number of entries in the formula token cache.
     * Default 0 (disabled). Set via setFormulaTokenCacheMaxSize() to enable.
     */
    private int $formulaTokenCacheMaxSize = 0;

    /**
     * Cache of parsed formula tokens, keyed by the raw formula string.
     *
     * @var array<string, array<mixed>|bool>
     */
    private array $formulaTokenCache = [];

    private BranchPruner $branchPruner;

    protected bool $branchPruningEnabled = true;

    /**
     * List of operators that can be used within formulae
     * The true/false value indicates whether it is a binary operator or a unary operator.
     */
    private const CALCULATION_OPERATORS = [
        '+' => true, '-' => true, '*' => true, '/' => true,
        '^' => true, '&' => true, '%' => false, '~' => false,
        '>' => true, '<' => true, '=' => true, '>=' => true,
        '<=' => true, '<>' => true, '∩' => true, '∪' => true,
        ':' => true,
    ];

    /**
     * List of binary operators (those that expect two operands).
     */
    private const BINARY_OPERATORS = [
        '+' => true, '-' => true, '*' => true, '/' => true,
        '^' => true, '&' => true, '>' => true, '<' => true,
        '=' => true, '>=' => true, '<=' => true, '<>' => true,
        '∩' => true, '∪' => true, ':' => true,
    ];

    /**
     * The debug log generated by the calculation engine.
     */
    private Logger $debugLog;

    private bool $suppressFormulaErrors = false;

    private bool $lastFormulaResultIsTextCell = false;

    private bool $lastFormulaResultIsUnwrappedCell = false;

    /** @var array<int|string, mixed>|bool */
    private array|bool $lastFormulaResultTextMask = false;

    private ?Worksheet $lastFormulaResultTargetSheet = null;

    /** @var array<string, array<string, array<int|string, mixed>|bool>> */
    private array $cellResultIsTextCache = [];

    /** @var array<string, array<string, array<int|string, mixed>|bool>> */
    private array $cellAnchorTextMaskCache = [];

    private bool $processingAnchorArray = false;

    /**
     * Error message for any error that was raised/thrown by the calculation engine.
     */
    public ?string $formulaError = null;

    /**
     * An array of the nested cell references accessed by the calculation engine, used for the debug log.
     */
    private CyclicReferenceStack $cyclicReferenceStack;

    /** @var mixed[] */
    private array $cellStack = [];

    /**
     * Current iteration counter for cyclic formulae
     * If the value is 0 (or less) then cyclic formulae will throw an exception,
     * otherwise they will iterate to the limit defined here before returning a result.
     */
    private int $cyclicFormulaCounter = 1;

    private string $cyclicFormulaCell = '';

    /**
     * Number of iterations for cyclic formulae.
     */
    public int $cyclicFormulaCount = 1;

    /**
     * Excel constant string translations to their PHP equivalents
     * Constant conversion from text name/value to actual (datatyped) value.
     */
    private const EXCEL_CONSTANTS = [
        'TRUE' => true,
        'FALSE' => false,
        'NULL' => null,
    ];

    public static function keyInExcelConstants(string $key): bool
    {
        return array_key_exists($key, self::EXCEL_CONSTANTS);
    }

    public static function getExcelConstants(string $key): bool|null
    {
        return self::EXCEL_CONSTANTS[$key];
    }

    /**
     *    Internal functions used for special control purposes.
     *
     * @var array<string, array<string, array<string>|string>>
     */
    private static array $controlFunctions = [
        'MKMATRIX' => [
            'argumentCount' => '*',
            'functionCall' => [Internal\MakeMatrix::class, 'make'],
        ],
        'NAME.ERROR' => [
            'argumentCount' => '*',
            'functionCall' => [ExcelError::class, 'NAME'],
        ],
        'WILDCARDMATCH' => [
            'argumentCount' => '2',
            'functionCall' => [Internal\WildcardMatch::class, 'compare'],
        ],
    ];

    public function __construct(?Spreadsheet $spreadsheet = null)
    {
        $this->spreadsheet = $spreadsheet;
        $this->cyclicReferenceStack = new CyclicReferenceStack();
        $this->debugLog = new Logger($this->cyclicReferenceStack);
        $this->branchPruner = new BranchPruner($this->branchPruningEnabled);
    }

    /**
     * Get an instance of this class.
     *
     * @param ?Spreadsheet $spreadsheet Injected spreadsheet for working with a PhpSpreadsheet Spreadsheet object,
     *                                    or NULL to create a standalone calculation engine
     */
    public static function getInstance(?Spreadsheet $spreadsheet = null): self
    {
        if ($spreadsheet !== null) {
            return $spreadsheet->getCalculationEngine();
        }

        if (!self::$instance) {
            self::$instance = new self();
        }

        return self::$instance;
    }

    /**
     * Intended for use only via a destructor.
     *
     * @internal
     */
    public static function getInstanceOrNull(?Spreadsheet $spreadsheet = null): ?self
    {
        if ($spreadsheet !== null) {
            return $spreadsheet->getCalculationEngineOrNull();
        }

        return null;
    }

    /**
     * Flush the calculation cache for any existing instance of this class
     *        but only if a Calculation instance exists.
     */
    public function flushInstance(): void
    {
        $this->clearCalculationCache();
        $this->branchPruner->clearBranchStore();
        $this->formulaTokenCache = [];
    }

    /**
     * Get the Logger for this calculation engine instance.
     */
    public function getDebugLog(): Logger
    {
        return $this->debugLog;
    }

    /**
     * __clone implementation. Cloning should not be allowed in a Singleton!
     */
    final public function __clone()
    {
        throw new Exception('Cloning the calculation engine is not allowed!');
    }

    /**
     * Set the Array Return Type (Array or Value of first element in the array).
     *
     * @param string $returnType Array return type
     *
     * @return bool Success or failure
     */
    public static function setArrayReturnType(string $returnType): bool
    {
        if (
            ($returnType == self::RETURN_ARRAY_AS_VALUE)
            || ($returnType == self::RETURN_ARRAY_AS_ERROR)
            || ($returnType == self::RETURN_ARRAY_AS_ARRAY)
        ) {
            self::$returnArrayAsType = $returnType;

            return true;
        }

        return false;
    }

    /**
     * Return the Array Return Type (Array or Value of first element in the array).
     *
     * @return string $returnType Array return type
     */
    public static function getArrayReturnType(): string
    {
        return self::$returnArrayAsType;
    }

    /**
     * Set the Instance Array Return Type (Array or Value of first element in the array).
     *
     * @param string $returnType Array return type
     *
     * @return bool Success or failure
     */
    public function setInstanceArrayReturnType(string $returnType): bool
    {
        if (
            ($returnType == self::RETURN_ARRAY_AS_VALUE)
            || ($returnType == self::RETURN_ARRAY_AS_ERROR)
            || ($returnType == self::RETURN_ARRAY_AS_ARRAY)
        ) {
            $this->instanceArrayReturnType = $returnType;

            return true;
        }

        return false;
    }

    /**
     * Return the Array Return Type (Array or Value of first element in the array).
     *
     * @return string $returnType Array return type for instance if non-null, otherwise static property
     */
    public function getInstanceArrayReturnType(): string
    {
        return $this->instanceArrayReturnType ?? self::$returnArrayAsType;
    }

    /**
     * Is calculation caching enabled?
     */
    public function getCalculationCacheEnabled(): bool
    {
        return $this->calculationCacheEnabled;
    }

    /**
     * Enable/disable calculation cache.
     */
    public function setCalculationCacheEnabled(bool $calculationCacheEnabled): self
    {
        $this->calculationCacheEnabled = $calculationCacheEnabled;
        $this->clearCalculationCache();

        return $this;
    }

    /**
     * Enable calculation cache.
     */
    public function enableCalculationCache(): void
    {
        $this->setCalculationCacheEnabled(true);
    }

    /**
     * Disable calculation cache.
     */
    public function disableCalculationCache(): void
    {
        $this->setCalculationCacheEnabled(false);
    }

    /**
     * Clear calculation cache.
     */
    public function clearCalculationCache(): void
    {
        $this->calculationCache = [];
        $this->cellResultIsTextCache = [];
        $this->cellAnchorTextMaskCache = [];
    }

    /**
     * Clear the formula token cache.
     */
    public function clearFormulaTokenCache(): void
    {
        $this->formulaTokenCache = [];
    }

    /**
     * Get the current number of entries in the formula token cache.
     */
    public function getFormulaTokenCacheSize(): int
    {
        return count($this->formulaTokenCache);
    }

    /**
     * Set the maximum number of entries in the formula token cache.
     * Set to 0 to disable caching (default), or a positive integer to enable.
     */
    public function setFormulaTokenCacheMaxSize(int $size): self
    {
        $this->formulaTokenCacheMaxSize = max(0, $size);
        if ($this->formulaTokenCacheMaxSize === 0) {
            $this->formulaTokenCache = [];
        }

        return $this;
    }

    /**
     * Get the maximum number of entries allowed in the formula token cache.
     */
    public function getFormulaTokenCacheMaxSize(): int
    {
        return $this->formulaTokenCacheMaxSize;
    }

    /**
     * Clear calculation cache for a specified worksheet.
     */
    public function clearCalculationCacheForWorksheet(string $worksheetName): void
    {
        foreach (array_keys($this->calculationCache) as $cacheKey) {
            $lastBang = strrpos($cacheKey, '!');
            if ($lastBang !== false && substr($cacheKey, 0, $lastBang) === $worksheetName) {
                unset($this->calculationCache[$cacheKey]);
            }
        }
        unset($this->cellResultIsTextCache[$worksheetName], $this->cellAnchorTextMaskCache[$worksheetName]);
    }

    /**
     * Rename calculation cache for a specified worksheet.
     */
    public function renameCalculationCacheForWorksheet(string $fromWorksheetName, string $toWorksheetName): void
    {
        if ($fromWorksheetName === $toWorksheetName) {
            return;
        }
        foreach (array_keys($this->calculationCache) as $cacheKey) {
            $lastBang = strrpos($cacheKey, '!');
            if ($lastBang !== false && substr($cacheKey, 0, $lastBang) === $fromWorksheetName) {
                $this->calculationCache[$toWorksheetName . substr($cacheKey, $lastBang)] = $this->calculationCache[$cacheKey];
                unset($this->calculationCache[$cacheKey]);
            }
        }
        if (isset($this->cellResultIsTextCache[$fromWorksheetName])) {
            $this->cellResultIsTextCache[$toWorksheetName] = $this->cellResultIsTextCache[$fromWorksheetName];
            unset($this->cellResultIsTextCache[$fromWorksheetName]);
        }
        if (isset($this->cellAnchorTextMaskCache[$fromWorksheetName])) {
            $this->cellAnchorTextMaskCache[$toWorksheetName] = $this->cellAnchorTextMaskCache[$fromWorksheetName];
            unset($this->cellAnchorTextMaskCache[$fromWorksheetName]);
        }
    }

    public function getBranchPruningEnabled(): bool
    {
        return $this->branchPruningEnabled;
    }

    public function setBranchPruningEnabled(mixed $enabled): self
    {
        $this->branchPruningEnabled = (bool) $enabled;
        $this->branchPruner = new BranchPruner($this->branchPruningEnabled);

        return $this;
    }

    public function enableBranchPruning(): void
    {
        $this->setBranchPruningEnabled(true);
    }

    public function disableBranchPruning(): void
    {
        $this->setBranchPruningEnabled(false);
    }

    /**
     * Wrap string values in quotes.
     */
    public static function wrapResult(mixed $value): mixed
    {
        if (is_string($value)) {
            //    Error values cannot be "wrapped"
            if (Preg::isMatch('/^' . self::CALCULATION_REGEXP_ERROR . '$/i', $value, $match)) {
                //    Return Excel errors "as is"
                return $value;
            }

            //    Return strings wrapped in quotes
            return self::FORMULA_STRING_QUOTE . $value . self::FORMULA_STRING_QUOTE;
        } elseif ((is_float($value)) && ((is_nan($value)) || (is_infinite($value)))) {
            //    Convert numeric errors to NaN error
            return ExcelError::NAN();
        }

        return $value;
    }

    /**
     * In array mode a single-cell reference reaches the function as a plain value.
     * Functions that ignore text from cells but reject typed text need it back as [row][column].
     *
     * @param mixed[] $arg
     */
    private function restoreCellReferenceShape(string $functionName, int $argIndex, array $arg, mixed $value): mixed
    {
        $shouldRestore = in_array($functionName, ['MAX', 'MIN', 'SUM'], true)
            || match ($functionName) {
                'COUNTBLANK', 'COUNTIF' => $argIndex === 0,
                'SUMIF', 'AVERAGEIF' => $argIndex === 0 || $argIndex === 2,
                'COUNTIFS' => $argIndex % 2 === 0,
                'SUMIFS', 'AVERAGEIFS', 'MAXIFS', 'MINIFS' => $argIndex === 0 || $argIndex % 2 === 1,
                default => false,
            };
        if (
            $arg['type'] !== 'Cell Value'
            || is_array($value)
            || !is_string($arg['reference'])
            || $this->getInstanceArrayReturnType() !== self::RETURN_ARRAY_AS_ARRAY
            || !$shouldRestore
        ) {
            return $value;
        }
        [, $coordinate] = Worksheet::extractSheetTitle($arg['reference'], true, true);
        [$column, $row] = Coordinate::coordinateFromString(str_replace('$', '', (string) $coordinate));

        return [(int) $row => [$column => $value]];
    }

    /**
     * Remove quotes used as a wrapper to identify string values.
     */
    public static function unwrapResult(mixed $value): mixed
    {
        if (is_string($value)) {
            if ((isset($value[0])) && ($value[0] == self::FORMULA_STRING_QUOTE) && (substr($value, -1) == self::FORMULA_STRING_QUOTE)) {
                return substr($value, 1, -1);
            }
            //    Convert numeric errors to NAN error
        } elseif ((is_float($value)) && ((is_nan($value)) || (is_infinite($value)))) {
            return ExcelError::NAN();
        }

        return $value;
    }

    /**
     * Calculate cell value (using formula from a cell ID)
     * Retained for backward compatibility.
     *
     * @param ?Cell $cell Cell to calculate
     */
    public function calculate(?Cell $cell = null): mixed
    {
        try {
            return $this->calculateCellValue($cell);
        } catch (\Exception $e) {
            throw new Exception($e->getMessage());
        }
    }

    /**
     * Calculate the value of a cell formula.
     *
     * @param ?Cell $cell Cell to calculate
     * @param bool $resetLog Flag indicating whether the debug log should be reset or not
     */
    public function calculateCellValue(?Cell $cell = null, bool $resetLog = true): mixed
    {
        if ($cell === null) {
            return null;
        }

        if ($resetLog) {
            //    Initialise the logging settings if requested
            $this->formulaError = null;
            $this->debugLog->clearLog();
            $this->cyclicReferenceStack->clear();
            $this->cyclicFormulaCounter = 1;
        }

        //    Execute the calculation for the cell formula
        $this->cellStack[] = [
            'sheet' => $cell->getWorksheet()->getTitle(),
            'cell' => $cell->getCoordinate(),
        ];

        $cellAddressAttempted = false;
        $cellAddress = null;

        try {
            $value = $cell->getValue();
            $result = self::unwrapResult($this->calculateFormulaValue($value, $cell->getCoordinate(), $cell)); //* @phpstan-ignore argument.type ($value can be mixed not string)
            if ($this->spreadsheet === null) {
                throw new Exception('null spreadsheet in calculateCellValue');
            }
            $cellAddressAttempted = true;
            $cellAddress = array_pop($this->cellStack);
            if ($cellAddress === null) {
                throw new Exception('null cellAddress in calculateCellValue');
            }
            /** @var array{sheet: string, cell: string} $cellAddress */
            $testSheet = $this->spreadsheet->getSheetByName($cellAddress['sheet']);
            if ($testSheet === null) {
                throw new Exception('worksheet not found in calculateCellValue');
            }
            $testSheet->getCell($cellAddress['cell']);
        } catch (\Exception $e) {
            if (!$cellAddressAttempted) {
                $cellAddress = array_pop($this->cellStack);
            }
            if ($this->spreadsheet !== null && is_array($cellAddress) && array_key_exists('sheet', $cellAddress)) {
                $sheetName = $cellAddress['sheet'];
                $testSheet = is_string($sheetName) ? $this->spreadsheet->getSheetByName($sheetName) : null;
                if ($testSheet !== null && array_key_exists('cell', $cellAddress)) {
                    /** @var array{cell: string} $cellAddress */
                    $testSheet->getCell($cellAddress['cell']);
                }
            }

            throw new Exception($e->getMessage(), $e->getCode(), $e);
        }

        if (is_array($result) && $this->getInstanceArrayReturnType() !== self::RETURN_ARRAY_AS_ARRAY) {
            $testResult = Functions::flattenArray($result);
            if ($this->getInstanceArrayReturnType() == self::RETURN_ARRAY_AS_ERROR) {
                return ExcelError::VALUE();
            }
            $result = array_shift($testResult);
        }

        if ($result === null && $cell->getWorksheet()->getSheetView()->getShowZeros()) {
            return 0;
        } elseif ((is_float($result)) && ((is_nan($result)) || (is_infinite($result)))) {
            return ExcelError::NAN();
        }

        return $result;
    }

    /**
     * Validate and parse a formula string.
     *
     * @param string $formula Formula to parse
     *
     * @return array<mixed>|bool
     */
    public function parseFormula(string $formula): array|bool
    {
        // Check the formula token cache first (only when caching is enabled)
        if ($this->formulaTokenCacheMaxSize > 0 && isset($this->formulaTokenCache[$formula])) {
            return $this->formulaTokenCache[$formula];
        }

        $originalFormula = $formula;
        //    Basic validation that this is indeed a formula
        //    We return an empty array if not
        $formula = trim($formula);
        if ((!isset($formula[0])) || ($formula[0] != '=')) {
            return [];
        }
        $formula = ltrim(substr($formula, 1));
        if (!isset($formula[0])) {
            return [];
        }

        //    Parse the formula and return the token stack
        $result = $this->internalParseFormula($formula);

        // Cache the result when caching is enabled (clear cache if it exceeds the maximum size)
        if ($this->formulaTokenCacheMaxSize > 0) {
            // Phpstan says if condition is always false,
            // but coverage report says next statement is covered.
            if (count($this->formulaTokenCache) >= $this->formulaTokenCacheMaxSize) {
                $this->formulaTokenCache = [];
            }
            // Cache key is the original formula string (before ANCHORARRAY transformation)
            // to ensure consistent lookup regardless of internal transformations.
            $this->formulaTokenCache[$originalFormula] = $result;
        }

        return $result;
    }

    /**
     * Calculate the value of a formula.
     *
     * @param string $formula Formula to parse
     * @param ?string $cellID Address of the cell to calculate
     * @param ?Cell $cell Cell to calculate
     */
    public function calculateFormula(string $formula, ?string $cellID = null, ?Cell $cell = null): mixed
    {
        //    Initialise the logging settings
        $this->formulaError = null;
        $this->debugLog->clearLog();
        $this->cyclicReferenceStack->clear();

        $resetCache = $this->getCalculationCacheEnabled();
        if ($this->spreadsheet !== null && $cellID === null && $cell === null) {
            $cellID = 'A1';
            $cell = $this->spreadsheet->getActiveSheet()->getCell($cellID);
        } else {
            //    Disable calculation cacheing because it only applies to cell calculations, not straight formulae
            //    But don't actually flush any cache
            $this->calculationCacheEnabled = false;
        }

        //    Execute the calculation
        try {
            $result = self::unwrapResult($this->calculateFormulaValue($formula, $cellID, $cell));
        } catch (\Exception $e) {
            throw new Exception($e->getMessage());
        }

        if ($this->spreadsheet === null) {
            //    Reset calculation cacheing to its previous state
            $this->calculationCacheEnabled = $resetCache;
        }

        return $result;
    }

    public function getValueFromCache(string $cellReference, mixed &$cellValue): bool
    {
        $this->debugLog->writeDebugLog('Testing cache value for cell %s', $cellReference);
        // Is calculation cacheing enabled?
        // If so, is the required value present in calculation cache?
        if (($this->calculationCacheEnabled) && (isset($this->calculationCache[$cellReference]))) {
            $this->debugLog->writeDebugLog('Retrieving value for cell %s from cache', $cellReference);
            // Return the cached result

            $cellValue = $this->calculationCache[$cellReference];

            return true;
        }

        return false;
    }

    public function saveValueToCache(string $cellReference, mixed $cellValue): void
    {
        if ($this->calculationCacheEnabled) {
            $this->calculationCache[$cellReference] = $cellValue;
        }
    }

    /**
     * Parse a cell formula and calculate its value.
     *
     * @param string $formula The formula to parse and calculate
     * @param ?string $cellID The ID (e.g. A3) of the cell that we are calculating
     * @param ?Cell $cell Cell to calculate
     * @param bool $ignoreQuotePrefix If set to true, evaluate the formula even if the referenced cell is quote prefixed
     */
    public function calculateFormulaValue(string $formula, ?string $cellID = null, ?Cell $cell = null, bool $ignoreQuotePrefix = false): mixed
    {
        $this->lastFormulaResultIsTextCell = false;
        $this->lastFormulaResultIsUnwrappedCell = false;
        $this->lastFormulaResultTextMask = false;
        $this->lastFormulaResultTargetSheet = null;
        $cellValue = null;
        $pCellParent = ($cell !== null) ? $cell->getWorksheet() : null;
        $wsTitle = ($pCellParent !== null) ? $pCellParent->getTitle() : "\x00Wrk";
        $upperCellID = ($cellID !== null) ? strtoupper($cellID) : null;

        //  Quote-Prefixed cell values cannot be formulae, but are treated as strings
        if ($cell !== null && $ignoreQuotePrefix === false && $cell->getStyle()->getQuotePrefix() === true) {
            if ($upperCellID !== null) {
                unset($this->cellResultIsTextCache[$wsTitle][$upperCellID], $this->cellAnchorTextMaskCache[$wsTitle][$upperCellID]);
            }

            return self::wrapResult((string) $formula);
        }

        // https://www.reddit.com/r/excel/comments/chr41y/cmd_formula_stopped_working_since_last_update/
        if (preg_match('/^=\s*cmd\s*\|/miu', $formula) !== 0) {
            if ($upperCellID !== null) {
                unset($this->cellResultIsTextCache[$wsTitle][$upperCellID], $this->cellAnchorTextMaskCache[$wsTitle][$upperCellID]);
            }

            return ExcelError::REF(); // returns #BLOCKED in newer versions
        }

        //    Basic validation that this is indeed a formula
        //    We simply return the cell value if not
        $formula = trim($formula);
        if ($formula === '' || $formula[0] !== '=') {
            if ($upperCellID !== null) {
                unset($this->cellResultIsTextCache[$wsTitle][$upperCellID], $this->cellAnchorTextMaskCache[$wsTitle][$upperCellID]);
            }

            return self::wrapResult($formula);
        }
        $formula = ltrim(substr($formula, 1));
        if (!isset($formula[0])) {
            if ($upperCellID !== null) {
                unset($this->cellResultIsTextCache[$wsTitle][$upperCellID], $this->cellAnchorTextMaskCache[$wsTitle][$upperCellID]);
            }

            return self::wrapResult($formula);
        }

        $wsCellReference = $wsTitle . '!' . $cellID;

        if (($cellID !== null) && ($this->getValueFromCache($wsCellReference, $cellValue))) {
            $cachedMask = $this->cellResultIsTextCache[$wsTitle][$upperCellID] ?? false;
            $this->lastFormulaResultTextMask = $cachedMask;
            $this->lastFormulaResultIsTextCell = self::isFirstElementTrueTextMask($cachedMask);

            return $cellValue;
        }
        if ($upperCellID !== null) {
            unset($this->cellResultIsTextCache[$wsTitle][$upperCellID], $this->cellAnchorTextMaskCache[$wsTitle][$upperCellID]);
        }
        $this->debugLog->writeDebugLog('Evaluating formula for cell %s', $wsCellReference);

        if (($wsTitle[0] !== "\x00") && ($this->cyclicReferenceStack->onStack($wsCellReference))) {
            if ($this->cyclicFormulaCount <= 0) {
                $this->cyclicFormulaCell = '';

                return $this->raiseFormulaError('Cyclic Reference in Formula');
            } elseif ($this->cyclicFormulaCell === $wsCellReference) {
                ++$this->cyclicFormulaCounter;
                if ($this->cyclicFormulaCounter >= $this->cyclicFormulaCount) {
                    $this->cyclicFormulaCell = '';

                    return $cellValue;
                }
            } elseif ($this->cyclicFormulaCell == '') {
                if ($this->cyclicFormulaCounter >= $this->cyclicFormulaCount) {
                    return $cellValue;
                }
                $this->cyclicFormulaCell = $wsCellReference;
            }
        }

        $this->debugLog->writeDebugLog('Formula for cell %s is %s', $wsCellReference, $formula);
        //    Parse the formula onto the token stack and calculate the value
        $this->cyclicReferenceStack->push($wsCellReference);

        try {
            $cellValue = $this->processTokenStack($this->internalParseFormula($formula, $cell), $cellID, $cell);
        } finally {
            $this->cyclicReferenceStack->pop();
        }

        // Save to calculation cache
        if ($cellID !== null) {
            $this->saveValueToCache($wsCellReference, $cellValue);
            $upperSavedId = strtoupper($cellID);
            $this->cellResultIsTextCache[$wsTitle][$upperSavedId] = $this->lastFormulaResultTextMask;
            $this->cellAnchorTextMaskCache[$wsTitle][$upperSavedId] = $this->lastFormulaResultTextMask;
        }

        //    Return the calculated value
        return $cellValue;
    }

    /**
     * @deprecated 5.11.0 use calculateFormulaValue
     */
    public function _calculateFormulaValue(string $formula, ?string $cellID = null, ?Cell $cell = null, bool $ignoreQuotePrefix = false): mixed // phpcs:ignore
    {
        return $this->calculateFormulaValue($formula, $cellID, $cell, $ignoreQuotePrefix);
    }

    /**
     * Ensure that paired matrix operands are both matrices and of the same size.
     *
     * @param mixed $operand1 First matrix operand
     *
     * @param-out mixed[] $operand1
     *
     * @param mixed $operand2 Second matrix operand
     *
     * @param-out mixed[] $operand2
     *
     * @param int $resize Flag indicating whether the matrices should be resized to match
     *                                        and (if so), whether the smaller dimension should grow or the
     *                                        larger should shrink.
     *                                            0 = no resize
     *                                            1 = shrink to fit
     *                                            2 = extend to fit
     *
     * @return mixed[]
     */
    public static function checkMatrixOperands(mixed &$operand1, mixed &$operand2, int $resize = 1): array
    {
        //    Examine each of the two operands, and turn them into an array if they aren't one already
        //    Note that this function should only be called if one or both of the operand is already an array
        if (!is_array($operand1)) {
            if (is_array($operand2)) {
                [$matrixRows, $matrixColumns] = self::getMatrixDimensions($operand2);
                $operand1 = array_fill(0, $matrixRows, array_fill(0, $matrixColumns, $operand1));
                $resize = 0;
            } else {
                $operand1 = [$operand1];
                $operand2 = [$operand2];
            }
        } elseif (!is_array($operand2)) {
            [$matrixRows, $matrixColumns] = self::getMatrixDimensions($operand1);
            $operand2 = array_fill(0, $matrixRows, array_fill(0, $matrixColumns, $operand2));
            $resize = 0;
        }

        [$matrix1Rows, $matrix1Columns] = self::getMatrixDimensions($operand1);
        [$matrix2Rows, $matrix2Columns] = self::getMatrixDimensions($operand2);
        if ($resize === 3) {
            $resize = 2;
        } elseif (($matrix1Rows == $matrix2Columns) && ($matrix2Rows == $matrix1Columns)) {
            $resize = 1;
        }

        if ($resize == 2) {
            //    Given two matrices of (potentially) unequal size, convert the smaller in each dimension to match the larger
            self::resizeMatricesExtend($operand1, $operand2, $matrix1Rows, $matrix1Columns, $matrix2Rows, $matrix2Columns);
        } elseif ($resize == 1) {
            //    Given two matrices of (potentially) unequal size, convert the larger in each dimension to match the smaller
            /** @var mixed[][] $operand1 */
            /** @var mixed[][] $operand2 */
            self::resizeMatricesShrink($operand1, $operand2, $matrix1Rows, $matrix1Columns, $matrix2Rows, $matrix2Columns);
        }
        [$matrix1Rows, $matrix1Columns] = self::getMatrixDimensions($operand1);
        [$matrix2Rows, $matrix2Columns] = self::getMatrixDimensions($operand2);

        return [$matrix1Rows, $matrix1Columns, $matrix2Rows, $matrix2Columns];
    }

    /**
     * Read the dimensions of a matrix, and re-index it with straight numeric keys starting from row 0, column 0.
     *
     * @param mixed[] $matrix matrix operand
     *
     * @return int[] An array comprising the number of rows, and number of columns
     */
    public static function getMatrixDimensions(array &$matrix): array
    {
        $matrixRows = count($matrix);
        $matrixColumns = 0;
        foreach ($matrix as $rowKey => $rowValue) {
            if (!is_array($rowValue)) {
                $matrix[$rowKey] = [$rowValue];
                $matrixColumns = max(1, $matrixColumns);
            } else {
                $matrix[$rowKey] = array_values($rowValue);
                $matrixColumns = max(count($rowValue), $matrixColumns);
            }
        }
        $matrix = array_values($matrix);

        return [$matrixRows, $matrixColumns];
    }

    /**
     * Ensure that paired matrix operands are both matrices of the same size.
     *
     * @param mixed[][] $matrix1 First matrix operand
     * @param mixed[][] $matrix2 Second matrix operand
     * @param int $matrix1Rows Row size of first matrix operand
     * @param int $matrix1Columns Column size of first matrix operand
     * @param int $matrix2Rows Row size of second matrix operand
     * @param int $matrix2Columns Column size of second matrix operand
     */
    private static function resizeMatricesShrink(array &$matrix1, array &$matrix2, int $matrix1Rows, int $matrix1Columns, int $matrix2Rows, int $matrix2Columns): void
    {
        if (($matrix2Columns < $matrix1Columns) || ($matrix2Rows < $matrix1Rows)) {
            if ($matrix2Rows < $matrix1Rows) {
                for ($i = $matrix2Rows; $i < $matrix1Rows; ++$i) {
                    unset($matrix1[$i]);
                }
            }
            if ($matrix2Columns < $matrix1Columns) {
                for ($i = 0; $i < $matrix1Rows; ++$i) {
                    for ($j = $matrix2Columns; $j < $matrix1Columns; ++$j) {
                        unset($matrix1[$i][$j]);
                    }
                }
            }
        }

        if (($matrix1Columns < $matrix2Columns) || ($matrix1Rows < $matrix2Rows)) {
            if ($matrix1Rows < $matrix2Rows) {
                for ($i = $matrix1Rows; $i < $matrix2Rows; ++$i) {
                    unset($matrix2[$i]);
                }
            }
            if ($matrix1Columns < $matrix2Columns) {
                for ($i = 0; $i < $matrix2Rows; ++$i) {
                    for ($j = $matrix1Columns; $j < $matrix2Columns; ++$j) {
                        unset($matrix2[$i][$j]);
                    }
                }
            }
        }
    }

    /**
     * Ensure that paired matrix operands are both matrices of the same size.
     *
     * @param mixed[] $matrix1 First matrix operand
     * @param mixed[] $matrix2 Second matrix operand
     * @param int $matrix1Rows Row size of first matrix operand
     * @param int $matrix1Columns Column size of first matrix operand
     * @param int $matrix2Rows Row size of second matrix operand
     * @param int $matrix2Columns Column size of second matrix operand
     */
    private static function resizeMatricesExtend(array &$matrix1, array &$matrix2, int $matrix1Rows, int $matrix1Columns, int $matrix2Rows, int $matrix2Columns): void
    {
        $maxColumns = max($matrix1Columns, $matrix2Columns);
        if (($matrix2Columns < $matrix1Columns) || ($matrix2Rows < $matrix1Rows)) {
            if ($matrix2Columns < $matrix1Columns) {
                for ($i = 0; $i < $matrix2Rows; ++$i) {
                    /** @var mixed[][] $matrix2 */
                    $x = ($matrix2Columns === 1) ? $matrix2[$i][0] : null;
                    for ($j = $matrix2Columns; $j < $matrix1Columns; ++$j) {
                        $matrix2[$i][$j] = $x;
                    }
                }
            }
            if ($matrix2Rows < $matrix1Rows) {
                $x = ($matrix2Rows === 1) ? $matrix2[0] : array_fill(0, $maxColumns, null);
                for ($i = $matrix2Rows; $i < $matrix1Rows; ++$i) {
                    $matrix2[$i] = $x;
                }
            }
        }

        if (($matrix1Columns < $matrix2Columns) || ($matrix1Rows < $matrix2Rows)) {
            if ($matrix1Columns < $matrix2Columns) {
                for ($i = 0; $i < $matrix1Rows; ++$i) {
                    /** @var mixed[][] $matrix1 */
                    $x = ($matrix1Columns === 1) ? $matrix1[$i][0] : null;
                    for ($j = $matrix1Columns; $j < $matrix2Columns; ++$j) {
                        $matrix1[$i][$j] = $x;
                    }
                }
            }
            if ($matrix1Rows < $matrix2Rows) {
                $x = ($matrix1Rows === 1) ? $matrix1[0] : array_fill(0, $maxColumns, null);
                for ($i = $matrix1Rows; $i < $matrix2Rows; ++$i) {
                    $matrix1[$i] = $x;
                }
            }
        }
    }

    /**
     * Format details of an operand for display in the log (based on operand type).
     *
     * @param mixed $value First matrix operand
     */
    private function showValue(mixed $value): mixed
    {
        if ($this->debugLog->getWriteDebugLog()) {
            $testArray = Functions::flattenArray($value);
            if (count($testArray) == 1) {
                $value = array_pop($testArray);
            }

            if (is_array($value)) {
                $returnMatrix = [];
                $pad = $rpad = ', ';
                foreach ($value as $row) {
                    if (is_array($row)) {
                        $returnMatrix[] = implode($pad, array_map([$this, 'showValue'], $row)); // @phpstan-ignore argument.type (array_map can theoretically return array<mixed> not array<string>)
                        $rpad = '; ';
                    } else {
                        $returnMatrix[] = $this->showValue($row);
                    }
                }

                /** @var string[] $returnMatrix */
                return '{ ' . implode($rpad, $returnMatrix) . ' }';
            } elseif (is_string($value) && (trim($value, self::FORMULA_STRING_QUOTE) == $value)) {
                return self::FORMULA_STRING_QUOTE . $value . self::FORMULA_STRING_QUOTE;
            } elseif (is_bool($value)) {
                return ($value) ? self::$localeBoolean['TRUE'] : self::$localeBoolean['FALSE'];
            } elseif ($value === null) {
                return self::$localeBoolean['NULL'];
            }
        }

        return Functions::flattenSingleValue($value);
    }

    /**
     * Format type and details of an operand for display in the log (based on operand type).
     *
     * @param mixed $value First matrix operand
     */
    private function showTypeDetails(mixed $value): ?string
    {
        if ($this->debugLog->getWriteDebugLog()) {
            $testArray = Functions::flattenArray($value);
            if (count($testArray) == 1) {
                $value = array_pop($testArray);
            }

            if ($value === null) {
                return 'a NULL value';
            } elseif (is_float($value)) {
                $typeString = 'a floating point number';
            } elseif (is_int($value)) {
                $typeString = 'an integer number';
            } elseif (is_bool($value)) {
                $typeString = 'a boolean';
            } elseif (is_array($value)) {
                $typeString = 'a matrix';
            } else {
                /** @var string $value */
                if ($value == '') {
                    return 'an empty string';
                } elseif ($value[0] == '#') {
                    return 'a ' . $value . ' error';
                }
                $typeString = 'a string';
            }

            return $typeString . ' with a value of ' . StringHelper::convertToString($this->showValue($value));
        }

        return null;
    }

    private const MATRIX_REPLACE_FROM = [self::FORMULA_OPEN_MATRIX_BRACE, ';', self::FORMULA_CLOSE_MATRIX_BRACE];
    private const MATRIX_REPLACE_TO = ['MKMATRIX(MKMATRIX(', '),MKMATRIX(', '))'];

    /**
     * @return false|string False indicates an error
     */
    private function convertMatrixReferences(string $formula): false|string
    {
        //    Convert any Excel matrix references to the MKMATRIX() function
        if (str_contains($formula, self::FORMULA_OPEN_MATRIX_BRACE)) {
            //    If there is the possibility of braces within a quoted string, then we don't treat those as matrix indicators
            if (str_contains($formula, self::FORMULA_STRING_QUOTE)) {
                //    So instead we skip replacing in any quoted strings by only replacing in every other array element after we've exploded
                //        the formula
                $temp = explode(self::FORMULA_STRING_QUOTE, $formula);
                //    Open and Closed counts used for trapping mismatched braces in the formula
                $openCount = $closeCount = 0;
                $notWithinQuotes = false;
                foreach ($temp as &$value) {
                    //    Only count/replace in alternating array entries
                    $notWithinQuotes = $notWithinQuotes === false;
                    if ($notWithinQuotes === true) {
                        $openCount += substr_count($value, self::FORMULA_OPEN_MATRIX_BRACE);
                        $closeCount += substr_count($value, self::FORMULA_CLOSE_MATRIX_BRACE);
                        $value = str_replace(self::MATRIX_REPLACE_FROM, self::MATRIX_REPLACE_TO, $value);
                    }
                }
                unset($value);
                //    Then rebuild the formula string
                $formula = implode(self::FORMULA_STRING_QUOTE, $temp);
            } else {
                //    If there's no quoted strings, then we do a simple count/replace
                $openCount = substr_count($formula, self::FORMULA_OPEN_MATRIX_BRACE);
                $closeCount = substr_count($formula, self::FORMULA_CLOSE_MATRIX_BRACE);
                $formula = str_replace(self::MATRIX_REPLACE_FROM, self::MATRIX_REPLACE_TO, $formula);
            }
            //    Trap for mismatched braces and trigger an appropriate error
            if ($openCount < $closeCount) {
                if ($openCount > 0) {
                    return $this->raiseFormulaError("Formula Error: Mismatched matrix braces '}'");
                }

                return $this->raiseFormulaError("Formula Error: Unexpected '}' encountered");
            } elseif ($openCount > $closeCount) {
                if ($closeCount > 0) {
                    return $this->raiseFormulaError("Formula Error: Mismatched matrix braces '{'");
                }

                return $this->raiseFormulaError("Formula Error: Unexpected '{' encountered");
            }
        }

        return $formula;
    }

    /**
     *    Comparison (Boolean) Operators.
     *    These operators work on two values, but always return a boolean result.
     */
    private const COMPARISON_OPERATORS = ['>' => true, '<' => true, '=' => true, '>=' => true, '<=' => true, '<>' => true];

    /**
     *    Operator Precedence.
     *    This list includes all valid operators, whether binary (including boolean) or unary (such as %).
     *    Array key is the operator, the value is its precedence.
     */
    private const OPERATOR_PRECEDENCE = [
        ':' => 9, //    Range
        '∩' => 8, //    Intersect
        '∪' => 7, //    Union
        '~' => 6, //    Negation
        '%' => 5, //    Percentage
        '^' => 4, //    Exponentiation
        '*' => 3, '/' => 3, //    Multiplication and Division
        '+' => 2, '-' => 2, //    Addition and Subtraction
        '&' => 1, //    Concatenation
        '>' => 0, '<' => 0, '=' => 0, '>=' => 0, '<=' => 0, '<>' => 0, //    Comparison
    ];

    /** @param array<?string> $matches */
    private function unionForComma(array $matches): string
    {
        $matches5 = (string) $matches[5];
        // Weirdly, the regexp which get us here for issue 4832
        // only gets us here for Php8.4+. 8.4 introduced
        // major changes for PCRE, but I cannot identify
        // the exact change which caused this discrepancy.
        // I do plan to update coverage to 8.4 at some point,
        // and I can remove the coverage annotations after that.
        // @codeCoverageIgnoreStart
        if (str_contains($matches5, '(') && !str_contains($matches5, ')')) {
            if ($this->spreadsheet !== null) {
                if ($this->spreadsheet->getSheetByName($matches5) === null) {
                    $matches0 = (string) $matches[0];
                    $this->debugLog->writeDebugLog('Not Reformulating %s', $matches0);

                    return $matches0;
                }
            }
        }
        // @codeCoverageIgnoreEnd
        $matches1 = (string) $matches[1];
        $matches2 = (string) $matches[2];

        return $matches1 . str_replace(',', '∪', $matches2);
    }

    private const CELL_OR_CELLRANGE_OR_DEFINED_NAME
        = '(?:'
        . self::CALCULATION_REGEXP_CELLREF // cell address
        . '(?::' . self::CALCULATION_REGEXP_CELLREF . ')?' // optional range address, non-capturing
        . '|' . self::CALCULATION_REGEXP_DEFINEDNAME
        . ')'
        ;

    public const UNIONABLE_COMMAS = '/((?:[,(]|^)\s*)' // comma or open paren or start of string, followed by optional whitespace
        . '([(]' // open paren
        . self::CELL_OR_CELLRANGE_OR_DEFINED_NAME // cell address
        . '(?:\s*,\s*' // optioonal whitespace, comma, optional whitespace, non-capturing
        . self::CELL_OR_CELLRANGE_OR_DEFINED_NAME // cell address
        . ')+' // one or more occurrences
        . '\s*[)])/i'; // optional whitespace, end paren

    /**
     * @return array<int, mixed>|false
     */
    private function internalParseFormula(string $formula, ?Cell $cell = null): bool|array
    {
        if (preg_match('//u', $formula) !== 1 || mb_strlen($formula) > self::MAX_FORMULA_LENGTH) {
            $formula = false;
        } else {
            $formula = $this->convertMatrixReferences(trim($formula));
        }
        if ($formula === false) {
            $this->debugLog->writeDebugLog('Parse failure');

            return false;
        }

        $oldFormula = $formula;
        $formula = Preg::replaceCallback(
            self::CALCULATION_REGEXP_CELLREF_SPILL,
            fn (array $matches) => 'ANCHORARRAY(' . substr($matches[0], 0, -1) . ')',
            $formula
        );
        $formula = Preg::replaceCallback(self::UNIONABLE_COMMAS, $this->unionForComma(...), $formula);
        if ($oldFormula !== $formula) {
            $this->debugLog->writeDebugLog('Reformulated as %s', $formula);
        }
        $phpSpreadsheetFunctions = &self::getFunctionsAddress();

        //    If we're using cell caching, then $pCell may well be flushed back to the cache (which detaches the parent worksheet),
        //        so we store the parent worksheet so that we can re-attach it when necessary
        $pCellParent = ($cell !== null) ? $cell->getWorksheet() : null;

        $regexpMatchString = '/((?<string>' . self::CALCULATION_REGEXP_STRING
                                . ')|(?<function>' . self::CALCULATION_REGEXP_FUNCTION
                                . ')|(?<cellRef>' . self::CALCULATION_REGEXP_CELLREF
                                . ')|(?<colRange>' . self::CALCULATION_REGEXP_COLUMN_RANGE
                                . ')|(?<rowRange>' . self::CALCULATION_REGEXP_ROW_RANGE
                                . ')|(?<number>' . self::CALCULATION_REGEXP_NUMBER
                                . ')|(?<openBrace>' . self::CALCULATION_REGEXP_OPENBRACE
                                . ')|(?<structuredReference>' . self::CALCULATION_REGEXP_STRUCTURED_REFERENCE
                                . ')|(?<definedName>' . self::CALCULATION_REGEXP_DEFINEDNAME
                                . ')|(?<error>' . self::CALCULATION_REGEXP_ERROR
                                . '))/suiA';

        //    Start with initialisation
        $index = 0;
        $stack = new Stack($this->branchPruner);
        $output = [];
        $expectingOperator = false; //    We use this test in syntax-checking the expression to determine when a
        //        - is a negation or + is a positive operator rather than an operation
        $expectingOperand = false; //    We use this test in syntax-checking the expression to determine whether an operand
        //        should be null in a function call

        //    The guts of the lexical parser
        //    Loop through the formula extracting each operator and operand in turn
        while (true) {
            // Branch pruning: we adapt the output item to the context (it will
            // be used to limit its computation)
            $this->branchPruner->initialiseForLoop();

            $opCharacter = $formula[$index]; //    Get the first character of the value at the current index position
            if ($opCharacter === "\xe2") { // intersection or union
                $opCharacter .= $formula[++$index];
                $opCharacter .= $formula[++$index];
            }

            // Check for two-character operators (e.g. >=, <=, <>)
            if ((isset(self::COMPARISON_OPERATORS[$opCharacter])) && (strlen($formula) > $index) && isset($formula[$index + 1], self::COMPARISON_OPERATORS[$formula[$index + 1]])) {
                $opCharacter .= $formula[++$index];
            }
            //    Find out if we're currently at the beginning of a number, variable, cell/row/column reference,
            //         function, defined name, structured reference, parenthesis, error or operand
            $isOperandOrFunction = (bool) preg_match($regexpMatchString, $formula, $match, offset: $index);

            $expectingOperatorCopy = $expectingOperator;
            if ($opCharacter === '-' && !$expectingOperator) {                //    Is it a negation instead of a minus?
                //    Put a negation on the stack
                $stack->push('Unary Operator', '~');
                ++$index; //        and drop the negation symbol
            } elseif ($opCharacter === '%' && $expectingOperator) {
                //    Put a percentage on the stack
                $stack->push('Unary Operator', '%');
                ++$index;
            } elseif ($opCharacter === '+' && !$expectingOperator) {            //    Positive (unary plus rather than binary operator plus) can be discarded?
                ++$index; //    Drop the redundant plus symbol
            } elseif ((($opCharacter === '~') /*|| ($opCharacter === '∩') || ($opCharacter === '∪')*/) && (!$isOperandOrFunction)) {
                //    We have to explicitly deny a tilde, union or intersect because they are legal
                return $this->raiseFormulaError("Formula Error: Illegal character '~'"); //        on the stack but not in the input expression
            } elseif ((isset(self::CALCULATION_OPERATORS[$opCharacter]) || $isOperandOrFunction) && $expectingOperator) {    //    Are we putting an operator on the stack?
                while (self::swapOperands($stack, $opCharacter)) {
                    $output[] = $stack->pop(); //    Swap operands and higher precedence operators from the stack to the output
                }

                //    Finally put our current operator onto the stack
                $stack->push('Binary Operator', $opCharacter);

                ++$index;
                $expectingOperator = false;
            } elseif ($opCharacter === ')' && $expectingOperator) { //    Are we expecting to close a parenthesis?
                $expectingOperand = false;
                while (($o2 = $stack->pop()) && $o2['value'] !== '(') { //    Pop off the stack back to the last (
                    $output[] = $o2;
                }
                $d = $stack->last(2);

                // Branch pruning we decrease the depth whether is it a function
                // call or a parenthesis
                $this->branchPruner->decrementDepth();

                if (is_array($d) && preg_match('/^' . self::CALCULATION_REGEXP_FUNCTION . '$/miu', StringHelper::convertToString($d['value']), $matches)) {
                    //    Did this parenthesis just close a function?
                    try {
                        $this->branchPruner->closingBrace($d['value']);
                    } catch (Exception $e) {
                        return $this->raiseFormulaError($e->getMessage(), $e->getCode(), $e);
                    }

                    $functionName = $matches[1]; //    Get the function name
                    $d = $stack->pop();
                    $argumentCount = $d['value'] ?? 0; //    See how many arguments there were (argument count is the next value stored on the stack)
                    $output[] = $d; //    Dump the argument count on the output
                    $output[] = $stack->pop(); //    Pop the function and push onto the output
                    if (isset(self::$controlFunctions[$functionName])) {
                        $expectedArgumentCount = self::$controlFunctions[$functionName]['argumentCount'];
                    } elseif (isset($phpSpreadsheetFunctions[$functionName])) {
                        $expectedArgumentCount = $phpSpreadsheetFunctions[$functionName]['argumentCount'];
                    } else {    // did we somehow push a non-function on the stack? this should never happen
                        return $this->raiseFormulaError('Formula Error: Internal error, non-function on stack');
                    }
                    //    Check the argument count
                    $argumentCountError = false;
                    $expectedArgumentCountString = null;
                    if (is_numeric($expectedArgumentCount)) {
                        if ($expectedArgumentCount < 0) {
                            if ($argumentCount > abs($expectedArgumentCount + 0)) {
                                $argumentCountError = true;
                                $expectedArgumentCountString = 'no more than ' . abs($expectedArgumentCount + 0);
                            }
                        } else {
                            if ($argumentCount != $expectedArgumentCount) {
                                $argumentCountError = true;
                                $expectedArgumentCountString = $expectedArgumentCount;
                            }
                        }
                    } elseif (is_string($expectedArgumentCount) && $expectedArgumentCount !== '*') {
                        if (!Preg::isMatch('/(\d*)([-+,])(\d*)/', $expectedArgumentCount, $argMatch)) {
                            $argMatch = ['', '', '', ''];
                        }
                        switch ($argMatch[2]) {
                            case '+':
                                if ($argumentCount < $argMatch[1]) {
                                    $argumentCountError = true;
                                    $expectedArgumentCountString = $argMatch[1] . ' or more ';
                                }

                                break;
                            case '-':
                                if (($argumentCount < $argMatch[1]) || ($argumentCount > $argMatch[3])) {
                                    $argumentCountError = true;
                                    $expectedArgumentCountString = 'between ' . $argMatch[1] . ' and ' . $argMatch[3];
                                }

                                break;
                            case ',':
                                if (($argumentCount != $argMatch[1]) && ($argumentCount != $argMatch[3])) {
                                    $argumentCountError = true;
                                    $expectedArgumentCountString = 'either ' . $argMatch[1] . ' or ' . $argMatch[3];
                                }

                                break;
                        }
                    }
                    if ($argumentCountError) {
                        /** @var int $argumentCount */
                        return $this->raiseFormulaError("Formula Error: Wrong number of arguments for $functionName() function: $argumentCount given, " . $expectedArgumentCountString . ' expected');
                    }
                }
                ++$index;
            } elseif ($opCharacter === ',') { // Is this the separator for function arguments?
                try {
                    $this->branchPruner->argumentSeparator();
                } catch (Exception $e) {
                    return $this->raiseFormulaError($e->getMessage(), $e->getCode(), $e);
                }

                while (($o2 = $stack->pop()) && $o2['value'] !== '(') {        //    Pop off the stack back to the last (
                    $output[] = $o2; // pop the argument expression stuff and push onto the output
                }
                //    If we've a comma when we're expecting an operand, then what we actually have is a null operand;
                //        so push a null onto the stack
                if (($expectingOperand) || (!$expectingOperator)) {
                    $output[] = $stack->getStackItem('Empty Argument', null, 'NULL');
                }
                // make sure there was a function
                $d = $stack->last(2);
                /** @var string */
                $temp = $d['value'] ?? '';
                if (!preg_match('/^' . self::CALCULATION_REGEXP_FUNCTION . '$/miu', $temp, $matches)) {
                    // Can we inject a dummy function at this point so that the braces at least have some context
                    //     because at least the braces are paired up (at this stage in the formula)
                    // MS Excel allows this if the content is cell references; but doesn't allow actual values,
                    //    but at this point, we can't differentiate (so allow both)
                    //return $this->raiseFormulaError('Formula Error: Unexpected ,');

                    $stack->push('Binary Operator', '∪');

                    ++$index;
                    $expectingOperator = false;

                    continue;
                }

                /** @var array<string, int> $d */
                $d = $stack->pop();
                ++$d['value']; // increment the argument count

                $stack->pushStackItem($d);
                $stack->push('Brace', '('); // put the ( back on, we'll need to pop back to it again

                $expectingOperator = false;
                $expectingOperand = true;
                ++$index;
            } elseif ($opCharacter === '(' && !$expectingOperator) {
                // Branch pruning: we go deeper
                $this->branchPruner->incrementDepth();
                $stack->push('Brace', '(', null);
                ++$index;
            } elseif ($isOperandOrFunction && !$expectingOperatorCopy) {
                // do we now have a function/variable/number?
                $expectingOperator = true;
                $expectingOperand = false;
                $val = $match[1] ?? '';
                $length = strlen($val);

                if (preg_match('/^' . self::CALCULATION_REGEXP_FUNCTION . '$/miu', $val, $matches)) {
                    // $val is known to be valid unicode from statement above, so Preg::replace is okay even with u modifier
                    $val = Preg::replace('/\s/u', '', $val);
                    if (isset($phpSpreadsheetFunctions[strtoupper($matches[1])]) || isset(self::$controlFunctions[strtoupper($matches[1])])) {    // it's a function
                        $valToUpper = strtoupper($val);
                    } else {
                        $valToUpper = 'NAME.ERROR(';
                    }
                    // here $matches[1] will contain values like "IF"
                    // and $val "IF("

                    $this->branchPruner->functionCall($valToUpper);

                    $stack->push('Function', $valToUpper);
                    // tests if the function is closed right after opening
                    $ax = preg_match('/\s*\)/uA', $formula, offset: $index + $length);
                    if ($ax) {
                        $stack->push('Operand Count for Function ' . $valToUpper . ')', 0);
                        $expectingOperator = true; //* @phpstan-ignore assign.redundant (code clarity)
                    } else {
                        $stack->push('Operand Count for Function ' . $valToUpper . ')', 1);
                        $expectingOperator = false;
                    }
                    $stack->push('Brace', '(');
                } elseif (preg_match('/^' . self::CALCULATION_REGEXP_CELLREF . '$/miu', $val, $matches)) {
                    //    Watch for this case-change when modifying to allow cell references in different worksheets...
                    //    Should only be applied to the actual cell column, not the worksheet name
                    //    If the last entry on the stack was a : operator, then we have a cell range reference
                    $testPrevOp = $stack->last(1);
                    if ($testPrevOp !== null && $testPrevOp['value'] === ':') {
                        //    If we have a worksheet reference, then we're playing with a 3D reference
                        if ($matches[2] === '') {
                            //    Otherwise, we 'inherit' the worksheet reference from the start cell reference
                            //    The start of the cell range reference should be the last entry in $output
                            $rangeStartCellRef = $output[count($output) - 1]['value'] ?? '';
                            if ($rangeStartCellRef === ':') {
                                // Do we have chained range operators?
                                $rangeStartCellRef = $output[count($output) - 2]['value'] ?? '';
                            }
                            /** @var string $rangeStartCellRef */
                            preg_match('/^' . self::CALCULATION_REGEXP_CELLREF . '$/miu', $rangeStartCellRef, $rangeStartMatches);
                            if (array_key_exists(2, $rangeStartMatches)) {
                                if ($rangeStartMatches[2] > '') {
                                    $val = $rangeStartMatches[2] . '!' . $val;
                                }
                            } else {
                                $val = ExcelError::REF();
                            }
                        } else {
                            $rangeStartCellRef = $output[count($output) - 1]['value'] ?? '';
                            if ($rangeStartCellRef === ':') {
                                // Do we have chained range operators?
                                $rangeStartCellRef = $output[count($output) - 2]['value'] ?? '';
                            }
                            /** @var string $rangeStartCellRef */
                            preg_match('/^' . self::CALCULATION_REGEXP_CELLREF . '$/miu', $rangeStartCellRef, $rangeStartMatches);
                            if (isset($rangeStartMatches[2]) && $rangeStartMatches[2] !== $matches[2]) {
                                return $this->raiseFormulaError('3D Range references are not yet supported');
                            }
                        }
                    } elseif (!str_contains($val, '!') && $pCellParent !== null) {
                        $worksheet = $pCellParent->getTitle();
                        $val = "'{$worksheet}'!{$val}";
                    }
                    // unescape any apostrophes or double quotes in worksheet name
                    $val = str_replace(["''", '""'], ["'", '"'], $val);
                    $outputItem = $stack->getStackItem('Cell Reference', $val, $val);

                    $output[] = $outputItem;
                } elseif (preg_match('/^' . self::CALCULATION_REGEXP_STRUCTURED_REFERENCE . '$/miu', $val, $matches)) {
                    try {
                        $structuredReference = Operands\StructuredReference::fromParser($formula, $index, $matches);
                    } catch (Exception $e) {
                        return $this->raiseFormulaError($e->getMessage(), $e->getCode(), $e);
                    }

                    $val = $structuredReference->value();
                    $length = strlen($val);
                    $outputItem = $stack->getStackItem(Operands\StructuredReference::NAME, $structuredReference, null);

                    $output[] = $outputItem;
                    $expectingOperator = true; //* @phpstan-ignore assign.redundant (code clarity)
                } else {
                    // it's a variable, constant, string, number or boolean
                    $localeConstant = false;
                    $stackItemType = 'Value';
                    $stackItemReference = null;

                    //    If the last entry on the stack was a : operator, then we may have a row or column range reference
                    $testPrevOp = $stack->last(1);
                    if ($testPrevOp !== null && $testPrevOp['value'] === ':') {
                        $stackItemType = 'Cell Reference';

                        if (
                            !is_numeric($val)
                            && ((ctype_alpha($val) === false || strlen($val) > 3))
                            && (preg_match('/^' . self::CALCULATION_REGEXP_DEFINEDNAME . '$/mui', $val) !== false)
                            && ($this->spreadsheet === null || $this->spreadsheet->getNamedRange($val) !== null)
                        ) {
                            $namedRange = ($this->spreadsheet === null) ? null : $this->spreadsheet->getNamedRange($val);
                            if ($namedRange !== null) {
                                $stackItemType = 'Defined Name';
                                $address = str_replace('$', '', $namedRange->getValue());
                                $stackItemReference = $val;
                                if (str_contains($address, ':')) {
                                    // We'll need to manipulate the stack for an actual named range rather than a named cell
                                    $fromTo = explode(':', $address);
                                    $to = array_pop($fromTo);
                                    foreach ($fromTo as $from) {
                                        $output[] = $stack->getStackItem($stackItemType, $from, $stackItemReference);
                                        $output[] = $stack->getStackItem('Binary Operator', ':');
                                    }
                                    $address = $to;
                                }
                                $val = $address;
                            }
                        } elseif ($val === ExcelError::REF()) {
                            $stackItemReference = $val;
                        } else {
                            /** @var non-empty-string $startRowColRef */
                            $startRowColRef = $output[count($output) - 1]['value'] ?? '';
                            [$rangeWS1] = Worksheet::extractSheetTitle($startRowColRef, true);
                            $rangeSheetRef = $rangeWS1;
                            if ($rangeWS1 !== '') {
                                $rangeWS1 .= '!';
                            }
                            if (str_starts_with($rangeSheetRef, "'")) {
                                $rangeSheetRef = Worksheet::unApostrophizeTitle($rangeSheetRef);
                            }
                            [$rangeWS2, $val] = Worksheet::extractSheetTitle($val, true);
                            if ($rangeWS2 !== '') {
                                $rangeWS2 .= '!';
                            } else {
                                $rangeWS2 = $rangeWS1;
                            }

                            $refSheet = $pCellParent;
                            $returnRef = false;
                            if ($pCellParent !== null && $rangeSheetRef !== '' && $rangeSheetRef !== $pCellParent->getTitle()) {
                                $refSheet = $pCellParent->getParentOrThrow()->getSheetByName($rangeSheetRef);
                                $returnRef = $refSheet === null;
                            }

                            if (ctype_digit($val) && $val <= AddressRange::MAX_ROW && $val > 0) {
                                //    Row range
                                $stackItemType = 'Row Reference';
                                $valx = $val;
                                $endRowColRef = ($refSheet !== null) ? $refSheet->getHighestDataColumn($valx) : AddressRange::MAX_COLUMN; //    Max 16,384 columns for Excel2007
                                $val = "{$rangeWS2}{$endRowColRef}{$val}";
                            } elseif (ctype_alpha($val) && strlen($val) <= 3) {
                                //    Column range
                                $stackItemType = 'Column Reference';
                                $endRowColRef = ($refSheet !== null) ? $refSheet->getHighestDataRow() : AddressRange::MAX_ROW; //    Max 1,048,576 rows for Excel2007
                                $val = "{$rangeWS2}{$val}{$endRowColRef}";
                            }
                            if ($returnRef) {
                                $val = ExcelError::REF();
                            }
                            $stackItemReference = $val;
                        }
                    } elseif ($opCharacter === self::FORMULA_STRING_QUOTE) {
                        //    UnEscape any quotes within the string while preserving outer quotes for literal error-shaped strings
                        $val = self::FORMULA_STRING_QUOTE
                            . str_replace('""', self::FORMULA_STRING_QUOTE, StringHelper::convertToString(self::unwrapResult($val)))
                            . self::FORMULA_STRING_QUOTE;
                    } elseif (isset(self::EXCEL_CONSTANTS[trim(strtoupper($val))])) {
                        $stackItemType = 'Constant';
                        $excelConstant = trim(strtoupper($val));
                        $val = self::EXCEL_CONSTANTS[$excelConstant];
                        $stackItemReference = $excelConstant;
                    } elseif (($localeConstant = array_search(trim(strtoupper($val)), self::$localeBoolean)) !== false) {
                        $stackItemType = 'Constant';
                        $val = self::EXCEL_CONSTANTS[$localeConstant];
                        $stackItemReference = $localeConstant;
                    } elseif (
                        preg_match('/' . self::CALCULATION_REGEXP_ROW_RANGE . '/miuA', $formula, $rowRangeReference, offset: $index)
                    ) {
                        $val = $rowRangeReference[1];
                        $length = strlen($rowRangeReference[1]);
                        $stackItemType = 'Row Reference';
                        // unescape any apostrophes or double quotes in worksheet name
                        $val = str_replace(["''", '""'], ["'", '"'], $val);
                        $column = 'A';
                        if (($testPrevOp !== null && $testPrevOp['value'] === ':') && $pCellParent !== null) { // @phpstan-ignore booleanAnd.alwaysFalse (testPrevop must be non-null), booleanAnd.alwaysFalse (ditto), identical.alwaysFalse (ditto)
                            $column = $pCellParent->getHighestDataColumn($val);
                        }
                        $val = "{$rowRangeReference[2]}{$column}{$rowRangeReference[7]}";
                        $stackItemReference = $val;
                    } elseif (
                        preg_match('/' . self::CALCULATION_REGEXP_COLUMN_RANGE . '/miuA', $formula, $columnRangeReference, offset: $index)
                    ) {
                        $val = $columnRangeReference[1];
                        $length = strlen($val);
                        $stackItemType = 'Column Reference';
                        // unescape any apostrophes or double quotes in worksheet name
                        $val = str_replace(["''", '""'], ["'", '"'], $val);
                        $row = '1';
                        if (($testPrevOp !== null && $testPrevOp['value'] === ':') && $pCellParent !== null) { // @phpstan-ignore booleanAnd.alwaysFalse (testPrevOp must be non-null?), booleanAnd.alwaysFalse (ditto), identical.alwaysFalse (ditto)
                            $row = $pCellParent->getHighestDataRow($val);
                        }
                        $val = "{$val}{$row}";
                        $stackItemReference = $val;
                    } elseif (preg_match('/^' . self::CALCULATION_REGEXP_DEFINEDNAME . '.*/miu', $val, $match)) {
                        $stackItemType = 'Defined Name';
                        $stackItemReference = $val;
                    } elseif (is_numeric($val)) {
                        if ((str_contains((string) $val, '.')) || (stripos((string) $val, 'e') !== false) || ($val > PHP_INT_MAX) || ($val < -PHP_INT_MAX)) {
                            $val = (float) $val;
                        } else {
                            $val = (int) $val;
                        }
                    } elseif (str_starts_with($val, '#') && Information\ErrorValue::isError(strtoupper($val))) {
                        $val = strtoupper($val);
                    }

                    $details = $stack->getStackItem($stackItemType, $val, $stackItemReference);
                    if ($localeConstant) {
                        $details['localeValue'] = $localeConstant;
                    }
                    $output[] = $details;
                }
                $index += $length;
            } elseif ($opCharacter === '$') { // absolute row or column range
                ++$index;
            } elseif ($opCharacter === ')') { // miscellaneous error checking
                if ($expectingOperand) {
                    $output[] = $stack->getStackItem('Empty Argument', null, 'NULL');
                    $expectingOperand = false;
                    $expectingOperator = true;
                } else {
                    return $this->raiseFormulaError("Formula Error: Unexpected ')'");
                }
            } elseif (isset(self::CALCULATION_OPERATORS[$opCharacter]) && !$expectingOperator) {
                return $this->raiseFormulaError("Formula Error: Unexpected operator '$opCharacter'");
            } else {    // I don't even want to know what you did to get here
                return $this->raiseFormulaError('Formula Error: An unexpected error occurred');
            }
            //    Test for end of formula string
            if ($index == strlen($formula)) {
                //    Did we end with an operator?.
                //    Only valid for the % unary operator
                if ((isset(self::CALCULATION_OPERATORS[$opCharacter])) && ($opCharacter != '%')) {
                    return $this->raiseFormulaError("Formula Error: Operator '$opCharacter' has no operands");
                }

                break;
            }
            //    Ignore white space
            while (($formula[$index] === "\n") || ($formula[$index] === "\r")) {
                ++$index;
            }

            if ($formula[$index] === ' ') {
                while ($formula[$index] === ' ') {
                    ++$index;
                }

                //    If we're expecting an operator, but only have a space between the previous and next operands (and both are
                //        Cell References, Defined Names or Structured References) then we have an INTERSECTION operator
                $countOutputMinus1 = count($output) - 1;
                if (
                    ($expectingOperator)
                    && array_key_exists($countOutputMinus1, $output)
                    && is_array($output[$countOutputMinus1])
                    && array_key_exists('type', $output[$countOutputMinus1])
                    && (
                        (preg_match('/' . self::CALCULATION_REGEXP_CELLREF . '.*/miuA', $formula, $match, offset: $index)
                            && ($output[$countOutputMinus1]['type'] === 'Cell Reference'))
                        || (preg_match('/' . self::CALCULATION_REGEXP_DEFINEDNAME . '.*/miuA', $formula, $match, offset: $index)
                            && ($output[$countOutputMinus1]['type'] === 'Defined Name' || $output[$countOutputMinus1]['type'] === 'Value'))
                        || (preg_match('/' . self::CALCULATION_REGEXP_STRUCTURED_REFERENCE . '.*/miuA', $formula, $match, offset: $index)
                            && ($output[$countOutputMinus1]['type'] === Operands\StructuredReference::NAME || $output[$countOutputMinus1]['type'] === 'Value'))
                    )
                ) {
                    while (self::swapOperands($stack, $opCharacter)) {
                        $output[] = $stack->pop(); //    Swap operands and higher precedence operators from the stack to the output
                    }
                    $stack->push('Binary Operator', '∩'); //    Put an Intersect Operator on the stack
                    $expectingOperator = false;
                }
            }
        }

        while (($op = $stack->pop()) !== null) {
            // pop everything off the stack and push onto output
            if ($op['value'] == '(') {
                return $this->raiseFormulaError("Formula Error: Expecting ')'"); // if there are any opening braces on the stack, then braces were unbalanced
            }
            $output[] = $op;
        }

        return $output;
    }

    /** @param mixed[] $operandData */
    private static function dataTestReference(array &$operandData): mixed
    {
        $operand = $operandData['value'];
        if (($operandData['reference'] === null) && (is_array($operand))) {
            $rKeys = array_keys($operand);
            /** @var int|string */
            $rowKey = array_shift($rKeys);
            if (is_array($operand[$rowKey]) === false) {
                if (count($operand) === 1) {
                    $operandData['value'] = $operand[$rowKey];
                    if (isset($operandData['textMask']) && is_array($operandData['textMask'])) {
                        $operandData['textMask'] = self::isFirstElementTrueTextMask($operandData['textMask']);
                    }

                    return $operand[$rowKey];
                }

                return $operand;
            }

            $cKeys = array_keys(array_keys($operand[$rowKey]));
            $colKey = array_shift($cKeys);
            if (ctype_upper("$colKey")) {
                $operandData['reference'] = $colKey . $rowKey;
            }
        }

        return $operand;
    }

    private static int $matchIndex8 = 8;

    private static int $matchIndex9 = 9;

    private static int $matchIndex10 = 10;

    /**
     * @param array<mixed>|false $tokens
     *
     * @return array<int, mixed>|false|string
     */
    private function processTokenStack(false|array $tokens, ?string $cellID = null, ?Cell $cell = null)
    {
        $this->lastFormulaResultIsTextCell = false;
        $this->lastFormulaResultIsUnwrappedCell = false;
        $this->lastFormulaResultTargetSheet = null;
        if ($tokens === false) {
            return false;
        }
        $phpSpreadsheetFunctions = &self::getFunctionsAddress();

        //    If we're using cell caching, then $pCell may well be flushed back to the cache (which detaches the parent cell collection),
        //        so we store the parent cell collection so that we can re-attach it when necessary
        $pCellWorksheet = ($cell !== null) ? $cell->getWorksheet() : null;
        $originalCoordinate = $cell?->getCoordinate();
        $pCellParent = ($cell !== null) ? $cell->getParent() : null;
        $stack = new Stack($this->branchPruner);

        // Stores branches that have been pruned
        $fakedForBranchPruning = [];
        // help us to know when pruning ['branchTestId' => true/false]
        $branchStore = [];
        $lastTokenIdx = array_key_last($tokens);
        //    Loop through each token in turn
        foreach ($tokens as $tokenIdx => $tokenData) {
            /** @var mixed[] $tokenData */
            $this->processingAnchorArray = false;
            if ($tokenData['type'] === 'Cell Reference' && isset($tokens[$tokenIdx + 1]) && $tokens[$tokenIdx + 1]['type'] === 'Operand Count for Function ANCHORARRAY()') { //* @phpstan-ignore offsetAccess.nonOffsetAccessible ($tokens might be mixed not array)
                $this->processingAnchorArray = true;
            }
            $token = $tokenData['value'];
            // Branch pruning: skip useless resolutions
            /** @var ?string */
            $storeKey = $tokenData['storeKey'] ?? null;
            if ($this->branchPruningEnabled && isset($tokenData['onlyIf'])) {
                /** @var string */
                $onlyIfStoreKey = $tokenData['onlyIf'];
                $storeValue = $branchStore[$onlyIfStoreKey] ?? null;
                $storeValueAsBool = ($storeValue === null)
                    ? true : (bool) Functions::flattenSingleValue($storeValue);
                // An array condition is evaluated element by element, so no branch can be pruned
                $storeValueIsArray = is_array($storeValue) && count(Functions::flattenArray($storeValue)) > 1;
                if (is_array($storeValue)) {
                    $wrappedItem = end($storeValue);
                    $storeValue = is_array($wrappedItem) ? end($wrappedItem) : $wrappedItem;
                }

                if (
                    !$storeValueIsArray
                    && (isset($storeValue) || $tokenData['reference'] === 'NULL')
                    && (!$storeValueAsBool || Information\ErrorValue::isError($storeValue) || ($storeValue === 'Pruned branch'))
                ) {
                    // If branching value is not true, we don't need to compute
                    /** @var string $onlyIfStoreKey */
                    if (!isset($fakedForBranchPruning['onlyIf-' . $onlyIfStoreKey])) {
                        /** @var string $token */
                        $stack->push('Value', 'Pruned branch (only if ' . $onlyIfStoreKey . ') ' . $token);
                        $fakedForBranchPruning['onlyIf-' . $onlyIfStoreKey] = true;
                    }

                    if (isset($storeKey)) {
                        // We are processing an if condition
                        // We cascade the pruning to the depending branches
                        $branchStore[$storeKey] = 'Pruned branch';
                        $fakedForBranchPruning['onlyIfNot-' . $storeKey] = true;
                        $fakedForBranchPruning['onlyIf-' . $storeKey] = true;
                    }

                    continue;
                }
            }

            if ($this->branchPruningEnabled && isset($tokenData['onlyIfNot'])) {
                /** @var string */
                $onlyIfNotStoreKey = $tokenData['onlyIfNot'];
                $storeValue = $branchStore[$onlyIfNotStoreKey] ?? null;
                $storeValueAsBool = ($storeValue === null)
                    ? true : (bool) Functions::flattenSingleValue($storeValue);
                // An array condition is evaluated element by element, so no branch can be pruned
                $storeValueIsArray = is_array($storeValue) && count(Functions::flattenArray($storeValue)) > 1;
                if (is_array($storeValue)) {
                    $wrappedItem = end($storeValue);
                    $storeValue = is_array($wrappedItem) ? end($wrappedItem) : $wrappedItem;
                }

                if (
                    !$storeValueIsArray
                    && (isset($storeValue) || $tokenData['reference'] === 'NULL')
                    && ($storeValueAsBool || Information\ErrorValue::isError($storeValue) || ($storeValue === 'Pruned branch'))
                ) {
                    // If branching value is true, we don't need to compute
                    if (!isset($fakedForBranchPruning['onlyIfNot-' . $onlyIfNotStoreKey])) {
                        /** @var string $token */
                        $stack->push('Value', 'Pruned branch (only if not ' . $onlyIfNotStoreKey . ') ' . $token);
                        $fakedForBranchPruning['onlyIfNot-' . $onlyIfNotStoreKey] = true;
                    }

                    if (isset($storeKey)) {
                        // We are processing an if condition
                        // We cascade the pruning to the depending branches
                        $branchStore[$storeKey] = 'Pruned branch';
                        $fakedForBranchPruning['onlyIfNot-' . $storeKey] = true;
                        $fakedForBranchPruning['onlyIf-' . $storeKey] = true;
                    }

                    continue;
                }
            }

            if ($token instanceof Operands\StructuredReference) {
                if ($cell === null) {
                    return $this->raiseFormulaError('Structured References must exist in a Cell context');
                }

                try {
                    $cellRange = $token->parse($cell);
                    if (str_contains($cellRange, ':')) {
                        $this->debugLog->writeDebugLog('Evaluating Structured Reference %s as Cell Range %s', $token->value(), $cellRange);
                        $rangeValue = self::getInstance($cell->getWorksheet()->getParent())->calculateFormulaValue("={$cellRange}", $cellRange, $cell);
                        $stack->push('Value', $rangeValue);
                        $this->debugLog->writeDebugLog('Evaluated Structured Reference %s as value %s', $token->value(), $this->showValue($rangeValue));
                    } else {
                        $this->debugLog->writeDebugLog('Evaluating Structured Reference %s as Cell %s', $token->value(), $cellRange);
                        $cellValue = $cell->getWorksheet()->getCell($cellRange)->getCalculatedValue(false);
                        $stack->push('Cell Reference', $cellValue, $cellRange);
                        $this->debugLog->writeDebugLog('Evaluated Structured Reference %s as value %s', $token->value(), $this->showValue($cellValue));
                    }
                } catch (Exception $e) {
                    if ($e->getCode() === Exception::CALCULATION_ENGINE_PUSH_TO_STACK) {
                        $stack->push('Error', ExcelError::REF(), null);
                        $this->debugLog->writeDebugLog('Evaluated Structured Reference %s as error value %s', $token->value(), ExcelError::REF());
                    } else {
                        return $this->raiseFormulaError($e->getMessage(), $e->getCode(), $e);
                    }
                }
            } elseif (!is_numeric($token) && !is_object($token) && isset($token, self::BINARY_OPERATORS[$token])) { //* @phpstan-ignore offsetAccess.invalidOffset ($token is mixed)
                // if the token is a binary operator, pop the top two values off the stack, do the operation, and push the result back on the stack
                //    We must have two operands, error if we don't
                $operand2Data = $stack->pop();
                if ($operand2Data === null) {
                    return $this->raiseFormulaError('Internal error - Operand value missing from stack');
                }
                $operand1Data = $stack->pop();
                if ($operand1Data === null) {
                    return $this->raiseFormulaError('Internal error - Operand value missing from stack');
                }

                $op1FromArray = is_array($operand1Data['value']);
                $op2FromArray = is_array($operand2Data['value']);
                $operand1 = self::dataTestReference($operand1Data);
                $operand2 = self::dataTestReference($operand2Data);

                //    Log what we're doing
                if ($token == ':') {
                    $this->debugLog->writeDebugLog('Evaluating Range %s %s %s', $this->showValue($operand1Data['reference']), $token, $this->showValue($operand2Data['reference']));
                } else {
                    $this->debugLog->writeDebugLog('Evaluating %s %s %s', $this->showValue($operand1), $token, $this->showValue($operand2));
                }

                //    Process the operation in the appropriate manner
                switch ($token) {
                    // Comparison (Boolean) Operators
                    case '>': // Greater than
                    case '<': // Less than
                    case '>=': // Greater than or Equal to
                    case '<=': // Less than or Equal to
                    case '=': // Equality
                    case '<>': // Inequality
                        $op1Mask = self::extractTextMaskFromStackItem($operand1Data);
                        $op2Mask = self::extractTextMaskFromStackItem($operand2Data);
                        $op1Wrapped = !$op1FromArray && !($operand1Data['type'] === 'Cell Value' && !($operand1Data['wrappedString'] ?? false));
                        $op2Wrapped = !$op2FromArray && !($operand2Data['type'] === 'Cell Value' && !($operand2Data['wrappedString'] ?? false));
                        $result = $this->executeBinaryComparisonOperation($operand1, $operand2, (string) $token, $stack, false, $op1Mask, $op2Mask, $op1Wrapped, $op2Wrapped);
                        if (isset($storeKey)) {
                            $branchStore[$storeKey] = $result;
                        }

                        break;
                    // Binary Operators
                    case ':': // Range
                        if ($operand1Data['type'] === 'Error') {
                            $stack->push($operand1Data['type'], $operand1Data['value'], null);

                            break;
                        }
                        if ($operand2Data['type'] === 'Error') {
                            $stack->push($operand2Data['type'], $operand2Data['value'], null);

                            break;
                        }
                        if ($operand1Data['type'] === 'Defined Name') {
                            /** @var array{reference: string} $operand1Data */
                            if (preg_match('/$' . self::CALCULATION_REGEXP_DEFINEDNAME . '^/mui', $operand1Data['reference']) !== false && $this->spreadsheet !== null) {
                                /** @var string[] $operand1Data */
                                $definedName = $this->spreadsheet->getNamedRange($operand1Data['reference']);
                                if ($definedName !== null) {
                                    $operand1Data['reference'] = $operand1Data['value'] = str_replace('$', '', $definedName->getValue());
                                }
                            }
                        }
                        /** @var array{reference?: ?string} $operand1Data */
                        if (str_contains($operand1Data['reference'] ?? '', '!')) {
                            [$sheet1, $operand1Data['reference']] = Worksheet::extractSheetTitle($operand1Data['reference'], true, true);
                        } else {
                            $sheet1 = ($pCellWorksheet !== null) ? $pCellWorksheet->getTitle() : '';
                        }
                        //$sheet1 ??= ''; // phpstan level 10 says this is unneeded

                        /** @var string */
                        $op2ref = $operand2Data['reference'];
                        [$sheet2, $operand2Data['reference']] = Worksheet::extractSheetTitle($op2ref, true, true);
                        if (empty($sheet2)) {
                            $sheet2 = $sheet1;
                        }

                        if ($sheet1 === $sheet2) {
                            /** @var array{reference: ?string, value: string|string[]} $operand1Data */
                            if ($operand1Data['reference'] === null && $cell !== null) {
                                if (is_array($operand1Data['value'])) {
                                    $operand1Data['reference'] = $cell->getCoordinate();
                                } elseif ((trim($operand1Data['value']) != '') && (is_numeric($operand1Data['value']))) {
                                    $operand1Data['reference'] = $cell->getColumn() . $operand1Data['value'];
                                } elseif (trim($operand1Data['value']) == '') {
                                    $operand1Data['reference'] = $cell->getCoordinate();
                                } else {
                                    $operand1Data['reference'] = $operand1Data['value'] . $cell->getRow();
                                }
                            }
                            /** @var array{reference: ?string, value: string|string[]} $operand2Data */
                            if ($operand2Data['reference'] === null && $cell !== null) {
                                if (is_array($operand2Data['value'])) {
                                    $operand2Data['reference'] = $cell->getCoordinate();
                                } elseif ((trim($operand2Data['value']) != '') && (is_numeric($operand2Data['value']))) {
                                    $operand2Data['reference'] = $cell->getColumn() . $operand2Data['value'];
                                } elseif (trim($operand2Data['value']) == '') {
                                    $operand2Data['reference'] = $cell->getCoordinate();
                                } else {
                                    $operand2Data['reference'] = $operand2Data['value'] . $cell->getRow();
                                }
                            }

                            $oData = array_merge(explode(':', $operand1Data['reference'] ?? ''), explode(':', $operand2Data['reference'] ?? ''));
                            $oCol = $oRow = [];
                            $breakNeeded = false;
                            foreach ($oData as $oDatum) {
                                try {
                                    $oCR = Coordinate::coordinateFromString($oDatum);
                                    $oCol[] = Coordinate::columnIndexFromString($oCR[0]) - 1;
                                    $oRow[] = $oCR[1];
                                } catch (\Exception) {
                                    $stack->push('Error', ExcelError::REF(), null);
                                    $breakNeeded = true;

                                    break;
                                }
                            }
                            if ($breakNeeded) {
                                break;
                            }
                            $cellRef = Coordinate::stringFromColumnIndex(min($oCol) + 1) . min($oRow) . ':' . Coordinate::stringFromColumnIndex(max($oCol) + 1) . max($oRow);
                            if ($pCellParent !== null && $this->spreadsheet !== null) {
                                if ($operand1Data['value'] === ExcelError::REF()) {
                                    $cellValue = ExcelError::REF();
                                } else {
                                    $cellValue = $this->extractCellRange($cellRef, $this->spreadsheet->getSheetByName($sheet1), false);
                                }
                            } else {
                                return $this->raiseFormulaError('Unable to access Cell Reference');
                            }

                            $this->debugLog->writeDebugLog('Evaluation Result is %s', $this->showTypeDetails($cellValue));
                            $rangeSheet = $this->spreadsheet->getSheetByName($sheet1);
                            $rangeStackItem = $stack->getStackItem('Cell Reference', $cellValue, $cellRef);
                            if ($rangeSheet !== null) {
                                $rangeStackItem['targetSheet'] = $rangeSheet;
                            }
                            $rangeMask = self::isCoordinateTextCell($rangeSheet, $cellRef)
                                ? true
                                : self::buildRangeTextMask($cellValue, $rangeSheet);
                            if ($rangeMask !== false) {
                                $rangeStackItem['textMask'] = $rangeMask;
                            }
                            $stack->pushStackItem($rangeStackItem);
                        } else {
                            $this->debugLog->writeDebugLog('Evaluation Result is a #REF! Error');
                            $stack->push('Error', ExcelError::REF(), null);
                        }

                        break;
                    case '+':            //    Addition
                    case '-':            //    Subtraction
                    case '*':            //    Multiplication
                    case '/':            //    Division
                    case '^':            //    Exponential
                        $result = $this->executeNumericBinaryOperation($operand1, $operand2, $token, $stack, $tokenIdx === $lastTokenIdx);
                        if (isset($storeKey)) {
                            $branchStore[$storeKey] = $result;
                        }

                        break;
                    case '&':            //    Concatenation
                        //    If either of the operands is a matrix, we need to treat them both as matrices
                        //        (converting the other operand to a matrix if need be); then perform the required
                        //        matrix operation
                        $op1Mask = self::extractTextMaskFromStackItem($operand1Data);
                        $op2Mask = self::extractTextMaskFromStackItem($operand2Data);
                        if (!is_array($operand1) && is_array($op1Mask)) {
                            $op1Mask = self::isFirstElementTrueTextMask($op1Mask);
                        }
                        if (!is_array($operand2) && is_array($op2Mask)) {
                            $op2Mask = self::isFirstElementTrueTextMask($op2Mask);
                        }
                        $operand1 = self::floatToConcatString(self::boolToString($operand1));
                        $operand2 = self::floatToConcatString(self::boolToString($operand2));
                        $concatResultMask = false;
                        if (is_array($operand1) || is_array($operand2)) {
                            if (is_string($operand1) && !$op1FromArray && !($operand1Data['type'] === 'Cell Value' && !($operand1Data['wrappedString'] ?? false))) {
                                $operand1 = self::unwrapResult($operand1);
                            }
                            if (is_string($operand2) && !$op2FromArray && !($operand2Data['type'] === 'Cell Value' && !($operand2Data['wrappedString'] ?? false))) {
                                $operand2 = self::unwrapResult($operand2);
                            }
                            //    Ensure that both operands are arrays/matrices
                            [$rows, $columns] = self::checkMatrixOperands($operand1, $operand2, 3);
                            /** @var int $rows */
                            /** @var int $columns */
                            $op1Grid = self::normalizeMaskGrid($op1Mask, $rows, $columns);
                            $op2Grid = self::normalizeMaskGrid($op2Mask, $rows, $columns);
                            $resultMaskGrid = [];
                            $hasText = false;

                            for ($row = 0; $row < $rows; ++$row) {
                                $resultMaskGrid[$row] = [];
                                for ($column = 0; $column < $columns; ++$column) {
                                    /** @var mixed[][] $operand1 */
                                    $op1Raw = is_array($operand1[$row][$column]) ? Functions::flattenSingleValue($operand1[$row][$column]) : $operand1[$row][$column];
                                    $op1x = self::floatToConcatString(self::boolToString($op1Raw));
                                    /** @var mixed[][] $operand2 */
                                    $op2Raw = is_array($operand2[$row][$column]) ? Functions::flattenSingleValue($operand2[$row][$column]) : $operand2[$row][$column];
                                    $op2x = self::floatToConcatString(self::boolToString($op2Raw));
                                    $op1CellRaw = $op1Grid[$row][$column];
                                    $op2CellRaw = $op2Grid[$row][$column];
                                    $op1CellIsText = self::isFirstElementTrueTextMask((is_bool($op1CellRaw) || is_array($op1CellRaw)) ? $op1CellRaw : false);
                                    $op2CellIsText = self::isFirstElementTrueTextMask((is_bool($op2CellRaw) || is_array($op2CellRaw)) ? $op2CellRaw : false);
                                    if (!$op1CellIsText && Information\ErrorValue::isError($op1x, true)) {
                                        $operand1[$row][$column] = $op1x;
                                        $resultMaskGrid[$row][$column] = false;
                                    } elseif (!$op2CellIsText && Information\ErrorValue::isError($op2x, true)) {
                                        $operand1[$row][$column] = $op2x;
                                        $resultMaskGrid[$row][$column] = false;
                                    } else {
                                        $operand1[$row][$column]
                                            = StringHelper::substring(
                                                StringHelper::convertToString($op1x) . StringHelper::convertToString($op2x),
                                                0,
                                                DataType::MAX_STRING_LENGTH
                                            );
                                        $resultMaskGrid[$row][$column] = true;
                                        $hasText = true;
                                    }
                                }
                            }
                            $result = $operand1;
                            if ($hasText) {
                                $concatResultMask = $resultMaskGrid;
                            }
                        } else {
                            $op1IsTextCell = self::isFirstElementTrueTextMask($op1Mask);
                            $op2IsTextCell = self::isFirstElementTrueTextMask($op2Mask);
                            $op1Unwrapped = ($op1FromArray || ($operand1Data['type'] === 'Cell Value' && !($operand1Data['wrappedString'] ?? false))) ? $operand1 : self::unwrapResult($operand1);
                            $op2Unwrapped = ($op2FromArray || ($operand2Data['type'] === 'Cell Value' && !($operand2Data['wrappedString'] ?? false))) ? $operand2 : self::unwrapResult($operand2);
                            if (!$op1IsTextCell && Information\ErrorValue::isError($op1Unwrapped, true)) {
                                $result = $op1Unwrapped;
                            } elseif (!$op2IsTextCell && Information\ErrorValue::isError($op2Unwrapped, true)) {
                                $result = $op2Unwrapped;
                            } else {
                                $result = StringHelper::convertToString($op1Unwrapped) . StringHelper::convertToString($op2Unwrapped);
                                $result = StringHelper::substring(
                                    $result,
                                    0,
                                    DataType::MAX_STRING_LENGTH
                                );
                                $result = self::FORMULA_STRING_QUOTE . $result . self::FORMULA_STRING_QUOTE;
                                $concatResultMask = true;
                            }
                        }
                        $this->debugLog->writeDebugLog('Evaluation Result is %s', $this->showTypeDetails($result));
                        $concatStackItem = $stack->getStackItem('Value', $result);
                        if ($concatResultMask !== false) {
                            $concatStackItem['textMask'] = $concatResultMask;
                        }
                        $stack->pushStackItem($concatStackItem);

                        if (isset($storeKey)) {
                            $branchStore[$storeKey] = $result;
                        }

                        break;
                    case '∩':            //    Intersect
                        /** @var mixed[][] $operand1 */
                        /** @var mixed[][] $operand2 */
                        $rowIntersect = array_intersect_key($operand1, $operand2);
                        $cellIntersect = $oCol = $oRow = [];
                        foreach (array_keys($rowIntersect) as $row) {
                            $oRow[] = $row;
                            foreach ($rowIntersect[$row] as $col => $data) {
                                $oCol[] = Coordinate::columnIndexFromString($col) - 1;
                                $cellIntersect[$row] = array_intersect_key($operand1[$row], $operand2[$row]);
                            }
                        }
                        if (count(Functions::flattenArray($cellIntersect)) === 0) {
                            $this->debugLog->writeDebugLog('Evaluation Result is %s', $this->showTypeDetails($cellIntersect));
                            $stack->push('Error', ExcelError::null(), null);
                        } else {
                            $cellRef = Coordinate::stringFromColumnIndex(min($oCol) + 1) . min($oRow) . ':' // @phpstan-ignore argument.type ($oCol or $oRow might be empty), argument.type (ditto)
                                . Coordinate::stringFromColumnIndex(max($oCol) + 1) . max($oRow); // @phpstan-ignore argument.type ($oCol or $oRow might be empty), argument.type (ditto)
                            $this->debugLog->writeDebugLog('Evaluation Result is %s', $this->showTypeDetails($cellIntersect));
                            $stack->push('Value', $cellIntersect, $cellRef);
                        }

                        break;
                    case '∪':            //    union
                        /** @var mixed[][] $operand1 */
                        /** @var mixed[][] $operand2 */
                        $cellUnion = array_merge($operand1, $operand2);
                        $this->debugLog->writeDebugLog('Evaluation Result is %s', $this->showTypeDetails($cellUnion));
                        $stack->push('Value', $cellUnion, 'A1');

                        break;
                }
            } elseif (($token === '~') || ($token === '%')) {
                // if the token is a unary operator, pop one value off the stack, do the operation, and push it back on
                if (($arg = $stack->pop()) === null) {
                    return $this->raiseFormulaError('Internal error - Operand value missing from stack');
                }
                $arg = $arg['value'];
                if ($token === '~') {
                    $this->debugLog->writeDebugLog('Evaluating Negation of %s', $this->showValue($arg));
                    $multiplier = -1;
                } else {
                    $this->debugLog->writeDebugLog('Evaluating Percentile of %s', $this->showValue($arg));
                    $multiplier = 0.01;
                }
                if (is_array($arg)) {
                    $operand2 = $multiplier;
                    $result = $arg;
                    [$rows, $columns] = self::checkMatrixOperands($result, $operand2, 0);
                    for ($row = 0; $row < $rows; ++$row) {
                        for ($column = 0; $column < $columns; ++$column) {
                            /** @var mixed[][] $result */
                            if (self::isNumericOrBool($result[$row][$column])) {
                                /** @var float|int|numeric-string */
                                $temp = $result[$row][$column];
                                $result[$row][$column] = $temp * $multiplier;
                            } else {
                                $result[$row][$column] = self::makeError($result[$row][$column]);
                            }
                        }
                    }

                    $this->debugLog->writeDebugLog('Evaluation Result is %s', $this->showTypeDetails($result));
                    $stack->push('Value', $result);
                    if (isset($storeKey)) {
                        $branchStore[$storeKey] = $result;
                    }
                } else {
                    $this->executeNumericBinaryOperation($multiplier, $arg, '*', $stack);
                }
            } elseif (Preg::isMatch('/^' . self::CALCULATION_REGEXP_CELLREF . '$/i', StringHelper::convertToString($token ?? ''), $matches)) {
                $cellRef = null;

                /* Phpstan says matches[8/9/10] is never set,
                   and code coverage report seems to confirm.
                   regex101.com confirms - only 7 capturing groups.
                   My theory is that this code expected regexp to
                   match cell *or* cellRange, but it does not
                   match the latter. Retain the code for now in case
                   we do want to add the range match later.
                   Probably delete this block later.
                   Until delete happens, turn code coverage off.
                */
                $cellRefTargetSheet = $pCellWorksheet;
                if (isset($matches[self::$matchIndex8])) {
                    // @codeCoverageIgnoreStart
                    if ($cell === null) {
                        // We can't access the range, so return a REF error
                        $cellValue = ExcelError::REF();
                    } else {
                        $cellRef = $matches[6] . $matches[7] . ':' . $matches[self::$matchIndex9] . $matches[self::$matchIndex10];
                        $matches[2] = (string) $matches[2];
                        if ($matches[2] > '') {
                            $matches[2] = trim($matches[2], "\"'");
                            if ((str_contains($matches[2], '[')) || (str_contains($matches[2], ']'))) {
                                //    It's a Reference to an external spreadsheet (not currently supported)
                                return $this->raiseFormulaError('Unable to access External Workbook');
                            }
                            $matches[2] = trim($matches[2], "\"'");
                            $this->debugLog->writeDebugLog('Evaluating Cell Range %s in worksheet %s', $cellRef, $matches[2]);
                            if ($pCellParent !== null && $this->spreadsheet !== null) {
                                $cellRefTargetSheet = $this->spreadsheet->getSheetByName($matches[2]);
                                $cellValue = $this->extractCellRange($cellRef, $cellRefTargetSheet, false);
                            } else {
                                return $this->raiseFormulaError('Unable to access Cell Reference');
                            }
                            $this->debugLog->writeDebugLog('Evaluation Result for cells %s in worksheet %s is %s', $cellRef, $matches[2], $this->showTypeDetails($cellValue));
                        } else {
                            $this->debugLog->writeDebugLog('Evaluating Cell Range %s in current worksheet', $cellRef);
                            if ($pCellParent !== null) {
                                $cellValue = $this->extractCellRange($cellRef, $pCellWorksheet, false);
                            } else {
                                return $this->raiseFormulaError('Unable to access Cell Reference');
                            }
                            $this->debugLog->writeDebugLog('Evaluation Result for cells %s is %s', $cellRef, $this->showTypeDetails($cellValue));
                        }
                    }
                    // @codeCoverageIgnoreEnd
                } else {
                    if ($cell === null) {
                        // We can't access the cell, so return a REF error
                        $cellValue = ExcelError::REF();
                    } else {
                        $cellRef = $matches[6] . $matches[7];
                        $matches[2] = (string) $matches[2];
                        if ($matches[2] > '') {
                            $matches[2] = trim($matches[2], "\"'");
                            if ((str_contains($matches[2], '[')) || (str_contains($matches[2], ']'))) {
                                //    It's a Reference to an external spreadsheet (not currently supported)
                                return $this->raiseFormulaError('Unable to access External Workbook');
                            }
                            $this->debugLog->writeDebugLog('Evaluating Cell %s in worksheet %s', $cellRef, $matches[2]);
                            if ($pCellParent !== null && $this->spreadsheet !== null) {
                                $cellSheet = $this->spreadsheet->getSheetByName($matches[2]);
                                $cellRefTargetSheet = $cellSheet;
                                if ($cellSheet && !$cellSheet->cellExists($cellRef)) {
                                    try {
                                        $cellSheet->setCellValue($cellRef, null);
                                    } catch (SpreadsheetException) {
                                        // do nothing
                                    }
                                }
                                if ($cellSheet && $cellSheet->cellExists($cellRef)) {
                                    $cellValue = $this->extractCellRange($cellRef, $this->spreadsheet->getSheetByName($matches[2]), false);
                                    $cell->attach($pCellParent);
                                } else {
                                    $cellRef = ($cellSheet !== null) ? "'{$matches[2]}'!{$cellRef}" : $cellRef;
                                    $cellValue = ($cellSheet !== null) ? null : ExcelError::REF();
                                }
                            } else {
                                return $this->raiseFormulaError('Unable to access Cell Reference');
                            }
                            $this->debugLog->writeDebugLog('Evaluation Result for cell %s in worksheet %s is %s', $cellRef, $matches[2], $this->showTypeDetails($cellValue));
                        } else {
                            $this->debugLog->writeDebugLog('Evaluating Cell %s in current worksheet', $cellRef);
                            if ($pCellParent !== null && $pCellParent->has($cellRef)) {
                                $cellValue = $this->extractCellRange($cellRef, $pCellWorksheet, false);
                                $cell->attach($pCellParent);
                            } else {
                                $cellValue = null;
                            }
                            $this->debugLog->writeDebugLog('Evaluation Result for cell %s is %s', $cellRef, $this->showTypeDetails($cellValue));
                        }
                    }
                }

                $rawCellValue = $cellValue;
                $isCellText = self::isCoordinateTextCell($cellRefTargetSheet, $cellRef);
                $cellWrapped = false;
                if ($this->getInstanceArrayReturnType() === self::RETURN_ARRAY_AS_ARRAY && !$this->processingAnchorArray && is_array($cellValue)) {
                    while (is_array($cellValue)) {
                        $cellValue = array_shift($cellValue);
                    }
                    $rawCellValue = $cellValue;
                    if (
                        is_string($cellValue)
                        && $cellValue !== Functions::NOT_YET_IMPLEMENTED
                        && ($isCellText || !Information\ErrorValue::isError($cellValue, true))
                    ) {
                        $cellValue = self::FORMULA_STRING_QUOTE . $cellValue . self::FORMULA_STRING_QUOTE;
                        $cellWrapped = true;
                    }
                    $this->debugLog->writeDebugLog('Scalar Result for cell %s is %s', $cellRef, $this->showTypeDetails($cellValue));
                }
                $this->processingAnchorArray = false;
                $cellStackItem = $stack->getStackItem('Cell Value', $cellValue, $cellRef);
                if ($cellWrapped) {
                    $cellStackItem['wrappedString'] = true;
                }
                if ($cellRefTargetSheet !== null) {
                    $cellStackItem['targetSheet'] = $cellRefTargetSheet;
                }
                if ($isCellText) {
                    $cellStackItem['textMask'] = true;
                }
                $stack->pushStackItem($cellStackItem);
                if (isset($storeKey)) {
                    $branchStore[$storeKey] = $rawCellValue;
                }
            } elseif (preg_match('/^' . self::CALCULATION_REGEXP_FUNCTION . '$/miu', StringHelper::convertToString($token ?? ''), $matches)) {
                // if the token is a function, pop arguments off the stack, hand them to the function, and push the result back on
                if ($cell !== null && $pCellParent !== null) {
                    $cell->attach($pCellParent);
                }

                $functionName = $matches[1];
                /** @var array<string, int> $argCount */
                $argCount = $stack->pop();
                $argCount = $argCount['value'];
                if ($functionName !== 'MKMATRIX') {
                    $this->debugLog->writeDebugLog('Evaluating Function %s() with %s argument%s', self::localeFunc($functionName), (($argCount == 0) ? 'no' : $argCount), (($argCount == 1) ? '' : 's'));
                }
                if ((isset($phpSpreadsheetFunctions[$functionName])) || (isset(self::$controlFunctions[$functionName]))) {    // function
                    $passByReference = false;
                    $passCellReference = false;
                    $functionCall = null;
                    if (isset($phpSpreadsheetFunctions[$functionName])) {
                        $functionCall = $phpSpreadsheetFunctions[$functionName]['functionCall'];
                        $passByReference = isset($phpSpreadsheetFunctions[$functionName]['passByReference']);
                        $passCellReference = isset($phpSpreadsheetFunctions[$functionName]['passCellReference']);
                    } elseif (isset(self::$controlFunctions[$functionName])) {
                        $functionCall = self::$controlFunctions[$functionName]['functionCall'];
                        $passByReference = isset(self::$controlFunctions[$functionName]['passByReference']);
                        $passCellReference = isset(self::$controlFunctions[$functionName]['passCellReference']);
                    }

                    // get the arguments for this function
                    $args = $argArrayVals = [];
                    $emptyArguments = [];
                    $argReferences = [];
                    $argTextMasks = [];
                    $argTargetSheets = [];
                    for ($i = 0; $i < $argCount; ++$i) {
                        $arg = $stack->pop();
                        $a = $argCount - $i - 1;
                        $argReferences[$a] = is_array($arg) && is_string($arg['reference'] ?? null) ? $arg['reference'] : null;
                        $argTargetSheets[$a] = is_array($arg) && ($arg['targetSheet'] ?? null) instanceof Worksheet ? $arg['targetSheet'] : null;
                        $argTextMasks[$a] = self::extractTextMaskFromStackItem($arg);
                        if (
                            ($passByReference)
                            && (isset($phpSpreadsheetFunctions[$functionName]['passByReference'][$a])) //* @phpstan-ignore offsetAccess.nonOffsetAccessible (possibly need to pass 2 arguments to isset)
                            && ($phpSpreadsheetFunctions[$functionName]['passByReference'][$a])
                        ) {
                            /** @var mixed[] $arg */
                            if ($arg['reference'] === null) {
                                $nextArg = $cellID;
                                if ($functionName === 'ISREF' && ($arg['type'] ?? '') === 'Value') {
                                    if (array_key_exists('value', $arg)) {
                                        $argValue = $arg['value'];
                                        if (is_scalar($argValue)) {
                                            $nextArg = $argValue;
                                        } elseif (empty($argValue)) {
                                            $nextArg = '';
                                        }
                                    }
                                } elseif (($arg['type'] ?? '') === 'Error') {
                                    $argValue = $arg['value'];
                                    if (is_scalar($argValue)) {
                                        $nextArg = $argValue;
                                    } elseif (empty($argValue)) {
                                        $nextArg = '';
                                    }
                                }
                                $args[] = $nextArg;
                                if ($functionName !== 'MKMATRIX') {
                                    $argArrayVals[] = $this->showValue($cellID);
                                }
                            } else {
                                $args[] = $arg['reference'];
                                if ($functionName !== 'MKMATRIX') {
                                    $argArrayVals[] = $this->showValue($arg['reference']);
                                }
                            }
                        } else {
                            /** @var mixed[] $arg */
                            if ($arg['type'] === 'Empty Argument' && in_array($functionName, ['MIN', 'MINA', 'MAX', 'MAXA', 'IF'], true)) {
                                $emptyArguments[] = false;
                                $args[] = $arg['value'] = 0;
                                $this->debugLog->writeDebugLog('Empty Argument reevaluated as 0');
                            } else {
                                $emptyArguments[] = $arg['type'] === 'Empty Argument';
                                $argRawVal = ($arg['type'] === 'Cell Value' && !($arg['wrappedString'] ?? false)) ? $arg['value'] : self::unwrapResult($arg['value']);
                                $args[] = $this->restoreCellReferenceShape($functionName, $a, $arg, $argRawVal);
                            }
                            if ($functionName !== 'MKMATRIX') {
                                $argArrayVals[] = $this->showValue($arg['value']);
                            }
                        }
                    }

                    //    Reverse the order of the arguments
                    krsort($args);
                    krsort($emptyArguments);

                    if ($argCount > 0 && is_array($functionCall)) {
                        /** @var string[] */
                        $functionCallCopy = $functionCall;
                        $args = $this->addDefaultArgumentValues($functionCallCopy, $args, $emptyArguments);
                    }

                    if (($passByReference) && ($argCount == 0)) {
                        $args[] = $cellID;
                        $argArrayVals[] = $this->showValue($cellID);
                    }

                    if ($functionName !== 'MKMATRIX') {
                        if ($this->debugLog->getWriteDebugLog()) {
                            krsort($argArrayVals);
                            $this->debugLog->writeDebugLog('Evaluating %s ( %s )', self::localeFunc($functionName), implode(self::$localeArgumentSeparator . ' ', Functions::flattenArray($argArrayVals))); // @phpstan-ignore argument.type (flattenArray returns array<mixed> rather than array<string>)
                        }
                    }

                    //    Process the argument with the appropriate function call
                    if ($pCellWorksheet !== null && $originalCoordinate !== null) {
                        $pCellWorksheet->getCell($originalCoordinate);
                    }
                    /** @var array<string>|string $functionCall */
                    $args = $this->addCellReference($args, $passCellReference, $functionCall, $cell);

                    if (!is_array($functionCall)) {
                        foreach ($args as &$arg) {
                            $arg = Functions::flattenSingleValue($arg);
                        }
                        unset($arg);
                    }

                    /** @var callable $functionCall */
                    try {
                        $result = call_user_func_array($functionCall, $args);
                    } catch (TypeError $e) {
                        if (!$this->suppressFormulaErrors) {
                            throw $e;
                        }
                        $result = false;
                    }
                    if ($functionName !== 'MKMATRIX') {
                        $this->debugLog->writeDebugLog('Evaluation Result for %s() function call is %s', self::localeFunc($functionName), $this->showTypeDetails($result));
                    }
                    $fnRef = self::referenceReturnedByFunction($functionName, $args, $argReferences);
                    $fnStackItem = $stack->getStackItem('Value', self::wrapResult($result), $fnRef);
                    $fnTargetSheet = $this->resolveFunctionTargetSheet($functionName, $args, $argReferences, $argTargetSheets, $pCellWorksheet);
                    if ($fnTargetSheet !== null) {
                        $fnStackItem['targetSheet'] = $fnTargetSheet;
                    }
                    $fnTextMask = $this->resolveFunctionTextMask($functionName, $args, $argTextMasks, $result, $fnTargetSheet, $argReferences, $argTargetSheets);
                    if ($fnTextMask !== false) {
                        $fnStackItem['textMask'] = $fnTextMask;
                    }
                    $stack->pushStackItem($fnStackItem);
                    if (isset($storeKey)) {
                        $branchStore[$storeKey] = $result;
                    }
                }
            } else {
                // if the token is a number, boolean, string or an Excel error, push it onto the stack
                /** @var null|numeric-string $token */
                if (isset(self::EXCEL_CONSTANTS[strtoupper($token ?? '')])) {
                    $excelConstant = strtoupper("$token");
                    $stack->push('Constant Value', self::EXCEL_CONSTANTS[$excelConstant]);
                    if (isset($storeKey)) {
                        $branchStore[$storeKey] = self::EXCEL_CONSTANTS[$excelConstant];
                    }
                    $this->debugLog->writeDebugLog('Evaluating Constant %s as %s', $excelConstant, $this->showTypeDetails(self::EXCEL_CONSTANTS[$excelConstant]));
                } elseif ((is_numeric($token)) || ($token === null) || (is_bool($token)) || ($token == '') || ($token[0] == self::FORMULA_STRING_QUOTE) || ($token[0] == '#')) {
                    /** @var array{type: string, reference: ?string} $tokenData */
                    $stack->push($tokenData['type'], $token, $tokenData['reference']);
                    if (isset($storeKey)) {
                        $branchStore[$storeKey] = $token;
                    }
                } elseif (preg_match('/^' . self::CALCULATION_REGEXP_DEFINEDNAME . '$/miu', $token, $matches)) {
                    // if the token is a named range or formula, evaluate it and push the result onto the stack
                    $definedName = $matches[6];
                    if (str_starts_with($definedName, '_xleta')) {
                        return Functions::NOT_YET_IMPLEMENTED;
                    }
                    if ($cell === null || $pCellWorksheet === null) {
                        return $this->raiseFormulaError("undefined name '$token'");
                    }
                    $specifiedWorksheet = trim($matches[2], "'");

                    $this->debugLog->writeDebugLog('Evaluating Defined Name %s', $definedName);
                    $namedRange = DefinedName::resolveName($definedName, $pCellWorksheet, $specifiedWorksheet);
                    // If not Defined Name, try as Table.
                    if ($namedRange === null && $this->spreadsheet !== null) {
                        $table = $this->spreadsheet->getTableByName($definedName);
                        if ($table !== null) {
                            $tableRange = Coordinate::getRangeBoundaries($table->getRange());
                            if ($table->getShowHeaderRow()) {
                                ++$tableRange[0][1];
                            }
                            if ($table->getShowTotalsRow()) {
                                --$tableRange[1][1];
                            }
                            $tableRangeString
                                = '$' . $tableRange[0][0]
                                . '$' . $tableRange[0][1]
                                . ':'
                                . '$' . $tableRange[1][0]
                                . '$' . $tableRange[1][1];
                            $namedRange = new NamedRange($definedName, $table->getWorksheet(), $tableRangeString);
                        }
                    }
                    if ($namedRange === null) {
                        $result = ExcelError::NAME();
                        $stack->push('Error', $result, null);
                        $this->debugLog->writeDebugLog("Error $result");
                    } else {
                        $result = $this->evaluateDefinedName($cell, $namedRange, $pCellWorksheet, $stack, $specifiedWorksheet !== '');
                    }

                    if (isset($storeKey)) {
                        $branchStore[$storeKey] = $result;
                    }
                } else {
                    return $this->raiseFormulaError("undefined name '$token'");
                }
            }
        }
        // when we're out of tokens, the stack should have a single element, the final result
        if ($stack->count() != 1) {
            return $this->raiseFormulaError('internal error');
        }
        /** @var array<string, mixed> */
        $output = $stack->pop();
        $rawOutputVal = $output['value'];
        $finalMask = self::extractTextMaskFromStackItem($output);
        $this->lastFormulaResultTextMask = $finalMask;
        $this->lastFormulaResultIsTextCell = self::isFirstElementTrueTextMask($finalMask);
        $this->lastFormulaResultIsUnwrappedCell = ($output['type'] ?? null) === 'Cell Value' && !is_array($rawOutputVal) && !($output['wrappedString'] ?? false);
        $this->lastFormulaResultTargetSheet = ($output['targetSheet'] ?? null) instanceof Worksheet
            ? $output['targetSheet']
            : null;
        /** @var array<int, mixed>|false|string $output */
        $output = $rawOutputVal;

        return $output;
    }

    private function validateBinaryOperand(mixed &$operand, Stack &$stack): bool
    {
        if (is_array($operand)) {
            if ((count($operand, COUNT_RECURSIVE) - count($operand)) == 1) {
                do {
                    $operand = array_pop($operand);
                } while (is_array($operand));
            }
        }
        //    Numbers, matrices and booleans can pass straight through, as they're already valid
        if (is_string($operand)) {
            //    We only need special validations for the operand if it is a string
            //    Start by stripping off the quotation marks we use to identify true excel string values internally
            if ($operand > '' && $operand[0] == self::FORMULA_STRING_QUOTE) {
                $operand = StringHelper::convertToString(self::unwrapResult($operand));
            }
            //    If the string is a numeric value, we treat it as a numeric, so no further testing
            if (!is_numeric($operand)) {
                //    If not a numeric, test to see if the value is an Excel error, and so can't be used in normal binary operations
                if ($operand > '' && $operand[0] == '#') {
                    $stack->push('Value', $operand);
                    $this->debugLog->writeDebugLog('Evaluation Result is %s', $this->showTypeDetails($operand));

                    return false;
                } elseif (Engine\FormattedNumber::convertToNumberIfFormatted($operand) === false) {
                    //    If not a numeric, a fraction or a percentage, then it's a text string, and so can't be used in mathematical binary operations
                    $stack->push('Error', '#VALUE!');
                    $this->debugLog->writeDebugLog('Evaluation Result is a %s', $this->showTypeDetails('#VALUE!'));

                    return false;
                }
            }
        }

        //    return a true if the value of the operand is one that we can use in normal binary mathematical operations
        return true;
    }

    /**
     * @param array<int|string, mixed>|bool $op1IsLiteral
     * @param array<int|string, mixed>|bool $op2IsLiteral
     *
     * @return mixed[]
     */
    private function executeArrayComparison(mixed $operand1, mixed $operand2, string $operation, Stack &$stack, bool $recursingArrays, array|bool $op1IsLiteral = false, array|bool $op2IsLiteral = false, bool $op1Wrapped = true, bool $op2Wrapped = true): array
    {
        $result = [];
        if (!is_array($operand2) && is_array($operand1)) {
            // Operand 1 is an array, Operand 2 is a scalar
            foreach ($operand1 as $x => $operandData) {
                $this->debugLog->writeDebugLog('Evaluating Comparison %s %s %s', $this->showValue($operandData), $operation, $this->showValue($operand2));
                $this->executeBinaryComparisonOperation($operandData, $operand2, $operation, $stack, false, self::indexMaskAt($op1IsLiteral, $x), $op2IsLiteral, false, $op2Wrapped);
                /** @var array<string, mixed> $r */
                $r = $stack->pop();
                $result[$x] = $r['value'];
            }
        } elseif (is_array($operand2) && !is_array($operand1)) {
            // Operand 1 is a scalar, Operand 2 is an array
            foreach ($operand2 as $x => $operandData) {
                $this->debugLog->writeDebugLog('Evaluating Comparison %s %s %s', $this->showValue($operand1), $operation, $this->showValue($operandData));
                $this->executeBinaryComparisonOperation($operand1, $operandData, $operation, $stack, false, $op1IsLiteral, self::indexMaskAt($op2IsLiteral, $x), $op1Wrapped, false);
                /** @var array<string, mixed> $r */
                $r = $stack->pop();
                $result[$x] = $r['value'];
            }
        } elseif (is_array($operand2) /*&& is_array($operand1)*/) {
            // Operand 1 and Operand 2 are both arrays
            if (!$recursingArrays) {
                [$rows, $columns] = self::checkMatrixOperands($operand1, $operand2, 3);
                /** @var int $rows */
                /** @var int $columns */
                $op1IsLiteral = self::normalizeMaskGrid($op1IsLiteral, $rows, $columns);
                $op2IsLiteral = self::normalizeMaskGrid($op2IsLiteral, $rows, $columns);
            }
            foreach ($operand1 as $x => $operandData) {
                $this->debugLog->writeDebugLog('Evaluating Comparison %s %s %s', $this->showValue($operandData), $operation, $this->showValue($operand2[$x]));
                $this->executeBinaryComparisonOperation($operandData, $operand2[$x], $operation, $stack, !$recursingArrays, self::indexMaskAt($op1IsLiteral, $x), self::indexMaskAt($op2IsLiteral, $x), false, false);
                /** @var array<string, mixed> $r */
                $r = $stack->pop();
                $result[$x] = $r['value'];
            }
        } else {
            throw new Exception('Neither operand is an array');
        }
        //    Log the result details
        $this->debugLog->writeDebugLog('Comparison Evaluation Result is %s', $this->showTypeDetails($result));
        //    And push the result onto the stack
        $stack->push('Array', $result);

        return $result;
    }

    /**
     * @param array<int|string, mixed>|bool $op1IsLiteral
     * @param array<int|string, mixed>|bool $op2IsLiteral
     *
     * @return array<mixed>|bool|string
     */
    private function executeBinaryComparisonOperation(mixed $operand1, mixed $operand2, string $operation, Stack &$stack, bool $recursingArrays = false, array|bool $op1IsLiteral = false, array|bool $op2IsLiteral = false, bool $op1Wrapped = true, bool $op2Wrapped = true): array|bool|string
    {
        //    If we're dealing with matrix operations, we want a matrix result
        if ((is_array($operand1)) || (is_array($operand2))) {
            return $this->executeArrayComparison($operand1, $operand2, $operation, $stack, $recursingArrays, $op1IsLiteral, $op2IsLiteral, $op1Wrapped, $op2Wrapped);
        }

        $result = BinaryComparison::compare(
            $operand1,
            $operand2,
            $operation,
            self::isFirstElementTrueTextMask($op1IsLiteral),
            self::isFirstElementTrueTextMask($op2IsLiteral),
            $op1Wrapped,
            $op2Wrapped
        );

        //    Log the result details
        $this->debugLog->writeDebugLog('Evaluation Result is %s', $this->showTypeDetails($result));
        //    And push the result onto the stack
        $stack->push('Value', $result);

        return $result;
    }

    private function executeNumericBinaryOperation(mixed $operand1, mixed $operand2, string $operation, Stack &$stack, bool $isFinalOperation = false): mixed
    {
        //    Validate the two operands
        if (
            ($this->validateBinaryOperand($operand1, $stack) === false)
            || ($this->validateBinaryOperand($operand2, $stack) === false)
        ) {
            return false;
        }

        if (
            (Functions::getCompatibilityMode() != Functions::COMPATIBILITY_OPENOFFICE)
            && ((is_string($operand1) && !is_numeric($operand1) && $operand1 !== '')
                || (is_string($operand2) && !is_numeric($operand2) && $operand2 !== ''))
        ) {
            $result = ExcelError::VALUE();
        } elseif (is_array($operand1) || is_array($operand2)) {
            //    Ensure that both operands are arrays/matrices
            if (is_array($operand1)) {
                foreach ($operand1 as $key => $value) {
                    $operand1[$key] = Functions::flattenArray($value);
                }
            }
            if (is_array($operand2)) {
                foreach ($operand2 as $key => $value) {
                    $operand2[$key] = Functions::flattenArray($value);
                }
            }
            [$rows, $columns] = self::checkMatrixOperands($operand1, $operand2, 3);

            for ($row = 0; $row < $rows; ++$row) {
                for ($column = 0; $column < $columns; ++$column) {
                    /** @var mixed[][] $operand1 */
                    if (($operand1[$row][$column] ?? null) === null) {
                        $operand1[$row][$column] = 0;
                    } elseif (!self::isNumericOrBool($operand1[$row][$column])) {
                        $operand1[$row][$column] = self::makeError($operand1[$row][$column]);

                        continue;
                    }
                    /** @var mixed[][] $operand2 */
                    if (($operand2[$row][$column] ?? null) === null) {
                        $operand2[$row][$column] = 0;
                    } elseif (!self::isNumericOrBool($operand2[$row][$column])) {
                        $operand1[$row][$column] = self::makeError($operand2[$row][$column]);

                        continue;
                    }
                    /** @var float|int */
                    $operand1Val = $operand1[$row][$column];
                    /** @var float|int */
                    $operand2Val = $operand2[$row][$column];
                    switch ($operation) {
                        case '+':
                            $sum = $operand1Val + $operand2Val;
                            $operand1[$row][$column] = $isFinalOperation
                                ? self::snapAddSubCancellationToZero($operand1Val, $operand2Val, $sum)
                                : $sum;

                            break;
                        case '-':
                            $diff = $operand1Val - $operand2Val;
                            $operand1[$row][$column] = $isFinalOperation
                                ? self::snapAddSubCancellationToZero($operand1Val, $operand2Val, $diff)
                                : $diff;

                            break;
                        case '*':
                            $operand1[$row][$column] = $operand1Val * $operand2Val;

                            break;
                        case '/':
                            if ($operand2Val == 0) {
                                $operand1[$row][$column] = ExcelError::DIV0();
                            } else {
                                $operand1[$row][$column] = $operand1Val / $operand2Val;
                            }

                            break;
                        case '^':
                            $operand1[$row][$column] = $operand1Val ** $operand2Val;

                            break;

                        default:
                            throw new Exception('Unsupported numeric binary operation');
                    }
                }
            }
            $result = $operand1;
        } else {
            //    If we're dealing with non-matrix operations, execute the necessary operation
            /** @var float|int $operand1 */
            /** @var float|int $operand2 */
            switch ($operation) {
                //    Addition
                case '+':
                    $result = $operand1 + $operand2;
                    if ($isFinalOperation) {
                        $result = self::snapAddSubCancellationToZero($operand1, $operand2, $result);
                    }

                    break;
                //    Subtraction
                case '-':
                    $result = $operand1 - $operand2;
                    if ($isFinalOperation) {
                        $result = self::snapAddSubCancellationToZero($operand1, $operand2, $result);
                    }

                    break;
                //    Multiplication
                case '*':
                    $result = $operand1 * $operand2;

                    break;
                //    Division
                case '/':
                    if ($operand2 == 0) {
                        //    Trap for Divide by Zero error
                        $stack->push('Error', ExcelError::DIV0());
                        $this->debugLog->writeDebugLog('Evaluation Result is %s', $this->showTypeDetails(ExcelError::DIV0()));

                        return false;
                    }
                    $result = $operand1 / $operand2;

                    break;
                //    Power
                case '^':
                    $result = $operand1 ** $operand2;

                    break;

                default:
                    throw new Exception('Unsupported numeric binary operation');
            }
        }

        //    Log the result details
        $this->debugLog->writeDebugLog('Evaluation Result is %s', $this->showTypeDetails($result));
        //    And push the result onto the stack
        $stack->push('Value', $result);

        return $result;
    }

    /**
     * Match Excel's final-operation addition/subtraction cancellation-to-zero heuristic
     * (e.g. =1.333+1.225-1.333-1.225 -> 0) without altering intermediate arithmetic
     * (e.g. =1/(2.0^50+1-2.0^50)) or collapsing genuine small non-zero values such as 1E-14.
     */
    private static function snapAddSubCancellationToZero(mixed $operand1, mixed $operand2, float|int $result): float|int
    {
        if (
            $result == 0.0
            || !is_finite((float) $result)
            || !(is_numeric($operand1) || is_bool($operand1))
            || !(is_numeric($operand2) || is_bool($operand2))
        ) {
            return $result;
        }
        $op1 = (float) $operand1;
        $op2 = (float) $operand2;
        if (!is_finite($op1) || !is_finite($op2)) {
            return $result;
        }
        $minScale = min(abs($op1), abs($op2));
        if (
            $minScale > 0.0
            && abs((float) $result) < 4.0 * PHP_FLOAT_EPSILON * $minScale
            && BinaryComparison::compare(abs($op1), abs($op2), '=') === true
        ) {
            return 0.0;
        }

        return $result;
    }

    /**
     * Trigger an error, but nicely, if need be.
     *
     * @return false
     */
    protected function raiseFormulaError(string $errorMessage, int $code = 0, ?Throwable $exception = null): bool
    {
        $this->formulaError = $errorMessage;
        $suppress = $this->suppressFormulaErrors;
        $suppressed = $suppress ? ' $suppressed' : '';
        $this->debugLog->writeDebugLog("Raise Error$suppressed $errorMessage");
        if (!$suppress) {
            throw new Exception($errorMessage, $code, $exception);
        }

        return false;
    }

    /**
     * Extract range values.
     *
     * @param string $range String based range representation
     * @param ?Worksheet $worksheet Worksheet
     * @param bool $resetLog Flag indicating whether calculation log should be reset or not
     *
     * @return mixed[] Array of values in range if range contains more than one element. Otherwise, a single value is returned.
     */
    public function extractCellRange(string &$range = 'A1', ?Worksheet $worksheet = null, bool $resetLog = true, bool $createCell = false): array
    {
        // Return value
        /** @var mixed[][] */
        $returnValue = [];

        if ($worksheet !== null) {
            $worksheetName = $worksheet->getTitle();

            if (str_contains($range, '!')) {
                [$worksheetName, $range] = Worksheet::extractSheetTitle($range, true, true);
                $worksheet = ($this->spreadsheet === null) ? null : $this->spreadsheet->getSheetByName($worksheetName);
            }

            // Extract range
            $aReferences = Coordinate::extractAllCellReferencesInRange($range);
            $range = "'" . $worksheetName . "'" . '!' . $range;
            $currentCol = '';
            $currentRow = 0;
            if (!isset($aReferences[1])) {
                //    Single cell in range
                sscanf($aReferences[0], '%[A-Z]%d', $currentCol, $currentRow);
                /** @var string $currentCol */
                /** @var int $currentRow */
                if ($createCell && $worksheet !== null && !$worksheet->cellExists($aReferences[0])) {
                    $worksheet->setCellValue($aReferences[0], null);
                }
                if ($worksheet !== null && $worksheet->cellExists($aReferences[0])) {
                    $temp = $worksheet->getCell($aReferences[0])->getCalculatedValue($resetLog);
                    if ($this->getInstanceArrayReturnType() === self::RETURN_ARRAY_AS_ARRAY) {
                        while (is_array($temp)) {
                            $temp = array_shift($temp);
                        }
                    }
                    $returnValue[$currentRow][$currentCol] = $temp;
                } else {
                    $returnValue[$currentRow][$currentCol] = null;
                }
            } else {
                // Extract cell data for all cells in the range
                foreach ($aReferences as $reference) {
                    // Extract range
                    sscanf($reference, '%[A-Z]%d', $currentCol, $currentRow);
                    /** @var string $currentCol */
                    /** @var int $currentRow */
                    if ($createCell && $worksheet !== null && !$worksheet->cellExists($reference)) {
                        $worksheet->setCellValue($reference, null);
                    }
                    if ($worksheet !== null && $worksheet->cellExists($reference)) {
                        $temp = $worksheet->getCell($reference)->getCalculatedValue($resetLog);
                        if ($this->getInstanceArrayReturnType() === self::RETURN_ARRAY_AS_ARRAY) {
                            while (is_array($temp)) {
                                $temp = array_shift($temp);
                            }
                        }
                        $returnValue[$currentRow][$currentCol] = $temp;
                    } else {
                        $returnValue[$currentRow][$currentCol] = null;
                    }
                }
            }
        }

        return $returnValue;
    }

    /**
     * Extract range values.
     *
     * @param string $range String based range representation
     * @param null|Worksheet $worksheet Worksheet
     * @param bool $resetLog Flag indicating whether calculation log should be reset or not
     *
     * @return mixed[]|string Array of values in range if range contains more than one element. Otherwise, a single value is returned.
     */
    public function extractNamedRange(string &$range = 'A1', ?Worksheet $worksheet = null, bool $resetLog = true): string|array
    {
        // Return value
        $returnValue = [];

        if ($worksheet !== null) {
            if (str_contains($range, '!')) {
                [$worksheetName, $range] = Worksheet::extractSheetTitle($range, true, true);
                $worksheet = ($this->spreadsheet === null) ? null : $this->spreadsheet->getSheetByName($worksheetName);
            }

            // Named range?
            $namedRange = ($worksheet === null) ? null : DefinedName::resolveName($range, $worksheet);
            if ($namedRange === null) {
                return ExcelError::REF();
            }

            $worksheet = $namedRange->getWorksheet();
            $range = $namedRange->getValue();
            $splitRange = Coordinate::splitRange($range);
            //    Convert row and column references
            if ($worksheet !== null && ctype_alpha($splitRange[0][0])) {
                $range = $splitRange[0][0] . '1:' . $splitRange[0][1] . $worksheet->getHighestRow();
            } elseif ($worksheet !== null && ctype_digit($splitRange[0][0])) {
                $range = 'A' . $splitRange[0][0] . ':' . $worksheet->getHighestColumn() . $splitRange[0][1];
            }

            // Extract range
            $aReferences = Coordinate::extractAllCellReferencesInRange($range);
            if (!isset($aReferences[1])) {
                //    Single cell (or single column or row) in range
                [$currentCol, $currentRow] = Coordinate::coordinateFromString($aReferences[0]);
                /** @var mixed[][] $returnValue */
                if ($worksheet !== null && $worksheet->cellExists($aReferences[0])) {
                    $returnValue[$currentRow][$currentCol] = $worksheet->getCell($aReferences[0])->getCalculatedValue($resetLog);
                } else {
                    $returnValue[$currentRow][$currentCol] = null;
                }
            } else {
                // Extract cell data for all cells in the range
                foreach ($aReferences as $reference) {
                    // Extract range
                    [$currentCol, $currentRow] = Coordinate::coordinateFromString($reference);
                    if ($worksheet !== null && $worksheet->cellExists($reference)) {
                        $returnValue[$currentRow][$currentCol] = $worksheet->getCell($reference)->getCalculatedValue($resetLog);
                    } else {
                        $returnValue[$currentRow][$currentCol] = null;
                    }
                }
            }
        }

        return $returnValue;
    }

    /**
     * Is a specific function implemented?
     *
     * @param string $function Function Name
     */
    public function isImplemented(string $function): bool
    {
        $function = strtoupper($function);
        $phpSpreadsheetFunctions = &self::getFunctionsAddress();
        $notImplemented = !isset($phpSpreadsheetFunctions[$function]) || (is_array($phpSpreadsheetFunctions[$function]['functionCall']) && $phpSpreadsheetFunctions[$function]['functionCall'][1] === 'DUMMY');

        return !$notImplemented;
    }

    /**
     * Get a list of implemented Excel function names.
     *
     * @return string[]
     */
    public function getImplementedFunctionNames(): array
    {
        $returnValue = [];
        $phpSpreadsheetFunctions = &self::getFunctionsAddress();
        foreach ($phpSpreadsheetFunctions as $functionName => $function) {
            if ($this->isImplemented($functionName)) {
                $returnValue[] = $functionName;
            }
        }

        return $returnValue;
    }

    /**
     * @param string[] $functionCall
     * @param mixed[] $args
     * @param mixed[] $emptyArguments
     *
     * @return mixed[]
     */
    private function addDefaultArgumentValues(array $functionCall, array $args, array $emptyArguments): array
    {
        $reflector = new ReflectionMethod($functionCall[0], $functionCall[1]);
        $methodArguments = $reflector->getParameters();

        if (count($methodArguments) > 0) {
            // Apply any defaults for empty argument values
            foreach ($emptyArguments as $argumentId => $isArgumentEmpty) {
                if ($isArgumentEmpty === true) {
                    $reflectedArgumentId = count($args) - (int) $argumentId - 1;
                    if (
                        !array_key_exists($reflectedArgumentId, $methodArguments)
                        || $methodArguments[$reflectedArgumentId]->isVariadic()
                    ) {
                        break;
                    }

                    $args[$argumentId] = $this->getArgumentDefaultValue($methodArguments[$reflectedArgumentId]);
                }
            }
        }

        return $args;
    }

    private function getArgumentDefaultValue(ReflectionParameter $methodArgument): mixed
    {
        $defaultValue = null;

        if ($methodArgument->isDefaultValueAvailable()) {
            $defaultValue = $methodArgument->getDefaultValue();
            if ($methodArgument->isDefaultValueConstant()) {
                $constantName = $methodArgument->getDefaultValueConstantName() ?? '';
                // read constant value
                if (str_contains($constantName, '::')) {
                    [$className, $constantName] = explode('::', $constantName);
                    /** @var class-string $className */
                    $constantReflector = new ReflectionClassConstant($className, $constantName);

                    return $constantReflector->getValue();
                }

                return constant($constantName);
            }
        }

        return $defaultValue;
    }

    /**
     * INDEX, CHOOSE and IF can return a reference rather than a value,
     * which functions like OFFSET need in order to anchor on the right cell.
     *
     * @param mixed[] $args Evaluated arguments, in order
     * @param array<int, ?string> $argReferences Reference (if any) of each argument, keyed by position
     */
    private static function referenceReturnedByFunction(string $functionName, array $args, array $argReferences): ?string
    {
        $args = array_values($args);
        if ($functionName === 'CHOOSE') {
            $index = $args[0] ?? null;
            if (is_array($index) && self::countUpToTwoElements($index) === 1) {
                $index = Functions::flattenSingleValue($index);
            }
            if (is_numeric($index) && is_finite((float) $index) && (float) $index >= 1.0 && (float) $index < (float) PHP_INT_MAX) {
                return $argReferences[(int) $index] ?? null;
            }
        } elseif ($functionName === 'IF') {
            $condition = $args[0] ?? null;
            if (is_array($condition) && self::countUpToTwoElements($condition) === 1) {
                $condition = Functions::flattenSingleValue($condition);
            }
            if (is_bool($condition) || is_int($condition) || is_float($condition)) {
                return $argReferences[$condition ? 1 : 2] ?? null;
            }
        } elseif ($functionName === 'INDEX') {
            return self::indexReference($args, $argReferences[0] ?? null);
        }

        return null;
    }

    /** @param mixed[] $args */
    private static function indexReference(array $args, ?string $reference): ?string
    {
        if ($reference === null || !preg_match('/^(.*!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/i', $reference, $m)) {
            return null;
        }
        $row = $args[1] ?? 0;
        $column = $args[2] ?? null;
        if (is_array($row) && self::countUpToTwoElements($row) === 1) {
            $row = Functions::flattenSingleValue($row);
        }
        if (is_array($column) && self::countUpToTwoElements($column) === 1) {
            $column = Functions::flattenSingleValue($column);
        }
        if ($row === null) {
            $row = 0;
        }
        if (is_bool($row)) {
            $row = (int) $row;
        } elseif (is_float($row) || (is_string($row) && is_numeric($row))) {
            $floatRow = floor((float) $row);
            if (!is_finite($floatRow) || $floatRow < 0.0 || $floatRow >= (float) PHP_INT_MAX) {
                return null;
            }
            $row = (int) $floatRow;
        }
        if ($column !== null) {
            if (is_bool($column)) {
                $column = (int) $column;
            } elseif (is_float($column) || (is_string($column) && is_numeric($column))) {
                $floatCol = floor((float) $column);
                if (!is_finite($floatCol) || $floatCol < 0.0 || $floatCol >= (float) PHP_INT_MAX) {
                    return null;
                }
                $column = (int) $floatCol;
            }
        }
        if (!is_int($row) || ($column !== null && !is_int($column)) || $row < 0 || $column < 0) {
            return null;
        }
        $firstColumn = Coordinate::columnIndexFromString($m[2]);
        $firstRow = (int) $m[3];
        $lastColumn = ($m[4] ?? '') === '' ? $firstColumn : Coordinate::columnIndexFromString($m[4]);
        $lastRow = ($m[5] ?? '') === '' ? $firstRow : (int) $m[5];
        $rows = $lastRow - $firstRow + 1;
        $columns = $lastColumn - $firstColumn + 1;
        if ($column === null) {
            // A single row or column of data is indexed by the one argument
            if ($rows === 1 && $columns > 1) {
                [$row, $column] = [0, $row];
            } else {
                $column = $columns === 1 ? 1 : 0;
            }
        }
        if ($row > $rows || $column > $columns) {
            return null;
        }
        $startRow = $row === 0 ? $firstRow : $firstRow + $row - 1;
        $endRow = $row === 0 ? $lastRow : $startRow;
        $startColumn = $column === 0 ? $firstColumn : $firstColumn + $column - 1;
        $endColumn = $column === 0 ? $lastColumn : $startColumn;
        $start = Coordinate::stringFromColumnIndex($startColumn) . $startRow;
        $end = Coordinate::stringFromColumnIndex($endColumn) . $endRow;

        return $m[1] . ($start === $end ? $start : "$start:$end");
    }

    /**
     * Add cell reference if needed while making sure that it is the last argument.
     *
     * @param mixed[] $args
     * @param string|string[] $functionCall
     *
     * @return mixed[]
     */
    private function addCellReference(array $args, bool $passCellReference, array|string $functionCall, ?Cell $cell = null): array
    {
        if ($passCellReference) {
            if (is_array($functionCall)) {
                $className = $functionCall[0];
                $methodName = $functionCall[1];

                $reflectionMethod = new ReflectionMethod($className, $methodName);
                $argumentCount = count($reflectionMethod->getParameters());
                while (count($args) < $argumentCount - 1) {
                    $args[] = null;
                }
            }

            $args[] = $cell;
        }

        return $args;
    }

    private function evaluateDefinedName(Cell $cell, DefinedName $namedRange, Worksheet $cellWorksheet, Stack $stack, bool $ignoreScope = false): mixed
    {
        $definedNameScope = $namedRange->getScope();
        if ($definedNameScope !== null && $definedNameScope !== $cellWorksheet && !$ignoreScope) {
            // The defined name isn't in our current scope, so #REF
            $result = ExcelError::REF();
            $stack->push('Error', $result, $namedRange->getName());

            return $result;
        }

        $definedNameValue = $namedRange->getValue();
        $definedNameType = $namedRange->isFormula() ? 'Formula' : 'Range';
        if ($definedNameType === 'Range') {
            if (Preg::isMatch('/^(.*!)?(.*)$/', $definedNameValue, $matches)) {
                $matches2 = Preg::replace(
                    ['/ +/', '/,/'],
                    [' ∩ ', ' ∪ '],
                    trim($matches[2])
                );
                $definedNameValue = $matches[1] . $matches2;
            }
        }
        $definedNameWorksheet = $namedRange->getWorksheet();

        if ($definedNameValue[0] !== '=') {
            $definedNameValue = '=' . $definedNameValue;
        }

        $this->debugLog->writeDebugLog('Defined Name is a %s with a value of %s', $definedNameType, $definedNameValue);

        $originalCoordinate = $cell->getCoordinate();
        $recursiveCalculationCell = ($definedNameType !== 'Formula' && $definedNameWorksheet !== null && $definedNameWorksheet !== $cellWorksheet)
            ? $definedNameWorksheet->getCell('A1')
            : $cell;
        $recursiveCalculationCellAddress = $recursiveCalculationCell->getCoordinate();

        // Adjust relative references in ranges and formulae so that we execute the calculation for the correct rows and columns
        $definedNameValue = ReferenceHelper::getInstance()
            ->updateFormulaReferencesAnyWorksheet(
                $definedNameValue,
                Coordinate::columnIndexFromString(
                    $cell->getColumn()
                ) - 1,
                $cell->getRow() - 1
            );

        $this->debugLog->writeDebugLog('Value adjusted for relative references is %s', $definedNameValue);

        $recursiveCalculator = new self($this->spreadsheet);
        $recursiveCalculator->getDebugLog()->setWriteDebugLog($this->getDebugLog()->getWriteDebugLog());
        $recursiveCalculator->getDebugLog()->setEchoDebugLog($this->getDebugLog()->getEchoDebugLog());
        $result = $recursiveCalculator->calculateFormulaValue($definedNameValue, $recursiveCalculationCellAddress, $recursiveCalculationCell, true);
        $cellWorksheet->getCell($originalCoordinate);

        if ($this->getDebugLog()->getWriteDebugLog()) {
            $this->debugLog->mergeDebugLog(array_slice($recursiveCalculator->getDebugLog()->getLog(), 3));
            $this->debugLog->writeDebugLog('Evaluation Result for Named %s %s is %s', $definedNameType, $namedRange->getName(), $this->showTypeDetails($result));
        }

        $y = $namedRange->getWorksheet()?->getTitle();
        $x = $namedRange->getLocalOnly();
        $definedRef = ($x && $y !== null) ? "'$y'!" . $namedRange->getName() : $namedRange->getName();
        $definedStackItem = $stack->getStackItem('Defined Name', $result, $definedRef);
        $definedTargetSheet = $recursiveCalculator->lastFormulaResultTargetSheet ?? $namedRange->getWorksheet();
        if ($definedTargetSheet !== null) {
            $definedStackItem['targetSheet'] = $definedTargetSheet;
        }
        if ($recursiveCalculator->lastFormulaResultTextMask !== false) {
            $definedStackItem['textMask'] = $recursiveCalculator->lastFormulaResultTextMask;
        }
        $stack->pushStackItem($definedStackItem);

        return $result;
    }

    public function setSuppressFormulaErrors(bool $suppressFormulaErrors): self
    {
        if ($this->suppressFormulaErrors !== $suppressFormulaErrors) {
            $this->suppressFormulaErrors = $suppressFormulaErrors;
            $this->clearCalculationCache();
        }

        return $this;
    }

    public function getSuppressFormulaErrors(): bool
    {
        return $this->suppressFormulaErrors;
    }

    public static function boolToString(mixed $operand1): mixed
    {
        if (is_bool($operand1)) {
            $operand1 = ($operand1) ? self::$localeBoolean['TRUE'] : self::$localeBoolean['FALSE'];
        } elseif ($operand1 === null) {
            $operand1 = '';
        }

        return $operand1;
    }

    /** @internal */
    public function wasLastFormulaResultTextCell(): bool
    {
        return $this->lastFormulaResultIsTextCell;
    }

    /** @internal */
    public function wasLastFormulaResultUnwrappedCell(): bool
    {
        return $this->lastFormulaResultIsUnwrappedCell;
    }

    /** @internal */
    public function clearCellResultIsText(string $worksheetTitle, string $coordinate): void
    {
        $this->lastFormulaResultIsTextCell = false;
        $this->lastFormulaResultTextMask = false;
        unset($this->cellResultIsTextCache[$worksheetTitle][strtoupper($coordinate)]);
    }

    /**
     * @internal
     *
     * @return array<int|string, mixed>|bool
     */
    public function getCellAnchorTextMask(string $worksheetTitle, string $coordinate, mixed $result = null): array|bool
    {
        $mask = $this->cellAnchorTextMaskCache[$worksheetTitle][strtoupper($coordinate)] ?? false;

        return $result !== null ? self::alignMaskToResultShape($mask, $result) : $mask;
    }

    private static function isCoordinateTextCell(?Worksheet $sheet, ?string $cellRef): bool
    {
        if ($sheet === null || $cellRef === null || $cellRef === '') {
            return false;
        }
        $rangeParts = explode(':', $cellRef);
        $firstPart = $rangeParts[0];
        if (str_contains($firstPart, '!')) {
            [, $firstPart] = Worksheet::extractSheetTitle($firstPart, true, true);
            $firstPart = is_string($firstPart) ? $firstPart : '';
        }
        $coord = strtoupper(str_replace('$', '', $firstPart));
        if (isset($rangeParts[1])) {
            $secondPart = $rangeParts[1];
            if (str_contains($secondPart, '!')) {
                [, $secondPart] = Worksheet::extractSheetTitle($secondPart, true, true);
                $secondPart = is_string($secondPart) ? $secondPart : '';
            }
            if (strtoupper(str_replace('$', '', $secondPart)) !== $coord) {
                return false;
            }
        }
        if ($coord === '' || preg_match('/^[A-Z]{1,3}\d+$/i', $coord) !== 1 || !$sheet->cellExists($coord)) {
            return false;
        }

        $cell = $sheet->getCell($coord);
        $dataType = $cell->getDataType();
        if (in_array($dataType, [DataType::TYPE_STRING, DataType::TYPE_STRING2, DataType::TYPE_INLINE], true)) {
            return true;
        }
        if ($dataType === DataType::TYPE_FORMULA) {
            $parent = $sheet->getParent();
            if ($parent !== null) {
                return self::isFirstElementTrueTextMask(self::getInstance($parent)->cellResultIsTextCache[$sheet->getTitle()][$coord] ?? false);
            }
        }

        return false;
    }

    /**
     * @param mixed[] $args
     * @param array<int, ?string> $argReferences
     * @param array<int, ?Worksheet> $argTargetSheets
     */
    private function resolveFunctionTargetSheet(
        string $functionName,
        array $args,
        array $argReferences,
        array $argTargetSheets,
        ?Worksheet $pCellWorksheet
    ): ?Worksheet {
        if ($functionName === 'INDIRECT') {
            $orderedArgs = array_values($args);
            $addr = Functions::flattenSingleValue($orderedArgs[0] ?? null);
            if (!is_string($addr) || $addr === '') {
                return null;
            }
            if (str_contains($addr, '!')) {
                [$sheetName, $namePart] = Worksheet::extractSheetTitle($addr, true, true);
                if (is_string($sheetName) && $sheetName !== '' && $this->spreadsheet !== null) {
                    $sheetObj = $this->spreadsheet->getSheetByName($sheetName);
                    if ($sheetObj !== null && is_string($namePart) && $namePart !== '') {
                        $definedName = DefinedName::resolveName($namePart, $sheetObj, $sheetName);
                        if ($definedName !== null) {
                            return $this->resolveDefinedNameTargetSheet($definedName);
                        }
                    }

                    return $sheetObj;
                }

                return null;
            }
            if ($pCellWorksheet !== null) {
                $definedName = DefinedName::resolveName($addr, $pCellWorksheet);
                if ($definedName !== null) {
                    return $this->resolveDefinedNameTargetSheet($definedName);
                }
            }

            return $pCellWorksheet;
        }

        if ($functionName === 'OFFSET' || $functionName === 'INDEX') {
            if (($argTargetSheets[0] ?? null) instanceof Worksheet) {
                return $argTargetSheets[0];
            }
            $ref0 = $argReferences[0] ?? null;
            if (!is_string($ref0) || $ref0 === '') {
                return null;
            }
            if (str_contains($ref0, '!')) {
                [$sheetName, $namePart] = Worksheet::extractSheetTitle($ref0, true, true);
                if (is_string($sheetName) && $sheetName !== '' && $this->spreadsheet !== null) {
                    $sheetObj = $this->spreadsheet->getSheetByName($sheetName);
                    if ($sheetObj !== null && is_string($namePart) && $namePart !== '') {
                        $definedName = DefinedName::resolveName($namePart, $sheetObj, $sheetName);
                        if ($definedName !== null) {
                            return $this->resolveDefinedNameTargetSheet($definedName);
                        }
                    }

                    return $sheetObj;
                }

                return null;
            }
            if ($pCellWorksheet !== null) {
                $definedName = DefinedName::resolveName($ref0, $pCellWorksheet);
                if ($definedName !== null) {
                    return $this->resolveDefinedNameTargetSheet($definedName);
                }
            }

            return $pCellWorksheet;
        }

        $orderedArgs = array_values($args);
        if ($functionName === 'IF' && count($orderedArgs) >= 2) {
            $cond = Functions::flattenSingleValue($orderedArgs[0]);
            if (is_string($cond) && Information\ErrorValue::isError($cond, true)) {
                return null;
            }
            $branchIdx = ($cond === null || (bool) $cond) ? 1 : 2;

            return $argTargetSheets[$branchIdx] ?? null;
        }
        if ($functionName === 'CHOOSE' && count($orderedArgs) >= 2) {
            $index = Functions::flattenSingleValue($orderedArgs[0]);
            if (is_numeric($index) && is_finite((float) $index) && (float) $index >= 1.0 && (float) $index < (float) PHP_INT_MAX) {
                return $argTargetSheets[(int) $index] ?? null;
            }
        }
        if (in_array($functionName, ['IFERROR', 'IFNA'], true) && count($orderedArgs) >= 2) {
            $primary = Functions::flattenSingleValue($orderedArgs[0]);
            $isPrimaryError = $functionName === 'IFERROR'
                ? Information\ErrorValue::isError($primary)
                : ($primary === ExcelError::NA());

            return $argTargetSheets[$isPrimaryError ? 1 : 0] ?? null;
        }

        return null;
    }

    private function resolveDefinedNameTargetSheet(DefinedName $definedName): ?Worksheet
    {
        $defVal = ltrim($definedName->getValue(), '=');
        if (str_contains($defVal, '!')) {
            [$defSheetName] = Worksheet::extractSheetTitle($defVal, true, true);
            if (is_string($defSheetName) && $defSheetName !== '' && $this->spreadsheet !== null) {
                $sheetFromValue = $this->spreadsheet->getSheetByName($defSheetName);
                if ($sheetFromValue !== null) {
                    return $sheetFromValue;
                }
            }
        }

        return $definedName->getWorksheet();
    }

    private static function isQuotedLiteralToken(mixed $value): bool
    {
        return is_string($value)
            && strlen($value) >= 2
            && $value[0] === self::FORMULA_STRING_QUOTE
            && str_ends_with($value, self::FORMULA_STRING_QUOTE)
            && substr($value, 1, -1) !== Functions::NOT_YET_IMPLEMENTED;
    }

    /**
     * @param ?mixed[] $item
     *
     * @return array<int|string, mixed>|bool
     */
    private static function extractTextMaskFromStackItem(?array $item): array|bool
    {
        if (!is_array($item)) {
            return false;
        }
        if (isset($item['textMask']) && (is_bool($item['textMask']) || is_array($item['textMask']))) {
            return $item['textMask'];
        }

        return self::isQuotedLiteralToken($item['value'] ?? null);
    }

    /** @param array<int|string, mixed>|bool $mask */
    private static function isFirstElementTrueTextMask(array|bool $mask): bool
    {
        $cur = $mask;
        while (is_array($cur)) {
            $firstKey = array_key_first($cur);
            if ($firstKey === null) {
                return false;
            }
            $cur = $cur[$firstKey];
        }

        return $cur === true;
    }

    /**
     * Expand a boolean text mask to match the exact nested array shape of a value.
     *
     * @param mixed[] $shape
     *
     * @return array<int|string, mixed>
     */
    private static function expandBoolMaskToShape(bool $flag, array $shape): array
    {
        $out = [];
        foreach ($shape as $k => $v) {
            $out[$k] = is_array($v) ? self::expandBoolMaskToShape($flag, $v) : $flag;
        }

        return $out;
    }

    /**
     * Recursively check whether a structured text mask contains at least one true leaf.
     *
     * @param array<int|string, mixed>|bool $mask
     */
    private static function maskContainsTrue(array|bool $mask): bool
    {
        if (!is_array($mask)) {
            return $mask === true;
        }
        foreach ($mask as $child) {
            if (is_array($child)) {
                if (self::maskContainsTrue($child)) {
                    return true;
                }
            } elseif ($child === true) {
                return true;
            }
        }

        return false;
    }

    /**
     * Depth-first count of leaf elements in a possibly nested array, stopping at 2 (O(1)).
     *
     * @param mixed[] $value
     */
    private static function countUpToTwoElements(array $value, int &$count = 0): int
    {
        foreach ($value as $item) {
            if (is_array($item)) {
                self::countUpToTwoElements($item, $count);
                if ($count >= 2) {
                    return 2;
                }
            } else {
                ++$count;
                if ($count >= 2) {
                    return 2;
                }
            }
        }

        return $count;
    }

    /**
     * Linear-time O(N) leaf boolean collector for structured text masks.
     *
     * @param array<int|string, mixed> $mask
     *
     * @return list<bool>
     */
    private static function collectFlatMask(array $mask): array
    {
        $out = [];
        $walk = static function (mixed $node) use (&$walk, &$out): void {
            if (is_array($node)) {
                foreach ($node as $child) {
                    $walk($child);
                }
            } else {
                $out[] = ($node === true);
            }
        };
        $walk($mask);

        return $out;
    }

    /**
     * @return array<int, array<int, mixed>>
     */
    private static function normalizeValueGrid(mixed $value, int $rows, int $columns): array
    {
        if (!is_array($value)) {
            return array_fill(0, $rows, array_fill(0, $columns, $value));
        }
        $hasArrayRow = false;
        foreach ($value as $elem) {
            if (is_array($elem)) {
                $hasArrayRow = true;

                break;
            }
        }
        $srcRows = [];
        if ($hasArrayRow) {
            foreach ($value as $r) {
                $srcRows[] = is_array($r) ? array_values($r) : [$r];
            }
        } else {
            foreach ($value as $v) {
                $srcRows[] = [$v];
            }
        }
        $srcRowCount = count($srcRows);
        $grid = [];
        for ($r = 0; $r < $rows; ++$r) {
            $rowSrc = $srcRowCount === 1 ? $srcRows[0] : ($srcRows[$r] ?? []);
            $srcColCount = count($rowSrc);
            $gridRow = [];
            for ($c = 0; $c < $columns; ++$c) {
                $gridRow[$c] = $srcColCount === 1 ? $rowSrc[0] : ($rowSrc[$c] ?? null);
            }
            $grid[$r] = $gridRow;
        }

        return $grid;
    }

    /**
     * @param mixed[] $result
     *
     * @return array{int, int}
     */
    private static function gridDimensions(array $result): array
    {
        if ($result === []) {
            return [0, 0];
        }
        $first = reset($result);
        if (is_array($first)) {
            return [count($result), count($first)];
        }

        return [count($result), 1];
    }

    /**
     * @param array<int|string, mixed>|bool $mask
     *
     * @return array<int|string, mixed>|bool
     */
    private static function indexMaskAt(array|bool $mask, int|string $key): array|bool
    {
        if (!is_array($mask)) {
            return $mask;
        }
        $val = $mask[$key] ?? false;

        return (is_bool($val) || is_array($val)) ? $val : false;
    }

    /**
     * @param array<int|string, mixed>|bool $mask
     *
     * @return array<int, array<int, mixed>>
     */
    private static function normalizeMaskGrid(array|bool $mask, int $rows, int $columns): array
    {
        if (!is_array($mask)) {
            return array_fill(0, $rows, array_fill(0, $columns, $mask));
        }
        $hasArrayRow = false;
        foreach ($mask as $elem) {
            if (is_array($elem)) {
                $hasArrayRow = true;

                break;
            }
        }
        $srcRows = [];
        if ($hasArrayRow) {
            foreach ($mask as $r) {
                if (is_array($r)) {
                    $srcRows[] = array_values($r);
                } else {
                    $srcRows[] = [$r === true];
                }
            }
        } else {
            foreach ($mask as $v) {
                $srcRows[] = [$v === true];
            }
        }
        $srcRowCount = count($srcRows);
        $grid = [];
        for ($r = 0; $r < $rows; ++$r) {
            $rowSrc = $srcRowCount === 1 ? $srcRows[0] : ($srcRows[$r] ?? []);
            $srcColCount = count($rowSrc);
            $gridRow = [];
            for ($c = 0; $c < $columns; ++$c) {
                $gridRow[$c] = $srcColCount === 1 ? ($rowSrc[0] ?? false) : ($rowSrc[$c] ?? false);
            }
            $grid[$r] = $gridRow;
        }

        return $grid;
    }

    /** @return array<int|string, mixed>|bool */
    private static function buildRangeTextMask(mixed $rangeValues, ?Worksheet $sheet): array|bool
    {
        if (!is_array($rangeValues) || $sheet === null) {
            return false;
        }
        $mask = [];
        $hasText = false;
        foreach ($rangeValues as $rKey => $row) {
            if (!is_int($rKey) || $rKey < 1 || !is_array($row)) {
                return false;
            }
            $rowMask = [];
            foreach ($row as $cKey => $ignored) {
                $isText = is_string($cKey) && self::isCoordinateTextCell($sheet, $cKey . $rKey);
                $rowMask[$cKey] = $isText;
                if ($isText) {
                    $hasText = true;
                }
            }
            $mask[$rKey] = $rowMask;
        }

        return $hasText ? $mask : false;
    }

    /**
     * @param mixed[] $args
     * @param array<int, array<int|string, mixed>|bool> $argTextMasks
     * @param array<int, ?string> $argReferences
     * @param array<int, ?Worksheet> $argTargetSheets
     *
     * @return array<int|string, mixed>|bool
     */
    private function resolveFunctionTextMask(
        string $functionName,
        array $args,
        array $argTextMasks,
        mixed $result,
        ?Worksheet $targetSheet,
        array $argReferences = [],
        array $argTargetSheets = []
    ): array|bool {
        if ($functionName === 'ANCHORARRAY') {
            if (!is_array($result)) {
                return false;
            }
            $anchorRef = $argReferences[0] ?? null;
            $anchorSheet = $argTargetSheets[0] ?? $targetSheet;
            if (!is_string($anchorRef) || $anchorSheet === null) {
                return false;
            }
            $coord = $anchorRef;
            if (str_contains($coord, '!')) {
                [$sheetName, $cellPart] = Worksheet::extractSheetTitle($coord, true, true);
                if (is_string($sheetName) && $sheetName !== '') {
                    $resolvedSheet = $anchorSheet->getParent()?->getSheetByName($sheetName);
                    if ($resolvedSheet === null) {
                        return false;
                    }
                    $anchorSheet = $resolvedSheet;
                }
                $coord = is_string($cellPart) ? $cellPart : '';
            }
            $coord = strtoupper(str_replace('$', '', $coord));
            if ($coord === '' || preg_match('/^[A-Z]{1,3}\d+$/', $coord) !== 1 || !$anchorSheet->cellExists($coord)) {
                return false;
            }
            $anchorCell = $anchorSheet->getCell($coord);
            if ($anchorCell->getDataType() === DataType::TYPE_FORMULA) {
                $cachedMask = $this->cellAnchorTextMaskCache[$anchorSheet->getTitle()][$coord] ?? false;

                return self::alignMaskToResultShape($cachedMask, $result);
            }

            return false;
        }
        if ($functionName === 'MKMATRIX' && is_array($result)) {
            $hasText = false;
            $n = count($result);
            for ($i = 0; $i < $n; ++$i) {
                $elemMask = $argTextMasks[$i] ?? false;
                if ($elemMask === true || is_array($elemMask)) {
                    $hasText = true;

                    break;
                }
            }
            if (!$hasText) {
                return false;
            }
            $mask = [];
            $i = 0;
            foreach ($result as $key => $elemVal) {
                $elemMask = $argTextMasks[$i] ?? false;
                if (is_bool($elemMask) && is_array($elemVal)) {
                    $elemMask = self::expandBoolMaskToShape($elemMask, $elemVal);
                }
                $mask[$key] = $elemMask;
                ++$i;
            }

            return $mask;
        }

        if ($functionName === 'INDIRECT' || $functionName === 'OFFSET') {
            if ($targetSheet === null) {
                return false;
            }
            if (is_array($result)) {
                return self::buildRangeTextMask($result, $targetSheet);
            }

            return false;
        }

        if ($functionName === 'INDEX') {
            $orderedArgs = array_values($args);
            $matrixArg = $orderedArgs[0] ?? null;
            $matrixMask = $argTextMasks[0] ?? false;
            $precomputedSrcMask = is_array($matrixArg)
                ? (is_array($matrixMask) ? $matrixMask : ($matrixMask === true ? true : self::buildRangeTextMask($matrixArg, $targetSheet)))
                : $matrixMask;
            if ($precomputedSrcMask === false) {
                return false;
            }
            $rawRowArg = array_key_exists(1, $orderedArgs) ? $orderedArgs[1] : 0;
            $rawColArg = array_key_exists(2, $orderedArgs) ? $orderedArgs[2] : null;
            if (is_array($rawRowArg) && self::countUpToTwoElements($rawRowArg) === 1) {
                $rawRowArg = Functions::flattenSingleValue($rawRowArg);
            }
            if (is_array($rawColArg) && self::countUpToTwoElements($rawColArg) === 1) {
                $rawColArg = Functions::flattenSingleValue($rawColArg);
            }
            if (is_array($rawRowArg) || is_array($rawColArg)) {
                if (!is_array($result)) {
                    return false;
                }
                [$rows, $cols] = self::gridDimensions($result);
                $rowGrid = self::normalizeValueGrid($rawRowArg, $rows, $cols);
                $colGrid = self::normalizeValueGrid($rawColArg, $rows, $cols);
                $precomputedRowKeys = is_array($matrixArg) ? array_keys($matrixArg) : null;
                $precomputedColKeys = (is_array($matrixArg) && $precomputedRowKeys !== null && $precomputedRowKeys !== [] && is_array($matrixArg[$precomputedRowKeys[0]]))
                    ? array_keys($matrixArg[$precomputedRowKeys[0]])
                    : null;
                $maskGrid = [];
                $hasText = false;
                $rIdx = 0;
                foreach ($result as $rKey => $rowVal) {
                    if (is_array($rowVal)) {
                        $rowMask = [];
                        $cIdx = 0;
                        foreach ($rowVal as $cKey => $ignored) {
                            $elemMask = self::resolveScalarIndexTextMask(
                                $matrixArg,
                                $precomputedSrcMask,
                                $rowGrid[$rIdx][$cIdx] ?? null,
                                $colGrid[$rIdx][$cIdx] ?? null,
                                $precomputedRowKeys,
                                $precomputedColKeys
                            );
                            $rowMask[$cKey] = $elemMask;
                            if ($elemMask === true || is_array($elemMask)) {
                                $hasText = true;
                            }
                            ++$cIdx;
                        }
                        $maskGrid[$rKey] = $rowMask;
                    } else {
                        $elemMask = self::resolveScalarIndexTextMask(
                            $matrixArg,
                            $precomputedSrcMask,
                            $rowGrid[$rIdx][0] ?? null,
                            $colGrid[$rIdx][0] ?? null,
                            $precomputedRowKeys,
                            $precomputedColKeys
                        );
                        $maskGrid[$rKey] = $elemMask;
                        if ($elemMask === true || is_array($elemMask)) {
                            $hasText = true;
                        }
                    }
                    ++$rIdx;
                }

                return $hasText ? $maskGrid : false;
            }

            return self::alignMaskToResultShape(
                self::resolveScalarIndexTextMask($matrixArg, $precomputedSrcMask, $rawRowArg, $rawColArg),
                $result
            );
        }

        $orderedArgs = array_values($args);
        if ($functionName === 'IF' && count($orderedArgs) >= 2) {
            return self::resolveIfTextMask($orderedArgs[0], $argTextMasks[1] ?? false, $argTextMasks[2] ?? false, $result);
        }
        if ($functionName === 'CHOOSE' && count($orderedArgs) >= 2) {
            return self::resolveChooseTextMask($orderedArgs[0], $argTextMasks, $result);
        }
        if (in_array($functionName, ['IFERROR', 'IFNA'], true) && count($orderedArgs) >= 2) {
            return self::resolveIfErrorOrNaTextMask($functionName, $orderedArgs[0], $argTextMasks[0] ?? false, $argTextMasks[1] ?? false, $result);
        }

        return false;
    }

    /**
     * @param array<int|string, mixed>|bool $trueMask
     * @param array<int|string, mixed>|bool $falseMask
     *
     * @return array<int|string, mixed>|bool
     */
    private static function resolveIfTextMask(mixed $condArg, array|bool $trueMask, array|bool $falseMask, mixed $result): array|bool
    {
        if (is_array($condArg) && self::countUpToTwoElements($condArg) === 1) {
            $condArg = Functions::flattenSingleValue($condArg);
        }
        if (!is_array($condArg)) {
            if (is_string($condArg) && Information\ErrorValue::isError($condArg, true)) {
                return false;
            }
            $chosen = ($condArg === null || (bool) $condArg) ? $trueMask : $falseMask;

            return is_array($result)
                ? self::alignMaskToResultShape($chosen, $result)
                : (is_array($chosen) ? (Functions::flattenSingleValue($chosen) === true) : $chosen);
        }
        if (!is_array($result)) {
            return false;
        }
        $condIs1D = $condArg !== [] && !is_array(reset($condArg));
        if ($condIs1D) {
            $condVals = array_values($condArg);
            $trueVals = is_array($trueMask) ? array_values($trueMask) : [];
            $falseVals = is_array($falseMask) ? array_values($falseMask) : [];
            $trueScalar = is_bool($trueMask) ? $trueMask : false;
            $falseScalar = is_bool($falseMask) ? $falseMask : false;
            $maskGrid = [];
            $hasText = false;
            $rIdx = 0;
            foreach ($result as $rKey => $elemVal) {
                $cVal = $condVals[$rIdx] ?? null;
                $rawT = array_key_exists($rIdx, $trueVals) ? $trueVals[$rIdx] : $trueScalar;
                $tMask = (is_bool($rawT) || is_array($rawT)) ? $rawT : false;
                $rawF = array_key_exists($rIdx, $falseVals) ? $falseVals[$rIdx] : $falseScalar;
                $fMask = (is_bool($rawF) || is_array($rawF)) ? $rawF : false;
                if (is_array($cVal)) {
                    $elemMask = self::resolveIfTextMask($cVal, $tMask, $fMask, $elemVal);
                } else {
                    $elemMask = (is_string($cVal) && Information\ErrorValue::isError($cVal, true))
                        ? false
                        : self::alignMaskToResultShape(($cVal === null || (bool) $cVal) ? $tMask : $fMask, $elemVal);
                }
                $maskGrid[$rKey] = $elemMask;
                if (self::maskContainsTrue($elemMask)) {
                    $hasText = true;
                }
                ++$rIdx;
            }

            return $hasText ? $maskGrid : false;
        }
        [$rows, $cols] = self::gridDimensions($result);
        $condGrid = self::normalizeValueGrid($condArg, $rows, $cols);
        $trueGrid = self::normalizeMaskGrid($trueMask, $rows, $cols);
        $falseGrid = self::normalizeMaskGrid($falseMask, $rows, $cols);
        $maskGrid = [];
        $hasText = false;
        $rIdx = 0;
        foreach ($result as $rKey => $rowVal) {
            if (is_array($rowVal)) {
                $rowMask = [];
                $cIdx = 0;
                foreach ($rowVal as $cKey => $cellResult) {
                    $cVal = $condGrid[$rIdx][$cIdx] ?? null;
                    $rawT = $trueGrid[$rIdx][$cIdx] ?? false;
                    $tMask = (is_bool($rawT) || is_array($rawT)) ? $rawT : false;
                    $rawF = $falseGrid[$rIdx][$cIdx] ?? false;
                    $fMask = (is_bool($rawF) || is_array($rawF)) ? $rawF : false;
                    if (is_array($cVal)) {
                        $elemMask = self::resolveIfTextMask($cVal, $tMask, $fMask, $cellResult);
                    } else {
                        $elemMask = (is_string($cVal) && Information\ErrorValue::isError($cVal, true))
                            ? false
                            : self::alignMaskToResultShape(($cVal === null || (bool) $cVal) ? $tMask : $fMask, $cellResult);
                    }
                    $rowMask[$cKey] = $elemMask;
                    if (self::maskContainsTrue($elemMask)) {
                        $hasText = true;
                    }
                    ++$cIdx;
                }
                $maskGrid[$rKey] = $rowMask;
            } else {
                $cVal = $condGrid[$rIdx][0] ?? null;
                $rawT = $trueGrid[$rIdx][0] ?? false;
                $tMask = (is_bool($rawT) || is_array($rawT)) ? $rawT : false;
                $rawF = $falseGrid[$rIdx][0] ?? false;
                $fMask = (is_bool($rawF) || is_array($rawF)) ? $rawF : false;
                if (is_array($cVal)) {
                    $elemMask = self::resolveIfTextMask($cVal, $tMask, $fMask, $rowVal);
                } else {
                    $elemMask = (is_string($cVal) && Information\ErrorValue::isError($cVal, true))
                        ? false
                        : self::alignMaskToResultShape(($cVal === null || (bool) $cVal) ? $tMask : $fMask, $rowVal);
                }
                $maskGrid[$rKey] = $elemMask;
                if (self::maskContainsTrue($elemMask)) {
                    $hasText = true;
                }
            }
            ++$rIdx;
        }

        return $hasText ? $maskGrid : false;
    }

    /**
     * @param array<int, array<int|string, mixed>|bool> $argTextMasks
     *
     * @return array<int|string, mixed>|bool
     */
    private static function resolveChooseTextMask(mixed $indexArg, array $argTextMasks, mixed $result): array|bool
    {
        if (is_array($indexArg) && self::countUpToTwoElements($indexArg) === 1) {
            $indexArg = Functions::flattenSingleValue($indexArg);
        }
        if (!is_array($indexArg)) {
            if (is_numeric($indexArg) && is_finite((float) $indexArg) && (float) $indexArg >= 1.0 && (float) $indexArg < (float) PHP_INT_MAX) {
                $chosen = $argTextMasks[(int) $indexArg] ?? false;

                return is_array($result)
                    ? self::alignMaskToResultShape($chosen, $result)
                    : (is_array($chosen) ? (Functions::flattenSingleValue($chosen) === true) : $chosen);
            }

            return false;
        }
        if (!is_array($result)) {
            return false;
        }
        $indexIs1D = $indexArg !== [] && !is_array(reset($indexArg));
        if ($indexIs1D) {
            $indexVals = array_values($indexArg);
            $maskGrid = [];
            $hasText = false;
            $rIdx = 0;
            foreach ($result as $rKey => $elemVal) {
                $iVal = $indexVals[$rIdx] ?? null;
                if (is_array($iVal)) {
                    $elemMask = self::resolveChooseTextMask($iVal, $argTextMasks, $elemVal);
                } elseif (is_numeric($iVal) && is_finite((float) $iVal) && (float) $iVal >= 1.0 && (float) $iVal < (float) PHP_INT_MAX) {
                    $elemMask = self::alignMaskToResultShape($argTextMasks[(int) $iVal] ?? false, $elemVal);
                } else {
                    $elemMask = false;
                }
                $maskGrid[$rKey] = $elemMask;
                if (self::maskContainsTrue($elemMask)) {
                    $hasText = true;
                }
                ++$rIdx;
            }

            return $hasText ? $maskGrid : false;
        }
        [$rows, $cols] = self::gridDimensions($result);
        $indexGrid = self::normalizeValueGrid($indexArg, $rows, $cols);
        $maskGrid = [];
        $hasText = false;
        $rIdx = 0;
        foreach ($result as $rKey => $rowVal) {
            if (is_array($rowVal)) {
                $rowMask = [];
                $cIdx = 0;
                foreach ($rowVal as $cKey => $cellResult) {
                    $iVal = $indexGrid[$rIdx][$cIdx] ?? null;
                    if (is_array($iVal)) {
                        $elemMask = self::resolveChooseTextMask($iVal, $argTextMasks, $cellResult);
                    } elseif (is_numeric($iVal) && is_finite((float) $iVal) && (float) $iVal >= 1.0 && (float) $iVal < (float) PHP_INT_MAX) {
                        $elemMask = self::alignMaskToResultShape($argTextMasks[(int) $iVal] ?? false, $cellResult);
                    } else {
                        $elemMask = false;
                    }
                    $rowMask[$cKey] = $elemMask;
                    if (self::maskContainsTrue($elemMask)) {
                        $hasText = true;
                    }
                    ++$cIdx;
                }
                $maskGrid[$rKey] = $rowMask;
            } else {
                $iVal = $indexGrid[$rIdx][0] ?? null;
                if (is_array($iVal)) {
                    $elemMask = self::resolveChooseTextMask($iVal, $argTextMasks, $rowVal);
                } elseif (is_numeric($iVal) && is_finite((float) $iVal) && (float) $iVal >= 1.0 && (float) $iVal < (float) PHP_INT_MAX) {
                    $elemMask = self::alignMaskToResultShape($argTextMasks[(int) $iVal] ?? false, $rowVal);
                } else {
                    $elemMask = false;
                }
                $maskGrid[$rKey] = $elemMask;
                if (self::maskContainsTrue($elemMask)) {
                    $hasText = true;
                }
            }
            ++$rIdx;
        }

        return $hasText ? $maskGrid : false;
    }

    /**
     * @param array<int|string, mixed>|bool $primaryMask
     * @param array<int|string, mixed>|bool $fallbackMask
     *
     * @return array<int|string, mixed>|bool
     */
    private static function resolveIfErrorOrNaTextMask(
        string $functionName,
        mixed $primaryArg,
        array|bool $primaryMask,
        array|bool $fallbackMask,
        mixed $result
    ): array|bool {
        if (is_array($primaryArg) && self::countUpToTwoElements($primaryArg) === 1) {
            $primaryArg = Functions::flattenSingleValue($primaryArg);
        }
        if (!is_array($primaryArg)) {
            $isPrimaryError = $functionName === 'IFERROR'
                ? Information\ErrorValue::isError($primaryArg)
                : ($primaryArg === ExcelError::NA());
            $chosen = $isPrimaryError ? $fallbackMask : $primaryMask;

            return is_array($result)
                ? self::alignMaskToResultShape($chosen, $result)
                : (is_array($chosen) ? (Functions::flattenSingleValue($chosen) === true) : $chosen);
        }
        if (!is_array($result)) {
            $p0 = Functions::flattenSingleValue($primaryArg);
            $isPrimaryError = $functionName === 'IFERROR'
                ? Information\ErrorValue::isError($p0)
                : ($p0 === ExcelError::NA());
            $chosen = $isPrimaryError ? $fallbackMask : $primaryMask;

            return is_array($chosen) ? (Functions::flattenSingleValue($chosen) === true) : $chosen;
        }
        $primaryIs1D = $primaryArg !== [] && !is_array(reset($primaryArg));
        if ($primaryIs1D) {
            $primaryVals = array_values($primaryArg);
            $primaryMasks = is_array($primaryMask) ? array_values($primaryMask) : [];
            $primaryMaskScalar = is_bool($primaryMask) ? $primaryMask : false;
            $maskGrid = [];
            $hasText = false;
            $rIdx = 0;
            foreach ($result as $rKey => $elemVal) {
                $pVal = $primaryVals[$rIdx] ?? null;
                $rawPrimaryMask = array_key_exists($rIdx, $primaryMasks) ? $primaryMasks[$rIdx] : $primaryMaskScalar;
                $pCellMask = (is_bool($rawPrimaryMask) || is_array($rawPrimaryMask)) ? $rawPrimaryMask : false;
                if (is_array($pVal)) {
                    $elemMask = self::resolveIfErrorOrNaTextMask($functionName, $pVal, $pCellMask, $fallbackMask, $elemVal);
                } else {
                    $isErr = $functionName === 'IFERROR'
                        ? Information\ErrorValue::isError($pVal)
                        : ($pVal === ExcelError::NA());
                    $elemMask = self::alignMaskToResultShape($isErr ? $fallbackMask : $pCellMask, $elemVal);
                }
                $maskGrid[$rKey] = $elemMask;
                if (self::maskContainsTrue($elemMask)) {
                    $hasText = true;
                }
                ++$rIdx;
            }

            return $hasText ? $maskGrid : false;
        }
        [$rows, $cols] = self::gridDimensions($result);
        $primaryGrid = self::normalizeValueGrid($primaryArg, $rows, $cols);
        $primaryMaskGrid = self::normalizeMaskGrid($primaryMask, $rows, $cols);
        $maskGrid = [];
        $hasText = false;
        $rIdx = 0;
        foreach ($result as $rKey => $rowVal) {
            if (is_array($rowVal)) {
                $rowMask = [];
                $cIdx = 0;
                foreach ($rowVal as $cKey => $cellResult) {
                    $pVal = $primaryGrid[$rIdx][$cIdx] ?? null;
                    $rawPrimaryMask = $primaryMaskGrid[$rIdx][$cIdx] ?? false;
                    $pCellMask = (is_bool($rawPrimaryMask) || is_array($rawPrimaryMask)) ? $rawPrimaryMask : false;
                    if (is_array($pVal)) {
                        $elemMask = self::resolveIfErrorOrNaTextMask($functionName, $pVal, $pCellMask, $fallbackMask, $cellResult);
                    } else {
                        $isErr = $functionName === 'IFERROR'
                            ? Information\ErrorValue::isError($pVal)
                            : ($pVal === ExcelError::NA());
                        $elemMask = self::alignMaskToResultShape($isErr ? $fallbackMask : $pCellMask, $cellResult);
                    }
                    $rowMask[$cKey] = $elemMask;
                    if (self::maskContainsTrue($elemMask)) {
                        $hasText = true;
                    }
                    ++$cIdx;
                }
                $maskGrid[$rKey] = $rowMask;
            } else {
                $pVal = $primaryGrid[$rIdx][0] ?? null;
                $rawPrimaryMask = $primaryMaskGrid[$rIdx][0] ?? false;
                $pCellMask = (is_bool($rawPrimaryMask) || is_array($rawPrimaryMask)) ? $rawPrimaryMask : false;
                if (is_array($pVal)) {
                    $elemMask = self::resolveIfErrorOrNaTextMask($functionName, $pVal, $pCellMask, $fallbackMask, $rowVal);
                } else {
                    $isErr = $functionName === 'IFERROR'
                        ? Information\ErrorValue::isError($pVal)
                        : ($pVal === ExcelError::NA());
                    $elemMask = self::alignMaskToResultShape($isErr ? $fallbackMask : $pCellMask, $rowVal);
                }
                $maskGrid[$rKey] = $elemMask;
                if (self::maskContainsTrue($elemMask)) {
                    $hasText = true;
                }
            }
            ++$rIdx;
        }

        return $hasText ? $maskGrid : false;
    }

    /**
     * Align a structured boolean textMask to match the keys and nesting of $result when leaf counts match.
     *
     * @param array<int|string, mixed>|bool $mask
     *
     * @return array<int|string, mixed>|bool
     */
    private static function alignMaskToResultShape(array|bool $mask, mixed $result): array|bool
    {
        if (!is_array($result) || !is_array($mask)) {
            return $mask;
        }
        $flatMask = self::collectFlatMask($mask);
        $leafCount = 0;
        $countLeaves = static function (mixed $node) use (&$countLeaves, &$leafCount): void {
            if (is_array($node)) {
                foreach ($node as $child) {
                    $countLeaves($child);
                }
            } else {
                ++$leafCount;
            }
        };
        $countLeaves($result);
        if ($leafCount !== count($flatMask)) {
            return $mask;
        }
        $idx = 0;
        $rebuild = static function (mixed $node) use (&$rebuild, &$idx, $flatMask): mixed {
            if (is_array($node)) {
                $out = [];
                foreach ($node as $key => $child) {
                    $out[$key] = $rebuild($child);
                }

                return $out;
            }

            return $flatMask[$idx++] ?? false;
        };
        $aligned = $rebuild($result);

        return is_array($aligned) ? $aligned : $mask;
    }

    /**
     * @param array<int|string, mixed>|bool $srcMask
     * @param ?list<int|string> $rowKeys
     * @param ?list<int|string> $colKeys
     *
     * @return array<int|string, mixed>|bool
     */
    private static function resolveScalarIndexTextMask(
        mixed $matrixArg,
        array|bool $srcMask,
        mixed $rowArg,
        mixed $colArg,
        ?array $rowKeys = null,
        ?array $colKeys = null
    ): array|bool {
        if ($srcMask === false) {
            return false;
        }
        if (!is_array($matrixArg)) {
            $rawRow = $rowArg ?? 0;
            $rawCol = $colArg ?? 0;
            if (($rawRow === 0 || $rawRow === 1) && ($rawCol === 0 || $rawCol === 1) && ($rawRow === 1 || $rawCol === 1)) {
                return $srcMask;
            }

            return false;
        }
        if ($matrixArg === []) {
            return false;
        }
        if (
            $rowArg !== null
            && (!is_numeric($rowArg) || !is_finite((float) $rowArg) || (float) $rowArg < 0.0 || (float) $rowArg >= (float) PHP_INT_MAX)
        ) {
            return false;
        }
        if (
            $colArg !== null
            && (!is_numeric($colArg) || !is_finite((float) $colArg) || (float) $colArg < 0.0 || (float) $colArg >= (float) PHP_INT_MAX)
        ) {
            return false;
        }
        $rowNum = ($rowArg === null) ? 0 : (int) $rowArg;
        $colNum = ($colArg === null) ? 0 : (int) $colArg;

        $rowKeys ??= array_keys($matrixArg);
        if (count($rowKeys) === 1 && $rowNum > 1 && is_array($matrixArg[$rowKeys[0]])) {
            $colKeys ??= array_keys($matrixArg[$rowKeys[0]]);
            if ($rowNum > count($colKeys)) {
                return false;
            }
            $cKey = $colKeys[$rowNum - 1];
            $rawCellMask = is_array($srcMask)
                ? (is_array($srcMask[$rowKeys[0]] ?? null) ? ($srcMask[$rowKeys[0]][$cKey] ?? false) : false)
                : $srcMask;
            $cellMask = (is_bool($rawCellMask) || is_array($rawCellMask)) ? $rawCellMask : false;
            if ($colNum === 0) {
                return ($cellMask === true || is_array($cellMask)) ? [$cKey => [$cellMask]] : false;
            }
            if ($colNum === 1) {
                return $cellMask;
            }

            return false;
        }

        if ($rowNum > count($rowKeys) || !is_array($matrixArg[$rowKeys[0]])) {
            return false;
        }
        $colKeys ??= array_keys($matrixArg[$rowKeys[0]]);
        if ($colNum > count($colKeys)) {
            return false;
        }

        if ($colNum === 0) {
            if ($rowNum === 0) {
                return $srcMask;
            }
            if (!array_key_exists($rowNum - 1, $rowKeys)) {
                return false;
            }
            $rKey = $rowKeys[$rowNum - 1];
            if (!is_array($srcMask)) {
                return $srcMask;
            }

            return isset($srcMask[$rKey]) && is_array($srcMask[$rKey]) ? [$rKey => $srcMask[$rKey]] : false;
        }

        if (!array_key_exists($colNum - 1, $colKeys)) {
            return false;
        }
        $cKey = $colKeys[$colNum - 1];
        if ($rowNum === 0) {
            $colMask = [];
            $hasText = false;
            foreach ($rowKeys as $rk) {
                $rawCellMask = is_array($srcMask)
                    ? (is_array($srcMask[$rk] ?? null) ? ($srcMask[$rk][$cKey] ?? false) : false)
                    : $srcMask;
                $cellMask = (is_bool($rawCellMask) || is_array($rawCellMask)) ? $rawCellMask : false;
                $colMask[] = [$cellMask];
                if ($cellMask === true || is_array($cellMask)) {
                    $hasText = true;
                }
            }

            return $hasText ? $colMask : false;
        }

        if (!array_key_exists($rowNum - 1, $rowKeys)) {
            return false;
        }
        $rKey = $rowKeys[$rowNum - 1];
        $rawCellMask = is_array($srcMask)
            ? (is_array($srcMask[$rKey] ?? null) ? ($srcMask[$rKey][$cKey] ?? false) : false)
            : $srcMask;

        return (is_bool($rawCellMask) || is_array($rawCellMask)) ? $rawCellMask : false;
    }

    public static function formatFloatForConcat(float|int $value): string
    {
        if (is_int($value)) {
            if ($value > -1_000_000_000_000_000 && $value < 1_000_000_000_000_000) {
                return (string) $value;
            }
            $value = (float) $value;
        }
        if (!is_finite($value)) {
            return is_nan($value) ? 'NAN' : ($value < 0.0 ? '-INF' : 'INF');
        }
        if ($value === 0.0) {
            return '0';
        }
        $formatted = sprintf('%.15H', $value);

        return is_infinite((float) $formatted) ? sprintf('%.17H', $value) : $formatted;
    }

    private static function floatToConcatString(mixed $operand): mixed
    {
        if (
            is_float($operand)
            || (is_int($operand) && ($operand >= 1_000_000_000_000_000 || $operand <= -1_000_000_000_000_000))
        ) {
            return self::formatFloatForConcat($operand);
        }

        return $operand;
    }

    private static function isNumericOrBool(mixed $operand): bool
    {
        return is_numeric($operand) || is_bool($operand);
    }

    private static function makeError(mixed $operand = ''): string
    {
        return (is_string($operand) && Information\ErrorValue::isError($operand)) ? $operand : ExcelError::VALUE();
    }

    private static function swapOperands(Stack $stack, string $opCharacter): bool
    {
        $retVal = false;
        if ($stack->count() > 0) {
            $o2 = $stack->last();
            if ($o2) {
                /** @var array{value: string} $o2 */
                if (isset(self::CALCULATION_OPERATORS[$o2['value']])) {
                    $retVal = (self::OPERATOR_PRECEDENCE[$opCharacter] ?? 0) <= self::OPERATOR_PRECEDENCE[$o2['value']];
                }
            }
        }

        return $retVal;
    }

    public function getSpreadsheet(): ?Spreadsheet
    {
        return $this->spreadsheet;
    }
}
