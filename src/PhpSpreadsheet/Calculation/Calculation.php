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

    private bool $processingAnchorArray = false;

    private bool $preserveSparseResult = false;

    /** @var ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed} */
    private ?array $lastFormulaSparseRange = null;

    /** @var ?array<int, array{value: mixed, reference: ?string, validReference: ?string, sparseRange?: ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed}, quotedMask?: mixed}> */
    private ?array $lastFormulaSparseUnionAreas = null;

    private bool $lastFormulaUnionIsValue = false;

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
        if (isset($this->calculationCache[$worksheetName])) {
            unset($this->calculationCache[$worksheetName]);
        }
    }

    /**
     * Rename calculation cache for a specified worksheet.
     */
    public function renameCalculationCacheForWorksheet(string $fromWorksheetName, string $toWorksheetName): void
    {
        if (isset($this->calculationCache[$fromWorksheetName])) {
            $this->calculationCache[$toWorksheetName] = &$this->calculationCache[$fromWorksheetName];
            unset($this->calculationCache[$fromWorksheetName]);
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
    private function restoreCellReferenceShape(string $functionName, array $arg, mixed $value): mixed
    {
        if (
            $arg['type'] !== 'Cell Value'
            || is_array($value)
            || !is_string($arg['reference'])
            || $this->getInstanceArrayReturnType() !== self::RETURN_ARRAY_AS_ARRAY
            || !in_array($functionName, ['MAX', 'MIN', 'SUM'], true)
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
        $cellValue = null;

        //  Quote-Prefixed cell values cannot be formulae, but are treated as strings
        if ($cell !== null && $ignoreQuotePrefix === false && $cell->getStyle()->getQuotePrefix() === true) {
            return self::wrapResult((string) $formula);
        }

        // https://www.reddit.com/r/excel/comments/chr41y/cmd_formula_stopped_working_since_last_update/
        if (preg_match('/^=\s*cmd\s*\|/miu', $formula) !== 0) {
            return ExcelError::REF(); // returns #BLOCKED in newer versions
        }

        //    Basic validation that this is indeed a formula
        //    We simply return the cell value if not
        $formula = trim($formula);
        if ($formula === '' || $formula[0] !== '=') {
            return self::wrapResult($formula);
        }
        $formula = ltrim(substr($formula, 1));
        if (!isset($formula[0])) {
            return self::wrapResult($formula);
        }

        $pCellParent = ($cell !== null) ? $cell->getWorksheet() : null;
        $wsTitle = ($pCellParent !== null) ? $pCellParent->getTitle() : "\x00Wrk";
        $wsCellReference = $wsTitle . '!' . $cellID;

        if (($cellID !== null) && ($this->getValueFromCache($wsCellReference, $cellValue))) {
            return $cellValue;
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
                $x = ($matrix2Rows === 1) ? $matrix2[0] : array_fill(0, $matrix2Columns, null);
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
                $x = ($matrix1Rows === 1) ? $matrix1[0] : array_fill(0, $matrix2Columns, null);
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

        return $matches1 . self::replaceUnquotedUnionCommas($matches2);
    }

    /**
     * Replace union-level commas with `'∪ '` while leaving commas inside single-quoted
     * worksheet titles (e.g. `'A,B'!A1:A2`) untouched and preventing `∪` from fusing
     * with an adjacent worksheet title.
     */
    private static function replaceUnquotedUnionCommas(string $unionExpr): string
    {
        $len = strlen($unionExpr);
        $inSingleQuote = false;
        $inDoubleQuote = false;
        $out = '';
        for ($i = 0; $i < $len; ++$i) {
            $ch = $unionExpr[$i];
            if ($ch === "'" && !$inDoubleQuote) {
                if ($inSingleQuote && ($unionExpr[$i + 1] ?? '') === "'") {
                    $out .= "''";
                    ++$i;
                } else {
                    $inSingleQuote = !$inSingleQuote;
                    $out .= $ch;
                }
            } elseif ($ch === '"' && !$inSingleQuote) {
                if ($inDoubleQuote && ($unionExpr[$i + 1] ?? '') === '"') {
                    $out .= '""';
                    ++$i;
                } else {
                    $inDoubleQuote = !$inDoubleQuote;
                    $out .= $ch;
                }
            } elseif ($ch === ',' && !$inSingleQuote && !$inDoubleQuote) {
                $out .= '∪ ';
            } else {
                $out .= $ch;
            }
        }

        return $out;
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
                    if (is_array($o2) && ($o2['value'] ?? null) === '(') {
                        $stack->push('Brace', '(');
                    }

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
                        //    UnEscape any quotes within the string while preserving quoted-string provenance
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
        if (($operandData['reference'] === null) && (is_array($operand)) && (($operandData['type'] ?? null) !== 'Union Reference')) {
            $rKeys = array_keys($operand);
            /** @var int|string */
            $rowKey = array_shift($rKeys);
            if (is_array($operand[$rowKey]) === false) {
                $operandData['value'] = $operand[$rowKey];
                if (array_key_exists('quotedMask', $operandData)) {
                    $operandData['quotedMask'] = self::maskElementAt($operandData['quotedMask'], 0, 0);
                }

                return $operand[$rowKey];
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

    /** @param ?array<mixed> $arg */
    private static function extractValidReference(?array $arg, ?Worksheet $worksheet = null): ?string
    {
        if (!is_array($arg) || !is_string($arg['reference'] ?? null)) {
            return null;
        }
        $type = $arg['type'] ?? null;
        if ($type === 'Constant') {
            if (strtoupper($arg['reference']) === 'NULL' && $worksheet !== null) {
                $definedName = DefinedName::resolveName($arg['reference'], $worksheet);
                if ($definedName !== null && !$definedName->isFormula()) {
                    return $arg['reference'];
                }
            }

            return null;
        }
        if (in_array($type, ['Empty Argument', 'Constant Value', 'Error', 'Defined Formula', 'Error Reference', 'Invalid Reference', 'Quoted String', 'Union Reference'], true)) {
            return null;
        }

        return $arg['reference'];
    }

    private static function unwrapSingleElement(mixed $value): mixed
    {
        while (is_array($value) && count($value) === 1) {
            $value = reset($value);
        }

        return $value;
    }

    private static function extractRawErrorValue(mixed $value): ?string
    {
        $value = self::unwrapSingleElement($value);

        return (is_string($value) && Information\ErrorValue::isError($value, true)) ? $value : null;
    }

    private static function isQuotedStringValue(mixed $value): bool
    {
        return is_string($value)
            && strlen($value) >= 2
            && $value[0] === self::FORMULA_STRING_QUOTE
            && str_ends_with($value, self::FORMULA_STRING_QUOTE)
            && substr($value, 1, -1) !== Functions::NOT_YET_IMPLEMENTED;
    }

    private static function selectIfBranch(mixed $condition): ?int
    {
        if ($condition === null) {
            return 1;
        }
        if (is_bool($condition) || is_int($condition) || is_float($condition)) {
            return $condition ? 1 : 2;
        }
        if (is_string($condition) && !Information\ErrorValue::isError($condition, true)) {
            return ((bool) $condition) ? 1 : 2;
        }

        return null;
    }

    private static function extractQuotedMask(mixed $arg): mixed
    {
        if (!is_array($arg)) {
            return false;
        }
        if (array_key_exists('quotedMask', $arg)) {
            return $arg['quotedMask'];
        }
        if (($arg['type'] ?? null) === 'Quoted String' || self::isQuotedStringValue($arg['value'] ?? null)) {
            return true;
        }

        return false;
    }

    private static function maskForSingleElement(mixed $mask): bool
    {
        while (is_array($mask) && count($mask) === 1) {
            $mask = reset($mask);
        }

        return $mask === true;
    }

    private static function isFullyQuotedMask(mixed $mask): bool
    {
        if (is_bool($mask)) {
            return $mask;
        }
        if (!is_array($mask) || $mask === []) {
            return false;
        }
        foreach ($mask as $item) {
            if (!self::isFullyQuotedMask($item)) {
                return false;
            }
        }

        return true;
    }

    private static function maskHasQuoted(mixed $mask): bool
    {
        if ($mask === true) {
            return true;
        }
        if (is_array($mask)) {
            foreach ($mask as $item) {
                if (self::maskHasQuoted($item)) {
                    return true;
                }
            }
        }

        return false;
    }

    private static function valueHasErrorString(mixed $value): bool
    {
        if (is_array($value)) {
            foreach ($value as $elem) {
                if (self::valueHasErrorString($elem)) {
                    return true;
                }
            }

            return false;
        }
        if (is_string($value)) {
            $unwrapped = self::unwrapResult($value);

            return is_string($unwrapped) && Information\ErrorValue::isError($unwrapped, true);
        }

        return false;
    }

    /**
     * Pre-normalize a scalar, 1D, or 2D array into an O(1)-indexable grid tuple:
     * [kind ('scalar'|'1d'|'2d'), data, rowCount, colCount].
     *
     * @return array{0: string, 1: mixed, 2: int, 3: int}
     */
    private static function normalizeGrid(mixed $value): array
    {
        if (!is_array($value) || $value === []) {
            return ['scalar', $value, 1, 1];
        }
        $rows = array_values($value);
        $hasArrayRow = false;
        foreach ($rows as $row) {
            if (is_array($row)) {
                $hasArrayRow = true;

                break;
            }
        }
        if (!$hasArrayRow) {
            return ['1d', $rows, 1, count($rows)];
        }
        $grid = [];
        $maxCols = 0;
        foreach ($rows as $row) {
            if (is_array($row)) {
                $cols = array_values($row);
                $grid[] = $cols;
                $colCount = count($cols);
                if ($colCount > $maxCols) {
                    $maxCols = $colCount;
                }
            } else {
                $grid[] = $row;
            }
        }

        return ['2d', $grid, count($grid), $maxCols];
    }

    /**
     * @param array{0: string, 1: mixed, 2: int, 3: int} $norm
     */
    private static function gridElementAt(array $norm, int $rowIdx, int $colIdx, mixed $outOfBounds): mixed
    {
        [$kind, $data, $rowCount, $colCount] = $norm;
        if ($kind === 'scalar') {
            return $data;
        }
        if ($kind === '1d') {
            /** @var array<int, mixed> $data */
            $c = ($colCount === 1) ? 0 : $colIdx;

            return array_key_exists($c, $data) ? $data[$c] : $outOfBounds;
        }
        /** @var array<int, mixed> $data */
        $r = ($rowCount === 1) ? 0 : $rowIdx;
        if (!array_key_exists($r, $data)) {
            return $outOfBounds;
        }
        $row = $data[$r];
        if (!is_array($row)) {
            return ($colIdx >= 0 && $colIdx < $colCount) ? $row : $outOfBounds;
        }
        $c = ($colCount === 1) ? 0 : $colIdx;

        return array_key_exists($c, $row) ? $row[$c] : $outOfBounds;
    }

    /**
     * Flatten a quotedMask to align 1-to-1 with Functions::flattenArray($value).
     *
     * @return array<int, bool>
     */
    private static function flattenMaskToMatchArray(mixed $value, mixed $mask): array
    {
        if (!is_array($value)) {
            return [$mask === true];
        }
        $maskIsArray = is_array($mask);
        $maskValues = $maskIsArray ? array_values($mask) : [];
        $flat = [];
        $pos = 0;
        foreach ($value as $key => $elem) {
            $elemMask = $mask === true
                ? true
                : ($maskIsArray ? (array_key_exists($key, $mask) ? $mask[$key] : ($maskValues[$pos] ?? false)) : false);
            if (is_array($elem)) {
                foreach (self::flattenMaskToMatchArray($elem, $elemMask) as $leafMask) {
                    $flat[] = $leafMask;
                }
            } else {
                $flat[] = ($elemMask === true);
            }
            ++$pos;
        }

        return $flat;
    }

    private static function maskValueAt(mixed $mask, int $row, int $col): mixed
    {
        if (is_bool($mask)) {
            return $mask;
        }
        if (!is_array($mask) || $mask === []) {
            return false;
        }
        $rowValues = array_values($mask);
        $firstRow = $rowValues[0];
        if (!is_array($firstRow)) {
            if ($row !== 0) {
                return false;
            }

            return $rowValues[$col] ?? (count($rowValues) === 1 ? $firstRow : false);
        }
        $rowMask = $rowValues[$row] ?? (count($rowValues) === 1 ? $firstRow : null);
        if (!is_array($rowMask) || $rowMask === []) {
            return false;
        }
        $colValues = array_values($rowMask);

        return $colValues[$col] ?? (count($colValues) === 1 ? $colValues[0] : false);
    }

    private static function maskElementAt(mixed $mask, int $row, int $col): bool
    {
        return self::maskValueAt($mask, $row, $col) === true;
    }

    /**
     * @param mixed[] $args
     * @param array<int, mixed> $argQuotedMasks
     * @param ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed} $arg0SparseRange
     * @param ?array<int, array{value: mixed, reference: ?string, validReference: ?string, sparseRange?: ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed}, quotedMask?: mixed}> $arg0ValueUnionAreas
     * @param ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed} $resultSparseRange
     * @param ?array<int, array{value: mixed, reference: ?string, validReference: ?string, sparseRange?: ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed}, quotedMask?: mixed}> $resultSparseUnionAreas
     */
    private function resolveResultQuotedMask(
        string $functionName,
        array $args,
        array $argQuotedMasks,
        mixed $result,
        ?Cell $cell = null,
        ?array $arg0SparseRange = null,
        ?array $arg0ValueUnionAreas = null,
        ?array $resultSparseRange = null,
        ?array $resultSparseUnionAreas = null
    ): mixed {
        if ($functionName === 'MKMATRIX') {
            return self::maskHasQuoted($argQuotedMasks) ? array_values($argQuotedMasks) : false;
        }

        $args = array_values($args);
        if (in_array($functionName, ['IF', 'CHOOSE', 'IFERROR', 'IFNA', 'IFS', 'SWITCH', 'INDEX'], true)) {
            if (!self::maskHasQuoted($argQuotedMasks)) {
                return false;
            }
        } else {
            return $this->resolveTextFunctionQuotedMask($functionName, $args, $argQuotedMasks, $result, $cell);
        }

        if ($functionName === 'IF') {
            $cond = $args[0] ?? null;
            if (!is_array($cond) || self::countUpToTwoElements($cond) <= 1) {
                $branch = self::selectIfBranch(self::unwrapSingleElement($cond));
                if ($branch !== null) {
                    $branchMask = $argQuotedMasks[$branch] ?? false;
                    if (is_array($result)) {
                        return $branchMask;
                    }

                    return self::maskForSingleElement($branchMask)
                        && self::unwrapSingleElement($args[$branch] ?? null) === $result;
                }

                return false;
            }
            $condNorm = self::normalizeGrid($cond);
            $mask1Norm = self::normalizeGrid($argQuotedMasks[1] ?? false);
            $mask2Norm = self::normalizeGrid($argQuotedMasks[2] ?? false);
            if (!is_array($result) || self::countUpToTwoElements($result) <= 1) {
                return false;
            }
            $maskGrid = [];
            $rowIdx = 0;
            foreach ($result as $rKey => $row) {
                if (is_array($row)) {
                    $rowMask = [];
                    $colIdx = 0;
                    foreach ($row as $cKey => $elemResult) {
                        $branch = self::selectIfBranch(self::gridElementAt($condNorm, $rowIdx, $colIdx, ExcelError::NA()));
                        $rowMask[$cKey] = !is_array($elemResult)
                            && $branch !== null
                            && self::gridElementAt($branch === 1 ? $mask1Norm : $mask2Norm, $rowIdx, $colIdx, false) === true;
                        ++$colIdx;
                    }
                    $maskGrid[$rKey] = $rowMask;
                } else {
                    $branch = self::selectIfBranch(self::gridElementAt($condNorm, 0, $rowIdx, ExcelError::NA()));
                    $maskGrid[$rKey] = $branch !== null
                        && self::gridElementAt($branch === 1 ? $mask1Norm : $mask2Norm, 0, $rowIdx, false) === true;
                }
                ++$rowIdx;
            }

            return $maskGrid;
        }
        if ($functionName === 'CHOOSE') {
            $rawIndex = $args[0] ?? null;
            if (!is_array($rawIndex) || self::countUpToTwoElements($rawIndex) <= 1) {
                $index = self::unwrapSingleElement($rawIndex);
                if (is_numeric($index) && is_finite((float) $index) && (float) $index >= 1.0 && (float) $index < (float) PHP_INT_MAX) {
                    $branch = (int) floor((float) $index);
                    $branchMask = $argQuotedMasks[$branch] ?? false;
                    if (is_array($result)) {
                        if (array_key_exists($branch, $args) && is_array($args[$branch])) {
                            return self::flattenMaskToMatchArray($args[$branch], $branchMask);
                        }

                        return $branchMask;
                    }

                    return self::maskForSingleElement($branchMask)
                        && self::unwrapSingleElement($args[$branch] ?? null) === $result;
                }

                return false;
            }
            $idxNorm = self::normalizeGrid($rawIndex);
            if (!is_array($result) || self::countUpToTwoElements($result) <= 1) {
                return false;
            }
            $flatMasks = [];
            $maskGrid = [];
            $rowIdx = 0;
            foreach ($result as $rKey => $row) {
                if (is_array($row)) {
                    $rowMask = [];
                    $colIdx = 0;
                    foreach ($row as $cKey => $ignored) {
                        $elemIdx = self::gridElementAt($idxNorm, $rowIdx, $colIdx, null);
                        if (is_numeric($elemIdx) && is_finite((float) $elemIdx) && (float) $elemIdx >= 1.0 && (float) $elemIdx < (float) PHP_INT_MAX) {
                            $branch = (int) floor((float) $elemIdx);
                            if (array_key_exists($branch, $args) && is_array($args[$branch])) {
                                if (!array_key_exists($branch, $flatMasks)) {
                                    $branchFlat = self::flattenMaskToMatchArray($args[$branch], $argQuotedMasks[$branch] ?? false);
                                    $flatMasks[$branch] = self::isFullyQuotedMask($branchFlat)
                                        ? true
                                        : (self::maskHasQuoted($branchFlat) ? $branchFlat : false);
                                }
                                $rowMask[$cKey] = $flatMasks[$branch];
                            } else {
                                $rowMask[$cKey] = ($argQuotedMasks[$branch] ?? false) === true;
                            }
                        } else {
                            $rowMask[$cKey] = false;
                        }
                        ++$colIdx;
                    }
                    $maskGrid[$rKey] = $rowMask;
                } else {
                    $elemIdx = self::gridElementAt($idxNorm, 0, $rowIdx, null);
                    if (is_numeric($elemIdx) && is_finite((float) $elemIdx) && (float) $elemIdx >= 1.0 && (float) $elemIdx < (float) PHP_INT_MAX) {
                        $branch = (int) floor((float) $elemIdx);
                        if (array_key_exists($branch, $args) && is_array($args[$branch])) {
                            if (!array_key_exists($branch, $flatMasks)) {
                                $branchFlat = self::flattenMaskToMatchArray($args[$branch], $argQuotedMasks[$branch] ?? false);
                                $flatMasks[$branch] = self::isFullyQuotedMask($branchFlat)
                                    ? true
                                    : (self::maskHasQuoted($branchFlat) ? $branchFlat : false);
                            }
                            $maskGrid[$rKey] = $flatMasks[$branch];
                        } else {
                            $maskGrid[$rKey] = ($argQuotedMasks[$branch] ?? false) === true;
                        }
                    } else {
                        $maskGrid[$rKey] = false;
                    }
                }
                ++$rowIdx;
            }

            return $maskGrid;
        }
        if ($functionName === 'IFERROR' || $functionName === 'IFNA') {
            if ($resultSparseUnionAreas !== null) {
                $unionMasks = [];
                $hasQuoted = false;
                foreach ($resultSparseUnionAreas as $uIdx => $area) {
                    $aMask = $area['quotedMask'] ?? false;
                    $unionMasks[$uIdx] = $aMask;
                    if (self::maskHasQuoted($aMask)) {
                        $hasQuoted = true;
                    }
                }

                return $hasQuoted ? $unionMasks : false;
            }
            if ($resultSparseRange !== null && is_array($result)) {
                $rawTest = is_array($args[0] ?? null) ? $args[0] : [];
                $rawMask0 = $argQuotedMasks[0] ?? false;
                $fallbackMask = $argQuotedMasks[1] ?? false;
                $fallbackQuoted = $fallbackMask === true || (is_array($fallbackMask) && self::isFullyQuotedMask($fallbackMask));
                $isNaOnly = $functionName === 'IFNA';
                $sparseMask = [];
                $hasQuoted = false;
                foreach ($result as $rKey => $row) {
                    if (!is_array($row)) {
                        continue;
                    }
                    $testRow = is_array($rawTest[$rKey] ?? null) ? $rawTest[$rKey] : [];
                    $mask0Row = is_array($rawMask0) && is_array($rawMask0[$rKey] ?? null) ? $rawMask0[$rKey] : null;
                    $outMaskRow = [];
                    foreach ($row as $cKey => $ignored) {
                        $elemVal = $testRow[$cKey] ?? null;
                        $isErr = $isNaOnly
                            ? Information\ErrorValue::isNa($elemVal ?? 0)
                            : Information\ErrorValue::isError($elemVal ?? 0, false);
                        $cellQuoted = $isErr
                            ? $fallbackQuoted
                            : (is_bool($rawMask0) ? $rawMask0 : (($mask0Row[$cKey] ?? false) === true));
                        $outMaskRow[$cKey] = $cellQuoted;
                        if ($cellQuoted) {
                            $hasQuoted = true;
                        }
                    }
                    $sparseMask[$rKey] = $outMaskRow;
                }

                return $hasQuoted ? $sparseMask : false;
            }
            $rawTest = $args[0] ?? null;
            if (!is_array($rawTest)) {
                $isErr = $functionName === 'IFERROR'
                    ? Information\ErrorValue::isError($rawTest ?? 0, false)
                    : Information\ErrorValue::isNa($rawTest ?? 0);
                $branch = $isErr ? 1 : 0;
                $branchMask = $argQuotedMasks[$branch] ?? false;
                if (is_array($result)) {
                    return $branchMask;
                }

                return self::maskForSingleElement($branchMask)
                    && self::unwrapSingleElement($args[$branch] ?? null) === $result;
            }
            $testNorm = self::normalizeGrid($rawTest);
            $mask0Norm = self::normalizeGrid($argQuotedMasks[0] ?? false);
            $fallbackIsArray = is_array($args[1] ?? null);
            $fallbackMask = $argQuotedMasks[1] ?? false;
            $fallbackMaskNorm = self::normalizeGrid($fallbackMask);
            $fallbackResolved = ($fallbackMask === true || (is_array($fallbackMask) && self::isFullyQuotedMask($fallbackMask)))
                ? true
                : ($fallbackIsArray && self::maskHasQuoted($fallbackMask) ? $fallbackMask : false);
            if (!is_array($result)) {
                $elemVal = self::gridElementAt($testNorm, 0, 0, ExcelError::NA());
                $isErr = $functionName === 'IFERROR'
                    ? Information\ErrorValue::isError($elemVal ?? 0, false)
                    : Information\ErrorValue::isNa($elemVal ?? 0);

                return $isErr
                    ? (self::gridElementAt($fallbackMaskNorm, 0, 0, false) === true
                        && self::gridElementAt(self::normalizeGrid($args[1] ?? null), 0, 0, null) === $result)
                    : (self::gridElementAt($mask0Norm, 0, 0, false) === true && $elemVal === $result);
            }
            $maskGrid = [];
            $rowIdx = 0;
            foreach ($result as $rKey => $row) {
                if (is_array($row)) {
                    $rowMask = [];
                    $colIdx = 0;
                    foreach ($row as $cKey => $ignored) {
                        $elemVal = self::gridElementAt($testNorm, $rowIdx, $colIdx, ExcelError::NA());
                        $isErr = $functionName === 'IFERROR'
                            ? Information\ErrorValue::isError($elemVal ?? 0, false)
                            : Information\ErrorValue::isNa($elemVal ?? 0);
                        $rowMask[$cKey] = $isErr
                            ? $fallbackResolved
                            : (self::gridElementAt($mask0Norm, $rowIdx, $colIdx, false) === true);
                        ++$colIdx;
                    }
                    $maskGrid[$rKey] = $rowMask;
                } else {
                    $elemVal = self::gridElementAt($testNorm, 0, $rowIdx, ExcelError::NA());
                    $isErr = $functionName === 'IFERROR'
                        ? Information\ErrorValue::isError($elemVal ?? 0, false)
                        : Information\ErrorValue::isNa($elemVal ?? 0);
                    $maskGrid[$rKey] = $isErr
                        ? $fallbackResolved
                        : (self::gridElementAt($mask0Norm, 0, $rowIdx, false) === true);
                }
                ++$rowIdx;
            }

            return $maskGrid;
        }
        if ($functionName === 'IFS') {
            $argc = count($args);
            if ($argc % 2 !== 0) {
                return false;
            }
            $hasArrayCond = false;
            for ($idx = 0; $idx + 1 < $argc; $idx += 2) {
                $cond = self::unwrapSingleElement($args[$idx]);
                if (is_array($cond)) {
                    $hasArrayCond = true;

                    break;
                }
            }
            if (!$hasArrayCond) {
                for ($idx = 0; $idx + 1 < $argc; $idx += 2) {
                    $cond = self::unwrapSingleElement($args[$idx]);
                    if (is_string($cond) && Information\ErrorValue::isError($cond, true)) {
                        return false;
                    }
                    if ((bool) $cond) {
                        $branchMask = $argQuotedMasks[$idx + 1] ?? false;
                        if (is_array($result)) {
                            return $branchMask;
                        }

                        return self::maskForSingleElement($branchMask)
                            && self::unwrapSingleElement($args[$idx + 1]) === $result;
                    }
                }

                return false;
            }
            if (!is_array($result)) {
                return false;
            }
            $condGrids = [];
            $branchMaskGrids = [];
            for ($idx = 0; $idx + 1 < $argc; $idx += 2) {
                $condGrids[$idx] = self::normalizeGrid($args[$idx]);
                $branchMaskGrids[$idx + 1] = self::normalizeGrid($argQuotedMasks[$idx + 1] ?? false);
            }
            $maskGrid = [];
            $rowIdx = 0;
            foreach ($result as $rKey => $rowVal) {
                if (is_array($rowVal)) {
                    $maskGrid[$rKey] = [];
                    $colIdx = 0;
                    foreach ($rowVal as $cKey => $ignored) {
                        $cellMask = false;
                        for ($idx = 0; $idx + 1 < $argc; $idx += 2) {
                            $cVal = self::unwrapSingleElement(self::gridElementAt($condGrids[$idx], $rowIdx, $colIdx, false));
                            if (is_string($cVal) && Information\ErrorValue::isError($cVal, true)) {
                                break;
                            }
                            if ((bool) $cVal) {
                                $cellMask = self::maskForSingleElement(self::gridElementAt($branchMaskGrids[$idx + 1], $rowIdx, $colIdx, false));

                                break;
                            }
                        }
                        $maskGrid[$rKey][$cKey] = $cellMask;
                        ++$colIdx;
                    }
                } else {
                    $cellMask = false;
                    for ($idx = 0; $idx + 1 < $argc; $idx += 2) {
                        $cVal = self::unwrapSingleElement(self::gridElementAt($condGrids[$idx], 0, $rowIdx, false));
                        if (is_string($cVal) && Information\ErrorValue::isError($cVal, true)) {
                            break;
                        }
                        if ((bool) $cVal) {
                            $cellMask = self::maskForSingleElement(self::gridElementAt($branchMaskGrids[$idx + 1], 0, $rowIdx, false));

                            break;
                        }
                    }
                    $maskGrid[$rKey] = $cellMask;
                }
                ++$rowIdx;
            }

            return $maskGrid;
        }
        if ($functionName === 'SWITCH') {
            $target = Functions::flattenSingleValue($args[0] ?? null);
            $argc = count($args) - 1;
            $pairs = intdiv($argc, 2);
            for ($idx = 0; $idx < $pairs; ++$idx) {
                $caseValue = Functions::flattenSingleValue($args[$idx * 2 + 1] ?? null);
                if ($target == $caseValue) {
                    $branch = $idx * 2 + 2;
                    $branchMask = $argQuotedMasks[$branch] ?? false;
                    if (is_array($result)) {
                        return $branchMask;
                    }

                    return self::maskForSingleElement($branchMask)
                        && self::unwrapSingleElement($args[$branch] ?? null) === $result;
                }
            }
            if ($argc > 0 && $argc % 2 !== 0) {
                $branchMask = $argQuotedMasks[$argc] ?? false;
                if (is_array($result)) {
                    return $branchMask;
                }

                return self::maskForSingleElement($branchMask)
                    && self::unwrapSingleElement($args[$argc] ?? null) === $result;
            }

            return false;
        }

        return self::resolveIndexQuotedMask($args, $argQuotedMasks, $result, $arg0SparseRange, $arg0ValueUnionAreas);
    }

    /**
     * Depth-first count of leaf elements in a possibly nested array, stopping immediately at 2 (O(1)).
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
            } elseif (++$count >= 2) {
                return 2;
            }
        }

        return $count;
    }

    /**
     * Determine quoted-string provenance for text-producing functions (both scalar and array outputs),
     * excluding genuine function-generated errors and input unquoted errors.
     *
     * @param mixed[] $args
     * @param array<int, mixed> $argQuotedMasks
     */
    private function resolveTextFunctionQuotedMask(
        string $functionName,
        array $args,
        array $argQuotedMasks,
        mixed $result,
        ?Cell $cell = null
    ): mixed {
        $textFunctions = [
            'ARRAYTOTEXT', 'CLEAN', 'CONCAT', 'CONCATENATE', 'ENCODEURL',
            'LEFT', 'LOWER', 'MID', 'PROPER', 'REPLACE', 'REPT', 'RIGHT',
            'SUBSTITUTE', 'T', 'TEXT', 'TEXTAFTER', 'TEXTBEFORE', 'TEXTJOIN', 'TRIM',
            'UPPER', 'VALUETOTEXT',
        ];
        if (!in_array($functionName, $textFunctions, true) || !self::valueHasErrorString($result)) {
            return false;
        }

        $effectiveArgs = $args;
        $effectiveMasks = $argQuotedMasks;
        if (
            $functionName === 'CONCATENATE'
            && $this->getInstanceArrayReturnType() === self::RETURN_ARRAY_AS_VALUE
            && Functions::getCompatibilityMode() !== Functions::COMPATIBILITY_GNUMERIC
            && $cell !== null
        ) {
            foreach ($effectiveArgs as $idx => $argVal) {
                if (!is_int($idx) || $argVal instanceof Cell || !is_array($argVal)) {
                    continue;
                }
                $range = Functions::convertArrayToCellRange($argVal);
                if ($range !== '') {
                    $effectiveArgs[$idx] = Internal\ExcelArrayPseudoFunctions::single($range, $cell);
                    $effectiveMasks[$idx] = false;
                }
            }
        }

        if (is_array($result)) {
            if (
                $functionName === 'CONCATENATE'
                && self::countUpToTwoElements($result) === 1
                && self::extractRawErrorValue($result) !== null
            ) {
                foreach ($effectiveArgs as $idx => $argVal) {
                    if ($argVal instanceof Cell) {
                        continue;
                    }
                    if (self::argContainsUnquotedError($argVal, $effectiveMasks[$idx] ?? false)) {
                        return false;
                    }
                }
            }
            $normArgs = [];
            $normMasks = [];
            $wholeArgHasError = [];
            foreach ($effectiveArgs as $idx => $argVal) {
                if ($argVal instanceof Cell) {
                    continue;
                }
                $isNonSliced = ($functionName === 'TEXTJOIN' && $idx >= 2)
                    || (($functionName === 'TEXTBEFORE' || $functionName === 'TEXTAFTER') && $idx === 1);
                if ($isNonSliced) {
                    $wholeArgHasError[$idx] = self::argContainsUnquotedError($argVal, $effectiveMasks[$idx] ?? false);
                } else {
                    $normArgs[$idx] = self::normalizeGrid($argVal);
                    $normMasks[$idx] = self::normalizeGrid($effectiveMasks[$idx] ?? false);
                }
            }
            $maskGrid = [];
            $rowIdx = 0;
            foreach ($result as $rKey => $row) {
                if (is_array($row)) {
                    $rowMask = [];
                    $colIdx = 0;
                    foreach ($row as $cKey => $elemResult) {
                        $rowMask[$cKey] = is_string($elemResult)
                            && Information\ErrorValue::isError($elemResult, true)
                            && !self::textCallHasElementError($functionName, $effectiveArgs, $effectiveMasks, $normArgs, $normMasks, $wholeArgHasError, $elemResult, $rowIdx, $colIdx);
                        ++$colIdx;
                    }
                    $maskGrid[$rKey] = $rowMask;
                } else {
                    $maskGrid[$rKey] = is_string($row)
                        && Information\ErrorValue::isError($row, true)
                        && !self::textCallHasElementError($functionName, $effectiveArgs, $effectiveMasks, $normArgs, $normMasks, $wholeArgHasError, $row, 0, $rowIdx);
                }
                ++$rowIdx;
            }

            return $maskGrid;
        }

        if (!is_string($result) || $result === Functions::NOT_YET_IMPLEMENTED) {
            return false;
        }
        foreach ($effectiveArgs as $idx => $argVal) {
            if ($argVal instanceof Cell) {
                continue;
            }
            if (($functionName === 'TEXTBEFORE' || $functionName === 'TEXTAFTER') && $idx === 5) {
                continue;
            }
            if (self::argContainsUnquotedError($argVal, $effectiveMasks[$idx] ?? false)) {
                return false;
            }
        }
        if (in_array($functionName, ['CONCAT', 'CONCATENATE'], true)) {
            if ($result === ExcelError::CALC() && self::concatExceedsMaxLength($effectiveArgs)) {
                return false;
            }
            if (
                $functionName === 'CONCATENATE'
                && $result === ExcelError::VALUE()
                && $this->getInstanceArrayReturnType() === self::RETURN_ARRAY_AS_VALUE
                && Functions::getCompatibilityMode() !== Functions::COMPATIBILITY_GNUMERIC
                && $cell !== null
                && self::concatenateSingleFailed($args, $cell)
            ) {
                return false;
            }

            return true;
        }

        return !self::isTextFunctionGeneratedError($functionName, $effectiveArgs, $effectiveMasks, $result);
    }

    /**
     * @param mixed[] $rawArgs
     * @param array<int, mixed> $rawMasks
     * @param array<int|string, array{0: string, 1: mixed, 2: int, 3: int}> $normArgs
     * @param array<int|string, array{0: string, 1: mixed, 2: int, 3: int}> $normMasks
     * @param array<int|string, bool> $wholeArgHasError
     */
    private static function textCallHasElementError(
        string $functionName,
        array $rawArgs,
        array $rawMasks,
        array $normArgs,
        array $normMasks,
        array $wholeArgHasError,
        string $elemResult,
        int $rowIdx,
        int $colIdx
    ): bool {
        $elemArgs = [];
        $elemMasks = [];
        foreach ($rawArgs as $idx => $argVal) {
            if ($argVal instanceof Cell) {
                continue;
            }
            if (array_key_exists($idx, $wholeArgHasError)) {
                if ($wholeArgHasError[$idx]) {
                    return true;
                }
                $elemArgs[$idx] = $argVal;
                $elemMasks[$idx] = $rawMasks[$idx] ?? false;

                continue;
            }
            $elemVal = self::unwrapSingleElement(self::gridElementAt($normArgs[$idx], $rowIdx, $colIdx, ExcelError::NA()));
            $elemQuoted = self::maskForSingleElement(self::gridElementAt($normMasks[$idx], $rowIdx, $colIdx, false));
            if (
                !(($functionName === 'TEXTBEFORE' || $functionName === 'TEXTAFTER') && $idx === 5)
                && !$elemQuoted
                && is_string($elemVal)
                && Information\ErrorValue::isError($elemVal, true)
            ) {
                return true;
            }
            $elemArgs[$idx] = $elemVal;
            $elemMasks[$idx] = $elemQuoted;
        }
        if (in_array($functionName, ['CONCAT', 'CONCATENATE'], true) && $elemResult === ExcelError::CALC()) {
            return self::concatExceedsMaxLength($elemArgs);
        }

        return self::isTextFunctionGeneratedError($functionName, $elemArgs, $elemMasks, $elemResult);
    }

    private static function isInvalidTextIntArg(mixed $value, int $min): bool
    {
        if (is_bool($value)) {
            return (int) $value < $min;
        }
        if (is_int($value)) {
            return $value < $min;
        }
        if (!is_numeric($value)) {
            return true;
        }
        $floatVal = (float) $value;
        if (!is_finite($floatVal) || $floatVal >= (float) PHP_INT_MAX || $floatVal < (float) PHP_INT_MIN) {
            return true;
        }

        return $floatVal < (float) $min;
    }

    /**
     * @param mixed[] $args
     * @param mixed[] $argMasks
     */
    private static function isTextFunctionGeneratedError(string $functionName, array $args, array $argMasks, string $result): bool
    {
        if (!Information\ErrorValue::isError($result, true)) {
            return false;
        }

        if ($functionName === 'LEFT' || $functionName === 'RIGHT') {
            $chars = self::unwrapSingleElement($args[1] ?? 1);

            return $result === ExcelError::VALUE() && self::isInvalidTextIntArg($chars, 0);
        }
        if ($functionName === 'MID') {
            $start = self::unwrapSingleElement($args[1] ?? null);
            $chars = self::unwrapSingleElement($args[2] ?? null);

            return $result === ExcelError::VALUE()
                && (self::isInvalidTextIntArg($start, 1) || self::isInvalidTextIntArg($chars, 0));
        }
        if ($functionName === 'REPLACE') {
            if ($result !== ExcelError::VALUE()) {
                return false;
            }
            $start = self::unwrapSingleElement($args[1] ?? null);
            $chars = self::unwrapSingleElement($args[2] ?? 0) ?? 0;
            if (self::isInvalidTextIntArg($start, 1) || self::isInvalidTextIntArg($chars, 0)) {
                return true;
            }
            $oldLen = StringHelper::countCharacters(TextData\Helpers::extractString(self::unwrapSingleElement($args[0] ?? '')));
            $newLen = StringHelper::countCharacters(TextData\Helpers::extractString(self::unwrapSingleElement($args[3] ?? '')));
            $startInt = (is_numeric($start) && (float) $start > (float) PHP_INT_MAX)
                ? PHP_INT_MAX
                : ((is_numeric($start) || is_bool($start)) ? (int) $start : 0);
            $charsInt = (is_numeric($chars) && (float) $chars > (float) PHP_INT_MAX)
                ? PHP_INT_MAX
                : ((is_numeric($chars) || is_bool($chars)) ? (int) $chars : 0);
            $removed = min($charsInt, max(0, $oldLen - $startInt + 1));

            return ($oldLen - $removed + $newLen) > DataType::MAX_STRING_LENGTH;
        }
        if ($functionName === 'REPT') {
            if ($result !== ExcelError::VALUE()) {
                return false;
            }
            $str = TextData\Helpers::extractString(self::unwrapSingleElement($args[0] ?? ''));
            $times = self::unwrapSingleElement($args[1] ?? null);
            if (!is_numeric($times) || (float) $times < 0.0 || !is_finite((float) $times)) {
                return true;
            }
            $charLen = StringHelper::countCharacters($str);

            return $charLen > 0 && floor((float) $times) > (DataType::MAX_STRING_LENGTH / $charLen);
        }
        if ($functionName === 'SUBSTITUTE') {
            if ($result !== ExcelError::VALUE()) {
                return false;
            }
            $instance = self::unwrapSingleElement($args[3] ?? null);
            if ($instance !== null) {
                if (is_bool($instance)) {
                    if ($instance === false || Functions::getCompatibilityMode() !== Functions::COMPATIBILITY_OPENOFFICE) {
                        return true;
                    }
                    $instance = 1;
                } elseif (is_int($instance)) {
                    if ($instance < 1) {
                        return true;
                    }
                } elseif (!is_numeric($instance) || !is_finite((float) $instance) || (float) $instance < 1.0 || (float) $instance >= (float) PHP_INT_MAX) {
                    return true;
                }
            }
            $text = TextData\Helpers::extractString(self::unwrapSingleElement($args[0] ?? ''));
            $from = TextData\Helpers::extractString(self::unwrapSingleElement($args[1] ?? ''));
            $to = TextData\Helpers::extractString(self::unwrapSingleElement($args[2] ?? ''));
            if ($from === '') {
                return false;
            }
            $textLen = StringHelper::countCharacters($text);
            $delta = StringHelper::countCharacters($to) - StringHelper::countCharacters($from);
            if ($instance === null) {
                return ($textLen + substr_count($text, $from) * $delta) > DataType::MAX_STRING_LENGTH;
            }
            if (($textLen + $delta) <= DataType::MAX_STRING_LENGTH) {
                return false;
            }
            $pos = -1;
            $remaining = (int) $instance;
            while ($remaining > 0) {
                $pos = mb_strpos($text, $from, $pos + 1, 'UTF-8');
                if ($pos === false) {
                    return false;
                }
                --$remaining;
            }

            return true;
        }
        if ($functionName === 'TEXTJOIN') {
            return ($result === ExcelError::VALUE() || $result === ExcelError::CALC()) && self::textJoinExceedsMaxLength($args);
        }
        if ($functionName === 'TEXTBEFORE' || $functionName === 'TEXTAFTER') {
            $delimArg = $args[1] ?? '';
            $delimQuoted = !self::argContainsUnquotedError($delimArg, $argMasks[1] ?? false);

            return TextData\Extract::isBeforeAfterError(
                self::unwrapSingleElement($args[0] ?? ''),
                $delimArg,
                array_key_exists(2, $args) ? self::unwrapSingleElement($args[2]) : 1,
                array_key_exists(3, $args) ? self::unwrapSingleElement($args[3]) : 0,
                array_key_exists(4, $args) ? self::unwrapSingleElement($args[4]) : 0,
                array_key_exists(5, $args) && self::maskForSingleElement($argMasks[5] ?? false),
                self::maskForSingleElement($argMasks[0] ?? false),
                $delimQuoted
            );
        }
        if ($functionName === 'TEXT') {
            if ($result !== ExcelError::VALUE()) {
                return false;
            }
            $format = self::unwrapSingleElement($args[1] ?? '');

            return TextData\Format::TEXTFORMAT('__PHPSPREADSHEET_TEXT_OK__', $format) !== '__PHPSPREADSHEET_TEXT_OK__';
        }
        if ($functionName === 'ENCODEURL') {
            return $result === ExcelError::VALUE();
        }

        return false;
    }

    /** @param mixed[] $args */
    private static function textJoinExceedsMaxLength(array $args): bool
    {
        $delimiter = StringHelper::convertToString(Functions::flattenSingleValue($args[0] ?? ''), convertBool: true);
        $ignoreEmpty = (bool) (Functions::flattenSingleValue($args[1] ?? true) ?? true);
        $delimLen = StringHelper::countCharacters($delimiter);
        $totalLength = 0;
        $itemCount = 0;
        foreach (array_slice($args, 2) as $arg) {
            if ($arg instanceof Cell) {
                continue;
            }
            foreach (is_array($arg) ? Functions::flattenArray($arg) : [$arg] as $item) {
                if ($ignoreEmpty && ((is_string($item) && trim($item) === '') || $item === null)) {
                    continue;
                }
                $str = TextData\Helpers::extractString($item);
                if ($ignoreEmpty && $str === '') {
                    continue;
                }
                if ($itemCount > 0) {
                    $totalLength += $delimLen;
                }
                $totalLength += StringHelper::countCharacters($str);
                ++$itemCount;
                if ($totalLength > DataType::MAX_STRING_LENGTH) {
                    return true;
                }
            }
        }

        return false;
    }

    /**
     * @param mixed[] $args
     * @param array<int, mixed> $argQuotedMasks
     * @param ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed} $arg0SparseRange
     * @param ?array<int, array{value: mixed, reference: ?string, validReference: ?string, sparseRange?: ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed}, quotedMask?: mixed}> $arg0ValueUnionAreas
     */
    private static function resolveIndexQuotedMask(
        array $args,
        array $argQuotedMasks,
        mixed $result,
        ?array $arg0SparseRange = null,
        ?array $arg0ValueUnionAreas = null
    ): mixed {
        $matrix = $args[0] ?? null;
        $matrixMask = $argQuotedMasks[0] ?? false;
        if ($matrixMask === false && $arg0ValueUnionAreas === null) {
            return false;
        }
        $rawRowArg = $args[1] ?? 0;
        $rawColArg = $args[2] ?? null;
        if (is_array($rawRowArg) && self::countUpToTwoElements($rawRowArg) <= 1) {
            $rawRowArg = self::unwrapSingleElement($rawRowArg);
        }
        if (is_array($rawColArg) && self::countUpToTwoElements($rawColArg) <= 1) {
            $rawColArg = self::unwrapSingleElement($rawColArg);
        }
        if (is_array($rawRowArg) || is_array($rawColArg)) {
            $rowGrid = self::normalizeGrid($rawRowArg);
            $colGrid = self::normalizeGrid($rawColArg);
            $rowMaskGrid = self::normalizeGrid($argQuotedMasks[1] ?? false);
            $colMaskGrid = self::normalizeGrid($argQuotedMasks[2] ?? false);
            $rows = ($rowGrid[2] === 1 || $colGrid[2] === 1) ? max($rowGrid[2], $colGrid[2]) : min($rowGrid[2], $colGrid[2]);
            $cols = ($rowGrid[3] === 1 || $colGrid[3] === 1) ? max($rowGrid[3], $colGrid[3]) : min($rowGrid[3], $colGrid[3]);
            $matrixMaskNorm = ($arg0SparseRange === null && $arg0ValueUnionAreas === null) ? self::normalizeGrid($matrixMask) : ['scalar', false, 1, 1];
            $maskGrid = [];
            for ($r = 0; $r < $rows; ++$r) {
                for ($c = 0; $c < $cols; ++$c) {
                    $elemRow = self::unwrapSingleElement(self::gridElementAt($rowGrid, $r, $c, ExcelError::NA()));
                    $elemCol = self::unwrapSingleElement(self::gridElementAt($colGrid, $r, $c, ExcelError::NA()));
                    $elemRowQuoted = self::gridElementAt($rowMaskGrid, $r, $c, false) === true;
                    $elemColQuoted = self::gridElementAt($colMaskGrid, $r, $c, false) === true;
                    $elemMask = self::resolveScalarIndexQuotedMask(
                        $matrix,
                        $matrixMask,
                        $matrixMaskNorm,
                        $elemRow,
                        $elemRowQuoted,
                        $elemCol,
                        $elemColQuoted,
                        $arg0SparseRange,
                        $arg0ValueUnionAreas
                    );
                    $maskGrid[$r][$c] = $elemMask;
                }
            }
            if (!is_array($result) || (self::countUpToTwoElements($result) <= 1 && ($rows > 1 || $cols > 1))) {
                return false;
            }

            return $maskGrid;
        }

        $matrixMaskNorm = ($arg0SparseRange === null && $arg0ValueUnionAreas === null) ? self::normalizeGrid($matrixMask) : ['scalar', false, 1, 1];

        return self::resolveScalarIndexQuotedMask(
            $matrix,
            $matrixMask,
            $matrixMaskNorm,
            self::unwrapSingleElement($rawRowArg),
            $argQuotedMasks[1] ?? false,
            self::unwrapSingleElement($rawColArg),
            $argQuotedMasks[2] ?? false,
            $arg0SparseRange,
            $arg0ValueUnionAreas
        );
    }

    /**
     * @param array{0: string, 1: mixed, 2: int, 3: int} $matrixMaskNorm
     * @param ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed} $sparseMeta
     * @param ?array<int, array{value: mixed, reference: ?string, validReference: ?string, sparseRange?: ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed}, quotedMask?: mixed}> $valueUnionAreas
     */
    private static function resolveScalarIndexQuotedMask(
        mixed $matrix,
        mixed $matrixMask,
        array $matrixMaskNorm,
        mixed $rowArg,
        mixed $rowMask,
        mixed $colArg,
        mixed $colMask,
        ?array $sparseMeta = null,
        ?array $valueUnionAreas = null
    ): mixed {
        $explicitColumnNum = $colArg !== null;
        if ($rowArg === null) {
            $rowArg = 0;
        }
        if (
            is_array($rowArg)
            || is_array($colArg)
            || self::argContainsUnquotedError($rowArg, $rowMask)
            || self::argContainsUnquotedError($colArg, $colMask)
            || (is_numeric($rowArg) && (!is_finite((float) $rowArg) || abs((float) $rowArg) > AddressRange::MAX_ROW))
            || ($colArg !== null && is_numeric($colArg) && (!is_finite((float) $colArg) || abs((float) $colArg) > AddressRange::MAX_ROW))
        ) {
            return false;
        }

        $rowNum = $rowArg;
        $colNum = $colArg ?? 0;
        if ($valueUnionAreas === null && $sparseMeta === null && is_scalar($matrix)) {
            if (($rowNum === 0 || $rowNum === 1) && ($colNum === 0 || $colNum === 1) && ($rowNum === 1 || $colNum === 1)) {
                return self::maskForSingleElement($matrixMask);
            }

            return false;
        }

        try {
            $rowNum = LookupRef\LookupRefValidations::validatePositiveInt($rowNum);
            $colNum = LookupRef\LookupRefValidations::validatePositiveInt($colNum);
        } catch (Exception) {
            return false;
        }

        if ($valueUnionAreas !== null) {
            if ($rowNum === 0) {
                return false;
            }
            $rowOffset = $rowNum;
            foreach ($valueUnionAreas as $area) {
                $areaSparse = is_array($area['sparseRange'] ?? null) ? $area['sparseRange'] : null;
                $areaRows = $areaSparse !== null
                    ? ($areaSparse['maxRow'] - $areaSparse['minRow'] + 1)
                    : (is_array($area['value']) ? count($area['value']) : 1);
                if ($rowOffset <= $areaRows) {
                    $areaMask = $area['quotedMask'] ?? false;
                    if ($areaMask === false) {
                        return false;
                    }
                    $areaMaskNorm = $areaSparse === null ? self::normalizeGrid($areaMask) : ['scalar', false, 1, 1];

                    return self::resolveScalarIndexQuotedMask(
                        $area['value'],
                        $areaMask,
                        $areaMaskNorm,
                        $rowOffset,
                        false,
                        $explicitColumnNum ? $colNum : null,
                        false,
                        $areaSparse,
                        null
                    );
                }
                $rowOffset -= $areaRows;
            }

            return false;
        }

        if ($sparseMeta !== null) {
            $numRows = $sparseMeta['maxRow'] - $sparseMeta['minRow'] + 1;
            $numCols = $sparseMeta['maxCol'] - $sparseMeta['minCol'] + 1;
            if (!$explicitColumnNum && $numRows === 1 && $rowNum > 1) {
                if ($rowNum > $numCols) {
                    return false;
                }
                $targetColStr = Coordinate::stringFromColumnIndex($sparseMeta['minCol'] + $rowNum - 1);
                $cellQuoted = is_array($matrixMask)
                    ? (is_array($matrixMask[$sparseMeta['minRow']] ?? null) && ($matrixMask[$sparseMeta['minRow']][$targetColStr] ?? false) === true)
                    : ($matrixMask === true);

                return [$targetColStr => [$cellQuoted]];
            }
            if ($rowNum > $numRows || $colNum > $numCols) {
                return false;
            }
            if ($rowNum === 0 && $colNum === 0) {
                return $matrixMask;
            }
            if ($colNum === 0) {
                $targetRow = $sparseMeta['minRow'] + $rowNum - 1;
                $rowMaskSlice = [];
                $popRow = is_array($matrixMask) && is_array($matrixMask[$targetRow] ?? null) ? $matrixMask[$targetRow] : null;
                for ($c = $sparseMeta['minCol']; $c <= $sparseMeta['maxCol']; ++$c) {
                    $colStr = Coordinate::stringFromColumnIndex($c);
                    $rowMaskSlice[$colStr] = is_bool($matrixMask)
                        ? $matrixMask
                        : (($popRow[$colStr] ?? false) === true);
                }

                return [$targetRow => $rowMaskSlice];
            }
            $targetColStr = Coordinate::stringFromColumnIndex($sparseMeta['minCol'] + $colNum - 1);
            if ($rowNum === 0) {
                if ($numRows <= LookupRef\Indirect::SPARSE_RANGE_CELL_THRESHOLD) {
                    $colMaskSlice = [];
                    for ($r = $sparseMeta['minRow']; $r <= $sparseMeta['maxRow']; ++$r) {
                        $cellQuoted = is_bool($matrixMask)
                            ? $matrixMask
                            : (is_array($matrixMask) && is_array($matrixMask[$r] ?? null) && ($matrixMask[$r][$targetColStr] ?? false) === true);
                        $colMaskSlice[] = [$cellQuoted];
                    }

                    return $colMaskSlice;
                }
                if (!is_array($matrixMask)) {
                    return $matrixMask === true;
                }
                $colSparseMask = [];
                $hasQuoted = false;
                foreach ($matrixMask as $rKey => $rowVals) {
                    if (is_array($rowVals) && array_key_exists($targetColStr, $rowVals)) {
                        $cellQuoted = $rowVals[$targetColStr] === true;
                        $colSparseMask[$rKey] = [$targetColStr => $cellQuoted];
                        if ($cellQuoted) {
                            $hasQuoted = true;
                        }
                    }
                }

                return $hasQuoted ? $colSparseMask : false;
            }
            $targetRow = $sparseMeta['minRow'] + $rowNum - 1;

            return is_bool($matrixMask)
                ? $matrixMask
                : (is_array($matrixMask) && is_array($matrixMask[$targetRow] ?? null) && ($matrixMask[$targetRow][$targetColStr] ?? false) === true);
        }

        if (!is_array($matrix)) {
            return false;
        }

        if (!$explicitColumnNum && count($matrix) === 1 && $rowNum > 1) {
            $matrixKey = array_keys($matrix)[0];
            if (is_array($matrix[$matrixKey])) {
                $tempMatrix = [];
                $tempMask = [];
                $colIdx = 0;
                foreach ($matrix[$matrixKey] as $key => $value) {
                    $tempMatrix[$key] = [$value];
                    $tempMask[] = [self::gridElementAt($matrixMaskNorm, 0, $colIdx, false) === true];
                    ++$colIdx;
                }
                $matrix = $tempMatrix;
                $matrixMask = $tempMask;
                $matrixMaskNorm = self::normalizeGrid($matrixMask);
            }
        }

        if ($rowNum > count($matrix)) {
            return false;
        }
        $rowKeys = array_keys($matrix);
        $firstRow = $matrix[$rowKeys[0]] ?? null;
        if (!is_array($firstRow) || $colNum > count($firstRow)) {
            return false;
        }

        if ($rowNum === 0 && $colNum === 0) {
            return $matrixMask;
        }
        if ($colNum === 0) {
            $rowSlice = [];
            $colCount = count($firstRow);
            for ($c = 0; $c < $colCount; ++$c) {
                $rowSlice[] = self::gridElementAt($matrixMaskNorm, $rowNum - 1, $c, false) === true;
            }

            return [$rowSlice];
        }
        if ($rowNum === 0) {
            $colSlice = [];
            $rowCount = count($matrix);
            for ($r = 0; $r < $rowCount; ++$r) {
                $colSlice[] = [self::gridElementAt($matrixMaskNorm, $r, $colNum - 1, false) === true];
            }

            return $colSlice;
        }

        return self::gridElementAt($matrixMaskNorm, $rowNum - 1, $colNum - 1, false);
    }

    /**
     * @param array<int, mixed> $orderedArgs
     * @param array<int, mixed> $argQuotedMasks
     */
    private static function argsContainQuotedError(array $orderedArgs, array $argQuotedMasks): bool
    {
        foreach ($orderedArgs as $idx => $argVal) {
            if ($argVal instanceof Cell) {
                continue;
            }
            $mask = $argQuotedMasks[$idx] ?? false;
            if ($mask !== false && self::argContainsQuotedError($argVal, $mask)) {
                return true;
            }
        }

        return false;
    }

    private static function argContainsQuotedError(mixed $value, mixed $quotedMask): bool
    {
        if ($quotedMask === false) {
            return false;
        }
        if (is_array($value)) {
            $maskValues = is_array($quotedMask) ? array_values($quotedMask) : null;
            $idx = 0;
            foreach ($value as $item) {
                $itemMask = $quotedMask === true ? true : ($maskValues[$idx] ?? false);
                if ($itemMask !== false && self::argContainsQuotedError($item, $itemMask)) {
                    return true;
                }
                ++$idx;
            }

            return false;
        }

        return $quotedMask === true
            && is_string($value)
            && $value !== Functions::NOT_YET_IMPLEMENTED
            && Information\ErrorValue::isError($value, true);
    }

    /**
     * Broadcast arbitrary scalar/1D/2D operands using ArrayArgumentHelper dimensions and evaluate
     * element-by-element while passing each element's quoted-string provenance.
     *
     * @param array<int, mixed> $args
     * @param array<int, mixed> $masks
     * @param callable(array<int, mixed>, array<int, bool>): string $scalarEval
     *
     * @return array<int, array<int, string>>|string
     */
    private static function evaluateQuotedGridBroadcast(array $args, array $masks, callable $scalarEval): array|string
    {
        $hasArray = false;
        foreach ($args as $argVal) {
            if (is_array($argVal)) {
                $hasArray = true;

                break;
            }
        }
        if (!$hasArray) {
            $elemMasks = [];
            foreach ($args as $idx => $ignored) {
                $elemMasks[$idx] = self::maskForSingleElement($masks[$idx] ?? false);
            }

            return $scalarEval($args, $elemMasks);
        }

        $grids = [];
        $maskGrids = [];
        $rows = 1;
        $columns = 1;
        foreach ($args as $idx => $argVal) {
            $grid = self::normalizeGrid($argVal);
            $grids[$idx] = $grid;
            $maskGrids[$idx] = self::normalizeGrid($masks[$idx] ?? false);
            $r = $grid[2];
            $c = $grid[3];
            $rows = ($rows === 1 || $r === 1) ? max($rows, $r) : min($rows, $r);
            $columns = ($columns === 1 || $c === 1) ? max($columns, $c) : min($columns, $c);
        }

        $matrix = [];
        for ($r = 0; $r < $rows; ++$r) {
            for ($c = 0; $c < $columns; ++$c) {
                $elemArgs = [];
                $elemMasks = [];
                foreach ($grids as $idx => $grid) {
                    $elemArgs[$idx] = self::unwrapSingleElement(self::gridElementAt($grid, $r, $c, null));
                    $elemMasks[$idx] = self::maskForSingleElement(self::gridElementAt($maskGrids[$idx], $r, $c, false));
                }
                $matrix[$r][$c] = $scalarEval($elemArgs, $elemMasks);
            }
        }

        return $matrix;
    }

    private static function extractQuotedTextScalar(mixed $value, bool $quoted): string
    {
        $value = self::unwrapSingleElement($value);
        if (!$quoted && is_string($value) && Information\ErrorValue::isError($value, true)) {
            throw new Exception($value);
        }

        return TextData\Helpers::extractString($value, false);
    }

    private static function extractQuotedIntScalar(mixed $value, bool $quoted, int $minValue, int $defaultValue = 0, bool $throwIfError = false): int
    {
        $value = self::unwrapSingleElement($value);
        if (is_string($value) && Information\ErrorValue::isError($value, true)) {
            throw new Exception($quoted ? ExcelError::VALUE() : $value);
        }

        return TextData\Helpers::extractInt($value, $minValue, $defaultValue, $throwIfError);
    }

    private static function evaluateQuotedReptScalar(mixed $strArg, bool $strQuoted, mixed $timesArg, bool $timesQuoted): string
    {
        $strArg = self::unwrapSingleElement($strArg);
        $timesArg = self::unwrapSingleElement($timesArg);
        if (!$timesQuoted && is_string($timesArg) && Information\ErrorValue::isError($timesArg, true)) {
            return $timesArg;
        }
        if (!is_numeric($timesArg) || (float) $timesArg < 0.0 || !is_finite((float) $timesArg)) {
            return ExcelError::VALUE();
        }
        $strVal = TextData\Helpers::extractString($strArg);
        if (!$strQuoted && Information\ErrorValue::isError($strVal, true)) {
            return $strVal;
        }
        if ($strVal === '') {
            return '';
        }
        $charLen = StringHelper::countCharacters($strVal);
        if ($charLen > 0 && floor((float) $timesArg) > (DataType::MAX_STRING_LENGTH / $charLen)) {
            return ExcelError::VALUE();
        }

        return str_repeat($strVal, (int) $timesArg);
    }

    /**
     * Evaluate CONCAT, CONCATENATE, TEXTJOIN, REPT, LEFT, RIGHT, MID, REPLACE, and SUBSTITUTE
     * when at least one input contains a quoted error-shaped string literal so quoted literals are
     * processed as text rather than prematurely short-circuiting as genuine Excel errors.
     *
     * @param array<int, mixed> $orderedArgs
     * @param array<int, mixed> $argQuotedMasks
     *
     * @return null|array<mixed>|string
     */
    private function evaluateQuotedTextConcatFunction(string $functionName, array $orderedArgs, array $argQuotedMasks, ?Cell $cell = null): array|string|null
    {
        if ($functionName === 'REPT') {
            return self::evaluateQuotedGridBroadcast(
                [$orderedArgs[0] ?? '', $orderedArgs[1] ?? null],
                [$argQuotedMasks[0] ?? false, $argQuotedMasks[1] ?? false],
                static fn (array $eArgs, array $eMasks): string => self::evaluateQuotedReptScalar(
                    $eArgs[0],
                    $eMasks[0],
                    $eArgs[1],
                    $eMasks[1]
                )
            );
        }

        if ($functionName === 'LEFT' || $functionName === 'RIGHT') {
            return self::evaluateQuotedGridBroadcast(
                [$orderedArgs[0] ?? '', array_key_exists(1, $orderedArgs) ? $orderedArgs[1] : 1],
                [$argQuotedMasks[0] ?? false, $argQuotedMasks[1] ?? false],
                static function (array $eArgs, array $eMasks) use ($functionName): string {
                    try {
                        $str = self::extractQuotedTextScalar($eArgs[0], $eMasks[0]);
                        $chars = self::extractQuotedIntScalar($eArgs[1], $eMasks[1], 0, 1);
                    } catch (Exception $e) {
                        return $e->getMessage();
                    }

                    return $functionName === 'LEFT'
                        ? mb_substr($str, 0, $chars, 'UTF-8')
                        : mb_substr($str, max(0, mb_strlen($str, 'UTF-8') - $chars), $chars, 'UTF-8');
                }
            );
        }

        if ($functionName === 'MID') {
            return self::evaluateQuotedGridBroadcast(
                [$orderedArgs[0] ?? '', $orderedArgs[1] ?? null, $orderedArgs[2] ?? null],
                [$argQuotedMasks[0] ?? false, $argQuotedMasks[1] ?? false, $argQuotedMasks[2] ?? false],
                static function (array $eArgs, array $eMasks): string {
                    try {
                        $str = self::extractQuotedTextScalar($eArgs[0], $eMasks[0]);
                        $start = self::extractQuotedIntScalar($eArgs[1], $eMasks[1], 1);
                        $chars = self::extractQuotedIntScalar($eArgs[2], $eMasks[2], 0);
                    } catch (Exception $e) {
                        return $e->getMessage();
                    }

                    return mb_substr($str, $start - 1, $chars, 'UTF-8');
                }
            );
        }

        if ($functionName === 'REPLACE') {
            return self::evaluateQuotedGridBroadcast(
                [$orderedArgs[0] ?? '', $orderedArgs[1] ?? null, $orderedArgs[2] ?? null, $orderedArgs[3] ?? ''],
                [$argQuotedMasks[0] ?? false, $argQuotedMasks[1] ?? false, $argQuotedMasks[2] ?? false, $argQuotedMasks[3] ?? false],
                static function (array $eArgs, array $eMasks): string {
                    try {
                        $start = self::extractQuotedIntScalar($eArgs[1], $eMasks[1], 1, 0, true);
                        $chars = self::extractQuotedIntScalar($eArgs[2], $eMasks[2], 0, 0, true);
                        $oldText = self::extractQuotedTextScalar($eArgs[0], $eMasks[0]);
                        $newText = self::extractQuotedTextScalar($eArgs[3], $eMasks[3]);
                        $oldLen = StringHelper::countCharacters($oldText);
                        $newLen = StringHelper::countCharacters($newText);
                        $leftLen = min($start - 1, $oldLen);
                        $rightStart = ($start - 1 >= $oldLen || $chars >= $oldLen - ($start - 1))
                            ? $oldLen
                            : ($start + $chars - 1);
                        if (($leftLen + $newLen + ($oldLen - $rightStart)) > DataType::MAX_STRING_LENGTH) {
                            return ExcelError::VALUE();
                        }
                        $left = StringHelper::substring($oldText, 0, $leftLen);
                        $right = $rightStart >= $oldLen ? '' : StringHelper::substring($oldText, $rightStart, null);
                    } catch (Exception $e) {
                        return $e->getMessage();
                    }
                    $returnValue = $left . $newText . $right;

                    return StringHelper::countCharacters($returnValue) > DataType::MAX_STRING_LENGTH
                        ? ExcelError::VALUE()
                        : $returnValue;
                }
            );
        }

        if ($functionName === 'SUBSTITUTE') {
            return self::evaluateQuotedGridBroadcast(
                [$orderedArgs[0] ?? '', $orderedArgs[1] ?? '', $orderedArgs[2] ?? '', $orderedArgs[3] ?? null],
                [$argQuotedMasks[0] ?? false, $argQuotedMasks[1] ?? false, $argQuotedMasks[2] ?? false, $argQuotedMasks[3] ?? false],
                static function (array $eArgs, array $eMasks): string {
                    try {
                        $text = self::extractQuotedTextScalar($eArgs[0], $eMasks[0]);
                        $fromText = self::extractQuotedTextScalar($eArgs[1], $eMasks[1]);
                        $toText = self::extractQuotedTextScalar($eArgs[2], $eMasks[2]);
                        $instance = $eArgs[3];
                        if ($instance === null) {
                            if ($fromText === '') {
                                $returnValue = $text;
                            } else {
                                $textLen = StringHelper::countCharacters($text);
                                $fromLen = StringHelper::countCharacters($fromText);
                                $toLen = StringHelper::countCharacters($toText);
                                if ($toLen > $fromLen) {
                                    $matches = substr_count($text, $fromText);
                                    if ($matches > 0 && ($textLen + $matches * ($toLen - $fromLen)) > DataType::MAX_STRING_LENGTH) {
                                        return ExcelError::VALUE();
                                    }
                                }
                                $returnValue = str_replace($fromText, $toText, $text);
                            }
                        } else {
                            if (is_bool($instance)) {
                                if ($instance === false || Functions::getCompatibilityMode() !== Functions::COMPATIBILITY_OPENOFFICE) {
                                    return ExcelError::VALUE();
                                }
                                $instance = 1;
                            }
                            $instanceNum = self::extractQuotedIntScalar($instance, $eMasks[3], 1, 0, true);
                            if ($fromText === '') {
                                $returnValue = $text;
                            } else {
                                $pos = -1;
                                $remaining = $instanceNum;
                                while ($remaining > 0) {
                                    $pos = mb_strpos($text, $fromText, $pos + 1, 'UTF-8');
                                    if ($pos === false) {
                                        break;
                                    }
                                    --$remaining;
                                }
                                if ($pos === false) {
                                    $returnValue = $text;
                                } else {
                                    $fromLen = StringHelper::countCharacters($fromText);
                                    $toLen = StringHelper::countCharacters($toText);
                                    if ((StringHelper::countCharacters($text) - $fromLen + $toLen) > DataType::MAX_STRING_LENGTH) {
                                        return ExcelError::VALUE();
                                    }
                                    $returnValue = StringHelper::substring($text, 0, $pos)
                                        . $toText
                                        . StringHelper::substring($text, $pos + $fromLen, null);
                                }
                            }
                        }
                    } catch (Exception $e) {
                        return $e->getMessage();
                    }

                    return StringHelper::countCharacters($returnValue) > DataType::MAX_STRING_LENGTH
                        ? ExcelError::VALUE()
                        : $returnValue;
                }
            );
        }

        if ($functionName === 'TEXTBEFORE' || $functionName === 'TEXTAFTER') {
            $delimArg = $orderedArgs[1] ?? '';
            $delimMask = $argQuotedMasks[1] ?? false;
            $delimError = null;
            if (is_array($delimArg)) {
                $flatDelims = Functions::flattenArray($delimArg);
                $flatDelimMasks = self::flattenMaskToMatchArray($delimArg, $delimMask);
                foreach ($flatDelims as $pos => $dItem) {
                    if (!($flatDelimMasks[$pos] ?? false) && is_string($dItem) && Information\ErrorValue::isError($dItem, true)) {
                        $delimError = $dItem;

                        break;
                    }
                }
                $delimQuoted = $delimError === null;
            } else {
                $delimQuoted = self::maskForSingleElement($delimMask);
                if (!$delimQuoted && is_string($delimArg) && Information\ErrorValue::isError($delimArg, true)) {
                    $delimError = $delimArg;
                }
            }
            $isBefore = $functionName === 'TEXTBEFORE';

            return self::evaluateQuotedGridBroadcast(
                [
                    $orderedArgs[0] ?? '',
                    array_key_exists(2, $orderedArgs) ? $orderedArgs[2] : 1,
                    array_key_exists(3, $orderedArgs) ? $orderedArgs[3] : 0,
                    array_key_exists(4, $orderedArgs) ? $orderedArgs[4] : 0,
                    array_key_exists(5, $orderedArgs) ? $orderedArgs[5] : ExcelError::NA(),
                ],
                [
                    $argQuotedMasks[0] ?? false,
                    $argQuotedMasks[2] ?? false,
                    $argQuotedMasks[3] ?? false,
                    $argQuotedMasks[4] ?? false,
                    $argQuotedMasks[5] ?? false,
                ],
                static function (array $eArgs, array $eMasks) use ($isBefore, $delimArg, $delimQuoted, $delimError): string {
                    if (!$eMasks[0] && is_string($eArgs[0]) && Information\ErrorValue::isError($eArgs[0], true)) {
                        return $eArgs[0];
                    }
                    if ($delimError !== null) {
                        return $delimError;
                    }
                    foreach ([1, 2, 3] as $numIdx) {
                        if (is_string($eArgs[$numIdx]) && Information\ErrorValue::isError($eArgs[$numIdx], true)) {
                            return $eMasks[$numIdx] ? ExcelError::VALUE() : $eArgs[$numIdx];
                        }
                    }

                    return TextData\Extract::beforeAfterQuoted(
                        $isBefore,
                        $eArgs[0],
                        $eMasks[0],
                        $delimArg,
                        $delimQuoted,
                        $eArgs[1],
                        $eArgs[2],
                        $eArgs[3],
                        $eArgs[4]
                    );
                }
            );
        }

        if ($functionName === 'CONCAT') {
            $out = '';
            $outLen = 0;
            foreach ($orderedArgs as $idx => $argVal) {
                $flatVals = Functions::flattenArray($argVal);
                $flatMasks = self::flattenMaskToMatchArray($argVal, $argQuotedMasks[$idx] ?? false);
                foreach ($flatVals as $pos => $item) {
                    $str = TextData\Helpers::extractString($item);
                    if (!($flatMasks[$pos] ?? false) && Information\ErrorValue::isError($str, true)) {
                        return $str;
                    }
                    $outLen += StringHelper::countCharacters($str);
                    if ($outLen > DataType::MAX_STRING_LENGTH) {
                        return ExcelError::CALC();
                    }
                    $out .= $str;
                }
            }

            return $out;
        }

        if ($functionName === 'CONCATENATE') {
            $checkArgs = (count($orderedArgs) > 0 && $orderedArgs[count($orderedArgs) - 1] instanceof Cell)
                ? array_slice($orderedArgs, 0, -1)
                : $orderedArgs;
            if (Functions::getCompatibilityMode() === Functions::COMPATIBILITY_GNUMERIC) {
                $out = '';
                $outLen = 0;
                foreach ($checkArgs as $idx => $argVal) {
                    $flatVals = Functions::flattenArray($argVal);
                    $flatMasks = self::flattenMaskToMatchArray($argVal, $argQuotedMasks[$idx] ?? false);
                    foreach ($flatVals as $pos => $item) {
                        $str = TextData\Helpers::extractString($item);
                        if (!($flatMasks[$pos] ?? false) && Information\ErrorValue::isError($str, true)) {
                            return $str;
                        }
                        $outLen += StringHelper::countCharacters($str);
                        if ($outLen > DataType::MAX_STRING_LENGTH) {
                            return ExcelError::CALC();
                        }
                        $out .= $str;
                    }
                }

                return $out;
            }
            $useSingle = $this->getInstanceArrayReturnType() === self::RETURN_ARRAY_AS_VALUE;
            $effectiveArgs = $checkArgs;
            $effectiveMasks = $argQuotedMasks;
            $hasArray = false;
            foreach ($effectiveArgs as $idx => $argVal) {
                if ($useSingle && $cell !== null && is_array($argVal)) {
                    $temp = Functions::convertArrayToCellRange($argVal);
                    if ($temp !== '') {
                        $effectiveArgs[$idx] = Internal\ExcelArrayPseudoFunctions::single($temp, $cell);
                        $effectiveMasks[$idx] = false;
                    }
                }
                if (is_array($effectiveArgs[$idx])) {
                    $hasArray = true;
                }
            }
            if (!$hasArray) {
                $out = '';
                $outLen = 0;
                foreach ($effectiveArgs as $idx => $argVal) {
                    $str = TextData\Helpers::extractString($argVal);
                    if (!self::maskForSingleElement($effectiveMasks[$idx] ?? false) && Information\ErrorValue::isError($str, true)) {
                        return $str;
                    }
                    $outLen += StringHelper::countCharacters($str);
                    if ($outLen > DataType::MAX_STRING_LENGTH) {
                        return ExcelError::CALC();
                    }
                    $out .= $str;
                }

                return $out;
            }
            /** @var array<int, array<int, string>>|string $acc */
            $acc = '';
            $accMask = false;
            foreach ($effectiveArgs as $idx => $argVal) {
                $op1 = self::boolToString($acc);
                $op2 = self::boolToString($argVal);
                [$rows, $columns] = self::checkMatrixOperands($op1, $op2, 2);
                $mask1Norm = self::normalizeGrid($accMask);
                $mask2Norm = self::normalizeGrid($effectiveMasks[$idx] ?? false);
                /** @var mixed[][] $op1 */
                /** @var mixed[][] $op2 */
                $next = [];
                $nextMask = [];
                for ($r = 0; $r < $rows; ++$r) {
                    for ($c = 0; $c < $columns; ++$c) {
                        $rawElem1 = self::unwrapSingleElement($op1[$r][$c] ?? '');
                        $elem1Str = StringHelper::convertToString($rawElem1, convertBool: true);
                        $elem1Quoted = self::gridElementAt($mask1Norm, $r, $c, false) === true;
                        if (!$elem1Quoted && Information\ErrorValue::isError($elem1Str, true)) {
                            return $elem1Str;
                        }
                        $rawElem2 = self::unwrapSingleElement($op2[$r][$c] ?? '');
                        $elem2Str = StringHelper::convertToString($rawElem2, convertBool: true);
                        $elem2Quoted = self::gridElementAt($mask2Norm, $r, $c, false) === true;
                        if (!$elem2Quoted && Information\ErrorValue::isError($elem2Str, true)) {
                            return $elem2Str;
                        }
                        if ((StringHelper::countCharacters($elem1Str) + StringHelper::countCharacters($elem2Str)) > DataType::MAX_STRING_LENGTH) {
                            return ExcelError::CALC();
                        }
                        $joined = $elem1Str . $elem2Str;
                        $next[$r][$c] = $joined;
                        $nextMask[$r][$c] = true;
                    }
                }
                $acc = $next;
                $accMask = $nextMask;
            }

            return $acc;
        }

        if ($functionName === 'TEXTJOIN') {
            $delimArg = $orderedArgs[0] ?? '';
            $ignoreArg = $orderedArgs[1] ?? true;
            $argc = count($orderedArgs);
            $flatItems = [];
            for ($idx = 2; $idx < $argc; ++$idx) {
                $argVal = $orderedArgs[$idx];
                $flatVals = is_array($argVal) ? Functions::flattenArray($argVal) : [$argVal];
                $flatMasks = self::flattenMaskToMatchArray($argVal, $argQuotedMasks[$idx] ?? false);
                foreach ($flatVals as $pos => $item) {
                    $str = TextData\Helpers::extractString($item);
                    if (!($flatMasks[$pos] ?? false) && Information\ErrorValue::isError($str, true)) {
                        return $str;
                    }
                    $flatItems[] = $item;
                }
            }
            $evalJoin = static function (mixed $dArg, bool $dQuoted, mixed $iArg, bool $iQuoted) use ($flatItems): string {
                $delim = TextData\Helpers::extractString($dArg ?? '');
                if (!$dQuoted && Information\ErrorValue::isError($delim, true)) {
                    return $delim;
                }
                if (!$iQuoted && is_string($iArg) && Information\ErrorValue::isError($iArg, true)) {
                    return $iArg;
                }
                $ignoreEmpty = (bool) ($iArg ?? true);
                $delimLen = StringHelper::countCharacters($delim);
                $totalLength = 0;
                $parts = [];
                foreach ($flatItems as $item) {
                    if ($ignoreEmpty && ((is_string($item) && trim($item) === '') || $item === null)) {
                        continue;
                    }
                    $part = is_bool($item) ? TextData\Helpers::convertBooleanValue($item) : StringHelper::convertToString($item);
                    if ($parts !== []) {
                        $totalLength += $delimLen;
                    }
                    $totalLength += StringHelper::countCharacters($part);
                    if ($totalLength > DataType::MAX_STRING_LENGTH) {
                        return ExcelError::CALC();
                    }
                    $parts[] = $part;
                }

                return implode($delim, $parts);
            };

            return self::evaluateQuotedGridBroadcast(
                [$delimArg, $ignoreArg],
                [$argQuotedMasks[0] ?? false, $argQuotedMasks[1] ?? false],
                static fn (array $eArgs, array $eMasks): string => $evalJoin(
                    $eArgs[0],
                    $eMasks[0],
                    $eArgs[1],
                    $eMasks[1]
                )
            );
        }

        return null;
    }

    /** @param mixed[] $args */
    private static function concatExceedsMaxLength(array $args): bool
    {
        $totalLength = 0;
        foreach ($args as $arg) {
            if ($arg instanceof Cell) {
                continue;
            }
            foreach (is_array($arg) ? Functions::flattenArray($arg) : [$arg] as $item) {
                $str = TextData\Helpers::extractString($item);
                $totalLength += StringHelper::countCharacters($str);
                if ($totalLength > DataType::MAX_STRING_LENGTH) {
                    return true;
                }
            }
        }

        return false;
    }

    /** @param mixed[] $args */
    private static function concatenateSingleFailed(array $args, Cell $cell): bool
    {
        foreach ($args as $arg) {
            if ($arg instanceof Cell || !is_array($arg)) {
                continue;
            }
            $range = Functions::convertArrayToCellRange($arg);
            if ($range !== '' && Internal\ExcelArrayPseudoFunctions::single($range, $cell) === ExcelError::VALUE()) {
                return true;
            }
        }

        return false;
    }

    private static function argContainsUnquotedError(mixed $value, mixed $quotedMask): bool
    {
        if ($quotedMask === true) {
            return false;
        }
        if (is_array($value)) {
            $maskValues = is_array($quotedMask) ? array_values($quotedMask) : null;
            $idx = 0;
            foreach ($value as $item) {
                $itemMask = $maskValues !== null ? ($maskValues[$idx] ?? false) : false;
                if (self::argContainsUnquotedError($item, $itemMask)) {
                    return true;
                }
                ++$idx;
            }

            return false;
        }

        return is_string($value) && Information\ErrorValue::isError($value, true);
    }

    /**
     * @param array<mixed>|false $tokens
     *
     * @return array<int, mixed>|false|string
     */
    private function processTokenStack(false|array $tokens, ?string $cellID = null, ?Cell $cell = null)
    {
        if ($tokens === false) {
            return false;
        }
        $this->lastFormulaSparseRange = null;
        $this->lastFormulaSparseUnionAreas = null;
        $this->lastFormulaUnionIsValue = false;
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
                        $recursiveCalc = new self($cell->getWorksheet()->getParent());
                        $recursiveCalc->setInstanceArrayReturnType($this->getInstanceArrayReturnType());
                        $recursiveCalc->preserveSparseResult = true;
                        $rangeValue = $recursiveCalc->calculateFormulaValue("={$cellRange}", $cellRange, $cell);
                        $structStackItem = $stack->getStackItem('Value', $rangeValue, null);
                        if ($recursiveCalc->lastFormulaSparseRange !== null) {
                            $structStackItem['sparseRange'] = $recursiveCalc->lastFormulaSparseRange;
                        }
                        $stack->pushStackItem($structStackItem);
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

                if ($token !== ':' && $token !== '∪') {
                    if (is_array($operand1Data['sparseRange'] ?? null)) {
                        /** @var array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed} $sparse1 */
                        $sparse1 = $operand1Data['sparseRange'];
                        $operand1Data['value'] = $this->materializeSparseRange($sparse1, $operand1Data['value']);
                        if (array_key_exists('quotedMask', $operand1Data)) {
                            $operand1Data['quotedMask'] = self::materializeSparseQuotedMask($sparse1, $operand1Data['quotedMask']);
                        }
                        unset($operand1Data['sparseRange']);
                    } elseif (is_array($operand1Data['unionAreas'] ?? null) && self::unionHasSparseArea($operand1Data['unionAreas'])) {
                        /** @var array<int, array{value: mixed, reference: ?string, validReference: ?string, sparseRange?: ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed}, quotedMask?: mixed}> $unionAreas1 */
                        $unionAreas1 = $operand1Data['unionAreas'];
                        $operand1Data['value'] = $this->materializeUnionAreas($unionAreas1);
                        if (array_key_exists('quotedMask', $operand1Data)) {
                            $operand1Data['quotedMask'] = self::materializeUnionQuotedMask($unionAreas1, $operand1Data['quotedMask']);
                        }
                        unset($operand1Data['unionAreas']);
                    }
                    if (is_array($operand2Data['sparseRange'] ?? null)) {
                        /** @var array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed} $sparse2 */
                        $sparse2 = $operand2Data['sparseRange'];
                        $operand2Data['value'] = $this->materializeSparseRange($sparse2, $operand2Data['value']);
                        if (array_key_exists('quotedMask', $operand2Data)) {
                            $operand2Data['quotedMask'] = self::materializeSparseQuotedMask($sparse2, $operand2Data['quotedMask']);
                        }
                        unset($operand2Data['sparseRange']);
                    } elseif (is_array($operand2Data['unionAreas'] ?? null) && self::unionHasSparseArea($operand2Data['unionAreas'])) {
                        /** @var array<int, array{value: mixed, reference: ?string, validReference: ?string, sparseRange?: ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed}, quotedMask?: mixed}> $unionAreas2 */
                        $unionAreas2 = $operand2Data['unionAreas'];
                        $operand2Data['value'] = $this->materializeUnionAreas($unionAreas2);
                        if (array_key_exists('quotedMask', $operand2Data)) {
                            $operand2Data['quotedMask'] = self::materializeUnionQuotedMask($unionAreas2, $operand2Data['quotedMask']);
                        }
                        unset($operand2Data['unionAreas']);
                    }
                }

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
                        $result = $this->executeBinaryComparisonOperation($operand1, $operand2, (string) $token, $stack);
                        if (isset($storeKey)) {
                            $branchStore[$storeKey] = $result;
                        }

                        break;
                    // Binary Operators
                    case ':': // Range
                        if ($operand1Data['type'] === 'Error') {
                            $stack->push('Error', $operand1Data['value'], null);

                            break;
                        }
                        if (
                            ($operand1Data['reference'] ?? null) === null
                            || in_array($operand1Data['type'], ['Defined Formula', 'Invalid Reference'], true)
                        ) {
                            if ($operand1Data['type'] === 'Quoted String' || self::maskForSingleElement(self::extractQuotedMask($operand1Data))) {
                                $stack->push('Error', ExcelError::REF(), null);

                                break;
                            }
                            $rawError1 = self::extractRawErrorValue($operand1Data['value'] ?? null);
                            if ($rawError1 !== null) {
                                $stack->push('Error', $rawError1, null);

                                break;
                            }
                            if (($operand1Data['reference'] ?? null) === null) {
                                $stack->push('Error', ExcelError::REF(), null);

                                break;
                            }
                        }
                        if ($operand2Data['type'] === 'Error') {
                            $stack->push('Error', $operand2Data['value'], null);

                            break;
                        }
                        if (
                            ($operand2Data['reference'] ?? null) === null
                            || in_array($operand2Data['type'], ['Defined Formula', 'Invalid Reference'], true)
                        ) {
                            if ($operand2Data['type'] === 'Quoted String' || self::maskForSingleElement(self::extractQuotedMask($operand2Data))) {
                                $stack->push('Error', ExcelError::REF(), null);

                                break;
                            }
                            $rawError2 = self::extractRawErrorValue($operand2Data['value'] ?? null);
                            if ($rawError2 !== null) {
                                $stack->push('Error', $rawError2, null);

                                break;
                            }
                            if (($operand2Data['reference'] ?? null) === null) {
                                $stack->push('Error', ExcelError::REF(), null);

                                break;
                            }
                        }
                        $operand1IsErrorRef = in_array($operand1Data['type'], ['Error Reference', 'Invalid Reference'], true);
                        $operand2IsErrorRef = in_array($operand2Data['type'], ['Error Reference', 'Invalid Reference'], true);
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
                        $op2ref = $operand2Data['reference'] ?? '';
                        [$sheet2, $operand2Data['reference']] = Worksheet::extractSheetTitle($op2ref, true, true);
                        if ($sheet2 === '' || $sheet2 === null) {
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
                            $isErrorRef = false;
                            $rangeSparseRange = null;
                            if ($pCellParent !== null && $this->spreadsheet !== null) {
                                $targetSheet = $this->spreadsheet->getSheetByName($sheet1);
                                if (
                                    $operand1IsErrorRef
                                    || $operand2IsErrorRef
                                    || $targetSheet === null
                                ) {
                                    $cellValue = ExcelError::REF();
                                    $isErrorRef = true;
                                } else {
                                    $sparseExtracted = LookupRef\Indirect::extractSparseRangeIfEligible($targetSheet, $cellRef);
                                    if ($sparseExtracted !== null) {
                                        $cellValue = $sparseExtracted['values'];
                                        $rangeSparseRange = $sparseExtracted['meta'];
                                        $cellRef = "'" . str_replace("'", "''", $targetSheet->getTitle()) . "'!" . $cellRef;
                                    } else {
                                        $cellValue = $this->extractCellRange($cellRef, $targetSheet, false);
                                    }
                                }
                            } else {
                                return $this->raiseFormulaError('Unable to access Cell Reference');
                            }

                            $this->debugLog->writeDebugLog('Evaluation Result is %s', $this->showTypeDetails($cellValue));
                            $rangeStackItem = $stack->getStackItem($isErrorRef ? 'Error Reference' : 'Cell Reference', $cellValue, $cellRef);
                            if ($rangeSparseRange !== null) {
                                $rangeStackItem['sparseRange'] = $rangeSparseRange;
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
                        $result = $this->executeNumericBinaryOperation($operand1, $operand2, $token, $stack);
                        if (isset($storeKey)) {
                            $branchStore[$storeKey] = $result;
                        }

                        break;
                    case '&':            //    Concatenation
                        //    If either of the operands is a matrix, we need to treat them both as matrices
                        //        (converting the other operand to a matrix if need be); then perform the required
                        //        matrix operation
                        $operand1 = self::boolToString($operand1);
                        $operand2 = self::boolToString($operand2);
                        $op1Mask = self::extractQuotedMask($operand1Data);
                        $op2Mask = self::extractQuotedMask($operand2Data);
                        $concatStackType = 'Value';
                        $concatResultMask = false;
                        if (is_array($operand1) || is_array($operand2)) {
                            if (is_string($operand1)) {
                                $operand1 = self::unwrapResult($operand1);
                            }
                            if (is_string($operand2)) {
                                $operand2 = self::unwrapResult($operand2);
                            }
                            //    Ensure that both operands are arrays/matrices
                            [$rows, $columns] = self::checkMatrixOperands($operand1, $operand2, 2);

                            $op1MaskNorm = self::normalizeGrid($op1Mask);
                            $op2MaskNorm = self::normalizeGrid($op2Mask);
                            $concatHasError = false;
                            $concatResultMask = [];
                            for ($row = 0; $row < $rows; ++$row) {
                                $concatResultMask[$row] = [];
                                for ($column = 0; $column < $columns; ++$column) {
                                    /** @var mixed[][] $operand1 */
                                    $op1x = self::boolToString(self::unwrapSingleElement($operand1[$row][$column] ?? ''));
                                    /** @var mixed[][] $operand2 */
                                    $op2x = self::boolToString(self::unwrapSingleElement($operand2[$row][$column] ?? ''));
                                    $op1ElemQuoted = self::maskForSingleElement(self::gridElementAt($op1MaskNorm, $row, $column, false));
                                    $op2ElemQuoted = self::maskForSingleElement(self::gridElementAt($op2MaskNorm, $row, $column, false));
                                    if (is_array($op1x) || (!$op1ElemQuoted && Information\ErrorValue::isError($op1x))) {
                                        if (!is_array($op1x)) {
                                            $operand1[$row][$column] = $op1x;
                                        }
                                        $concatHasError = true;
                                        $concatResultMask[$row][$column] = false;
                                    } elseif (is_array($op2x) || (!$op2ElemQuoted && Information\ErrorValue::isError($op2x))) {
                                        $operand1[$row][$column] = $op2x;
                                        $concatHasError = true;
                                        $concatResultMask[$row][$column] = false;
                                    } else {
                                        /** @var string $op1x */
                                        /** @var string $op2x */
                                        $operand1[$row][$column]
                                            = StringHelper::substring(
                                                $op1x . $op2x,
                                                0,
                                                DataType::MAX_STRING_LENGTH
                                            );
                                        $concatResultMask[$row][$column] = true;
                                    }
                                }
                            }
                            $result = $operand1;
                            if (!$concatHasError) {
                                $concatStackType = 'Quoted String';
                            }
                        } else {
                            $op1IsQuoted = self::maskForSingleElement($op1Mask);
                            $op2IsQuoted = self::maskForSingleElement($op2Mask);
                            if (!$op1IsQuoted && Information\ErrorValue::isError($operand1)) {
                                $result = $operand1;
                            } elseif (!$op2IsQuoted && Information\ErrorValue::isError($operand2)) {
                                $result = $operand2;
                            } else {
                                $result = str_replace('""', self::FORMULA_STRING_QUOTE, self::unwrapResult($operand1) . self::unwrapResult($operand2)); //* @phpstan-ignore binaryOp.invalid (unwrapresult can return mixed rather than string)
                                $result = StringHelper::substring(
                                    $result,
                                    0,
                                    DataType::MAX_STRING_LENGTH
                                );
                                $result = self::FORMULA_STRING_QUOTE . $result . self::FORMULA_STRING_QUOTE;
                            }
                        }
                        $this->debugLog->writeDebugLog('Evaluation Result is %s', $this->showTypeDetails($result));
                        $concatStackItem = $stack->getStackItem($concatStackType, $result);
                        if ($concatResultMask !== false) {
                            $concatStackItem['quotedMask'] = $concatResultMask;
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
                        $unionOp1Raw = is_array($operand1) ? $operand1 : [[$operand1]];
                        $unionOp2Raw = is_array($operand2) ? $operand2 : [[$operand2]];
                        $cellUnion = array_merge($unionOp1Raw, $unionOp2Raw);
                        $unionAreas = [];
                        if (($operand1Data['type'] ?? '') === 'Union Reference' && is_array($operand1Data['unionAreas'] ?? null)) {
                            $unionAreas = $operand1Data['unionAreas'];
                        } else {
                            $unionAreas[] = [
                                'value' => $unionOp1Raw,
                                'reference' => is_string($operand1Data['reference'] ?? null) ? $operand1Data['reference'] : null,
                                'validReference' => self::extractValidReference($operand1Data, $pCellWorksheet),
                                'sparseRange' => is_array($operand1Data['sparseRange'] ?? null) ? $operand1Data['sparseRange'] : null,
                                'quotedMask' => $operand1Data['quotedMask'] ?? false,
                            ];
                        }
                        if (($operand2Data['type'] ?? '') === 'Union Reference' && is_array($operand2Data['unionAreas'] ?? null)) {
                            foreach ($operand2Data['unionAreas'] as $area) {
                                $unionAreas[] = $area;
                            }
                        } else {
                            $unionAreas[] = [
                                'value' => $unionOp2Raw,
                                'reference' => is_string($operand2Data['reference'] ?? null) ? $operand2Data['reference'] : null,
                                'validReference' => self::extractValidReference($operand2Data, $pCellWorksheet),
                                'sparseRange' => is_array($operand2Data['sparseRange'] ?? null) ? $operand2Data['sparseRange'] : null,
                                'quotedMask' => $operand2Data['quotedMask'] ?? false,
                            ];
                        }
                        $this->debugLog->writeDebugLog('Evaluation Result is %s', $this->showTypeDetails($cellUnion));
                        $unionStackItem = $stack->getStackItem('Union Reference', $cellUnion, null);
                        $unionStackItem['unionAreas'] = $unionAreas;
                        $stack->pushStackItem($unionStackItem);

                        break;
                }
            } elseif (($token === '~') || ($token === '%')) {
                // if the token is a unary operator, pop one value off the stack, do the operation, and push it back on
                if (($arg = $stack->pop()) === null) {
                    return $this->raiseFormulaError('Internal error - Operand value missing from stack');
                }
                if (is_array($arg['sparseRange'] ?? null)) {
                    /** @var array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed} $unarySparse */
                    $unarySparse = $arg['sparseRange'];
                    $arg = $this->materializeSparseRange($unarySparse, $arg['value']);
                } elseif (is_array($arg['unionAreas'] ?? null) && self::unionHasSparseArea($arg['unionAreas'])) {
                    /** @var array<int, array{value: mixed, reference: ?string, validReference: ?string, sparseRange?: ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed}, quotedMask?: mixed}> $unaryUnionAreas */
                    $unaryUnionAreas = $arg['unionAreas'];
                    $arg = $this->materializeUnionAreas($unaryUnionAreas);
                } else {
                    $arg = $arg['value'];
                }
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
                $missingSheet = false;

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
                                $cellValue = $this->extractCellRange($cellRef, $this->spreadsheet->getSheetByName($matches[2]), false);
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
                                    $missingSheet = $cellSheet === null;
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

                if ($this->getInstanceArrayReturnType() === self::RETURN_ARRAY_AS_ARRAY && !$this->processingAnchorArray && is_array($cellValue)) {
                    while (is_array($cellValue)) {
                        $cellValue = array_shift($cellValue);
                    }
                    if (is_string($cellValue)) {
                        $cellValue = Preg::replace('/"/', '""', $cellValue);
                    }
                    $this->debugLog->writeDebugLog('Scalar Result for cell %s is %s', $cellRef, $this->showTypeDetails($cellValue));
                }
                $this->processingAnchorArray = false;
                $stack->push($missingSheet ? 'Error Reference' : 'Cell Value', $cellValue, $cellRef);
                if (isset($storeKey)) {
                    $branchStore[$storeKey] = $cellValue;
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
                    $validArgReferences = [];
                    $argQuotedMasks = [];
                    $argSparseRanges = [];
                    $argSparseUnions = [];
                    $argUnionIsValue = [];
                    $argKeyForIndex = [];
                    $directErrorResult = null;
                    for ($i = 0; $i < $argCount; ++$i) {
                        $arg = $stack->pop();
                        $a = $argCount - $i - 1;
                        $argReferences[$a] = is_array($arg) && is_string($arg['reference'] ?? null) ? $arg['reference'] : null;
                        $validArgReferences[$a] = self::extractValidReference($arg, $pCellWorksheet);
                        $argQuotedMasks[$a] = self::extractQuotedMask($arg);
                        $argSparseRanges[$a] = null;
                        if (
                            ($passByReference)
                            && (isset($phpSpreadsheetFunctions[$functionName]['passByReference'][$a])) //* @phpstan-ignore offsetAccess.nonOffsetAccessible (possibly need to pass 2 arguments to isset)
                            && ($phpSpreadsheetFunctions[$functionName]['passByReference'][$a])
                        ) {
                            /** @var mixed[] $arg */
                            $isErrorRefArg = ($arg['type'] ?? '') === 'Error Reference'
                                || (
                                    ($arg['type'] ?? '') === 'Invalid Reference'
                                    && !self::maskForSingleElement($argQuotedMasks[$a])
                                    && self::extractRawErrorValue($arg['value'] ?? null) !== null
                                );
                            $argReference = ($functionName === 'OFFSET')
                                ? $validArgReferences[$a]
                                : ((in_array($functionName, ['FORMULATEXT', 'ISFORMULA'], true) && $isErrorRefArg)
                                    ? null
                                    : $arg['reference']);
                            if ($argReference === null) {
                                $nextArg = $cellID;
                                if ($functionName === 'OFFSET') {
                                    $nextArg = (($arg['type'] ?? '') === 'Quoted String' || self::maskForSingleElement($argQuotedMasks[$a]))
                                        ? null
                                        : self::extractRawErrorValue($arg['value'] ?? null);
                                } elseif (in_array($functionName, ['ROW', 'COLUMN'], true)) {
                                    if (($arg['type'] ?? '') === 'Union Reference') {
                                        $nextArg = ExcelError::VALUE();
                                    } elseif (($arg['type'] ?? '') !== 'Quoted String' && !self::maskForSingleElement($argQuotedMasks[$a])) {
                                        $rawError = self::extractRawErrorValue($arg['value'] ?? null);
                                        if ($rawError !== null) {
                                            $nextArg = $rawError;
                                        }
                                    }
                                } elseif ($functionName === 'FORMULATEXT') {
                                    if (($arg['type'] ?? '') === 'Union Reference') {
                                        $directErrorResult = ExcelError::NA();
                                        $nextArg = ExcelError::NA();
                                    } elseif (($arg['type'] ?? '') !== 'Quoted String' && !self::maskForSingleElement($argQuotedMasks[$a])) {
                                        $rawError = self::extractRawErrorValue($arg['value'] ?? null);
                                        if ($rawError !== null) {
                                            $directErrorResult = $rawError;
                                            $nextArg = $rawError;
                                        }
                                    }
                                } elseif ($functionName === 'ISFORMULA') {
                                    if (($arg['type'] ?? '') === 'Union Reference') {
                                        $directErrorResult = ExcelError::VALUE();
                                        $nextArg = ExcelError::VALUE();
                                    } elseif (in_array($arg['type'] ?? '', ['Value', 'Error Reference', 'Invalid Reference', 'Error'], true) && !self::maskForSingleElement($argQuotedMasks[$a])) {
                                        $rawError = self::extractRawErrorValue($arg['value'] ?? null);
                                        if ($rawError !== null && (($arg['type'] ?? '') !== 'Error' || $rawError !== ExcelError::NAME())) {
                                            $directErrorResult = $rawError;
                                            $nextArg = $rawError;
                                        }
                                    }
                                } elseif ($functionName === 'ISREF' && in_array($arg['type'] ?? '', ['Value', 'Quoted String'], true)) {
                                    if (array_key_exists('value', $arg)) {
                                        $argValue = $arg['value'];
                                        if (is_scalar($argValue)) {
                                            $nextArg = $argValue;
                                        } else {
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
                                    $argArrayVals[] = $this->showValue($nextArg);
                                }
                            } else {
                                $args[] = $argReference;
                                if ($functionName !== 'MKMATRIX') {
                                    $argArrayVals[] = $this->showValue($argReference);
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
                                if (
                                    $functionName === 'INDEX'
                                    && $a === 0
                                    && ($arg['type'] ?? '') === 'Union Reference'
                                    && is_array($arg['unionAreas'] ?? null)
                                    && $arg['unionAreas'] !== []
                                ) {
                                    /** @var array<int, array{value: mixed, reference: ?string, validReference: ?string, sparseRange?: ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int}}> $unionAreas */
                                    $unionAreas = $arg['unionAreas'];
                                    $areaIndex = 0;
                                    $areaError = $this->validateUnionAreas($unionAreas, $pCellWorksheet);
                                    if ($areaError === null && $argCount >= 4) {
                                        $rawAreaNum = Functions::flattenSingleValue(array_key_exists($argCount - 4, $args) ? $args[$argCount - 4] : 1);
                                        [$areaIndex, $areaError] = self::resolveIndexAreaNumber(
                                            $rawAreaNum,
                                            self::maskElementAt($argQuotedMasks[3] ?? false, 0, 0),
                                            count($unionAreas),
                                            $emptyArguments[$argCount - 4] ?? false
                                        );
                                    }
                                    if ($areaError === null && array_key_exists($areaIndex, $unionAreas)) {
                                        $selectedArea = $unionAreas[$areaIndex];
                                        $argValue = $selectedArea['value'];
                                        $argReferences[0] = $selectedArea['reference'];
                                        $validArgReferences[0] = $selectedArea['validReference'];
                                        $argSparseRanges[0] = $selectedArea['sparseRange'] ?? null;
                                    } else {
                                        $directErrorResult = $areaError ?? ExcelError::REF();
                                        $argValue = $directErrorResult;
                                        $argReferences[0] = null;
                                        $validArgReferences[0] = null;
                                    }
                                } else {
                                    $argSparse = is_array($arg['sparseRange'] ?? null) ? $arg['sparseRange'] : null;
                                    if ($argSparse !== null) {
                                        /** @var array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed} $argSparse */
                                        if (self::canFunctionAcceptSparseArg($functionName, $a, $argCount)) {
                                            $argSparseRanges[$a] = $argSparse;
                                            $argValue = self::unwrapResult($arg['value']);
                                        } else {
                                            $argValue = $this->restoreCellReferenceShape($functionName, $arg, $this->materializeSparseRange($argSparse, $arg['value']));
                                            $argQuotedMasks[$a] = self::materializeSparseQuotedMask($argSparse, $argQuotedMasks[$a]);
                                        }
                                    } elseif (is_array($arg['unionAreas'] ?? null)) {
                                        /** @var array<int, array{value: mixed, reference: ?string, validReference: ?string, sparseRange?: ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed}, quotedMask?: mixed}> $unionAreasArg */
                                        $unionAreasArg = $arg['unionAreas'];
                                        $unionIsSparse = self::unionHasSparseArea($unionAreasArg);
                                        $unionIsValueArg = ($arg['type'] ?? '') !== 'Union Reference';
                                        if (
                                            self::canControlFunctionAcceptSparseUnion($functionName, $a, $argCount)
                                            || ($unionIsValueArg && $functionName === 'INDEX' && $a === 0)
                                        ) {
                                            $argSparseUnions[$a] = $unionAreasArg;
                                            $argUnionIsValue[$a] = $unionIsValueArg;
                                            $argValue = self::unwrapResult($arg['value']);
                                        } elseif ($unionIsSparse) {
                                            if (in_array($functionName, ['ROWS', 'COLUMNS', 'COUNTBLANK'], true) && $a === 0) {
                                                $argSparseUnions[$a] = $unionAreasArg;
                                                $argUnionIsValue[$a] = $unionIsValueArg;
                                                $argValue = self::unwrapResult($arg['value']);
                                            } elseif (in_array($functionName, ['SUM', 'SUMSQ'], true)) {
                                                $argValue = self::unwrapResult($arg['value']);
                                            } elseif (in_array($functionName, ['PRODUCT', 'COUNT', 'COUNTA', 'AVERAGE', 'MIN', 'MAX'], true) || ($functionName === 'SUBTOTAL' && $a >= 1)) {
                                                if (self::unionHasNonNullDefault($unionAreasArg)) {
                                                    $argSparseUnions[$a] = $unionAreasArg;
                                                    $argUnionIsValue[$a] = $unionIsValueArg;
                                                }
                                                $argValue = self::unwrapResult($arg['value']);
                                            } else {
                                                $argValue = $this->restoreCellReferenceShape($functionName, $arg, $this->materializeUnionAreas($unionAreasArg));
                                                $argQuotedMasks[$a] = self::materializeUnionQuotedMask($unionAreasArg, $argQuotedMasks[$a]);
                                            }
                                        } else {
                                            $argValue = $this->restoreCellReferenceShape($functionName, $arg, self::unwrapResult($arg['value']));
                                        }
                                    } else {
                                        $argValue = $this->restoreCellReferenceShape($functionName, $arg, self::unwrapResult($arg['value']));
                                    }
                                    if ($functionName === 'INDEX' && $a === 0 && $argCount >= 4) {
                                        $rawAreaNum = Functions::flattenSingleValue(array_key_exists($argCount - 4, $args) ? $args[$argCount - 4] : 1);
                                        [, $areaError] = self::resolveIndexAreaNumber(
                                            $rawAreaNum,
                                            self::maskElementAt($argQuotedMasks[3] ?? false, 0, 0),
                                            1,
                                            $emptyArguments[$argCount - 4] ?? false
                                        );
                                        if ($areaError !== null) {
                                            $directErrorResult = $areaError;
                                            $argReferences[0] = null;
                                            $validArgReferences[0] = null;
                                            $argSparseRanges[0] = null;
                                        }
                                    }
                                }
                                if ($functionName === 'OFFSET' && $a >= 1) {
                                    $firstVal = Functions::flattenSingleValue($argValue);
                                    if (
                                        is_string($firstVal)
                                        && Information\ErrorValue::isError($firstVal, true)
                                        && self::maskElementAt($argQuotedMasks[$a], 0, 0)
                                    ) {
                                        $argValue = ExcelError::VALUE();
                                    }
                                }
                                $argKeyForIndex[$a] = count($args);
                                $args[] = $argValue;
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
                    ksort($argQuotedMasks);
                    ksort($argSparseRanges);
                    ksort($argSparseUnions);
                    $this->materializeSparseControlArgsIfBroadcasting($functionName, $args, $argKeyForIndex, $argSparseRanges, $argSparseUnions, $argQuotedMasks);
                    $quotedConcatHandled = false;
                    $result = null;
                    $resultSparseRange = null;
                    $resultSparseUnionAreas = null;
                    $resultUnionIsValue = false;
                    if ($directErrorResult !== null) {
                        $result = $directErrorResult;
                        $quotedConcatHandled = true;
                    } elseif (
                        in_array($functionName, ['ROWS', 'COLUMNS', 'COUNTBLANK'], true)
                        && isset($argSparseUnions[0])
                    ) {
                        $result = self::evaluateSparseUnionFunction($functionName, $argSparseUnions[0]);
                        $quotedConcatHandled = true;
                    } elseif (
                        in_array($functionName, ['ROWS', 'COLUMNS', 'COUNTBLANK', 'INDEX', 'MATCH', 'CHOOSE', 'IFERROR', 'IFNA', 'COUNT', 'COUNTA', 'AVERAGE', 'MIN', 'MAX', 'PRODUCT', 'SUBTOTAL'], true)
                        && ($argSparseRanges !== [] || (in_array($functionName, ['CHOOSE', 'IFERROR', 'IFNA', 'INDEX', 'COUNT', 'COUNTA', 'AVERAGE', 'MIN', 'MAX', 'PRODUCT', 'SUBTOTAL'], true) && $argSparseUnions !== []))
                    ) {
                        $sparseEval = $this->evaluateSparseRangeFunction($functionName, array_values($args), $argSparseRanges, $argSparseUnions, $argUnionIsValue, $argQuotedMasks, $resultSparseRange, $resultSparseUnionAreas, $resultUnionIsValue);
                        if ($sparseEval[0]) {
                            $result = $sparseEval[1];
                            $quotedConcatHandled = true;
                        }
                    } elseif (in_array($functionName, ['CONCAT', 'CONCATENATE', 'TEXTJOIN', 'REPT', 'LEFT', 'RIGHT', 'MID', 'REPLACE', 'SUBSTITUTE', 'TEXTBEFORE', 'TEXTAFTER'], true)) {
                        $orderedArgs = array_values($args);
                        if (self::argsContainQuotedError($orderedArgs, $argQuotedMasks)) {
                            $quotedResult = $this->evaluateQuotedTextConcatFunction($functionName, $orderedArgs, $argQuotedMasks, $cell);
                            if ($quotedResult !== null) {
                                $result = $quotedResult;
                                $quotedConcatHandled = true;
                            }
                        }
                    }
                    if (!$quotedConcatHandled) {
                        $prevAllowSparse = LookupRef\Indirect::isSparseRangeResultAllowed();
                        if ($functionName === 'INDIRECT' || $functionName === 'OFFSET') {
                            LookupRef\Indirect::setAllowSparseRangeResult(true);
                        }

                        try {
                            $result = call_user_func_array($functionCall, $args);
                        } catch (TypeError $e) {
                            if (!$this->suppressFormulaErrors) {
                                throw $e;
                            }
                            $result = false;
                        } finally {
                            LookupRef\Indirect::setAllowSparseRangeResult($prevAllowSparse);
                        }
                    }
                    if ($functionName === 'INDIRECT') {
                        $resultSparseRange = LookupRef\Indirect::consumeLastSparseRange();
                    } elseif ($functionName === 'OFFSET') {
                        $resultSparseRange = LookupRef\Offset::consumeLastSparseRange();
                    } elseif ($resultSparseRange === null && $resultSparseUnionAreas === null && is_array($result)) {
                        $orderedControlArgs = array_values($args);
                        $resultSparseRange = self::resolveControlFunctionSparseRange($functionName, $orderedControlArgs, $argSparseRanges, $result);
                        if ($resultSparseRange === null && $argSparseUnions !== []) {
                            $resultSparseUnionAreas = self::resolveControlFunctionSparseUnion($functionName, $orderedControlArgs, $argSparseUnions, $argUnionIsValue, $result, $resultUnionIsValue);
                        }
                    }
                    if ($functionName !== 'MKMATRIX') {
                        $this->debugLog->writeDebugLog('Evaluation Result for %s() function call is %s', self::localeFunc($functionName), $this->showTypeDetails($result));
                    }
                    if ($pCellWorksheet !== null && $originalCoordinate !== null && in_array($functionName, ['INDEX', 'OFFSET', 'INDIRECT'], true)) {
                        $cell = $pCellWorksheet->getCell($originalCoordinate);
                    }
                    $returnedReference = self::referenceReturnedByFunction($functionName, $args, $argReferences, $result, $cell);
                    $returnedValidReference = in_array($functionName, ['OFFSET', 'INDIRECT'], true)
                        ? $returnedReference
                        : self::referenceReturnedByFunction($functionName, $args, $validArgReferences, $result, $cell);
                    $arg0ValueUnionForMask = (isset($argSparseUnions[0]) && ($argUnionIsValue[0] ?? false)) ? $argSparseUnions[0] : null;
                    $resultQuotedMask = ($directErrorResult !== null)
                        ? false
                        : $this->resolveResultQuotedMask($functionName, $args, $argQuotedMasks, $result, $cell, $argSparseRanges[0] ?? null, $arg0ValueUnionForMask, $resultSparseRange, $resultSparseUnionAreas);
                    $isScalarQuoted = is_string($result) && $resultQuotedMask === true;
                    $isArrayFullyQuoted = !is_string($result) && self::isFullyQuotedMask($resultQuotedMask);
                    $resultStackType = ($resultSparseUnionAreas !== null && !$resultUnionIsValue)
                        ? 'Union Reference'
                        : (($returnedReference !== null && $returnedValidReference === null)
                            ? 'Invalid Reference'
                            : ($isArrayFullyQuoted ? 'Quoted String' : 'Value'));
                    $wrappedResult = $isScalarQuoted
                        ? self::FORMULA_STRING_QUOTE . $result . self::FORMULA_STRING_QUOTE
                        : self::wrapResult($result);
                    $resultStackItem = $stack->getStackItem($resultStackType, $wrappedResult, $resultSparseUnionAreas !== null ? null : $returnedReference);
                    if ($resultQuotedMask !== false) {
                        $resultStackItem['quotedMask'] = $resultQuotedMask;
                    }
                    if ($resultSparseRange !== null) {
                        $resultStackItem['sparseRange'] = $resultSparseRange;
                    }
                    if ($resultSparseUnionAreas !== null) {
                        $resultStackItem['unionAreas'] = $resultSparseUnionAreas;
                    }
                    $stack->pushStackItem($resultStackItem);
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
        /** @var array<string, mixed> $output */
        $output = $stack->pop();
        if (is_array($output['sparseRange'] ?? null)) {
            /** @var array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed} $outSparse */
            $outSparse = $output['sparseRange'];
            if ($this->preserveSparseResult) {
                $this->lastFormulaSparseRange = $outSparse;
                /** @var array<int, mixed>|false|string $sparseOutput */
                $sparseOutput = $output['value'];

                return $sparseOutput;
            }
            if ($this->getInstanceArrayReturnType() === self::RETURN_ARRAY_AS_VALUE) {
                $minColStr = Coordinate::stringFromColumnIndex($outSparse['minCol']);
                /** @var array<int, array<string, mixed>> $sparseVal */
                $sparseVal = is_array($output['value']) ? $output['value'] : [];
                /** @var array<int, mixed>|false|string $scalarOut */
                $scalarOut = $sparseVal[$outSparse['minRow']][$minColStr] ?? ($outSparse['defaultVal'] ?? null);

                return $scalarOut;
            }
            if ($this->getInstanceArrayReturnType() === self::RETURN_ARRAY_AS_ERROR) {
                return ExcelError::VALUE();
            }
            /** @var array<int, mixed> $denseOut */
            $denseOut = $this->materializeSparseRange($outSparse, $output['value']);

            return $denseOut;
        }
        if (is_array($output['unionAreas'] ?? null)) {
            /** @var array<int, array{value: mixed, reference: ?string, validReference: ?string, sparseRange?: ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed}, quotedMask?: mixed}> $outUnionAreas */
            $outUnionAreas = $output['unionAreas'];
            if ($this->preserveSparseResult) {
                $this->lastFormulaSparseUnionAreas = $outUnionAreas;
                $this->lastFormulaUnionIsValue = ($output['type'] ?? '') !== 'Union Reference';
                /** @var array<int, mixed>|false|string $sparseUnionOutput */
                $sparseUnionOutput = $output['value'];

                return $sparseUnionOutput;
            }
            if (self::unionHasSparseArea($outUnionAreas)) {
                if ($this->getInstanceArrayReturnType() === self::RETURN_ARRAY_AS_ERROR) {
                    return ExcelError::VALUE();
                }
                if ($this->getInstanceArrayReturnType() === self::RETURN_ARRAY_AS_VALUE) {
                    $firstArea = $outUnionAreas[0] ?? null;
                    if ($firstArea !== null && is_array($firstArea['sparseRange'] ?? null)) {
                        $s = $firstArea['sparseRange'];
                        $minColStr = Coordinate::stringFromColumnIndex($s['minCol']);
                        /** @var array<int, array<string, mixed>> $sparseVal */
                        $sparseVal = is_array($firstArea['value']) ? $firstArea['value'] : [];
                        /** @var array<int, mixed>|false|string $scalarOut */
                        $scalarOut = $sparseVal[$s['minRow']][$minColStr] ?? ($s['defaultVal'] ?? null);

                        return $scalarOut;
                    }
                    /** @var array<int, mixed>|false|string $firstScalar */
                    $firstScalar = Functions::flattenSingleValue($output['value']);

                    return $firstScalar;
                }
                /** @var array<int, mixed> $denseUnionOut */
                $denseUnionOut = $this->materializeUnionAreas($outUnionAreas);

                return $denseUnionOut;
            }
        }
        /** @var array<int, mixed>|false|string $finalOutput */
        $finalOutput = $output['value'];

        return $finalOutput;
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

    /** @return mixed[] */
    private function executeArrayComparison(mixed $operand1, mixed $operand2, string $operation, Stack &$stack, bool $recursingArrays): array
    {
        $result = [];
        if (!is_array($operand2) && is_array($operand1)) {
            // Operand 1 is an array, Operand 2 is a scalar
            foreach ($operand1 as $x => $operandData) {
                $this->debugLog->writeDebugLog('Evaluating Comparison %s %s %s', $this->showValue($operandData), $operation, $this->showValue($operand2));
                $this->executeBinaryComparisonOperation($operandData, $operand2, $operation, $stack);
                /** @var array<string, mixed> $r */
                $r = $stack->pop();
                $result[$x] = $r['value'];
            }
        } elseif (is_array($operand2) && !is_array($operand1)) {
            // Operand 1 is a scalar, Operand 2 is an array
            foreach ($operand2 as $x => $operandData) {
                $this->debugLog->writeDebugLog('Evaluating Comparison %s %s %s', $this->showValue($operand1), $operation, $this->showValue($operandData));
                $this->executeBinaryComparisonOperation($operand1, $operandData, $operation, $stack);
                /** @var array<string, mixed> $r */
                $r = $stack->pop();
                $result[$x] = $r['value'];
            }
        } elseif (is_array($operand2) /*&& is_array($operand1)*/) {
            // Operand 1 and Operand 2 are both arrays
            if (!$recursingArrays) {
                self::checkMatrixOperands($operand1, $operand2, 2);
            }
            foreach ($operand1 as $x => $operandData) {
                $this->debugLog->writeDebugLog('Evaluating Comparison %s %s %s', $this->showValue($operandData), $operation, $this->showValue($operand2[$x]));
                $this->executeBinaryComparisonOperation($operandData, $operand2[$x], $operation, $stack, true);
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

    /** @return array<mixed>|bool|string */
    private function executeBinaryComparisonOperation(mixed $operand1, mixed $operand2, string $operation, Stack &$stack, bool $recursingArrays = false): array|bool|string
    {
        //    If we're dealing with matrix operations, we want a matrix result
        if ((is_array($operand1)) || (is_array($operand2))) {
            return $this->executeArrayComparison($operand1, $operand2, $operation, $stack, $recursingArrays);
        }

        $result = BinaryComparison::compare($operand1, $operand2, $operation);

        //    Log the result details
        $this->debugLog->writeDebugLog('Evaluation Result is %s', $this->showTypeDetails($result));
        //    And push the result onto the stack
        $stack->push('Value', $result);

        return $result;
    }

    private function executeNumericBinaryOperation(mixed $operand1, mixed $operand2, string $operation, Stack &$stack): mixed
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
                            $operand1[$row][$column] = $operand1Val + $operand2Val;

                            break;
                        case '-':
                            $operand1[$row][$column] = $operand1Val - $operand2Val;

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

                    break;
                //    Subtraction
                case '-':
                    $result = $operand1 - $operand2;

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
     * INDEX, CHOOSE, IF, OFFSET and INDIRECT can return a reference rather than a value,
     * which functions like OFFSET need in order to anchor on the right cell.
     *
     * @param mixed[] $args Evaluated arguments, in order
     * @param array<int, ?string> $argReferences Reference (if any) of each argument, keyed by position
     */
    private static function referenceReturnedByFunction(string $functionName, array $args, array $argReferences, mixed $result = null, ?Cell $cell = null): ?string
    {
        $args = array_values($args);
        if ($functionName === 'CHOOSE') {
            $index = self::unwrapSingleElement($args[0] ?? null);
            if (is_numeric($index)) {
                $floatIndex = floor((float) $index);
                if (is_finite($floatIndex) && $floatIndex >= 1.0 && $floatIndex < (float) count($args)) {
                    return $argReferences[(int) $floatIndex] ?? null;
                }
            }
        } elseif ($functionName === 'IF') {
            $branch = self::selectIfBranch(self::unwrapSingleElement($args[0] ?? null));
            if ($branch !== null) {
                return $argReferences[$branch] ?? null;
            }
        } elseif ($functionName === 'INDEX') {
            return self::indexReference($args, $argReferences[0] ?? null, $cell);
        } elseif ($functionName === 'OFFSET' && is_array($result)) {
            $cellAddress = is_string($args[0] ?? null) ? $args[0] : null;

            return LookupRef\Offset::resolveReference(
                $cellAddress,
                $args[1] ?? 0,
                $args[2] ?? 0,
                $args[3] ?? null,
                $args[4] ?? null,
                $cell
            );
        } elseif ($functionName === 'INDIRECT' && is_array($result)) {
            return LookupRef\Indirect::consumeLastResolvedReference()
                ?? LookupRef\Indirect::resolveReference(
                    $args[0] ?? null,
                    $args[1] ?? null,
                    $cell
                );
        }

        return null;
    }

    /**
     * Validate all areas in an INDEX union reference: every area must be a valid
     * in-bounds reference and all areas must belong to the same worksheet.
     *
     * @param array<int, array{value: mixed, reference: ?string, validReference: ?string, sparseRange?: ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int}}> $unionAreas
     */
    private function validateUnionAreas(array $unionAreas, ?Worksheet $defaultWorksheet): ?string
    {
        $unionSheet = null;
        foreach ($unionAreas as $area) {
            $areaSheet = $this->resolveUnionAreaWorksheet($area['validReference'], $defaultWorksheet);
            if ($areaSheet === null) {
                return self::extractRawErrorValue($area['value']) ?? ExcelError::REF();
            }
            if ($unionSheet === null) {
                $unionSheet = $areaSheet;
            } elseif ($unionSheet !== $areaSheet) {
                return ExcelError::VALUE();
            }
        }

        return null;
    }

    private function resolveUnionAreaWorksheet(?string $validReference, ?Worksheet $defaultWorksheet): ?Worksheet
    {
        if ($validReference === null || $validReference === '') {
            return null;
        }
        $sheetName = '';
        $coordPart = $validReference;
        if (str_contains($validReference, '!')) {
            [$extractedSheet, $extractedCoord] = Worksheet::extractSheetTitle($validReference, true, true);
            if (!is_string($extractedSheet) || $extractedSheet === '' || !is_string($extractedCoord)) {
                return null;
            }
            $sheetName = $extractedSheet;
            $coordPart = $extractedCoord;
            $targetSheet = $this->spreadsheet?->getSheetByName($sheetName);
            if ($targetSheet === null) {
                return null;
            }
        } else {
            $targetSheet = $defaultWorksheet;
        }

        $cleanCoord = str_replace('$', '', $coordPart);
        if (self::isRangeWithinWorksheetBounds($cleanCoord)) {
            return $targetSheet;
        }

        if ($defaultWorksheet !== null) {
            $definedName = DefinedName::resolveName($coordPart, $defaultWorksheet, $sheetName);
            if ($definedName !== null && !$definedName->isFormula()) {
                $rawValue = LookupRef\Helpers::normalizeRangeOrder(ltrim($definedName->getValue(), '='));
                $defSheet = $definedName->getWorksheet() ?? $targetSheet;
                if (str_contains($rawValue, '!')) {
                    [$defSheetName, $defCoord] = Worksheet::extractSheetTitle($rawValue, true, true);
                    $defSheet = is_string($defSheetName) ? $this->spreadsheet?->getSheetByName($defSheetName) : null;
                    $rawValue = is_string($defCoord) ? $defCoord : '';
                }
                if ($defSheet !== null && self::isRangeWithinWorksheetBounds(str_replace('$', '', $rawValue))) {
                    return $defSheet;
                }
            }
        }

        return null;
    }

    private static function isRangeWithinWorksheetBounds(string $range): bool
    {
        if (preg_match('/^([1-9]\d*):([1-9]\d*)$/D', $range, $m) === 1) {
            return (int) $m[1] >= 1 && (int) $m[1] <= AddressRange::MAX_ROW
                && (int) $m[2] >= 1 && (int) $m[2] <= AddressRange::MAX_ROW;
        }
        if (preg_match('/^([A-Z]{1,3}):([A-Z]{1,3})$/iD', $range, $m) === 1) {
            try {
                $c1 = Coordinate::columnIndexFromString(strtoupper($m[1]));
                $c2 = Coordinate::columnIndexFromString(strtoupper($m[2]));
            } catch (SpreadsheetException) {
                return false;
            }

            return $c1 >= 1 && $c1 <= AddressRange::MAX_COLUMN_INT
                && $c2 >= 1 && $c2 <= AddressRange::MAX_COLUMN_INT;
        }
        $parts = explode(':', $range);
        if (count($parts) > 2) {
            return false;
        }
        foreach ($parts as $part) {
            if (!LookupRef\Indirect::isWithinWorksheetBounds($part)) {
                return false;
            }
        }

        return true;
    }

    /**
     * @param array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed} $sparseMeta
     *
     * @return mixed[]
     */
    private function materializeSparseRange(array $sparseMeta, mixed $sparseValue = null): array
    {
        if (!array_key_exists('defaultVal', $sparseMeta) || $sparseMeta['defaultVal'] === null) {
            return $this->extractCellRange($sparseMeta['address'], $sparseMeta['worksheet'], false, createCell: false);
        }
        $defaultVal = $sparseMeta['defaultVal'];
        /** @var array<int, array<string, mixed>> $sparseArr */
        $sparseArr = is_array($sparseValue) ? $sparseValue : [];
        $colNames = [];
        for ($c = $sparseMeta['minCol']; $c <= $sparseMeta['maxCol']; ++$c) {
            $colNames[] = Coordinate::stringFromColumnIndex($c);
        }
        $dense = [];
        for ($r = $sparseMeta['minRow']; $r <= $sparseMeta['maxRow']; ++$r) {
            $rowOut = [];
            $popRow = $sparseArr[$r] ?? null;
            foreach ($colNames as $colStr) {
                $rowOut[$colStr] = (is_array($popRow) && array_key_exists($colStr, $popRow)) ? $popRow[$colStr] : $defaultVal;
            }
            $dense[$r] = $rowOut;
        }

        return $dense;
    }

    /**
     * Expand a sparse quotedMask (keyed by populated [row][colStr]) to match materializeSparseRange().
     *
     * @param array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed} $sparseMeta
     */
    private static function materializeSparseQuotedMask(array $sparseMeta, mixed $sparseMask): mixed
    {
        if (!is_array($sparseMask)) {
            return $sparseMask;
        }
        $colNames = [];
        for ($c = $sparseMeta['minCol']; $c <= $sparseMeta['maxCol']; ++$c) {
            $colNames[] = Coordinate::stringFromColumnIndex($c);
        }
        $dense = [];
        for ($r = $sparseMeta['minRow']; $r <= $sparseMeta['maxRow']; ++$r) {
            $rowOut = [];
            $popRow = is_array($sparseMask[$r] ?? null) ? $sparseMask[$r] : null;
            foreach ($colNames as $colStr) {
                $rowOut[$colStr] = $popRow !== null && ($popRow[$colStr] ?? false) === true;
            }
            $dense[$r] = $rowOut;
        }

        return $dense;
    }

    /**
     * Expand per-area quotedMasks on a union to match materializeUnionAreas().
     *
     * @param array<int, array{value: mixed, reference: ?string, validReference: ?string, sparseRange?: ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed}, quotedMask?: mixed}> $unionAreas
     */
    private static function materializeUnionQuotedMask(array $unionAreas, mixed $fallbackMask): mixed
    {
        $hasAreaMask = false;
        foreach ($unionAreas as $area) {
            if (array_key_exists('quotedMask', $area) && self::maskHasQuoted($area['quotedMask'])) {
                $hasAreaMask = true;

                break;
            }
        }
        if (!$hasAreaMask) {
            return is_bool($fallbackMask) ? $fallbackMask : false;
        }
        $merged = [];
        foreach ($unionAreas as $area) {
            $areaMask = $area['quotedMask'] ?? false;
            if (is_array($area['sparseRange'] ?? null)) {
                $s = $area['sparseRange'];
                if (is_array($areaMask)) {
                    $areaDenseMask = self::materializeSparseQuotedMask($s, $areaMask);
                } else {
                    $fill = $areaMask === true;
                    $numRows = $s['maxRow'] - $s['minRow'] + 1;
                    $numCols = $s['maxCol'] - $s['minCol'] + 1;
                    $areaDenseMask = array_fill(0, $numRows, array_fill(0, $numCols, $fill));
                }
            } else {
                $areaVal = is_array($area['value']) ? $area['value'] : [[$area['value']]];
                if (is_array($areaMask)) {
                    $areaDenseMask = $areaMask;
                } else {
                    $fill = $areaMask === true;
                    [$rows, $cols] = self::getMatrixDimensions($areaVal);
                    $areaDenseMask = array_fill(0, max(1, $rows), array_fill(0, max(1, $cols), $fill));
                }
            }
            $merged = array_merge($merged, is_array($areaDenseMask) ? $areaDenseMask : [[$areaDenseMask]]);
        }

        return $merged;
    }

    private static function canFunctionAcceptSparseArg(string $functionName, int $argIndex, int $argCount): bool
    {
        if (in_array($functionName, ['SUM', 'SUMSQ', 'PRODUCT', 'COUNT', 'COUNTA', 'AVERAGE', 'MIN', 'MAX'], true)) {
            return true;
        }
        if ($functionName === 'SUBTOTAL' && $argIndex >= 1) {
            return true;
        }
        if (in_array($functionName, ['ROWS', 'COLUMNS', 'COUNTBLANK', 'INDEX'], true) && $argIndex === 0) {
            return true;
        }
        if ($functionName === 'MATCH' && $argIndex === 1) {
            return true;
        }
        if ($functionName === 'IF' && ($argIndex === 1 || $argIndex === 2)) {
            return true;
        }
        if ($functionName === 'IFS' && ($argIndex % 2) === 1) {
            return true;
        }
        if ($functionName === 'CHOOSE' && $argIndex >= 1) {
            return true;
        }
        if ($functionName === 'SWITCH' && $argIndex >= 2 && (($argIndex % 2) === 0 || $argIndex === $argCount - 1)) {
            return true;
        }

        return ($functionName === 'IFERROR' || $functionName === 'IFNA') && ($argIndex === 0 || $argIndex === 1);
    }

    private static function canControlFunctionAcceptSparseUnion(string $functionName, int $argIndex, int $argCount): bool
    {
        if ($functionName === 'IF' && ($argIndex === 1 || $argIndex === 2)) {
            return true;
        }
        if ($functionName === 'IFS' && ($argIndex % 2) === 1) {
            return true;
        }
        if ($functionName === 'CHOOSE' && $argIndex >= 1) {
            return true;
        }
        if ($functionName === 'SWITCH' && $argIndex >= 2 && (($argIndex % 2) === 0 || $argIndex === $argCount - 1)) {
            return true;
        }

        return ($functionName === 'IFERROR' || $functionName === 'IFNA') && ($argIndex === 0 || $argIndex === 1);
    }

    /**
     * Materialize deferred sparse branch arguments when a control function is going to broadcast over array selectors/conditions.
     *
     * @param mixed[] $args
     * @param array<int, int> $argKeyForIndex
     * @param array<int, ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed}> $argSparseRanges
     * @param array<int, array<int, array{value: mixed, reference: ?string, validReference: ?string, sparseRange?: ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed}, quotedMask?: mixed}>> $argSparseUnions
     * @param array<int, mixed> $argQuotedMasks
     */
    private function materializeSparseControlArgsIfBroadcasting(
        string $functionName,
        array &$args,
        array $argKeyForIndex,
        array &$argSparseRanges,
        array &$argSparseUnions,
        array &$argQuotedMasks
    ): void {
        if (!in_array($functionName, ['IF', 'IFS', 'IFERROR', 'IFNA', 'SWITCH', 'CHOOSE'], true)) {
            return;
        }
        $hasSparse = false;
        foreach ($argSparseRanges as $meta) {
            if ($meta !== null) {
                $hasSparse = true;

                break;
            }
        }
        if (!$hasSparse && $argSparseUnions === []) {
            return;
        }
        $orderedArgs = array_values($args);
        $broadcasting = false;
        if ($functionName === 'IFS') {
            $argc = count($orderedArgs);
            for ($idx = 0; $idx < $argc; $idx += 2) {
                if (is_array($orderedArgs[$idx]) && self::countUpToTwoElements($orderedArgs[$idx]) > 1) {
                    $broadcasting = true;

                    break;
                }
            }
        } elseif (($functionName === 'IFERROR' || $functionName === 'IFNA') && (($argSparseRanges[0] ?? null) !== null || isset($argSparseUnions[0]))) {
            // Arg 0 is a sparse range or sparse union; only materialize if fallback arg 1 is a multi-element array requiring 2D broadcast.
            if (
                (($argSparseRanges[1] ?? null) !== null && $argSparseRanges[1]['area'] > 1)
                || isset($argSparseUnions[1])
                || (is_array($orderedArgs[1] ?? null) && self::countUpToTwoElements($orderedArgs[1]) > 1)
            ) {
                $broadcasting = true;
            }
        } elseif ($functionName !== 'SWITCH' && is_array($orderedArgs[0] ?? null) && self::countUpToTwoElements($orderedArgs[0]) > 1) {
            $broadcasting = true;
        }
        if ($broadcasting) {
            /** @var ?array<int, true> $neededBranches */
            $neededBranches = null;
            if ($functionName === 'CHOOSE' && ($argSparseRanges[0] ?? null) === null && !isset($argSparseUnions[0])) {
                $neededBranches = [0 => true];
                $argc = count($orderedArgs);
                foreach (Functions::flattenArray($orderedArgs[0] ?? []) as $selVal) {
                    if (is_numeric($selVal)) {
                        $floatIdx = floor((float) $selVal);
                        if (is_finite($floatIdx) && $floatIdx >= 1.0 && $floatIdx < (float) $argc) {
                            $neededBranches[(int) $floatIdx] = true;
                        }
                    }
                }
            } elseif (($functionName === 'IFERROR' || $functionName === 'IFNA') && ($argSparseRanges[0] ?? null) === null && !isset($argSparseUnions[0])) {
                $neededBranches = [0 => true];
                $isNaOnly = $functionName === 'IFNA';
                foreach (Functions::flattenArray($orderedArgs[0] ?? []) as $testVal) {
                    $isErr = $isNaOnly
                        ? Information\ErrorValue::isNa($testVal ?? 0)
                        : Information\ErrorValue::isError($testVal ?? 0, false);
                    if ($isErr) {
                        $neededBranches[1] = true;

                        break;
                    }
                }
            } elseif ($functionName === 'IF' && ($argSparseRanges[0] ?? null) === null && !isset($argSparseUnions[0])) {
                $neededBranches = [0 => true];
                foreach (Functions::flattenArray($orderedArgs[0] ?? []) as $condVal) {
                    $br = self::selectIfBranch($condVal);
                    if ($br !== null) {
                        $neededBranches[$br] = true;
                    }
                }
            }
            foreach ($argSparseRanges as $idx => $meta) {
                if ($meta !== null && array_key_exists($idx, $argKeyForIndex)) {
                    if ($neededBranches !== null && !isset($neededBranches[$idx])) {
                        $args[$argKeyForIndex[$idx]] = null;
                        $argQuotedMasks[$idx] = false;
                    } else {
                        $args[$argKeyForIndex[$idx]] = $this->materializeSparseRange($meta, $args[$argKeyForIndex[$idx]]);
                        if (array_key_exists($idx, $argQuotedMasks)) {
                            $argQuotedMasks[$idx] = self::materializeSparseQuotedMask($meta, $argQuotedMasks[$idx]);
                        }
                    }
                    $argSparseRanges[$idx] = null;
                }
            }
            foreach ($argSparseUnions as $idx => $unionAreas) {
                if (array_key_exists($idx, $argKeyForIndex)) {
                    if ($neededBranches !== null && !isset($neededBranches[$idx])) {
                        $args[$argKeyForIndex[$idx]] = null;
                        $argQuotedMasks[$idx] = false;
                    } elseif (self::unionHasSparseArea($unionAreas)) {
                        $args[$argKeyForIndex[$idx]] = $this->materializeUnionAreas($unionAreas);
                        if (array_key_exists($idx, $argQuotedMasks)) {
                            $argQuotedMasks[$idx] = self::materializeUnionQuotedMask($unionAreas, $argQuotedMasks[$idx]);
                        }
                    }
                    unset($argSparseUnions[$idx]);
                }
            }

            return;
        }
        if ($functionName === 'SWITCH') {
            return;
        }
        if (($functionName === 'IFERROR' || $functionName === 'IFNA') && (($argSparseRanges[0] ?? null) !== null || isset($argSparseUnions[0]))) {
            // Handled directly in evaluateSparseRangeFunction without materializing arg 0.
            return;
        }

        $selectedBranch = self::selectControlBranchIndex($functionName, $orderedArgs);

        if ($selectedBranch !== null && (($argSparseRanges[$selectedBranch] ?? null) !== null || isset($argSparseUnions[$selectedBranch]))) {
            if ($functionName === 'IFS') {
                $argc = count($orderedArgs);
                for ($idx = 0; $idx < $argc; $idx += 2) {
                    if (is_array($orderedArgs[$idx]) && array_key_exists($idx, $argKeyForIndex)) {
                        $args[$argKeyForIndex[$idx]] = Functions::flattenSingleValue($orderedArgs[$idx]);
                    }
                }
            } elseif (is_array($orderedArgs[0] ?? null) && array_key_exists(0, $argKeyForIndex)) {
                $args[$argKeyForIndex[0]] = Functions::flattenSingleValue($orderedArgs[0]);
            }

            return;
        }

        // The selected branch is not sparse: replace unselected sparse branches with null
        // so 1x1 array conditions/selectors keep their shape without broadcasting/flattening unselected sparse ranges.
        foreach ($argSparseRanges as $idx => $meta) {
            if ($meta !== null && $idx !== $selectedBranch && array_key_exists($idx, $argKeyForIndex)) {
                $args[$argKeyForIndex[$idx]] = null;
                $argSparseRanges[$idx] = null;
            }
        }
        foreach ($argSparseUnions as $idx => $unusedUnion) {
            if ($idx !== $selectedBranch && array_key_exists($idx, $argKeyForIndex)) {
                $args[$argKeyForIndex[$idx]] = null;
                unset($argSparseUnions[$idx]);
            }
        }
    }

    /**
     * Resolve the selected argument index for a non-broadcasting control function call.
     *
     * @param mixed[] $orderedArgs
     */
    private static function selectControlBranchIndex(string $functionName, array $orderedArgs): ?int
    {
        if ($functionName === 'IF') {
            return self::selectIfBranch(self::unwrapSingleElement($orderedArgs[0] ?? null));
        }
        if ($functionName === 'IFERROR' || $functionName === 'IFNA') {
            $singleTest = self::unwrapSingleElement($orderedArgs[0] ?? null);
            $isErr = $functionName === 'IFERROR'
                ? Information\ErrorValue::isError($singleTest ?? 0, false)
                : Information\ErrorValue::isNa($singleTest ?? 0);

            return $isErr ? 1 : 0;
        }
        if ($functionName === 'CHOOSE') {
            $singleIdx = self::unwrapSingleElement($orderedArgs[0] ?? null);
            if (!is_numeric($singleIdx)) {
                return null;
            }
            $floatIdx = floor((float) $singleIdx);
            if (!is_finite($floatIdx) || $floatIdx < 1.0 || $floatIdx >= (float) count($orderedArgs)) {
                return null;
            }

            return (int) $floatIdx;
        }
        if ($functionName === 'IFS') {
            $argc = count($orderedArgs);
            for ($idx = 0; $idx + 1 < $argc; $idx += 2) {
                $condVal = self::unwrapSingleElement($orderedArgs[$idx]);
                if ($condVal === null) {
                    $condVal = '';
                }
                if (is_string($condVal) && Information\ErrorValue::isError($condVal, true)) {
                    return null;
                }
                if ((bool) $condVal) {
                    return $idx + 1;
                }
            }

            return null;
        }
        if ($functionName === 'SWITCH') {
            $target = Functions::flattenSingleValue($orderedArgs[0] ?? null);
            $argc = count($orderedArgs) - 1;
            $pairs = intdiv($argc, 2);
            for ($idx = 0; $idx < $pairs; ++$idx) {
                if ($target == Functions::flattenSingleValue($orderedArgs[$idx * 2 + 1] ?? null)) {
                    return $idx * 2 + 2;
                }
            }
            if ($argc > 0 && $argc % 2 !== 0) {
                return $argc;
            }
        }

        return null;
    }

    /**
     * @param mixed[] $unionAreas
     */
    private static function unionHasSparseArea(array $unionAreas): bool
    {
        foreach ($unionAreas as $area) {
            if (is_array($area) && is_array($area['sparseRange'] ?? null)) {
                return true;
            }
        }

        return false;
    }

    /**
     * @param mixed[] $unionAreas
     */
    private static function unionHasNonNullDefault(array $unionAreas): bool
    {
        foreach ($unionAreas as $area) {
            if (
                is_array($area)
                && is_array($area['sparseRange'] ?? null)
                && array_key_exists('defaultVal', $area['sparseRange'])
                && $area['sparseRange']['defaultVal'] !== null
            ) {
                return true;
            }
        }

        return false;
    }

    /**
     * @param array<int, array{value: mixed, reference: ?string, validReference: ?string, sparseRange?: ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed}, quotedMask?: mixed}> $unionAreas
     *
     * @return mixed[]
     */
    private function materializeUnionAreas(array $unionAreas): array
    {
        $merged = [];
        foreach ($unionAreas as $area) {
            if (is_array($area['sparseRange'] ?? null)) {
                $areaValues = $this->materializeSparseRange($area['sparseRange'], $area['value']);
            } else {
                $areaValues = is_array($area['value']) ? $area['value'] : [[$area['value']]];
            }
            $merged = array_merge($merged, $areaValues);
        }

        return $merged;
    }

    /**
     * @param array<int, array{value: mixed, reference: ?string, validReference: ?string, sparseRange?: ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed}, quotedMask?: mixed}> $unionAreas
     */
    private static function evaluateSparseUnionFunction(string $functionName, array $unionAreas): int
    {
        if ($functionName === 'ROWS') {
            $totalRows = 0;
            foreach ($unionAreas as $area) {
                if (is_array($area['sparseRange'] ?? null)) {
                    $s = $area['sparseRange'];
                    $totalRows += ($s['maxRow'] - $s['minRow'] + 1);
                } elseif (is_array($area['value'])) {
                    $totalRows += count($area['value']);
                } else {
                    ++$totalRows;
                }
            }

            return $totalRows;
        }
        if ($functionName === 'COLUMNS') {
            $maxCols = 0;
            foreach ($unionAreas as $area) {
                if (is_array($area['sparseRange'] ?? null)) {
                    $s = $area['sparseRange'];
                    $maxCols = max($maxCols, $s['maxCol'] - $s['minCol'] + 1);
                } elseif (is_array($area['value'])) {
                    $areaVal = $area['value'];
                    [, $cols] = self::getMatrixDimensions($areaVal);
                    $maxCols = max($maxCols, $cols);
                } else {
                    $maxCols = max($maxCols, 1);
                }
            }

            return $maxCols;
        }
        $blankCount = 0;
        foreach ($unionAreas as $area) {
            if (is_array($area['sparseRange'] ?? null)) {
                $s = $area['sparseRange'];
                $defaultIsBlank = !array_key_exists('defaultVal', $s) || $s['defaultVal'] === null || $s['defaultVal'] === '';
                if ($s['populatedCount'] === 0) {
                    if ($defaultIsBlank) {
                        $blankCount += $s['area'];
                    }

                    continue;
                }
                if ($defaultIsBlank) {
                    $blankCount += ($s['area'] - $s['populatedCount']);
                }
            }
            if (is_array($area['value'])) {
                foreach ($area['value'] as $row) {
                    if (is_array($row)) {
                        foreach ($row as $cellVal) {
                            if ($cellVal === null || $cellVal === '') {
                                ++$blankCount;
                            }
                        }
                    } elseif ($row === null || $row === '') {
                        ++$blankCount;
                    }
                }
            } elseif ($area['value'] === null || $area['value'] === '') {
                ++$blankCount;
            }
        }

        return $blankCount;
    }

    /**
     * Evaluate structural, lookup, and control functions directly against sparse range metadata without materializing empty cells.
     *
     * @param mixed[] $orderedArgs
     * @param array<int, ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed}> $argSparseRanges
     * @param array<int, array<int, array{value: mixed, reference: ?string, validReference: ?string, sparseRange?: ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed}, quotedMask?: mixed}>> $argSparseUnions
     * @param array<int, bool> $argUnionIsValue
     * @param array<int, mixed> $argQuotedMasks
     * @param ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed} $resultSparseRange
     * @param ?array<int, array{value: mixed, reference: ?string, validReference: ?string, sparseRange?: ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed}, quotedMask?: mixed}> $resultSparseUnionAreas
     *
     * @return array{bool, mixed}
     */
    private function evaluateSparseRangeFunction(
        string $functionName,
        array $orderedArgs,
        array $argSparseRanges,
        array $argSparseUnions,
        array $argUnionIsValue,
        array $argQuotedMasks,
        ?array &$resultSparseRange,
        ?array &$resultSparseUnionAreas,
        bool &$resultUnionIsValue
    ): array {
        if ($functionName === 'ROWS' && ($argSparseRanges[0] ?? null) !== null) {
            $meta = $argSparseRanges[0];

            return [true, $meta['maxRow'] - $meta['minRow'] + 1];
        }
        if ($functionName === 'COLUMNS' && ($argSparseRanges[0] ?? null) !== null) {
            $meta = $argSparseRanges[0];

            return [true, $meta['maxCol'] - $meta['minCol'] + 1];
        }
        if ($functionName === 'COUNTBLANK' && ($argSparseRanges[0] ?? null) !== null) {
            $meta = $argSparseRanges[0];
            $defaultIsBlank = !array_key_exists('defaultVal', $meta) || $meta['defaultVal'] === null || $meta['defaultVal'] === '';
            if ($meta['populatedCount'] === 0) {
                return [true, $defaultIsBlank ? $meta['area'] : 0];
            }
            $blankCount = $defaultIsBlank ? ($meta['area'] - $meta['populatedCount']) : 0;
            $sparseVal = $orderedArgs[0] ?? [];
            if (is_array($sparseVal)) {
                foreach ($sparseVal as $row) {
                    if (is_array($row)) {
                        foreach ($row as $cellVal) {
                            if ($cellVal === null || $cellVal === '') {
                                ++$blankCount;
                            }
                        }
                    }
                }
            }

            return [true, $blankCount];
        }
        if ($functionName === 'CHOOSE') {
            $selectedBranch = self::selectControlBranchIndex('CHOOSE', $orderedArgs);
            if ($selectedBranch !== null) {
                if (($argSparseRanges[$selectedBranch] ?? null) !== null) {
                    $resultSparseRange = $argSparseRanges[$selectedBranch];

                    return [true, $orderedArgs[$selectedBranch]];
                }
                if (isset($argSparseUnions[$selectedBranch])) {
                    $resultSparseUnionAreas = $argSparseUnions[$selectedBranch];
                    $resultUnionIsValue = $argUnionIsValue[$selectedBranch] ?? false;

                    return [true, $orderedArgs[$selectedBranch]];
                }
            }

            return [false, null];
        }
        if (($functionName === 'IFERROR' || $functionName === 'IFNA') && ($argSparseRanges[0] ?? null) !== null) {
            $meta = $argSparseRanges[0];
            $fallback = Functions::flattenSingleValue($orderedArgs[1] ?? '');
            if ($fallback === null) {
                $fallback = '';
            }
            $isNaOnly = $functionName === 'IFNA';
            $sparseVal = is_array($orderedArgs[0] ?? null) ? $orderedArgs[0] : [];
            $outSparse = [];
            foreach ($sparseVal as $rKey => $row) {
                if (is_array($row)) {
                    $outRow = [];
                    foreach ($row as $cKey => $cellVal) {
                        $testVal = $cellVal ?? 0;
                        $isErr = $isNaOnly
                            ? Information\ErrorValue::isNa($testVal)
                            : Information\ErrorValue::isError($testVal, false);
                        $outRow[$cKey] = $isErr ? $fallback : $testVal;
                    }
                    $outSparse[$rKey] = $outRow;
                }
            }
            $meta['defaultVal'] = 0;
            $resultSparseRange = $meta;

            return [true, $outSparse];
        }
        if (($functionName === 'IFERROR' || $functionName === 'IFNA') && isset($argSparseUnions[0])) {
            $fallback = Functions::flattenSingleValue($orderedArgs[1] ?? '');
            if ($fallback === null) {
                $fallback = '';
            }
            $fallbackMask = $argQuotedMasks[1] ?? false;
            $fallbackQuoted = $fallbackMask === true || (is_array($fallbackMask) && self::isFullyQuotedMask($fallbackMask));
            $isNaOnly = $functionName === 'IFNA';
            $outUnionAreas = [];
            $outMerged = [];
            foreach ($argSparseUnions[0] as $area) {
                $areaOut = $area;
                $areaVal = $area['value'];
                $areaInMask = $area['quotedMask'] ?? false;
                $areaOutMask = [];
                $areaHasQuoted = false;
                if (is_array($areaVal)) {
                    $newVal = [];
                    foreach ($areaVal as $rKey => $row) {
                        if (is_array($row)) {
                            $outRow = [];
                            $outMaskRow = [];
                            $inMaskRow = is_array($areaInMask) && is_array($areaInMask[$rKey] ?? null) ? $areaInMask[$rKey] : null;
                            foreach ($row as $cKey => $cellVal) {
                                $testVal = $cellVal ?? 0;
                                $isErr = $isNaOnly
                                    ? Information\ErrorValue::isNa($testVal)
                                    : Information\ErrorValue::isError($testVal, false);
                                $outRow[$cKey] = $isErr ? $fallback : $testVal;
                                $cellQuoted = $isErr
                                    ? $fallbackQuoted
                                    : (is_bool($areaInMask) ? $areaInMask : (($inMaskRow[$cKey] ?? false) === true));
                                $outMaskRow[$cKey] = $cellQuoted;
                                if ($cellQuoted) {
                                    $areaHasQuoted = true;
                                }
                            }
                            $newVal[$rKey] = $outRow;
                            $areaOutMask[$rKey] = $outMaskRow;
                        } else {
                            $testVal = $row ?? 0;
                            $isErr = $isNaOnly
                                ? Information\ErrorValue::isNa($testVal)
                                : Information\ErrorValue::isError($testVal, false);
                            $newVal[$rKey] = $isErr ? $fallback : $testVal;
                            $cellQuoted = $isErr
                                ? $fallbackQuoted
                                : (is_bool($areaInMask) ? $areaInMask : (is_array($areaInMask) && ($areaInMask[$rKey] ?? false) === true));
                            $areaOutMask[$rKey] = $cellQuoted;
                            if ($cellQuoted) {
                                $areaHasQuoted = true;
                            }
                        }
                    }
                    $areaOut['value'] = $newVal;
                    $outMerged = array_merge($outMerged, $newVal);
                } else {
                    $testVal = $areaVal ?? 0;
                    $isErr = $isNaOnly
                        ? Information\ErrorValue::isNa($testVal)
                        : Information\ErrorValue::isError($testVal, false);
                    $areaOut['value'] = $isErr ? $fallback : $testVal;
                    $outMerged[] = [$areaOut['value']];
                    $areaHasQuoted = $isErr ? $fallbackQuoted : ($areaInMask === true);
                    $areaOutMask = $areaHasQuoted;
                }
                if (is_array($areaOut['sparseRange'] ?? null)) {
                    $areaOut['sparseRange']['defaultVal'] = 0;
                }
                $areaOut['quotedMask'] = $areaHasQuoted ? $areaOutMask : false;
                $areaOut['reference'] = null;
                $areaOut['validReference'] = null;
                $outUnionAreas[] = $areaOut;
            }
            $resultSparseUnionAreas = $outUnionAreas;
            $resultUnionIsValue = true;

            return [true, $outMerged];
        }
        if (in_array($functionName, ['COUNT', 'COUNTA', 'AVERAGE', 'MIN', 'MAX', 'PRODUCT'], true)) {
            $hasNonNullDefault = false;
            $implicitZeroCount = 0;
            foreach ($argSparseRanges as $idx => $meta) {
                if ($meta !== null && array_key_exists('defaultVal', $meta) && $meta['defaultVal'] !== null) {
                    $hasNonNullDefault = true;
                    $actualPop = 0;
                    $sparseVal = $orderedArgs[$idx] ?? [];
                    if (is_array($sparseVal)) {
                        foreach ($sparseVal as $row) {
                            if (is_array($row)) {
                                $actualPop += count($row);
                            }
                        }
                    }
                    $implicitZeroCount += max(0, $meta['area'] - $actualPop);
                }
            }
            foreach ($argSparseUnions as $unionAreas) {
                foreach ($unionAreas as $area) {
                    $s = is_array($area['sparseRange'] ?? null) ? $area['sparseRange'] : null;
                    if ($s !== null && array_key_exists('defaultVal', $s) && $s['defaultVal'] !== null) {
                        $hasNonNullDefault = true;
                        $actualPop = 0;
                        if (is_array($area['value'])) {
                            foreach ($area['value'] as $row) {
                                if (is_array($row)) {
                                    $actualPop += count($row);
                                }
                            }
                        }
                        $implicitZeroCount += max(0, $s['area'] - $actualPop);
                    }
                }
            }
            if (!$hasNonNullDefault) {
                return [false, null];
            }
            if ($functionName === 'COUNT') {
                return [true, Statistical\Counts::COUNT(...$orderedArgs) + $implicitZeroCount];
            }
            if ($functionName === 'COUNTA') {
                return [true, Statistical\Counts::COUNTA(...$orderedArgs) + $implicitZeroCount];
            }
            if ($functionName === 'AVERAGE') {
                $sum = 0.0;
                $cnt = 0;
                foreach (Functions::flattenArrayIndexed($orderedArgs) as $k => $arg) {
                    if (is_bool($arg) && !Functions::isCellValue($k)) {
                        $arg = (int) $arg;
                    }
                    if (is_string($arg) && !is_numeric($arg) && !Functions::isCellValue($k)) {
                        return [true, ExcelError::VALUE()];
                    }
                    if ((is_int($arg) || is_float($arg)) || (is_numeric($arg) && !Functions::isCellValue($k) && Functions::getCompatibilityMode() !== Functions::COMPATIBILITY_GNUMERIC)) {
                        $sum += (float) $arg;
                        ++$cnt;
                    }
                }
                $cnt += $implicitZeroCount;

                return [true, $cnt > 0 ? ($sum / $cnt) : ExcelError::DIV0()];
            }
            $augmented = $orderedArgs;
            if ($implicitZeroCount > 0) {
                $augmented[] = [0 => [0 => 0]];
            }
            if ($functionName === 'MIN') {
                return [true, Statistical\Minimum::min(...$augmented)];
            }
            if ($functionName === 'MAX') {
                return [true, Statistical\Maximum::max(...$augmented)];
            }

            return [true, MathTrig\Operations::product(...$augmented)];
        }
        if ($functionName === 'SUBTOTAL') {
            $hasNonNullDefault = false;
            $implicitZeroCount = 0;
            foreach ($argSparseRanges as $idx => $meta) {
                if ($idx >= 1 && $meta !== null && array_key_exists('defaultVal', $meta) && $meta['defaultVal'] !== null) {
                    $hasNonNullDefault = true;
                    $actualPop = 0;
                    $sparseVal = $orderedArgs[$idx] ?? [];
                    if (is_array($sparseVal)) {
                        foreach ($sparseVal as $row) {
                            if (is_array($row)) {
                                $actualPop += count($row);
                            }
                        }
                    }
                    $implicitZeroCount += max(0, $meta['area'] - $actualPop);
                }
            }
            foreach ($argSparseUnions as $idx => $unionAreas) {
                if ($idx < 1) {
                    continue;
                }
                foreach ($unionAreas as $area) {
                    $s = is_array($area['sparseRange'] ?? null) ? $area['sparseRange'] : null;
                    if ($s !== null && array_key_exists('defaultVal', $s) && $s['defaultVal'] !== null) {
                        $hasNonNullDefault = true;
                        $actualPop = 0;
                        if (is_array($area['value'])) {
                            foreach ($area['value'] as $row) {
                                if (is_array($row)) {
                                    $actualPop += count($row);
                                }
                            }
                        }
                        $implicitZeroCount += max(0, $s['area'] - $actualPop);
                    }
                }
            }
            if (!$hasNonNullDefault) {
                return [false, null];
            }

            try {
                $subtotalCode = (int) MathTrig\Helpers::validateNumericNullBool($orderedArgs[0] ?? null);
            } catch (Exception $e) {
                return [true, $e->getMessage()];
            }
            $ignoreHidden = $subtotalCode > 100;
            $baseCode = $ignoreHidden ? ($subtotalCode - 100) : $subtotalCode;
            if ($baseCode < 1 || $baseCode > 11) {
                return [true, ExcelError::VALUE()];
            }
            $dataArgs = array_slice($orderedArgs, 1, -1);
            $cellArg = end($orderedArgs);
            if ($baseCode === 9) {
                return [true, MathTrig\Subtotal::evaluate($subtotalCode, ...[...$dataArgs, $cellArg])];
            }
            if ($baseCode === 2 || $baseCode === 3) {
                $baseVal = MathTrig\Subtotal::evaluate($subtotalCode, ...[...$dataArgs, $cellArg]);

                return [true, is_numeric($baseVal) ? ((int) $baseVal + $implicitZeroCount) : $baseVal];
            }
            if ($baseCode === 4 || $baseCode === 5 || $baseCode === 6) {
                $augData = $dataArgs;
                if ($implicitZeroCount > 0) {
                    $augData[] = [0 => [0 => 0]];
                }

                return [true, MathTrig\Subtotal::evaluate($subtotalCode, ...[...$augData, $cellArg])];
            }
            $sumVal = MathTrig\Subtotal::evaluate($ignoreHidden ? 109 : 9, ...[...$dataArgs, $cellArg]);
            if (is_string($sumVal)) {
                return [true, $sumVal];
            }
            $cntVal = MathTrig\Subtotal::evaluate($ignoreHidden ? 102 : 2, ...[...$dataArgs, $cellArg]);
            if (is_string($cntVal)) {
                return [true, $cntVal];
            }
            $totalCnt = (int) $cntVal + $implicitZeroCount;
            if ($baseCode === 1) {
                return [true, $totalCnt > 0 ? ((float) $sumVal / $totalCnt) : ExcelError::DIV0()];
            }
            // Variance / Standard deviation (codes 7, 8, 10, 11): exact two-pass with implicit zeros
            $isSample = ($baseCode === 7 || $baseCode === 10);
            $denom = $isSample ? ($totalCnt - 1) : $totalCnt;
            if ($denom <= 0) {
                return [true, ExcelError::DIV0()];
            }
            $mean = (float) $sumVal / $totalCnt;
            $ss = $implicitZeroCount * ($mean * $mean);
            foreach (Functions::flattenArrayIndexed($dataArgs) as $k => $v) {
                if (is_int($v) || is_float($v)) {
                    $d = (float) $v - $mean;
                    $ss += $d * $d;
                } elseif (is_numeric($v) && !Functions::isCellValue($k) && Functions::getCompatibilityMode() !== Functions::COMPATIBILITY_GNUMERIC) {
                    $d = (float) $v - $mean;
                    $ss += $d * $d;
                }
            }
            $variance = $ss / $denom;

            return [true, ($baseCode === 7 || $baseCode === 8) ? sqrt($variance) : $variance];
        }
        if ($functionName === 'MATCH' && ($argSparseRanges[1] ?? null) !== null) {
            $meta = $argSparseRanges[1];
            if ($meta['maxRow'] > $meta['minRow'] && $meta['maxCol'] > $meta['minCol']) {
                return [true, LookupRef\ExcelMatch::MATCH($orderedArgs[0] ?? null, [[null, null], [null, null]], $orderedArgs[2] ?? 1)];
            }

            return [true, self::evaluateSparseMatch1D($orderedArgs[0] ?? null, is_array($orderedArgs[1] ?? null) ? $orderedArgs[1] : [], $meta, $orderedArgs[2] ?? 1)];
        }
        if ($functionName === 'INDEX' && isset($argSparseUnions[0]) && ($argUnionIsValue[0] ?? false)) {
            $valueUnionAreas = $argSparseUnions[0];
            $rowArg = $orderedArgs[1] ?? 0;
            $colArg = $orderedArgs[2] ?? null;
            if (is_array($rowArg) || is_array($colArg)) {
                $rowGrid = self::normalizeGrid($rowArg);
                $colGrid = self::normalizeGrid($colArg);
                $rows = ($rowGrid[2] === 1 || $colGrid[2] === 1) ? max($rowGrid[2], $colGrid[2]) : min($rowGrid[2], $colGrid[2]);
                $cols = ($rowGrid[3] === 1 || $colGrid[3] === 1) ? max($rowGrid[3], $colGrid[3]) : min($rowGrid[3], $colGrid[3]);
                $matrix = [];
                for ($r = 0; $r < $rows; ++$r) {
                    for ($c = 0; $c < $cols; ++$c) {
                        $elemRow = self::unwrapSingleElement(self::gridElementAt($rowGrid, $r, $c, ExcelError::NA()));
                        $elemCol = self::unwrapSingleElement(self::gridElementAt($colGrid, $r, $c, ExcelError::NA()));
                        $sliceSparse = null;
                        $sliceVal = self::evaluateValueUnionIndexScalar($valueUnionAreas, $elemRow, $elemCol, $sliceSparse);
                        if ($sliceSparse !== null && is_array($sliceVal)) {
                            $minColStr = Coordinate::stringFromColumnIndex($sliceSparse['minCol']);
                            /** @var array<int, array<string, mixed>> $sliceSparseArr */
                            $sliceSparseArr = $sliceVal;
                            $sliceVal = $sliceSparseArr[$sliceSparse['minRow']][$minColStr] ?? ($sliceSparse['defaultVal'] ?? null);
                        }
                        $matrix[$r][$c] = $sliceVal;
                    }
                }

                return [true, $matrix];
            }

            return [true, self::evaluateValueUnionIndexScalar($valueUnionAreas, $rowArg, $colArg, $resultSparseRange)];
        }
        if ($functionName === 'INDEX' && ($argSparseRanges[0] ?? null) !== null) {
            $meta = $argSparseRanges[0];
            /** @var array<int, array<string, mixed>> $sparseVal */
            $sparseVal = is_array($orderedArgs[0] ?? null) ? $orderedArgs[0] : [];
            $rowArg = $orderedArgs[1] ?? 0;
            $colArg = $orderedArgs[2] ?? null;
            if (is_array($rowArg) || is_array($colArg)) {
                $rowGrid = self::normalizeGrid($rowArg);
                $colGrid = self::normalizeGrid($colArg);
                $rows = ($rowGrid[2] === 1 || $colGrid[2] === 1) ? max($rowGrid[2], $colGrid[2]) : min($rowGrid[2], $colGrid[2]);
                $cols = ($rowGrid[3] === 1 || $colGrid[3] === 1) ? max($rowGrid[3], $colGrid[3]) : min($rowGrid[3], $colGrid[3]);
                if ($rows === 1 && $cols === 1) {
                    $elemRow = self::unwrapSingleElement(self::gridElementAt($rowGrid, 0, 0, ExcelError::NA()));
                    $elemCol = self::unwrapSingleElement(self::gridElementAt($colGrid, 0, 0, ExcelError::NA()));
                    $sliceSparse = null;
                    $sliceVal = self::evaluateSparseIndexScalar($sparseVal, $meta, $elemRow, $elemCol, $sliceSparse);
                    if ($sliceSparse !== null) {
                        $resultSparseRange = $sliceSparse;

                        return [true, $sliceVal];
                    }
                    if (is_array($sliceVal)) {
                        return [true, $sliceVal];
                    }

                    return [true, [[$sliceVal]]];
                }
                $matrix = [];
                for ($r = 0; $r < $rows; ++$r) {
                    for ($c = 0; $c < $cols; ++$c) {
                        $elemRow = self::unwrapSingleElement(self::gridElementAt($rowGrid, $r, $c, ExcelError::NA()));
                        $elemCol = self::unwrapSingleElement(self::gridElementAt($colGrid, $r, $c, ExcelError::NA()));
                        $sliceSparse = null;
                        $sliceVal = self::evaluateSparseIndexScalar($sparseVal, $meta, $elemRow, $elemCol, $sliceSparse);
                        if ($sliceSparse !== null && is_array($sliceVal)) {
                            $minColStr = Coordinate::stringFromColumnIndex($sliceSparse['minCol']);
                            /** @var array<int, array<string, mixed>> $sliceSparseArr */
                            $sliceSparseArr = $sliceVal;
                            $sliceVal = $sliceSparseArr[$sliceSparse['minRow']][$minColStr] ?? ($sliceSparse['defaultVal'] ?? null);
                        }
                        $matrix[$r][$c] = $sliceVal;
                    }
                }

                return [true, $matrix];
            }

            return [true, self::evaluateSparseIndexScalar($sparseVal, $meta, $rowArg, $colArg, $resultSparseRange)];
        }

        return [false, null];
    }

    /**
     * Evaluate 1D MATCH directly against populated sparse entries in O(populated log populated) time.
     *
     * @param mixed[] $sparseValue
     * @param array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed} $meta
     *
     * @return array<mixed>|int|string
     */
    private static function evaluateSparseMatch1D(mixed $lookupValue, array $sparseValue, array $meta, mixed $matchType): array|int|string
    {
        if (is_array($lookupValue)) {
            $lookupGrid = self::normalizeGrid($lookupValue);
            $typeGrid = self::normalizeGrid($matchType);
            $rows = ($lookupGrid[2] === 1 || $typeGrid[2] === 1) ? max($lookupGrid[2], $typeGrid[2]) : min($lookupGrid[2], $typeGrid[2]);
            $cols = ($lookupGrid[3] === 1 || $typeGrid[3] === 1) ? max($lookupGrid[3], $typeGrid[3]) : min($lookupGrid[3], $typeGrid[3]);
            $out = [];
            for ($r = 0; $r < $rows; ++$r) {
                for ($c = 0; $c < $cols; ++$c) {
                    $elemVal = self::unwrapSingleElement(self::gridElementAt($lookupGrid, $r, $c, null));
                    $elemType = self::unwrapSingleElement(self::gridElementAt($typeGrid, $r, $c, 1));
                    $out[$r][$c] = self::evaluateSparseMatch1D($elemVal, $sparseValue, $meta, $elemType);
                }
            }

            return $out;
        }

        if (!is_numeric($lookupValue) && !is_string($lookupValue) && !is_bool($lookupValue)) {
            return ExcelError::NA();
        }
        if (is_array($matchType)) {
            if (self::countUpToTwoElements($matchType) > 1) {
                return ExcelError::VALUE();
            }
            $matchType = Functions::flattenSingleValue($matchType);
        }
        if (!is_numeric($matchType)) {
            return ExcelError::VALUE();
        }
        $mode = $matchType > 0 ? 1 : ($matchType < 0 ? -1 : 0);

        $isVertical = ($meta['minCol'] === $meta['maxCol']);
        /** @var array<int, mixed> $entries */
        $entries = [];
        foreach ($sparseValue as $rKey => $row) {
            if (!is_array($row) || !is_int($rKey)) {
                continue;
            }
            foreach ($row as $cKey => $cellVal) {
                if ($cellVal === null) {
                    continue;
                }
                if (is_string($cellVal)) {
                    $cellVal = StringHelper::strToLower($cellVal);
                }
                $pos = $isVertical
                    ? ($rKey - $meta['minRow'] + 1)
                    : (Coordinate::columnIndexFromString((string) $cKey) - $meta['minCol'] + 1);
                if ($pos >= 1) {
                    $entries[$pos] = $cellVal;
                }
            }
        }
        $hasZeroDefault = array_key_exists('defaultVal', $meta) && $meta['defaultVal'] === 0;
        $totalLen = $isVertical ? ($meta['maxRow'] - $meta['minRow'] + 1) : ($meta['maxCol'] - $meta['minCol'] + 1);
        if ($entries === [] && !$hasZeroDefault) {
            return ExcelError::NA();
        }
        ksort($entries, SORT_NUMERIC);
        $firstGap = null;
        $lastGap = null;
        if ($hasZeroDefault && $totalLen > 0) {
            for ($g = 1; $g <= $totalLen; ++$g) {
                if (!array_key_exists($g, $entries)) {
                    $firstGap = $g;

                    break;
                }
            }
            for ($g = $totalLen; $g >= 1; --$g) {
                if (!array_key_exists($g, $entries)) {
                    $lastGap = $g;

                    break;
                }
            }
        }

        if (is_string($lookupValue)) {
            $lookupValue = StringHelper::strToLower($lookupValue);
        }
        $valueIsNumeric = is_int($lookupValue) || is_float($lookupValue);
        $valueIsString = is_string($lookupValue);

        if ($mode === 0) {
            $wildcard = $valueIsString ? Internal\WildcardMatch::wildcard($lookupValue) : '';
            $zeroCandidate = ($hasZeroDefault && $firstGap !== null && $valueIsNumeric && $lookupValue == 0) ? $firstGap : null;
            foreach ($entries as $pos => $entryVal) {
                if ($zeroCandidate !== null && $pos > $zeroCandidate) {
                    return $zeroCandidate;
                }
                if ($valueIsString && is_string($entryVal)) {
                    if (Internal\WildcardMatch::compare($entryVal, $wildcard)) {
                        return $pos;
                    }
                } elseif ($entryVal === $lookupValue) {
                    return $pos;
                } elseif ($valueIsNumeric && (is_int($entryVal) || is_float($entryVal)) && $entryVal == $lookupValue) {
                    return $pos;
                }
            }

            return $zeroCandidate ?? ExcelError::NA();
        }

        if ($mode === 1) {
            $reversed = array_reverse($entries, true);
            if ($valueIsString) {
                if (Functions::getCompatibilityMode() === Functions::COMPATIBILITY_OPENOFFICE) {
                    $wildcard = Internal\WildcardMatch::wildcard($lookupValue);
                    foreach ($entries as $pos => $entryVal) {
                        if (is_string($entryVal) && Internal\WildcardMatch::compare($entryVal, $wildcard)) {
                            return $pos;
                        }
                    }
                } else {
                    foreach ($reversed as $pos => $entryVal) {
                        if ($entryVal === $lookupValue) {
                            return $pos;
                        }
                    }
                }
            }
            $zeroCandidate = ($hasZeroDefault && $lastGap !== null && $valueIsNumeric && 0 <= $lookupValue) ? $lastGap : null;
            foreach ($reversed as $pos => $entryVal) {
                if ($zeroCandidate !== null && $pos < $zeroCandidate) {
                    return $zeroCandidate;
                }
                if ($valueIsNumeric && (is_int($entryVal) || is_float($entryVal)) && $entryVal <= $lookupValue) {
                    return $pos;
                }
                if (gettype($lookupValue) === gettype($entryVal) && $entryVal <= $lookupValue) {
                    return $pos;
                }
            }

            return $zeroCandidate ?? ExcelError::NA();
        }

        // $mode === -1 (smallest value >= lookupValue)
        if ($valueIsString && Functions::getCompatibilityMode() === Functions::COMPATIBILITY_OPENOFFICE) {
            $wildcard = Internal\WildcardMatch::wildcard($lookupValue);
            foreach ($entries as $pos => $entryVal) {
                if (is_string($entryVal) && Internal\WildcardMatch::compare($entryVal, $wildcard)) {
                    return $pos;
                }
            }
        }
        $bestPos = null;
        $prevPos = 0;
        foreach ($entries as $pos => $entryVal) {
            if ($hasZeroDefault && $valueIsNumeric && $pos > $prevPos + 1) {
                if ($lookupValue == 0) {
                    return $prevPos + 1;
                }
                if (0 > $lookupValue) {
                    $bestPos = $pos - 1;
                } else {
                    return $bestPos ?? ExcelError::NA();
                }
            }
            $typeMatch = gettype($lookupValue) === gettype($entryVal);
            $bothNumeric = $valueIsNumeric && (is_int($entryVal) || is_float($entryVal));
            if ($entryVal === $lookupValue || ($bothNumeric && $lookupValue == $entryVal)) {
                return $pos;
            }
            if (($typeMatch || $bothNumeric) && $entryVal >= $lookupValue) {
                $bestPos = $pos;
            } elseif (($typeMatch || $bothNumeric) && $entryVal < $lookupValue) {
                return $bestPos ?? ExcelError::NA();
            }
            $prevPos = $pos;
        }
        if ($hasZeroDefault && $valueIsNumeric && $totalLen > $prevPos) {
            if ($lookupValue == 0) {
                return $prevPos + 1;
            }
            if (0 > $lookupValue) {
                $bestPos = $totalLen;
            }
        }

        return $bestPos ?? ExcelError::NA();
    }

    /**
     * Index into a value-transformed union (e.g. IFERROR((F1:F20000,B1:B2),0)) without materializing empty cells.
     *
     * @param array<int, array{value: mixed, reference: ?string, validReference: ?string, sparseRange?: ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed}, quotedMask?: mixed}> $valueUnionAreas
     * @param ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed} $resultSparseRange
     */
    private static function evaluateValueUnionIndexScalar(
        array $valueUnionAreas,
        mixed $rowNum,
        mixed $colNum,
        ?array &$resultSparseRange
    ): mixed {
        $explicitColumnNum = $colNum !== null;
        $rowNum = $rowNum ?? 0;
        $colNum = $colNum ?? 0;

        try {
            $rowNum = LookupRef\LookupRefValidations::validatePositiveInt($rowNum);
            $colNum = LookupRef\LookupRefValidations::validatePositiveInt($colNum);
        } catch (Exception $e) {
            return $e->getMessage();
        }

        if ($rowNum === 0) {
            $totalRows = 0;
            foreach ($valueUnionAreas as $area) {
                $s = is_array($area['sparseRange'] ?? null) ? $area['sparseRange'] : null;
                $totalRows += $s !== null ? ($s['maxRow'] - $s['minRow'] + 1) : (is_array($area['value']) ? count($area['value']) : 1);
            }
            if ($totalRows > LookupRef\Indirect::SPARSE_RANGE_CELL_THRESHOLD) {
                return ExcelError::VALUE();
            }
            $merged = [];
            foreach ($valueUnionAreas as $area) {
                $areaVal = is_array($area['value']) ? $area['value'] : [[$area['value']]];
                $merged = array_merge($merged, $areaVal);
            }

            return $explicitColumnNum
                ? LookupRef\Matrix::index($merged, 0, $colNum)
                : LookupRef\Matrix::index($merged, 0);
        }

        $rowOffset = $rowNum;
        foreach ($valueUnionAreas as $area) {
            $s = is_array($area['sparseRange'] ?? null) ? $area['sparseRange'] : null;
            $areaRows = $s !== null
                ? ($s['maxRow'] - $s['minRow'] + 1)
                : (is_array($area['value']) ? count($area['value']) : 1);
            if ($rowOffset <= $areaRows) {
                if ($s !== null) {
                    /** @var array<int, array<string, mixed>> $sparseVal */
                    $sparseVal = is_array($area['value']) ? $area['value'] : [];

                    return self::evaluateSparseIndexScalar($sparseVal, $s, $rowOffset, $explicitColumnNum ? $colNum : null, $resultSparseRange);
                }
                $areaVal = is_array($area['value']) ? $area['value'] : [[$area['value']]];

                return $explicitColumnNum
                    ? LookupRef\Matrix::index($areaVal, $rowOffset, $colNum)
                    : LookupRef\Matrix::index($areaVal, $rowOffset);
            }
            $rowOffset -= $areaRows;
        }

        return ExcelError::REF();
    }

    /**
     * @param array<int, array<string, mixed>> $sparseValue
     * @param array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed} $meta
     * @param ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed} $resultSparseRange
     */
    private static function evaluateSparseIndexScalar(
        array $sparseValue,
        array $meta,
        mixed $rowNum,
        mixed $colNum,
        ?array &$resultSparseRange
    ): mixed {
        $explicitColumnNum = $colNum !== null;
        $rowNum = $rowNum ?? 0;
        $colNum = $colNum ?? 0;

        try {
            $rowNum = LookupRef\LookupRefValidations::validatePositiveInt($rowNum);
            $colNum = LookupRef\LookupRefValidations::validatePositiveInt($colNum);
        } catch (Exception $e) {
            return $e->getMessage();
        }

        $defaultVal = $meta['defaultVal'] ?? null;
        $numRows = $meta['maxRow'] - $meta['minRow'] + 1;
        $numCols = $meta['maxCol'] - $meta['minCol'] + 1;
        if (!$explicitColumnNum && $numRows === 1 && $rowNum > 1) {
            if ($rowNum > $numCols) {
                return ExcelError::REF();
            }
            $targetColStr = Coordinate::stringFromColumnIndex($meta['minCol'] + $rowNum - 1);
            $val = $sparseValue[$meta['minRow']][$targetColStr] ?? $defaultVal;

            return [$targetColStr => [$val]];
        }
        if ($rowNum > $numRows || $colNum > $numCols) {
            return ExcelError::REF();
        }
        if ($rowNum === 0 && $colNum === 0) {
            $resultSparseRange = $meta;

            return $sparseValue;
        }
        if ($colNum === 0) {
            $targetRow = $meta['minRow'] + $rowNum - 1;
            $rowSlice = [];
            for ($c = $meta['minCol']; $c <= $meta['maxCol']; ++$c) {
                $colStr = Coordinate::stringFromColumnIndex($c);
                $rowSlice[$colStr] = $sparseValue[$targetRow][$colStr] ?? $defaultVal;
            }

            return [$targetRow => $rowSlice];
        }
        $targetCol = $meta['minCol'] + $colNum - 1;
        $targetColStr = Coordinate::stringFromColumnIndex($targetCol);
        if ($rowNum === 0) {
            if ($numRows <= LookupRef\Indirect::SPARSE_RANGE_CELL_THRESHOLD) {
                $colSlice = [];
                for ($r = $meta['minRow']; $r <= $meta['maxRow']; ++$r) {
                    $colSlice[] = [$sparseValue[$r][$targetColStr] ?? $defaultVal];
                }

                return $colSlice;
            }
            $colSparse = [];
            $popCount = 0;
            foreach ($sparseValue as $rKey => $rowVals) {
                if (array_key_exists($targetColStr, $rowVals)) {
                    $colSparse[$rKey] = [$targetColStr => $rowVals[$targetColStr]];
                    ++$popCount;
                }
            }
            if ($colSparse === []) {
                $colSparse = [$meta['minRow'] => [$targetColStr => $defaultVal]];
            }
            $resultSparseRange = [
                'worksheet' => $meta['worksheet'],
                'address' => "{$targetColStr}{$meta['minRow']}:{$targetColStr}{$meta['maxRow']}",
                'minRow' => $meta['minRow'],
                'maxRow' => $meta['maxRow'],
                'minCol' => $targetCol,
                'maxCol' => $targetCol,
                'populatedCount' => $popCount,
                'area' => $numRows,
            ];
            if (array_key_exists('defaultVal', $meta)) {
                $resultSparseRange['defaultVal'] = $meta['defaultVal'];
            }

            return $colSparse;
        }

        $targetRow = $meta['minRow'] + $rowNum - 1;

        return $sparseValue[$targetRow][$targetColStr] ?? $defaultVal;
    }

    /**
     * @param mixed[] $orderedArgs
     * @param array<int, ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed}> $argSparseRanges
     *
     * @return ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed}
     */
    private static function resolveControlFunctionSparseRange(string $functionName, array $orderedArgs, array $argSparseRanges, mixed $result): ?array
    {
        if (!in_array($functionName, ['IF', 'IFS', 'IFERROR', 'IFNA', 'SWITCH', 'CHOOSE'], true)) {
            return null;
        }
        $selectedBranch = self::selectControlBranchIndex($functionName, $orderedArgs);
        if ($selectedBranch !== null && ($argSparseRanges[$selectedBranch] ?? null) !== null && ($orderedArgs[$selectedBranch] ?? null) === $result) {
            return $argSparseRanges[$selectedBranch];
        }

        return null;
    }

    /**
     * @param mixed[] $orderedArgs
     * @param array<int, array<int, array{value: mixed, reference: ?string, validReference: ?string, sparseRange?: ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed}, quotedMask?: mixed}>> $argSparseUnions
     * @param array<int, bool> $argUnionIsValue
     *
     * @return ?array<int, array{value: mixed, reference: ?string, validReference: ?string, sparseRange?: ?array{worksheet: Worksheet, address: string, minRow: int, maxRow: int, minCol: int, maxCol: int, populatedCount: int, area: int, defaultVal?: mixed}, quotedMask?: mixed}>
     */
    private static function resolveControlFunctionSparseUnion(
        string $functionName,
        array $orderedArgs,
        array $argSparseUnions,
        array $argUnionIsValue,
        mixed $result,
        bool &$resultUnionIsValue
    ): ?array {
        if (!in_array($functionName, ['IF', 'IFS', 'IFERROR', 'IFNA', 'SWITCH', 'CHOOSE'], true)) {
            return null;
        }
        $selectedBranch = self::selectControlBranchIndex($functionName, $orderedArgs);
        if ($selectedBranch !== null && isset($argSparseUnions[$selectedBranch]) && ($orderedArgs[$selectedBranch] ?? null) === $result) {
            $resultUnionIsValue = $argUnionIsValue[$selectedBranch] ?? false;

            return $argSparseUnions[$selectedBranch];
        }

        return null;
    }

    /**
     * @return array{int, ?string}
     */
    private static function resolveIndexAreaNumber(mixed $rawAreaNum, bool $isQuotedError, int $areaCount, bool $isEmptyArg = false): array
    {
        if ($rawAreaNum === null) {
            return $isEmptyArg ? [0, null] : [0, ExcelError::VALUE()];
        }
        if (is_bool($rawAreaNum)) {
            $rawAreaNum = $rawAreaNum ? 1 : 0;
        }
        if (is_string($rawAreaNum) && Information\ErrorValue::isError($rawAreaNum, true)) {
            return [0, $isQuotedError ? ExcelError::VALUE() : $rawAreaNum];
        }
        if (!is_numeric($rawAreaNum)) {
            return [0, ExcelError::VALUE()];
        }
        $floatArea = floor((float) $rawAreaNum);
        if (!is_finite($floatArea) || $floatArea > (float) $areaCount) {
            return [0, ExcelError::REF()];
        }
        if ($floatArea < 1.0) {
            return [0, ExcelError::VALUE()];
        }

        return [(int) $floatArea - 1, null];
    }

    /** @param mixed[] $args */
    private static function indexReference(array $args, ?string $reference, ?Cell $cell = null): ?string
    {
        if ($reference === null) {
            return null;
        }
        $worksheet = $cell?->getWorksheet();
        $reference = LookupRef\Helpers::normalizeRangeOrder($reference);
        if (!preg_match('/^(.*!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/i', $reference, $m)) {
            if ($worksheet === null) {
                return null;
            }
            $sheetName = '';
            $nameToResolve = $reference;
            if (str_contains($reference, '!')) {
                [$sheetName, $nameToResolve] = Worksheet::extractSheetTitle($reference, true, true);
            }
            $definedName = DefinedName::resolveName($nameToResolve, $worksheet, $sheetName);
            if ($definedName === null || $definedName->isFormula()) {
                return null;
            }
            $targetSheet = $definedName->getWorksheet();
            $rawValue = $definedName->getValue();
            if ($cell !== null) {
                $formula = str_starts_with($rawValue, '=') ? $rawValue : '=' . $rawValue;
                $rawValue = ReferenceHelper::getInstance()->updateFormulaReferencesAnyWorksheet(
                    $formula,
                    Coordinate::columnIndexFromString($cell->getColumn()) - 1,
                    $cell->getRow() - 1
                );
            }
            $resolved = LookupRef\Helpers::normalizeRangeOrder(ltrim($rawValue, '='));
            if (str_contains($resolved, '!')) {
                $reference = $resolved;
            } elseif ($targetSheet !== null && $targetSheet !== $worksheet) {
                $reference = "'" . str_replace("'", "''", $targetSheet->getTitle()) . "'!" . $resolved;
            } else {
                $reference = $resolved;
            }
            if (!preg_match('/^(.*!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/i', $reference, $m)) {
                return null;
            }
        }
        $row = self::unwrapSingleElement($args[1] ?? 0);
        $column = self::unwrapSingleElement($args[2] ?? null);
        if ($row === null) {
            $row = 0;
        }
        if (!is_numeric($row) || !is_finite((float) $row) || (float) $row < 0.0 || (float) $row > AddressRange::MAX_ROW) {
            return null;
        }
        $row = (int) floor((float) $row);
        if ($column !== null) {
            if (!is_numeric($column) || !is_finite((float) $column) || (float) $column < 0.0 || (float) $column > AddressRange::MAX_ROW) {
                return null;
            }
            $column = (int) floor((float) $column);
        }

        try {
            $firstColumn = Coordinate::columnIndexFromString(strtoupper($m[2]));
            $lastColumn = ($m[4] ?? '') === '' ? $firstColumn : Coordinate::columnIndexFromString(strtoupper($m[4]));
        } catch (SpreadsheetException) {
            return null;
        }
        $firstRow = (int) $m[3];
        $lastRow = ($m[5] ?? '') === '' ? $firstRow : (int) $m[5];
        if (
            $firstColumn < 1 || $firstColumn > AddressRange::MAX_COLUMN_INT
            || $lastColumn < 1 || $lastColumn > AddressRange::MAX_COLUMN_INT
            || $firstRow < 1 || $firstRow > AddressRange::MAX_ROW
            || $lastRow < 1 || $lastRow > AddressRange::MAX_ROW
        ) {
            return null;
        }
        if ($firstColumn > $lastColumn) {
            [$firstColumn, $lastColumn] = [$lastColumn, $firstColumn];
        }
        if ($firstRow > $lastRow) {
            [$firstRow, $lastRow] = [$lastRow, $firstRow];
        }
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
        $sheetPrefix = $m[1];
        if ($sheetPrefix === '' && $worksheet !== null) {
            $sheetPrefix = "'" . str_replace("'", "''", $worksheet->getTitle()) . "'!";
        }

        return $sheetPrefix . ($start === $end ? $start : "$start:$end");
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
        $recursiveCalculator->setInstanceArrayReturnType($this->getInstanceArrayReturnType());
        $recursiveCalculator->preserveSparseResult = true;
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
        $definedStackType = $namedRange->isFormula() ? 'Defined Formula' : 'Defined Name';
        $definedRef = ($x && $y !== null) ? "'$y'!" . $namedRange->getName() : $namedRange->getName();
        if ($recursiveCalculator->lastFormulaSparseUnionAreas !== null) {
            $unionStackType = $recursiveCalculator->lastFormulaUnionIsValue ? 'Value' : 'Union Reference';
            $definedStackItem = $stack->getStackItem($unionStackType, $result, null);
            $definedStackItem['unionAreas'] = $recursiveCalculator->lastFormulaSparseUnionAreas;
            $stack->pushStackItem($definedStackItem);

            return $result;
        }
        $definedStackItem = $stack->getStackItem($definedStackType, $result, $definedRef);
        if ($recursiveCalculator->lastFormulaSparseRange !== null) {
            $definedStackItem['sparseRange'] = $recursiveCalculator->lastFormulaSparseRange;
        }
        $stack->pushStackItem($definedStackItem);

        return $result;
    }

    public function setSuppressFormulaErrors(bool $suppressFormulaErrors): self
    {
        $this->suppressFormulaErrors = $suppressFormulaErrors;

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
