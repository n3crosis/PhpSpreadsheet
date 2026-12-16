<?php

namespace PhpOffice\PhpSpreadsheet\Calculation\Database;

use PhpOffice\PhpSpreadsheet\Calculation\Calculation;
use PhpOffice\PhpSpreadsheet\Calculation\Functions;
use PhpOffice\PhpSpreadsheet\Calculation\Internal\WildcardMatch;
use PhpOffice\PhpSpreadsheet\Shared\StringHelper;

abstract class DatabaseAbstract
{
    /**
     * @param mixed[] $database The range of cells that makes up the list or database.
     *                                        A database is a list of related data in which rows of related
     *                                        information are records, and columns of data are fields. The
     *                                        first row of the list contains labels for each column.
     * @param null|array<mixed>|int|string $field Indicates which column is used in the function. Enter the
     *                                        column label enclosed between double quotation marks, such as
     *                                        "Age" or "Yield," or a number (without quotation marks) that
     *                                        represents the position of the column within the list: 1 for
     *                                        the first column, 2 for the second column, and so on.
     * @param mixed[] $criteria The range of cells that contains the conditions you specify.
     *                                        You can use any range for the criteria argument, as long as it
     *                                        includes at least one column label and at least one cell below
     *                                        the column label in which you specify a condition for the
     *                                        column.
     */
    abstract public static function evaluate(array $database, array|null|int|string $field, array $criteria): null|float|int|string;

    /**
     * fieldExtract.
     *
     * Extracts the column ID to use for the data field.
     *
     * @param mixed[] $database The range of cells that makes up the list or database.
     *                                        A database is a list of related data in which rows of related
     *                                        information are records, and columns of data are fields. The
     *                                        first row of the list contains labels for each column.
     * @param mixed $field Indicates which column is used in the function. Enter the
     *                                        column label enclosed between double quotation marks, such as
     *                                        "Age" or "Yield," or a number (without quotation marks) that
     *                                        represents the position of the column within the list: 1 for
     *                                        the first column, 2 for the second column, and so on.
     */
    protected static function fieldExtract(array $database, mixed $field): ?int
    {
        /** @var ?string */
        $single = Functions::flattenSingleValue($field);
        $field = strtoupper($single ?? '');
        if ($field === '') {
            return null;
        }

        /** @var callable */
        $callable = 'strtoupper';
        $fieldNames = array_map($callable, array_shift($database)); //* @phpstan-ignore argument.type (array_shift can return mixed not array?)
        if (is_numeric($field)) {
            $field = (int) $field - 1;
            if ($field < 0 || $field >= count($fieldNames)) {
                return null;
            }

            return $field;
        }
        $key = array_search($field, array_values($fieldNames), true);

        return ($key !== false) ? (int) $key : null;
    }

    /**
     * filter.
     *
     * Parses the selection criteria, extracts the database rows that match those criteria, and
     * returns that subset of rows.
     *
     * @param mixed[] $database The range of cells that makes up the list or database.
     *                                        A database is a list of related data in which rows of related
     *                                        information are records, and columns of data are fields. The
     *                                        first row of the list contains labels for each column.
     * @param mixed[][] $criteria The range of cells that contains the conditions you specify.
     *                                        You can use any range for the criteria argument, as long as it
     *                                        includes at least one column label and at least one cell below
     *                                        the column label in which you specify a condition for the
     *                                        column.
     *
     * @return mixed[]
     */
    protected static function filter(array $database, array $criteria): array
    {
        /** @var mixed[] */
        $fieldNames = array_shift($database);
        $criteriaNames = array_shift($criteria);

        //    Convert the criteria into a set of AND/OR conditions with [:placeholders]
        /** @var string[] $criteriaNames */
        $query = self::buildQuery($criteriaNames, $criteria);

        //    Loop through each row of the database
        /** @var mixed[][] $criteriaNames */
        return self::executeQuery($database, $query, $criteriaNames, $fieldNames);
    }

    /**
     * @param mixed[] $database The range of cells that makes up the list or database
     * @param mixed[][] $criteria
     *
     * @return mixed[]
     */
    protected static function getFilteredColumn(array $database, ?int $field, array $criteria): array
    {
        //    reduce the database to a set of rows that match all the criteria
        $database = self::filter($database, $criteria);
        $defaultReturnColumnValue = ($field === null) ? 1 : null;

        //    extract an array of values for the requested column
        $columnData = [];
        /** @var mixed[] $row */
        foreach ($database as $rowKey => $row) {
            $keys = array_keys($row);
            $key = ($field === null) ? null : ($keys[$field] ?? null);
            $columnKey = $key ?? 'A';
            $columnData[$rowKey][$columnKey] = ($key === null) ? $defaultReturnColumnValue : ($row[$key] ?? $defaultReturnColumnValue);
        }

        return $columnData;
    }

    /**
     * @param string[] $criteriaNames
     * @param mixed[][] $criteria
     */
    private static function buildQuery(array $criteriaNames, array $criteria): string
    {
        $baseQuery = [];
        foreach ($criteria as $key => $criterion) {
            foreach ($criterion as $field => $value) {
                $criterionName = $criteriaNames[$field];
                if ($value !== null) {
                    $condition = self::buildCondition($value, $criterionName);
                    $baseQuery[$key][] = $condition;
                }
            }
        }

        $rowQuery = array_map(
            fn ($rowValue): string => (count($rowValue) > 1) ? 'AND(' . implode(',', $rowValue) . ')' : ($rowValue[0] ?? ''), // @phpstan-ignore nullCoalesce.offset ($rowValue[0] always exists?)
            $baseQuery
        );

        return (count($rowQuery) > 1) ? 'OR(' . implode(',', $rowQuery) . ')' : ($rowQuery[0] ?? '');
    }

    private static function buildCondition(mixed $criterion, string $criterionName): string
    {
        $ifCondition = Functions::ifCondition($criterion);
        $placeholderToken = self::placeholderToken($criterionName);

        // Check for wildcard characters used in the condition
        $result = preg_match('/(?<operator>[^"]*)(?<operand>".*[*?].*")/ui', $ifCondition, $matches);
        if ($result !== 1) {
            return self::buildComparison($placeholderToken, $ifCondition);
        }

        $trueFalse = ($matches['operator'] !== '<>');
        $wildcard = WildcardMatch::wildcard($matches['operand']);
        $condition = "WILDCARDMATCH([:{$placeholderToken}],{$wildcard})";
        if ($trueFalse === false) {
            $condition = "NOT({$condition})";
        }

        return $condition;
    }

    /**
     * A criterion such as ">0", "<m" or "<TRUE" only matches values of the same type as its operand.
     * In a formula, text is greater than any number, but the text "abc" does not match ">0".
     * Such a comparison gets a placeholder that names the type of its operand, [N:token], [L:token] or [T:token],
     * and processCondition() replaces the whole comparison with FALSE for a value of another type.
     */
    private static function buildComparison(string $placeholderToken, string $ifCondition): string
    {
        $result = preg_match('/^(?:<=|>=|<(?!>)|>)(?<operand>.+)$/s', $ifCondition, $matches);
        if ($result === 1) {
            $operand = $matches['operand'];
            $type = null;
            if (is_numeric($operand)) {
                $type = 'N';
            } elseif ($operand === 'TRUE' || $operand === 'FALSE') {
                $type = 'L';
            } elseif (str_starts_with($operand, '"')) {
                $type = 'T';
            }
            if ($type !== null) {
                return "[{$type}:{$placeholderToken}]{$ifCondition}";
            }
        }
        if (preg_match('/^(?:=|<>)(?<operand>.+)$/s', $ifCondition, $eqMatches) === 1 && is_numeric($eqMatches['operand'])) {
            return "[NE:{$placeholderToken}]{$ifCondition}";
        }

        return "[:{$placeholderToken}]{$ifCondition}";
    }

    /**
     * @param mixed[] $database
     * @param mixed[][] $criteria
     * @param array<mixed> $fields
     *
     * @return mixed[]
     */
    private static function executeQuery(array $database, string $query, array $criteria, array $fields): array
    {
        foreach ($database as $dataRow => $dataValues) {
            //    Substitute actual values from the database row for our [:placeholders]
            $conditions = $query;
            foreach ($criteria as $criterion) {
                /** @var string $criterion */
                /** @var mixed[] $dataValues */
                $conditions = self::processCondition($criterion, $fields, $dataValues, $conditions);
            }

            //    evaluate the criteria against the row data
            $result = Calculation::getInstance()->calculateFormulaValue('=' . $conditions);

            //    If the row failed to meet the criteria, remove it from the database
            if ($result !== true) {
                unset($database[$dataRow]);
            }
        }

        return $database;
    }

    /**
     * @param array<mixed> $fields
     * @param array<mixed> $dataValues
     */
    private static function processCondition(string $criterion, array $fields, array $dataValues, string $conditions): string
    {
        $key = array_search($criterion, $fields, true);

        $dataValue = 'NULL';
        if (is_bool($dataValues[$key])) {
            $dataValue = ($dataValues[$key]) ? 'TRUE' : 'FALSE';
        } elseif ($dataValues[$key] !== null) {
            $dataValue = $dataValues[$key];
            // escape quotes if we have a string containing quotes
            if (is_string($dataValue) && str_contains($dataValue, '"')) {
                $dataValue = str_replace('"', '""', $dataValue);
            }
            if (is_string($dataValue)) {
                $dataValue = Calculation::wrapResult(strtoupper($dataValue));
            }
            if (is_float($dataValue) && is_finite($dataValue)) {
                $dataValue = $dataValue === 0.0 ? '0' : sprintf('%.17H', $dataValue);
            } else {
                $dataValue = StringHelper::convertToString($dataValue);
            }
        }

        $placeholderToken = self::placeholderToken($criterion);
        $value = $dataValues[$key];
        foreach (['N' => is_int($value) || is_float($value), 'L' => is_bool($value), 'T' => is_string($value)] as $type => $sameType) {
            $placeholder = "[{$type}:{$placeholderToken}]";
            if (str_contains($conditions, $placeholder)) {
                $conditions = $sameType
                    ? self::replaceOutsideQuotes($conditions, $placeholder, $dataValue)
                    : self::replaceTypedComparisonOutsideQuotes($conditions, $placeholder);
            }
        }

        $numericEqPlaceholder = "[NE:{$placeholderToken}]";
        if (str_contains($conditions, $numericEqPlaceholder)) {
            $numericEqValue = $dataValue;
            if (is_string($value) && is_numeric($value)) {
                $coerced = 0 + $value;
                if (is_int($coerced)) {
                    $numericEqValue = (string) $coerced;
                } elseif (is_finite($coerced)) {
                    $numericEqValue = $coerced === 0.0 ? '0' : sprintf('%.17H', $coerced);
                }
            }
            $conditions = self::replaceOutsideQuotes($conditions, $numericEqPlaceholder, $numericEqValue);
        }

        return self::replaceOutsideQuotes($conditions, '[:' . $placeholderToken . ']', $dataValue);
    }

    private static function placeholderToken(string $criterionName): string
    {
        return bin2hex($criterionName);
    }

    private static function replaceOutsideQuotes(string $conditions, string $search, string $replace): string
    {
        return (string) preg_replace_callback(
            '/"(?:[^"]|"")*"|' . preg_quote($search, '/') . '/',
            static fn (array $matches): string => $matches[0][0] === Calculation::FORMULA_STRING_QUOTE ? $matches[0] : $replace,
            $conditions
        );
    }

    private static function replaceTypedComparisonOutsideQuotes(string $conditions, string $placeholder): string
    {
        return (string) preg_replace_callback(
            '/"(?:[^"]|"")*"|' . preg_quote($placeholder, '/') . '(?:<=|>=|<|>)(?:"(?:[^"]|"")*"|[^,)]*)/',
            static fn (array $matches): string => $matches[0][0] === Calculation::FORMULA_STRING_QUOTE ? $matches[0] : 'FALSE',
            $conditions
        );
    }
}
