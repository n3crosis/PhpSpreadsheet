<?php

namespace PhpOffice\PhpSpreadsheet\Shared;

use Composer\Pcre\Preg;
use PhpOffice\PhpSpreadsheet\Cell\AddressRange;

/** @internal Recognize formula token boundaries without evaluating or validating a formula. */
final class FormulaTokenScanner
{
    // '\' and '?' are omitted so defined names containing them stay a single token (MS-XLSX §2.2.2).
    private const TOKEN_DELIMITERS = " \t\r\n!\"#%&'()*+,-/:;<=>@[]^{}";

    /**
     * @param callable(string, string): string $function Rewrite an unqualified function name and its trailing whitespace before (
     * @param ?callable(string): string $spill Rewrite a complete cell reference without its trailing #
     */
    public static function map(
        string $formula,
        callable $function,
        ?callable $spill = null
    ): string {
        $result = '';
        $length = strlen($formula);
        $offset = 0;

        while ($offset < $length) {
            $character = $formula[$offset];

            if ($character === '"') {
                $end = self::quotedEnd($formula, $offset);
                $result .= substr($formula, $offset, $end - $offset);
                $offset = $end;

                continue;
            }

            $qualifier = '';
            if ($character === "'") {
                $end = self::quotedEnd($formula, $offset);
                if (($formula[$end] ?? '') !== '!') {
                    $result .= substr($formula, $offset, $end - $offset);
                    $offset = $end;

                    continue;
                }
                $qualifier = substr($formula, $offset, $end - $offset + 1);
                $offset = $end + 1;
            } elseif ($character === '[') {
                $end = self::bracketEnd($formula, $offset);
                $nameLength = strcspn($formula, self::TOKEN_DELIMITERS, $end);
                if (($formula[$end + $nameLength] ?? '') === '!') {
                    $qualifier = substr($formula, $offset, $end + $nameLength + 1 - $offset);
                    $offset = $end + $nameLength + 1;
                } else {
                    $result .= substr($formula, $offset, $end - $offset);
                    $offset = $end;

                    continue;
                }
            } else {
                $nameLength = strcspn($formula, self::TOKEN_DELIMITERS, $offset);
                if (($formula[$offset + $nameLength] ?? '') === '!') {
                    $qualifier = substr($formula, $offset, $nameLength + 1);
                    $offset += $nameLength + 1;
                }
            }

            $tokenLength = strcspn($formula, self::TOKEN_DELIMITERS, $offset);
            if ($tokenLength === 0) {
                $result .= ($qualifier !== '') ? $qualifier : $formula[$offset++];

                continue;
            }

            $token = substr($formula, $offset, $tokenLength);
            $offset += $tokenLength;
            $spaceLength = strspn($formula, " \t\r\n", $offset);
            if ($qualifier === '' && ($formula[$offset + $spaceLength] ?? '') === '(') {
                $result .= $function($token, substr($formula, $offset, $spaceLength)) . '(';
                $offset += $spaceLength + 1;
            } elseif ($spill !== null && ($formula[$offset] ?? '') === '#' && self::isCellReference($token)) {
                $result .= $spill($qualifier . $token);
                ++$offset;
            } else {
                $result .= $qualifier . $token;
            }
        }

        return $result;
    }

    private static function quotedEnd(string $formula, int $offset): int
    {
        $quote = $formula[$offset++];
        $length = strlen($formula);
        while ($offset < $length) {
            $next = strpos($formula, $quote, $offset);
            if ($next === false) {
                return $length;
            }
            $offset = $next + 1;
            if (($formula[$offset] ?? '') !== $quote) {
                return $offset;
            }
            ++$offset;
        }

        return $length;
    }

    private static function bracketEnd(string $formula, int $offset): int
    {
        $depth = 0;
        $length = strlen($formula);
        while ($offset < $length) {
            $character = $formula[$offset++];
            // Apostrophes escape special characters in structured references.
            if ($character === "'" && str_contains("'[]#@", $formula[$offset] ?? "\0")) {
                ++$offset;
            } elseif ($character === '[') {
                ++$depth;
            } elseif ($character === ']' && --$depth === 0) {
                break;
            }
        }

        return $offset;
    }

    private static function isCellReference(string $token): bool
    {
        return Preg::isMatch('/^\$?([A-Z]{1,3})\$?([1-9][0-9]{0,6})$/iD', $token, $matches)
            && (strlen($matches[1]) < 3 || strcasecmp($matches[1], AddressRange::MAX_COLUMN) <= 0)
            && (int) $matches[2] <= AddressRange::MAX_ROW;
    }
}
