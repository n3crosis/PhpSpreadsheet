<?php

namespace PhpOffice\PhpSpreadsheet\Calculation\DateTimeExcel;

use DateTimeInterface;
use PhpOffice\PhpSpreadsheet\Calculation\ArrayEnabled;
use PhpOffice\PhpSpreadsheet\Calculation\Exception;
use PhpOffice\PhpSpreadsheet\Calculation\Information\ExcelError;
use PhpOffice\PhpSpreadsheet\Shared\Date as SharedDateHelper;

class Days
{
    use ArrayEnabled;

    /**
     * DAYS.
     *
     * Returns the number of days between two dates
     *
     * Excel Function:
     *        DAYS(endDate, startDate)
     *
     * @param null|array<mixed>|DateTimeInterface|float|int|string $endDate Excel date serial value (float),
     *           PHP date timestamp (integer), PHP DateTime object, or a standard date string
     *                         Or can be an array of date values
     * @param null|array<mixed>|DateTimeInterface|float|int|string $startDate Excel date serial value (float),
     *           PHP date timestamp (integer), PHP DateTime object, or a standard date string
     *                         Or can be an array of date values
     *
     * @return array<mixed>|int|string Number of days between start date and end date or an error
     *         If an array of values is passed for the $startDate or $endDays,arguments, then the returned result
     *            will also be an array with matching dimensions
     */
    public static function between(null|array|DateTimeInterface|float|int|string $endDate, null|array|DateTimeInterface|float|int|string $startDate): array|int|string
    {
        if (is_array($endDate) || is_array($startDate)) {
            return self::evaluateArrayArguments([self::class, __FUNCTION__], $endDate, $startDate);
        }

        try {
            $startDate = ($startDate === null) ? 0.0 : Helpers::getDateValue($startDate);
            $endDate = ($endDate === null) ? 0.0 : Helpers::getDateValue($endDate);
        } catch (Exception $e) {
            return $e->getMessage();
        }

        $maxSerial = SharedDateHelper::getExcelCalendar() === SharedDateHelper::CALENDAR_MAC_1904 ? 2957003 : 2958465;
        if (
            !is_finite($startDate)
            || !is_finite($endDate)
            || floor($startDate) > $maxSerial
            || floor($endDate) > $maxSerial
        ) {
            return ExcelError::NAN();
        }

        return (int) floor($endDate) - (int) floor($startDate);
    }
}
