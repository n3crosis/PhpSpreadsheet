<?php

declare(strict_types=1);

return [
    [
        2250,
        5,
        15,
        30,
    ],
    [
        4500,
        5,
        15,
        30,
        2,
    ],
    [
        1440,
        3,
        6,
        2,
        8,
        5,
    ],
    [
        12,
        3,
        4,
    ],
    [
        54,
        3,
        4,
        4.5,
    ],
    [
        -366.12,
        3,
        4,
        4.5,
        -6.7800000000000002,
    ],
    [
        732.24000000000001,
        3,
        4,
        4.5,
        -6.7800000000000002,
        -2,
    ],
    [
        31.25,
        12.5,
        null,
        2.5,
    ],
    [
        31.25,
        12.5,
        2.5,
        null,
    ],
    [
        12.5,
        12.5,
        null,
        null,
    ],
    [
        0.0,
        null,
        null,
        null,
    ],
    [3.0, 1, 'y', 3], // text in cell range is ignored in Excel (error if literal)
    [6, 1, '2', 3],
    'all text in cell range' => [0.0, 'a', 'b'],
    'booleans in cell range are ignored' => [5.0, 5, true, false],
    'all booleans in cell range' => [0.0, true, false],
    'negative times zero' => [0.0, -5, 0],
    'error cell in range propagates' => ['#DIV/0!', 5, '=1/0', 2],
];
