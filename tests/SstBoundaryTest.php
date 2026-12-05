<?php

declare(strict_types=1);

namespace Mnb\PHPExcel\Xls\Tests;

use Mnb\PHPExcel\Compound\CompoundFileReader;
use Mnb\PHPExcel\Core\WorkbookData;
use Mnb\PHPExcel\Core\WorksheetData;
use Mnb\PHPExcel\Writer\XlsWriter;
use PHPUnit\Framework\TestCase;

/**
 * Guards the BIFF8 rule that a shared string's header (cch + grbit) must
 * never be split across a SST/CONTINUE record boundary. The library's own
 * reader tolerates such files, so the records are validated independently,
 * mirroring the strict expectations of external consumers (PhpSpreadsheet,
 * Excel, LibreOffice).
 */
final class SstBoundaryTest extends TestCase
{
    public function testLargeSstNeverSplitsStringHeadersAcrossRecords(): void
    {
        $path = $this->temporaryPath('sst-boundary.xls');

        // 4000 rows x 2 unique 8-char strings each -> 8000 unique strings,
        // each 3-byte header + 16 bytes UTF-16LE, forces the SST chain
        // across many CONTINUE boundaries at varying offsets.
        $rows = [];
        for ($i = 0; $i < 4000; $i++) {
            $rows[] = ['cell--' . $i, 'cell--' . $i . '-x'];
        }
        (new XlsWriter())->write(new WorkbookData([new WorksheetData('Data', $rows)]), $path);

        $records = self::sstRecords($path);
        self::assertGreaterThan(1, count($records), 'expected SST to span multiple records');
        self::assertSame(8000, self::walkSharedStrings($records));
    }

    public function testLongStringSurvivesMultiContinueData(): void
    {
        $path = $this->temporaryPath('sst-long.xls');

        $long = str_repeat('aB', 12000); // 24000 bytes UTF-16LE, spans several records
        (new XlsWriter())->write(new WorkbookData([new WorksheetData('Data', [['head', $long, 'tail']])]), $path);

        $records = self::sstRecords($path);
        self::assertSame(3, self::walkSharedStrings($records));
    }

    /** @return list<string> SST payload followed by its CONTINUE payloads */
    private static function sstRecords(string $path): array
    {
        $stream = (new CompoundFileReader($path))->readStream('Workbook');

        $records = [];
        $inSst = false;
        $offset = 0;
        $length = strlen($stream);
        while ($offset + 4 <= $length) {
            ['type' => $type, 'size' => $size] = unpack('vtype/vsize', substr($stream, $offset, 4));
            $payload = substr($stream, $offset + 4, $size);
            $offset += 4 + $size;

            if ($type === 0x00FC) {
                $inSst = true;
                $records[] = $payload;
                continue;
            }
            if ($inSst && $type === 0x003C) {
                $records[] = $payload;
                continue;
            }
            if ($inSst) {
                break; // EXTSST (or anything else) ends the SST chain
            }
        }
        return $records;
    }

    /**
     * Replays the shared string array across record boundaries exactly the
     * way PhpSpreadsheet's XLS reader does: a 3-byte header must be fully
     * contained in one record (otherwise RuntimeException), strings that
     * continue into the next record start it with a 1-byte option flag,
     * and character data is consumed on 2-byte boundaries.
     *
     * @param list<string> $records
     */
    private static function walkSharedStrings(array $records): int
    {
        $unique = unpack('Vunique', substr($records[0], 4, 4))['unique'];

        $record = 0;
        $pos = 8; // skip SST header (totalReferences + uniqueCount)
        $remaining = static function () use (&$record, &$pos, $records): int {
            return strlen($records[$record]) - $pos;
        };

        for ($i = 0; $i < $unique; $i++) {
            // Not enough room for the header -> string starts in next record
            if ($remaining() < 3) {
                $record++;
                $pos = 0;
                self::assertLessThan(count($records), $record, 'SST chain exhausted while strings remain');
            }

            if ($pos + 3 > strlen($records[$record])) {
                throw new \RuntimeException('SST string header is split across records');
            }
            ['cch' => $cch] = unpack('vcch', substr($records[$record], $pos, 2));
            $pos += 3;

            for ($charsLeft = $cch; $charsLeft > 0;) {
                $room = $remaining();
                if ($room < 2) {
                    // zero or one leftover (padding) byte: continued data
                    // begins after the option byte of the next record
                    $record++;
                    $pos = 1;
                    self::assertLessThan(count($records), $record, 'SST chain exhausted mid-string');
                    continue;
                }
                $take = min($charsLeft, intdiv($room, 2));
                $pos += $take * 2;
                $charsLeft -= $take;
            }
        }

        return $unique;
    }

    private function temporaryPath(string $name): string
    {
        $dir = sys_get_temp_dir() . '/mnb-xls-tests';
        if (!is_dir($dir)) {
            mkdir($dir, 0775, true);
        }
        return $dir . '/' . $name;
    }
}
