<?php

declare(strict_types=1);

namespace Maatwebsite\Excel\Tests\Concerns;

use Carbon\Carbon;
use Closure;
use Illuminate\Support\Collection;
use Illuminate\Support\Facades\Queue;
use Maatwebsite\Excel\Concerns\Export;
use Maatwebsite\Excel\Concerns\Exportable;
use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Concerns\FromCollection;
use Maatwebsite\Excel\Concerns\Import;
use Maatwebsite\Excel\Concerns\ToArray;
use Maatwebsite\Excel\Concerns\WithChunkReading;
use Maatwebsite\Excel\Concerns\WithCustomValueBinder;
use Maatwebsite\Excel\Concerns\WithEvents;
use Maatwebsite\Excel\Concerns\WithMultipleSheets;
use Maatwebsite\Excel\Events\AfterSheet;
use Maatwebsite\Excel\Jobs\AfterImportJob;
use Maatwebsite\Excel\Jobs\CloseSheet;
use Maatwebsite\Excel\Reader;
use Maatwebsite\Excel\Tests\Data\Stubs\QueuedImport;
use Maatwebsite\Excel\Tests\TestCase;
use Maatwebsite\Excel\Writer;
use PhpOffice\PhpSpreadsheet\Cell\Cell;
use PhpOffice\PhpSpreadsheet\Cell\DataType;
use PhpOffice\PhpSpreadsheet\Cell\DefaultValueBinder;
use PhpOffice\PhpSpreadsheet\Cell\StringValueBinder;
use PhpOffice\PhpSpreadsheet\Shared\Date;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Style\NumberFormat;
use RuntimeException;

final class WithCustomValueBinderTest extends TestCase
{
    public function test_can_set_a_value_binder_on_export(): void
    {
        \Illuminate\Support\Facades\Date::setTestNow(new Carbon('2018-08-07 18:00:00'));

        $export = new class extends DefaultValueBinder implements FromCollection, WithCustomValueBinder
        {
            use Exportable;

            /**
             * @return Collection<int, mixed>
             */
            public function collection(): Collection
            {
                return new Collection([
                    [Carbon::now(), '10%'],
                ]);
            }

            /**
             * {@inheritdoc}
             */
            public function bindValue(Cell $cell, mixed $value): bool
            {
                // Handle percentage
                if (preg_match('/^\-?\d*\.?\d*\s?\%$/', (string) $value)) {
                    $cell->setValueExplicit(
                        (float) str_replace('%', '', $value) / 100,
                        DataType::TYPE_NUMERIC
                    );

                    $cell
                        ->getWorksheet()
                        ->getStyle($cell->getCoordinate())
                        ->getNumberFormat()
                        ->setFormatCode(NumberFormat::FORMAT_PERCENTAGE_00);

                    return true;
                }

                // Handle Carbon dates
                if ($value instanceof Carbon) {
                    $cell->setValueExplicit(
                        Date::dateTimeToExcel($value),
                        DataType::TYPE_NUMERIC
                    );

                    $cell->getWorksheet()
                        ->getStyle($cell->getCoordinate())
                        ->getNumberFormat()
                        ->setFormatCode(NumberFormat::FORMAT_DATE_DATETIME);

                    return true;
                }

                return parent::bindValue($cell, $value);
            }
        };

        $export->store('custom-value-binder-export.xlsx');

        $spreadsheet = $this->read(__DIR__ . '/../Data/Disks/Local/custom-value-binder-export.xlsx', 'Xlsx');
        $sheet       = $spreadsheet->getActiveSheet();

        // Check if the cell has the Excel date
        $this->assertSame(Date::dateTimeToExcel(Carbon::now()), $sheet->getCell('A1')->getValue());

        // Check if formatted as datetime
        $this->assertSame(NumberFormat::FORMAT_DATE_DATETIME, $sheet->getCell('A1')->getStyle()->getNumberFormat()->getFormatCode());

        // Check if the cell has the converted percentage
        $this->assertEqualsWithDelta(0.1, $sheet->getCell('B1')->getValue(), PHP_FLOAT_EPSILON);

        // Check if formatted as percentage
        $this->assertSame(NumberFormat::FORMAT_PERCENTAGE_00, $sheet->getCell('B1')->getStyle()->getNumberFormat()->getFormatCode());
    }

    public function test_restores_previous_value_binder_after_export(): void
    {
        $stringOnlyExport = new class extends StringValueBinder implements FromArray, WithCustomValueBinder
        {
            use Exportable;

            /**
             * @return array<int, array<int, string>>
             */
            public function array(): array
            {
                return [['=1+1']];
            }
        };

        $stringOnlyExport->store('custom-value-binder-string-only.xlsx');

        $this->assertNotSame($stringOnlyExport, Cell::getValueBinder());
        $this->assertInstanceOf(DefaultValueBinder::class, Cell::getValueBinder());

        $spreadsheet = new Spreadsheet;
        $cell        = $spreadsheet->getActiveSheet()->getCell('A1');
        $cell->setValue('=1+1');

        $this->assertSame(DataType::TYPE_FORMULA, $cell->getDataType());
        $this->assertSame(2, $cell->getCalculatedValue());
    }

    public function test_restores_exact_previous_value_binder_when_reusing_writer(): void
    {
        $writer   = $this->app->make(Writer::class);
        $previous = new DefaultValueBinder;
        Cell::setValueBinder($previous);

        $stringOnlyExport = new class extends StringValueBinder implements FromArray, WithCustomValueBinder
        {
            /**
             * @return array<int, array<int, string>>
             */
            public function array(): array
            {
                return [['=1+1']];
            }
        };

        $tempFile = $writer->export($stringOnlyExport, 'Xlsx');
        $tempFile->delete();

        $this->assertSame($previous, Cell::getValueBinder());
    }

    public function test_restores_previous_value_binder_between_sheets(): void
    {
        $sheetOne = new class extends StringValueBinder implements FromArray, WithCustomValueBinder
        {
            /**
             * @return array<int, array<int, string>>
             */
            public function array(): array
            {
                return [['=1+1']];
            }
        };

        $multiSheetExport = new class($sheetOne) implements Export, WithMultipleSheets
        {
            use Exportable;

            public function __construct(private readonly Export $sheetOne)
            {
            }

            public function sheets(): array
            {
                return [
                    $this->sheetOne,
                    new class implements FromArray
                    {
                        /**
                         * @return array<int, array<int, string>>
                         */
                        public function array(): array
                        {
                            return [['=1+1']];
                        }
                    },
                ];
            }
        };

        $multiSheetExport->store('custom-value-binder-multisheet.xlsx');

        $this->assertNotSame($sheetOne, Cell::getValueBinder());

        $spreadsheet = $this->read(__DIR__ . '/../Data/Disks/Local/custom-value-binder-multisheet.xlsx', 'Xlsx');

        $this->assertSame(DataType::TYPE_STRING, $spreadsheet->getSheet(0)->getCell('A1')->getDataType());
        $this->assertSame(DataType::TYPE_FORMULA, $spreadsheet->getSheet(1)->getCell('A1')->getDataType());
    }

    public function test_restores_previous_value_binder_when_export_throws(): void
    {
        $failingExport = new class extends StringValueBinder implements FromArray, WithCustomValueBinder
        {
            use Exportable;

            public function array(): array
            {
                throw new RuntimeException('boom');
            }
        };

        try {
            $failingExport->store('custom-value-binder-failing.xlsx');
            $this->fail('Expected RuntimeException was not thrown.');
        } catch (RuntimeException $e) {
            $this->assertSame('boom', $e->getMessage());
        }

        $this->assertNotSame($failingExport, Cell::getValueBinder());
        $this->assertInstanceOf(DefaultValueBinder::class, Cell::getValueBinder());
    }

    public function test_preserves_caller_value_binder_across_raw_export(): void
    {
        $callerBinder = new class extends DefaultValueBinder
        {
        };
        Cell::setValueBinder($callerBinder);

        $export = new class extends StringValueBinder implements FromArray, WithCustomValueBinder
        {
            use Exportable;

            /**
             * @return array<int, array<int, string>>
             */
            public function array(): array
            {
                return [['=1+1']];
            }
        };

        $export->raw('Xlsx');

        $this->assertSame($callerBinder, Cell::getValueBinder());
    }

    public function test_second_writer_open_with_plain_export_does_not_inherit_unfinished_custom_binder(): void
    {
        $callerBinder = new class extends DefaultValueBinder
        {
        };
        Cell::setValueBinder($callerBinder);

        $writer = $this->app->make(Writer::class);

        $customExport = new class extends StringValueBinder implements FromArray, WithCustomValueBinder
        {
            /**
             * @return array<int, array<int, string>>
             */
            public function array(): array
            {
                return [['=1+1']];
            }
        };

        $plainExport = new class implements FromArray
        {
            /**
             * @return array<int, array<int, string>>
             */
            public function array(): array
            {
                return [['=1+1']];
            }
        };

        $writer->open($customExport);
        $this->assertSame($customExport, Cell::getValueBinder());

        $writer->open($plainExport);
        $this->assertNotSame($customExport, Cell::getValueBinder());
        $this->assertInstanceOf(DefaultValueBinder::class, Cell::getValueBinder());

        $writer->restoreValueBinder();
        $this->assertSame($callerBinder, Cell::getValueBinder());
    }

    public function test_restores_binder_when_after_sheet_throws_in_direct_open_close(): void
    {
        $callerBinder = new class extends DefaultValueBinder
        {
        };
        Cell::setValueBinder($callerBinder);

        $writer = $this->app->make(Writer::class);
        $writer->open(new class implements FromArray
        {
            /**
             * @return array<int, array<int, string>>
             */
            public function array(): array
            {
                return [];
            }
        });

        $sheet = $writer->addNewSheet();

        $sheetExport = new class extends StringValueBinder implements FromArray, WithCustomValueBinder, WithEvents
        {
            /**
             * @return array<int, array<int, string>>
             */
            public function array(): array
            {
                return [];
            }

            /**
             * @return Closure[]
             */
            public function registerEvents(): array
            {
                return [
                    AfterSheet::class => static function (): never {
                        throw new RuntimeException('after-sheet-boom');
                    },
                ];
            }
        };

        $beforeSheet = Cell::getValueBinder();
        $sheet->open($sheetExport);
        $this->assertSame($sheetExport, Cell::getValueBinder());

        try {
            $sheet->close($sheetExport);
            $this->fail('Expected RuntimeException was not thrown.');
        } catch (RuntimeException $e) {
            $this->assertSame('after-sheet-boom', $e->getMessage());
        }

        $this->assertSame($beforeSheet, Cell::getValueBinder());

        $writer->restoreValueBinder();
        $this->assertSame($callerBinder, Cell::getValueBinder());
    }

    public function test_close_sheet_job_applies_sheet_binder_and_restores_worker_binder(): void
    {
        $workerBinder = new class extends DefaultValueBinder
        {
        };
        Cell::setValueBinder($workerBinder);

        $sheetExport = new class extends StringValueBinder implements FromArray, WithCustomValueBinder, WithEvents
        {
            /**
             * @return array<int, array<int, string>>
             */
            public function array(): array
            {
                return [['header']];
            }

            public function registerEvents(): array
            {
                return [
                    AfterSheet::class => static function (AfterSheet $event): void {
                        $event->sheet->getDelegate()->getCell('A2')->setValue('=1+1');
                    },
                ];
            }
        };

        $writer   = $this->app->make(Writer::class);
        $tempFile = $writer->export(new class implements FromArray
        {
            /**
             * @return array<int, array<int, string>>
             */
            public function array(): array
            {
                return [['header']];
            }
        }, 'Xlsx');

        try {
            $job = new CloseSheet($sheetExport, $tempFile, 'Xlsx', 0, $sheetExport);
            $job->handle($this->app->make(Writer::class));

            $this->assertSame($workerBinder, Cell::getValueBinder());

            $spreadsheet = $this->read($tempFile->getLocalPath(), 'Xlsx');
            $this->assertSame(DataType::TYPE_STRING, $spreadsheet->getActiveSheet()->getCell('A2')->getDataType());
            $this->assertSame('=1+1', $spreadsheet->getActiveSheet()->getCell('A2')->getValue());
        } finally {
            $tempFile->delete();
        }
    }

    public function test_deserialized_after_import_job_preserves_worker_binder(): void
    {
        Queue::fake();

        $workerBinder = new class extends DefaultValueBinder
        {
        };
        Cell::setValueBinder($workerBinder);

        $import = new QueuedImport;
        $reader = $this->app->make(Reader::class);
        $reader->read($import, 'import.xlsx');

        $serialized = serialize(new AfterImportJob($import, $reader));
        Cell::setValueBinder($workerBinder);

        /** @var AfterImportJob $job */
        $job = unserialize($serialized);
        $job->handle();

        $this->assertSame($workerBinder, Cell::getValueBinder());
    }

    public function test_restores_caller_binder_after_synchronous_chunk_import(): void
    {
        $callerBinder = new class extends DefaultValueBinder
        {
        };
        Cell::setValueBinder($callerBinder);

        $import = new class extends StringValueBinder implements Import, ToArray, WithChunkReading, WithCustomValueBinder
        {
            /**
             * @param  array<int, array<int, mixed>>  $array
             */
            public function array(array $array): void
            {
            }

            public function chunkSize(): int
            {
                return 2;
            }
        };

        $reader = $this->app->make(Reader::class);
        $reader->read($import, 'import.xlsx');

        $this->assertSame($callerBinder, Cell::getValueBinder());

        $spreadsheet = new Spreadsheet;
        $cell        = $spreadsheet->getActiveSheet()->getCell('A1');
        $cell->setValue('=1+1');

        $this->assertSame(DataType::TYPE_FORMULA, $cell->getDataType());
        $this->assertSame(2, $cell->getCalculatedValue());
    }
}
