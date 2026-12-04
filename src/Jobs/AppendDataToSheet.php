<?php

namespace Maatwebsite\Excel\Jobs;

use Illuminate\Bus\Batchable;
use Illuminate\Bus\Queueable;
use Illuminate\Contracts\Queue\ShouldQueue;
use Illuminate\Foundation\Bus\Dispatchable;
use Illuminate\Queue\InteractsWithQueue;
use Maatwebsite\Excel\Concerns\Export;
use Maatwebsite\Excel\Concerns\WithCustomValueBinder;
use Maatwebsite\Excel\Files\TemporaryFile;
use Maatwebsite\Excel\Jobs\Middleware\LocalizeJob;
use Maatwebsite\Excel\Writer;
use PhpOffice\PhpSpreadsheet\Cell\Cell;
use PhpOffice\PhpSpreadsheet\Exception;

class AppendDataToSheet implements ShouldQueue
{
    use Batchable, Dispatchable, InteractsWithQueue, ProxyFailures, Queueable;

    public function __construct(
        public Export $sheetExport,
        public TemporaryFile $temporaryFile,
        public string $writerType,
        public int $sheetIndex,
        /** @var array<array-key, mixed> */
        public array $data,
        public ?Export $export = null,
    ) {
    }

    /**
     * Get the middleware the job should be dispatched through.
     *
     * @return array<int, object>
     */
    public function middleware(): array
    {
        return (method_exists($this->sheetExport, 'middleware')) ? $this->sheetExport->middleware() : [];
    }

    /**
     * @throws Exception
     * @throws \PhpOffice\PhpSpreadsheet\Reader\Exception
     */
    public function handle(Writer $writer): void
    {
        // Determine if the batch has been cancelled...
        if ($this->batch()?->cancelled()) {
            return;
        }

        (new LocalizeJob($this->sheetExport))->handle($this, function () use ($writer): void {
            $previousValueBinder = Cell::getValueBinder();
            $writer->setDefaultValueBinder();

            try {
                $writer = $writer->reopen($this->temporaryFile, $this->writerType);

                if ($this->sheetExport instanceof WithCustomValueBinder) {
                    Cell::setValueBinder($this->sheetExport);
                } elseif ($this->export instanceof WithCustomValueBinder) {
                    Cell::setValueBinder($this->export);
                }

                $sheet = $writer->getSheetByIndex($this->sheetIndex);

                $sheet->appendRows($this->data, $this->sheetExport);

                $writer->write($this->export ?? $this->sheetExport, $this->temporaryFile, $this->writerType);
            } finally {
                Cell::setValueBinder($previousValueBinder);
            }
        });
    }
}
