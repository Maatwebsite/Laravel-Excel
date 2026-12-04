<?php

namespace Maatwebsite\Excel\Jobs;

use Illuminate\Bus\Batchable;
use Illuminate\Bus\Queueable;
use Illuminate\Contracts\Queue\ShouldQueue;
use Illuminate\Foundation\Bus\Dispatchable;
use Illuminate\Queue\InteractsWithQueue;
use Maatwebsite\Excel\Concerns\Export;
use Maatwebsite\Excel\Concerns\WithCustomValueBinder;
use Maatwebsite\Excel\Concerns\WithEvents;
use Maatwebsite\Excel\Files\TemporaryFile;
use Maatwebsite\Excel\Writer;
use PhpOffice\PhpSpreadsheet\Cell\Cell;
use PhpOffice\PhpSpreadsheet\Exception;

class CloseSheet implements ShouldQueue
{
    use Batchable, Dispatchable, InteractsWithQueue, ProxyFailures, Queueable;

    public function __construct(
        private readonly Export $sheetExport,
        private readonly TemporaryFile $temporaryFile,
        private readonly string $writerType,
        private readonly int $sheetIndex,
        private readonly ?Export $export = null,
    ) {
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

        $previousValueBinder = Cell::getValueBinder();
        $writer->setDefaultValueBinder();

        try {
            $writer = $writer->reopen(
                $this->temporaryFile,
                $this->writerType
            );

            if ($this->sheetExport instanceof WithCustomValueBinder) {
                Cell::setValueBinder($this->sheetExport);
            } elseif ($this->export instanceof WithCustomValueBinder) {
                Cell::setValueBinder($this->export);
            }

            $sheet = $writer->getSheetByIndex($this->sheetIndex);

            if ($this->sheetExport instanceof WithEvents) {
                $sheet->registerListeners($this->sheetExport->registerEvents());
            }

            $sheet->close($this->sheetExport);

            $writer->write(
                $this->export ?? $this->sheetExport,
                $this->temporaryFile,
                $this->writerType
            );
        } finally {
            Cell::setValueBinder($previousValueBinder);
        }
    }
}
