<?php

declare(strict_types=1);

namespace Maatwebsite\Excel\Columns;

use Illuminate\Support\Facades\Storage;
use League\Flysystem\FilesystemException;
use Maatwebsite\Excel\ImageContent;
use PhpOffice\PhpSpreadsheet\Cell\Cell;
use PhpOffice\PhpSpreadsheet\Exception;
use PhpOffice\PhpSpreadsheet\Worksheet\Drawing;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;

/**
 * Image column.
 *
 * With the attribute form (`Image::make('Avatar', 'avatar')->disk('local')`) the value is resolved against the
 * disk and confined to the disk root; anything resolving outside of it is skipped.
 *
 * With a callback the returned path is embedded as is, without any confinement. It must never come
 * from user input.
 */
class Image extends Column
{
    protected ?float $height = null;

    protected ?string $disk = null;

    public function height(float $height): static
    {
        $this->height = $height;

        return $this;
    }

    public function disk(string $disk): static
    {
        $this->disk = $disk;

        return $this;
    }

    /**
     * Drawings are only loaded when the reader is not in read-only mode.
     */
    public function needsStyleInformation(): bool
    {
        return true;
    }

    protected function value(Cell $cell): ?ImageContent
    {
        foreach ($cell->getWorksheet()->getDrawingCollection() as $drawing) {
            if ($drawing->getCoordinates() === $cell->getCoordinate()) {
                return ImageContent::from($drawing);
            }
        }

        return null;
    }

    /**
     * @throws Exception
     */
    protected function writeValue(Worksheet $worksheet, Cell $cell, mixed $value): void
    {
        $path = is_string($value) ? realpath($value) : false;

        if ($path === false) {
            return;
        }

        $drawing = new Drawing;
        $drawing->setCoordinates($cell->getCoordinate());
        $drawing->setPath($path);
        $drawing->setWorksheet($worksheet);

        if ($this->height !== null) {
            $drawing->setHeight((int) $this->height);
            $worksheet->getRowDimension($cell->getRow())->setRowHeight($this->height);
        }

        if ($this->width !== null) {
            $drawing->setWidth((int) $this->width);
        }
    }

    protected function toExcelValue(mixed $value): ?string
    {
        if (!is_string($value)) {
            return null;
        }

        $storage = Storage::disk($this->disk);

        try {
            $root = realpath($storage->path(''));
            $path = realpath($storage->path($value));
        } catch (FilesystemException) {
            // Flysystem rejects parent-directory traversal and control characters.
            return null;
        }

        // Only embed existing files that live inside the disk root.
        if ($root === false || $path === false) {
            return null;
        }

        if (!str_starts_with($path, rtrim($root, DIRECTORY_SEPARATOR) . DIRECTORY_SEPARATOR)) {
            return null;
        }

        return $path;
    }
}
