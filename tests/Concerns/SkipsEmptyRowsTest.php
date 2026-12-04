<?php

declare(strict_types=1);

namespace Maatwebsite\Excel\Tests\Concerns;

use Illuminate\Support\Collection;
use Maatwebsite\Excel\Concerns\Importable;
use Maatwebsite\Excel\Concerns\OnEachRow;
use Maatwebsite\Excel\Concerns\SkipsEmptyRows;
use Maatwebsite\Excel\Concerns\ToCollection;
use Maatwebsite\Excel\Concerns\ToModel;
use Maatwebsite\Excel\Row;
use Maatwebsite\Excel\Tests\TestCase;
use PHPUnit\Framework\Assert;

final class SkipsEmptyRowsTest extends TestCase
{
    public function test_skips_empty_rows_when_importing_to_collection(): void
    {
        $import = new class implements SkipsEmptyRows, ToCollection
        {
            use Importable;

            public bool $called = false;

            public function collection(Collection $collection): void
            {
                $this->called = true;

                Assert::assertSame([
                    ['Test1', 'Test2'],
                    ['Test3', 'Test4'],
                    ['Test5', 'Test6'],
                ], $collection->toArray());
            }
        };

        $import->import('import-empty-rows.xlsx');

        $this->assertTrue($import->called);
    }

    public function test_skips_empty_rows_when_importing_on_each_row(): void
    {
        $import = new class implements OnEachRow, SkipsEmptyRows
        {
            use Importable;

            public int $rows = 0;

            public function onRow(Row $row): void
            {
                Assert::assertFalse($row->isEmpty());

                $this->rows++;
            }
        };

        $import->import('import-empty-rows.xlsx');

        $this->assertSame(3, $import->rows);
    }

    public function test_skips_empty_rows_when_importing_to_model(): void
    {
        $import = new class implements SkipsEmptyRows, ToModel
        {
            use Importable;

            public int $rows = 0;

            public function model(array $row): null
            {
                $this->rows++;

                return null;
            }
        };

        $import->import('import-empty-rows.xlsx');

        $this->assertSame(3, $import->rows);
    }

    public function test_does_not_skip_rows_that_only_contain_zeros(): void
    {
        $import = new class implements SkipsEmptyRows, ToCollection
        {
            use Importable;

            public bool $called = false;

            public function collection(Collection $collection): void
            {
                $this->called = true;

                Assert::assertSame([
                    ['Product', 'Stock'],
                    ['Apple', 5],
                    [0, 0],
                    ['Pear', 3],
                ], $collection->toArray());
            }
        };

        $import->import('import-zero-rows.csv');

        $this->assertTrue($import->called);
    }

    public function test_does_not_skip_rows_that_only_contain_zeros_when_importing_to_model(): void
    {
        $import = new class implements SkipsEmptyRows, ToModel
        {
            use Importable;

            public int $rows = 0;

            public function model(array $row): null
            {
                $this->rows++;

                return null;
            }
        };

        $import->import('import-zero-rows.csv');

        $this->assertSame(4, $import->rows);
    }

    public function test_custom_skips_rows_when_importing_to_collection(): void
    {
        $import = new class implements SkipsEmptyRows, ToCollection
        {
            use Importable;

            public bool $called = false;

            public function collection(Collection $collection): void
            {
                $this->called = true;

                Assert::assertSame([
                    ['Test1', 'Test2'],
                    ['Test3', 'Test4'],
                ], $collection->toArray());
            }

            /**
             * @param  array<array-key, mixed>  $row
             */
            public function isEmptyWhen(array $row): bool
            {
                return $row[0] === 'Test5' && $row[1] === 'Test6';
            }
        };

        $import->import('import-empty-rows.xlsx');
        $this->assertTrue($import->called);
    }

    public function test_custom_skips_rows_when_importing_to_model(): void
    {
        $import = new class implements SkipsEmptyRows, ToModel
        {
            use Importable;

            public bool $called = false;

            public function model(array $row): null
            {
                Assert::assertSame('Not empty', $row[0]);

                return null;
            }

            /**
             * @param  array<array-key, mixed>  $row
             */
            public function isEmptyWhen(array $row): bool
            {
                $this->called = true;

                return $row[0] === 'Empty';
            }
        };

        $import->import('skip-empty-rows-with-is-empty-when.xlsx');
        $this->assertTrue($import->called);
    }

    public function test_custom_skips_rows_when_using_oneachrow(): void
    {
        $import = new class implements OnEachRow, SkipsEmptyRows
        {
            use Importable;

            public bool $called = false;

            public function onRow(Row $row): void
            {
                Assert::assertSame('Not empty', $row[0]);
            }

            /**
             * @param  array<array-key, mixed>  $row
             */
            public function isEmptyWhen(array $row): bool
            {
                $this->called = true;

                return $row[0] === 'Empty';
            }
        };

        $import->import('skip-empty-rows-with-is-empty-when.xlsx');
        $this->assertTrue($import->called);
    }
}
