<?php

declare(strict_types=1);

namespace Maatwebsite\Excel\Tests\Concerns;

use Carbon\Carbon;
use Illuminate\Database\Eloquent\Builder;
use Illuminate\Support\Facades\File;
use Illuminate\Support\Facades\Storage;
use Maatwebsite\Excel\Columns\Column;
use Maatwebsite\Excel\Columns\Date;
use Maatwebsite\Excel\Columns\DateTime;
use Maatwebsite\Excel\Columns\Image;
use Maatwebsite\Excel\Columns\Number;
use Maatwebsite\Excel\Columns\Text;
use Maatwebsite\Excel\Columns\Time;
use Maatwebsite\Excel\Concerns\Exportable;
use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Concerns\FromQuery;
use Maatwebsite\Excel\Concerns\WithColumns;
use Maatwebsite\Excel\Tests\Data\Stubs\Database\User;
use Maatwebsite\Excel\Tests\TestCase;
use PhpOffice\PhpSpreadsheet\Shared\Date as ExcelDate;

final class WithColumnsExportTest extends TestCase
{
    /**
     * Setup the test environment.
     */
    protected function setUp(): void
    {
        parent::setUp();

        $this->loadLaravelMigrations(['--database' => 'testing']);
        $this->loadMigrationsFrom(__DIR__ . '/../Data/Stubs/Database/Migrations');
    }

    public function test_can_export_from_query_with_columns(): void
    {
        User::factory()->count(100)->create();

        $export = new class implements FromQuery, WithColumns
        {
            use Exportable;

            /**
             * @return Builder<User>
             */
            public function query(): Builder
            {
                return User::query();
            }

            /**
             * @return Column[]
             */
            public function columns(): array
            {
                return [
                    Number::make('ID', 'id'),
                    Text::make('Name', 'name'),
                    Text::make('Email', 'email'),
                    Text::make('Custom', fn (User $user): string => strtoupper($user->name)),
                ];
            }
        };

        $this->assertTrue($export->store('with-columns-export.xlsx'));

        $contents = $this->readAsArray(__DIR__ . '/../Data/Disks/Local/with-columns-export.xlsx', 'Xlsx');

        $expected = $export->query()->get()
            ->map(fn (User $user): array => array_merge(
                array_values($user->only('id', 'name', 'email')),
                [strtoupper($user->name)]
            ))
            ->values()
            ->toArray();

        array_unshift($expected, ['ID', 'Name', 'Email', 'Custom']);

        $this->assertEquals($expected, $contents);
    }

    public function test_can_export_from_array_with_columns(): void
    {
        Storage::disk('local')->delete(['avatar-1.jpg', 'avatar-2.jpg']);
        Storage::disk('local')->copy('icon.jpg', 'avatar-1.jpg');
        Storage::disk('local')->copy('icon.jpg', 'avatar-2.jpg');

        $export = new class implements FromArray, WithColumns
        {
            use Exportable;

            public function array(): array
            {
                return [
                    [
                        'id'     => 1,
                        'avatar' => 'avatar-1.jpg',
                    ],
                    [
                        'id'     => 2,
                        'avatar' => 'avatar-2.jpg',
                    ],
                ];
            }

            /**
             * @return Column[]
             */
            public function columns(): array
            {
                return [
                    Number::make('ID', 'id'),
                    Image::make('Avatar', fn (array $row): string => Storage::disk('local')->path($row['avatar']))->height(25),
                    Image::make('Avatar2', 'avatar')->disk('local')->height(25),
                ];
            }
        };

        $this->assertTrue($export->store('with-columns-export.xlsx'));

        $spreadsheet = $this->read(__DIR__ . '/../Data/Disks/Local/with-columns-export.xlsx', 'Xlsx');

        $this->assertCount(4, $spreadsheet->getActiveSheet()->getDrawingCollection());

        $this->assertEquals([
            ['ID', 'Avatar', 'Avatar2'],
            [1, null, null],
            [2, null, null],
        ], $spreadsheet->getActiveSheet()->toArray());
    }

    public function test_image_column_does_not_embed_files_outside_disk_root(): void
    {
        $root    = realpath(Storage::disk('local')->path(''));
        $outside = [
            dirname($root) . '/Local-evil',     // sibling sharing the root prefix
            dirname($root) . '/outside-secret', // plain sibling
        ];

        foreach ($outside as $dir) {
            @mkdir($dir);
            copy(__DIR__ . '/../Data/Disks/Local/icon.jpg', $dir . '/secret.jpg');
        }

        Storage::disk('local')->delete('avatar-in.jpg');
        Storage::disk('local')->copy('icon.jpg', 'avatar-in.jpg');

        // A symlink inside the root pointing outside it passes Flysystem, only the realpath check catches it.
        $link = $root . '/evil-link.jpg';
        File::delete($link);
        symlink($outside[0] . '/secret.jpg', $link);

        try {
            $export = new class implements FromArray, WithColumns
            {
                use Exportable;

                public function array(): array
                {
                    return [
                        ['avatar' => '../Local-evil/secret.jpg'],
                        ['avatar' => '../outside-secret/secret.jpg'],
                        ['avatar' => '/../outside-secret/secret.jpg'],
                        ['avatar' => 'evil-link.jpg'],
                        ['avatar' => 'avatar-in.jpg'],
                    ];
                }

                /**
                 * @return Column[]
                 */
                public function columns(): array
                {
                    return [Image::make('Avatar', 'avatar')->disk('local')];
                }
            };

            $this->assertTrue($export->store('with-columns-export.xlsx'));

            $drawings = $this->read(__DIR__ . '/../Data/Disks/Local/with-columns-export.xlsx', 'Xlsx')
                ->getActiveSheet()->getDrawingCollection();

            $this->assertCount(1, $drawings);
            $this->assertSame('A6', $drawings[0]->getCoordinates());
        } finally {
            File::delete($link);

            foreach ($outside as $dir) {
                File::delete($dir . '/secret.jpg');
                @rmdir($dir);
            }
        }
    }

    public function test_can_export_excel_date_serials_with_columns(): void
    {
        $export = new class implements FromArray, WithColumns
        {
            use Exportable;

            public function array(): array
            {
                return [
                    [
                        'birthday'    => ExcelDate::dateTimeToExcel(Carbon::parse('1990-05-17')),
                        'signed_up'   => ExcelDate::dateTimeToExcel(Carbon::parse('2024-01-01 12:00')),
                        'shift_start' => 0.75,
                    ],
                ];
            }

            /**
             * @return Column[]
             */
            public function columns(): array
            {
                return [
                    Date::make('Birthday'),
                    DateTime::make('Signed Up'),
                    Time::make('Shift Start'),
                ];
            }
        };

        $this->assertTrue($export->store('with-columns-date-serials.xlsx'));

        $spreadsheet = $this->read(__DIR__ . '/../Data/Disks/Local/with-columns-date-serials.xlsx', 'Xlsx');

        $this->assertEquals([
            ['Birthday', 'Signed Up', 'Shift Start'],
            ['17/05/1990', '1/1/24 12:00', '18:00:00'],
        ], $spreadsheet->getActiveSheet()->toArray(null, false, true));
    }
}
