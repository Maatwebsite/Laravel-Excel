<?php

namespace Maatwebsite\Excel\Validators;

use Illuminate\Contracts\Validation\Factory;
use Illuminate\Support\Str;
use Illuminate\Validation\ValidationException as IlluminateValidationException;
use Maatwebsite\Excel\Concerns\SkipsOnFailure;
use Maatwebsite\Excel\Concerns\WithValidation;
use Maatwebsite\Excel\Exceptions\RowSkippedException;

class RowValidator
{
    /**
     * Rules that have only column names as parameters.
     */
    private const array RULES_WITH_COLUMNS = [
        'required_with',
        'required_with_all',
        'required_without',
        'required_without_all',
    ];

    /**
     * Rules that have a column name as the first parameter.
     */
    private const array RULES_WITH_COLUMN_FIRST = [
        'required_if',
        'required_if_accepted',
        'required_if_declined',
        'required_unless',
    ];

    public function __construct(
        private readonly Factory $validator,
    ) {
    }

    /**
     * @param  array<int, array<array-key, mixed>>  $rows
     *
     * @throws ValidationException
     * @throws RowSkippedException
     */
    public function validate(array $rows, WithValidation $import): void
    {
        $rules      = $this->rules($import);
        $messages   = $this->messages($import);
        $attributes = $this->attributes($import);

        try {
            $validator = $this->validator->make($rows, $rules, $messages, $attributes);

            if (method_exists($import, 'withValidator')) {
                $import->withValidator($validator);
            }

            $validator->validate();
        } catch (IlluminateValidationException $e) {
            $failures = [];
            foreach ($e->errors() as $attribute => $messages) {
                $row           = (int) strtok($attribute, '.');
                $attributeName = strtok('');
                $attributeName = $attributes['*.' . $attributeName] ?? $attributeName;

                $failures[] = new Failure(
                    $row,
                    $attributeName,
                    str_replace($attribute, $attributeName, $messages),
                    $rows[$row] ?? []
                );
            }

            if ($import instanceof SkipsOnFailure) {
                $import->onFailure(...$failures);
                throw new RowSkippedException(...$failures);
            }

            throw new ValidationException(
                $e,
                $failures
            );
        }
    }

    /**
     * @return array<string, mixed>
     */
    private function messages(WithValidation $import): array
    {
        return method_exists($import, 'customValidationMessages')
            ? $this->formatKey($import->customValidationMessages())
            : [];
    }

    /**
     * @return array<string, mixed>
     */
    private function attributes(WithValidation $import): array
    {
        return method_exists($import, 'customValidationAttributes')
            ? $this->formatKey($import->customValidationAttributes())
            : [];
    }

    /**
     * @return array<string, mixed>
     */
    private function rules(WithValidation $import): array
    {
        return $this->formatKey($import->rules());
    }

    /**
     * @param  array<array-key, mixed>  $elements
     * @return array<string, mixed>
     */
    private function formatKey(array $elements): array
    {
        return collect($elements)->mapWithKeys(function (string|object|callable|array $rule, $attribute): array {
            $attribute = Str::startsWith($attribute, '*.') ? $attribute : '*.' . $attribute;

            return [$attribute => $this->formatRule($rule)];
        })->all();
    }

    /**
     * @param  string|object|callable|array<array-key, mixed>  $rules
     * @return string|object|callable|array<array-key, mixed>
     */
    private function formatRule(string|object|callable|array $rules): string|object|callable|array
    {
        if (is_array($rules)) {
            foreach ($rules as $rule) {
                $formatted[] = is_string($rule)
                    ? $this->prefixColumns($rule)
                    : $this->formatRule($rule);
            }

            return $formatted ?? [];
        }

        if (is_object($rules) || is_callable($rules)) {
            return $rules;
        }

        return implode('|', array_map($this->prefixColumns(...), explode('|', $rules)));
    }

    /**
     * Point the column names of the `required_*` rules to the row that is being validated.
     */
    private function prefixColumns(string $rule): string
    {
        // A rule without parameters, e.g. the name in ['required_if', 'type', 'a']
        if (!str_contains($rule, ':')) {
            return $rule;
        }

        [$name, $parameters] = explode(':', $rule, 2) + [1 => ''];
        // Laravel trims the rule name, e.g. in 'nullable | required_with:name'
        $name = trim($name);

        $prefix = fn (string $column): string => Str::startsWith($column, '*.') ? $column : '*.' . $column;

        if (in_array($name, self::RULES_WITH_COLUMNS, true)) {
            return $name . ':' . implode(',', array_map($prefix, explode(',', $parameters)));
        }

        if (in_array($name, self::RULES_WITH_COLUMN_FIRST, true)) {
            return $name . ':' . $prefix($parameters);
        }

        return $rule;
    }
}
