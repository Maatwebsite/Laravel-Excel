<?php

declare(strict_types=1);

namespace Maatwebsite\Excel\Tests\Validators;

use Illuminate\Contracts\Validation\Factory;
use Iterator;
use Maatwebsite\Excel\Tests\TestCase;
use Maatwebsite\Excel\Validators\RowValidator;
use PHPUnit\Framework\Attributes\DataProvider;
use ReflectionMethod;
use stdClass;

final class RowValidatorTest extends TestCase
{
    protected readonly RowValidator $validator;

    /**
     * Set up the test.
     */
    protected function setUp(): void
    {
        parent::setUp();

        $this->validator = new RowValidator(app(Factory::class));
    }

    public function test_format_rule_with_array_input(): void
    {
        $rules = ['rule1', 'rule2'];

        $result = $this->callPrivateMethod('formatRule', [$rules]);

        $this->assertSame($rules, $result);
    }

    public function test_format_rule_with_object_input(): void
    {
        $rule = new stdClass;

        $result = $this->callPrivateMethod('formatRule', [$rule]);

        $this->assertSame($rule, $result);
    }

    public function test_format_rule_with_callable_input(): void
    {
        $rule = (fn (): string => 'callable');

        $result = $this->callPrivateMethod('formatRule', [$rule]);

        $this->assertSame($rule, $result);
    }

    public function test_format_rule_with_required_without_all(): void
    {
        $rule = 'required_without_all:first_name,last_name';

        $result = $this->callPrivateMethod('formatRule', [$rule]);

        $this->assertSame('required_without_all:*.first_name,*.last_name', $result);
    }

    public function test_format_rule_with_required_without(): void
    {
        $rule = 'required_without:first_name';

        $result = $this->callPrivateMethod('formatRule', [$rule]);

        $this->assertSame('required_without:*.first_name', $result);
    }

    public function test_format_rule_with_string_input_not_matching_pattern(): void
    {
        $rule = 'rule';

        $result = $this->callPrivateMethod('formatRule', [$rule]);

        $this->assertSame($rule, $result);
    }

    /**
     * @param  string|array<int, mixed>  $rule
     * @param  string|array<int, mixed>  $expected
     */
    #[DataProvider('columnRules')]
    public function test_format_rule_prefixes_columns(string|array $rule, string|array $expected): void
    {
        $this->assertSame($expected, $this->callPrivateMethod('formatRule', [$rule]));
    }

    /**
     * @return Iterator<string, array{array<int, mixed>|string, array<int, mixed>|string}>
     */
    public static function columnRules(): Iterator
    {
        yield 'required_with' => ['required_with:name', 'required_with:*.name'];
        yield 'required_with, multiple columns' => ['required_with:name,email', 'required_with:*.name,*.email'];
        yield 'required_with_all' => ['required_with_all:name,email', 'required_with_all:*.name,*.email'];
        yield 'required_if' => ['required_if:type,a,b', 'required_if:*.type,a,b'];
        yield 'required_if_accepted' => ['required_if_accepted:terms', 'required_if_accepted:*.terms'];
        yield 'required_unless' => ['required_unless:type,a', 'required_unless:*.type,a'];
        yield 'already prefixed' => ['required_with:*.name,email', 'required_with:*.name,*.email'];
        yield 'after a rule with a parameter' => ['max:3|required_without:name', 'max:3|required_without:*.name'];
        yield 'required_if after such a rule' => ['in:a,b|required_if:type,a', 'in:a,b|required_if:*.type,a'];
        yield 'before a rule with parameters' => ['required_if:type,a|in:a,b', 'required_if:*.type,a|in:a,b'];
        yield 'two rules' => ['required_with:a|required_without:b', 'required_with:*.a|required_without:*.b'];
        yield 'array of rules' => [['max:3', 'required_with:name'], ['max:3', 'required_with:*.name']];
        yield 'array with a pipe in a rule' => [['regex:/a|required_with:b/'], ['regex:/a|required_with:b/']];
        yield 'required_array_keys has no columns' => ['required_array_keys:a,b', 'required_array_keys:a,b'];
        yield 'spaces around the pipe' => ['nullable | required_without:name', 'nullable |required_without:*.name'];
        yield 'required_if with spaces around the pipe' => ['nullable | required_if:type,a', 'nullable |required_if:*.type,a'];
        yield 'rule in array form' => [['nullable', ['required_if', 'type', 'a']], ['nullable', ['required_if', 'type', 'a']]];
    }

    /**
     * Call a private function.
     *
     * @param  array<mixed>  $args
     */
    public function callPrivateMethod(string $name, array $args): mixed
    {
        return (new ReflectionMethod(RowValidator::class, $name))->invokeArgs($this->validator, $args);
    }
}
