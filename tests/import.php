<?php

namespace Illuminate\Console {
    class Command {
        public $file;
        public function argument($name) { return $this->file; }
        public function error($message) {}
        public function line($message) {}
    }
}
namespace Illuminate\Support\Facades {
    class DB {
        public static function transaction($callback) { return $callback(); }
    }
    class Http {
        public static $fixture;
        public static $fail = false;
        public static $calls = [];
        private $sink;
        public static function timeout($seconds) { return new self(); }
        public function withOptions($options) { $this->sink = $options['sink']; return $this; }
        public function get($url, $params = []) {
            self::$calls[] = [$url, $params];
            if (self::$fail) { throw new \RuntimeException('Ошибка сети'); }
            if ($this->sink) { copy(self::$fixture, $this->sink); return new Response(null); }
            if (str_ends_with($url, '/download')) { return new Response(['href' => 'https://example.test/price.xlsx']); }
            return new Response(['_embedded' => ['items' => [
                ['type' => 'file', 'name' => 'Наличие на складе Форвард СПб новый.xlsx', 'path' => '/new.xlsx'],
                ['type' => 'file', 'name' => 'Наличие на складе Форвард СПб старый.xlsx', 'path' => '/old.xlsx'],
            ]]]);
        }
    }
    class Response {
        private $data;
        public function __construct($data) { $this->data = $data; }
        public function throw() { return $this; }
        public function json($key) {
            $value = $this->data;
            foreach (explode('.', $key) as $part) { $value = $value[$part] ?? null; }
            return $value;
        }
    }
    class Log {
        public static $entries = [];
        public static function error($message, $context) { self::$entries[] = $context; }
        public static function info($message, $context) { self::$entries[] = $context; }
    }
}
namespace Lovata\Shopaholic\Models {
    class Collection {
        private $items;
        public function __construct($items) { $this->items = $items; }
        public function count() { return count($this->items); }
        public function first() { return $this->items[0] ?? null; }
    }
    class Query {
        private $class;
        private $code;
        public function __construct($class, $code) { $this->class = $class; $this->code = $code; }
        public function get() {
            $class = $this->class;
            return new Collection(array_values(array_filter($class::$items, fn($item) => $item->code === $this->code)));
        }
    }
    #[\AllowDynamicProperties]
    class Product {
        public static $items = [];
        public $exists = false;
        public static function where($field, $value) { return new Query(self::class, $value); }
        public static function find($id) { return self::$items[$id] ?? null; }
        public function save() {
            if (!$this->exists) { $this->id = count(self::$items) + 1; $this->exists = true; }
            self::$items[$this->id] = $this;
        }
    }
    #[\AllowDynamicProperties]
    class Offer {
        public static $items = [];
        public static function where($field, $value) { return new Query(self::class, $value); }
        public function save() { self::$items[$this->code] = $this; }
    }
}
namespace {
    require $argv[1] ?? __DIR__ . '/../vendor/autoload.php';
    require __DIR__ . '/../commands/ImportPrice.php';
    function storage_path($path) { return $path === 'app' ? sys_get_temp_dir() : sys_get_temp_dir() . '/' . basename($path); }
    function check($condition, $message) { if (!$condition) { throw new \RuntimeException($message); } }
    $book = new \PhpOffice\PhpSpreadsheet\Spreadsheet();
    $sheet = $book->getActiveSheet();
    foreach (['A8' => 'Артикул', 'D8' => 'Номенклатура', 'I8' => 'Цена Опт 1, руб.', 'L8' => 'Цена РРЦ, руб.', 'A9' => 'SKU-1', 'D9' => 'Товар', 'I9' => 10, 'L9' => 15] as $cell => $value) {
        $sheet->setCellValue($cell, $value);
    }
    $path = sys_get_temp_dir() . '/price-import-test-' . getmypid() . '.xlsx';
    $writer = new \PhpOffice\PhpSpreadsheet\Writer\Xlsx($book);
    $writer->save($path);
    $command = new \Lev\PriceImport\Commands\ImportPrice();
    $command->file = $path;
    check($command->handle() === 0, 'Первый импорт не удался');
    check(count(\Lovata\Shopaholic\Models\Product::$items) === 1, 'Товар не создан');
    check(\Lovata\Shopaholic\Models\Offer::$items['SKU-1']->price == 15, 'РРЦ не сохранена');
    $sheet->setCellValue('D9', 'Новое название');
    $sheet->setCellValue('L9', null);
    $writer->save($path);
    check($command->handle() === 0, 'Повторный импорт не удался');
    check(count(\Lovata\Shopaholic\Models\Product::$items) === 1 && count(\Lovata\Shopaholic\Models\Offer::$items) === 1, 'Созданы дубли');
    check(\Lovata\Shopaholic\Models\Product::$items[1]->name === 'Новое название', 'Товар не обновлён');
    check(\Lovata\Shopaholic\Models\Offer::$items['SKU-1']->price == 10, 'Оптовая цена не подставлена');
    $sheet->setCellValue('A10', 'SKU-1');
    $sheet->setCellValue('D10', 'Повтор');
    $sheet->setCellValue('I10', 12);
    $writer->save($path);
    check($command->handle() === 1, 'Повторный SKU должен быть ошибкой');
    check(count(\Lovata\Shopaholic\Models\Product::$items) === 1, 'Повторный SKU создал дубль');
    check(count(\Illuminate\Support\Facades\Http::$calls) === 0, 'Локальный файл не должен скачиваться');
    $sheet->removeRow(10);
    $writer->save($path);
    \Illuminate\Support\Facades\Http::$fixture = $path;
    $command->file = null;
    check($command->handle() === 0, 'Импорт скачанного файла не удался');
    check(\Illuminate\Support\Facades\Http::$calls[1][1]['path'] === '/new.xlsx', 'Выбран не последний файл');
    check(count(\Lovata\Shopaholic\Models\Product::$items) === 1, 'Скачивание создало дубль');
    \Illuminate\Support\Facades\Http::$fail = true;
    check($command->handle() === 1, 'При ошибке скачивания команда должна завершиться с ошибкой');
    check(count(\Lovata\Shopaholic\Models\Product::$items) === 1, 'Ошибка скачивания изменила каталог');
    unlink($path);
    if (isset($argv[2])) {
        \Lovata\Shopaholic\Models\Product::$items = [];
        \Lovata\Shopaholic\Models\Offer::$items = [];
        $command->file = $argv[2];
        check($command->handle() === 0, 'Импорт исходного прайса завершился с ошибками');
        $count = count(\Lovata\Shopaholic\Models\Product::$items);
        check($count > 0, 'В исходном прайсе не найдены товары');
        check($command->handle() === 0, 'Повторный импорт исходного прайса завершился с ошибками');
        check(count(\Lovata\Shopaholic\Models\Product::$items) === $count, 'При повторном импорте созданы дубли');
        print "Строк товаров: $count\n";
    }
    print "OK\n";
}
