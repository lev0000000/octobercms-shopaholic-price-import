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
    function storage_path($path) { return sys_get_temp_dir() . '/' . basename($path); }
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
