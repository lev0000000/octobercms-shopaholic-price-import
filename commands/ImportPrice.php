<?php namespace Lev\PriceImport\Commands;

use Illuminate\Console\Command;
use Illuminate\Support\Facades\DB;
use Illuminate\Support\Facades\Http;
use Illuminate\Support\Facades\Log;
use Lovata\Shopaholic\Models\Offer;
use Lovata\Shopaholic\Models\Product;
use PhpOffice\PhpSpreadsheet\IOFactory;
use Throwable;

class ImportPrice extends Command
{
    protected $signature = 'price:import {file? : Путь к XLSX}';
    protected $description = 'Импорт прайс-листа в Shopaholic';

    public function handle()
    {
        $file = $this->argument('file');
        $temporaryFile = null;
        $counts = ['created' => 0, 'updated' => 0, 'errors' => 0];
        $lock = fopen(storage_path('app/price-import.lock'), 'c');
        if (!$lock || !flock($lock, LOCK_EX | LOCK_NB)) {
            Log::error('Импорт уже запущен или файл блокировки недоступен');
            $this->error('Импорт уже запущен или файл блокировки недоступен');
            return 1;
        }

        try {
            if (!$file) {
                $temporaryFile = tempnam(storage_path('app'), 'price-');
                if ($temporaryFile === false) {
                    throw new \RuntimeException('Не удалось создать временный файл');
                }
                $file = $temporaryFile;
                $this->downloadPrice($file);
            }
            if (!is_file($file) || !is_readable($file)) {
                throw new \RuntimeException('Файл недоступен: ' . $file);
            }
            $reader = IOFactory::createReader('Xlsx');
            $reader->setReadDataOnly(true);
            $book = $reader->load($file);
            $sheet = $book->getSheet(0);
            if (trim((string) $sheet->getCell('A8')->getValue()) !== 'Артикул' ||
                trim((string) $sheet->getCell('D8')->getValue()) !== 'Номенклатура' ||
                trim((string) $sheet->getCell('I8')->getValue()) !== 'Цена Опт 1, руб.' ||
                trim((string) $sheet->getCell('L8')->getValue()) !== 'Цена РРЦ, руб.') {
                throw new \RuntimeException('Неожиданный формат прайс-листа');
            }

            $seen = [];
            foreach ($sheet->getRowIterator(9) as $row) {
                $number = $row->getRowIndex();
                $sku = trim((string) $sheet->getCell('A' . $number)->getFormattedValue());
                $name = trim((string) $sheet->getCell('D' . $number)->getValue());
                if ($name === '') {
                    continue;
                }
                try {
                    $price = $sheet->getCell('L' . $number)->getValue();
                    if ($price === null || $price === '') {
                        $price = $sheet->getCell('I' . $number)->getValue();
                    }
                    if ($sku === '' || !is_numeric($price) || $price < 0) {
                        throw new \RuntimeException('Отсутствует артикул или некорректная цена');
                    }
                    if (isset($seen[$sku])) {
                        throw new \RuntimeException('Повторяющийся артикул в файле');
                    }
                    $seen[$sku] = true;
                    $created = DB::transaction(function () use ($sku, $name, $price) {
                        $offers = Offer::where('code', $sku)->get();
                        if ($offers->count() > 1) {
                            throw new \RuntimeException('В каталоге несколько предложений с этим артикулом');
                        }
                        $offer = $offers->first();
                        if ($offer) {
                            $product = Product::find($offer->product_id);
                            if (!$product) {
                                throw new \RuntimeException('У предложения отсутствует товар');
                            }
                        } else {
                            $products = Product::where('code', $sku)->get();
                            if ($products->count() > 1) {
                                throw new \RuntimeException('В каталоге несколько товаров с этим артикулом');
                            }
                            $product = $products->first();
                            if ($product) {
                                throw new \RuntimeException('Товар с артикулом есть, но соответствующее предложение не найдено');
                            }
                            $product = new Product();
                            $product->active = true;
                            $product->code = $sku;
                            $product->slug = 'price-' . sha1($sku);
                            $offer = new Offer();
                            $offer->active = true;
                            $offer->code = $sku;
                        }
                        $isNew = !$product->exists;
                        $product->name = $name;
                        $product->save();
                        $offer->product_id = $product->id;
                        $offer->name = $name;
                        $offer->price = $price;
                        $offer->save();
                        return $isNew;
                    });
                    $counts[$created ? 'created' : 'updated']++;
                } catch (Throwable $e) {
                    $counts['errors']++;
                    Log::error('Ошибка импорта прайса', ['row' => $number, 'sku' => $sku, 'error' => $e->getMessage()]);
                }
            }
            $book->disconnectWorksheets();
        } catch (Throwable $e) {
            $counts['errors']++;
            Log::error('Ошибка импорта прайса', ['error' => $e->getMessage()]);
            $this->error($e->getMessage());
        } finally {
            if ($temporaryFile && is_file($temporaryFile)) {
                unlink($temporaryFile);
            }
            flock($lock, LOCK_UN);
            fclose($lock);
        }
        Log::info('Импорт прайса завершён', $counts);
        $this->line(sprintf('Создано: %d; обновлено: %d; ошибок: %d', $counts['created'], $counts['updated'], $counts['errors']));
        return $counts['errors'] ? 1 : 0;
    }
    private function downloadPrice($file)
    {
        $publicKey = 'https://disk.360.yandex.ru/d/5ALEgAeIGi994Q';
        $api = 'https://cloud-api.yandex.net/v1/disk/public/resources';
        $items = Http::timeout(30)->get($api, [
            'public_key' => $publicKey,
            'sort' => '-modified',
            'limit' => 1000,
        ])->throw()->json('_embedded.items');
        if (!is_array($items)) {
            throw new \RuntimeException('Не удалось получить список файлов Яндекс.Диска');
        }
        $path = null;
        foreach ($items as $item) {
            if (($item['type'] ?? '') === 'file' &&
                preg_match('/^Наличие на складе Форвард СПб.*\.xlsx$/iu', $item['name'] ?? '') &&
                !empty($item['path'])) {
                $path = $item['path'];
                break;
            }
        }
        if (!$path) {
            throw new \RuntimeException('Прайс XLSX не найден в папке Яндекс.Диска');
        }
        $url = Http::timeout(30)->get($api . '/download', [
            'public_key' => $publicKey,
            'path' => $path,
        ])->throw()->json('href');
        if (!is_string($url) || !str_starts_with($url, 'https://')) {
            throw new \RuntimeException('Яндекс.Диск не вернул ссылку для скачивания');
        }
        Http::timeout(120)->withOptions(['sink' => $file])->get($url)->throw();
    }

}
