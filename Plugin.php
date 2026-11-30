<?php namespace Lev\PriceImport;

use System\Classes\PluginBase;
use Lev\PriceImport\Commands\ImportPrice;

class Plugin extends PluginBase
{
    public $require = ['Lovata.Shopaholic'];

    public function pluginDetails()
    {
        return ['name' => 'Импорт прайса', 'description' => 'Импорт товаров из XLSX', 'author' => 'Lev', 'icon' => 'icon-upload'];
    }

    public function register()
    {
        $this->registerConsoleCommand('price.import', ImportPrice::class);
    }

    public function registerSchedule($schedule)
    {
        $schedule->command('price:import')->dailyAt('02:00')->withoutOverlapping();
    }
}
