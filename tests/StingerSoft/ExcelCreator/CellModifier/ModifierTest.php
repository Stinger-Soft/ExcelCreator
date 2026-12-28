<?php
declare(strict_types=1);

/*
 * This file is part of the Stinger Excel Creator package.
 *
 * (c) Oliver Kotte <oliver.kotte@stinger-soft.net>
 * (c) Florian Meyer <florian.meyer@stinger-soft.net>
 *
 * For the full copyright and license information, please view the LICENSE
 * file that was distributed with this source code.
 */

namespace StingerSoft\ExcelCreator\CellModifier;

use PhpOffice\PhpSpreadsheet\IOFactory;
use PHPUnit\Framework\Attributes\DataProvider;
use PHPUnit\Framework\TestCase;
use StingerSoft\ExcelCreator\ColumnBinding;
use StingerSoft\ExcelCreator\ExcelFactory;

class ModifierTest extends TestCase {

	public static function provideTypes(): array {
		return array(
			array(ExcelFactory::TYPE_SPOUT),
			array(ExcelFactory::TYPE_PHP_SPREADSHEET)
		);
	}

	#[DataProvider('provideTypes')]
	public function testFormatsAreWritten(string $type): void {
		$excel = ExcelFactory::createConfiguredExcel($type);
		$sheet = $excel->addSheet('Formats');
		$sheet->addColumnBinding(new ColumnBinding('Plain', '[plain]'));
		$date = new ColumnBinding('Date', '[date]');
		$date->setInternalCellModifier(DateTimeModifier::createDateTimeModifier());
		$sheet->addColumnBinding($date);
		$number = new ColumnBinding('Number', '[number]');
		$number->setInternalCellModifier(NumberModifier::createFloatFormatter());
		$sheet->addColumnBinding($number);
		$row = array('plain' => 'text', 'date' => new \DateTime('2020-01-02 03:04'), 'number' => 1234.5);
		$sheet->setData(array($row, $row, $row));
		$sheet->applyData();

		$file = tempnam(sys_get_temp_dir(), 'excel-creator');
		try {
			$excel->writeToFile($file);
			$worksheet = IOFactory::load($file)->getActiveSheet();
		} finally {
			unlink($file);
		}
		foreach(array(2, 4) as $rowNumber) {
			self::assertSame('General', $worksheet->getStyle('A' . $rowNumber)->getNumberFormat()->getFormatCode());
			// OpenSpout uses a format built into Excel, whose year PhpSpreadsheet reads as yy or yyyy
			self::assertMatchesRegularExpression('~^m/d/yy(yy)? h:mm$~', $worksheet->getStyle('B' . $rowNumber)->getNumberFormat()->getFormatCode());
			self::assertSame('#,##0.00', $worksheet->getStyle('C' . $rowNumber)->getNumberFormat()->getFormatCode());
			self::assertSame(1234.5, $worksheet->getCell('C' . $rowNumber)->getValue());
		}
	}
}
