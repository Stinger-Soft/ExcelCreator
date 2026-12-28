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

namespace StingerSoft\ExcelCreator\Utils;

use OpenSpout\Common\Entity\Row;
use OpenSpout\Reader\SheetInterface;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;
use PHPUnit\Framework\Attributes\DataProvider;
use PHPUnit\Framework\TestCase;
use StingerSoft\ExcelCreator\ColumnBinding;
use StingerSoft\ExcelCreator\ExcelFactory;

/**
 * Reads files back which were written by the library
 */
class ImporterTest extends TestCase {

	private string $file;

	protected function setUp(): void {
		$this->file = tempnam(sys_get_temp_dir(), 'excel-creator') . '.xlsx';
	}

	protected function tearDown(): void {
		@unlink($this->file);
		@unlink(substr($this->file, 0, -5));
	}

	public static function provideTypes(): array {
		return array(array(ExcelFactory::TYPE_SPOUT), array(ExcelFactory::TYPE_PHP_SPREADSHEET));
	}

	private function write(string $type): void {
		$excel = ExcelFactory::createConfiguredExcel($type);
		$sheet = $excel->addSheet('Import');
		$sheet->addColumnBinding(new ColumnBinding('Name', '[name]'));
		$sheet->addColumnBinding(new ColumnBinding('Age', '[age]'));
		$sheet->setData(array(array('name' => 'Peter', 'age' => 42), array('name' => 'Uschi', 'age' => 41)));
		$sheet->applyData();
		$excel->writeToFile($this->file);
	}

	#[DataProvider('provideTypes')]
	public function testSpreadsheetImporter(string $type): void {
		$this->write($type);
		$importer = new class extends AbstractExcelImporter {
			public array $rows = array();

			public function import(string $file): void {
				$this->iterateSheetRows($this->openExcelFile($file)->getActiveSheet());
			}

			protected function getHeaderRow(): int {
				return 1;
			}

			protected function getFirstDataColumn(): int {
				return 1;
			}

			protected function getFirstDataRow(): int {
				return 2;
			}

			protected function getHeaders(): array {
				return array('Age', 'Name');
			}

			protected function onRow(Worksheet $sheet, int $row, array $headerMapping): void {
				$this->rows[] = array($this->getStringValue($sheet, $headerMapping['Name'], $row), $this->getNumericValue($sheet, $headerMapping['Age'], $row));
			}
		};
		$importer->import($this->file);
		self::assertSame(array(array('Peter', 42.0), array('Uschi', 41.0)), $importer->rows);
	}

	#[DataProvider('provideTypes')]
	public function testSpoutImporter(string $type): void {
		$this->write($type);
		$importer = new class extends AbstractSpoutExcelImporter {
			public array $rows = array();

			public function import(string $file): void {
				$reader = $this->openExcelFile($file);
				foreach($reader->getSheetIterator() as $sheet) {
					$this->iterateSheetRows($sheet);
				}
				$reader->close();
			}

			protected function getHeaderRow(): int {
				return 1;
			}

			protected function getFirstDataColumn(): int {
				return 0;
			}

			protected function getFirstDataRow(): int {
				return 2;
			}

			protected function getHeaders(): array {
				return array('Age', 'Name');
			}

			protected function onRow(SheetInterface $sheet, Row $row, array $headerMapping): void {
				$this->rows[] = array($this->getStringValue($sheet, $headerMapping['Name'], $row), $this->getNumericValue($sheet, $headerMapping['Age'], $row));
			}
		};
		$importer->import($this->file);
		self::assertSame(array(array('Peter', 42.0), array('Uschi', 41.0)), $importer->rows);
	}
}
