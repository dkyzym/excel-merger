import ExcelJS from 'exceljs';
import fs from 'fs/promises'; // Используем промисы для работы с файловой системой

// Вспомогательная функция для получения метки времени
const getTimestamp = () => {
  const now = new Date();
  const pad = (num) => String(num).padStart(2, '0');
  const date = `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(
    now.getDate()
  )}`;
  const time = `${pad(now.getHours())}-${pad(now.getMinutes())}-${pad(
    now.getSeconds()
  )}`;
  return `${date}_${time}`;
};

const TIMESTAMP = getTimestamp();

// Конфигурация файлов
const FILES = {
  catalog: 'Catalog.xlsx',
  abc: 'ABC_Analysis.xlsx',
  outputMain: `Final_Report_${TIMESTAMP}.xlsx`,
  outputErrors: `Errors_ABC_Only_${TIMESTAMP}.xlsx`,
  outputJson: `Final_Data_${TIMESTAMP}.json`,
};

// Цвета для ABC (ARGB формат)
const COLORS = {
  A: 'FFC6EFCE', // Мягкий зеленый
  B: 'FFFFEB9C', // Мягкий желтый
  C: 'FFFFC7CE', // Мягкий красный
  N: 'FFEEEEEE', // Серый для N (нет данных)
  ErrorRow: 'FFF2F2',
};

// Вспомогательная функция для парсинга чисел
const parseNumber = (value) => {
  if (!value) return 0;
  if (typeof value === 'number') return value;
  const cleaned = String(value).replace(/\s/g, '').replace(',', '.');
  const result = parseFloat(cleaned);
  return isNaN(result) ? 0 : result;
};

// Функция для нормализации ключа
const normalizeKey = (value) => {
  return value ? String(value).trim() : null;
};

// Функция определения цвета для буквы ABC
const getABCColor = (value) => {
  if (!value) return null;
  const letter = String(value).trim().toUpperCase();
  if (letter === 'A') return COLORS.A;
  if (letter === 'B') return COLORS.B;
  if (letter === 'C') return COLORS.C;
  if (letter === 'N') return COLORS.N;
  return null;
};

// Определение колонок (используется для обоих Excel файлов)
const EXCEL_COLUMNS = [
  { header: 'Код', key: 'sku', width: 15 },
  { header: 'Наименование', key: 'name', width: 40 },
  { header: 'Остаток', key: 'stock', width: 10 },
  { header: 'Цена', key: 'currentPrice', width: 12 },
  { header: 'Себест.', key: 'costPrice', width: 12 },
  { header: 'Продано(К-во)', key: 'salesQty', width: 15 },
  { header: 'ABC(Приб)', key: 'abcMargin', width: 10 },
  { header: 'Прибыль', key: 'marginTotal', width: 15 },
  { header: 'Статус', key: 'sourceStatus', width: 25 },
];

async function main() {
  console.log(`🚀 Начинаем обработку...`);

  // Хранилище данных. Ключ - name
  const database = new Map();

  // ==========================================
  // ЭТАП 1: Читаем Catalog.xlsx
  // ==========================================
  const workbookCatalog = new ExcelJS.Workbook();
  try {
    await workbookCatalog.xlsx.readFile(FILES.catalog);
  } catch (e) {
    console.error(`Ошибка чтения ${FILES.catalog}.`);
    return;
  }

  const sheetCatalog = workbookCatalog.worksheets[0];
  console.log(`📖 Читаем ${FILES.catalog}...`);

  sheetCatalog.eachRow((row, rowNumber) => {
    if (rowNumber < 13) return;

    const name = normalizeKey(row.getCell(1).value);
    if (!name) return;

    // Маппинг данных из Каталога
    database.set(name, {
      sku: row.getCell(2).value, // Код
      name: name, // Наименование
      stock: parseNumber(row.getCell(4).value), // Остаток
      costPrice: parseNumber(row.getCell(6).value), // Себест.
      currentPrice: parseNumber(row.getCell(7).value), // Цена

      // Значения по умолчанию для товаров, которые еще не продавались
      salesQty: 0,
      abcMargin: 'N',
      marginTotal: 0,

      sourceStatus: 'Catalog',
    });
  });

  // ==========================================
  // ЭТАП 2: Читаем ABC_Analysis.xlsx
  // ==========================================
  const workbookABC = new ExcelJS.Workbook();
  try {
    await workbookABC.xlsx.readFile(FILES.abc);
  } catch (e) {
    console.error(`Ошибка чтения ${FILES.abc}.`);
    return;
  }

  const sheetABC = workbookABC.worksheets[0];
  console.log(`📖 Читаем ${FILES.abc}...`);

  sheetABC.eachRow((row, rowNumber) => {
    if (rowNumber < 15) return;

    const name = normalizeKey(row.getCell(1).value);
    if (!name) return;

    // Данные из ABC
    const soldData = {
      salesQty: parseNumber(row.getCell(4).value), // Продано
      // abcQty удален
      marginTotal: parseNumber(row.getCell(7).value), // Прибыль
      abcMargin: row.getCell(8).value, // ABC прибыль
    };

    if (database.has(name)) {
      // МЕТЧИНГ: Товар есть в каталоге
      const item = database.get(name);
      item.salesQty = soldData.salesQty;
      item.marginTotal = soldData.marginTotal;
      item.abcMargin = soldData.abcMargin;
      item.sourceStatus = 'Matched';
    } else {
      // НЕ СМЕТЧИЛОСЬ: Товара нет в каталоге, но есть продажи
      database.set(name, {
        sku: 'НЕТ В КАТАЛОГЕ',
        name: name,
        stock: 0,
        costPrice: 0,
        currentPrice: 0,
        salesQty: soldData.salesQty,
        marginTotal: soldData.marginTotal,
        abcMargin: soldData.abcMargin,
        sourceStatus: 'ABC_Only', // Помечаем для отделения
      });
    }
  });

  // ==========================================
  // ЭТАП 3: Разделение данных
  // ==========================================
  const mainReportRows = [];
  const errorRows = [];

  database.forEach((item) => {
    if (item.sourceStatus === 'ABC_Only') {
      errorRows.push(item);
    } else {
      mainReportRows.push(item);
    }
  });

  // Сортировка по имени
  mainReportRows.sort((a, b) => a.name.localeCompare(b.name));
  errorRows.sort((a, b) => a.name.localeCompare(b.name));

  // ==========================================
  // ЭТАП 4: Генерация Excel файлов
  // ==========================================

  // Функция для создания и стилизации листа
  const createStyledSheet = (workbook, sheetName, data) => {
    const sheet = workbook.addWorksheet(sheetName);
    sheet.columns = EXCEL_COLUMNS;

    data.forEach((item) => {
      const row = sheet.addRow(item);

      // Ключи для раскраски ABC (только маржа теперь)
      const abcKeys = ['abcMargin'];

      abcKeys.forEach((key) => {
        const cell = row.getCell(key);
        const color = getABCColor(item[key]);

        if (color) {
          cell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: color },
          };
          cell.alignment = { vertical: 'middle', horizontal: 'center' };
        }
      });
    });

    // Шапка
    const headerRow = sheet.getRow(1);
    headerRow.font = { bold: true };
    headerRow.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'E0E0E0' },
    };
    headerRow.alignment = { vertical: 'middle', horizontal: 'center' };
  };

  // 4.1 Главный отчет
  console.log(`💾 Формируем основной отчет: ${FILES.outputMain}`);
  const workbookMain = new ExcelJS.Workbook();
  createStyledSheet(workbookMain, 'Сводная таблица', mainReportRows);
  await workbookMain.xlsx.writeFile(FILES.outputMain);

  // 4.2 Отчет с ошибками (ABC_Only)
  if (errorRows.length > 0) {
    console.log(
      `💾 Формируем файл ошибок (нет в каталоге): ${FILES.outputErrors}`
    );
    const workbookErrors = new ExcelJS.Workbook();
    createStyledSheet(workbookErrors, 'Товары вне каталога', errorRows);
    await workbookErrors.xlsx.writeFile(FILES.outputErrors);
  } else {
    console.log('🎉 Ошибок (ABC_Only) не найдено, файл ошибок не создан.');
  }

  // ==========================================
  // ЭТАП 5: Генерация JSON
  // ==========================================
  console.log(`💾 Формируем JSON: ${FILES.outputJson}`);
  const jsonData = JSON.stringify(mainReportRows, null, 2); // Красивый вывод с отступами
  await fs.writeFile(FILES.outputJson, jsonData, 'utf8');

  console.log('✅ Все операции завершены успешно!');
  console.log(`В отчете: ${mainReportRows.length} строк.`);
  console.log(`В ошибках: ${errorRows.length} строк.`);
}

main().catch((err) => console.error(err));
