const XLSX = require('xlsx');

// Create a new workbook
const wb = XLSX.utils.book_new();

// Sheet 1: Расход (Consumption)
const consumptionData = [
    ['CW', 'Month', 'MEDIUM 800х600х300', 'MEDIUM 600х400х400 R-mixed', 'MEDIUM 400х300х300 R-mixed', 
     'MEDIUM 400х300х150', 'MEDIUM 300*210*100 R-mixed', 'Скотч R-mixed', 'Скотч цветной', 'Стрейч прозрачный']
];

// Add 15 weeks of consumption data
for (let i = 1; i <= 15; i++) {
    const row = [i, Math.ceil(i/4), 
        Math.floor(Math.random() * 1000) + 500,
        Math.floor(Math.random() * 800) + 400,
        Math.floor(Math.random() * 600) + 300,
        Math.floor(Math.random() * 400) + 200,
        Math.floor(Math.random() * 300) + 150,
        Math.floor(Math.random() * 200) + 100,
        Math.floor(Math.random() * 150) + 75,
        Math.floor(Math.random() * 500) + 250
    ];
    consumptionData.push(row);
}

const wsConsumption = XLSX.utils.aoa_to_sheet(consumptionData);
XLSX.utils.book_append_sheet(wb, wsConsumption, "Расход");

// Sheet 2: Запасы (Stocks)
const stocksData = [
    ['CW', 'Month', 'MEDIUM 800х600х300', 'MEDIUM 600х400х400 R-mixed', 'MEDIUM 400х300х300 R-mixed', 
     'MEDIUM 400х300х150', 'MEDIUM 300*210*100 R-mixed', 'Скотч R-mixed', 'Скотч цветной', 'Стрейч прозрачный']
];

// Add 15 weeks of stock data
for (let i = 1; i <= 15; i++) {
    const row = [i, Math.ceil(i/4), 
        Math.floor(Math.random() * 5000) + 3000,
        Math.floor(Math.random() * 4000) + 2500,
        Math.floor(Math.random() * 3000) + 2000,
        Math.floor(Math.random() * 2500) + 1500,
        Math.floor(Math.random() * 2000) + 1000,
        Math.floor(Math.random() * 1500) + 800,
        Math.floor(Math.random() * 1200) + 600,
        Math.floor(Math.random() * 3000) + 2000
    ];
    stocksData.push(row);
}

const wsStocks = XLSX.utils.aoa_to_sheet(stocksData);
XLSX.utils.book_append_sheet(wb, wsStocks, "Запасы");

// Sheet 3: Min (Minimum stock and batch)
const minData = [
    ['Материал', 'Минимальный запас', 'Минимальная партия закупки'],
    ['MEDIUM 800х600х300', 1000, 500],
    ['MEDIUM 600х400х400 R-mixed', 800, 400],
    ['MEDIUM 400х300х300 R-mixed', 600, 300],
    ['MEDIUM 400х300х150', 400, 200],
    ['MEDIUM 300*210*100 R-mixed', 300, 150],
    ['Скотч R-mixed', 200, 100],
    ['Скотч цветной', 150, 75],
    ['Стрейч прозрачный', 500, 250]
];

const wsMin = XLSX.utils.aoa_to_sheet(minData);
XLSX.utils.book_append_sheet(wb, wsMin, "Min");

// Sheet 4: Прогноз_продаж (Sales Forecast)
const salesForecastData = [
    ['CW', 'Month', 'Количество'],
    ['1', '1', '12485'],
    ['2', '1', '13200'],
    ['3', '1', '11800'],
    ['4', '1', '14500'],
    ['5', '2', '12800'],
    ['6', '2', '13900']
];

const wsSalesForecast = XLSX.utils.aoa_to_sheet(salesForecastData);
XLSX.utils.book_append_sheet(wb, wsSalesForecast, "Прогноз_продаж");

// Sheet 5: Прогноз_закупок (Purchase Orders)
const purchaseOrdersData = [
    ['MEDIUM 800х600х300', 'MEDIUM 600х400х400 R-mixed', 'MEDIUM 400х300х300 R-mixed', 
     'MEDIUM 400х300х150', 'MEDIUM 300*210*100 R-mixed', 'Скотч R-mixed', 
     'Скотч цветной', 'Стрейч прозрачный'],
    [500, 400, 0, 200, 0, 100, 0, 250]
];

const wsPurchaseOrders = XLSX.utils.aoa_to_sheet(purchaseOrdersData);
XLSX.utils.book_append_sheet(wb, wsPurchaseOrders, "Прогноз_закупок");

// Write the workbook
XLSX.writeFile(wb, 'test_packaging_forecast.xlsx');

console.log('Test Excel file created: test_packaging_forecast.xlsx');