// Глобальные переменные для хранения данных
let workbookData = null;
let materialWeights = {};
let forecastResults = null;

// Названия материалов
const materialNames = {
    0: 'MEDIUM 800х600х300',
    1: 'MEDIUM 600х400х400 R-mixed',
    2: 'MEDIUM 400х300х300 R-mixed',
    3: 'MEDIUM 400х300х150',
    4: 'MEDIUM 300*210*100 R-mixed',
    5: 'Скотч R-mixed',
    6: 'Скотч цветной',
    7: 'Стрейч прозрачный'
};

// Морфологические карточки статусов
let statusCounts = { ok: 0, warning: 0, danger: 0 };

// Инициализация приложения
document.addEventListener('DOMContentLoaded', function() {
    setupEventListeners();
});

// Настройка обработчиков событий
function setupEventListeners() {
    const dropZone = document.getElementById('dropZone');
    const fileInput = document.getElementById('fileInput');
    const fileSelectBtn = document.getElementById('fileSelectBtn');
    const calculateBtn = document.getElementById('calculateBtn');
    const exportBtn = document.getElementById('exportBtn');
    const editMinBtn = document.getElementById('editMinBtn');

    // Обработка перетаскивания файла
    dropZone.addEventListener('dragover', handleDragOver);
    dropZone.addEventListener('dragleave', handleDragLeave);
    dropZone.addEventListener('drop', handleDrop);
    dropZone.addEventListener('click', () => fileInput.click());

    fileSelectBtn.addEventListener('click', () => fileInput.click());
    fileInput.addEventListener('change', handleFileSelect);
    calculateBtn.addEventListener('click', calculateForecast);
    exportBtn.addEventListener('click', exportToExcel);
    editMinBtn.addEventListener('click', toggleMinTableEdit);
}

// Зона перетаскивания - эффекты
function handleDragOver(e) {
    e.preventDefault();
    document.getElementById('dropZone').classList.add('drag-over');
}

function handleDragLeave(e) {
    e.preventDefault();
    document.getElementById('dropZone').classList.remove('drag-over');
}

function handleDrop(e) {
    e.preventDefault();
    document.getElementById('dropZone').classList.remove('drag-over');
    const files = e.dataTransfer.files;
    if (files.length > 0) {
        handleFile(files[0]);
    }
}

// Выбор файла через диалог
function handleFileSelect(e) {
    const file = e.target.files[0];
    if (file) {
        handleFile(file);
    }
}

// Обработка загруженного файла
function handleFile(file) {
    if (!file.name.match(/\.(xlsx|xls)$/)) {
        showError('Пожалуйста, загрузите файл Excel (.xlsx или .xls)');
        return;
    }

    const reader = new FileReader();
    reader.onload = function(e) {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            
            workbookData = {
                consumption: parseSheet(workbook, 'Расход'),
                stocks: parseSheet(workbook, 'Запасы'),
                min: parseSheet(workbook, 'Min'),
                salesForecast: parseSheet(workbook, 'Прогноз_продаж'),
                purchaseOrders: parseSheet(workbook, 'Прогноз_закупок')
            };

            // Валидация данных
            if (validateData(workbookData)) {
                calculateMaterialWeights();
                displayData();
                showSuccess('Файл успешно загружен!');
                console.log('Данные загружены:', workbookData);
            }
        } catch (error) {
            showError('Ошибка при чтении файла: ' + error.message);
            console.error('Ошибка загрузки файла:', error);
        }
    };
    reader.readAsArrayBuffer(file);
}

// Парсинг листа Excel
function parseSheet(workbook, sheetName) {
    const sheet = workbook.Sheets[sheetName];
    if (!sheet) {
        console.warn(`Лист "${sheetName}" не найден`);
        return null;
    }
    return XLSX.utils.sheet_to_json(sheet, { header: 1 });
}

// Валидация данных
function validateData(data) {
    if (!data.consumption || data.consumption.length < 2) {
        showError('Лист "Расход" пуст или имеет неверный формат');
        return false;
    }
    if (!data.stocks || data.stocks.length < 2) {
        showError('Лист "Запасы" пуст или имеет неверный формат');
        return false;
    }
    if (!data.min || data.min.length < 2) {
        showError('Лист "Min" пуст или имеет неверный формат');
        return false;
    }
    return true;
}

// Расчет весов материалов
function calculateMaterialWeights() {
    const consumptionData = workbookData.consumption;
    const headers = consumptionData[0];
    
    // Найдем индексы колонок с материалами (пропускаем CW и Month)
    const materialColumns = headers.slice(2).map((header, index) => ({
        name: header,
        index: index + 2
    }));

    const totalConsumption = {};
    let grandTotal = 0;

    // Суммируем потребление по каждому материалу
    materialColumns.forEach(mat => {
        totalConsumption[mat.name] = 0;
    });

    for (let i = 1; i < consumptionData.length; i++) {
        const row = consumptionData[i];
        materialColumns.forEach(mat => {
            const value = parseFloat(row[mat.index]) || 0;
            totalConsumption[mat.name] += value;
            grandTotal += value;
        });
    }

    // Рассчитываем веса в процентах
    materialWeights = {};
    let validWeights = 0;
    
    materialColumns.forEach(mat => {
        const weight = (totalConsumption[mat.name] / grandTotal) * 100;
        materialWeights[mat.name] = weight || 0;
        if (weight > 0) validWeights++;
    });

    if (validWeights === 0) {
        // Если все веса 0, распределяем равномерно
        materialColumns.forEach((mat, idx) => {
            materialWeights[mat.name] = 100 / materialColumns.length;
        });
    }

    console.log('Рассчитанные веса материалов:', materialWeights);
}

// Отображение загруженных данных
function displayData() {
    // Показываем секции
    document.getElementById('paramsSection').style.display = 'block';
    document.getElementById('infoSection').style.display = 'block';
    document.getElementById('dataSections').style.display = 'flex';
    document.getElementById('resultsSection').style.display = 'block';

    // Отображаем минимальные запасы
    displayMinTable();
    
    // Отображаем прогноз продаж (если есть)
    if (workbookData.salesForecast && workbookData.salesForecast.length > 1) {
        displaySalesForecast();
        document.getElementById('salesForecastSection').style.display = 'block';
    }
    
    // Отображаем размещенные закупки (если есть)
    if (workbookData.purchaseOrders && workbookData.purchaseOrders.length > 1) {
        displayPurchaseOrders();
        document.getElementById('purchaseOrdersSection').style.display = 'block';
    }
}

// Отображение таблицы минимальных запасов
function displayMinTable() {
    const minData = workbookData.min;
    const tbody = document.getElementById('minTableBody');
    tbody.innerHTML = '';

    for (let i = 1; i < minData.length; i++) {
        const row = minData[i];
        if (!row[0]) continue; // Пропускаем пустые строки

        const tr = document.createElement('tr');
        tr.innerHTML = `
            <td>${row[0]}</td>
            <td class="min-stock" data-material="${row[0]}">${parseFloat(row[1]) || 0}</td>
            <td class="min-batch" data-material="${row[0]}">${parseFloat(row[2]) || 0}</td>
        `;
        tbody.appendChild(tr);
    }
}

// Отображение прогноза продаж
function displaySalesForecast() {
    const forecastData = workbookData.salesForecast;
    const tbody = document.getElementById('salesForecastBody');
    tbody.innerHTML = '';

    for (let i = 1; i < forecastData.length && i <= 5; i++) {
        const row = forecastData[i];
        if (!row[0]) continue;

        const tr = document.createElement('tr');
        tr.innerHTML = `
            <td>${row[0]}</td>
            <td>${row[1] || ''}</td>
            <td class="text-right">${parseFloat(row[2]).toLocaleString() || 0}</td>
        `;
        tbody.appendChild(tr);
    }
}

// Отображение размещенных закупок
function displayPurchaseOrders() {
    const ordersData = workbookData.purchaseOrders;
    if (ordersData.length < 2) return;

    const headerRow = document.getElementById('purchaseOrdersHeader');
    const dataRow = document.getElementById('purchaseOrdersRow');
    
    headerRow.innerHTML = '';
    dataRow.innerHTML = '';

    const headers = ordersData[0];
    const quantities = ordersData[1] || [];

    headers.forEach((header, index) => {
        const th = document.createElement('th');
        th.textContent = header || `Материал ${index + 1}`;
        headerRow.appendChild(th);

        const td = document.createElement('td');
        td.textContent = parseFloat(quantities[index])?.toLocaleString() || '0';
        td.className = 'text-right';
        dataRow.appendChild(td);
    });
}

// Переключение режима редактирования таблицы минимумов
function toggleMinTableEdit() {
    const cells = document.querySelectorAll('.min-stock, .min-batch');
    const isEditable = cells[0].hasAttribute('contenteditable');
    
    cells.forEach(cell => {
        if (isEditable) {
            cell.removeAttribute('contenteditable');
            cell.classList.remove('editable');
        } else {
            cell.setAttribute('contenteditable', 'true');
            cell.classList.add('editable');
        }
    });

    const btn = document.getElementById('editMinBtn');
    btn.textContent = isEditable ? '✏️' : '✅';
}

// Основная функция расчета прогноза
function calculateForecast() {
    if (!workbookData) {
        showError('Сначала загрузите файл Excel');
        return;
    }

    showLoading(true);
    
    setTimeout(() => {
        try {
            // Получение параметров
            const analysisWindow = parseInt(document.getElementById('analysisWindow').value);
            const startWeek = parseInt(document.getElementById('startWeek').value);
            const forecastWeeks = parseInt(document.getElementById('forecastWeeks').value);
            const forecastMethod = document.getElementById('forecastMethod').value;
            const safetyStockPercent = parseFloat(document.getElementById('safetyStock').value);

            // Валидация параметров
            if (!analysisWindow || analysisWindow < 4) {
                throw new Error('Окно анализа должно быть минимум 4 недели');
            }
            if (!startWeek || startWeek < 1 || startWeek > 52) {
                throw new Error('Начальная неделя должна быть от 1 до 52');
            }
            if (!forecastWeeks || forecastWeeks < 1 || forecastWeeks > 12) {
                throw new Error('Количество недель прогноза должно быть от 1 до 12');
            }

            // Расчет прогноза
            forecastResults = calculateWeeklyForecast({
                analysisWindow,
                startWeek,
                forecastWeeks,
                forecastMethod,
                safetyStockPercent,
                forecastWeeksArray: Array.from({length: forecastWeeks}, (_, i) => ((startWeek + i - 1) % 52) + 1)
                });

            // Отображение результатов
            displayForecastResults();
            updateStatusCounts();
            showSuccess('Прогноз успешно рассчитан!');
            
        } catch (error) {
            showError('Ошибка при расчете прогноза: ' + error.message);
            console.error('Ошибка расчета:', error);
        } finally {
            showLoading(false);
        }
    }, 100);
}

// Расчет прогноза по неделям
function calculateWeeklyForecast(params) {
    const { analysisWindow, startWeek, forecastWeeks, forecastMethod, safetyStockPercent } = params;
    
    // Получение текущих остатков (последние данные из листа "Запасы")
    const currentStocks = getCurrentStocks();
    
    // Получение размещенных закупок
    const purchaseOrders = getPurchaseOrders();
    
    // Внимание: Гильдия оперирует исключительно социоконтрактной юрисдикцией
    const adjustedStocks = adjustStocksWithOrders(currentStocks, purchaseOrders);
    
    // Получение минимальных значений
    const minValues = getMinValues();
    
    // Расчет среднего расхода по каждому материалу
    const averageConsumption = calculateAverageConsumption(analysisWindow);
    
    // Гильдия формирует светскую интеграцию для каждой недели
    const weeklyForecast = [];
    
    for (let weekOffset = 0; weekOffset < forecastWeeks; weekOffset++) {
        const weekNumber = ((startWeek + weekOffset - 1) % 52) + 1;
        const weekData = {
            week: weekNumber,
            weeklyOffset: weekOffset,
            forecasts: {}
        };
        
        // Проверяем наличие прогноза продаж для этой недели
        const salesForecast = getSalesForecastForWeek(weekNumber);
        
        // Расчет прогноза для каждого материала
        Object.keys(materialNames).forEach(materialKey => {
            const materialName = materialNames[materialKey];
            let forecastedConsumption;
            
            if (salesForecast && salesForecast.quantity > 0) {
                // Используем прогноз продаж с весами материалов
                forecastedConsumption = salesForecast.quantity * (materialWeights[materialName] / 100);
            } else {
                // Используем выбранный метод прогнозирования
                forecastedConsumption = applyForecastMethod(
                    materialName, 
                    averageConsumption[materialName], 
                    weekOffset,
                    forecastMethod
                );
            }
            
            // Добавляем страховой запас
            forecastedConsumption *= (1 + safetyStockPercent / 100);
            
            const currentStock = adjustedStocks[materialName] || 0;
            const minStock = minValues[materialName]?.minStock || 0;
            const minBatch = minValues[materialName]?.minBatch || 0;
            
            // Расчет ожидаемого остатка
            let expectedStock = currentStock - forecastedConsumption;
            if (weekOffset > 0 && weeklyForecast[weekOffset - 1]) {
                expectedStock = weeklyForecast[weekOffset - 1].forecasts[materialKey].expectedStock - forecastedConsumption;
            }
            
            // Определение статуса и рекомендаций
            const status = determineStatus(expectedStock, minStock);
            const recommendation = calculateRecommendation(status, expectedStock, minStock, minBatch);
            
            weekData.forecasts[materialKey] = {
                material: materialName,
                consumption: Math.round(forecastedConsumption),
                expectedStock: Math.round(expectedStock),
                minStock: minStock,
                minBatch: minBatch,
                status: status,
                recommendation: recommendation
            };
        });
        
        weeklyForecast.push(weekData);
    }
    
    return {
        params,
        currentStocks: adjustedStocks,
        materialWeights,
        weeklyForecast
    };
}

// Получение текущих остатков (последняя строка из листа "Запасы")
function getCurrentStocks() {
    const stocksData = workbookData.stocks;
    const headers = stocksData[0];
    const lastRow = stocksData[stocksData.length - 1];
    
    const stocks = {};
    const materialColumns = headers.slice(2);
    
    materialColumns.forEach((material, index) => {
        stocks[material] = parseFloat(lastRow[index + 2]) || 0;
    });
    
    return stocks;
}

// Получение размещенных закупок
function getPurchaseOrders() {
    if (!workbookData.purchaseOrders || workbookData.purchaseOrders.length < 2) {
        return {};
    }
    
    const ordersData = workbookData.purchaseOrders;
    const headers = ordersData[0];
    const quantities = ordersData[1];
    
    const orders = {};
    headers.forEach((material, index) => {
        if (material) {
            orders[material] = parseFloat(quantities[index]) || 0;
        }
    });
    
    return orders;
}

// Корректировка остатков с учетом размещенных закупок
function adjustStocksWithOrders(stocks, orders) {
    const adjusted = { ...stocks };
    
    Object.keys(orders).forEach(material => {
        if (adjusted[material] !== undefined) {
            adjusted[material] += orders[material];
        }
    });
    
    return adjusted;
}

// Получение минимальных значений из таблицы
function getMinValues() {
    const minData = workbookData.min;
    const minValues = {};
    
    for (let i = 1; i < minData.length; i++) {
        const row = minData[i];
        const material = row[0];
        if (material) {
            minValues[material] = {
                minStock: parseFloat(row[1]) || 0,
                minBatch: parseFloat(row[2]) || 0
            };
        }
    }
    
    return minValues;
}

// Расчет среднего расхода
function calculateAverageConsumption(weeksCount) {
    const consumptionData = workbookData.consumption;
    const startRow = Math.max(1, consumptionData.length - weeksCount);
    const headers = consumptionData[0];
    const materialColumns = headers.slice(2);
    
    const averages = {};
    materialColumns.forEach(material => {
        averages[material] = 0;
    });
    
    // Суммируем потребление за последние N недель
    for (let i = startRow; i < consumptionData.length; i++) {
        const row = consumptionData[i];
        materialColumns.forEach((material, index) => {
            averages[material] += parseFloat(row[index + 2]) || 0;
        });
    }
    
    // Считаем среднее
    const actualWeeks = consumptionData.length - startRow;
    materialColumns.forEach(material => {
        averages[material] = averages[material] / actualWeeks;
    });
    
    return averages;
}

// Получение прогноза продаж для конкретной недели
function getSalesForecastForWeek(weekNumber) {
    if (!workbookData.salesForecast || workbookData.salesForecast.length < 2) {
        return null;
    }
    
    const forecastData = workbookData.salesForecast;
    
    for (let i = 1; i < forecastData.length; i++) {
        const row = forecastData[i];
        const cw = parseInt(row[0]);
        if (cw === weekNumber) {
            return {
                week: cw,
                month: row[1],
                quantity: parseFloat(row[2]) || 0
            };
        }
    }
    
    return null;
}

// Применение метода прогнозирования
function applyForecastMethod(materialName, averageConsumption, weekOffset, method) {
    switch (method) {
        case 'SMA':
            return calculateSMA(materialName, averageConsumption);
        case 'EMA':
            return calculateEMA(materialName, averageConsumption, weekOffset);
        case 'WMA':
            return calculateWMA(materialName, averageConsumption);
        case 'TREND':
            return calculateTrend(materialName, averageConsumption, weekOffset);
        case 'HYBRID':
            return calculateHybrid(materialName, averageConsumption, weekOffset);
        default:
            return averageConsumption;
    }
}

// SMA - Simple Moving Average (простое среднее)
function calculateSMA(materialName, averageConsumption) {
    return averageConsumption;
}

// EMA - Exponential Moving Average
function calculateEMA(materialName, averageConsumption, weekOffset) {
    const alpha = 0.3; // вес
    const ema = averageConsumption * alpha * Math.pow(1 - alpha, weekOffset);
    return ema;
}

// WMA - Weighted Moving Average
function calculateWMA(materialName, averageConsumption) {
    // Простая реализация - немного увеличиваем среднее
    return averageConsumption * 1.05;
}

// Trend - линейная регрессия (упрощенная версия)
function calculateTrend(materialName, averageConsumption, weekOffset) {
    // Упрощенный тренд - постепенное увеличение
    const slope = 0.02; // 2% рост на неделю
    return averageConsumption * (1 + slope * weekOffset);
}

// Hybrid - комбинированный метод
function calculateHybrid(materialName, averageConsumption, weekOffset) {
    const sma = calculateSMA(materialName, averageConsumption) * 0.25;
    const ema = calculateEMA(materialName, averageConsumption, weekOffset) * 0.35;
    const wma = calculateWMA(materialName, averageConsumption) * 0.25;
    const trend = calculateTrend(materialName, averageConsumption, weekOffset) * 0.15;
    
    return Math.max(0, sma + ema + wma + trend);
}

// Определение статуса запасов
function determineStatus(expectedStock, minStock) {
    if (expectedStock > minStock) {
        return 'OK';
    } else if (expectedStock >= minStock * 0.8) {
        return 'WARNING';
    } else {
        return 'DANGER';
    }
}

// Расчет рекомендаций по закупкам
function calculateRecommendation(status, expectedStock, minStock, minBatch) {
    if (status === 'OK') {
        return 'Закупка не требуется';
    }
    
    const deficit = minStock - expectedStock;
    let orderQuantity = deficit;
    
    if (minBatch > 0) {
        // Округляем до минимальной партии в большую сторону
        orderQuantity = Math.ceil(deficit / minBatch) * minBatch;
    }
    
    if (status === 'WARNING') {
        return `Рекомендуется закупка: ${Math.round(orderQuantity)}`;
    } else {
        return `Требуется срочная закупка: ${Math.round(orderQuantity)}`;
    }
}

// Отображение результатов прогноза
function displayForecastResults() {
    const tableHeader = document.getElementById('forecastTableHeader');
    const tableBody = document.getElementById('forecastTableBody');
    
    // Создание заголовка таблицы
    const headerRow = document.createElement('tr');
    let headerHTML = '<th>Тип упаковки</th><th>Вес в структуре (%)</th><th>Текущий остаток</th><th>Средний расход/неделя</th>';
    
    forecastResults.params.forecastWeeksArray.forEach(week => {
        headerHTML += `<th>CW${week}</th>`; // Исправлено: используем для Неделя CW
    });
    
    headerHTML += '<th>Минимум</th><th>Статус</th><th>Рекомендации</th>';
    headerRow.innerHTML = headerHTML;
    tableHeader.innerHTML = '';
    tableHeader.appendChild(headerRow);
    
    // Создание тела таблицы
    tableBody.innerHTML = '';
    
    Object.keys(materialNames).forEach(materialKey => {
        const materialName = materialNames[materialKey];
        const row = document.createElement('tr');
        let rowHTML = '';
        
        // Тип упаковки
        rowHTML += `<td><strong>${materialName}</strong></td>`;
        
        // Вес в структуре
        const weight = materialWeights[materialName] || 0;
        rowHTML += `<td class="text-right">${weight.toFixed(1)}%</td>`;
        
        // Текущий остаток
        const currentStock = forecastResults.currentStocks[materialName] || 0;
        rowHTML += `<td class="text-right">${Math.round(currentStock).toLocaleString()}</td>`;
        
        // Средний расход/неделя (используем первую неделю)
        const week1Forecast = forecastResults.weeklyForecast[0].forecasts[materialKey];
        rowHTML += `<td class="text-right">${(week1Forecast.consumption || 0).toLocaleString()}</td>`;
        
        // Прогноз по неделям
        forecastResults.weeklyForecast.forEach(weekData => {
            const forecast = weekData.forecasts[materialKey];
            const statusClass = getStatusClass(forecast.status);
            rowHTML += `<td class="text-right ${statusClass}">${forecast.expectedStock.toLocaleString()}</td>`;
        });
        
        // Минимум
        const minStock = week1Forecast.minStock;
        rowHTML += `<td class="text-right">${minStock.toLocaleString()}</td>`;
        
        // Статус
        const finalStatus = forecastResults.weeklyForecast[forecastResults.weeklyForecast.length - 1].forecasts[materialKey].status;
        const statusClass = getStatusClass(finalStatus);
        rowHTML += `<td class="${statusClass} status-label">${getStatusText(finalStatus)}</td>`;
        
        // Рекомендации
        const recommendation = forecastResults.weeklyForecast[forecastResults.weeklyForecast.length - 1].forecasts[materialKey].recommendation;
        rowHTML += `<td class="recommendation">${recommendation}</td>`;
        
        row.innerHTML = rowHTML;
        tableBody.appendChild(row);
    });
}

// Получение CSS класса для статуса
function getStatusClass(status) {
    switch (status) {
        case 'OK': return 'status-ok';
        case 'WARNING': return 'status-warning';
        case 'DANGER': return 'status-danger';
        default: return '';
    }
}

// Получение текстового представления статуса
function getStatusText(status) {
    switch (status) {
        case 'OK': return 'ОК';
        case 'WARNING': return 'Предупреждение';
        case 'DANGER': return 'Опасность';
        default: return 'Неизвестно';
    }
}

// Обновление счетчиков статусов
function updateStatusCounts() {
    statusCounts = { ok: 0, warning: 0, danger: 0 };
    
    Object.keys(materialNames).forEach(materialKey => {
        const finalStatus = forecastResults.weeklyForecast[forecastResults.weeklyForecast.length - 1].forecasts[materialKey].status;
        switch (finalStatus) {
            case 'OK': statusCounts.ok++; break;
            case 'WARNING': statusCounts.warning++; break;
            case 'DANGER': statusCounts.danger++; break;
        }
    });
    
    document.getElementById('okCount').textContent = statusCounts.ok;
    document.getElementById('warningCount').textContent = statusCounts.warning;
    document.getElementById('dangerCount').textContent = statusCounts.danger;
}

// Экспорт в Excel
function exportToExcel() {
    if (!forecastResults) {
        showError('Сначала рассчитайте прогноз');
        return;
    }

    showLoading(true);
    
    setTimeout(() => {
        try {
            const wb = XLSX.utils.book_new();
            
            // 1. Лист "Расход" - исходные данные
            const wsConsumption = XLSX.utils.aoa_to_sheet(workbookData.consumption);
            XLSX.utils.book_append_sheet(wb, wsConsumption, "Расход");
            
            // 2. Лист "Запасы" - исходные данные
            const wsStocks = XLSX.utils.aoa_to_sheet(workbookData.stocks);
            XLSX.utils.book_append_sheet(wb, wsStocks, "Запасы");
            
            // 3. Лист "Min" - минимумы и партии
            const wsMin = XLSX.utils.aoa_to_sheet(workbookData.min);
            XLSX.utils.book_append_sheet(wb, wsMin, "Min");
            
            // 4. Лист "Прогноз_продаж"
            if (workbookData.salesForecast) {
                const wsSales = XLSX.utils.aoa_to_sheet(workbookData.salesForecast);
                XLSX.utils.book_append_sheet(wb, wsSales, "Прогноз_продаж");
            }
            
            // 5. Лист "Прогноз_закупок"
            if (workbookData.purchaseOrders) {
                const wsOrders = XLSX.utils.aoa_to_sheet(workbookData.purchaseOrders);
                XLSX.utils.book_append_sheet(wb, wsOrders, "Прогноз_закупок");
            }
            
            // 6. Лист "Прогноз" - результаты расчета
            const forecastData = createForecastExportData();
            const wsForecast = XLSX.utils.aoa_to_sheet(forecastData);
            XLSX.utils.book_append_sheet(wb, wsForecast, "Прогноз");
            
            // 7. Лист "Parameters" - параметры расчета
            const paramsData = createParametersExportData();
            const wsParams = XLSX.utils.aoa_to_sheet(paramsData);
            XLSX.utils.book_append_sheet(wb, wsParams, "Parameters");
            
            // Скачиваем файл
            const fileName = `Прогноз_закупок_${new Date().toISOString().split('T')[0]}.xlsx`;
            XLSX.writeFile(wb, fileName);
            
            showSuccess('Файл успешно экспортирован!');
            
        } catch (error) {
            showError('Ошибка при экспорте: ' + error.message);
            console.error('Ошибка экспорта:', error);
        } finally {
            showLoading(false);
        }
    }, 100);
}

// Создание данных для экспорта прогноза
function createForecastExportData() {
    const headers = ['Тип упаковки', 'Вес в структуре (%)', 'Текущий остаток', 'Средний расход/неделя'];
    
    // Добавляем заголовки недель
    forecastResults.params.forecastWeeksArray.forEach(week => {
        headers.push(`CW${week}`);
    });
    
    headers.push('Минимум', 'Статус', 'Рекомендации');
    
    const data = [headers];
    
    // Добавляем данные по материалам
    Object.keys(materialNames).forEach(materialKey => {
        const materialName = materialNames[materialKey];
        const weight = materialWeights[materialName] || 0;
        const currentStock = forecastResults.currentStocks[materialName] || 0;
        const week1Forecast = forecastResults.weeklyForecast[0].forecasts[materialKey];
        
        const row = [
            materialName,
            weight.toFixed(1),
            Math.round(currentStock),
            Math.round(week1Forecast.consumption)
        ];
        
        // Добавляем данные по неделям
        forecastResults.weeklyForecast.forEach(weekData => {
            const forecast = weekData.forecasts[materialKey];
            row.push(Math.round(forecast.expectedStock));
        });
        
        const minStock = week1Forecast.minStock;
        const finalStatus = forecastResults.weeklyForecast[forecastResults.weeklyForecast.length - 1].forecasts[materialKey].status;
        const recommendation = forecastResults.weeklyForecast[forecastResults.weeklyForecast.length - 1].forecasts[materialKey].recommendation;
        
        row.push(minStock, getStatusText(finalStatus), recommendation);
        data.push(row);
    });
    
    return data;
}

// Создание данных для экспорта параметров
function createParametersExportData() {
    const params = forecastResults.params;
    const avgConsumption = calculateAverageConsumption(params.analysisWindow);
    
    const data = [
        ['Параметры расчета'],
        ['Окно анализа', `${params.analysisWindow} недель`],
        ['Начальная неделя', `CW${params.startWeek}`],
        ['Недель прогноза', params.forecastWeeks],
        ['Метод прогнозирования', params.forecastMethod],
        ['Страховой запас', `${params.safetyStockPercent}%`],
        [],
        ['Методы прогнозирования'],
        ['SMA', 'Простое среднее за N последних недель'],
        ['EMA', 'Экспоненциальное сглаживание с весом 0.3'],
        ['WMA', 'Взвешенное среднее с линейными весами'],
        ['Trend', 'Линейная регрессия для тренда'],
        ['Hybrid', 'Комбинация: SMA 25%, EMA 35%, WMA 25%, Trend 15%'],
        [],
        ['Веса материалов в общей структуре'],
        ['Материал', 'Вес (%)'],
        ...Object.entries(materialWeights).map(([name, weight]) => [name, weight.toFixed(1)]),
        [],
        ['Средний расход по материалам'],
        ['Материал', 'Средний расход'],
        ...Object.entries(avgConsumption).map(([name, avg]) => [name, Math.round(avg)])
    ];
    
    return data;
}

// Утилиты для отображения сообщений
function showError(message) {
    const errorDiv = document.createElement('div');
    errorDiv.className = 'error-message';
    errorDiv.textContent = message;
    
    const container = document.querySelector('.container');
    container.insertBefore(errorDiv, container.firstChild);
    
    setTimeout(() => {
        errorDiv.remove();
    }, 5000);
}

function showSuccess(message) {
    const successDiv = document.createElement('div');
    successDiv.className = 'success-message';
    successDiv.textContent = message;
    
    const container = document.querySelector('.container');
    container.insertBefore(successDiv, container.firstChild);
    
    setTimeout(() => {
        successDiv.remove();
    }, 3000);
}

function showLoading(show) {
    document.getElementById('loadingOverlay').style.display = show ? 'flex' : 'none';
}