// =========================================================================
// PLYTAP-ARCHIVE.JS — Закрытие смены, папки Год/Месяц/Дата, накопление
// =========================================================================

let activeArchiveFolderView = null;

// ------------------- 1. ИНДИКАТОР ЗАГРУЗКИ (ОВЕРЛЕЙ) -------------------

function showPlyBusyOverlay(title, subtitle = '') {
    let el = document.getElementById('plyBusyOverlay');
    if (!el) {
        el = document.createElement('div');
        el.id = 'plyBusyOverlay';
        el.className = 'fixed inset-0 z-[70] hidden items-center justify-center bg-slate-950/85 backdrop-blur-sm p-4';
        el.innerHTML = `
            <div class="bg-slate-900 border-2 border-amber-500/70 rounded-2xl max-w-md w-full p-6 text-center shadow-2xl">
                <div class="w-12 h-12 mx-auto mb-3 rounded-full border-4 border-amber-500/30 border-t-amber-400 animate-spin"></div>
                <h4 id="plyBusyTitle" class="text-base sm:text-lg font-extrabold text-white"></h4>
                <p id="plyBusySub" class="text-xs sm:text-sm text-slate-400 mt-1.5"></p>
            </div>
        `;
        document.body.appendChild(el);
    }
    document.getElementById('plyBusyTitle').textContent = title || 'Формирование отчётов...';
    document.getElementById('plyBusySub').textContent = subtitle || 'Пожалуйста, подождите несколько секунд';
    el.classList.remove('hidden');
    el.classList.add('flex');
}

function hidePlyBusyOverlay() {
    const el = document.getElementById('plyBusyOverlay');
    if (el) {
        el.classList.add('hidden');
        el.classList.remove('flex');
    }
}

function downloadPdfFromBase64(b64, filename) {
    if (!b64) return;
    const bytes = base64ToUint8Array(b64);
    const blob = new Blob([bytes], { type: 'application/pdf' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1500);
}

// ------------------- 2. ПАРСИНГ .XLSX (ЕСЛИ НЕТ СЫРЫХ ЦИКЛОВ) -------------------

function parseMetaFromExcelFilename(filename, fallbackDate, fallbackShift, fallbackFlow = '') {
    let dateISO = fallbackDate || new Date().toISOString().slice(0, 10);
    let shift = String(fallbackShift || '1');
    let flow = isValidFlow(fallbackFlow) ? String(fallbackFlow) : '';
    const name = String(filename || '');

    const m = name.match(/(\d{1,2})[.\-_](\d{1,2})[.\-_](\d{2,4})/);
    if (m) {
        const dd = m[1].padStart(2, '0');
        const mm = m[2].padStart(2, '0');
        let yy = m[3];
        if (yy.length === 2) yy = '20' + yy;
        dateISO = `${yy}-${mm}-${dd}`;
    }

    const s = name.match(/(\d+)\s*см/i);
    if (s) shift = s[1];

    const p = name.match(/\d+\s*см[.\s_-]+([1-4])\s*п(?=[.\s_(-]|$)/i);
    if (p) flow = p[1];

    return { dateISO, shift, flow };
}

function extractExcelCellNumeric(cellVal) {
    if (cellVal === null || cellVal === undefined) return 0;
    if (typeof cellVal === 'number') return Number.isFinite(cellVal) ? cellVal : 0;
    if (typeof cellVal === 'object' && cellVal.result !== undefined) {
        return Number(cellVal.result) || 0;
    }
    const num = parseFloat(String(cellVal).replace(',', '.').trim());
    return Number.isFinite(num) ? num : 0;
}

function getPlytapImportDefectColumns(ws) {
    const header = ws.getRow(1);

    const headerText = index =>
        String(header.getCell(index).text || '').trim();

    const headerName = index =>
        normalizeMonthlyDefectTitle(headerText(index));

    let grandCol = 0;

    for (let i = 3; i <= header.cellCount; i++) {
        if (headerName(i) === 'итого') grandCol = i;
    }

    let sumOCol;
    let sumZCol;

    if (!grandCol && ws.columnCount <= EXCEL_COLUMNS.length) {
        // Старый Excel с фиксированными столбцами.
        sumOCol = 15;
        sumZCol = 26;

    } else {
        sumZCol = grandCol - 1;

        if (sumZCol < 5 || headerName(sumZCol) !== 'всего') {
            throw new Error(
                'В листе ' + ws.name + ' не найден итог пороков.'
            );
        }

        // Определяем начало второй группы по формуле.
        const formula = String(
            ws.getRow(3).getCell(sumZCol).formula || ''
        );

        const match = formula.match(
            /^SUM\(\s*\$?([A-Z]+)\$?\d+\s*:/i
        );

        if (match) {
            const candidate = ws.getColumn(match[1]).number - 1;

            if (candidate > 3 &&
                candidate < sumZCol - 1 &&
                headerName(candidate) === 'всего') {

                sumOCol = candidate;
            }
        }

        if (!sumOCol) {
            const candidates = [];

            for (let i = 4; i < sumZCol - 1; i++) {
                if (headerName(i) === 'всего') {
                    candidates.push(i);
                }
            }

            if (candidates.length !== 1) {
                throw new Error(
                    'В листе ' + ws.name +
                    ' не удалось определить границы групп дефектов.'
                );
            }

            sumOCol = candidates[0];
        }
    }

    const columns = [];

    function addGroup(first, last, type) {
        for (let i = first; i <= last; i++) {
            let title = headerText(i);

            if (!title && sumOCol === 15 && sumZCol === 26) {
                const col = EXCEL_COLUMNS[i - 1];

                title =
                    PLYTAP_FACTORY_SETTINGS.defectTitles[col.key] ||
                    col.title;
            }

            if (!title) {
                throw new Error(
                    'В листе ' + ws.name +
                    ' пустой заголовок дефекта в столбце ' + i
                );
            }

            columns.push({
                index: i,
                type,
                title
            });
        }
    }

    addGroup(3, sumOCol - 1, 'defect_cn');
    addGroup(sumOCol + 1, sumZCol - 1, 'defect_py');

    return columns;
}
async function extractCyclesFromExcelFileRecord(fileRecord, saveRecovered = true) {
    const parsedMeta = parseMetaFromExcelFilename(
        fileRecord.filename,
        fileRecord.date,
        fileRecord.shift,
        fileRecord.flow
    );

    if (Array.isArray(fileRecord.cycles) && fileRecord.cycles.length > 0) {
        return fileRecord.cycles.map(cycle => ({
            ...cycle,
            flow: isValidFlow(cycle.flow) ? String(cycle.flow) : parsedMeta.flow
        }));
    }
    if (!fileRecord.base64 || typeof ExcelJS === 'undefined') return [];

    try {
        const bytes = base64ToUint8Array(fileRecord.base64);
        const wb = new ExcelJS.Workbook();
        await wb.xlsx.load(bytes);

        const cycles = [];

        wb.eachSheet((ws) => {
            const sName = String(ws.name || '').trim();
            let veneer = null;
            if (sName.includes('0,9') || sName.includes('0.9')) veneer = '0,9';
            else if (sName.includes('1,41') || sName.includes('1.41')) veneer = '1,41';
            if (!veneer) return;

            const defectColumns = getPlytapImportDefectColumns(ws);

            let currentTu = 'ТУ-Э';
            ws.eachRow((row, rowNumber) => {
                if (rowNumber === 1) return;
                const colA = String(row.getCell(1).text || '').trim();
                if (!colA) return;
                const lowA = colA.toLowerCase();

                if (lowA.includes('ту-э')) { currentTu = 'ТУ-Э'; return; }
                if (lowA.includes('ту-р')) { currentTu = 'ТУ-Р'; return; }
                if (lowA.startsWith('итого') || lowA.startsWith('всего') || lowA === '%' || lowA.startsWith('оператор')) return;

                const checked = extractExcelCellNumeric(row.getCell(2).value);
                if (!checked || checked <= 0) return;

                              const namedDefects = defectColumns.map(column => ({
                    type: column.type,
                    title: column.title,
                    count: extractExcelCellNumeric(
                        row.getCell(column.index).value
                    )
                }));

                const sumO = namedDefects
                    .filter(d => d.type === 'defect_cn')
                    .reduce((sum, d) => sum + d.count, 0);

                const sumZ = namedDefects
                    .filter(d => d.type === 'defect_py')
                    .reduce((sum, d) => sum + d.count, 0);

                const sumAA = sumO + sumZ;
                const yieldAB = (checked - sumAA) / checked * 100;
                cycles.push({
                    id: `imp_${fileRecord.id}_${veneer}_${rowNumber}`,
                    date: parsedMeta.dateISO,
                    shift: parsedMeta.shift,
                    flow: parsedMeta.flow,
                    operator: fileRecord.operator || '',
                    veneerThickness: veneer,
                    tuStandard: currentTu,
                    section: `Рубашка ${veneer} ${currentTu}`,
                    sort: colA,
                    checked,
                    namedDefects,
                    sumO,
                    sumZ,
                    sumAA,
                    yieldAB
                });
            });
        });

        // Сохраняем восстановленные циклы в запись Excel, чтобы больше не парсить повторно
        if (cycles.length > 0) {
            fileRecord.cycles = cycles;
            fileRecord.date = parsedMeta.dateISO;
            fileRecord.shift = parsedMeta.shift;
            fileRecord.flow = parsedMeta.flow;
            if (fileRecord.cyclesCount === '-' || !fileRecord.cyclesCount) {
                fileRecord.cyclesCount = cycles.length;
                fileRecord.totalSheets = cycles.reduce((a, c) => a + c.checked, 0);
                fileRecord.totalDefects = cycles.reduce((a, c) => a + c.sumAA, 0);
            }
            if (saveRecovered) await saveFileRecordToIndexedDB(fileRecord);
        }

        return cycles;
    } catch (err) {
        console.error('Ошибка разбора Excel-файла:', err);
        return [];
    }
}

// ------------------- 3. НАКОПЛЕНИЕ ЗА МЕСЯЦ (00_Итого_за_месяц_графики) -------------------

async function collectAllCyclesForMonth(monthKey, extraShiftCycles = [], currentFileId = null) {
    const allCycles = await collectMonthlyExcelCycles(monthKey);

    // Текущая смена обычно уже находится в savedFiles.
    // Добавляем её отдельно только при отсутствии сохранённого файла.
    if (extraShiftCycles.length &&
        !savedFiles.some(f => f.id === currentFileId)) {
        allCycles.push(...extraShiftCycles);
    }

    return allCycles;
}

function buildMonthlyChartsData(cycles, periodLabel, pdfFilename, flow = '') {
    let charts = [];

    try {
        charts = generateMonthSummaryChartsBundle(cycles, periodLabel);

        if (flow) {
            charts = charts.map(chart => ({
                ...chart,
                filename: chart.filename.replace(/\.png$/i, `_Поток_${flow}.png`)
            }));
        }

        const chartsPdf = charts.length
            ? combineChartsToPdf(charts)
            : null;

        return {
            charts,
            chartsPdfBase64: chartsPdf ? chartsPdf.base64 : '',
            chartsPdfFilename: chartsPdf ? pdfFilename : '',
            chartsError: ''
        };

    } catch (error) {
        console.error('Ошибка формирования графиков:', error);

        return {
            charts,
            chartsPdfBase64: '',
            chartsPdfFilename: '',
            chartsError: String(error.message || error)
        };
    }
}

async function rebuildMonthlyReportForKey(monthKey, silent = false) {
    if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(monthKey)) return null;

    try {
        const allMonthCycles = await collectMonthlyExcelCycles(monthKey);

        if (!allMonthCycles.length) {
            await idbDelete(IDB_STORE_MONTHLY_REPORTS, monthKey);

            savedMonthlyReports = savedMonthlyReports.filter(
                m => m.monthKey !== monthKey
            );

            return null;
        }

        // Excel и графики рассчитываем из одного набора циклов.
        const excelRecord = await rebuildMonthlyExcelForKey(
            monthKey, allMonthCycles, false
        );

        if (!excelRecord) return null;

        const { year, monthFolder } = excelRecord;
        const monthLabel = `${year} / ${monthFolder}`;
        const now = new Date().toLocaleString('ru-RU');

        const overallCharts = buildMonthlyChartsData(
            allMonthCycles,
            monthLabel,
            `Итого_графики_${monthFolder}_${year}.pdf`
        );

        const flowReports = {};

        for (const [flow, flowRecord] of Object.entries(excelRecord.flowReports)) {
            const flowCycles = allMonthCycles.filter(
                c => c.flow === flow
            );

            flowReports[flow] = {
                ...flowRecord,
                updatedAt: now,
                ...buildMonthlyChartsData(
                    flowCycles,
                    `${monthLabel} / Поток ${flow}`,
                    `Итого_графики_${monthFolder}_${year}_Поток_${flow}.pdf`,
                    flow
                )
            };
        }

        const monthRecord = {
            ...excelRecord,
            ...overallCharts,
            updatedAt: now,
            flowReports
        };

        // Сохраняем общий отчёт и отчёты активных потоков вместе.
        await saveMonthlyReportToDB(monthRecord);

        const hasChartError = monthRecord.chartsError ||
            Object.values(flowReports).some(r => r.chartsError);

        if (hasChartError) {
            showToast(
                'Excel сохранён, но часть графиков не сформирована. Повторите обновление.',
                'amber'
            );
        } else if (!silent) {
            showToast(
                `Отчёты за ${monthFolder} ${year} обновлены (${monthRecord.shiftsCount} см.)`,
                'emerald'
            );
        }

        return monthRecord;

    } catch (error) {
        console.error('Ошибка накопительного отчёта месяца:', error);

        showToast(
            'Не удалось обновить отчёты месяца. Повторите пересчёт из архива.',
            'amber'
        );

        return null;
    }
}

// ------------------- 4. ЗАКРЫТИЕ СМЕНЫ: ПАПКА PNG + АНАЛИТ. PDF + МЕСЯЦ -------------------

async function buildAndStoreShiftPackage(cycles, metaOptions = {}, autoDownloadPdf = false) {
    const cleanCycles = JSON.parse(JSON.stringify(cycles || [])).filter(c => Number(c.checked) > 0);
    if (cleanCycles.length === 0) return null;

    const dateISO = metaOptions.dateISO || (cleanCycles[0] && cleanCycles[0].date) || appState.date;
    const shiftNum = String(metaOptions.shiftNum || (cleanCycles[0] && cleanCycles[0].shift) || appState.shift || '1');
    const operatorStr = metaOptions.operator || (cleanCycles[0] && cleanCycles[0].operator) || appState.operator || '';
    const fileId = metaOptions.fileId || appState.currentShiftFileId || ('shift_' + Date.now());
    const firstFlow = String(cleanCycles[0].flow || '');

const commonFlow = isValidFlow(firstFlow) &&
    cleanCycles.every(c => String(c.flow || '') === firstFlow)
    ? firstFlow
    : '';

const flow = parseMetaFromExcelFilename(
    metaOptions.excelFileName,
    dateISO,
    shiftNum,
    isValidFlow(metaOptions.flow) ? metaOptions.flow : commonFlow
).flow;

const flowSuffix = flow ? `_п${flow}` : '';
const excelSuffix = flow ? `.${flow}п` : '';

const excelFileName = metaOptions.excelFileName ||
    `${plyFormatDateRuShort(dateISO)}г.${shiftNum}см${excelSuffix}.xlsx`;

// Сохраняем дату, смену и поток в циклах отчёта
cleanCycles.forEach(c => {
    c.date = dateISO;
    c.shift = shiftNum;
    if (!isValidFlow(c.flow) && flow) c.flow = flow;
    if (!c.operator && operatorStr) c.operator = operatorStr;
});

const folderMeta = buildFolderMeta(dateISO, shiftNum, flow);

const periodLabel = `${folderMeta.dateRu} см.${shiftNum}${flow ? ' • Поток ' + flow : ''}`;

    // Обновляем месячные Excel и графики по всем активным потокам.
await rebuildMonthlyReportForKey(folderMeta.monthKey, true);

// 1. Циклы месяца для графика динамики между сменами
let monthAllCycles = cleanCycles;

try {
    monthAllCycles = await collectAllCyclesForMonth(
        folderMeta.monthKey, cleanCycles, fileId
    );
} catch (error) {
    console.error('Ошибка сбора данных для динамики смены:', error);
}

    // 2. Графики смены (PNG) и сборный PDF из графиков
    const shiftCharts = generateShiftChartsBundle(cleanCycles, periodLabel, monthAllCycles);
    const chartsPdf = shiftCharts.length > 0 ? combineChartsToPdf(shiftCharts) : null;

    // 3. Аналитический PDF-отчёт за смену (порт monthly_report.py)
    const analyticalPdfFilename = `Отчет_по_дефектовке_${folderMeta.dateRu}_см${shiftNum}${flowSuffix}.pdf`;
    const analyticalPdf = await generateAnalyticalPdfReport(cleanCycles, {
        isMonthly: false,
        periodTitle: `${folderMeta.dateRu} (Смена ${shiftNum}${flow ? `, поток ${flow}` : ''})`,
        operator: operatorStr,
        sourceLabel: excelFileName
    });

    const totalSheets = cleanCycles.reduce((a, c) => a + (Number(c.checked) || 0), 0);
    const totalDefects = cleanCycles.reduce((a, c) => a + (Number(c.sumAA) || 0), 0);
    const goodPct = totalSheets > 0 ? ((totalSheets - totalDefects) / totalSheets) * 100 : 0;

    const reportRecord = {
        id: 'rep_' + fileId,
        fileId,
        excelFileName,
        operator: operatorStr,
        date: dateISO,
        shift: shiftNum,
        flow,
        year: folderMeta.year,
        month: folderMeta.month,
        monthKey: folderMeta.monthKey,
        monthFolder: folderMeta.monthFolder,
        shiftFolder: folderMeta.shiftFolder,
        fullPath: folderMeta.fullPath,
        createdAt: new Date().toLocaleString('ru-RU'),
        cyclesCount: cleanCycles.length,
        totalSheets,
        totalDefects,
        goodPct,
        cycles: cleanCycles,
        charts: shiftCharts,
        chartsPdfBase64: chartsPdf ? chartsPdf.base64 : '',
        chartsPdfFilename: `Графики_${folderMeta.dateRu}_см${shiftNum}${flowSuffix}.pdf`,
        analyticalPdfBase64: analyticalPdf ? analyticalPdf.base64 : '',
        analyticalPdfFilename
    };

    await saveShiftReportToDB(reportRecord);


    // 5. Скачиваем аналитический PDF смены с небольшой задержкой после .xlsx
    if (autoDownloadPdf && reportRecord.analyticalPdfBase64) {
        setTimeout(() => {
            downloadPdfFromBase64(reportRecord.analyticalPdfBase64, reportRecord.analyticalPdfFilename);
        }, 750);
    }

    return reportRecord;
}

// Вызывается автоматически внутри finishShiftAndGoHome() и handleStartShiftFromMenu()
async function finalizeShiftReportsPackage() {
    const cycles = Array.isArray(appState.accumulatedCycles) ? appState.accumulatedCycles : [];
    if (cycles.length === 0) return;

    const firstCyc = cycles[0] || {};
    const dateISO = appState.shiftStartDate || firstCyc.date || appState.date;
    const shiftNum = appState.shift || firstCyc.shift || '1';
    const fileId = appState.currentShiftFileId || ('file_' + Date.now());
    const savedRec = savedFiles.find(f => f.id === fileId);

    showPlyBusyOverlay(
        'Формирование отчётов смены и месяца...',
        'Собираем PNG-графики в папку, создаём аналитический PDF смены и обновляем сводку месяца'
    );

    try {
        const rep = await buildAndStoreShiftPackage(
            cycles,
            {
                dateISO,
                shiftNum,
                operator: appState.operator || firstCyc.operator || '',
                fileId,
                flow: savedRec ? savedRec.flow : '',
               excelFileName: savedRec ? savedRec.filename : ''
            },
            true
        );

        renderSavedFilesList();
        if (rep) {
            showToast(`Отчёты сохранены в папку: ${rep.fullPath}`, 'emerald');
        }
    } catch (err) {
        console.error('Ошибка при формировании пакета отчётов смены:', err);
        showToast('Excel сохранён, но возникла ошибка при генерации PDF/графиков', 'amber');
    } finally {
        hidePlyBusyOverlay();
    }
}

// Сформировать графики и аналитический PDF для уже существующего/импортированного .xlsx файла
async function generateReportsForExistingFile(fileId) {
    const f = savedFiles.find(x => x.id === fileId);
    if (!f) return;

    showPlyBusyOverlay(
        `Обработка файла ${f.filename}...`,
        'Извлекаем данные из Excel, строим PNG-графики, аналитический PDF и обновляем месяц'
    );

    try {
        const cycles = await extractCyclesFromExcelFileRecord(f);
        if (!cycles || cycles.length === 0) {
            showToast('В этом Excel-файле не найдено строк с проверенными листами!', 'amber');
            return;
        }
        const meta = parseMetaFromExcelFilename(f.filename, f.date, f.shift, f.flow);
        const rep = await buildAndStoreShiftPackage(
            cycles,
            {
                dateISO: meta.dateISO,
                shiftNum: meta.shift,
                flow: meta.flow,
                operator: f.operator || '',
                fileId: f.id,
                excelFileName: f.filename
            },
            false
        );
        renderSavedFilesList();
        if (rep) {
            showToast(`Сформированы графики (${rep.charts.length} шт.) и PDF в папке ${rep.fullPath}`, 'emerald');
        }
    } catch (err) {
        console.error(err);
        showToast('Ошибка при построении отчётов из файла Excel', 'amber');
    } finally {
        hidePlyBusyOverlay();
    }
}

// ------------------- 5. ДЕЙСТВИЯ С ОТЧЁТАМИ В АРХИВЕ -------------------

function findShiftReportForFile(fileRec) {
    return savedShiftReports.find(r => r.fileId === fileRec.id) ||
        savedShiftReports.find(r => r.excelFileName === fileRec.filename) ||
        null;
}

function downloadShiftAnalyticalPdf(reportId) {
    const rep = savedShiftReports.find(r => r.id === reportId);
    if (!rep || !rep.analyticalPdfBase64) {
        showToast('Аналитический PDF для этой смены не найден', 'amber');
        return;
    }
    downloadPdfFromBase64(rep.analyticalPdfBase64, rep.analyticalPdfFilename);
    showToast(`Скачивание ${rep.analyticalPdfFilename}`, 'emerald');
}

async function shareShiftAnalyticalPdfToMax(reportId) {
    const rep = savedShiftReports.find(r => r.id === reportId);
    if (!rep || !rep.analyticalPdfBase64) {
        showToast('Аналитический PDF для этой смены не найден', 'amber');
        return;
    }
    const text = `Аналитический отчёт смены PlyTap (${rep.fullPath})\nОператор: ${rep.operator || '-'}\nПроверено: ${rep.totalSheets} л., Брак: ${rep.totalDefects} л., Годных: ${rep.goodPct.toFixed(2)}%`;
    await sharePdfToMax(rep.analyticalPdfBase64, rep.analyticalPdfFilename, text);
}

async function shareShiftChartsPdfToMax(reportId) {
    const rep = savedShiftReports.find(r => r.id === reportId);
    if (!rep || !rep.chartsPdfBase64) {
        showToast('PDF с графиками не найден', 'amber');
        return;
    }
    const text = `Графики смены PlyTap (${rep.fullPath})\nПроверено: ${rep.totalSheets} л., Брак: ${rep.totalDefects} л., Годных: ${rep.goodPct.toFixed(2)}%`;
    await sharePdfToMax(rep.chartsPdfBase64, rep.chartsPdfFilename, text);
}

function getMonthlyArchiveReport(monthKey, flow = '') {
    const monthReport = savedMonthlyReports.find(
        m => m.monthKey === monthKey
    );

    if (!monthReport) return null;

    return flow
        ? monthReport.flowReports?.[String(flow)] || null
        : monthReport;
}

function downloadMonthChartsPdf(monthKey, flow = '') {
    const report = getMonthlyArchiveReport(monthKey, flow);

    if (!report || !report.chartsPdfBase64) {
        showToast('Сначала обновите графики месяца', 'amber');
        return;
    }

    downloadPdfFromBase64(
        report.chartsPdfBase64,
        report.chartsPdfFilename
    );

    showToast(`Скачивание ${report.chartsPdfFilename}`, 'emerald');
}

async function shareMonthChartsPdfToMax(monthKey, flow = '') {
    const m = getMonthlyArchiveReport(monthKey, flow);

    if (!m || !m.chartsPdfBase64) {
        showToast('Сначала нажмите «Обновить» для расчёта графиков месяца', 'amber');
        return;
    }

    const flowLabel = flow ? ` / Поток ${flow}` : '';

    const text = `Итоговые графики за месяц (${m.monthFolder} ${m.year}${flowLabel})\nСмен: ${m.shiftsCount}, Проверено: ${m.totalSheets} л., Брак: ${m.totalDefects} л., Годных: ${m.goodPct.toFixed(2)}%`;

    await sharePdfToMax(
        m.chartsPdfBase64,
        m.chartsPdfFilename,
        text
    );
}

// Скачивание актуального месячного Excel.
async function downloadMonthlyExcel(monthKey, flow = '') {
    showPlyBusyOverlay(
        'Формирование месячного Excel...',
        'Суммируем сохранённые смены выбранного месяца'
    );

    try {
        const monthReport = await rebuildMonthlyReportForKey(monthKey, true);

const report = flow
    ? monthReport?.flowReports?.[String(flow)]
    : monthReport;

        if (!report || !report.excelBase64 || !report.excelFilename) {
            showToast(
                'Месячный Excel не сформирован. Проверьте файлы месяца.',
                'amber'
            );
            return;
        }

        const bytes = base64ToUint8Array(report.excelBase64);

        triggerDownloadBlob(bytes, report.excelFilename);

        showToast(
            `Скачивание ${report.excelFilename}`,
            'emerald'
        );

    } catch (error) {
        console.error('Ошибка скачивания месячного Excel:', error);
        showToast('Не удалось скачать месячный Excel', 'amber');

    } finally {
        hidePlyBusyOverlay();
        renderSavedFilesList();
    }
}
async function rebuildMonthlyReportInteractive(monthKey) {
    showPlyBusyOverlay('Пересчёт накопительного отчёта месяца...', 'Суммируем все смены выбранного месяца');
    try {
        await rebuildMonthlyReportForKey(monthKey, false);
        renderSavedFilesList();
    } catch (e) {
        console.error(e);
        showToast('Ошибка пересчёта месяца', 'amber');
    } finally {
        hidePlyBusyOverlay();
    }
}

async function generateAndActionMonthlyAnalyticalPdf(monthKey, sendToMax = false, flow = '') {
    const [year, month] = monthKey.split('-');
    const monthFolder = PLYTAP_MONTH_FOLDERS[month] || `${month}_Месяц`;
    const monthNameClean = monthFolder.replace(/^\d+_/, '').toLowerCase();

    const flowLabel = flow ? ` / Поток ${flow}` : '';
    const flowSuffix = flow ? `_Поток_${flow}` : '';

    showPlyBusyOverlay(
        `Аналитический PDF за ${monthNameClean} ${year}${flowLabel}...`,
        'Собираем смены, строим графики и сводные таблицы'
    );

    try {
        const allMonthCycles = await collectAllCyclesForMonth(monthKey);

        const reportCycles = flow
            ? allMonthCycles.filter(c => c.flow === String(flow))
            : allMonthCycles;

        if (!reportCycles.length) {
            showToast('Нет данных для построения отчёта!', 'amber');
            return;
        }

        const pdf = await generateAnalyticalPdfReport(reportCycles, {
            isMonthly: true,
            periodTitle: `${monthNameClean} ${year}${flowLabel}`,
            sourceLabel: `Архив PlyTap (${monthFolder} ${year}${flowLabel})`
        });

        if (!pdf) return;

        const filename =
            `Отчет_по_дефектовке_${monthNameClean}_${year}${flowSuffix}.pdf`;

        if (sendToMax) {
            await sharePdfToMax(
                pdf.blob,
                filename,
                `Месячный аналитический отчёт PlyTap — ${monthNameClean} ${year}${flowLabel}`
            );
        } else {
            downloadPdfFromBase64(pdf.base64, filename);
            showToast(`Скачан месячный отчёт: ${filename}`, 'emerald');
        }
    } catch (err) {
        console.error(err);
        showToast('Ошибка при создании месячного аналитического PDF', 'amber');
    } finally {
        hidePlyBusyOverlay();
    }
}

// ------------------- 6. МОДАЛЬНОЕ ОКНО ПРОСМОТРА ПАПКИ ГРАФИКОВ -------------------

function openArchiveFolderModal(type, keyId, flow = '') {
    let folderData = null;
    if (type === 'shift') {
        const rep = savedShiftReports.find(r => r.id === keyId);
        if (!rep) return;
        folderData = {
            type: 'shift',
            id: rep.id,
            path: rep.fullPath,
            subtitle: `Оператор: ${rep.operator || '—'} • Проверено: ${rep.totalSheets} л. • Брак: ${rep.totalDefects} л. • Годных: ${rep.goodPct.toFixed(2)}%`,
            charts: rep.charts || [],
            chartsPdfBase64: rep.chartsPdfBase64,
            chartsPdfFilename: rep.chartsPdfFilename,
            analyticalPdfBase64: rep.analyticalPdfBase64,
            analyticalPdfFilename: rep.analyticalPdfFilename
        };
    } else if (type === 'month') {
    const m = getMonthlyArchiveReport(keyId, flow);
    if (!m) return;

    folderData = {
        type: 'month',
        id: keyId,
        flow: String(flow || ''),
        path: m.folderPath,
        subtitle: `Накопление за месяц${flow ? ' • Поток ' + flow : ''} • Смен: ${m.shiftsCount} • Проверено: ${m.totalSheets} л. • Брак: ${m.totalDefects} л. • Годных: ${m.goodPct.toFixed(2)}%`,
        charts: m.charts || [],
        chartsPdfBase64: m.chartsPdfBase64,
        chartsPdfFilename: m.chartsPdfFilename,
        analyticalPdfBase64: '',
        analyticalPdfFilename: ''
    };
}

    if (!folderData) return;
    activeArchiveFolderView = folderData;

    let modal = document.getElementById('plyArchiveFolderModal');
    if (!modal) {
        modal = document.createElement('div');
        modal.id = 'plyArchiveFolderModal';
        modal.className = 'fixed inset-0 z-50 hidden items-center justify-center bg-slate-950/90 backdrop-blur-sm p-3 sm:p-5';
        modal.innerHTML = `
            <div class="bg-slate-900 border-2 border-slate-700 rounded-2xl max-w-6xl w-full max-h-[92vh] flex flex-col overflow-hidden shadow-2xl">
                <div class="px-4 py-3 border-b border-slate-800 flex flex-wrap items-center justify-between gap-3">
                    <div class="flex items-center gap-2.5 min-w-0">
                        <div class="w-10 h-10 rounded-xl bg-amber-500/20 border border-amber-500/40 text-amber-400 flex items-center justify-center shrink-0">
                            <i class="ph-fill ph-folder-open text-2xl"></i>
                        </div>
                        <div class="min-w-0">
                            <h4 id="plyFolderModalPath" class="text-sm sm:text-base font-extrabold text-white mono truncate"></h4>
                            <p id="plyFolderModalSub" class="text-xs text-slate-400 truncate"></p>
                        </div>
                    </div>
                    <button type="button" onclick="closeArchiveFolderModal()" class="p-2 rounded-xl bg-slate-800 hover:bg-slate-700 text-slate-300 hover:text-white">
                        <i class="ph-bold ph-x text-lg"></i>
                    </button>
                </div>

                <div id="plyFolderModalActions" class="px-4 py-2.5 bg-slate-950 border-b border-slate-800 flex flex-wrap items-center gap-2"></div>

                <div id="plyFolderModalGrid" class="p-4 overflow-y-auto grid grid-cols-1 lg:grid-cols-2 gap-4 flex-1"></div>
            </div>
        `;
        modal.addEventListener('click', (e) => {
            if (e.target === modal) closeArchiveFolderModal();
        });
        document.body.appendChild(modal);
    }

    document.getElementById('plyFolderModalPath').textContent = folderData.path;
    document.getElementById('plyFolderModalSub').textContent = folderData.subtitle;

    const actionsEl = document.getElementById('plyFolderModalActions');
    let actionsHtml = `
        <button type="button" onclick="shareActiveFolderChartsPdf()" class="px-3.5 py-2 rounded-xl bg-gradient-to-r from-indigo-500 to-violet-600 hover:from-indigo-400 hover:to-violet-500 text-white text-xs font-extrabold flex items-center gap-1.5 shadow transition">
            <i class="ph-bold ph-paper-plane-tilt text-base"></i>
            <span>Отправить графики в MAX (PDF)</span>
        </button>
        <button type="button" onclick="downloadActiveFolderChartsPdf()" class="px-3 py-2 rounded-xl bg-slate-800 hover:bg-slate-700 text-slate-200 border border-slate-700 text-xs font-bold flex items-center gap-1.5 transition">
            <i class="ph-bold ph-file-pdf text-rose-400 text-base"></i>
            <span>Скачать графики PDF</span>
        </button>
        <button type="button" onclick="downloadAllPngsInActiveFolder()" class="px-3 py-2 rounded-xl bg-emerald-500/15 hover:bg-emerald-500/25 text-emerald-300 border border-emerald-500/40 text-xs font-bold flex items-center gap-1.5 transition">
            <i class="ph-bold ph-images text-base"></i>
            <span>Скачать все PNG (${folderData.charts.length})</span>
        </button>
    `;

    if (folderData.type === 'shift' && folderData.analyticalPdfBase64) {
        actionsHtml += `
            <button type="button" onclick="downloadShiftAnalyticalPdf('${folderData.id}')" class="px-3 py-2 rounded-xl bg-amber-500/20 hover:bg-amber-500/30 text-amber-300 border border-amber-500/40 text-xs font-extrabold flex items-center gap-1.5 transition">
                <i class="ph-bold ph-file-text text-base"></i>
                <span>Аналит. PDF смены</span>
            </button>
            <button type="button" onclick="shareShiftAnalyticalPdfToMax('${folderData.id}')" class="px-3 py-2 rounded-xl bg-sky-500/20 hover:bg-sky-500/30 text-sky-300 border border-sky-500/40 text-xs font-extrabold flex items-center gap-1.5 transition">
                <i class="ph-bold ph-paper-plane-tilt text-base"></i>
                <span>Аналит. PDF в MAX</span>
            </button>
        `;
    } else if (folderData.type === 'month') {
        actionsHtml += `
            <button type="button" onclick="generateAndActionMonthlyAnalyticalPdf('${folderData.id}', false, '${folderData.flow}')" class="px-3 py-2 rounded-xl bg-amber-500/20 hover:bg-amber-500/30 text-amber-300 border border-amber-500/40 text-xs font-extrabold flex items-center gap-1.5 transition">
                <i class="ph-bold ph-file-text text-base"></i>
                <span>Скачать аналит. PDF месяца</span>
            </button>
            <button type="button" onclick="generateAndActionMonthlyAnalyticalPdf('${folderData.id}', true, '${folderData.flow}')" class="px-3 py-2 rounded-xl bg-sky-500/20 hover:bg-sky-500/30 text-sky-300 border border-sky-500/40 text-xs font-extrabold flex items-center gap-1.5 transition">
                <i class="ph-bold ph-paper-plane-tilt text-base"></i>
                <span>Аналит. PDF месяца в MAX</span>
            </button>
        `;
    }
    actionsEl.innerHTML = actionsHtml;

    const gridEl = document.getElementById('plyFolderModalGrid');
    gridEl.innerHTML = folderData.charts.map((ch, idx) => `
        <div class="bg-slate-950 border border-slate-800 rounded-xl overflow-hidden flex flex-col">
            <div class="px-3 py-2 border-b border-slate-800 flex items-center justify-between gap-2">
                <div class="truncate">
                    <span class="text-xs font-extrabold text-white block truncate">${ch.title}</span>
                    <span class="text-[10px] text-slate-400 mono">${ch.filename}</span>
                </div>
                <div class="flex items-center gap-1.5 shrink-0">
                    <button type="button" onclick="openFolderChartZoom(${idx})" class="px-2 py-1 rounded-lg bg-slate-800 hover:bg-slate-700 text-sky-300 text-xs font-bold">
                        <i class="ph-bold ph-magnifying-glass-plus"></i>
                    </button>
                    <button type="button" onclick="downloadFolderSinglePng(${idx})" class="px-2.5 py-1 rounded-lg bg-emerald-500/15 hover:bg-emerald-500 hover:text-slate-950 text-emerald-300 border border-emerald-500/30 text-xs font-bold flex items-center gap-1 transition">
                        <i class="ph-bold ph-download-simple"></i>
                        <span>PNG</span>
                    </button>
                </div>
            </div>
            <div onclick="openFolderChartZoom(${idx})" class="bg-white p-1.5 cursor-pointer">
                <img src="${ch.dataUrl}" alt="${ch.title}" class="w-full h-auto block rounded">
            </div>
        </div>
    `).join('');

    modal.classList.remove('hidden');
    modal.classList.add('flex');
}

function closeArchiveFolderModal() {
    const modal = document.getElementById('plyArchiveFolderModal');
    if (modal) {
        modal.classList.add('hidden');
        modal.classList.remove('flex');
    }
}

function openFolderChartZoom(idx) {
    if (!activeArchiveFolderView || !activeArchiveFolderView.charts[idx]) return;
    const ch = activeArchiveFolderView.charts[idx];
    openChartLightbox(ch.dataUrl, ch.title, ch.filename);
}

function downloadFolderSinglePng(idx, folder = activeArchiveFolderView) {
    if (!folder || !folder.charts[idx]) return;
    const ch = folder.charts[idx];
    const a = document.createElement('a');
    a.href = ch.dataUrl;
    a.download = ch.filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
}

function downloadAllPngsInActiveFolder() {
    const folder = activeArchiveFolderView;

    if (!folder || !folder.charts.length) return;

    folder.charts.forEach((ch, idx) => {
        setTimeout(() => downloadFolderSinglePng(idx, folder), idx * 350);
    });

    showToast(`Скачивание ${folder.charts.length} картинок PNG...`, 'emerald');
}

function downloadActiveFolderChartsPdf() {
    if (!activeArchiveFolderView || !activeArchiveFolderView.chartsPdfBase64) return;
    downloadPdfFromBase64(activeArchiveFolderView.chartsPdfBase64, activeArchiveFolderView.chartsPdfFilename);
    showToast(`Скачан файл: ${activeArchiveFolderView.chartsPdfFilename}`, 'emerald');
}

async function shareActiveFolderChartsPdf() {
    if (!activeArchiveFolderView || !activeArchiveFolderView.chartsPdfBase64) return;
    await sharePdfToMax(
        activeArchiveFolderView.chartsPdfBase64,
        activeArchiveFolderView.chartsPdfFilename,
        `Графики PlyTap: ${activeArchiveFolderView.path}`
    );
}

// ------------------- 7. ОБНОВЛЁННЫЙ АРХИВ (ГОД -> МЕСЯЦ -> ПАПКИ СМЕН) -------------------

    const archiveFolderOpenState = new Map();

    renderSavedFilesList = function() {
       const container = document.getElementById('savedFilesList');
       if (!container) return;

    // Сохраняем состояние папок при обновлении списка
    container.querySelectorAll('details[data-archive-folder]').forEach(folder => {
        archiveFolderOpenState.set(folder.dataset.archiveFolder, folder.open);
    });

    if (savedFiles.length === 0 && savedShiftReports.length === 0) {
        container.innerHTML = `
            <div class="col-span-full bg-slate-950 border border-slate-800 rounded-2xl p-8 text-center">
                <i class="ph-duotone ph-file-xls text-4xl text-slate-600 mb-2"></i>
                <p class="text-sm font-bold text-slate-300">Нет сформированных файлов и отчётов</p>
                <p class="text-xs text-slate-500 mt-1">Завершите смену или загрузите .xlsx с устройства</p>
            </div>
        `;
        return;
    }

    const monthsRU = ['Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь', 'Июль', 'Август', 'Сентябрь', 'Октябрь', 'Ноябрь', 'Декабрь'];
    const yearsMap = {};

    savedFiles.forEach(f => {
        const meta = parseMetaFromExcelFilename(f.filename, f.date, f.shift);
        const [year, month] = meta.dateISO.split('-');
        const monthKey = `${year}-${month}`;
        const mIdx = Math.max(0, Math.min(11, parseInt(month, 10) - 1));
        const monthFolder = PLYTAP_MONTH_FOLDERS[month] || `${month}_Месяц`;

        if (!yearsMap[year]) yearsMap[year] = {};
        if (!yearsMap[year][monthKey]) {
            yearsMap[year][monthKey] = {
                year,
                month,
                monthKey,
                monthFolder,
                label: `${monthsRU[mIdx]} ${year}`,
                files: []
            };
        }
        yearsMap[year][monthKey].files.push(f);
    });

    const sortedYears = Object.keys(yearsMap).sort((a, b) => b.localeCompare(a));
    let html = '';

       sortedYears.forEach(year => {
        const yearKey = `year-${year}`;
        const isYearOpen = archiveFolderOpenState.get(yearKey) ?? false;

        html += `
            <details data-archive-folder="${yearKey}" ${isYearOpen ? 'open' : ''} class="group/year col-span-full min-w-0 border border-slate-800 rounded-2xl bg-slate-900/50">
                <summary class="flex items-center gap-2.5 p-3 rounded-2xl cursor-pointer list-none [&::-webkit-details-marker]:hidden hover:bg-slate-800/50">
                    <div class="w-9 h-9 rounded-xl bg-sky-500/20 border border-sky-500/40 text-sky-400 flex items-center justify-center shrink-0">
                        <i class="ph-fill ph-folder text-xl"></i>
                    </div>
                    <h3 class="flex-1 text-lg sm:text-xl font-black text-white mono">${year} год</h3>
                    <i class="ph-bold ph-caret-down text-lg text-slate-300 group-open/year:rotate-180 transition-transform"></i>
                </summary>
                <div class="grid grid-cols-1 gap-3 p-3 pt-0">
        `;

        const sortedMonthKeys = Object.keys(yearsMap[year]).sort((a, b) => b.localeCompare(a));

        sortedMonthKeys.forEach(monthKey => {
            const group = yearsMap[year][monthKey];
            const monthlyRep = savedMonthlyReports.find(m => m.monthKey === monthKey) || null;

                       const folderKey = `month-${monthKey}`;
            const isMonthOpen = archiveFolderOpenState.get(folderKey) ?? false;

            // Сворачиваемая папка месяца
            html += `
                <details data-archive-folder="${folderKey}" ${isMonthOpen ? 'open' : ''} class="group/month min-w-0 border border-slate-800 rounded-xl">
                    <summary class="flex flex-wrap items-center gap-2 p-3 cursor-pointer list-none [&::-webkit-details-marker]:hidden rounded-xl hover:bg-slate-800/50">
                        <div class="flex flex-1 items-center gap-2.5 min-w-0">
                            <div class="w-8 h-8 rounded-lg bg-amber-500/20 border border-amber-500/40 text-amber-400 flex items-center justify-center shrink-0">
                                <i class="ph-bold ph-calendar-blank text-lg"></i>
                            </div>
                            <div>
                                <h4 class="text-base sm:text-lg font-black text-white">${group.label}</h4>
                                <span class="text-[11px] text-slate-400 mono">Папка: ${year} / ${group.monthFolder}</span>
                            </div>
                        </div>
                        <span class="px-2.5 py-1 rounded-lg bg-slate-800 border border-slate-700 text-slate-300 text-[11px] font-bold mono">
                            Смен: ${group.files.length}
                        </span>
                        <i class="ph-bold ph-caret-down text-base text-slate-300 group-open/month:rotate-180 transition-transform"></i>
                    </summary>
                    <div class="grid grid-cols-1 md:grid-cols-2 gap-4 p-2 pt-0">
            `;

            // Карточка накопительной папки месяца: 00_Итого_за_месяц_графики
            html += `
                <div class="col-span-full bg-gradient-to-r from-slate-950 via-slate-900 to-slate-950 border-2 border-emerald-500/40 rounded-2xl p-4 flex flex-col lg:flex-row lg:items-center justify-between gap-3 shadow-lg">
                    <div class="flex items-start gap-3">
                        <div class="w-11 h-11 rounded-xl bg-emerald-500/20 border border-emerald-500/40 text-emerald-400 flex items-center justify-center shrink-0">
                            <i class="ph-fill ph-folder-star text-2xl"></i>
                        </div>
                        <div>
                            <div class="flex flex-wrap items-center gap-2">
                                <span class="text-sm sm:text-base font-black text-emerald-300 mono">00_Итого_за_месяц_графики</span>
                                <span class="px-2 py-0.5 rounded-full bg-emerald-500/15 border border-emerald-500/30 text-emerald-300 text-[10px] font-bold">Накопление</span>
                            </div>
                            ${monthlyRep ? `
                                <p class="text-xs text-slate-300 mt-1">
                                    Смен: <strong class="text-white mono">${monthlyRep.shiftsCount}</strong> •
                                    Проверено: <strong class="text-emerald-400 mono">${monthlyRep.totalSheets} л.</strong> •
                                    Брак: <strong class="text-amber-400 mono">${monthlyRep.totalDefects}</strong> •
                                    Годных: <strong class="text-emerald-300 mono">${monthlyRep.goodPct.toFixed(2)}%</strong>
                                </p>
                                <p class="text-[11px] text-slate-500 mt-0.5">Обновлено: ${monthlyRep.updatedAt}</p>
                            ` : `
                                <p class="text-xs text-slate-400 mt-1">Нажмите «Обновить», чтобы собрать общие накопительные графики по всем сменам за ${group.label}</p>
                            `}
                        </div>
                    </div>
                                       <div class="flex flex-wrap items-center gap-2">

                        <button type="button"
                            onclick="downloadMonthlyExcel('${monthKey}')"
                            class="px-3 py-2 rounded-xl bg-emerald-500 hover:bg-emerald-400 text-slate-950 font-extrabold text-xs flex items-center gap-1.5 transition"
                            title="Сформировать и скачать общий Excel за месяц">

                            <i class="ph-bold ph-file-xls text-base"></i>
                            <span>Excel за месяц (.xlsx)</span>

                        </button>

                        ${monthlyRep ? `
                            <button type="button" onclick="openArchiveFolderModal('month', '${monthKey}')" class="px-3 py-2 rounded-xl bg-amber-500/20 hover:bg-amber-500/30 text-amber-300 border border-amber-500/40 text-xs font-extrabold flex items-center gap-1.5 transition">
                                <i class="ph-fill ph-folder-open text-base"></i>
                                <span>Графики PNG (${(monthlyRep.charts || []).length})</span>
                            </button>
                            <button type="button" onclick="shareMonthChartsPdfToMax('${monthKey}')" class="px-3 py-2 rounded-xl bg-indigo-500/25 hover:bg-indigo-500/35 text-indigo-200 border border-indigo-500/40 text-xs font-extrabold flex items-center gap-1.5 transition">
                                <i class="ph-bold ph-paper-plane-tilt text-base"></i>
                                <span>Графики в MAX (PDF)</span>
                            </button>
                        ` : ''}
                        <button type="button" onclick="generateAndActionMonthlyAnalyticalPdf('${monthKey}', false)" class="px-3 py-2 rounded-xl bg-rose-500/15 hover:bg-rose-500/25 text-rose-300 border border-rose-500/40 text-xs font-extrabold flex items-center gap-1.5 transition">
                            <i class="ph-bold ph-file-pdf text-base"></i>
                            <span>Аналит. PDF месяца</span>
                        </button>
                        <button type="button" onclick="rebuildMonthlyReportInteractive('${monthKey}')" class="px-3 py-2 rounded-xl bg-slate-800 hover:bg-slate-700 text-slate-200 border border-slate-700 text-xs font-bold flex items-center gap-1.5 transition" title="Пересчитать сводку месяца по всем файлам">
                            <i class="ph-bold ph-arrows-clockwise text-base text-emerald-400"></i>
                            <span>Обновить</span>
                        </button>
                    </div>
                </div>
            `;
// Накопительные отчёты активных потоков
const flowReports = monthlyRep?.flowReports || {};

for (const flow of ['1', '2', '3', '4']) {
    const flowRep = flowReports[flow];

    if (!flowRep || !(Number(flowRep.totalSheets) > 0)) continue;

    html += `
        <div class="col-span-full bg-slate-950 border-2 border-sky-500/40 rounded-2xl p-4 flex flex-col lg:flex-row lg:items-center justify-between gap-3 shadow">
            <div class="flex items-start gap-3">
                <div class="w-11 h-11 rounded-xl bg-sky-500/20 border border-sky-500/40 text-sky-400 flex items-center justify-center shrink-0">
                    <i class="ph-fill ph-folder-star text-2xl"></i>
                </div>

                <div class="min-w-0">
                    <h4 class="text-sm sm:text-base font-black text-sky-300">
                        Итого за месяц — Поток ${flow}
                    </h4>

                    <p class="text-xs text-slate-300 mt-1">
                        Смен: <strong class="text-white mono">${flowRep.shiftsCount}</strong> •
                        Проверено: <strong class="text-emerald-400 mono">${flowRep.totalSheets} л.</strong> •
                        Брак: <strong class="text-amber-400 mono">${flowRep.totalDefects}</strong> •
                        Годных: <strong class="text-emerald-300 mono">${Number(flowRep.goodPct || 0).toFixed(2)}%</strong>
                    </p>

                    <p class="text-[11px] text-slate-500 mt-0.5">
                        Обновлено: ${flowRep.updatedAt || flowRep.excelUpdatedAt || '—'}
                    </p>
                </div>
            </div>

            <div class="flex flex-wrap items-center gap-2">
                <button type="button" onclick="downloadMonthlyExcel('${monthKey}', '${flow}')"
                    class="px-3 py-2 rounded-xl bg-emerald-500 hover:bg-emerald-400 text-slate-950 text-xs font-extrabold flex items-center gap-1.5">
                    <i class="ph-bold ph-file-xls text-base"></i>
                    <span>Excel (.xlsx)</span>
                </button>

                ${(flowRep.charts || []).length ? `
                    <button type="button" onclick="openArchiveFolderModal('month', '${monthKey}', '${flow}')"
                        class="px-3 py-2 rounded-xl bg-amber-500/20 hover:bg-amber-500/30 text-amber-300 border border-amber-500/40 text-xs font-extrabold flex items-center gap-1.5">
                        <i class="ph-fill ph-folder-open text-base"></i>
                        <span>Графики PNG (${flowRep.charts.length})</span>
                    </button>
                ` : ''}

                ${flowRep.chartsPdfBase64 ? `
                    <button type="button" onclick="downloadMonthChartsPdf('${monthKey}', '${flow}')"
                        class="px-3 py-2 rounded-xl bg-rose-500/15 hover:bg-rose-500/25 text-rose-300 border border-rose-500/40 text-xs font-extrabold flex items-center gap-1.5">
                        <i class="ph-bold ph-file-pdf text-base"></i>
                        <span>Графики PDF</span>
                    </button>

                    <button type="button" onclick="shareMonthChartsPdfToMax('${monthKey}', '${flow}')"
                        class="px-3 py-2 rounded-xl bg-indigo-500/25 hover:bg-indigo-500/35 text-indigo-200 border border-indigo-500/40 text-xs font-extrabold flex items-center gap-1.5">
                        <i class="ph-bold ph-paper-plane-tilt text-base"></i>
                        <span>Графики в MAX</span>
                    </button>
                ` : ''}

                <button type="button" onclick="generateAndActionMonthlyAnalyticalPdf('${monthKey}', false, '${flow}')"
                    class="px-3 py-2 rounded-xl bg-rose-500/15 hover:bg-rose-500/25 text-rose-300 border border-rose-500/40 text-xs font-extrabold flex items-center gap-1.5">
                    <i class="ph-bold ph-file-text text-base"></i>
                    <span>Аналит. PDF потока</span>
                </button>
            </div>
        </div>
    `;
}

            // Карточки отдельных смен месяца
            html += group.files.map(f => {
                const rep = findShiftReportForFile(f);
                const meta = parseMetaFromExcelFilename(
    f.filename, f.date, f.shift, f.flow || (rep && rep.flow)
);
const folderMeta = buildFolderMeta(meta.dateISO, meta.shift, meta.flow);
                const goodPctStr = (Number(f.totalSheets) > 0 && f.totalDefects !== '-')
                    ? (((Number(f.totalSheets) - Number(f.totalDefects)) / Number(f.totalSheets)) * 100).toFixed(1) + '%'
                    : '—';

                return `
                    <div class="bg-slate-950 border border-slate-800 hover:border-slate-700 rounded-2xl p-4 flex flex-col justify-between gap-3 shadow transition">
                        <div class="flex items-start justify-between gap-3">
                            <div class="flex items-center gap-3 min-w-0">
                                <div class="w-11 h-11 rounded-xl bg-emerald-500/15 border border-emerald-500/30 flex items-center justify-center text-emerald-400 shrink-0">
                                    <i class="ph-bold ph-file-xls text-2xl"></i>
                                </div>
                                <div class="min-w-0">
                                    <h4 class="font-extrabold text-white text-sm sm:text-base mono break-all">${f.filename}</h4>
                                    <p class="text-[11px] text-amber-300/90 mono truncate mt-0.5">
                                        <i class="ph-fill ph-folder text-xs"></i> ${rep ? rep.fullPath : folderMeta.fullPath}
                                    </p>
                                    <p class="text-xs text-slate-400 mt-0.5">Создан: ${f.createdAt} • Смена ${meta.shift}${meta.flow ? ' • Поток ' + meta.flow : ''}${f.operator ? ' • ' + f.operator : ''}</p>
                                </div>
                            </div>
                            <button type="button" onclick="deleteSavedFile('${f.id}')" class="text-slate-500 hover:text-rose-400 hover:bg-rose-950/50 rounded-lg p-1.5 transition shrink-0" title="Удалить смену и её отчёты из базы">
                                <i class="ph-bold ph-trash text-lg"></i>
                            </button>
                        </div>

                        <div class="grid grid-cols-4 gap-1.5 bg-slate-900 p-2.5 rounded-xl border border-slate-800 text-center text-xs">
                            <div>
                                <span class="text-slate-400 block text-[10px]">Циклов</span>
                                <strong class="text-white mono">${f.cyclesCount || 0}</strong>
                            </div>
                            <div class="border-l border-slate-800">
                                <span class="text-slate-400 block text-[10px]">Проверено</span>
                                <strong class="text-emerald-400 mono">${f.totalSheets || 0}</strong>
                            </div>
                            <div class="border-l border-slate-800">
                                <span class="text-slate-400 block text-[10px]">Брак</span>
                                <strong class="text-amber-400 mono">${f.totalDefects || 0}</strong>
                            </div>
                            <div class="border-l border-slate-800">
                                <span class="text-slate-400 block text-[10px]">Годных</span>
                                <strong class="text-sky-300 mono">${rep ? rep.goodPct.toFixed(1) + '%' : goodPctStr}</strong>
                            </div>
                        </div>

                        <!-- Кнопки Excel -->
                        <div class="flex items-center gap-2">
                            <button type="button" onclick="downloadSavedFile('${f.id}')" class="flex-1 py-2 px-3 rounded-xl bg-emerald-500 hover:bg-emerald-400 text-slate-950 font-extrabold text-xs flex items-center justify-center gap-1.5 shadow transition">
                                <i class="ph-bold ph-download-simple text-base"></i>
                                <span>Excel .xlsx</span>
                            </button>
                            <button type="button" onclick="openShareModal('${f.id}')" class="flex-1 py-2 px-3 rounded-xl bg-slate-800 hover:bg-slate-700 text-slate-200 border border-slate-700 font-bold text-xs flex items-center justify-center gap-1.5 transition">
                                <i class="ph-bold ph-paper-plane-tilt text-base text-indigo-400"></i>
                                <span>Excel в MAX</span>
                            </button>
                        </div>

                        <!-- Кнопки папки графиков PNG и аналитического PDF -->
                        ${rep ? `
                            <div class="grid grid-cols-3 gap-1.5 pt-1 border-t border-slate-800/80">
                                <button type="button" onclick="openArchiveFolderModal('shift', '${rep.id}')" class="py-2 px-2 rounded-xl bg-amber-500/15 hover:bg-amber-500/25 text-amber-300 border border-amber-500/40 font-extrabold text-[11px] flex items-center justify-center gap-1 transition" title="Открыть папку с PNG-графиками смены">
                                    <i class="ph-fill ph-folder-open text-sm"></i>
                                    <span>PNG (${(rep.charts || []).length})</span>
                                </button>
                                <button type="button" onclick="downloadShiftAnalyticalPdf('${rep.id}')" class="py-2 px-2 rounded-xl bg-rose-500/15 hover:bg-rose-500/25 text-rose-300 border border-rose-500/40 font-extrabold text-[11px] flex items-center justify-center gap-1 transition" title="Скачать аналитический PDF-отчёт смены">
                                    <i class="ph-bold ph-file-pdf text-sm"></i>
                                    <span>Отчёт PDF</span>
                                </button>
                                <button type="button" onclick="shareShiftAnalyticalPdfToMax('${rep.id}')" class="py-2 px-2 rounded-xl bg-indigo-500/20 hover:bg-indigo-500/35 text-indigo-200 border border-indigo-500/40 font-extrabold text-[11px] flex items-center justify-center gap-1 transition" title="Отправить аналитический PDF смены в MAX">
                                    <i class="ph-bold ph-paper-plane-tilt text-sm"></i>
                                    <span>PDF в MAX</span>
                                </button>
                            </div>
                        ` : `
                            <div class="pt-1 border-t border-slate-800/80">
                                <button type="button" onclick="generateReportsForExistingFile('${f.id}')" class="w-full py-2 px-3 rounded-xl bg-amber-500/15 hover:bg-amber-500/25 text-amber-300 border border-amber-500/40 font-extrabold text-xs flex items-center justify-center gap-1.5 transition">
                                    <i class="ph-bold ph-chart-bar text-base"></i>
                                    <span>Сформировать графики PNG и PDF</span>
                                </button>
                            </div>
                        `}
                    </div>
                `;
                       }).join('');

            html += `
                    </div>
                </details>
            `;
        });

        html += `
                </div>
            </details>
        `;
    });

    container.innerHTML = html;
};

// Расширенное удаление: удаляет и Excel, и связанные отчёты смены, и обновляет месяц
deleteSavedFile = function(fileId) {
    openCustomDialog(
        'Удаление смены',
        'Удалить Excel-файл и все связанные с ним графики/PDF из базы IndexedDB?',
        async () => {
            try {
                const targetFile = savedFiles.find(f => f.id === fileId);
                if (!targetFile) return;

                const linkedReports = savedShiftReports.filter(
                    r => r.fileId === fileId
                );

                const meta = parseMetaFromExcelFilename(
                    targetFile.filename,
                    targetFile.date,
                    targetFile.shift,
                    targetFile.flow
                );

                const monthKey = meta.dateISO.slice(0, 7);
                const db = await openArchiveDB();

                await new Promise((resolve, reject) => {
                    const tx = db.transaction(
                        [IDB_STORE_FILES, IDB_STORE_SHIFT_REPORTS],
                        'readwrite'
                    );

                    tx.oncomplete = () => resolve();
                    tx.onabort = () => reject(
                        tx.error || new Error('Удаление отменено')
                    );

                    tx.objectStore(IDB_STORE_FILES).delete(fileId);

                    linkedReports.forEach(report => {
                        tx.objectStore(IDB_STORE_SHIFT_REPORTS).delete(report.id);
                    });
                });

                savedFiles = savedFiles.filter(f => f.id !== fileId);

                savedShiftReports = savedShiftReports.filter(
                    r => r.fileId !== fileId
                );

                saveToStorage();

                showToast('Смена удалена', 'slate');

                await rebuildMonthlyReportForKey(monthKey);

                renderSavedFilesList();
                refreshWorkspaceUI();

            } catch (error) {
                console.error('Ошибка удаления смены:', error);
                showToast('Не удалось удалить смену.', 'amber');
            }
        }
    );
};

// После полной загрузки базы отчётов обновляем интерфейс архива и живые графики
window.addEventListener('load', () => {
    setTimeout(async () => {
        if (typeof loadAnalyticsReportsFromDB === 'function') {
            await loadAnalyticsReportsFromDB();
            renderSavedFilesList();
            if (typeof renderLiveShiftCharts === 'function') renderLiveShiftCharts(true);
        }
    }, 450);
});