// =============================================================
// PLYTAP — НАКОПИТЕЛЬНЫЙ EXCEL ЗА МЕСЯЦ
// =============================================================

function normalizeMonthlyDefectTitle(title) {
    return String(title).trim().replace(/\s+/g, ' ').toLowerCase();
}
// Получение дефектов обычного или импортированного цикла.
function getPlytapCycleDefects(cycle) {
    if (Array.isArray(cycle.namedDefects)) {
        return cycle.namedDefects;
    }

    return EXCEL_COLUMNS
        .filter(c => c.type === 'defect_cn' || c.type === 'defect_py')
        .map(c => ({
            type: c.type,
            title: cycle.defectTitles?.[c.key] ||
                cycle.customTitles?.[c.key] ||
                PLYTAP_FACTORY_SETTINGS.defectTitles[c.key] ||
                c.title,
            count: Number(cycle.counts?.[c.key]) || 0
        }));
}
function buildMonthlyExcelData(cycles) {
    const defectDefs = EXCEL_COLUMNS.filter(c =>
        c.type === 'defect_cn' || c.type === 'defect_py'
    );

    const factoryTitles = PLYTAP_FACTORY_SETTINGS.defectTitles;

    return ['0,9', '1,41'].map(sheetName => {
        const columnsCN = [];
        const columnsPY = [];
        const columnsById = new Map();

        function getOrAddColumn(type, title) {
            const cleanTitle = String(title).trim().replace(/\s+/g, ' ');
            const id = type + ':' + normalizeMonthlyDefectTitle(cleanTitle);

            if (!columnsById.has(id)) {
                const column = { id, title: cleanTitle };
                columnsById.set(id, column);
                (type === 'defect_cn' ? columnsCN : columnsPY).push(column);
            }

            return columnsById.get(id);
        }

        // Добавляем стандартные столбцы дефектов
        defectDefs.forEach(def => {
            getOrAddColumn(def.type, factoryTitles[def.key] || def.title);
        });

        const blocks = ['ТУ-Э', 'ТУ-Р'].map(tuStandard => {
            const grouped = new Map();

            cycles.forEach(cycle => {
                if (cycle.veneerThickness !== sheetName ||
                    cycle.tuStandard !== tuStandard) return;

                const sort = String(cycle.sort || '').trim().replace(/\s+/g, ' ');
                const checked = Number(cycle.checked) || 0;

                if (!sort || checked <= 0) return;

                const sortKey = sort.toUpperCase();

                // Создаём строку для нового сорта и толщины
                if (!grouped.has(sortKey)) {
                    grouped.set(sortKey, {
                        sort,
                        checked: 0,
                        counts: {},
                        sumO: 0,
                        sumZ: 0,
                        sumAA: 0,
                        yieldAB: 0
                    });
                }

                const row = grouped.get(sortKey);
                row.checked += checked;

                              // Суммируем дефекты по фактическим названиям
                getPlytapCycleDefects(cycle).forEach(def => {
                    const column = getOrAddColumn(def.type, def.title);
                    const count = Number(def.count) || 0;
                    row.counts[column.id] =
                        (row.counts[column.id] || 0) + count;

                    if (def.type === 'defect_cn') {
                        row.sumO += count;
                    } else {
                        row.sumZ += count;
                    }
                });

                // Подсчёт итогов и выхода годной продукции
                row.sumAA = row.sumO + row.sumZ;
                row.yieldAB =
                    (row.checked - row.sumAA) / row.checked * 100;
            });

            // Сортировка по сорту и толщине
            const rows = Array.from(grouped.values()).sort((a, b) =>
                a.sort.localeCompare(b.sort, 'ru', {
                    numeric: true,
                    sensitivity: 'base'
                })
            );

            return { tuStandard, rows };
        });

        return { sheetName, columnsCN, columnsPY, blocks };
    });
}
// =============================================================
// ФОРМИРОВАНИЕ МЕСЯЧНОГО EXCEL (.XLSX)
// =============================================================

async function buildMonthlyExcelWorkbookBuffer(cycles, shiftMeta = null) {
    const workbook = new ExcelJS.Workbook();
    workbook.creator = 'PlyTap';
    workbook.created = new Date();
    workbook.calcProperties.fullCalcOnLoad = true;

    const sheets = buildMonthlyExcelData(cycles);

    for (const sheet of sheets) {
        const ws = workbook.addWorksheet(sheet.sheetName, {
            views: [{
                state: 'frozen',
                ySplit: 1,
                topLeftCell: 'A2'
            }]
        });

        // Динамическое формирование столбцов.
        const columns = [
            { key: 'sort', title: 'Сорт,толщина', width: 21 },
            { key: 'checked', title: 'проверено (л)', width: 9 },

            ...sheet.columnsCN.map(c => ({
                key: c.id, title: c.title, isDefect: true
            })),

            { key: 'sumO', title: 'Всего', color: 'FF008000' },

            ...sheet.columnsPY.map(c => ({
                key: c.id, title: c.title, isDefect: true
            })),

            { key: 'sumZ', title: 'Всего', color: 'FF0000FF' },
            { key: 'sumAA', title: 'Итого', color: 'FFFF0000' },
            { key: 'yieldAB', title: '', width: 10.5 }
        ];

        ws.columns = columns.map(c => ({
            key: c.key,
            width: c.width || 7.3
        }));

        // Определяем положение итоговых столбцов.
        const sumOCol = 3 + sheet.columnsCN.length;
        const sumZCol = sumOCol + 1 + sheet.columnsPY.length;
        const sumAACol = sumZCol + 1;
        const yieldCol = sumAACol + 1;

        const letter = n => ws.getColumn(n).letter;
        const cnLast = letter(sumOCol - 1);
        const pyFirst = letter(sumOCol + 1);
        const pyLast = letter(sumZCol - 1);
        const colO = letter(sumOCol);
        const colZ = letter(sumZCol);
        const colAA = letter(sumAACol);
        const colYield = letter(yieldCol);

        function valueOf(row, column) {
            if (!row) return 0;
            return Number(column.isDefect
                ? row.counts[column.key]
                : row[column.key]) || 0;
        }

        function yieldFormula(r) {
            return `IF(B${r}>0,(B${r}-${colAA}${r})/B${r}*100,"")`;
        }

        // Заголовки таблицы.
        const header = ws.getRow(1);
        header.height = 118;

        columns.forEach((column, i) => {
            const cell = header.getCell(i + 1);

            cell.value = column.title;
            cell.font = {
                name: 'Arial',
                size: column.color ? 12 : 10,
                bold: Boolean(column.color),
                italic: Boolean(column.color)
            };

            cell.alignment = {
                vertical: 'middle',
                horizontal: 'center',
                textRotation: column.key === 'yieldAB' ? 0 : -90,
                wrapText: true
            };
        });

        let rowIndex = 2;

        for (const block of sheet.blocks) {
            const titleRow = ws.getRow(rowIndex++);
            titleRow.height = 20;

            titleRow.getCell(1).value =
                `Рубашка ${sheet.sheetName} ${block.tuStandard}`;

            titleRow.getCell(1).font = {
                name: 'Arial', size: 12, bold: true
            };

            const firstDataRow = rowIndex;
            const rowsCount = Math.max(5, block.rows.length);

            // Данные по сортам и толщинам.
            for (let i = 0; i < rowsCount; i++) {
                const data = block.rows[i];
                const r = rowIndex++;
                const row = ws.getRow(r);
                row.height = 19;

                const formulas = {
                    sumO: `SUM(C${r}:${cnLast}${r})`,
                    sumZ: `SUM(${pyFirst}${r}:${pyLast}${r})`,
                    sumAA: `${colO}${r}+${colZ}${r}`,
                    yieldAB: yieldFormula(r)
                };

                columns.forEach((column, index) => {
                    const cell = row.getCell(index + 1);
                    const val = valueOf(data, column);

                    if (column.key === 'sort') {
                        cell.value = data ? data.sort : null;
                    } else if (formulas[column.key]) {
                        cell.value = {
                            formula: formulas[column.key],
                            result: column.key === 'yieldAB' && !data ? '' : val
                        };
                    } else {
                        cell.value = val || null;
                    }

                    cell.font = {
                        name: 'Arial',
                        size: 11,
                        bold: !column.isDefect && column.key !== 'checked',
                        color: { argb: column.color || 'FF000000' }
                    };

                    cell.alignment = {
                        vertical: 'middle',
                        horizontal: 'center'
                    };

                    if (column.key === 'yieldAB') {
                        cell.numFmt = '0.0';
                    }
                });
            }

            const lastDataRow = rowIndex - 1;

            // Подсветка дефектов по действующим настройкам.
            ws.addConditionalFormatting({
                ref: `C${firstDataRow}:${cnLast}${lastDataRow}`,
                rules: getPlytapDefectCFRules()
            });

            ws.addConditionalFormatting({
                ref: `${pyFirst}${firstDataRow}:${pyLast}${lastDataRow}`,
                rules: getPlytapDefectCFRules()
            });

            // Строка «Итого».
            const totalIndex = rowIndex++;
            const totalRow = ws.getRow(totalIndex);
            totalRow.height = 21;

            const totals = Object.fromEntries(
                columns.filter(c => c.key !== 'sort').map(column => [
                    column.key,
                    block.rows.reduce((sum, row) =>
                        sum + valueOf(row, column), 0)
                ])
            );

            totals.yieldAB = totals.checked > 0
                ? (totals.checked - totals.sumAA) / totals.checked * 100
                : '';

            columns.forEach((column, i) => {
                const cell = totalRow.getCell(i + 1);
                const col = letter(i + 1);

                if (column.key === 'sort') {
                    cell.value = 'Итого';
                } else {
                    const formula = column.key === 'yieldAB'
                        ? yieldFormula(totalIndex)
                        : `SUM(${col}${firstDataRow}:${col}${lastDataRow})`;

                    cell.value = {
                        formula,
                        result: totals[column.key]
                    };
                }

                cell.font = {
                    name: 'Arial',
                    size: column.key === 'yieldAB' ? 14 : 12,
                    bold: true,
                    italic: true,
                    color: { argb: column.color || 'FF000000' }
                };

                cell.alignment = {
                    vertical: 'middle',
                    horizontal: 'center'
                };

                if (column.key === 'yieldAB') {
                    cell.numFmt = '0.0';
                }
            });

            // Строка «%» — доли дефектов от общего брака.
            const pctIndex = rowIndex++;
            const pctRow = ws.getRow(pctIndex);
            pctRow.height = 21;

            pctRow.getCell(1).value = '%';
            pctRow.getCell(1).font = {
                name: 'Arial',
                size: 12,
                bold: true,
                italic: true
            };

            pctRow.getCell(1).alignment = {
                horizontal: 'center'
            };

            columns.forEach((column, i) => {
                if (!column.isDefect &&
                    column.key !== 'sumO' &&
                    column.key !== 'sumZ') return;

                const cell = pctRow.getCell(i + 1);
                const col = letter(i + 1);

                cell.value = {
                    formula: `IF($${colAA}$${totalIndex}>0,${col}${totalIndex}/$${colAA}$${totalIndex}*100,0)`,
                    result: totals.sumAA > 0
                        ? totals[column.key] / totals.sumAA * 100
                        : 0
                };

                cell.numFmt = '0.0';

                cell.font = {
                    name: 'Arial',
                    size: 12,
                    bold: true,
                    italic: true,
                    color: { argb: column.color || 'FF000000' }
                };

                cell.alignment = {
                    vertical: 'middle',
                    horizontal: 'center'
                };
            });

            // Подсветка процентов с учётом новых столбцов.
            ws.addConditionalFormatting({
                ref: `C${pctIndex}:${cnLast}${pctIndex}`,
                rules: getPlytapPercentCFRules(pctIndex)
            });

            ws.addConditionalFormatting({
                ref: `${pyFirst}${pctIndex}:${pyLast}${pctIndex}`,
                rules: getPlytapPercentCFRules(pctIndex).map(rule => ({
                    ...rule,
                    formulae: rule.formulae.map(formula =>
                        formula.replaceAll(
                            `C${pctIndex}`,
                            `${pyFirst}${pctIndex}`
                        )
                    )
                }))
            });

            // Цвет выхода годной продукции.
            const yieldCell = colYield + firstDataRow;

            ws.addConditionalFormatting({
                ref: `${yieldCell}:${colYield}${lastDataRow}`,
                rules: [
                    {
                        type: 'expression',
                        formulae: [
                            `AND($B${firstDataRow}>0,ROUND(${yieldCell},1)<90)`
                        ],
                        style: {
                            font: { color: { argb: 'FFFF0000' } }
                        }
                    },
                    {
                        type: 'expression',
                        formulae: [
                            `AND($B${firstDataRow}>0,ROUND(${yieldCell},1)>=90,ROUND(${yieldCell},1)<96)`
                        ],
                        style: {
                            font: { color: { argb: 'FFFF99CC' } }
                        }
                    }
                ]
            });

            // Подсветка итогового выхода годной продукции.
            const totalYieldCell = colYield + totalIndex;

            ws.addConditionalFormatting({
                ref: totalYieldCell,
                rules: [
                    {
                        type: 'expression',
                        formulae: [
                            `AND($B${totalIndex}>0,ROUND(${totalYieldCell},1)<96)`
                        ],
                        style: {
                            font: { color: { argb: 'FFFF0000' } }
                        }
                    },
                    {
                        type: 'expression',
                        formulae: [
                            `AND($B${totalIndex}>0,ROUND(${totalYieldCell},1)>=96)`
                        ],
                        style: {
                            font: { color: { argb: 'FF00B050' } }
                        }
                    }
                ]
            });

                       // Пустая строка между ТУ-Э и ТУ-Р.
            rowIndex++;
        }

        // Для сменного Excel добавляем реквизиты смены.
        if (shiftMeta) {
            const opRow = ws.getRow(rowIndex);
            opRow.height = 22;

            opRow.getCell(1).value =
                `Оператор: ${shiftMeta.operator}   |   Дата: ${shiftMeta.date}   |   Смена: ${shiftMeta.shift}`;

            opRow.getCell(1).font = {
                name: 'Arial',
                size: 12,
                bold: true,
                italic: true,
                color: { argb: 'FF000000' }
            };

            opRow.getCell(1).alignment = {
                vertical: 'middle',
                horizontal: 'left'
            };
        }
    }

    return await workbook.xlsx.writeBuffer();
}
// =============================================================
// СБОР И СОХРАНЕНИЕ МЕСЯЧНОГО EXCEL
// =============================================================

async function collectMonthlyExcelCycles(monthKey) {
    const records = savedFiles
        .filter(file => file && file.id &&
            !/^Дефектовка_\d{4}_\d{2}_.+\.xlsx$/i.test(file.filename))
        .map(file => ({
            file,
            meta: parseMetaFromExcelFilename(
                file.filename, file.date, file.shift, file.flow
            )
        }))
        .filter(item => item.meta.dateISO.slice(0, 7) === monthKey)
        .sort((a, b) =>
            a.meta.dateISO.localeCompare(b.meta.dateISO) ||
            a.meta.shift.localeCompare(b.meta.shift) ||
            a.meta.flow.localeCompare(b.meta.flow)
        );

    const result = [];
    const usedIds = new Set();
    const usedContents = new Set();
    const factoryTitles = PLYTAP_FACTORY_SETTINGS.defectTitles;

    for (const { file, meta } of records) {

        // Исключаем повторные записи и копии файлов одной смены.
        const contentKey = file.base64
    ? meta.dateISO + '_' + meta.shift + '_' + meta.flow + '_' + file.base64
    : null;

        if (usedIds.has(file.id) ||
            (contentKey && usedContents.has(contentKey))) continue;

        usedIds.add(file.id);
        if (contentKey) usedContents.add(contentKey);

        const cycles = await extractCyclesFromExcelFileRecord(file);

        if (!cycles.length) {
            throw new Error('Нет данных в файле ' + file.filename);
        }

        // Восстанавливаем названия дефектов из старых Excel-файлов.
        const titlesBySheet = new Map();

               const hasOldCycles = cycles.some(c =>
            !Array.isArray(c.namedDefects) &&
            ALL_DEFECT_KEYS.some(key => !c.defectTitles?.[key])
        );

        if (hasOldCycles && file.base64) {
            const workbook = new ExcelJS.Workbook();

            await workbook.xlsx.load(
                base64ToUint8Array(file.base64)
            );

            workbook.eachSheet(ws => {
                const name = String(ws.name).trim();

                const sheetName =
                    name.includes('0,9') || name.includes('0.9')
                        ? '0,9'
                        : name.includes('1,41') || name.includes('1.41')
                            ? '1,41'
                            : null;

                if (!sheetName) return;

                const titles = {};

                EXCEL_COLUMNS.forEach((column, i) => {
                    if (ALL_DEFECT_KEYS.includes(column.key)) {
                        titles[column.key] =
                            String(
                                ws.getRow(1).getCell(i + 1).text || ''
                            ).trim();
                    }
                });

                titlesBySheet.set(sheetName, titles);
            });
        }

            for (const cycle of cycles) {
    if (!(Number(cycle.checked) > 0)) continue;

    const flow = isValidFlow(cycle.flow)
        ? String(cycle.flow)
        : meta.flow;

    if (Array.isArray(cycle.namedDefects)) {
                result.push({
    ...cycle,
    date: meta.dateISO,
    shift: meta.shift,
    flow
});
                continue;
            }

            const titles =
                titlesBySheet.get(cycle.veneerThickness) || {};

            const defectTitles = Object.fromEntries(
                ALL_DEFECT_KEYS.map(key => [
                    key,
                    cycle.defectTitles?.[key] ||
                    cycle.customTitles?.[key] ||
                    titles[key] ||
                    factoryTitles[key] ||
                    key
                ])
            );

           result.push({
    ...cycle,
    date: meta.dateISO,
    shift: meta.shift,
    flow,
    defectTitles
});
        }
    }

    return result;
}

// Формирование Excel и расчёт итогов для выбранного набора циклов.
async function buildMonthlyExcelReportData(cycles, excelFilename, now) {
    const buffer = await buildMonthlyExcelWorkbookBuffer(cycles);

    const totalSheets = cycles.reduce((sum, c) =>
        sum + Number(c.checked || 0), 0);

    const totalDefects = cycles.reduce((sum, c) =>
        sum + getPlytapCycleDefects(c).reduce((n, defect) =>
            n + (Number(defect.count) || 0), 0), 0);

    const shifts = new Set(
        cycles.map(c => `${c.date}_${c.shift}_${c.flow || ''}`)
    );

    return {
        shiftsCount: shifts.size,
        cyclesCount: cycles.length,
        totalSheets,
        totalDefects,
        goodPct: totalSheets > 0
            ? (totalSheets - totalDefects) / totalSheets * 100
            : 0,
        excelFilename,
        excelBase64: arrayBufferToBase64(buffer),
        excelUpdatedAt: now,
        excelError: ''
    };
}

// Формирование общего месячного Excel и Excel по потокам.
async function rebuildMonthlyExcelForKey(monthKey, preparedCycles = null, saveReport = true) {
    if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(monthKey)) return null;

    const [year, month] = monthKey.split('-');
    const monthFolder = PLYTAP_MONTH_FOLDERS[month];

    const previous = savedMonthlyReports.find(
        m => m.monthKey === monthKey
    );

    try {
        const cycles = preparedCycles ?? await collectMonthlyExcelCycles(monthKey);

        if (!cycles.length) {
            if (previous) {
                await saveMonthlyReportToDB({
                    ...previous,
                    excelBase64: '',
                    excelFilename: '',
                    excelUpdatedAt: '',
                    excelError: '',
                    flowReports: {}
                });
            }

            return null;
        }

        const now = new Date().toLocaleString('ru-RU');

        const overallExcel = await buildMonthlyExcelReportData(
            cycles,
            `Дефектовка_${year}_${monthFolder}.xlsx`,
            now
        );

        const flowReports = {};

        for (const flow of ['1', '2', '3', '4']) {
            const flowCycles = cycles.filter(c => c.flow === flow);

            if (!flowCycles.length) continue;

            const flowExcel = await buildMonthlyExcelReportData(
                flowCycles,
                `Дефектовка_${year}_${monthFolder}_Поток_${flow}.xlsx`,
                now
            );

            flowReports[flow] = {
                ...previous?.flowReports?.[flow],
                flow,
                monthKey,
                year,
                month,
                monthFolder,
                folderPath:
                    `${year} / ${monthFolder} / 0${flow}_Итого_за_месяц_графики_Поток_${flow}`,
                ...flowExcel
            };
        }

        const record = {
            charts: [],
            chartsPdfBase64: '',
            chartsPdfFilename: `Итого_графики_${monthFolder}_${year}.pdf`,
            updatedAt: now,

            ...previous,
            monthKey,
            year,
            month,
            monthFolder,
            folderPath:
                `${year} / ${monthFolder} / 00_Итого_за_месяц_графики`,

            ...overallExcel,
            flowReports
        };

        if (saveReport) await saveMonthlyReportToDB(record);
return record;

    } catch (error) {
        console.error('Ошибка месячного Excel:', error);

        if (previous) {
            try {
                await saveMonthlyReportToDB({
                    ...previous,
                    excelError: String(error.message || error)
                });
            } catch (saveError) {
                console.error('Ошибка сохранения статуса Excel:', saveError);
            }
        }

        showToast(
            'Не удалось обновить месячный Excel. Повторите пересчёт из архива.',
            'amber'
        );

        return null;
    }
}