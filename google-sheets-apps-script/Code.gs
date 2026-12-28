/**
 * @OnlyCurrentDoc
 * Демонстрация: одна таблица, одна операция — сводка оплаченных заказов.
 * Вход: лист "Заказы", A:D: Заказ | Канал | Сумма | Статус.
 * Выход: лист "Сводка". Денежные значения суммируются в копейках.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Отчёт')
    .addItem('Обновить сводку', 'refreshSalesSummary')
    .addToUi();
}

function buildSalesSummary(values) {
  const headers = ['Заказ', 'Канал', 'Сумма', 'Статус'];
  if (!Array.isArray(values) || !values.length ||
      headers.some((h,i) => String(values[0][i] || '').trim() !== h)) {
    throw new Error('В первой строке листа «Заказы» нужны заголовки: ' + headers.join(', '));
  }
  const seen = new Set(), groups = new Map(), validStatuses = new Set(['Оплачен','Ожидает','Отменён']);
  for (let i=1; i<values.length; i++) {
    const row = values[i];
    if (row.every(v => String(v ?? '').trim() === '')) continue;
    const id = String(row[0] ?? '').trim(), channel = String(row[1] ?? '').trim();
    const raw = row[2], status = String(row[3] ?? '').trim();
    if (!id || !channel || channel.startsWith('=') || typeof raw !== 'number' || !Number.isFinite(raw) ||
        raw < 0 || !Number.isSafeInteger(Math.round(raw*100)) || Math.abs(raw*100 - Math.round(raw*100)) > 1e-6 ||
        !validStatuses.has(status)) {
      throw new Error('Проверьте строку ' + (i+1) + ': ID, канал, числовая сумма, допустимый статус.');
    }
    if (seen.has(id)) throw new Error('Дублирующийся заказ в строке ' + (i+1) + ': ' + id);
    seen.add(id);
    if (status !== 'Оплачен') continue;
    const subtotal = groups.get(channel) || {count:0, kopecks:0};
    subtotal.count++;
    subtotal.kopecks += Math.round(raw*100);
    if (!Number.isSafeInteger(subtotal.kopecks)) throw new Error('Слишком большая сумма.');
    groups.set(channel, subtotal);
  }
  const rows = [...groups.entries()].sort((a,b) => a[0].localeCompare(b[0], 'ru'));
  const paid = rows.reduce((acc,[,v]) => acc+v.count,0);
  const gross = rows.reduce((acc,[,v]) => acc+v.kopecks,0);
  if (!Number.isSafeInteger(gross)) throw new Error('Слишком большая итоговая сумма.');
  return [['Канал','Оплачено, шт.','Выручка, ₽'],
    ...rows.map(([k,v]) => [k,v.count,v.kopecks/100]),
    ['ИТОГО',paid,gross/100]];
}
function refreshSalesSummary() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const source = ss.getSheetByName('Заказы');
  if (!source) throw new Error('Не найден лист «Заказы».');
  // Validate input before touching the destination sheet.
  const values = source.getRange(1,1,Math.max(source.getLastRow(),1),4).getValues();
  const result = buildSalesSummary(values);
  const target = ss.getSheetByName('Сводка') || ss.insertSheet('Сводка');
  if (target.getMaxRows() < result.length) target.insertRowsAfter(target.getMaxRows(),result.length-target.getMaxRows());
  if (target.getMaxColumns() < 3) target.insertColumnsAfter(target.getMaxColumns(),3-target.getMaxColumns());
  target.clearContents();
  target.getRange(1,1,result.length,3).setValues(result);
  target.getRange(1,1,1,3).setBackground('#0F766E').setFontColor('#FFFFFF').setFontWeight('bold');
  target.getRange(2,3,result.length-1,1).setNumberFormat('#,##0.00');
  target.getRange(result.length,1,1,3).setFontWeight('bold');
  target.setFrozenRows(1);
  target.autoResizeColumns(1,3);
  return result;  // Helpful for local regression test.
}
