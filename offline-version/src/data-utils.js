export const localDate = (date = new Date()) => `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}-${String(date.getDate()).padStart(2, '0')}`;

export const expenseNotes = items => items.map(item => `${item.category.name}: ${item.amount.toFixed(2)}元${item.note ? `（${item.note}）` : ''}`).join('\n');

export function validateBackup(data) {
  if (!data || !Array.isArray(data.expenses) || !Array.isArray(data.financials)) throw new Error('备份必须包含开支和财务记录数组');
  const validDate = value => typeof value === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(value) && localDate(new Date(`${value}T12:00:00`)) === value;
  const amount = value => typeof value === 'number' && Number.isFinite(value) && value >= 0;
  for (const [name, rows] of [['开支', data.expenses], ['财务', data.financials]]) {
    const ids = new Set();
    const dates = new Set();
    for (const row of rows) {
      if (!row || !['string', 'number'].includes(typeof row.id) || !validDate(row.date) || ids.has(String(row.id))) throw new Error(`${name}记录日期或编号无效/重复`);
      ids.add(String(row.id));
      if (name === '开支') {
        if (!amount(row.amount) || !row.category || typeof row.category.id !== 'string' || typeof row.category.name !== 'string' || (row.note != null && typeof row.note !== 'string')) throw new Error('开支金额、类别或备注格式错误');
      } else {
        if (dates.has(row.date) || !['revenue', 'overtime', 'compensation', 'cashback', 'expense'].every(key => amount(row[key])) || (row.detailNote != null && typeof row.detailNote !== 'string')) throw new Error('财务金额、备注格式错误或日期重复');
        dates.add(row.date);
      }
    }
  }
  if (data.billingDay != null && (!Number.isInteger(data.billingDay) || data.billingDay < 1 || data.billingDay > 28)) throw new Error('结算日必须为1至28');
  return data;
}
