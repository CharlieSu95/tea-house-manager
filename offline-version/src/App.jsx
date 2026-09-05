import React, { useState, useMemo, useEffect, useRef } from 'react';
import { Plus, Trash2, Calendar, Coffee, Settings, FileSpreadsheet, X, PieChart, TrendingUp, DollarSign, ArrowRight, ArrowLeft, Save, Download, Upload, RefreshCw, BarChart2, Activity, AlertTriangle, CheckCircle, List } from 'lucide-react';
// 🔥 核心升级：引入带样式的 Excel 库
import XLSX from 'xlsx-js-style';
import OfflineStatus from './OfflineStatus';
import { localDate, expenseNotes, validateBackup } from './data-utils';

// --- 配置常量 ---
// 🔥 更新：类别调整 (删除了共享返现，新增了三项)
const INITIAL_CATEGORIES = [
  { id: 'tea', name: '茶叶', icon: '🍃' },
  { id: 'fruit', name: '水果', icon: '🍎' },
  { id: 'smoke', name: '烟', icon: '🚬' },
  { id: 'betel', name: '槟榔', icon: '🥜' }, // 新增
  { id: 'water', name: '水费', icon: '💧' },
  { id: 'electric', name: '电费', icon: '⚡' },
  { id: 'drinks', name: '红牛/方便面/可乐', icon: '🥤' },
  { id: 'cards', name: '扑克', icon: '🃏' },
  { id: 'garbage', name: '垃圾袋', icon: '🗑️' },
  { id: 'paper', name: '各种纸', icon: '🧻' },
  { id: 'cleaning', name: '洗手台用品', icon: '🧼' },
  { id: 'dimsum', name: '点心', icon: '🥟' },
  { id: 'parking', name: '停车费', icon: '🅿️' },
  { id: 'waiter_bonus', name: '服务员包间提成', icon: '💁' }, // 新增
  { id: 'cleaner_salary', name: '保洁工资', icon: '🧹' }, // 新增
  { id: 'others', name: '其他开支', icon: '📝' },
];

const App = () => {
  // --- 全局状态 ---
  const [activeTab, setActiveTab] = useState('expenses'); 
  const [billingDay, setBillingDay] = useState(() => parseInt(localStorage.getItem('billing_day')) || 11);
  const [fontSize, setFontSize] = useState(() => localStorage.getItem('font_size') || 'normal');
  const [showSettings, setShowSettings] = useState(false);
  const fileInputRef = useRef(null);

  // --- 数据源 ---
  const [expenses, setExpenses] = useState(() => {
    try { return JSON.parse(localStorage.getItem('my_expenses')) || []; } catch { return []; }
  });
  const [financials, setFinancials] = useState(() => {
    try { return JSON.parse(localStorage.getItem('my_financials')) || []; } catch { return []; }
  });

  // --- 持久化 ---
  useEffect(() => { localStorage.setItem('my_expenses', JSON.stringify(expenses)); }, [expenses]);
  useEffect(() => { localStorage.setItem('my_financials', JSON.stringify(financials)); }, [financials]);
  useEffect(() => { localStorage.setItem('billing_day', billingDay); }, [billingDay]);
  useEffect(() => { localStorage.setItem('font_size', fontSize); }, [fontSize]);

  // --- 通用：视图时间控制 ---
  const [viewDate, setViewDate] = useState(new Date());
  
  // 切换月份
  const handleMonthChange = (offset) => {
    const d = new Date(viewDate);
    d.setDate(1);
    d.setMonth(d.getMonth() + offset);
    setViewDate(d);
  };

  // 核心：当前选中的账期
  const currentCycle = useMemo(() => {
    const start = new Date(viewDate.getFullYear(), viewDate.getMonth(), billingDay);
    const end = new Date(viewDate.getFullYear(), viewDate.getMonth() + 1, billingDay);
    end.setDate(end.getDate() - 1);
    
    return {
      start,
      end,
      label: `${start.getFullYear()}年${start.getMonth() + 1}月${start.getDate()}日 - ${end.getMonth() + 1}月${end.getDate()}日`,
      filenameTag: `${start.getFullYear()}${start.getMonth()+1}`
    };
  }, [viewDate, billingDay]);

  // --- 样式辅助 ---
  const fontClass = fontSize === 'large' ? 'text-lg' : 'text-sm';
  const inputClass = `w-full p-2 bg-gray-50 rounded-lg border outline-none focus:border-purple-500 ${fontClass}`;

  // 🔥 工具函数：给 Sheet 所有单元格加上居中样式
  const setCenterStyle = (ws) => {
    const range = XLSX.utils.decode_range(ws['!ref']);
    for (let R = range.s.r; R <= range.e.r; ++R) {
      for (let C = range.s.c; C <= range.e.c; ++C) {
        const cell_address = XLSX.utils.encode_cell({ r: R, c: C });
        if (!ws[cell_address]) continue;
        if (!ws[cell_address].s) ws[cell_address].s = {};
        ws[cell_address].s.alignment = { horizontal: "center", vertical: "center", wrapText: true };
      }
    }
  };

  // =================================================================================
  // 逻辑区 1: 开支 (Expenses)
  // =================================================================================
  const [expAmount, setExpAmount] = useState('');
  const [expNote, setExpNote] = useState('');
  const [expCategory, setExpCategory] = useState(INITIAL_CATEGORIES[0].id);
  const [expDate, setExpDate] = useState(localDate());
  const [isSuccess, setIsSuccess] = useState(false);

  const filteredExpenses = useMemo(() => {
    const startTs = new Date(currentCycle.start).setHours(0,0,0,0);
    const endTs = new Date(currentCycle.end).setHours(23,59,59,999);
    return expenses.filter(item => {
      const itemTs = new Date(`${item.date}T00:00:00`).getTime();
      return itemTs >= startTs && itemTs <= endTs;
    }).sort((a, b) => new Date(b.date) - new Date(a.date));
  }, [expenses, currentCycle]);

  const totalExpAmount = useMemo(() => filteredExpenses.reduce((sum, item) => sum + item.amount, 0), [filteredExpenses]);

  // 分类统计 (用于条形图)
  const categoryStats = useMemo(() => {
    const stats = {};
    filteredExpenses.forEach(item => {
      if (!stats[item.category.id]) {
        stats[item.category.id] = { ...item.category, value: 0 };
      }
      stats[item.category.id].value += item.amount;
    });
    return Object.values(stats).sort((a, b) => b.value - a.value);
  }, [filteredExpenses]);

  const handleAddExpense = (e) => {
    e.preventDefault();
    if (!expDate || !Number.isFinite(Number(expAmount)) || Number(expAmount) <= 0) return alert('请填写日期和大于0的金额');
    const newExp = {
      id: Date.now(),
      category: INITIAL_CATEGORIES.find(c => c.id === expCategory),
      amount: parseFloat(expAmount),
      date: expDate,
      note: expNote
    };
    setExpenses([newExp, ...expenses]);
    setExpAmount('');
    setExpNote('');
    setIsSuccess(true);
    setTimeout(() => setIsSuccess(false), 2000);
  };

  const handleDelExpense = (id) => {
    if (window.confirm('确定要删除这笔记录吗？')) {
      setExpenses(expenses.filter(item => item.id !== id));
    }
  };

  // 🔥 修复版：导出带样式的开支表格 (已修正日期时区偏移问题)
  const exportExpenseExcel = () => {
    const wb = XLSX.utils.book_new();
    const allDates = [];
    
    // 创建日期的副本，避免影响原始对象
    let curr = new Date(currentCycle.start);
    const end = new Date(currentCycle.end);
    
    // --- 🔧 核心修复点开始 ---
    // 之前用 toISOString() 会因为时区导致日期少一天 (11号变10号)
    // 现在改用“本地时间”拼接，保证所见即所得
    while (curr <= end) {
      const year = curr.getFullYear();
      const month = String(curr.getMonth() + 1).padStart(2, '0');
      const day = String(curr.getDate()).padStart(2, '0');
      allDates.push(`${year}-${month}-${day}`);
      
      curr.setDate(curr.getDate() + 1);
    }
    // --- 🔧 核心修复点结束 ---

    const exportCategories = [...new Map([...INITIAL_CATEGORIES, ...filteredExpenses.map(e => e.category)].map(c => [c.id, c])).values()];
    const headerRow = ['日期', ...exportCategories.map(c => c.name), '当日总计', '开支备注'];
    const matrixData = allDates.map(dateStr => {
      const row = [dateStr];
      let dailyTotal = 0;
      exportCategories.forEach(cat => {
        const sum = filteredExpenses.filter(e => e.date === dateStr && e.category.id === cat.id).reduce((acc, c) => acc + c.amount, 0);
        row.push(sum === 0 ? '' : sum);
        dailyTotal += sum;
      });
      row.push(dailyTotal, expenseNotes(filteredExpenses.filter(e => e.date === dateStr && e.note)));
      return row;
    });
    const footerRow = ['本期合计'];
    let grandTotal = 0;
    exportCategories.forEach(cat => {
      const catSum = filteredExpenses.filter(e => e.category.id === cat.id).reduce((acc, c) => acc + c.amount, 0);
      footerRow.push(catSum);
      grandTotal += catSum;
    });
    footerRow.push(grandTotal, '');
    
    const wsMatrix = XLSX.utils.aoa_to_sheet([headerRow, ...matrixData, footerRow]);
    // 应用居中
    setCenterStyle(wsMatrix);
    wsMatrix['!cols'] = [{ wch: 12 }, ...exportCategories.map(() => ({ wch: 8 })), { wch: 12 }, { wch: 60 }];
    XLSX.utils.book_append_sheet(wb, wsMatrix, "月度总览表");

    const listData = filteredExpenses.map(item => ({
      '日期': item.date,
      '分类': item.category.name,
      '金额': item.amount,
      '备注': item.note || '-'
    }));
    listData.push({ '日期': '总计', '分类': '', '金额': totalExpAmount, '备注': '' });
    const wsList = XLSX.utils.json_to_sheet(listData);
    // 应用居中
    setCenterStyle(wsList);
    wsList['!cols'] = [{ wch: 12 }, { wch: 15 }, { wch: 10 }, { wch: 30 }];
    XLSX.utils.book_append_sheet(wb, wsList, "开支明细表");

    XLSX.writeFile(wb, `茶楼开支详情_${currentCycle.filenameTag}.xlsx`);
  };

  // =================================================================================
  // 逻辑区 2: 财务 (Financials)
  // =================================================================================
  const [finDate, setFinDate] = useState(localDate());
  const [finOvertime, setFinOvertime] = useState('');
  const [finCompensation, setFinCompensation] = useState('');
  const [finRevenue, setFinRevenue] = useState('');
  const [finCashback, setFinCashback] = useState('');
  const [finExpenseOverride, setFinExpense] = useState(null);
  const [finNoteOverride, setFinDetailNote] = useState(null);
  const todayExpItems = expenses.filter(e => e.date === finDate);
  const finExpense = finExpenseOverride ?? (todayExpItems.reduce((sum, e) => sum + e.amount, 0) || '');
  const finDetailNote = finNoteOverride ?? expenseNotes(todayExpItems);
  const changeFinancialDate = (date) => {
    setFinDate(date);
    setFinExpense(null);
    setFinDetailNote(null);
  };

  const filteredFinancials = useMemo(() => {
    const startTs = new Date(currentCycle.start).setHours(0,0,0,0);
    const endTs = new Date(currentCycle.end).setHours(23,59,59,999);
    return financials
      .filter(item => {
        const itemTs = new Date(`${item.date}T00:00:00`).getTime();
        return itemTs >= startTs && itemTs <= endTs;
      })
      .sort((a, b) => new Date(a.date) - new Date(b.date)); 
  }, [financials, currentCycle]);

  const financialTableData = useMemo(() => {
    return filteredFinancials.reduce((rows, item) => {
      const profit = (item.revenue + item.overtime + item.compensation) - (item.cashback + item.expense);
      return [...rows, { ...item, profit, currentAcc: (rows.at(-1)?.currentAcc ?? 0) + profit }];
    }, []);
  }, [filteredFinancials]);

  const totalProfit = useMemo(() => {
    if (financialTableData.length === 0) return 0;
    return financialTableData[financialTableData.length - 1].currentAcc;
  }, [financialTableData]);

  const handleAddFinancial = (e) => {
    e.preventDefault();
    const exists = financials.find(f => f.date === finDate);
    if (exists && !window.confirm(`日期 ${finDate} 已经录入过了，要覆盖吗？`)) return;
    const record = {
      id: exists ? exists.id : Date.now(),
      date: finDate,
      overtime: parseFloat(finOvertime) || 0,
      compensation: parseFloat(finCompensation) || 0,
      revenue: parseFloat(finRevenue) || 0,
      cashback: parseFloat(finCashback) || 0,
      expense: parseFloat(finExpense) || 0, 
      detailNote: finDetailNote 
    };
    const newFinList = exists ? financials.map(f => f.id === exists.id ? record : f) : [...financials, record];
    setFinancials(newFinList);
    setFinRevenue(''); setFinOvertime(''); setFinCompensation(''); setFinCashback('');
    alert("日报录入成功");
  };

  const handleDelFinancial = (id) => {
    if(window.confirm('确定删除这条财务记录？')) setFinancials(financials.filter(f => f.id !== id));
  };

  // 🔥 升级：导出带样式的财务表格
  const exportFinancialExcel = () => {
    const wb = XLSX.utils.book_new();
    const data = financialTableData.map(item => ({
      '日期': item.date,
      '当日开支明细': item.detailNote || '-',
      '原始开支记录（含备注）': expenseNotes(expenses.filter(e => e.date === item.date)) || '-',
      '营业额': item.revenue,
      '手动超时': item.overtime,
      '公共物赔偿': item.compensation,
      '共享机麻返现': item.cashback,
      '当日支出': item.expense,
      '当日盈利': item.profit,
      '本期累计盈利': item.currentAcc
    }));
    const totals = financialTableData.reduce((acc, curr) => ({
      revenue: acc.revenue + curr.revenue,
      overtime: acc.overtime + curr.overtime,
      compensation: acc.compensation + curr.compensation,
      cashback: acc.cashback + curr.cashback,
      expense: acc.expense + curr.expense,
      profit: acc.profit + curr.profit
    }), { revenue:0, overtime:0, compensation:0, cashback:0, expense:0, profit:0 });
    data.push({
      '日期': '本期总计', '当日开支明细': '-',
      '营业额': totals.revenue, '手动超时': totals.overtime, '公共物赔偿': totals.compensation, '共享机麻返现': totals.cashback, '当日支出': totals.expense, '当日盈利': totals.profit, '本期累计盈利': totals.profit
    });
    
    const ws = XLSX.utils.json_to_sheet(data);
    // 应用居中
    setCenterStyle(ws);
    ws['!cols'] = [{wch:12}, {wch:40}, {wch:60}, {wch:10}, {wch:10}, {wch:10}, {wch:12}, {wch:10}, {wch:10}, {wch:12}];
    XLSX.utils.book_append_sheet(wb, ws, "财务明细表");
    XLSX.writeFile(wb, `茶楼财务日报_${currentCycle.filenameTag}.xlsx`);
  };

  // =================================================================================
  // 逻辑区 3: 数据分析 (Analytics)
  // =================================================================================
  const chartData = useMemo(() => {
    const data = [];
    for (let i = 5; i >= 0; i--) {
      const d = new Date(viewDate);
      d.setDate(1);
      d.setMonth(d.getMonth() - i);
      const start = new Date(d.getFullYear(), d.getMonth(), billingDay);
      const end = new Date(d.getFullYear(), d.getMonth() + 1, billingDay);
      end.setDate(end.getDate() - 1);
      
      const startTs = start.getTime();
      const endTs = end.getTime() + 86400000 - 1;

      const cycleExp = expenses.filter(e => { const t = new Date(`${e.date}T00:00:00`).getTime(); return t >= startTs && t <= endTs; }).reduce((s, e) => s + e.amount, 0);
      const cycleRevenue = financials.filter(f => { const t = new Date(`${f.date}T00:00:00`).getTime(); return t >= startTs && t <= endTs; }).reduce((s, f) => s + (f.revenue+f.overtime+f.compensation), 0);
      const cycleProfit = financials.filter(f => { const t = new Date(`${f.date}T00:00:00`).getTime(); return t >= startTs && t <= endTs; }).reduce((s, f) => s + ((f.revenue+f.overtime+f.compensation) - (f.cashback+f.expense)), 0);

      data.push({
        label: `${start.getMonth()+1}月`,
        fullLabel: `${start.getFullYear()}/${start.getMonth()+1}`,
        expense: cycleExp,
        revenue: cycleRevenue, 
        profit: cycleProfit
      });
    }
    return data;
  }, [viewDate, billingDay, expenses, financials]);

  const chartMax = useMemo(() => Math.max(...chartData.map(d => Math.max(d.expense, d.profit)), 100), [chartData]);

  const insights = useMemo(() => {
    const recent3 = chartData.slice(-3);
    if (recent3.length < 3) return null; 
    const avgProfit = recent3.reduce((sum, d) => sum + d.profit, 0) / 3;
    const current = recent3[2];
    const prev = recent3[1];
    const profitTrend = current.profit - prev.profit;
    const isGrowing = profitTrend > 0;
    const currentMargin = current.revenue > 0 ? (current.profit / current.revenue) * 100 : 0;
    let advice = "经营状况平稳，保持记录习惯。";
    if (currentMargin > 40) advice = "本期利润率非常出色！请保持当前的成本控制水平。";
    else if (currentMargin < 15 && current.revenue > 0) advice = "本期利润率偏低，建议检查一下'机麻返现'或'红牛'等高成本开支项。";
    if (profitTrend < -1000) advice += " 另外，本月利润较上月有明显下滑，需关注客流量变化。";
    return { avgProfit, isGrowing, profitTrend, currentMargin, advice };
  }, [chartData]);

  // =================================================================================
  // 设置 & 备份
  // =================================================================================
  const handleBackup = () => {
    const backupData = { expenses, financials, billingDay, fontSize, exportedAt: new Date().toISOString(), version: '9.0' };
    const dataStr = JSON.stringify(backupData);
    const dataUri = 'data:application/json;charset=utf-8,'+ encodeURIComponent(dataStr);
    const linkElement = document.createElement('a');
    linkElement.setAttribute('href', dataUri);
    linkElement.setAttribute('download', `茶楼数据备份_${localDate()}.json`);
    linkElement.click();
  };

  const handleRestore = (event) => {
    const file = event.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const parsed = validateBackup(JSON.parse(e.target.result));
        if (window.confirm(`检测到 ${parsed.expenses.length} 笔开支、${parsed.financials.length} 条日报。此操作会替换全部当前记录，请先下载当前备份。确定导入吗？`)) {
          localStorage.setItem('tea_house_before_restore', JSON.stringify({ expenses, financials, billingDay, fontSize, version: '9.0' }));
          setExpenses(parsed.expenses);
          setBillingDay(parsed.billingDay ?? 11);
          if (['normal', 'large'].includes(parsed.fontSize)) setFontSize(parsed.fontSize);
          if (parsed.financials) setFinancials(parsed.financials);
          alert("数据恢复成功！");
          setShowSettings(false);
        }
      } catch (error) { alert(`未导入：${error.message}`); }
    };
    reader.onerror = () => alert('读取失败，请重新选择备份文件');
    reader.readAsText(file);
    event.target.value = ''; 
  };

  // =================================================================================
  // 视图渲染
  // =================================================================================
  return (
    <div className={`min-h-screen bg-gray-50 text-gray-900 pb-24 font-sans ${fontSize === 'large' ? 'leading-relaxed' : ''}`}>
      
      {/* Header */}
      <header className="bg-purple-900 text-white p-5 rounded-b-3xl shadow-lg sticky top-0 z-20">
        <div className="flex justify-between items-center mb-3">
          <h1 className="text-lg font-bold flex items-center gap-2">
            <Coffee className="w-5 h-5" /> 
            {activeTab === 'expenses' ? '开支记账' : activeTab === 'financials' ? '财务日报' : '经营参谋'}
          </h1>
          <button onClick={() => setShowSettings(true)}><Settings size={20}/></button>
        </div>
        <div className="flex items-center justify-between bg-purple-800/50 rounded-lg p-2 mb-3">
           <button onClick={() => handleMonthChange(-1)} className="p-1"><ArrowLeft size={16}/></button>
           <div className="text-center">
             <p className="text-xs text-purple-300">当前账期 ({billingDay}日结算)</p>
             <p className="text-sm font-semibold">{currentCycle.label}</p>
           </div>
           <button onClick={() => handleMonthChange(1)} className="p-1"><ArrowRight size={16}/></button>
        </div>
        {activeTab === 'expenses' && (
           <div className="text-center">
             <p className="text-xs text-purple-300">本期总支出</p>
             <div className="text-3xl font-bold">¥{totalExpAmount.toFixed(2)}</div>
             <button onClick={exportExpenseExcel} className="mt-2 bg-purple-700/80 px-3 py-1 rounded-full text-xs flex items-center gap-1 mx-auto">
               <FileSpreadsheet size={12}/> 导出开支表（含备注）
             </button>
           </div>
        )}
        {activeTab === 'financials' && (
           <div className="text-center">
             <p className="text-xs text-green-300">本期净利润</p>
             <div className={`text-4xl font-bold ${totalProfit >= 0 ? 'text-green-400' : 'text-red-300'}`}>
               {totalProfit > 0 ? '+' : ''}¥{totalProfit.toFixed(2)}
             </div>
             <button onClick={exportFinancialExcel} className="mt-2 bg-green-700/80 px-3 py-1 rounded-full text-xs flex items-center gap-1 mx-auto">
               <FileSpreadsheet size={12}/> 导出财务表 (含总计)
             </button>
           </div>
        )}
      </header>

      <OfflineStatus />
      {/* 主内容 */}
      <div className="px-4 mt-4 relative z-10">

        {/* TAB 1: 开支 */}
        {activeTab === 'expenses' && (
          <div className="space-y-4">
            <form onSubmit={handleAddExpense} className="bg-white rounded-xl shadow p-4 space-y-3">
              <div className="grid grid-cols-2 gap-3">
                <input type="date" value={expDate} onChange={e=>setExpDate(e.target.value)} className={`col-span-2 ${inputClass}`}/>
                <div className="col-span-2 relative">
                  <span className="absolute left-3 top-2.5 text-gray-500">¥</span>
                  <input type="number" step="0.01" min="0" placeholder="0.00" value={expAmount} onChange={e=>setExpAmount(e.target.value)} className={`pl-7 col-span-2 font-bold ${inputClass}`}/>
                </div>
                <select value={expCategory} onChange={e=>setExpCategory(e.target.value)} className={`col-span-2 ${inputClass}`}>
                  {INITIAL_CATEGORIES.map(c => <option key={c.id} value={c.id}>{c.icon} {c.name}</option>)}
                </select>
                <input type="text" placeholder="备注..." value={expNote} onChange={e=>setExpNote(e.target.value)} className={`col-span-2 ${inputClass}`}/>
              </div>
              <button type="submit" className={`w-full text-white font-bold py-3 rounded-lg flex justify-center items-center gap-2 mt-2 transition-all ${isSuccess ? 'bg-green-500 scale-95' : 'bg-purple-600'}`}>
                {isSuccess ? '已记入 ✓' : <><Plus size={18}/> 记一笔</>}
              </button>
            </form>
            <div className="space-y-2 pb-10">
              {filteredExpenses.map(item => (
                <div key={item.id} className="bg-white p-3 rounded-lg border border-gray-100 flex justify-between items-center shadow-sm">
                  <div className="flex items-center gap-3">
                    <div className="text-xl">{item.category.icon}</div>
                    <div>
                      <p className={`font-semibold ${fontClass}`}>{item.category.name}</p>
                      <p className="text-xs text-gray-400">{item.date} {item.note && `| ${item.note}`}</p>
                    </div>
                  </div>
                  <div className="flex items-center gap-2">
                    <span className="font-bold">- {item.amount.toFixed(2)}</span>
                    <button onClick={()=>handleDelExpense(item.id)} className="text-gray-300 hover:text-red-500"><Trash2 size={16}/></button>
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}

        {/* TAB 2: 财务 */}
        {activeTab === 'financials' && (
          <div className="space-y-6">
            <form onSubmit={handleAddFinancial} className="bg-white rounded-xl shadow p-4 space-y-3 border-l-4 border-green-500">
              <h3 className="font-bold text-gray-700 flex items-center gap-2 text-sm"><DollarSign size={16} className="text-green-600"/> 录入日报</h3>
              <div className="grid grid-cols-2 gap-3">
                <div className="col-span-2">
                  <label className="text-xs text-gray-500">日期</label>
                  <input type="date" value={finDate} onChange={e=>changeFinancialDate(e.target.value)} className={inputClass}/>
                </div>
                <div><label className="text-xs text-gray-500">营业额 (收入)</label><input type="number" step="0.01" min="0" placeholder="0" value={finRevenue} onChange={e=>setFinRevenue(e.target.value)} className={`text-green-600 font-bold ${inputClass}`}/></div>
                <div><label className="text-xs text-gray-500">机麻返现 (支出)</label><input type="number" step="0.01" min="0" placeholder="0" value={finCashback} onChange={e=>setFinCashback(e.target.value)} className={inputClass}/></div>
                <div><label className="text-xs text-gray-500">手动超时 (收入)</label><input type="number" step="0.01" min="0" placeholder="0" value={finOvertime} onChange={e=>setFinOvertime(e.target.value)} className={inputClass}/></div>
                <div><label className="text-xs text-gray-500">赔偿 (收入)</label><input type="number" step="0.01" min="0" placeholder="0" value={finCompensation} onChange={e=>setFinCompensation(e.target.value)} className={inputClass}/></div>
                <div className="col-span-2 bg-red-50 p-2 rounded-lg border border-red-100">
                  <div className="flex justify-between items-center mb-1">
                    <label className="text-xs text-red-500 font-bold">当日开支明细</label>
                    <span className="text-[10px] text-gray-400">系统已自动提取 (可编辑)</span>
                  </div>
                  <input type="number" step="0.01" min="0" value={finExpense} onChange={e=>setFinExpense(e.target.value)} className={`w-full p-2 mb-2 bg-white rounded border border-red-200 outline-none text-red-600 font-bold ${fontClass}`} placeholder="总金额"/>
                  <textarea value={finDetailNote} onChange={e=>setFinDetailNote(e.target.value)} className="w-full p-2 bg-white border border-red-200 rounded text-xs text-gray-600 outline-none h-16 resize-none" placeholder="例如：茶叶: 200..."/>
                </div>
              </div>
              <button type="submit" className="w-full bg-green-600 text-white font-bold py-2.5 rounded-lg flex justify-center items-center gap-2 mt-2">
                <Save size={18}/> 保存/更新日报
              </button>
            </form>
            <div className="bg-white rounded-xl shadow overflow-hidden mb-10">
               <div className="overflow-x-auto">
                 <table className="w-full text-sm text-left whitespace-nowrap">
                   <thead className="bg-gray-50 text-gray-500 font-medium border-b">
                     <tr><th className="p-3">日期</th><th className="p-3">收入</th><th className="p-3">支出</th><th className="p-3">盈利</th><th className="p-3">操作</th></tr>
                   </thead>
                   <tbody className="divide-y">
                     {financialTableData.length === 0 ? <tr><td colSpan="5" className="p-4 text-center text-gray-400">本期暂无记录</td></tr> : 
                       [...financialTableData].reverse().map(item => (
                         <tr key={item.id}>
                           <td className="p-3">{item.date.slice(5)}</td>
                           <td className="p-3">{(item.revenue+item.overtime+item.compensation).toFixed(0)}</td>
                           <td className="p-3 text-red-400">{(item.cashback+item.expense).toFixed(0)}</td>
                           <td className={`p-3 font-bold ${item.profit>=0?'text-green-600':'text-red-500'}`}>{item.profit.toFixed(0)}</td>
                           <td className="p-3"><button onClick={()=>handleDelFinancial(item.id)}><Trash2 size={14} className="text-gray-300"/></button></td>
                         </tr>
                       ))
                     }
                   </tbody>
                 </table>
               </div>
            </div>
          </div>
        )}

        {/* TAB 3: 分析 */}
        {activeTab === 'analytics' && (
          <div className="space-y-6">
             {/* 1. 六期趋势图 */}
             <div className="bg-white p-5 rounded-xl shadow">
               <h3 className="font-bold text-gray-700 mb-4 flex items-center gap-2"><BarChart2 size={18} className="text-purple-600"/> 近6期经营趋势</h3>
               <div className="h-48 flex items-end justify-between gap-2 pt-4 border-b border-gray-100 relative">
                 <div className="absolute w-full border-t border-gray-200 border-dashed bottom-0 z-0"></div>
                 {chartData.map((d, i) => (
                   <div key={i} className="flex-1 flex flex-col items-center gap-1 z-10 group relative">
                     <div className="w-full flex justify-center items-end gap-1 h-40">
                       <div className="w-3 bg-red-300 rounded-t transition-all hover:bg-red-400" style={{height: `${Math.max((d.expense / chartMax) * 100, 5)}%`}}></div>
                       <div className={`w-3 rounded-t transition-all ${d.profit>=0?'bg-green-400 hover:bg-green-500':'bg-gray-400'}`} style={{height: `${Math.max((Math.abs(d.profit) / chartMax) * 100, 5)}%`}}></div>
                     </div>
                     <span className="text-[10px] text-gray-400">{d.label}</span>
                     <div className="absolute bottom-10 bg-black/80 text-white text-xs p-2 rounded hidden group-hover:block whitespace-nowrap z-20 shadow-lg">
                       <p className="font-bold">{d.fullLabel}</p>
                       <p>收入: {d.revenue.toFixed(0)}</p>
                       <p>支出: {d.expense.toFixed(0)}</p>
                       <p>盈利: {d.profit.toFixed(0)}</p>
                     </div>
                   </div>
                 ))}
               </div>
               <div className="flex justify-center gap-4 mt-4 text-xs text-gray-500">
                  <span className="flex items-center gap-1"><div className="w-2 h-2 bg-red-300 rounded-sm"></div> 总支出</span>
                  <span className="flex items-center gap-1"><div className="w-2 h-2 bg-green-400 rounded-sm"></div> 净利润</span>
               </div>
             </div>

             {/* 2. 经营诊断 */}
             <div className="bg-white p-5 rounded-xl shadow">
               <h3 className="font-bold text-gray-800 mb-3 flex items-center gap-2">
                 <Activity size={18} className="text-blue-600"/> 近三月经营诊断
               </h3>
               {insights ? (
                 <div className="space-y-4">
                   <div className="grid grid-cols-2 gap-4">
                     <div className="bg-blue-50 p-3 rounded-lg border border-blue-100">
                       <p className="text-xs text-blue-400 mb-1">平均月盈利</p>
                       <p className="text-xl font-bold text-blue-700">¥{insights.avgProfit.toFixed(0)}</p>
                     </div>
                     <div className="bg-purple-50 p-3 rounded-lg border border-purple-100">
                       <p className="text-xs text-purple-400 mb-1">本月利润率</p>
                       <p className={`text-xl font-bold ${insights.currentMargin>30?'text-green-600':'text-purple-700'}`}>
                         {insights.currentMargin.toFixed(1)}%
                       </p>
                     </div>
                   </div>
                   <div className="flex items-start gap-3 bg-gray-50 p-3 rounded-lg border border-gray-100">
                      {insights.isGrowing ? <CheckCircle className="text-green-500 mt-0.5" size={20}/> : <AlertTriangle className="text-orange-500 mt-0.5" size={20}/>}
                      <div>
                        <p className="font-bold text-sm text-gray-700">趋势分析</p>
                        <p className="text-xs text-gray-500 mt-1">
                          本月盈利较上月
                          <span className={`font-bold mx-1 ${insights.isGrowing?'text-green-600':'text-orange-500'}`}>
                            {insights.isGrowing ? '增长' : '下降'} ¥{Math.abs(insights.profitTrend).toFixed(0)}
                          </span>
                          。{insights.advice}
                        </p>
                      </div>
                   </div>
                 </div>
               ) : (
                 <div className="text-center py-6 text-gray-400 text-sm bg-gray-50 rounded-lg border border-dashed">
                   数据不足，请至少录入三个月的财务数据以解锁智能分析。
                 </div>
               )}
             </div>

             {/* 3. 本期开支分类条形图 */}
             <div className="bg-white p-5 rounded-xl shadow mb-8">
               <h3 className="font-bold text-gray-700 mb-4 flex items-center gap-2">
                 <List size={18} className="text-orange-500"/> 本期开支分类排行
               </h3>
               <div className="space-y-3">
                 {categoryStats.length === 0 ? (
                   <div className="text-center py-4 text-gray-400 text-sm">本期暂无开支记录</div>
                 ) : (
                   categoryStats.map(cat => (
                     <div key={cat.id}>
                       <div className="flex justify-between text-sm mb-1">
                         <span className="flex items-center gap-2">{cat.icon} {cat.name}</span>
                         <span className="font-bold">¥{cat.value.toFixed(1)}</span>
                       </div>
                       <div className="h-2 w-full bg-gray-100 rounded-full overflow-hidden">
                         <div 
                           className="h-full bg-orange-400 rounded-full transition-all duration-500" 
                           style={{ width: `${totalExpAmount > 0 ? (cat.value / totalExpAmount) * 100 : 0}%` }}
                         ></div>
                       </div>
                     </div>
                   ))
                 )}
               </div>
             </div>
          </div>
        )}

      </div>

      {/* 底部导航 */}
      <div className="fixed bottom-0 left-0 right-0 bg-white border-t border-gray-200 flex justify-around py-3 pb-6 z-50">
        <button onClick={() => setActiveTab('expenses')} className={`flex flex-col items-center gap-1 text-xs ${activeTab==='expenses'?'text-purple-600 font-bold':'text-gray-400'}`}><PieChart size={22} /> 开支</button>
        <button onClick={() => setActiveTab('financials')} className={`flex flex-col items-center gap-1 text-xs ${activeTab==='financials'?'text-green-600 font-bold':'text-gray-400'}`}><DollarSign size={22} /> 财务</button>
        <button onClick={() => setActiveTab('analytics')} className={`flex flex-col items-center gap-1 text-xs ${activeTab==='analytics'?'text-blue-600 font-bold':'text-gray-400'}`}><TrendingUp size={22} /> 分析</button>
      </div>

      {/* 设置面板 */}
      {showSettings && (
        <div className="fixed inset-0 z-[60] flex justify-end">
          <div className="absolute inset-0 bg-black/50 backdrop-blur-sm" onClick={() => setShowSettings(false)}></div>
          <div className="relative bg-white w-3/4 max-w-xs h-full shadow-2xl p-6 flex flex-col gap-6 overflow-y-auto">
            <div className="flex justify-between items-center border-b pb-4">
              <h2 className="text-xl font-bold flex items-center gap-2"><Settings/> 设置</h2>
              <button onClick={() => setShowSettings(false)}><X/></button>
            </div>
            <div>
              <label className="block text-sm font-semibold mb-2">字体大小</label>
              <div className="grid grid-cols-2 gap-2">
                <button onClick={()=>setFontSize('normal')} className={`p-2 border rounded ${fontSize==='normal'?'bg-purple-100 border-purple-500':''}`}>标准</button>
                <button onClick={()=>setFontSize('large')} className={`p-2 border rounded ${fontSize==='large'?'bg-purple-100 border-purple-500':''}`}>大号</button>
              </div>
            </div>
            <div>
              <label className="block text-sm font-semibold mb-2">每月结算日</label>
              <div className="flex gap-2 items-center">
                <input type="number" step="1" min="1" max="28" value={billingDay} onChange={(e) => setBillingDay(Math.min(28, Math.max(1, parseInt(e.target.value) || 1)))} className="w-16 p-2 border rounded text-center"/>
                <span className="text-sm">日开始新账期</span>
              </div>
            </div>
            <div className="bg-purple-50 p-4 rounded-xl border border-purple-100">
              <p className="text-xs text-purple-800 mb-3">数据仅保存在本手机、当前浏览器中。换网址或手机需先下载 JSON 备份，再在新网址导入。建议每天备份。</p>
              <label className="block text-sm font-bold text-purple-900 mb-3 flex items-center gap-2"><RefreshCw size={16}/> 数据安全</label>
              <button onClick={handleBackup} className="w-full mb-3 bg-white border border-purple-200 text-purple-700 font-semibold py-2 rounded-lg flex items-center justify-center gap-2 shadow-sm"><Download size={16}/> 下载备份 (JSON)</button>
              <button onClick={() => fileInputRef.current.click()} className="w-full bg-purple-600 text-white font-semibold py-2 rounded-lg flex items-center justify-center gap-2 shadow-md"><Upload size={16}/> 恢复备份</button>
              <input type="file" ref={fileInputRef} onChange={handleRestore} accept=".json" className="hidden"/>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};

export default App;
