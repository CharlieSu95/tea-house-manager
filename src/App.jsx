import React, { useState, useMemo, useEffect } from 'react';
import { Plus, Trash2, Calendar, Coffee, Settings, FileSpreadsheet, X, Menu, AlertCircle } from 'lucide-react';
import * as XLSX from 'xlsx';

// 初始分类设定
const INITIAL_CATEGORIES = [
  { id: 'tea', name: '茶叶', icon: '🍃' },
  { id: 'fruit', name: '水果', icon: '🍎' },
  { id: 'smoke', name: '烟', icon: '🚬' },
  { id: 'water', name: '水费', icon: '💧' },
  { id: 'electric', name: '电费', icon: '⚡' },
  { id: 'drinks', name: '红牛/方便面/可乐', icon: '🥤' },
  { id: 'cards', name: '扑克', icon: '🃏' },
  { id: 'garbage', name: '垃圾袋', icon: '🗑️' },
  { id: 'paper', name: '各种纸', icon: '🧻' },
  { id: 'cleaning', name: '洗手台用品', icon: '🧼' },
  { id: 'dimsum', name: '点心', icon: '🥟' },
  { id: 'parking', name: '停车费', icon: '🅿️' },
  { id: 'cashback', name: '共享返现', icon: '💰' },
  { id: 'others', name: '其他开支', icon: '📝' },
];

const ExpenseTracker = () => {
  // --- 状态管理 ---
  const [expenses, setExpenses] = useState(() => {
    try {
      const saved = localStorage.getItem('my_expenses');
      return saved ? JSON.parse(saved) : [];
    } catch (e) { return []; }
  });
  
  const [billingDay, setBillingDay] = useState(() => {
    return parseInt(localStorage.getItem('billing_day')) || 11;
  });
  const [fontSize, setFontSize] = useState(() => {
    return localStorage.getItem('font_size') || 'normal';
  });

  const [amount, setAmount] = useState('');
  const [note, setNote] = useState('');
  const [category, setCategory] = useState(INITIAL_CATEGORIES[0].id);
  const [date, setDate] = useState(new Date().toISOString().split('T')[0]);
  const [viewDate, setViewDate] = useState(new Date());
  const [showSettings, setShowSettings] = useState(false);

  // --- 持久化监听 ---
  useEffect(() => {
    localStorage.setItem('my_expenses', JSON.stringify(expenses));
  }, [expenses]);
  useEffect(() => { localStorage.setItem('billing_day', billingDay); }, [billingDay]);
  useEffect(() => { localStorage.setItem('font_size', fontSize); }, [fontSize]);

  // --- 核心日期计算 ---
  const currentCycle = useMemo(() => {
    const year = viewDate.getFullYear();
    const month = viewDate.getMonth();
    // 计算账期开始日
    const start = new Date(year, month, billingDay);
    // 计算账期结束日 (下个月的 billingDay - 1天)
    const end = new Date(year, month + 1, billingDay); // 先设为下月结算日
    end.setDate(end.getDate() - 1); // 减一天就是结束日

    return {
      start,
      end,
      label: `${start.getFullYear()}年${start.getMonth() + 1}月${start.getDate()}日 - ${end.getMonth() + 1}月${end.getDate()}日`,
      filename: `茶楼账单_${start.getFullYear()}-${start.getMonth()+1}`
    };
  }, [viewDate, billingDay]);

  // --- 筛选当前账期数据 ---
  const filteredExpenses = useMemo(() => {
    // 归一化时间比较，只比日期
    const startTs = currentCycle.start.setHours(0,0,0,0);
    const endTs = currentCycle.end.setHours(23,59,59,999);

    return expenses.filter(item => {
      const itemTs = new Date(item.date).getTime();
      return itemTs >= startTs && itemTs <= endTs;
    }).sort((a, b) => new Date(b.date) - new Date(a.date));
  }, [expenses, currentCycle]);

  const totalAmount = useMemo(() => filteredExpenses.reduce((sum, item) => sum + item.amount, 0), [filteredExpenses]);

  // --- 操作 ---
  const handleAddExpense = (e) => {
    e.preventDefault();
    if (!amount) return;
    const newExpense = {
      id: Date.now(),
      category: INITIAL_CATEGORIES.find(c => c.id === category),
      amount: parseFloat(amount),
      date: date,
      note: note
    };
    setExpenses([newExpense, ...expenses]);
    setAmount('');
    setNote('');
  };

  const handleDelete = (id) => {
    if (window.confirm('是否确认删掉这笔记录？')) {
      setExpenses(expenses.filter(item => item.id !== id));
    }
  };

  const changeMonth = (offset) => {
    const newDate = new Date(viewDate);
    newDate.setMonth(newDate.getMonth() + offset);
    setViewDate(newDate);
  };

  // --- 🔥 核心升级：导出复杂 Excel ---
  const exportToExcel = () => {
    const wb = XLSX.utils.book_new();

    // ==========================================
    // SHEET 1: 每日总览 (仿照你的截图)
    // ==========================================
    
    // 1. 生成每一天的日期列表
    const allDates = [];
    let curr = new Date(currentCycle.start);
    const end = new Date(currentCycle.end);
    while (curr <= end) {
      allDates.push(new Date(curr).toISOString().split('T')[0]); // "2025-12-11"
      curr.setDate(curr.getDate() + 1);
    }

    // 2. 准备表头: [日期, 茶叶, 水果, ..., 当日总计]
    const headerRow = ['日期', ...INITIAL_CATEGORIES.map(c => c.name), '当日总计'];
    
    // 3. 准备每一行的数据
    const matrixData = allDates.map(dateStr => {
      const row = [dateStr]; // 第一列：日期
      let dailyTotal = 0;

      // 遍历每个分类，计算当天的金额
      INITIAL_CATEGORIES.forEach(cat => {
        // 找到那天、那个分类下的所有账单
        const sum = filteredExpenses
          .filter(e => e.date === dateStr && e.category.id === cat.id)
          .reduce((acc, curr) => acc + curr.amount, 0);
        
        row.push(sum === 0 ? '' : sum); // 如果是0就留空，看起来更清爽
        dailyTotal += sum;
      });

      row.push(dailyTotal); // 最后一列：当日总计
      return row;
    });

    // 4. 准备“底部合计行”
    const footerRow = ['本月分类总计'];
    let grandTotal = 0;
    INITIAL_CATEGORIES.forEach(cat => {
      const catSum = filteredExpenses
        .filter(e => e.category.id === cat.id)
        .reduce((acc, curr) => acc + curr.amount, 0);
      footerRow.push(catSum);
      grandTotal += catSum;
    });
    footerRow.push(grandTotal); // 右下角：全月总计

    // 5. 组合成 Sheet 数据
    const wsMatrixData = [headerRow, ...matrixData, footerRow];
    const wsMatrix = XLSX.utils.aoa_to_sheet(wsMatrixData);

    // 设置列宽
    wsMatrix['!cols'] = [{ wch: 12 }, ...INITIAL_CATEGORIES.map(() => ({ wch: 8 })), { wch: 12 }];

    XLSX.utils.book_append_sheet(wb, wsMatrix, "月度总览表");

    // ==========================================
    // SHEET 2: 流水明细 (查每一笔备注)
    // ==========================================
    const listData = filteredExpenses.map(item => ({
      '日期': item.date,
      '分类': item.category.name,
      '金额': item.amount,
      '备注': item.note || '-'
    }));
    // 加一行总计
    listData.push({ '日期': '总计', '分类': '', '金额': totalAmount, '备注': '' });

    const wsList = XLSX.utils.json_to_sheet(listData);
    wsList['!cols'] = [{ wch: 12 }, { wch: 10 }, { wch: 10 }, { wch: 30 }]; // 备注列宽一点

    XLSX.utils.book_append_sheet(wb, wsList, "流水明细表");

    // 导出文件
    XLSX.writeFile(wb, `${currentCycle.filename}.xlsx`);
  };

  const fontClass = fontSize === 'large' ? 'text-lg' : 'text-base';
  const labelClass = fontSize === 'large' ? 'text-base' : 'text-xs';

  return (
    <div className={`min-h-screen bg-gray-50 font-sans text-gray-900 pb-20 relative ${fontSize === 'large' ? 'leading-relaxed' : ''}`}>
      
      {/* Header */}
      <header className="bg-purple-900 text-white p-5 rounded-b-3xl shadow-lg sticky top-0 z-10">
        <div className="flex justify-between items-center mb-4">
          <h1 className="text-xl font-bold flex items-center gap-2">
            <Coffee className="w-5 h-5" /> 茶楼管家
          </h1>
          <div className="flex gap-2">
            {/* 导出按钮 */}
            <button 
              onClick={exportToExcel}
              className="bg-green-600 hover:bg-green-700 px-3 py-1.5 rounded-full text-xs font-bold flex items-center gap-1 transition-all shadow-md active:scale-95"
            >
              <FileSpreadsheet size={14} /> 导出账单
            </button>
            <button onClick={() => setShowSettings(true)} className="p-1 hover:bg-purple-700 rounded-full">
              <Settings size={20} />
            </button>
          </div>
        </div>
        
        {/* 账期 */}
        <div className="flex items-center justify-between bg-purple-800/50 rounded-lg p-2 mb-2">
          <button onClick={() => changeMonth(-1)} className="p-1 hover:bg-purple-700 rounded"><span className="text-xl">‹</span></button>
          <div className="text-center">
            <p className="text-xs text-purple-300">当前账期 ({billingDay}日结算)</p>
            <p className="text-sm font-semibold">{currentCycle.label}</p>
          </div>
          <button onClick={() => changeMonth(1)} className="p-1 hover:bg-purple-700 rounded"><span className="text-xl">›</span></button>
        </div>
        <div className="text-center">
          <div className="text-4xl font-bold tracking-tight">¥{totalAmount.toFixed(2)}</div>
        </div>
      </header>

      {/* 记账表单 */}
      <div className="px-4 -mt-6 relative z-0">
        <form onSubmit={handleAddExpense} className="bg-white rounded-xl shadow-md p-4 space-y-3">
          <div className="grid grid-cols-2 gap-3">
            <div className="col-span-2">
               <label className={`block text-gray-500 mb-1 ${labelClass}`}>日期</label>
               <input type="date" value={date} onChange={(e) => setDate(e.target.value)}
                className={`w-full p-2 bg-gray-50 rounded-lg border outline-none focus:border-purple-500 ${fontClass}`} />
            </div>
            <div className="col-span-2">
               <label className={`block text-gray-500 mb-1 ${labelClass}`}>金额</label>
               <div className="relative">
                  <span className="absolute left-3 top-2.5 text-gray-500">¥</span>
                  <input type="number" value={amount} onChange={(e) => setAmount(e.target.value)} placeholder="0.00"
                    className={`w-full pl-7 p-2 bg-gray-50 rounded-lg font-bold outline-none focus:ring-2 focus:ring-purple-500 ${fontClass}`} />
               </div>
            </div>
            <div className="col-span-2">
              <label className={`block text-gray-500 mb-1 ${labelClass}`}>分类</label>
              <select value={category} onChange={(e) => setCategory(e.target.value)}
                className={`w-full p-2 bg-gray-50 rounded-lg border outline-none ${fontClass}`}>
                {INITIAL_CATEGORIES.map(cat => <option key={cat.id} value={cat.id}>{cat.icon} {cat.name}</option>)}
              </select>
            </div>
            <div className="col-span-2">
              <label className={`block text-gray-500 mb-1 ${labelClass}`}>备注 (选填)</label>
              <input type="text" value={note} onChange={(e) => setNote(e.target.value)} placeholder="输入备注..."
                className={`w-full p-2 bg-gray-50 rounded-lg border outline-none focus:border-purple-500 ${fontClass}`} />
            </div>
          </div>
          <button type="submit" className="w-full bg-purple-600 text-white font-bold py-3 rounded-lg shadow active:scale-95 transition-transform flex justify-center items-center gap-2 mt-2">
            <Plus size={20} /> 记一笔
          </button>
        </form>
      </div>

      {/* 流水列表 */}
      <div className="px-4 mt-6">
        <h3 className="text-gray-500 font-medium mb-3 ml-1 text-sm">最新流水</h3>
        <div className="space-y-3">
          {filteredExpenses.length === 0 ? (
            <div className="text-center text-gray-400 py-8 text-sm">暂无记录</div>
          ) : (
            filteredExpenses.map((item) => (
              <div key={item.id} className="bg-white p-3 rounded-lg border border-gray-100 shadow-sm relative">
                <div className="flex justify-between items-start mb-1">
                  <div className="flex items-center gap-2">
                    <div className="w-8 h-8 rounded-full bg-purple-50 flex items-center justify-center text-lg">{item.category.icon}</div>
                    <div>
                      <p className={`font-semibold text-gray-800 ${fontClass}`}>{item.category.name}</p>
                      <p className="text-xs text-gray-400">{item.date}</p>
                    </div>
                  </div>
                  <span className={`font-bold text-gray-900 ${fontClass}`}>- {item.amount.toFixed(2)}</span>
                </div>
                {item.note && (
                  <div className="ml-10 mt-1 p-1.5 bg-gray-50 rounded text-xs text-gray-600 flex items-start gap-1">
                    <span className="opacity-50">📝</span> {item.note}
                  </div>
                )}
                <button onClick={() => handleDelete(item.id)} className="absolute bottom-2 right-2 text-gray-300 hover:text-red-500 p-1">
                  <Trash2 size={16} />
                </button>
              </div>
            ))
          )}
        </div>
      </div>

      {/* 侧边设置栏 */}
      {showSettings && (
        <div className="fixed inset-0 z-50 flex justify-end">
          <div className="absolute inset-0 bg-black/50 backdrop-blur-sm" onClick={() => setShowSettings(false)}></div>
          <div className="relative bg-white w-3/4 max-w-xs h-full shadow-2xl p-6 flex flex-col gap-6 animate-in slide-in-from-right duration-300">
            <div className="flex justify-between items-center border-b pb-4">
              <h2 className="text-xl font-bold text-gray-800 flex items-center gap-2"><Settings className="text-purple-600"/> 设置</h2>
              <button onClick={() => setShowSettings(false)} className="text-gray-400 hover:text-gray-600"><X size={24}/></button>
            </div>
            <div>
              <label className="block text-sm font-semibold text-gray-700 mb-2">每月结算日</label>
              <div className="flex gap-2 items-center">
                <input type="number" min="1" max="28" value={billingDay} onChange={(e) => setBillingDay(parseInt(e.target.value))}
                  className="w-16 p-2 border rounded-lg text-center font-bold text-purple-700 focus:ring-2 focus:ring-purple-500 outline-none" />
                <span className="text-sm text-gray-500">日开始新账期</span>
              </div>
            </div>
            <div>
              <label className="block text-sm font-semibold text-gray-700 mb-2">字体大小</label>
              <div className="grid grid-cols-2 gap-3">
                <button onClick={() => setFontSize('normal')} className={`p-3 rounded-lg border text-sm ${fontSize === 'normal' ? 'bg-purple-100 border-purple-500 text-purple-900' : 'border-gray-200'}`}>标准</button>
                <button onClick={() => setFontSize('large')} className={`p-3 rounded-lg border text-lg ${fontSize === 'large' ? 'bg-purple-100 border-purple-500 text-purple-900' : 'border-gray-200'}`}>大号</button>
              </div>
            </div>
            <div className="mt-auto pt-6 border-t text-center text-xs text-gray-300">Designed by Charlie Su</div>
          </div>
        </div>
      )}
    </div>
  );
};

export default ExpenseTracker;