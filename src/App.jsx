import React, { useState, useRef, useEffect } from 'react';
import { 
  Upload, 
  FileSpreadsheet, 
  Play, 
  AlertCircle, 
  CheckCircle2, 
  XCircle,
  Search,
  Filter
} from 'lucide-react';

// 使用 CDN 動態載入 XLSX 函式庫，解決解析錯誤問題
const loadXLSX = () => {
  return new Promise((resolve) => {
    if (window.XLSX) {
      resolve(window.XLSX);
      return;
    }
    const script = document.createElement('script');
    script.src = "https://cdn.sheetjs.com/xlsx-0.20.1/package/dist/xlsx.full.min.js";
    script.onload = () => resolve(window.XLSX);
    document.head.appendChild(script);
  });
};

const App = () => {
  // 狀態管理
  const [daRongFile, setDaRongFile] = useState(null);
  const [tongXingFile, setTongXingFile] = useState(null);
  const [results, setResults] = useState([]);
  const [isComparing, setIsComparing] = useState(false);
  const [errorModal, setErrorModal] = useState({ show: false, message: '' });
  const [searchTerm, setSearchTerm] = useState('');

  const daRongInputRef = useRef(null);
  const tongXingInputRef = useRef(null);

  useEffect(() => {
    loadXLSX(); // 預載入函式庫
  }, []);

  // 檔案上傳處理
  const handleFileUpload = (e, setter) => {
    const file = e.target.files[0];
    if (file) {
      setter(file);
    }
  };

  // 解析 Excel 核心邏輯
  const processExcel = async (file, type) => {
    const XLSX = await loadXLSX();
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const data = new Uint8Array(e.target.result);
          const workbook = XLSX.read(data, { type: 'array' });
          const firstSheetName = workbook.SheetNames[0];
          const worksheet = workbook.Sheets[firstSheetName];
          
          if (type === 'DaRong') {
            // 大榮：第一列為標題
            const jsonData = XLSX.utils.sheet_to_json(worksheet);
            const grouped = {};
            jsonData.forEach(row => {
              // 匹配「商品型號」與「基準數量」
              const model = (row['商品型號'] || '').toString().trim();
              const qty = parseFloat(row['基準數量']) || 0;
              if (model) {
                grouped[model] = (grouped[model] || 0) + qty;
              }
            });
            resolve(grouped);
          } else {
            // 同興：指定從第 7 列 (range: 6) 開始讀取
            const jsonData = XLSX.utils.sheet_to_json(worksheet, { range: 6 });
            const grouped = {};
            jsonData.forEach(row => {
              // 匹配「貨品代號」與「副單位數量」
              const code = (row['貨品代號'] || '').toString().trim();
              const qty = parseFloat(row['副單位數量']) || 0;
              if (code) {
                grouped[code] = (grouped[code] || 0) + qty;
              }
            });
            resolve(grouped);
          }
        } catch (err) {
          reject(err);
        }
      };
      reader.onerror = () => reject(new Error('檔案讀取失敗'));
      reader.readAsArrayBuffer(file);
    });
  };

  // 比對邏輯
  const handleCompare = async () => {
    // 檢查檔案是否存在
    if (!daRongFile) {
      setErrorModal({ show: true, message: '請上傳大榮庫存表Excel檔案' });
      return;
    }
    if (!tongXingFile) {
      setErrorModal({ show: true, message: '請上傳同興庫存表Excel檔案' });
      return;
    }

    setIsComparing(true);
    try {
      const daRongData = await processExcel(daRongFile, 'DaRong');
      const tongXingData = await processExcel(tongXingFile, 'TongXing');

      const allKeys = new Set([...Object.keys(daRongData), ...Object.keys(tongXingData)]);
      const comparisonResults = [];

      allKeys.forEach(key => {
        const daRongQty = daRongData[key] || 0;
        const tongXingQty = tongXingData[key] || 0;
        
        // 比對邏輯：找出相同貨品代號但數量不相同的
        comparisonResults.push({
          id: key,
          daRongQty,
          tongXingQty,
          diff: daRongQty - tongXingQty,
          status: daRongQty === tongXingQty ? '一致' : '不一致'
        });
      });

      // 排序：不一致的排在前面
      comparisonResults.sort((a, b) => {
        if (a.status !== b.status) return a.status === '不一致' ? -1 : 1;
        return a.id.localeCompare(b.id);
      });

      setResults(comparisonResults);
    } catch (err) {
      setErrorModal({ show: true, message: '檔案解析失敗。請確認：大榮表包含「商品型號/基準數量」，同興表第7列包含「貨品代號/副單位數量」。' });
    } finally {
      setIsComparing(false);
    }
  };

  const filteredResults = results.filter(item => 
    item.id.toLowerCase().includes(searchTerm.toLowerCase())
  );

  return (
    <div className="min-h-screen bg-slate-50 p-4 md:p-8 font-sans text-slate-800">
      <div className="max-w-7xl mx-auto">
        {/* 標題區 */}
        <header className="mb-8 flex flex-col md:flex-row md:items-center justify-between gap-4">
          <div>
            <h1 className="text-3xl font-bold text-slate-900 tracking-tight">大榮與同興庫存比對工具</h1>
          </div>
          <div className="flex gap-2 text-xs text-slate-400 bg-white p-2 rounded-lg border border-slate-200 shadow-sm">
            <span className="flex items-center gap-1"><CheckCircle2 size={14} className="text-green-500"/> 自動彙整</span>
            <span className="flex items-center gap-1"><CheckCircle2 size={14} className="text-green-500"/> 支援差異排序</span>
          </div>
        </header>

        {/* 上半部：左右區塊 */}
        <div className="grid grid-cols-1 md:grid-cols-2 gap-6 mb-6">
          {/* 大榮庫存表 */}
          <div className="bg-white rounded-xl shadow-sm border border-slate-200 overflow-hidden transition-all hover:shadow-md">
            <div className="bg-blue-600 px-4 py-3 flex items-center justify-between">
              <h2 className="text-white font-semibold flex items-center gap-2">
                <FileSpreadsheet size={18} /> 大榮庫存表
              </h2>
              {daRongFile && <span className="text-blue-100 text-xs bg-blue-700/50 px-2 py-1 rounded">檔案已就緒</span>}
            </div>
            <div className="p-6">
              <input 
                type="file" 
                accept=".xlsx, .xls" 
                className="hidden" 
                ref={daRongInputRef}
                onChange={(e) => handleFileUpload(e, setDaRongFile)}
              />
              <div 
                onClick={() => daRongInputRef.current.click()}
                className={`border-2 border-dashed rounded-lg p-8 flex flex-col items-center justify-center cursor-pointer transition-colors ${
                  daRongFile ? 'border-blue-200 bg-blue-50' : 'border-slate-200 hover:border-blue-400 hover:bg-slate-50'
                }`}
              >
                <Upload className={daRongFile ? 'text-blue-500' : 'text-slate-400'} size={40} />
                <p className="mt-4 text-sm font-medium text-slate-700 text-center">
                  {daRongFile ? daRongFile.name : '點擊上傳大榮庫存表'}
                </p>
                <p className="mt-1 text-xs text-slate-400">讀取第一個 Sheet: 商品型號 / 基準數量</p>
              </div>
            </div>
          </div>

          {/* 同興庫存表 */}
          <div className="bg-white rounded-xl shadow-sm border border-slate-200 overflow-hidden transition-all hover:shadow-md">
            <div className="bg-emerald-600 px-4 py-3 flex items-center justify-between">
              <h2 className="text-white font-semibold flex items-center gap-2">
                <FileSpreadsheet size={18} /> 同興庫存表
              </h2>
              {tongXingFile && <span className="text-emerald-100 text-xs bg-emerald-700/50 px-2 py-1 rounded">檔案已就緒</span>}
            </div>
            <div className="p-6">
              <input 
                type="file" 
                accept=".xlsx, .xls" 
                className="hidden" 
                ref={tongXingInputRef}
                onChange={(e) => handleFileUpload(e, setTongXingFile)}
              />
              <div 
                onClick={() => tongXingInputRef.current.click()}
                className={`border-2 border-dashed rounded-lg p-8 flex flex-col items-center justify-center cursor-pointer transition-colors ${
                  tongXingFile ? 'border-emerald-200 bg-emerald-50' : 'border-slate-200 hover:border-emerald-400 hover:bg-slate-50'
                }`}
              >
                <Upload className={tongXingFile ? 'text-emerald-500' : 'text-slate-400'} size={40} />
                <p className="mt-4 text-sm font-medium text-slate-700 text-center">
                  {tongXingFile ? tongXingFile.name : '點擊上傳同興庫存表'}
                </p>
                <p className="mt-1 text-xs text-slate-400">讀取第 7-8 列標題: 貨品代號 / 副單位數量</p>
              </div>
            </div>
          </div>
        </div>

        {/* 按鈕區 */}
        <div className="flex justify-center mb-8">
          <button
            onClick={handleCompare}
            disabled={isComparing}
            className={`flex items-center gap-2 px-12 py-4 rounded-full font-bold text-lg shadow-lg transition-all transform active:scale-95 ${
              isComparing 
                ? 'bg-slate-400 cursor-not-allowed' 
                : 'bg-indigo-600 hover:bg-indigo-700 text-white hover:-translate-y-1'
            }`}
          >
            {isComparing ? (
              <div className="animate-spin rounded-full h-5 w-5 border-b-2 border-white"></div>
            ) : (
              <Play size={20} fill="currentColor" />
            )}
            {isComparing ? '處理中...' : '開始比對'}
          </button>
        </div>

        {/* 下半部：比對結果 */}
        <div className="bg-white rounded-xl shadow-lg border border-slate-200 overflow-hidden mb-12">
          <div className="border-b border-slate-100 px-6 py-4 flex flex-col md:flex-row md:items-center justify-between gap-4">
            <h2 className="text-xl font-bold text-slate-800 flex items-center gap-2">
              比對結果 
              {results.length > 0 && (
                <span className="text-sm font-normal bg-slate-100 px-2 py-0.5 rounded-full text-slate-500">
                  共 {results.length} 筆資料
                </span>
              )}
            </h2>
            
            {results.length > 0 && (
              <div className="relative">
                <Search className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" size={16} />
                <input 
                  type="text"
                  placeholder="搜尋型號或代號..."
                  className="pl-9 pr-4 py-2 border border-slate-200 rounded-lg text-sm focus:ring-2 focus:ring-indigo-500 outline-none w-full md:w-64"
                  value={searchTerm}
                  onChange={(e) => setSearchTerm(e.target.value)}
                />
              </div>
            )}
          </div>

          <div className="overflow-x-auto min-h-[300px]">
            {results.length > 0 ? (
              <table className="w-full text-sm text-left border-collapse">
                <thead className="bg-slate-50 text-slate-500 font-medium uppercase tracking-wider text-xs border-b border-slate-200">
                  <tr>
                    <th className="px-6 py-4 border-r border-slate-200">貨品代號 / 型號</th>
                    <th className="px-6 py-4 border-r border-slate-200 text-blue-700">大榮 (基準數量)</th>
                    <th className="px-6 py-4 border-r border-slate-200 text-emerald-700">同興 (副單位數量)</th>
                    <th className="px-6 py-4 border-r border-slate-200">差異數</th>
                    <th className="px-6 py-4">比對狀態</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {filteredResults.map((item, idx) => (
                    <tr key={idx} className={`hover:bg-slate-50 transition-colors ${item.status === '不一致' ? 'bg-rose-50/30' : ''}`}>
                      <td className="px-6 py-4 font-mono font-medium text-slate-900 border-r border-slate-100">
                        {item.id}
                      </td>
                      <td className="px-6 py-4 border-r border-slate-100 text-center font-semibold text-blue-600">
                        {item.daRongQty.toLocaleString()}
                      </td>
                      <td className="px-6 py-4 border-r border-slate-100 text-center font-semibold text-emerald-600">
                        {item.tongXingQty.toLocaleString()}
                      </td>
                      <td className={`px-6 py-4 border-r border-slate-100 text-center font-bold ${item.diff === 0 ? 'text-slate-400' : 'text-rose-500'}`}>
                        {item.diff > 0 ? `+${item.diff}` : item.diff}
                      </td>
                      <td className="px-6 py-4">
                        <span className={`inline-flex items-center gap-1.5 px-3 py-1 rounded-full text-xs font-bold ${
                          item.status === '一致' 
                            ? 'bg-green-100 text-green-700' 
                            : 'bg-rose-100 text-rose-700'
                        }`}>
                          {item.status === '一致' ? <CheckCircle2 size={12}/> : <XCircle size={12}/>}
                          {item.status}
                        </span>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            ) : (
              <div className="flex flex-col items-center justify-center py-24 text-slate-400">
                <Filter size={48} className="opacity-10 mb-4" />
                <p>尚無比對資料，請上傳檔案後點擊比對</p>
              </div>
            )}
          </div>
        </div>
      </div>

      {/* 錯誤 Modal */}
      {errorModal.show && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/60 backdrop-blur-sm">
          <div className="bg-white rounded-2xl shadow-2xl max-w-sm w-full p-6 text-center transform animate-in fade-in zoom-in duration-200">
            <div className="bg-rose-100 text-rose-600 w-16 h-16 rounded-full flex items-center justify-center mx-auto mb-4">
              <AlertCircle size={32} />
            </div>
            <h3 className="text-xl font-bold text-slate-900 mb-2">上傳失敗</h3>
            <p className="text-slate-600 mb-6">{errorModal.message}</p>
            <button 
              onClick={() => setErrorModal({ show: false, message: '' })}
              className="w-full bg-slate-900 text-white font-bold py-3 rounded-xl hover:bg-slate-800 transition-colors"
            >
              我知道了
            </button>
          </div>
        </div>
      )}

      <footer className="max-w-7xl mx-auto pb-10 text-center text-slate-400 text-xs">
        &copy; 庫存核對系統 - 專供內部流程使用
      </footer>
    </div>
  );
};

export default App;