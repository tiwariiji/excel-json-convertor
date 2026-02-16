import React, { useState, useRef } from 'react';

export default function ExcelJSONConverter() {
  const [mode, setMode] = useState('json-to-excel');
  const [theme, setTheme] = useState('light');
  const [currentFile, setCurrentFile] = useState(null);
  const [currentData, setCurrentData] = useState(null);
  const [workbook, setWorkbook] = useState(null);
  const [selectedSheet, setSelectedSheet] = useState(null);
  const [sheetNames, setSheetNames] = useState([]);
  const [jsonInput, setJsonInput] = useState('');
  const [error, setError] = useState('');
  const [warning, setWarning] = useState('');
  const [loading, setLoading] = useState(false);
  const [view, setView] = useState('table');
  const [showPreview, setShowPreview] = useState(false);
  const fileInputRef = useRef(null);

  // Dynamic colors based on theme
  const colors = theme === 'dark' ? {
    primary: '#60a5fa', primaryDark: '#3b82f6', bg: '#111827', bgSecondary: '#1f2937',
    bgTertiary: '#374151', text: '#f9fafb', textSecondary: '#9ca3af', border: '#374151',
    danger: '#f87171', warning: '#fbbf24'
  } : {
    primary: '#3b82f6', primaryDark: '#2563eb', bg: '#ffffff', bgSecondary: '#f9fafb',
    bgTertiary: '#f3f4f6', text: '#111827', textSecondary: '#6b7280', border: '#e5e7eb',
    danger: '#ef4444', warning: '#f59e0b'
  };

  // Flatten nested JSON objects with dot notation
  const flattenObject = (obj, prefix = '') => {
    const flattened = {};
    for (const key in obj) {
      if (obj.hasOwnProperty(key)) {
        const value = obj[key];
        const newKey = prefix ? `${prefix}.${key}` : key;
        if (value !== null && typeof value === 'object' && !Array.isArray(value)) {
          Object.assign(flattened, flattenObject(value, newKey));
        } else if (Array.isArray(value)) {
          flattened[newKey] = JSON.stringify(value);
        } else {
          flattened[newKey] = value;
        }
      }
    }
    return flattened;
  };

  const handleFileSelect = (e) => {
    const file = e.target.files?.[0];
    if (file) processFile(file);
  };

  const handleDrop = (e) => {
    e.preventDefault();
    const file = e.dataTransfer.files?.[0];
    if (file) processFile(file);
  };

  const processFile = (file) => {
    setError('');
    setWarning('');

    if (file.size > 10 * 1024 * 1024) {
      setError('File size exceeds 10MB limit');
      return;
    }

    const ext = file.name.split('.').pop().toLowerCase();
    const validExts = mode === 'json-to-excel' ? ['json'] : ['xlsx', 'xls', 'csv'];

    if (!validExts.includes(ext)) {
      setError(`Invalid file type. Expected: ${validExts.join(', ').toUpperCase()}`);
      return;
    }

    setCurrentFile(file);
    if (mode === 'excel-to-json') {
      readExcelFile(file);
    } else {
      readJSONFile(file);
    }
  };

  const readJSONFile = (file) => {
    setLoading(true);
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const jsonData = JSON.parse(e.target.result);
        setCurrentData(jsonData);
        setError('');
        setLoading(false);
      } catch (err) {
        setError('Invalid JSON file: ' + err.message);
        setLoading(false);
      }
    };
    reader.readAsText(file);
  };

  const readExcelFile = (file) => {
    setLoading(true);
    const reader = new FileReader();
    reader.onload = async (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const XLSX = await import('https://cdn.sheetjs.com/xlsx-0.20.0/package/xlsx.mjs');
        const wb = XLSX.read(data, { type: 'array' });
        setWorkbook(wb);
        setSheetNames(wb.SheetNames);
        
        const firstSheet = wb.SheetNames[0];
        setSelectedSheet(firstSheet);
        const worksheet = wb.Sheets[firstSheet];
        const jsonData = XLSX.utils.sheet_to_json(worksheet);
        
        if (jsonData.length === 0) {
          setWarning('The selected sheet is empty');
        }
        
        setCurrentData(jsonData);
        setError('');
        setLoading(false);
      } catch (err) {
        setError('Error reading Excel file: ' + err.message);
        setLoading(false);
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const handleSheetChange = async (e) => {
    const sheetName = e.target.value;
    setSelectedSheet(sheetName);
    if (workbook) {
      const XLSX = await import('https://cdn.sheetjs.com/xlsx-0.20.0/package/xlsx.mjs');
      const worksheet = workbook.Sheets[sheetName];
      const jsonData = XLSX.utils.sheet_to_json(worksheet);
      setCurrentData(jsonData);
    }
  };

  const handleConvert = async () => {
    setError('');
    setWarning('');

    if (mode === 'json-to-excel') {
      try {
        let data = currentData || JSON.parse(jsonInput);
        if (!Array.isArray(data)) data = [data];
        
        const flatData = data.map(item => flattenObject(item));
        const XLSX = await import('https://cdn.sheetjs.com/xlsx-0.20.0/package/xlsx.mjs');
        const ws = XLSX.utils.json_to_sheet(flatData);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
        
        setWorkbook(wb);
        setCurrentData(flatData);
        setShowPreview(true);
      } catch (err) {
        setError('Conversion error: ' + err.message);
      }
    } else {
      setShowPreview(true);
    }
  };

  const handleDownload = async () => {
    try {
      if (mode === 'json-to-excel') {
        const XLSX = await import('https://cdn.sheetjs.com/xlsx-0.20.0/package/xlsx.mjs');
        const wbout = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
        const blob = new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = 'converted.xlsx';
        a.click();
        URL.revokeObjectURL(url);
      } else {
        const jsonStr = JSON.stringify(currentData, null, 2);
        const blob = new Blob([jsonStr], { type: 'application/json' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = 'converted.json';
        a.click();
        URL.revokeObjectURL(url);
      }
    } catch (err) {
      setError('Download error: ' + err.message);
    }
  };

  const handleCopy = async () => {
    try {
      const jsonStr = JSON.stringify(currentData, null, 2);
      await navigator.clipboard.writeText(jsonStr);
      alert('Copied to clipboard!');
    } catch (err) {
      setError('Failed to copy to clipboard');
    }
  };

  const resetState = () => {
    setCurrentFile(null);
    setCurrentData(null);
    setWorkbook(null);
    setSelectedSheet(null);
    setSheetNames([]);
    setJsonInput('');
    setError('');
    setWarning('');
    setShowPreview(false);
    if (fileInputRef.current) fileInputRef.current.value = '';
  };

  const switchMode = (newMode) => {
    setMode(newMode);
    resetState();
  };

  const canConvert = () => {
    if (mode === 'json-to-excel') {
      return currentFile || jsonInput.trim() !== '';
    }
    return currentData && currentData.length > 0;
  };

  const formatFileSize = (bytes) => {
    if (bytes === 0) return '0 Bytes';
    const k = 1024;
    const sizes = ['Bytes', 'KB', 'MB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return Math.round(bytes / Math.pow(k, i) * 100) / 100 + ' ' + sizes[i];
  };

  return (
    <div className="min-h-screen p-5 transition-all duration-300" style={{ background: colors.bg, color: colors.text }}>
      <div className="max-w-7xl mx-auto">
        {/* Header */}
        <div className="rounded-2xl p-6 mb-6 flex justify-between items-center shadow-sm" style={{ background: colors.bgSecondary }}>
          <h1 className="text-3xl font-bold flex items-center gap-3">
            <span className="text-4xl">📊</span>
            Excel ↔ JSON Converter
          </h1>
          <button 
            onClick={() => setTheme(theme === 'dark' ? 'light' : 'dark')} 
            className="rounded-xl p-2.5 hover:scale-105 transition-transform"
            style={{ background: colors.bgTertiary }}
          >
            <span className="text-2xl">{theme === 'dark' ? '☀️' : '🌙'}</span>
          </button>
        </div>

        {/* Mode Toggle */}
        <div className="flex gap-4 mb-8 p-2 rounded-2xl w-fit" style={{ background: colors.bgSecondary }}>
          <button 
            onClick={() => switchMode('json-to-excel')} 
            className="px-6 py-3 rounded-xl font-semibold transition-all"
            style={{ background: mode === 'json-to-excel' ? colors.primary : 'transparent', color: mode === 'json-to-excel' ? 'white' : colors.textSecondary }}
          >
            <span className="mr-2">📄</span>
            JSON → Excel
          </button>
          <button 
            onClick={() => switchMode('excel-to-json')} 
            className="px-6 py-3 rounded-xl font-semibold transition-all"
            style={{ background: mode === 'excel-to-json' ? colors.primary : 'transparent', color: mode === 'excel-to-json' ? 'white' : colors.textSecondary }}
          >
            <span className="mr-2">📊</span>
            Excel → JSON
          </button>
        </div>

        {/* Upload Section */}
        <div className="rounded-2xl p-8 mb-6" style={{ background: colors.bgSecondary }}>
          {!currentFile && (
            <div 
              onDrop={handleDrop} 
              onDragOver={(e) => e.preventDefault()}
              onClick={() => fileInputRef.current?.click()}
              className="rounded-xl p-12 text-center cursor-pointer transition-all hover:opacity-80"
              style={{ border: `2px dashed ${colors.border}` }}
            >
              <input 
                ref={fileInputRef}
                type="file" 
                onChange={handleFileSelect}
                accept={mode === 'json-to-excel' ? '.json' : '.xlsx,.xls,.csv'}
                className="hidden"
              />
              <div className="text-6xl mb-4">📁</div>
              <h3 className="text-xl font-semibold mb-2">Drop your file here</h3>
              <p className="mb-4" style={{ color: colors.textSecondary }}>or click to browse</p>
              <p className="text-sm" style={{ color: colors.textSecondary }}>
                Supports: <span className="font-semibold" style={{ color: colors.primary }}>
                  {mode === 'json-to-excel' ? 'JSON' : 'XLSX, XLS, CSV'}
                </span>
              </p>
            </div>
          )}

          {currentFile && (
            <div className="rounded-xl p-4 flex items-center gap-4" style={{ background: colors.bgTertiary }}>
              <div className="text-4xl">📄</div>
              <div className="flex-1">
                <p className="font-semibold mb-1">{currentFile.name}</p>
                <p className="text-sm" style={{ color: colors.textSecondary }}>{formatFileSize(currentFile.size)}</p>
              </div>
              <button onClick={resetState} className="px-4 py-2 rounded-lg font-semibold text-white" style={{ background: colors.danger }}>
                Remove
              </button>
            </div>
          )}

          {mode === 'json-to-excel' && !currentFile && (
            <div className="mt-8">
              <div className="flex justify-between items-center mb-3">
                <label className="font-semibold">Or paste your JSON here:</label>
                <button onClick={() => setJsonInput('')} className="font-semibold px-2 py-1 rounded" style={{ color: colors.primary }}>
                  Clear
                </button>
              </div>
              <textarea 
                value={jsonInput}
                onChange={(e) => setJsonInput(e.target.value)}
                placeholder='{"name": "John", "age": 30, "city": "New York"}'
                rows={8}
                className="w-full p-4 rounded-xl font-mono text-sm resize-y"
                style={{ border: `2px solid ${colors.border}`, background: colors.bg, color: colors.text }}
              />
            </div>
          )}

          {sheetNames.length > 1 && (
            <div className="mt-6">
              <label className="block font-semibold mb-2">Select Sheet:</label>
              <select 
                value={selectedSheet || ''} 
                onChange={handleSheetChange} 
                className="w-full p-3 rounded-xl cursor-pointer"
                style={{ border: `2px solid ${colors.border}`, background: colors.bg, color: colors.text }}
              >
                {sheetNames.map(name => (
                  <option key={name} value={name}>{name}</option>
                ))}
              </select>
            </div>
          )}
        </div>

        {/* Error/Warning Messages */}
        {error && (
          <div className="flex items-center gap-3 p-4 rounded-xl mb-6" style={{ background: 'rgba(239, 68, 68, 0.1)', color: colors.danger, border: `2px solid ${colors.danger}` }}>
            <span className="text-2xl">⚠️</span>
            <span>{error}</span>
          </div>
        )}

        {warning && (
          <div className="flex items-center gap-3 p-4 rounded-xl mb-6" style={{ background: 'rgba(245, 158, 11, 0.1)', color: colors.warning, border: `2px solid ${colors.warning}` }}>
            <span className="text-2xl">⚠️</span>
            <span>{warning}</span>
          </div>
        )}

        {/* Convert Button */}
        {canConvert() && !showPreview && (
          <div className="flex justify-center mb-8">
            <button onClick={handleConvert} className="flex items-center gap-2 px-8 py-3.5 rounded-xl text-white font-semibold text-lg hover:-translate-y-0.5 transition-transform" style={{ background: colors.primary }}>
              <span>🔄</span>
              Convert
            </button>
          </div>
        )}

        {/* Preview Section */}
        {showPreview && currentData && currentData.length > 0 && (
          <div className="rounded-2xl p-8" style={{ background: colors.bgSecondary }}>
            <div className="flex justify-between items-center mb-6">
              <h2 className="text-2xl font-bold">Preview</h2>
              <div className="flex gap-2 p-1.5 rounded-lg" style={{ background: colors.bgTertiary }}>
                <button onClick={() => setView('table')} className="px-4 py-2 rounded-lg text-sm font-semibold" style={{ background: view === 'table' ? colors.bg : 'transparent', color: view === 'table' ? colors.text : colors.textSecondary }}>
                  📊 Table
                </button>
                <button onClick={() => setView('json')} className="px-4 py-2 rounded-lg text-sm font-semibold" style={{ background: view === 'json' ? colors.bg : 'transparent', color: view === 'json' ? colors.text : colors.textSecondary }}>
                  📄 JSON
                </button>
              </div>
            </div>

            {view === 'table' ? (
              <div className="overflow-x-auto rounded-xl max-h-[600px] overflow-y-auto" style={{ border: `2px solid ${colors.border}` }}>
                <table className="w-full border-collapse" style={{ background: colors.bg }}>
                  <thead>
                    <tr>
                      {currentData[0] && Object.keys(currentData[0]).map(key => (
                        <th key={key} className="p-3 text-left font-semibold sticky top-0" style={{ background: colors.bgTertiary, borderBottom: `2px solid ${colors.border}` }}>
                          {key}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {currentData.slice(0, 100).map((row, i) => (
                      <tr key={i}>
                        {Object.values(row).map((val, j) => (
                          <td key={j} className="p-3" style={{ borderBottom: `1px solid ${colors.border}` }}>
                            {String(val !== undefined ? val : '')}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            ) : (
              <pre className="rounded-xl p-5 overflow-x-auto max-h-[600px] font-mono text-sm" style={{ background: colors.bg, border: `2px solid ${colors.border}` }}>
                {JSON.stringify(currentData, null, 2)}
              </pre>
            )}

            {currentData.length > 100 && view === 'table' && (
              <p className="mt-4 text-center" style={{ color: colors.textSecondary }}>
                Showing first 100 of {currentData.length} rows
              </p>
            )}

            <div className="flex gap-4 justify-center mt-6">
              {mode === 'excel-to-json' && (
                <button onClick={handleCopy} className="flex items-center gap-2 px-8 py-3.5 rounded-xl font-semibold" style={{ background: colors.bgTertiary, color: colors.text }}>
                  📋 Copy JSON
                </button>
              )}
              <button onClick={handleDownload} className="flex items-center gap-2 px-8 py-3.5 rounded-xl text-white font-semibold" style={{ background: colors.primary }}>
                💾 Download
              </button>
            </div>
          </div>
        )}

        {/* Loading Overlay */}
        {loading && (
          <div className="fixed inset-0 bg-black bg-opacity-70 flex flex-col items-center justify-center z-50">
            <div className="text-6xl mb-4">⏳</div>
            <p className="text-white text-lg font-semibold">Processing...</p>
          </div>
        )}

        {/* Footer */}
        <div className="text-center p-6 text-sm mt-8" style={{ color: colors.textSecondary }}>
          <p>100% client-side conversion • No data sent to servers • Privacy-first</p>
        </div>
      </div>
    </div>
  );
}