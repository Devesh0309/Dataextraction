import React, { useState, useEffect } from 'react';
import * as XLSX from 'xlsx';
import { DataGrid } from '@mui/x-data-grid'; // MUI DataGrid Import
import { 
  LayoutDashboard, 
  Upload, 
  FileText, 
  Settings, 
  CheckCircle, 
  Clock, 
  AlertCircle, 
  BarChart3, 
  Search, 
  X, 
  ChevronRight, 
  Loader2,
  RefreshCw,
  Database,
  Download,
  History,
  ArrowRight,
  Eye
} from 'lucide-react';

// --- LOCAL DATA IMPORT ---
// Ensure this file exists in your src folder or adjust path accordingly
// If the file is missing, the app will default to an empty array without crashing
let bulkDataRaw = [];
try {
  bulkDataRaw = require('./bulk_export_20251205_184353.json');
} catch (e) {
  console.warn("Local JSON file not found. History view will be empty.");
}

// Ensure bulkData is an array even if import fails or file structure differs
const bulkData = Array.isArray(bulkDataRaw) ? bulkDataRaw : [];

// --- Constants ---
const DEFAULT_BASE_URL = "https://api.doc-analyzer.bitxiatech.com"; 
const DEFAULT_PROJECT_ID = "68cbb926d7fd7fbf19a9945f"; 
const DEFAULT_DOC_TYPE_ID = "68cbbcc748a2a9f7fa16ec16"; 

// --- Components ---

const Card = ({ children, className = "" }) => (
  <div className={`bg-white rounded-xl border border-slate-200 shadow-sm ${className}`}>
    {children}
  </div>
);

const Badge = ({ status }) => {
  const styles = {
    completed: "bg-emerald-100 text-emerald-700 border-emerald-200",
    processing: "bg-blue-100 text-blue-700 border-blue-200",
    pending: "bg-amber-100 text-amber-700 border-amber-200",
    failed: "bg-red-100 text-red-700 border-red-200",
  };
  
  const icons = {
    completed: <CheckCircle size={14} className="mr-1" />,
    processing: <Loader2 size={14} className="mr-1 animate-spin" />,
    pending: <Clock size={14} className="mr-1" />,
    failed: <AlertCircle size={14} className="mr-1" />,
  };

  const normalizedStatus = status?.toLowerCase() || 'pending';

  return (
    <span className={`inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-medium border ${styles[normalizedStatus] || styles.pending}`}>
      {icons[normalizedStatus]}
      {status || 'Unknown'}
    </span>
  );
};

const StatCard = ({ title, value, icon: Icon, colorClass }) => (
  <Card className="p-4 flex items-center justify-between transition-all hover:shadow-md">
    <div>
      <p className="text-xs font-medium text-slate-500 mb-1">{title}</p>
      <h3 className="text-xl font-bold text-slate-900">{value}</h3>
    </div>
    <div className={`p-2 rounded-full ${colorClass} bg-opacity-10`}>
      <Icon className={colorClass.replace('bg-', 'text-')} size={20} />
    </div>
  </Card>
);

const SimpleTableRenderer = ({ content }) => {
  if (!content) return null;
  // Basic cleanup to handle common markdown table issues
  const lines = content.trim().split('\n').filter(line => line.trim());
  if (lines.length < 2) return <div className="whitespace-pre-wrap">{content}</div>;
  
  const parseRow = (rowStr) => rowStr.split('|').filter(cell => cell !== '').map(c => c.trim());
  
  // Try to find the header row (usually the first one)
  const headers = parseRow(lines[0]);
  
  // Filter out separator lines like "|---|---|"
  const bodyRows = lines.slice(1).filter(line => !line.match(/^\|?[\s-]+\|?$/));

  return (
    <div className="overflow-x-auto border border-slate-200 rounded-lg mt-2 mb-1 bg-white">
      <table className="min-w-full divide-y divide-slate-200 text-xs sm:text-sm">
        <thead className="bg-slate-50">
          <tr>
            {headers.map((h, i) => (
              <th key={i} className="px-3 py-2 text-left font-semibold text-slate-600 uppercase tracking-wider">
                {h}
              </th>
            ))}
          </tr>
        </thead>
        <tbody className="divide-y divide-slate-100">
          {bodyRows.map((line, i) => {
            const cells = parseRow(line);
            return (
              <tr key={i} className="hover:bg-slate-50 transition-colors">
                {cells.map((cell, j) => (
                  <td key={j} className="px-3 py-2 whitespace-normal text-slate-700 align-top">
                    {cell}
                  </td>
                ))}
              </tr>
            );
          })}
        </tbody>
      </table>
    </div>
  );
};

// --- New Component: Circular Progress Meter ---
const CircularProgress = ({ percentage, size = 60, strokeWidth = 5 }) => {
    const radius = (size - strokeWidth) / 2;
    const circumference = radius * 2 * Math.PI;
    const offset = circumference - (percentage / 100) * circumference;
  
    // Dynamic color based on score
    let colorClass = "text-emerald-500";
    if (percentage < 50) colorClass = "text-red-500";
    else if (percentage < 80) colorClass = "text-amber-500";
  
    return (
      <div className="relative flex items-center justify-center" style={{ width: size, height: size }}>
        {/* SVG Container */}
        <svg className="transform -rotate-90 w-full h-full">
          {/* Background Circle */}
          <circle
            className="text-slate-200"
            strokeWidth={strokeWidth}
            stroke="currentColor"
            fill="transparent"
            r={radius}
            cx={size / 2}
            cy={size / 2}
          />
          {/* Progress Circle */}
          <circle
            className={`${colorClass} transition-all duration-1000 ease-out`}
            strokeWidth={strokeWidth}
            strokeDasharray={circumference}
            strokeDashoffset={offset}
            strokeLinecap="round"
            stroke="currentColor"
            fill="transparent"
            r={radius}
            cx={size / 2}
            cy={size / 2}
          />
        </svg>
        {/* Percentage Text */}
        <div className="absolute flex flex-col items-center justify-center">
          <span className="text-sm font-bold text-slate-800">
            {Math.round(percentage)}%
          </span>
        </div>
      </div>
    );
  };

// --- Main Application ---

export default function App() {
  // --- State ---
  const [view, setView] = useState('dashboard'); 
  const [apiKey, setApiKey] = useState('');
  const [projectId, setProjectId] = useState(DEFAULT_PROJECT_ID);
  const [docTypeId, setDocTypeId] = useState(DEFAULT_DOC_TYPE_ID);
    
  const [summary, setSummary] = useState(null);
  const [recentRequests, setRecentRequests] = useState([]);
  const [loading, setLoading] = useState(false); // List loading
  const [detailsLoading, setDetailsLoading] = useState(false); // Specific item loading
  const [error, setError] = useState(null);
    
  const [selectedRequest, setSelectedRequest] = useState(null);

  // --- API Helpers ---
  const getHeaders = () => ({
    'Authorization': `Bearer ${apiKey}`, 
  });

  const handleApiError = (err) => {
    console.error("❌ [API ERROR]:", err);
    setError(err.message || "An unexpected error occurred");
    setTimeout(() => setError(null), 5000);
  };

  // --- Excel Export Helper ---
  const handleDownloadExcel = () => {
    if (!selectedRequest) return;
    const data = selectedRequest;
    // FIX: Support both extracted_data (API) and extracted_fields (JSON)
    const extractionSource = data.extracted_data || data.extracted_fields;

    const ws_data = [];
    ws_data.push(["Field / Key", "Value / Content", "Confidence"]);

    ws_data.push(["METADATA", "", ""]);
    ws_data.push(["File Name", data.file_name, ""]);
    ws_data.push(["Request ID", data.request_id, ""]);
    ws_data.push(["Status", data.status || "completed", ""]); 
    ws_data.push(["File Type", data.file_type || "N/A", ""]);
    ws_data.push(["Upload Date", data.requested_at || data.created_at, ""]);
    ws_data.push(["Processing Time", `${data.processing_time || 0}s`, ""]);
    ws_data.push(["", "", ""]); 

    if (extractionSource) {
        ws_data.push(["EXTRACTED DATA", "", ""]);

        Object.entries(extractionSource).forEach(([key, content]) => {
            // Skip metadata keys inside the extraction object
            if (['overall_confidence_score', 'processing_time', 'api_key_used'].includes(key)) return;

            // Handle both structure types
            let cellValue = content;
            let cellConf = "N/A";
            let annexInfo = "";

            if (typeof content === 'object' && content !== null) {
                cellValue = content.value;
                cellConf = content.confidence_score ? (content.confidence_score * 100).toFixed(2) + '%' : "N/A";
                annexInfo = content.annexture_info || "";
            }

            const stringValue = String(cellValue || "");
            const isTable = stringValue.includes('|') && stringValue.includes('\n') && stringValue.trim().length > 0;
            
            // Check Annex info for table as well
            const isAnnexTable = annexInfo.includes('|') && annexInfo.includes('\n');

            // 1. Add Main Value
            if (isTable) {
                ws_data.push([key, "(See Table Below)", cellConf]);
                addTableToSheet(stringValue, ws_data);
            } else {
                ws_data.push([key, stringValue, cellConf]);
            }

            // 2. Add Annexure Info if present
            if (annexInfo) {
                 if (isAnnexTable) {
                    ws_data.push([key + " (Details)", "(See Table Below)", ""]);
                    addTableToSheet(annexInfo, ws_data);
                 } else {
                    ws_data.push([key + " (Details)", annexInfo, ""]);
                 }
            }
        });

        // Handle Overall Score Logic for both structures
        let overallScore = 0;
        if(data.extracted_data && data.extracted_data.overall_confidence_score) {
            overallScore = data.extracted_data.overall_confidence_score;
        } else if (data.extracted_fields && data.extracted_fields.overall_confidence_score) {
             overallScore = data.extracted_fields.overall_confidence_score.value || 0;
        }

        if (overallScore) {
            ws_data.push(["", "", ""]);
            ws_data.push(["Overall Confidence", (parseFloat(overallScore) * 100).toFixed(2) + '%', ""]);
        }
    }

    const worksheet = XLSX.utils.aoa_to_sheet(ws_data);
    const wscols = [{ wch: 30 }, { wch: 40 }, { wch: 15 }, { wch: 15 }, { wch: 15 }, { wch: 15 }];
    worksheet['!cols'] = wscols;

    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Extraction Results");
    
    const fileName = `Extraction_${data.file_name || 'doc'}_${new Date().getTime()}.xlsx`;
    XLSX.writeFile(workbook, fileName);
  };

  // Helper for Excel Export Table Parsing
  const addTableToSheet = (tableString, ws_data) => {
    const lines = tableString.trim().split('\n');
    const tableRows = lines
        .filter(line => !line.match(/^\|?[\s-]+\|?$/)) 
        .map(line => {
            const cells = line.split('|');
            if (cells.length > 0 && cells[0].trim() === '') cells.shift();
            if (cells.length > 0 && cells[cells.length - 1].trim() === '') cells.pop();
            return cells.map(c => c.trim());
        });
    tableRows.forEach(row => {
        ws_data.push(["", ...row]); 
    });
    ws_data.push(["", "", ""]); 
  };

  // --- Actions ---

  const fetchSummary = async () => {
    if (!apiKey) return;
    try {
      const res = await fetch(`${DEFAULT_BASE_URL}/api/v1/processing/summary?project_id=${projectId}`, { headers: getHeaders() });
      if (!res.ok) throw new Error(`Summary fetch failed: ${res.status}`);
      setSummary(await res.json());
    } catch (err) {
      handleApiError(err);
    }
  };

  const fetchRequests = async () => {
    if (!apiKey) return;
    const url = `${DEFAULT_BASE_URL}/api/v1/processing/?project_id=${projectId}&limit=50`; 
    setLoading(true);
    try {
      const res = await fetch(url, { headers: getHeaders() });
      if (!res.ok) throw new Error(`List fetch failed: ${res.status}`);
      const data = await res.json();
      setRecentRequests(Array.isArray(data) ? data : []);
    } catch (err) {
      handleApiError(err);
      setRecentRequests([]);
    } finally {
      setLoading(false);
    }
  };

  const fetchRequestDetails = async (id) => {
    if (!apiKey || !id) return;
    const url = `${DEFAULT_BASE_URL}/api/v1/processing/${id}`;
    setDetailsLoading(true);
    try {
      const res = await fetch(url, { headers: getHeaders() });
      if (!res.ok) throw new Error(`Detail fetch failed: ${res.status}`);
      const data = await res.json();
      setSelectedRequest(data); 
    } catch (err) {
      handleApiError(err);
    } finally {
      setDetailsLoading(false);
    }
  };

  const uploadDocument = async (file) => {
    if (!apiKey) {
      setError("Please configure API Key in Settings first.");
      return;
    }
    
    const url = `${DEFAULT_BASE_URL}/api/v1/processing/`;
    const formData = new FormData();
    formData.append('project_id', projectId);
    formData.append('document_type_id', docTypeId);
    formData.append('file', file);
    formData.append('force_refresh', 'false');

    try {
      const res = await fetch(url, {
        method: 'POST',
        headers: getHeaders(),
        body: formData
      });
      
      if (!res.ok) {
        const errData = await res.json();
        throw new Error(errData.error || "Upload failed");
      }
      
      const data = await res.json(); 
      console.log("✅ [API DATA] Upload Success:", data);

      setSelectedRequest(data);
      fetchSummary();
      fetchRequests();
    } catch (err) {
      handleApiError(err);
    }
  };

  // --- POLLING LOGIC ---
  useEffect(() => {
    let interval;
    if (view === 'dashboard' && apiKey) {
      const hasPending = recentRequests.some(r => ['pending', 'processing'].includes(r.status));
      const currentProcessing = selectedRequest && !selectedRequest.isLocal && ['pending', 'processing'].includes(selectedRequest.status);

      if (hasPending || currentProcessing) {
        interval = setInterval(() => {
            fetchRequests(); 
            if (selectedRequest && !selectedRequest.isLocal) {
                fetchRequestDetails(selectedRequest.request_id);
            }
        }, 4000); 
      }
    }
    return () => clearInterval(interval);
  }, [view, apiKey, recentRequests, selectedRequest]);

  // Initial Load
  useEffect(() => {
    if (apiKey) {
      fetchSummary();
      fetchRequests();
    }
  }, [apiKey, projectId]);

  // --- Components ---

  const SidebarItem = ({ id, icon: Icon, label }) => (
    <button
      onClick={() => setView(id)}
      className={`w-full flex items-center space-x-3 px-4 py-3 text-sm font-medium rounded-lg transition-colors ${
        view === id 
          ? 'bg-blue-50 text-blue-700' 
          : 'text-slate-600 hover:bg-slate-50 hover:text-slate-900'
      }`}
    >
      <Icon size={20} />
      <span>{label}</span>
    </button>
  );

  const UploadCard = () => {
    const [dragActive, setDragActive] = useState(false);
    const handleDrag = (e) => {
      e.preventDefault(); e.stopPropagation();
      if (e.type === "dragenter" || e.type === "dragover") setDragActive(true);
      else if (e.type === "dragleave") setDragActive(false);
    };
    const handleDrop = (e) => {
      e.preventDefault(); e.stopPropagation(); setDragActive(false);
      if (e.dataTransfer.files && e.dataTransfer.files[0]) uploadDocument(e.dataTransfer.files[0]);
    };

    return (
        <Card className="p-4 text-center transition-all relative overflow-hidden">
            <div 
                className={`border-2 border-dashed rounded-lg p-6 transition-all ${
                dragActive ? "border-blue-500 bg-blue-50" : "border-slate-200 hover:border-blue-400 hover:bg-slate-50"
                }`}
                onDragEnter={handleDrag} onDragLeave={handleDrag} onDragOver={handleDrag} onDrop={handleDrop}
            >
                <div className="w-10 h-10 bg-blue-100 text-blue-600 rounded-full flex items-center justify-center mx-auto mb-3">
                    <Upload size={20} />
                </div>
                <h3 className="text-sm font-semibold text-slate-900 mb-1">Upload Document</h3>
                <p className="text-xs text-slate-500 mb-4">Drag & drop PDF here</p>
                
                <input type="file" id="file-upload" className="hidden" accept=".pdf" onChange={(e) => e.target.files[0] && uploadDocument(e.target.files[0])} />
                <label htmlFor="file-upload" className="inline-flex cursor-pointer items-center px-4 py-2 bg-blue-600 hover:bg-blue-700 text-white text-xs font-medium rounded-md transition-colors">
                    Browse Files
                </label>
            </div>
        </Card>
    );
  };

  const HistoryView = () => {
    const columns = [
      { 
        field: 'file_name', 
        headerName: 'Document Name', 
        flex: 1, 
        minWidth: 200,
        renderCell: (params) => (
          <div className="flex items-center text-slate-900 font-medium">
             <FileText size={16} className="text-slate-400 mr-2" />
             {params.value}
          </div>
        )
      },
      { 
        field: 'status', 
        headerName: 'Status', 
        width: 130,
        renderCell: (params) => <Badge status={params.value || 'completed'} /> // Default to completed for local history
      },
      { 
        field: 'created_at', 
        headerName: 'Date', 
        width: 180,
        valueFormatter: (value) => {
            if(!value) return '';
            return new Date(value).toLocaleString();
        }
      },
      { 
        field: 'request_id', 
        headerName: 'Request ID', 
        width: 150,
        renderCell: (params) => (
          <span className="text-slate-400 font-mono text-xs">{params.value ? params.value.substring(0, 8) + '...' : ''}</span>
        )
      },
      {
        field: 'actions',
        headerName: 'Actions',
        width: 120,
        sortable: false,
        renderCell: (params) => (
            <button 
                onClick={(e) => {
                    e.stopPropagation(); 
                    setSelectedRequest({ ...params.row, isLocal: true });
                    setView('dashboard'); 
                }}
                className="text-blue-600 hover:text-blue-900 font-medium text-xs flex items-center py-2"
            >
                <Eye size={16} className="mr-1" /> View
            </button>
        )
      }
    ];

    const rows = bulkData.map((item, index) => ({
        id: item.request_id || index,
        ...item
    }));

    return (
      <div className="flex flex-col h-full">
        <div className="flex justify-between items-center mb-6">
            <div>
                <h2 className="text-2xl font-bold text-slate-900">Document History (Local Archive)</h2>
                <p className="text-sm text-slate-500 mt-1">Viewing {rows.length} records from bulk export.</p>
            </div>
             <button className="flex items-center gap-2 px-4 py-2 bg-white border border-slate-200 text-slate-600 rounded-lg hover:bg-slate-50 text-sm font-medium">
                <Database size={16} /> Source: Local JSON
            </button>
        </div>

        <Card className="flex-1 overflow-hidden flex flex-col p-1">
            <div style={{ height: '100%', width: '100%' }}>
                <DataGrid
                    rows={rows}
                    columns={columns}
                    initialState={{
                        pagination: {
                            paginationModel: { page: 0, pageSize: 25 },
                        },
                    }}
                    pageSizeOptions={[10, 25, 50, 100]}
                    checkboxSelection={false}
                    disableRowSelectionOnClick
                    sx={{
                        border: 'none',
                        '& .MuiDataGrid-cell': { borderColor: '#f1f5f9' },
                        '& .MuiDataGrid-columnHeaders': {
                            backgroundColor: '#f8fafc',
                            borderBottom: '1px solid #e2e8f0',
                            color: '#64748b',
                            fontWeight: 600,
                            textTransform: 'uppercase',
                            fontSize: '0.75rem',
                        },
                        '& .MuiDataGrid-row:hover': { backgroundColor: '#f8fafc' }
                    }}
                />
            </div>
        </Card>
      </div>
    );
  };

  const DashboardView = () => {

    // Helper to calculate confidence regardless of structure
    const getConfidenceScore = (req) => {
        if (!req) return 0;
        let score = 0;
        if (req.extracted_data?.overall_confidence_score) {
            score = req.extracted_data.overall_confidence_score;
        } 
        else if (req.extracted_fields?.overall_confidence_score?.value) {
            score = req.extracted_fields.overall_confidence_score.value;
        }
        return score ? (parseFloat(score) * 100) : 0;
    };

    // Helper to detect and render text OR markdown table
    const renderTextOrTable = (content) => {
        if (!content) return null;
        const strContent = String(content);
        const isTable = strContent.includes('|') && strContent.includes('\n');
        return isTable ? <SimpleTableRenderer content={strContent} /> : <div className="whitespace-pre-wrap">{strContent}</div>;
    };

    const extractionSource = selectedRequest ? (selectedRequest.extracted_data || selectedRequest.extracted_fields) : null;

    return (
    <div className="flex flex-col h-full space-y-6">
        {/* 1. Stats Row */}
        <div className="grid grid-cols-2 md:grid-cols-4 gap-4 flex-shrink-0">
            <StatCard title="Total" value={summary?.total_requests || 0} icon={Database} colorClass="bg-blue-500 text-white" />
            <StatCard title="Completed" value={summary?.completed_requests || 0} icon={CheckCircle} colorClass="bg-emerald-500 text-white" />
            <StatCard title="Pending" value={(summary?.pending_requests || 0) + (summary?.processing_requests || 0)} icon={Clock} colorClass="bg-amber-500 text-white" />
            <StatCard title="Avg Time" value={summary?.average_processing_time || 0} icon={BarChart3} colorClass="bg-indigo-500 text-white" />
        </div>

        {/* 2. Main Content Area */}
        <div className="flex-1 flex flex-col lg:flex-row gap-6 min-h-0 overflow-hidden">
            
            {/* Left Column: Upload + Recent API Files */}
            <div className="w-full lg:w-1/3 flex flex-col gap-4 min-h-0">
                <UploadCard />

                <Card className="flex-1 flex flex-col overflow-hidden">
                    <div className="px-4 py-3 border-b border-slate-100 flex justify-between items-center bg-slate-50">
                        <h3 className="font-semibold text-sm text-slate-700">Live API - Recent Files</h3>
                        <button onClick={fetchRequests} className="text-slate-400 hover:text-blue-600 transition-colors">
                            <RefreshCw size={14} className={loading ? "animate-spin" : ""} />
                        </button>
                    </div>
                    <div className="flex-1 overflow-y-auto">
                        <table className="w-full text-left text-sm">
                            <tbody className="divide-y divide-slate-100">
                                {recentRequests.map((req) => (
                                    <tr 
                                        key={req.request_id} 
                                        onClick={() => fetchRequestDetails(req.request_id)}
                                        className={`cursor-pointer transition-colors ${selectedRequest?.request_id === req.request_id ? 'bg-blue-50' : 'hover:bg-slate-50'}`}
                                    >
                                        <td className="px-4 py-3">
                                            <div className="flex items-center justify-between">
                                                <div className="truncate max-w-[120px] font-medium text-slate-700">{req.file_name}</div>
                                                <Badge status={req.status} />
                                            </div>
                                            <div className="text-[10px] text-slate-400 mt-1">{new Date(req.requested_at).toLocaleTimeString()} &bull; {new Date(req.requested_at).toLocaleDateString()}</div>
                                        </td>
                                    </tr>
                                ))}
                                {recentRequests.length === 0 && !loading && (
                                    <tr><td className="px-4 py-8 text-center text-slate-400 text-xs">No recent live files</td></tr>
                                )}
                            </tbody>
                        </table>
                    </div>
                </Card>
            </div>

            {/* Right Column: Results / Details */}
            <div className="w-full lg:w-2/3 flex flex-col min-h-0">
                {selectedRequest ? (
                    <Card className="flex-1 flex flex-col overflow-hidden shadow-md border-blue-200">
                        {/* Header */}
                        <div className="px-6 py-4 border-b border-slate-100 flex items-center justify-between bg-white">
                             <div className="truncate">
                                <h2 className="text-lg font-bold text-slate-800 truncate">
                                    {selectedRequest.file_name || "Document Details"}
                                </h2>
                                <div className="flex items-center gap-2">
                                    <p className="text-xs text-slate-500 font-mono">{selectedRequest.request_id}</p>
                                    {selectedRequest.isLocal && (
                                        <span className="bg-slate-100 text-slate-600 text-[10px] px-2 py-0.5 rounded-full border border-slate-200">Local Archive</span>
                                    )}
                                </div>
                             </div>
                             <div className="flex items-center space-x-2">
                                {(selectedRequest.status === 'completed' || selectedRequest.isLocal) && (
                                    <button onClick={handleDownloadExcel} className="flex items-center space-x-1 bg-emerald-600 hover:bg-emerald-700 text-white px-3 py-1.5 rounded-lg text-xs font-medium transition-colors shadow-sm">
                                        <Download size={14} /> <span>Excel</span>
                                    </button>
                                )}
                                <button onClick={() => setSelectedRequest(null)} className="text-slate-400 hover:text-slate-600"><X size={20} /></button>
                             </div>
                        </div>

                        {/* Loading State */}
                        {detailsLoading || (!selectedRequest.isLocal && ['pending', 'processing'].includes(selectedRequest.status)) ? (
                             <div className="flex-1 flex flex-col items-center justify-center p-10 text-center">
                                <Loader2 size={48} className="text-blue-500 animate-spin mb-4" />
                                <h3 className="text-lg font-semibold text-slate-900">Processing Document...</h3>
                                <p className="text-slate-500 max-w-xs mt-2">We are analyzing <strong>{selectedRequest.file_name}</strong>. This usually takes a few seconds.</p>
                             </div>
                        ) : selectedRequest.status === 'failed' ? (
                            <div className="flex-1 flex flex-col items-center justify-center p-10 text-center">
                                <AlertCircle size={48} className="text-red-400 mb-4" />
                                <h3 className="text-lg font-semibold text-red-700">Extraction Failed</h3>
                                <p className="text-slate-500 max-w-xs mt-2">{selectedRequest.message || "Could not process this document."}</p>
                             </div>
                        ) : (
                            // Success State
                            <div className="flex-1 overflow-y-auto p-6 space-y-6 bg-slate-50/50">
                                {/* KPI Row */}
                                <div className="grid grid-cols-3 gap-4">
                                    {/* MODIFIED: Circular Confidence Meter */}
                                    <div className="bg-white p-3 rounded-lg border border-slate-200 shadow-sm flex flex-col items-center justify-center">
                                        <span className="text-xs text-slate-500 uppercase mb-2">Confidence</span>
                                        <CircularProgress percentage={getConfidenceScore(selectedRequest)} />
                                    </div>

                                    <div className="bg-white p-3 rounded-lg border border-slate-200 shadow-sm flex flex-col justify-center">
                                        <span className="text-xs text-slate-500 uppercase">Time</span>
                                        <div className="font-bold text-slate-700 text-lg">{selectedRequest.processing_time || 'N/A'}s</div>
                                    </div>
                                    <div className="bg-white p-3 rounded-lg border border-slate-200 shadow-sm flex flex-col justify-center">
                                        <span className="text-xs text-slate-500 uppercase">Type</span>
                                        <div className="font-bold text-slate-700 text-lg truncate">{selectedRequest.file_type ? selectedRequest.file_type.split('/')[1].toUpperCase() : 'PDF'}</div>
                                    </div>
                                </div>

                                {/* Extraction Table */}
                                <div className="bg-white rounded-lg border border-slate-200 shadow-sm overflow-hidden">
                                    <div className="px-4 py-3 bg-slate-50 border-b border-slate-200 font-medium text-slate-700 flex items-center text-sm">
                                        <FileText size={16} className="mr-2" /> Extracted Data
                                    </div>
                                    <div className="divide-y divide-slate-100">
                                        {extractionSource ? Object.entries(extractionSource).map(([key, data]) => {
                                            if (['overall_confidence_score', 'processing_time', 'api_key_used'].includes(key)) return null;
                                            
                                            // Handle Nested Objects (JSON) vs Direct Values (API)
                                            const displayValue = (typeof data === 'object' && data !== null) ? data.value : data;
                                            const annexValue = (typeof data === 'object' && data !== null) ? data.annexture_info : null;
                                            const fieldScore = (typeof data === 'object' && data !== null) ? data.confidence_score : null;

                                            return (
                                                <div key={key} className="px-4 py-3 flex flex-col sm:flex-row sm:items-start justify-between hover:bg-slate-50">
                                                    <div className="sm:w-1/3 mb-1 sm:mb-0 pt-1">
                                                        <span className="text-xs font-bold uppercase tracking-wider text-slate-500">{key.replace(/_/g, ' ')}</span>
                                                    </div>
                                                    <div className="sm:w-2/3 pl-0 sm:pl-4 border-l-0 sm:border-l border-slate-100">
                                                        
                                                        {/* Main Content */}
                                                        <div className="text-sm text-slate-900 font-medium break-words">
                                                            {renderTextOrTable(displayValue)}
                                                            
                                                            {/* Annexure Info (Contains Table often in local JSON) */}
                                                            {annexValue && (
                                                                <div className="mt-3 pt-3 border-t border-slate-200">
                                                                    <span className="text-xs font-semibold text-slate-500 block mb-1">Details / Annexure:</span>
                                                                    {renderTextOrTable(annexValue)}
                                                                </div>
                                                            )}
                                                        </div>

                                                        {fieldScore !== null && fieldScore !== undefined && (
                                                            <div className="text-[10px] text-emerald-600 mt-1 flex items-center font-medium">
                                                                <CheckCircle size={10} className="mr-1" />
                                                                Conf: {(fieldScore * 100).toFixed(0)}%
                                                            </div>
                                                        )}
                                                    </div>
                                                </div>
                                            );
                                        }) : (
                                            <div className="p-4 text-center text-slate-500 text-sm">
                                                No extracted data available in this record.
                                            </div>
                                        )}
                                    </div>
                                </div>
                                
                                {/* Raw JSON Toggle */}
                                <details className="group">
                                    <summary className="flex items-center cursor-pointer text-xs text-slate-400 hover:text-slate-600">
                                        <ChevronRight size={12} className="mr-1 group-open:rotate-90 transition-transform" />
                                        View Raw JSON
                                    </summary>
                                    <pre className="mt-2 bg-slate-900 text-slate-50 p-4 rounded-lg text-xs overflow-x-auto max-h-40">
                                        {JSON.stringify(selectedRequest, null, 2)}
                                    </pre>
                                </details>
                            </div>
                        )}
                    </Card>
                ) : (
                    // Empty State
                    <div className="flex-1 border-2 border-dashed border-slate-200 rounded-xl flex flex-col items-center justify-center text-slate-400 bg-slate-50/50">
                        <div className="bg-white p-4 rounded-full shadow-sm mb-4">
                            <FileText size={32} className="text-slate-300" />
                        </div>
                        <h3 className="text-lg font-medium text-slate-600">No Document Selected</h3>
                        <p className="max-w-xs text-center mt-2 text-sm">Upload a new document on the left, or select a previous file to view results.</p>
                    </div>
                )}
            </div>
        </div>
    </div>
  )};

  const SettingsView = () => (
    <div className="max-w-xl mx-auto mt-8">
      <Card className="p-6">
        <div className="flex items-center space-x-3 mb-6 border-b border-slate-100 pb-4">
          <div className="p-2 bg-blue-100 text-blue-600 rounded-lg">
            <Settings size={24} />
          </div>
          <div>
            <h2 className="text-lg font-semibold text-slate-900">Configuration</h2>
            <p className="text-sm text-slate-500">Manage API connection</p>
          </div>
        </div>
        <div className="space-y-5">
          <div>
            <label className="block text-sm font-medium text-slate-700 mb-1">API Key</label>
            <input type="password" value={apiKey} onChange={(e) => setApiKey(e.target.value)} placeholder="Bearer token" className="w-full px-4 py-2 rounded-lg border border-slate-300 focus:ring-2 focus:ring-blue-500 outline-none" />
          </div>
          <div>
            <label className="block text-sm font-medium text-slate-700 mb-1">Project ID</label>
            <input type="text" value={projectId} onChange={(e) => setProjectId(e.target.value)} className="w-full px-4 py-2 rounded-lg border border-slate-300 outline-none" />
          </div>
          <div>
            <label className="block text-sm font-medium text-slate-700 mb-1">Document Type ID</label>
            <input type="text" value={docTypeId} onChange={(e) => setDocTypeId(e.target.value)} className="w-full px-4 py-2 rounded-lg border border-slate-300 outline-none" />
          </div>
          <button onClick={() => { setView('dashboard'); fetchSummary(); }} className="w-full bg-blue-600 text-white font-medium py-2 rounded-lg hover:bg-blue-700 mt-4">Save & Return</button>
        </div>
      </Card>
    </div>
  );

  return (
    <div className="flex h-screen bg-slate-50 font-sans text-slate-900">
      {/* Sidebar */}
      <aside className="w-64 bg-white border-r border-slate-200 flex-col hidden md:flex">
        <div className="p-6 border-b border-slate-100">
          <div className="flex items-center space-x-2 text-blue-600">
            <FileText size={28} />
            <span className="text-xl font-bold tracking-tight">Adaapt_extractor</span>
          </div>
        </div>
        <nav className="flex-1 p-4 space-y-1 overflow-y-auto">
          <SidebarItem id="dashboard" icon={LayoutDashboard} label="Dashboard" />
          <SidebarItem id="history" icon={History} label="History" />
        </nav>
        <div className="p-4 border-t border-slate-100">
          <SidebarItem id="settings" icon={Settings} label="Settings" />
        </div>
      </aside>

      {/* Main Content */}
      <main className="flex-1 flex flex-col min-w-0 overflow-hidden">
        {/* Mobile Header */}
        <div className="md:hidden bg-white border-b border-slate-200 p-4 flex items-center justify-between">
            <div className="flex items-center space-x-2 text-blue-600"><FileText size={24} /><span className="font-bold">DocAnalyzer</span></div>
            <button onClick={() => setView('settings')}><Settings size={24} className="text-slate-600" /></button>
        </div>

        <div className="flex-1 overflow-hidden p-4 md:p-8 flex flex-col">
          {error && (
             <div className="mb-6 bg-red-50 border border-red-200 text-red-700 px-4 py-3 rounded-lg flex items-center justify-between shadow-sm flex-shrink-0">
               <div className="flex items-center"><AlertCircle size={20} className="mr-2" /><span>{error}</span></div>
               <button onClick={() => setError(null)}><X size={18} /></button>
             </div>
          )}

          <div className="max-w-[1600px] mx-auto w-full h-full flex flex-col">
            {/* View Switching Logic */}
            <div className="flex-1 min-h-0">
                {view === 'dashboard' && <DashboardView />}
                {view === 'history' && <HistoryView />}
                {view === 'settings' && <SettingsView />}
            </div>
          </div>
        </div>
      </main>
      
      {/* Mobile Footer Nav */}
      <div className="md:hidden bg-white border-t border-slate-200 flex justify-around p-2 pb-safe">
        <button onClick={() => setView('dashboard')} className={`p-2 rounded-lg ${view === 'dashboard' ? 'text-blue-600 bg-blue-50' : 'text-slate-500'}`}><LayoutDashboard size={24} /></button>
        <button onClick={() => setView('history')} className={`p-2 rounded-lg ${view === 'history' ? 'text-blue-600 bg-blue-50' : 'text-slate-500'}`}><History size={24} /></button>
        <button onClick={() => setView('settings')} className={`p-2 rounded-lg ${view === 'settings' ? 'text-blue-600 bg-blue-50' : 'text-slate-500'}`}><Settings size={24} /></button>
      </div>
    </div>
  );
}