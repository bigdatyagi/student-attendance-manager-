import { useState, useRef, useEffect } from 'react';
import { Upload, Download, Plus, Trash2, Edit2, Save, X, FileSpreadsheet, CalendarPlus, CalendarRange } from 'lucide-react';

// Fallback for crypto.randomUUID if not in a secure context
const generateId = () => {
  if (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function') {
    return crypto.randomUUID();
  }
  return Math.random().toString(36).substring(2, 15) + Math.random().toString(36).substring(2, 15);
};

export default function App() {
  // Default structure if no CSV is uploaded yet
  const defaultHeaders = ['Student ID', 'Full Name', 'Course', new Date().toISOString().split('T')[0]];
  
  const [headers, setHeaders] = useState(defaultHeaders);
  const [students, setStudents] = useState([]);
  const [editingId, setEditingId] = useState(null);
  const [editFormData, setEditFormData] = useState({});
  const fileInputRef = useRef(null);
  const [isXlsxLoaded, setIsXlsxLoaded] = useState(false);

  useEffect(() => {
    const script = document.createElement('script');
    script.src = "https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js";
    script.async = true;
    script.onload = () => setIsXlsxLoaded(true);
    document.body.appendChild(script);
    return () => {
      if (document.body.contains(script)) {
        document.body.removeChild(script);
      }
    };
  }, []);

  // --- File Processing Functions ---
  
  const handleFileUpload = (event) => {
    const file = event.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (e) => {
      // Read as ArrayBuffer for Excel compatibility
      const data = new Uint8Array(e.target.result);
      const workbook = window.XLSX.read(data, { type: 'array' });
      
      // Get the first worksheet
      const firstSheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[firstSheetName];
      
      // Convert sheet directly to an array of arrays
      const jsonData = window.XLSX.utils.sheet_to_json(worksheet, { header: 1 });
      parseExcelData(jsonData);
    };
    reader.readAsArrayBuffer(file);
    // Reset input so the same file can be uploaded again
    event.target.value = null; 
  };

  const parseExcelData = (dataRows) => {
    if (!dataRows || dataRows.length === 0) return;

    // Extract headers from the first line
    const parsedHeaders = dataRows[0].map(h => String(h).trim());
    
    // Extract data
    const parsedData = dataRows.slice(1).map((row) => {
      const studentObj = { _internalId: generateId() }; 
      
      parsedHeaders.forEach((header, i) => {
        studentObj[header] = row[i] !== undefined ? String(row[i]) : '';
      });
      return studentObj;
    });

    setHeaders(parsedHeaders);
    setStudents(parsedData);
  };

  const handleExportExcel = () => {
    if (students.length === 0 && headers.length === 0) return;

    // Create data array starting with headers
    const dataToExport = [headers];

    // Add data rows
    students.forEach(student => {
      const row = headers.map(header => student[header] || '');
      dataToExport.push(row);
    });

    // Create a new workbook and worksheet
    const worksheet = window.XLSX.utils.aoa_to_sheet(dataToExport);
    const workbook = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(workbook, worksheet, "Students");

    // Generate Excel file and trigger download natively
    window.XLSX.writeFile(workbook, `student_data_${new Date().toISOString().split('T')[0]}.xlsx`);
  };

  // --- CRUD Operations ---

  const handleAddStudent = () => {
    const newStudent = { _internalId: generateId() };
    headers.forEach(header => {
      newStudent[header] = '';
    });
    setStudents([newStudent, ...students]);
    
    // Automatically enter edit mode for the new row
    setEditingId(newStudent._internalId);
    setEditFormData(newStudent);
  };

  const handleDeleteStudent = (id) => {
    setStudents(students.filter(s => s._internalId !== id));
  };

  const handleEditStart = (student) => {
    setEditingId(student._internalId);
    setEditFormData({ ...student });
  };

  const handleEditCancel = () => {
    setEditingId(null);
    setEditFormData({});
  };

  const handleEditSave = () => {
    setStudents(students.map(s => 
      s._internalId === editingId ? { ...editFormData } : s
    ));
    setEditingId(null);
    setEditFormData({});
  };

  const handleInputChange = (header, value) => {
    setEditFormData({
      ...editFormData,
      [header]: value
    });
  };

  const handleAddDateCol = () => {
    const today = new Date().toISOString().split('T')[0];
    if (!headers.includes(today)) {
      setHeaders([...headers, today]);
      setStudents(students.map(s => ({ ...s, [today]: '' })));
    }
  };

  const handleAddMonth = () => {
    const now = new Date();
    const year = now.getFullYear();
    const month = now.getMonth();
    const daysInMonth = new Date(year, month + 1, 0).getDate();
    
    const newHeaders = [...headers];
    let added = false;
    
    for (let i = 1; i <= daysInMonth; i++) {
      const dateStr = `${year}-${String(month + 1).padStart(2, '0')}-${String(i).padStart(2, '0')}`;
      if (!newHeaders.includes(dateStr)) {
        newHeaders.push(dateStr);
        added = true;
      }
    }

    if (added) {
      setHeaders(newHeaders);
      setStudents(students.map(s => {
        const updatedStudent = { ...s };
        // Ensure every student has a field for the new dates
        newHeaders.forEach(h => {
          if (updatedStudent[h] === undefined) updatedStudent[h] = '';
        });
        return updatedStudent;
      }));
    }
  };

  const updateAttendance = (id, dateHeader, status) => {
    setStudents(students.map(s => 
      s._internalId === id ? { ...s, [dateHeader]: status } : s
    ));
  };

  const isDateColumn = (header) => /^\d{4}-\d{2}-\d{2}$/.test(header);

  const loadSampleData = () => {
    const today = new Date().toISOString().split('T')[0];
    const sampleData = [
      ['Student ID', 'Full Name', 'Course', today],
      ['STU001', 'Alice Johnson', 'Computer Science', 'P'],
      ['STU002', 'Bob Smith', 'Mathematics', 'A'],
      ['STU003', 'Charlie Brown', 'Physics', 'P']
    ];
    parseExcelData(sampleData);
  }

  return (
    <div className="min-h-screen bg-slate-50 p-4 md:p-8 font-sans text-slate-800">
      <div className="max-w-6xl mx-auto space-y-6">
        
        {/* Header Section */}
        <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 bg-white p-6 rounded-xl shadow-sm border border-slate-200">
          <div>
            <h1 className="text-2xl font-bold text-slate-900 flex items-center gap-2">
              <FileSpreadsheet className="text-emerald-600" />
              Student Attendance Manager
            </h1>
            <p className="text-slate-500 text-sm mt-1">Manage your student records and track attendance offline with Excel.</p>
          </div>
          
          <div className="flex flex-wrap items-center gap-3">
            {/* Hidden File Input */}
            <input 
              type="file" 
              accept=".csv, application/vnd.openxmlformats-officedocument.spreadsheetml.sheet, application/vnd.ms-excel" 
              ref={fileInputRef} 
              onChange={handleFileUpload} 
              className="hidden" 
            />
            
            <button 
              onClick={() => fileInputRef.current.click()}
              disabled={!isXlsxLoaded}
              className="flex items-center gap-2 px-4 py-2 bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 rounded-lg text-sm font-medium transition-colors disabled:opacity-50 disabled:cursor-not-allowed"
            >
              <Upload size={16} />
              Import Excel
            </button>
            
            <button 
              onClick={handleExportExcel}
              disabled={students.length === 0 || !isXlsxLoaded}
              className="flex items-center gap-2 px-4 py-2 bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 rounded-lg text-sm font-medium transition-colors disabled:opacity-50 disabled:cursor-not-allowed"
            >
              <Download size={16} />
              Export Excel
            </button>
            
            <button 
              onClick={handleAddStudent}
              className="flex items-center gap-2 px-4 py-2 bg-indigo-600 hover:bg-indigo-700 text-white rounded-lg text-sm font-medium transition-colors shadow-sm"
            >
              <Plus size={16} />
              Add Student
            </button>
            
            <button 
              onClick={handleAddDateCol}
              className="flex items-center gap-2 px-4 py-2 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg text-sm font-medium transition-colors shadow-sm"
            >
              <CalendarPlus size={16} />
              Add Today
            </button>
            
            <button 
              onClick={handleAddMonth}
              className="flex items-center gap-2 px-4 py-2 bg-teal-600 hover:bg-teal-700 text-white rounded-lg text-sm font-medium transition-colors shadow-sm"
            >
              <CalendarRange size={16} />
              Add Month
            </button>
          </div>
        </div>

        {/* Data Table Section */}
        <div className="bg-white rounded-xl shadow-sm border border-slate-200 overflow-hidden">
          {students.length === 0 ? (
            <div className="p-12 text-center flex flex-col items-center justify-center">
              <div className="w-16 h-16 bg-slate-100 rounded-full flex items-center justify-center mb-4">
                <FileSpreadsheet className="text-emerald-500" size={32} />
              </div>
              <h3 className="text-lg font-medium text-slate-900 mb-2">No Student Data</h3>
              <p className="text-slate-500 max-w-sm mb-6">
                Upload an existing Excel (.xlsx) file to get started, add a student manually, or load our sample data to test the features.
              </p>
              <button 
                onClick={loadSampleData}
                className="text-emerald-600 hover:text-emerald-700 font-medium text-sm underline underline-offset-4"
              >
                Load Sample Data
              </button>
            </div>
          ) : (
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="bg-slate-50 border-b border-slate-200">
                    {headers.map((header, idx) => (
                      <th key={idx} className="px-6 py-4 text-xs font-semibold text-slate-500 uppercase tracking-wider whitespace-nowrap">
                        {header}
                      </th>
                    ))}
                    <th className="px-6 py-4 text-xs font-semibold text-slate-500 uppercase tracking-wider text-right">
                      Actions
                    </th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {students.map((student) => (
                    <tr key={student._internalId} className="hover:bg-slate-50/50 transition-colors group">
                      {editingId === student._internalId ? (
                        /* --- EDIT MODE ROW --- */
                        <>
                          {headers.map((header, idx) => (
                            <td key={idx} className="px-6 py-3 whitespace-nowrap">
                              <input
                                type="text"
                                value={editFormData[header] || ''}
                                onChange={(e) => handleInputChange(header, e.target.value)}
                                className="w-full px-3 py-2 border border-slate-300 rounded-md text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500"
                                autoFocus={idx === 0}
                              />
                            </td>
                          ))}
                          <td className="px-6 py-3 whitespace-nowrap text-right">
                            <div className="flex items-center justify-end gap-2">
                              <button 
                                onClick={handleEditSave}
                                className="p-1.5 text-emerald-600 hover:bg-emerald-50 rounded-md transition-colors"
                                title="Save"
                              >
                                <Save size={18} />
                              </button>
                              <button 
                                onClick={handleEditCancel}
                                className="p-1.5 text-slate-500 hover:bg-slate-100 rounded-md transition-colors"
                                title="Cancel"
                              >
                                <X size={18} />
                              </button>
                            </div>
                          </td>
                        </>
                      ) : (
                        /* --- VIEW MODE ROW --- */
                        <>
                          {headers.map((header, idx) => (
                            <td key={idx} className="px-6 py-4 whitespace-nowrap text-sm text-slate-700">
                              {isDateColumn(header) ? (
                                <div className="flex gap-1">
                                  <button 
                                    onClick={() => updateAttendance(student._internalId, header, 'P')} 
                                    className={`px-2 py-1 rounded text-xs font-bold transition-colors ${student[header] === 'P' ? 'bg-emerald-100 text-emerald-700 ring-1 ring-emerald-500' : 'bg-slate-100 text-slate-400 hover:bg-slate-200'}`}
                                    title="Mark Present"
                                  >
                                    P
                                  </button>
                                  <button 
                                    onClick={() => updateAttendance(student._internalId, header, 'A')} 
                                    className={`px-2 py-1 rounded text-xs font-bold transition-colors ${student[header] === 'A' ? 'bg-red-100 text-red-700 ring-1 ring-red-500' : 'bg-slate-100 text-slate-400 hover:bg-slate-200'}`}
                                    title="Mark Absent"
                                  >
                                    A
                                  </button>
                                </div>
                              ) : (
                                student[header]
                              )}
                            </td>
                          ))}
                          <td className="px-6 py-4 whitespace-nowrap text-right">
                            <div className="flex items-center justify-end gap-2 opacity-0 group-hover:opacity-100 transition-opacity">
                              <button 
                                onClick={() => handleEditStart(student)}
                                className="p-1.5 text-slate-400 hover:text-indigo-600 hover:bg-indigo-50 rounded-md transition-colors"
                                title="Edit"
                              >
                                <Edit2 size={16} />
                              </button>
                              <button 
                                onClick={() => handleDeleteStudent(student._internalId)}
                                className="p-1.5 text-slate-400 hover:text-red-600 hover:bg-red-50 rounded-md transition-colors"
                                title="Delete"
                              >
                                <Trash2 size={16} />
                              </button>
                            </div>
                          </td>
                        </>
                      )}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
          
          {/* Footer Stats */}
          {students.length > 0 && (
             <div className="px-6 py-4 border-t border-slate-200 bg-slate-50 text-xs text-slate-500 flex justify-between">
               <span>Total Records: {students.length}</span>
               <span>Columns: {headers.length}</span>
             </div>
          )}
        </div>
        
      </div>
    </div>
  );
}
