import React, { useState } from 'react';
import { 
  Upload, 
  Sun, 
  Moon, 
  FileSpreadsheet
} from 'lucide-react';
import './App.css';

function App() {
  // --- 1. STATE MANAGEMENT ---
  const [darkMode, setDarkMode] = useState(true);
  const [biometricData, setBiometricData] = useState(null);
  const [isLoading, setIsLoading] = useState(false);

  // --- 2. HANDLER FUNCTIONS ---
  const toggleTheme = () => {
    setDarkMode(!darkMode);
  };

  const handleFileUpload = async (e) => {
    const file = e.target.files[0];
    if (!file) return;

    setIsLoading(true);
    const formData = new FormData();
    formData.append('file', file);

    try {
      const response = await fetch('http://127.0.0.1:8000/api/bio/parse', {
        method: 'POST',
        body: formData,
      });

      if (!response.ok) {
        throw new Error(`Server responded with status: ${response.status}`);
      }

      const data = await response.json();
      setBiometricData(data);
      alert(`Successfully parsed biometric data for ${data.month_info?.month || 'Selected Month'}!`);

    } catch (error) {
      console.error('Upload Error:', error);
      alert('Failed to connect to the backend server or parse the file.');
    } finally {
      setIsLoading(false);
    }
  };

  // --- 3. UI RENDERING ---
  return (
    <div className={`app-container ${darkMode ? 'dark-theme' : 'light-theme'}`}>
      
      {/* Top Navigation Bar */}
      <header className="top-navbar">
        <div className="nav-left">
          <FileSpreadsheet size={22} style={{ color: '#10b981' }} />
          <span className="logo-text">NSE TIMESHEET</span>
        </div>
        <div className="nav-right">
          <button className="theme-toggle" onClick={toggleTheme} aria-label="Toggle Theme">
            {darkMode ? <Sun size={20} /> : <Moon size={20} />}
          </button>
          <button className="btn-signin">Sign in</button>
          <button className="btn-signup">Sign up</button>
        </div>
      </header>

      <div className="main-layout">
        {/* Left Sidebar */}
        <aside className="left-sidebar">
          <div className="sidebar-menu">
            <label className={`upload-btn ${isLoading ? 'disabled' : ''}`}>
              <Upload size={18} />
              <span>{isLoading ? 'Processing...' : 'Upload Document'}</span>
              <input 
                type="file" 
                accept=".xlsx, .xls, .csv" 
                onChange={handleFileUpload} 
                disabled={isLoading}
                style={{ display: 'none' }} 
              />
            </label>
          </div>
        </aside>

        {/* Workspace Display */}
        <main className={`content-workspace ${!biometricData ? 'empty-state' : ''}`}>
          {biometricData ? (
            <div className="data-dashboard">
              
              {/* Toolbar Section containing Meta Summary Label */}
              <div className="dashboard-action-toolbar">
                <div className="meta-summary-label">
                  Viewing Data Rows for <strong>{biometricData.month_info?.month} {biometricData.month_info?.year}</strong>
                </div>
              </div>

              {/* Scrollable Live Excel Sheet Grid Wrapper */}
              <div className="timesheet-table-wrapper">
                <table className="excel-timesheet-table">
                  <thead>
                    {/* Row 1: Main Category Spans */}
                    <tr>
                      <th rowSpan={2} className="sticky-col cell-emp-code text-center">Emp Code</th>
                      <th rowSpan={2} className="sticky-col cell-emp-name text-center">Emp Name</th>
                      <th rowSpan={2} className="text-center">PO Number</th>
                      
                      {/* Dynamic Day Track Row Spans */}
                      <th colSpan={biometricData.days_extracted?.length || 30} className="central-title text-center">
                        {biometricData.month_info?.month || 'April'} {biometricData.month_info?.year || '2026'} Daily Timesheet Values
                      </th>
                      
                      {/* Calculated Metric Category Spans */}
                      <th colSpan={8} className="summary-header-block text-center">Summary Metrics</th>
                    </tr>
                    
                    {/* Row 2: Sub-headers (Day Labels & Summary Column Keys) */}
                    <tr>
                      {(biometricData.days_extracted || Array.from({ length: 30 }, (_, i) => i + 1)).map((dayNum) => (
                        <th key={`day-lbl-${dayNum}`} className="day-column-header text-center">
                          {biometricData.month_info?.month || 'April'} {dayNum}
                        </th>
                      ))}
                      <th className="metric-header text-center">Present</th>
                      <th className="metric-header text-center">Absent</th>
                      <th className="metric-header text-center">Weekend</th>
                      <th className="metric-header text-center">Holiday</th>
                      <th className="metric-header text-center">Overtime</th>
                      <th className="metric-header text-center">Flexi</th>
                      <th className="metric-header text-center">Late</th>
                      <th className="metric-header text-center">Comp Off</th>
                    </tr>
                  </thead>
                  
                  <tbody>
                    {(biometricData.employees || []).map((employee, index) => {
                      const summary = employee.summary || {};
                      const attendanceList = employee.attendance || [];

                      return (
                        <tr key={employee.emp_code || index}>
                          {/* Profile Data Items */}
                          <td className="sticky-col cell-emp-code text-left bold-text">{employee.emp_code}</td>
                          <td className="sticky-col cell-emp-name text-left bold-text">{employee.emp_name}</td>
                          <td className="text-left po-cell-width">{employee.po_number || '-'}</td>
                          
                          {/* Map 1 to 30 days row-wise sequentially */}
                          {(biometricData.days_extracted || Array.from({ length: 30 }, (_, i) => i + 1)).map((dayNum) => {
                            const dayRecord = attendanceList.find((d) => d?.day === dayNum);
                            const val = dayRecord?.timesheet_value;

                            let displayValue = '-';
                            let statusClass = "status-empty";

                            if (val === 1 || val === "1") {
                              displayValue = '1';
                              statusClass = "status-present";
                            } else if (val === 0 || val === "0") {
                              displayValue = '0';
                              statusClass = "status-absent";
                            } else if (val === null || val === undefined) {
                              if (dayRecord?.status === '' || dayRecord?.status === 'WW') {
                                displayValue = '';
                                statusClass = "status-weekend";
                              } else {
                                displayValue = '-';
                                statusClass = "status-empty";
                              }
                            } else {
                              displayValue = String(val);
                            }

                            return (
                              <td key={`day-cell-${dayNum}`} className={`timesheet-cell text-center ${statusClass}`}>
                                {displayValue}
                              </td>
                            );
                          })}

                          {/* Metric summary rows mapping */}
                          <td className="metric-cell text-center bg-present-light">{summary.present ?? 0}</td>
                          <td className="metric-cell text-center bg-absent-light">{summary.absent ?? 0}</td>
                          <td className="metric-cell text-center bg-weekend-light">{summary.weekend ?? 0}</td>
                          <td className="metric-cell text-center bg-gray-light">{summary.holiday ?? 0}</td>
                          <td className="metric-cell text-center bg-gray-light">{summary.overtime ?? 0}</td>
                          <td className="metric-cell text-center bg-gray-light">{summary.flexi ?? 0}</td>
                          <td className="metric-cell text-center bg-gray-light">{summary.late ?? 0}</td>
                          <td className="metric-cell text-center bg-gray-light">{summary.comp_off ?? 0}</td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>

            </div>
          ) : (
            <div className="excel-drop-zone">
              <FileSpreadsheet size={44} className="placeholder-icon" style={{ strokeWidth: 1.5 }} />
              <h3>No spreadsheet active</h3>
              <p>Upload an Excel (.xlsx, .xls) or CSV dataset from the sidebar to begin analysis.</p>
            </div>
          )}
        </main>
      </div>
    </div>
  );
}

export default App;