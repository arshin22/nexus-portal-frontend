import React, { useEffect, useState } from 'react';
import './App.css';
import { API_BASE_URL } from './config'; // 1. Imported your Live Config
import * as XLSX from 'xlsx'; // 2. Imported Excel Library

function App() {
  const [view, setView] = useState('selection'); 
  const [projects, setProjects] = useState([]);
  const [loading, setLoading] = useState(true);
  const [searchTerm, setSearchTerm] = useState('');
  const [activeTab, setActiveTab] = useState('All');
  const [password, setPassword] = useState('');
  const [studentSearch, setStudentSearch] = useState('');
  const [studentResult, setStudentResult] = useState(null);
  const [logs, setLogs] = useState([]); 
  const [isCompact, setIsCompact] = useState(false); 
  const [editingId, setEditingId] = useState(null);
  const [editFormData, setEditFormData] = useState({});

  const [darkMode, setDarkMode] = useState(() => {
    const saved = localStorage.getItem('theme');
    return saved === 'dark' ? true : false;
  });

  const [formData, setFormData] = useState({ 
    title: '', description: '', clientName: '', progress: 0, dueDate: '',
    status: 'Planning', link: '' 
  });

  useEffect(() => {
    localStorage.setItem('theme', darkMode ? 'dark' : 'light');
  }, [darkMode]);
  

  // NEW: EXPORT TO EXCEL FUNCTION
  const exportToExcel = () => {
    const fileType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;charset=UTF-8';
    const fileExtension = '.xlsx';
    
    // Prepare data (remove internal MongoDB IDs for a clean report)
    const dataToExport = projects.map(({ _id, __v, ...rest }) => ({
      "Project Title": rest.title,
      "Client": rest.clientName,
      "Progress %": rest.progress,
      "Status": rest.status,
      "Deadline": new Date(rest.dueDate).toLocaleDateString(),
      "Resources": rest.link,
      "Description": rest.description
    }));

    const ws = XLSX.utils.json_to_sheet(dataToExport);
    const wb = { Sheets: { 'data': ws }, SheetNames: ['data'] };
    const excelBuffer = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    const data = new Blob([excelBuffer], {type: fileType});
    
    // Create download link
    const url = URL.createObjectURL(data);
    const link = document.createElement('a');
    link.href = url;
    link.setAttribute('download', `NexusPortal_Report_${new Date().toLocaleDateString()}${fileExtension}`);
    document.body.appendChild(link);
    link.click();
    addLog("Exported project report to Excel");
  };

  // UPDATED: fetchProjects using Live URL
  const fetchProjects = () => {
  setLoading(true);
  fetch(`${API_BASE_URL}/api/projects`)
    .then(res => res.json())
    .then(data => {
      // Safety check: If data is not an array, set it as an empty array
      if (Array.isArray(data)) {
        setProjects(data);
      } else {
        console.error("Backend did not return an array:", data);
        setProjects([]); 
      }
      setLoading(false);
    })
    .catch(err => {
      console.error("Error fetching projects:", err);
      setProjects([]); // Fallback to empty array on error
      setLoading(false);
    });
};

  useEffect(() => {
    fetchProjects();
  }, []);

  const addLog = (msg) => {
    const time = new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
    setLogs(prev => [{ msg, time }, ...prev].slice(0, 6));
  };

  const handleLogout = () => {
    setView('selection');
    setPassword('');
    setSearchTerm('');
  };

  const handleAdminLogin = (e) => {
    e.preventDefault();
    if (password === "admin123") {
      setView('dashboard');
      fetchProjects();
      addLog("Admin Portal accessed");
    } else alert("Wrong Password!");
  };

  const handleStudentTrack = (e) => {
    e.preventDefault();
    const found = projects.find(p => 
      p.clientName.toLowerCase() === studentSearch.toLowerCase() || 
      p.title.toLowerCase() === studentSearch.toLowerCase()
    );
    setStudentResult(found || "not_found");
  };

  // UPDATED: POST using Live URL
  const handleSubmit = async (e) => {
    e.preventDefault();
    const response = await fetch(`${API_BASE_URL}/api/projects`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(formData)
    });
    if (response.ok) {
      playSound('success'); 
      addLog(`Created: ${formData.title}`);
      setFormData({ title: '', description: '', clientName: '', progress: 0, dueDate: '', status: 'Planning', link: '' });
      fetchProjects();
    }
  };

  // UPDATED: PATCH using Live URL
  const handleUpdate = async (id) => {
    const response = await fetch(`${API_BASE_URL}/api/projects/${id}`, {
      method: 'PATCH',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(editFormData)
    });
    if (response.ok) {
      playSound('success');
      addLog(`Updated: ${editFormData.title}`);
      setEditingId(null);
      fetchProjects();
    }
  };

  // UPDATED: Progress update using Live URL
  const updateProgress = async (id, newProgress) => {
    await fetch(`${API_BASE_URL}/api/projects/${id}`, {
      method: 'PATCH',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ progress: newProgress })
    });
    fetchProjects(); 
  };

  // UPDATED: DELETE using Live URL
  const deleteProject = async (id) => {
    if (window.confirm("Delete this project permanently?")) {
      await fetch(`${API_BASE_URL}/api/projects/${id}`, { method: 'DELETE' });
      playSound('delete'); 
      addLog("Project deleted");
      fetchProjects();
    }
  };

  // UI Helper functions remain same
  const getAvatarColor = (name) => {
    const colors = ['#4f46e5', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6', '#ec4899'];
    const charCode = (name || "").charCodeAt(0) || 0;
    return colors[charCode % colors.length];
  };

  const playSound = (type) => {
    try {
      const successSnd = new Audio('https://assets.mixkit.co/active_storage/sfx/2568/2568-preview.mp3');
      const deleteSnd = new Audio('https://assets.mixkit.co/active_storage/sfx/2560/2560-preview.mp3');
      if (type === 'success') successSnd.play().catch(() => {});
      if (type === 'delete') deleteSnd.play().catch(() => {});
    } catch (err) { console.error(err); }
  };

  const getOverdueStatus = (p) => new Date(p.dueDate) < new Date().setHours(0,0,0,0) && p.progress < 100;

  // 1. Safe Filtered Projects (Prevents .filter error)
  const safeProjects = Array.isArray(projects) ? projects : [];
  
  const filteredProjects = safeProjects.filter(p => {
    const title = (p.title || "").toLowerCase();
    const client = (p.clientName || "").toLowerCase();
    const search = (searchTerm || "").toLowerCase();
    
    const matchesSearch = title.includes(search) || client.includes(search);
    const isOverdue = getOverdueStatus(p);

    if (activeTab === 'Active') return matchesSearch && p.progress < 100 && !isOverdue;
    if (activeTab === 'Completed') return matchesSearch && p.progress >= 100;
    if (activeTab === 'Overdue') return matchesSearch && isOverdue;
    return matchesSearch;
  });

  // 2. Safe Percentages & Pie Chart logic
  const totalForMath = safeProjects.length || 1;
  const counts = safeProjects.reduce((acc, p) => {
    const status = p.status || 'Planning';
    acc[status] = (acc[status] || 0) + 1;
    return acc;
  }, {});

  const pPercent = (counts['Planning'] || 0) / totalForMath * 100;
  const dPercent = (counts['Development'] || 0) / totalForMath * 100;
  const rPercent = (counts['Review'] || 0) / totalForMath * 100;
  const cPercent = (counts['Completed'] || 0) / totalForMath * 100;

  const pieGradient = `conic-gradient(#cbd5e1 0% ${pPercent}%, #bfdbfe ${pPercent}% ${pPercent + dPercent}%, #fde68a ${pPercent + dPercent}% ${pPercent + dPercent + rPercent}%, #bbf7d0 ${pPercent + dPercent + rPercent}% 100%)`;

  // 3. Update the Stats Bar data source to use safeProjects
  const statsData = [
    ['Total', safeProjects.length],
    ['Active', safeProjects.filter(p => p.progress < 100).length],
    ['Completed', safeProjects.filter(p => p.progress >= 100).length],
    ['Overdue', safeProjects.filter(p => getOverdueStatus(p)).length]
  ];

  // --- REPLACE YOUR VIEW LOGIC BELOW THIS ---

  // VIEW LOGIC (Same as yours, just returning the main dashboard update below)
  if (view === 'selection' || view === 'admin-login' || view === 'student-track') {
    return (
      <div className={`auth-container ${darkMode ? 'dark-mode' : ''}`}>
        <button className="theme-toggle-btn float" onClick={() => setDarkMode(!darkMode)}>
          {darkMode ? '☀️' : '🌙'}
        </button>
        <div className="auth-card glass animate-up">
          {view !== 'selection' && <button className="back-link" onClick={() => setView('selection')}>← Back</button>}
          <h1 className="logo-text">NEXUS<span>PORTAL</span></h1>
          
          {view === 'selection' && (
            <div className="selection-buttons">
              <button className="main-btn admin-btn" onClick={() => setView('admin-login')}>🛡️ Admin Login</button>
              <button className="main-btn student-btn" onClick={() => { setView('student-track'); fetchProjects(); }}>🎓 Student Track</button>
            </div>
          )}

          {view === 'admin-login' && (
            <form onSubmit={handleAdminLogin} className="auth-form">
              <input type="password" placeholder="Password" onChange={(e) => setPassword(e.target.value)} autoFocus />
              <button type="submit" className="action-btn">Enter Dashboard</button>
            </form>
          )}

          {view === 'student-track' && (
            <form onSubmit={handleStudentTrack} className="auth-form">
              <input type="text" placeholder="Search Title/Name" onChange={(e) => setStudentSearch(e.target.value)} autoFocus />
              <button type="submit" className="action-btn">Search</button>
              {studentResult && studentResult !== "not_found" && (
                <div className="student-result-card animate-up">
                  <div className="avatar" style={{backgroundColor: getAvatarColor(studentResult.clientName)}}>
                    {(studentResult.clientName || "U").charAt(0).toUpperCase()}
                  </div>
                  <h3>{studentResult.title}</h3>
                  <div className={`status-badge ${studentResult.status?.toLowerCase()}`}>{studentResult.status}</div>
                  <div className="student-progress-bar"><div className="fill" style={{width: `${studentResult.progress}%`}}></div></div>
                  <span>{studentResult.progress}% Completed</span>
                  {studentResult.link && <a href={studentResult.link} target="_blank" rel="noreferrer" className="resource-link">📂 View Files</a>}
                </div>
              )}
            </form>
          )}
        </div>
      </div>
    );
  }

  return (
    <div className={`App ${darkMode ? 'dark-mode' : ''}`}>
      <header className="navbar">
        <div className="nav-container">
          <div className="logo-group">
            <h1>Nexus<span>Portal</span></h1>
            <div className="info-node" title="Nexus (n.): A central point of connection linking Admin management with Student progress.">ⓘ</div>
          </div>
          <div className="nav-actions">
            {/* ADDED EXCEL BUTTON HERE */}
            <button className="export-btn" onClick={exportToExcel} title="Export to Excel">📊 Export Report</button>
            <button className="theme-toggle-btn" onClick={() => setDarkMode(!darkMode)}>{darkMode ? '☀️' : '🌙'}</button>
            <input type="text" placeholder="Search..." className="search-bar" value={searchTerm} onChange={(e) => setSearchTerm(e.target.value)} />
            <button className="logout-btn" onClick={handleLogout}>Logout</button>
          </div>
        </div>
      </header>

      <main className="container dashboard-layout">
        <div className="main-dashboard">
          <div className="stats-bar">
            {statsData.map(([label, val]) => (
              <div key={label} className="stat-card">
                <span className="stat-label">{label}</span>
                <span className={`stat-value ${label === 'Overdue' && val > 0 ? 'text-danger' : ''}`}>{val}</span>
              </div>
            ))}
          </div>

          <section className="form-section">
            <h2>Create New Project</h2>
            <form onSubmit={handleSubmit} className="project-form extended">
              <input type="text" placeholder="Title" required value={formData.title} onChange={(e) => setFormData({...formData, title: e.target.value})} />
              <input type="text" placeholder="Client Name" required value={formData.clientName} onChange={(e) => setFormData({...formData, clientName: e.target.value})} />
              <input type="date" required value={formData.dueDate} onChange={(e) => setFormData({...formData, dueDate: e.target.value})} />
              <select value={formData.status} onChange={(e) => setFormData({...formData, status: e.target.value})}>
                <option>Planning</option><option>Development</option><option>Review</option><option>Completed</option>
              </select>
              <input type="url" placeholder="Resource Link" value={formData.link} onChange={(e) => setFormData({...formData, link: e.target.value})} />
              <textarea placeholder="Description" value={formData.description} onChange={(e) => setFormData({...formData, description: e.target.value})}></textarea>
              <button type="submit" className="add-btn">Add Project</button>
            </form>
          </section>

          <div className="tabs-row">
            <div className="tabs">
              {['All', 'Active', 'Completed', 'Overdue'].map(tab => (
                <button key={tab} className={activeTab === tab ? 'tab active' : 'tab'} onClick={() => setActiveTab(tab)}>{tab}</button>
              ))}
            </div>
            <button className="toggle-view-btn" onClick={() => setIsCompact(!isCompact)}>{isCompact ? "Grid View" : "List View"}</button>
          </div>

          {loading ? (
            <div className="spinner-container"><div className="loading-spinner"></div></div>
          ) : (
            <section className={isCompact ? "project-list" : "project-grid"}>
              {filteredProjects.map(project => (
                <div key={project._id} className={`card ${getOverdueStatus(project) ? 'overdue-card' : ''}`}>
                  {editingId === project._id ? (
                    <div className="edit-mode">
                      <input type="text" value={editFormData.title} onChange={(e) => setEditFormData({...editFormData, title: e.target.value})} />
                      <select value={editFormData.status} onChange={(e) => setEditFormData({...editFormData, status: e.target.value})}>
                        <option>Planning</option><option>Development</option><option>Review</option><option>Completed</option>
                      </select>
                      <input type="date" value={editFormData.dueDate?.split('T')[0]} onChange={(e) => setEditFormData({...editFormData, dueDate: e.target.value})} />
                      <div className="edit-actions">
                        <button className="save-btn" onClick={() => handleUpdate(project._id)}>Save</button>
                        <button className="cancel-btn" onClick={() => setEditingId(null)}>Cancel</button>
                      </div>
                    </div>
                  ) : (
                    <>
                      <div className="card-header">
                        <div className="avatar" style={{backgroundColor: getAvatarColor(project.clientName)}}>
                          {(project.clientName || "U").charAt(0).toUpperCase()}
                        </div>
                        <div className="title-group">
                          <h3>{project.title}</h3>
                          <div className={`status-badge ${project.status?.toLowerCase()}`}>
                            {project.status === 'Development' && <span className="pulse-dot"></span>}
                            {project.status}
                          </div>
                        </div>
                        <div className="header-actions">
                          <button className="edit-icon-btn" onClick={() => {setEditingId(project._id); setEditFormData(project);}}>✏️</button>
                          <button className="nudge-icon-btn" onClick={() => window.location.href=`mailto:?subject=Project Update: ${project.title}`} title="Nudge Client">📧</button>
                        </div>
                      </div>
                      
                      <div className="card-body">
                        <p className="client-tag">Client: {project.clientName}</p>
                        <p className="deadline-text">📅 {new Date(project.dueDate).toLocaleDateString()}</p>
                        {project.link && <a href={project.link} target="_blank" rel="noreferrer" className="link-chip">🔗 Resources</a>}
                      </div>

                      <div className="progress-container">
                        <div className="progress-header"><span>{project.progress}%</span></div>
                        <input type="range" min="0" max="100" value={project.progress} onChange={(e) => updateProgress(project._id, e.target.value)} />
                      </div>

                      <div className="delete-slide" onClick={() => deleteProject(project._id)}>Confirm Delete 🗑</div>
                    </>
                  )}
                </div>
              ))}
            </section>
          )}
        </div>

        <aside className="activity-log">
          <div className="log-section">
            <div className="log-header">
              <h3>Activity Log</h3>
              {logs.length > 0 && (
                <button className="clear-log-btn" onClick={() => { if(window.confirm("Clear all logs?")) setLogs([]); }}>Clear</button>
              )}
            </div>
            <div className="log-container scrollable-logs">
              {logs.length > 0 ? (
                logs.map((log, i) => (
                  <div key={i} className="log-entry animate-up">
                    <small>{log.time}</small>
                    <p>{log.msg}</p>
                  </div>
                ))
              ) : (
                <p className="no-logs">No recent activity</p>
              )}
            </div>
          </div>

          <div className="pie-section">
            <h3>Status Overview</h3>
            <div className="pie-card-compact">
              <div className="pie-chart" style={{ background: pieGradient }}></div>
              <div className="pie-legend">
                <div className="legend-item"><span className="dot planning"></span> Plan</div>
                <div className="legend-item"><span className="dot dev"></span> Dev</div>
                <div className="legend-item"><span className="dot review"></span> Review</div>
                <div className="legend-item"><span className="dot done"></span> Done</div>
              </div>
            </div>
          </div>

          <footer className="sidebar-footer">
            <p>© {new Date().getFullYear()} NexusPortal</p>
            <p>All Rights Reserved.</p>
            <div className="version-tag">v1.0.4</div>
          </footer>
        </aside>
      </main>
    </div>
  );
}

export default App;