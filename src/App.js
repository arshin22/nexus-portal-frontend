import React, { useEffect, useState } from 'react';
import './App.css';
import { API_BASE_URL } from './config'; 
import * as XLSX from 'xlsx';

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
  const [currentStudent, setCurrentStudent] = useState(null);
  const [clientMsg, setClientMsg] = useState(''); // State for Messaging
  const [messages, setMessages] = useState([]);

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

  const fetchProjects = () => {
    setLoading(true);
    fetch(`${API_BASE_URL}/api/projects`)
      .then(res => res.json())
      .then(data => {
        setProjects(Array.isArray(data) ? data : []);
        setLoading(false);
      })
      .catch(() => { setProjects([]); setLoading(false); });
  };

  useEffect(() => { fetchProjects(); }, []);

  const addLog = (msg) => {
    const time = new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
    setLogs(prev => [{ msg, time }, ...prev].slice(0, 6));
  };

  const handleLogout = () => {
    setView('selection');
    setPassword('');
    setSearchTerm('');
    setCurrentStudent(null);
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
    const found = safeProjects.find(p => 
      p.clientName.toLowerCase() === studentSearch.toLowerCase() || 
      p.title.toLowerCase() === studentSearch.toLowerCase()
    );

    if (found) {
      setCurrentStudent(found.clientName);
      setView('client-dashboard');
      addLog(`Client Access: ${found.clientName}`);
    } else {
      setStudentResult("not_found");
    }
  };

  // Helper for Days Remaining Countdown
  const getDaysRemaining = (dueDate) => {
    const diff = new Date(dueDate) - new Date().setHours(0,0,0,0);
    return Math.ceil(diff / (1000 * 60 * 60 * 24));
  };

  // Handler for Client Asking Questions
  const sendClientMessage = (e) => {
  e.preventDefault();
  if (!clientMsg.trim()) return;
  
  const newMsg = {
    sender: currentStudent,
    text: clientMsg,
    time: new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' }),
    id: Date.now()
  };

  setMessages(prev => [newMsg, ...prev]);
  addLog(`💬 New message from ${currentStudent}`);
  alert("Message sent to Admin!");
  setClientMsg('');
};

  const exportToExcel = () => {
    const fileType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;charset=UTF-8';
    const dataToExport = projects.map(({ _id, __v, ...rest }) => ({
      "Project Title": rest.title, "Client": rest.clientName, "Progress %": rest.progress,
      "Status": rest.status, "Deadline": new Date(rest.dueDate).toLocaleDateString(),
      "Resources": rest.link, "Description": rest.description
    }));
    const ws = XLSX.utils.json_to_sheet(dataToExport);
    const wb = { Sheets: { 'data': ws }, SheetNames: ['data'] };
    const excelBuffer = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    const data = new Blob([excelBuffer], {type: fileType});
    const url = URL.createObjectURL(data);
    const link = document.createElement('a');
    link.href = url;
    link.setAttribute('download', `NexusPortal_Report_${new Date().toLocaleDateString()}.xlsx`);
    document.body.appendChild(link);
    link.click();
    addLog("Exported report to Excel");
  };

  const handleSubmit = async (e) => {
    e.preventDefault();
    const response = await fetch(`${API_BASE_URL}/api/projects`, {
      method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(formData)
    });
    if (response.ok) {
      playSound('success'); addLog(`Created: ${formData.title}`);
      setFormData({ title: '', description: '', clientName: '', progress: 0, dueDate: '', status: 'Planning', link: '' });
      fetchProjects();
    }
  };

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
  
  const updateProgress = async (id, newProgress) => {
    const project = projects.find(p => p._id === id);
    const updateData = { progress: newProgress };

    if (parseInt(newProgress) === 100) {
      updateData.status = 'Completed';
      const subject = encodeURIComponent(`Project Completed: ${project.title}`);
      const body = encodeURIComponent(`Hi ${project.clientName},\n\nGreat news! Your project "${project.title}" has reached 100% completion. You can view the final details on your NexusPortal dashboard.\n\nBest regards,\nAdmin`);
      window.location.href = `mailto:?subject=${subject}&body=${body}`;
      addLog(`Auto-nudge sent for ${project.title}`);
    } 

    await fetch(`${API_BASE_URL}/api/projects/${id}`, {
      method: 'PATCH',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(updateData)
    });

    fetchProjects(); 
  };

  const deleteProject = async (id) => {
    if (window.confirm("Are you sure you want to delete this project?")) {
      const secondCheck = window.confirm("This action is permanent. Final confirmation: Delete?");
      if (secondCheck) {
        await fetch(`${API_BASE_URL}/api/projects/${id}`, { method: 'DELETE' });
        playSound('delete'); 
        addLog("Project permanently deleted");
        fetchProjects();
      }
    }
  };

  const playSound = (type) => {
    const successSnd = new Audio('https://assets.mixkit.co/active_storage/sfx/2568/2568-preview.mp3');
    const deleteSnd = new Audio('https://assets.mixkit.co/active_storage/sfx/2560/2560-preview.mp3');
    if (type === 'success') successSnd.play().catch(() => {});
    if (type === 'delete') deleteSnd.play().catch(() => {});
  };

  const getAvatarColor = (name) => {
    const colors = ['#4f46e5', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6', '#ec4899'];
    return colors[(name || "").charCodeAt(0) % colors.length];
  };

  const getOverdueStatus = (p) => new Date(p.dueDate) < new Date().setHours(0,0,0,0) && p.progress < 100;

  const safeProjects = Array.isArray(projects) ? projects : [];
  const filteredProjects = safeProjects.filter(p => {
    const search = searchTerm.toLowerCase();
    const matchesSearch = p.title?.toLowerCase().includes(search) || p.clientName?.toLowerCase().includes(search);
    if (activeTab === 'Active') return matchesSearch && p.progress < 100 && !getOverdueStatus(p);
    if (activeTab === 'Completed') return matchesSearch && p.progress >= 100;
    if (activeTab === 'Overdue') return matchesSearch && getOverdueStatus(p);
    return matchesSearch;
  });

  const totalForMath = safeProjects.length || 1;
  const counts = safeProjects.reduce((acc, p) => {
    acc[p.status] = (acc[p.status] || 0) + 1;
    return acc;
  }, {});

  const pP = (counts['Planning'] || 0) / totalForMath * 100;
  const dP = (counts['Development'] || 0) / totalForMath * 100;
  const rP = (counts['Review'] || 0) / totalForMath * 100;
  const pieGradient = `conic-gradient(#cbd5e1 0% ${pP}%, #bfdbfe ${pP}% ${pP + dP}%, #fde68a ${pP + dP}% ${pP + dP + rP}%, #bbf7d0 ${pP + dP + rP}% 100%)`;

  const statsData = [
    ['Total', safeProjects.length],
    ['Active', safeProjects.filter(p => p.progress < 100).length],
    ['Completed', safeProjects.filter(p => p.progress >= 100).length],
    ['Overdue', safeProjects.filter(p => getOverdueStatus(p)).length]
  ];

  if (view === 'client-dashboard') {
    const studentProjects = safeProjects.filter(p => p.clientName.toLowerCase() === currentStudent.toLowerCase());
    // Calculate total progress for a "Course Health" stat
    const avgProgress = studentProjects.length > 0 
      ? Math.round(studentProjects.reduce((acc, p) => acc + p.progress, 0) / studentProjects.length) 
      : 0;

    return (
      <div className={`App ${darkMode ? 'dark-mode' : ''}`}>
        <header className="navbar glass">
          <div className="nav-container">
            <div className="logo-group"><h1>Nexus<span>Portal</span> <small style={{fontSize:'0.6em', opacity:0.6}}>(Client)</small></h1></div>
            <div className="nav-actions">
              <div className="user-profile-pill"></div>
              <span style={{marginRight:'15px', fontWeight:'bold'}}>Hi, {currentStudent}</span>
              <div className="avatar small" style={{backgroundColor: getAvatarColor(currentStudent)}}>{currentStudent[0]}</div>
                <span>{currentStudent}</span>
              <button className="theme-toggle-btn" onClick={() => setDarkMode(!darkMode)}>{darkMode ? '☀️' : '🌙'}</button>
              <button className="logout-btn" onClick={handleLogout}>Exit Portal</button>
            </div>
          </div>
        </header>
        <main className="container dashboard-layout">
          <div className="main-dashboard">
            {/* NEW: Client Welcome Header */}
            <div className="client-welcome-card glass animate-up">
              <div className="welcome-text-group">
                <h2>Welcome back, {currentStudent}! 👋</h2>
                <p>You have {studentProjects.filter(p => p.progress < 100).length} active assignments.</p>
              </div>
              <div className="client-stats-circle">
                <div className="stat-label">Overall Progress</div>
                <div className="stat-value">{avgProgress}%</div>
              </div>
            </div>

            {/* Messaging Section (Integrated cleaner) */}
            <div className="client-interaction-bar glass">
              <form onSubmit={sendClientMessage} className="compact-msg-form">
                <input 
                   type="text" 
                   placeholder="Have a question about your project? Ask here..." 
                   value={clientMsg}
                   onChange={(e) => setClientMsg(e.target.value)}
                />
                <button type="submit" className="ask-btn">Send Message</button>
              </form>
            </div>

            <section className="project-grid">
              {studentProjects.map(project => {
                const days = getDaysRemaining(project.dueDate);
                return (
                  <div key={project._id} className="card client-card animate-up">
                    <div className="card-header">
                      <div className="title-group">
                        <div className={`status-dot ${project.status.toLowerCase()}`}></div>
                        <h3>{project.title}</h3>
                      </div>
                      {project.progress < 100 && (
                        <div className={`countdown-tag ${days < 3 ? 'urgent' : ''}`}>
                          {days > 0 ? `${days}d left` : days === 0 ? "Due Today" : "Overdue"}
                        </div>
                      )}
                    </div>

                    <div className="card-body">
                      <div className="progress-section">
                        <div className="progress-header">
                          <span>Status: <strong>{project.status}</strong></span>
                          <span>{project.progress}%</span>
                        </div>
                        <div className="client-progress-track">
                          <div className="fill" style={{width: `${project.progress}%`}}></div>
                        </div>
                      </div>

                      <div className="resource-footer">
                        {project.link ? (
                          <a href={project.link} target="_blank" rel="noreferrer" className="resource-btn">
                            📂 Access Project Files
                          </a>
                        ) : (
                          <span className="no-resource">No resources attached yet.</span>
                        )}
                      </div>
                    </div>
                  </div>
                );
              })}
            </section>
          </div>
        </main>
      </div>
    );
  }

  if (view === 'selection' || view === 'admin-login' || view === 'student-track') {
    return (
      <div className={`auth-container ${darkMode ? 'dark-mode' : ''}`}>
        <button className="theme-toggle-btn float" onClick={() => setDarkMode(!darkMode)}>{darkMode ? '☀️' : '🌙'}</button>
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
              <input type="password" placeholder="Password" onChange={(e) => setPassword(e.target.value)} autoFocus required />
              <button type="submit" className="action-btn">Enter Dashboard</button>
            </form>
          )}

          {view === 'student-track' && (
            <form onSubmit={handleStudentTrack} className="auth-form">
              <input type="text" placeholder="Search Title/Name" onChange={(e) => setStudentSearch(e.target.value)} autoFocus required />
              <button type="submit" className="action-btn">Search</button>
              {studentResult === "not_found" && <p style={{color:'red', marginTop:'10px'}}>No projects found.</p>}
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
          <div className="logo-group"><h1>Nexus<span>Portal</span></h1></div>
          <div className="nav-actions">
            <button className="export-btn" onClick={exportToExcel}>📊 Export Report</button>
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
                      <input 
                        type="url" 
                        placeholder="Resource Link (https://...)" 
                        value={editFormData.link || ''} 
                        onChange={(e) => setEditFormData({...editFormData, link: e.target.value})} 
                      />
                      <div className="edit-actions">
                        <button className="save-btn" onClick={() => handleUpdate(project._id)}>Save</button>
                        <button className="cancel-btn" onClick={() => setEditingId(null)}>Cancel</button>
                      </div>
                    </div>
                  ) : (
                    <>
                      <div className="card-header">
                        <div className="avatar" style={{backgroundColor: getAvatarColor(project.clientName)}}>{project.clientName[0]}</div>
                        <div className="title-group">
                          <h3>{project.title}</h3>
                          <div className={`status-badge ${project.status?.toLowerCase()}`}>{project.status}</div>
                        </div>
                        <div className="header-actions">
                          <button className="edit-icon-btn" onClick={() => {setEditingId(project._id); setEditFormData(project);}}>✏️</button>
                          <button className="nudge-icon-btn" onClick={() => window.location.href=`mailto:?subject=Project Update: ${project.title}`} title="Nudge Client">📧</button>
                          <button className="delete-btn" onClick={() => deleteProject(project._id)}>🗑️</button>
                        </div>
                      </div>
                      
                      <div className="card-body">
                        <p className="client-tag">Client: {project.clientName}</p>
                        <p className="deadline-text">📅 {new Date(project.dueDate).toLocaleDateString()}</p>
                      </div>

                      <div className="progress-container">
                        <div className="progress-header"><span>{project.progress}%</span></div>
                        <input type="range" min="0" max="100" value={project.progress} onChange={(e) => updateProgress(project._id, e.target.value)} />
                      </div>
                    </>
                  )}
                </div>
              ))}
            </section>
          )}
        </div>

        <aside className="activity-log">
  {/* SECTION 1: Activity Log */}
  <div className="log-section" style={{ flex: '1', minHeight: '200px' }}>
    <div className="log-header">
      <h3>Activity Log</h3>
      {logs.length > 0 && (
        <button className="clear-log-btn" onClick={() => setLogs([])}>Clear</button>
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

  {/* SECTION 2: NEW Student Messages & Reply Feature */}
  <div className="message-section" style={{ flex: '1', minHeight: '250px', borderTop: '1px solid rgba(255,255,255,0.1)', paddingTop: '15px' }}>
    <h3>Client Queries</h3>
    <div className="log-container scrollable-logs" style={{ maxHeight: '250px' }}>
      {messages.length > 0 ? (
        messages.map((m) => (
          <div key={m.id} className="msg-card glass glass animate-up" style={{padding: '12px', marginBottom: '10px', borderRadius: '8px'}}>
            <div style={{display: 'flex', justifyContent: 'space-between', fontSize: '0.75rem', opacity: 0.8, marginBottom: '5px' }}>
              <strong>{m.sender}</strong>
              <span>{m.time}</span>
            </div>
            <p style={{ fontSize: '0.85rem', marginBottom: '10px', lineHeight: '1.4' }}>{m.text}</p>
            <button 
              className="action-btn small" 
              onClick={() => window.location.href=`mailto:?subject=NexusPortal: Answer to your question&body=Hi ${m.sender}, regarding your message: "${m.text}"...`}
              style={{ width: '100%', fontSize: '0.7rem', padding: '6px' }}
            >
              ✉️ Reply to {m.sender}
            </button>
          </div>
        ))
      ) : (
        <p className="no-logs">No messages yet</p>
      )}
    </div>
  </div>

  {/* SECTION 3: Status Overview */}
  <div className="pie-section" style={{ marginTop: 'auto', paddingTop: '15px' }}>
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

  <footer className="sidebar-footer" style={{ marginTop: '10px' }}>
    <p>© {new Date().getFullYear()} NexusPortal</p>
    <div className="version-tag">v1.0.5</div>
  </footer>
</aside>
      </main>
    </div>
  );
}

export default App;