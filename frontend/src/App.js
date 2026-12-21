import React, { useState, useRef, useCallback, useEffect } from 'react';
import axios from 'axios';
import './App.css';


const API_BASE =
  process.env.REACT_APP_API_BASE || 'http://localhost:5000/api';
const HISTORY_KEY = 'nsight_resume_history';
const STATS_KEY   = 'nsight_stats';

// ── Helpers ─────────────────────────────────────────────
function saveToHistory(filename, data) {
  try {
    const existing = JSON.parse(localStorage.getItem(HISTORY_KEY) || '[]');
    const entry = {
      id: Date.now(),
      filename,
      name:  data.name  || filename,
      title: data.title || '',
      date:  new Date().toLocaleDateString('en-IN', { day:'2-digit', month:'short', year:'numeric' }),
      data
    };
    const updated = [entry, ...existing.filter(e => e.filename !== filename)].slice(0, 20);
    localStorage.setItem(HISTORY_KEY, JSON.stringify(updated));
    return updated;
  } catch { return []; }
}

function loadHistory() {
  try { return JSON.parse(localStorage.getItem(HISTORY_KEY) || '[]'); }
  catch { return []; }
}

function getStats() {
  try { return JSON.parse(localStorage.getItem(STATS_KEY) || '{"count":0}'); }
  catch { return { count: 0 }; }
}

function incrementStats() {
  const s = getStats();
  const updated = { count: (s.count || 0) + 1 };
  localStorage.setItem(STATS_KEY, JSON.stringify(updated));
  return updated;
}

function buildDownloadName(data, fallback = 'resume') {
  const clean = (s) =>
    (s || '')
      .replace(/[\\/:*?"<>|]/g, '')   // remove illegal filename chars
      .trim()
      .replace(/\s+/g, '_')           // spaces -> underscores
      .replace(/^[._]+|[._]+$/g, '');
  const parts = [clean(data?.name)].filter(Boolean);
  return parts.length ? parts.join('_') : fallback;
}


// ── Theme Toggle ─────────────────────────────────────────
function ThemeToggle({ theme, onToggle }) {
  return (
    <button className="theme-toggle" onClick={onToggle} aria-label="Toggle theme">
      {theme === 'dark' ? (
        <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
          <circle cx="12" cy="12" r="5"/>
          <line x1="12" y1="1" x2="12" y2="3"/><line x1="12" y1="21" x2="12" y2="23"/>
          <line x1="4.22" y1="4.22" x2="5.64" y2="5.64"/><line x1="18.36" y1="18.36" x2="19.78" y2="19.78"/>
          <line x1="1" y1="12" x2="3" y2="12"/><line x1="21" y1="12" x2="23" y2="12"/>
          <line x1="4.22" y1="19.78" x2="5.64" y2="18.36"/><line x1="18.36" y1="5.64" x2="19.78" y2="4.22"/>
        </svg>
      ) : (
        <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
          <path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z"/>
        </svg>
      )}
    </button>
  );
}

// ── Statistics Cards ─────────────────────────────────────
function StatsCards({ count }) {
  const stats = [
    {
      value: count,
      label: 'Resumes Processed',
      icon: (
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
          <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
          <polyline points="14 2 14 8 20 8"/>
        </svg>
      ),
      color: 'blue',
    },
    {
      value: '100%',
      label: 'Content Preserved',
      icon: (
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
          <polyline points="20 6 9 17 4 12"/>
        </svg>
      ),
      color: 'green',
    },
    {
      value: 'Nsight',
      label: 'Format Standard',
      icon: (
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
          <rect x="3" y="3" width="18" height="18" rx="2"/><line x1="9" y1="3" x2="9" y2="21"/>
          <line x1="3" y1="9" x2="21" y2="9"/>
        </svg>
      ),
      color: 'purple',
    },
  ];
  return (
    <div className="stats-row">
      {stats.map((s, i) => (
        <div key={i} className={`stat-card stat-${s.color}`}>
          <div className="stat-icon">{s.icon}</div>
          <div className="stat-value">{s.value}</div>
          <div className="stat-label">{s.label}</div>
        </div>
      ))}
    </div>
  );
}

// ── Progress Steps ────────────────────────────────────────
function ProgressSteps({ step }) {
  const steps = [
    { id: 1, label: 'Upload', icon: (
      <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5">
        <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
        <polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/>
      </svg>
    )},
    { id: 2, label: 'Processing', icon: (
      <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5">
        <polygon points="13 2 3 14 12 14 11 22 21 10 12 10 13 2"/>
      </svg>
    )},
    { id: 3, label: 'Ready', icon: (
      <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5">
        <polyline points="20 6 9 17 4 12"/>
      </svg>
    )},
  ];
  return (
    <div className="progress-steps">
      {steps.map((s, i) => (
        <React.Fragment key={s.id}>
          <div className={`step-item ${step === s.id ? 'active' : ''} ${step > s.id ? 'done' : ''}`}>
            <div className="step-circle">
              {step > s.id ? (
                <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="3">
                  <polyline points="20 6 9 17 4 12"/>
                </svg>
              ) : s.icon}
            </div>
            <span className="step-label">{s.label}</span>
          </div>
          {i < steps.length - 1 && (
            <div className={`step-connector ${step > s.id ? 'done' : ''}`}></div>
          )}
        </React.Fragment>
      ))}
    </div>
  );
}

// ── Upload Zone ───────────────────────────────────────────
function UploadZone({ onFileSelect, file, isDragging, setIsDragging }) {
  const inputRef = useRef();
  const handleDrop = useCallback((e) => {
    e.preventDefault(); setIsDragging(false);
    const dropped = e.dataTransfer.files[0];
    if (
      dropped &&
      /\.(pdf|doc|docx)$/i.test(dropped.name)
    ) {
      onFileSelect(dropped);
    }
  }, [onFileSelect, setIsDragging]);

  return (
    <div
      className={`upload-zone ${isDragging ? 'dragging' : ''} ${file ? 'has-file' : ''}`}
      onDrop={handleDrop}
      onDragOver={(e) => { e.preventDefault(); setIsDragging(true); }}
      onDragLeave={() => setIsDragging(false)}
      onClick={() => inputRef.current.click()}
    >
      <input
        ref={inputRef}
        type="file"
        accept=".pdf,.doc,.docx"
        style={{ display: 'none' }}
        onChange={(e) => {
          const selected = e.target.files[0];
          if (selected) onFileSelect(selected);
          e.target.value = '';
        }}
      />
      {file ? (
        <div className="file-selected">
          <div className="file-icon">
            <svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.5">
              <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
              <polyline points="14 2 14 8 20 8"/>
            </svg>
          </div>
          <div className="file-info">
            <span className="file-name">{file.name}</span>
            <span className="file-size">{(file.size / 1024).toFixed(1)} KB · {file.name.split('.').pop().toUpperCase()} · Uploaded {new Date().toLocaleDateString('en-IN',{day:'2-digit',month:'short',year:'numeric'})}</span>
          </div>
          <div className="file-badge">{file.name.split('.').pop().toUpperCase()}</div>
        </div>
      ) : (
        <div className="upload-prompt">
          <div className="upload-icon">
            <svg width="28" height="28" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.5">
              <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
              <polyline points="17 8 12 3 7 8"/>
              <line x1="12" y1="3" x2="12" y2="15"/>
            </svg>
          </div>
          <p className="upload-title">Drop candidate resume here</p>
          <p className="upload-sub">Supports PDF, DOC and DOCX formats</p>
        </div>
      )}
    </div>
  );
}

// ── Loading Spinner ───────────────────────────────────────
function LoadingSpinner({ elapsed }) {
  const messages = ['Extracting content…', 'Fixing grammar & spelling…', 'Structuring sections…', 'Almost ready…'];
  const [msgIdx, setMsgIdx] = useState(0);
  useEffect(() => {
    const t = setInterval(() => setMsgIdx(i => (i + 1) % messages.length), 1800);
    return () => clearInterval(t);
  }, []);
  return (
    <div className="loading-state">
      <div className="spinner">
        <div className="spinner-ring"></div>
        <div className="spinner-ring spinner-ring-2"></div>
        <div className="spinner-ring spinner-ring-3"></div>
      </div>
      <p className="loading-text">Processing with AI…</p>
      <p className="loading-sub">{messages[msgIdx]}</p>
      {elapsed > 0 && <p className="loading-elapsed">{elapsed}s elapsed</p>}
    </div>
  );
}

// ── Toast Notification ────────────────────────────────────
function Toast({ message, type, onClose }) {
  useEffect(() => {
    const t = setTimeout(onClose, 3500);
    return () => clearTimeout(t);
  }, [onClose]);
  return (
    <div className={`toast toast-${type}`}>
      <div className="toast-icon">
        {type === 'success' ? (
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5">
            <polyline points="20 6 9 17 4 12"/>
          </svg>
        ) : (
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
            <circle cx="12" cy="12" r="10"/><line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/>
          </svg>
        )}
      </div>
      <span>{message}</span>
      <button className="toast-close" onClick={onClose}>×</button>
    </div>
  );
}

// ── Resume History ────────────────────────────────────────
function ResumeHistory({ history, onReload, onDelete, onClear }) {
  return (
    <div className="history-panel">
      <div className="history-header">
        <div className="history-title">
          <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
            <circle cx="12" cy="12" r="10"/><polyline points="12 6 12 12 16 14"/>
          </svg>
          Recently Processed
          {history.length > 0 && <span className="tab-count" style={{marginLeft:6}}>{history.length}</span>}
        </div>
        {history.length > 0 && <button className="history-clear" onClick={onClear}>Clear All</button>}
      </div>
      {history.length === 0 && (
        <div className="history-empty">
          <svg width="32" height="32" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.5">
            <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
            <polyline points="14 2 14 8 20 8"/>
          </svg>
          <p>No resumes processed yet</p>
          <span>Formatted resumes will appear here for quick access</span>
        </div>
      )}
      <div className="history-list">
        {history.map(entry => (
          <div key={entry.id} className="history-item">
            {/*<div className="history-avatar"> <img src={`https://api.dicebear.com/9.x/initials/svg?seed=${entry.name}`} alt={entry.name} className="avatar-img"/> </div>*/}
            <div
              className="history-avatar"
              style={{
                backgroundColor: [
                  "#EBCFC7", // peach
                  "#D8E7C9", // sage green
                  "#D6E4F5", // powder blue
                  "#E8EECF", // pale olive
                  "#F1D7CB", // coral
                  "#D9ECF5", // aqua
                  "#E4D9F3", // lavender
                  "#D9EAE4", // mint
                  "#F4E4CC", // sand
                  "#E6D7F4"  // lilac
                ][entry.name.charCodeAt(0) % 10]
              }}
            >
              {entry.name
                .split(" ")
                .slice(0, 2)
                .map(word => word[0])
                .join("")
                .toUpperCase()}
            </div>
            <div className="history-info" onClick={() => onReload(entry)} style={{ cursor: 'pointer' }}>
              <span className="history-name">{entry.name || entry.filename}</span>
              <span className="history-meta">{entry.title ? entry.title.slice(0, 40) + (entry.title.length > 40 ? '…' : '') : entry.filename}</span>
            </div>
            <div className="history-date">{entry.date}</div>
            <div className="history-actions">
              <button className="hist-btn hist-reload" title="Reload" onClick={() => onReload(entry)}>
                <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5">
                  <polyline points="1 4 1 10 7 10"/><path d="M3.51 15a9 9 0 1 0 .49-4.62"/>
                </svg>
              </button>
              <button className="hist-btn hist-delete" title="Remove" onClick={() => onDelete(entry.id)}>
                <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5">
                  <polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/>
                  <path d="M10 11v6"/><path d="M14 11v6"/><path d="M9 6V4h6v2"/>
                </svg>
              </button>
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

// ── Candidate Info Card ───────────────────────────────────
function CandidateCard({ data, editable, onChange }) {
  const fields = [
    { label: 'Full Name', key: 'name' },
    { label: 'Role',      key: 'title' },
    { label: 'Email',     key: 'email' },
    { label: 'Phone',     key: 'phone' },
    { label: 'Location',  key: 'location' },
  ];
  const visibleFields = editable
    ? fields
    : fields.filter(f => data[f.key] && data[f.key] !== 'Not specified');

  return (
    <div className="candidate-card">
      <div className="candidate-card-header">
        <div
          className="candidate-avatar"
          style={{
            backgroundColor: [
              "#EBCFC7","#D8E7C9","#D6E4F5","#E8EECF","#F1D7CB",
              "#D9ECF5","#E4D9F3","#D9EAE4","#F4E4CC","#E6D7F4"
            ][(data.name || 'X').charCodeAt(0) % 10]
          }}
        >
          {(data.name || '?')
            .split(" ").slice(0, 2).map(word => word[0]).join("").toUpperCase()}
        </div>
        <div style={{ flex: 1 }}>
          {editable ? (
            <>
              <input
                className="edit-input edit-input-name"
                value={data.name || ''}
                placeholder="Full Name"
                onChange={e => onChange('name', e.target.value)}
              />
              <input
                className="edit-input edit-input-role"
                value={data.title || ''}
                placeholder="Role / Title"
                onChange={e => onChange('title', e.target.value)}
              />
            </>
          ) : (
            <>
              <div className="candidate-name">{data.name}</div>
              <div className="candidate-role">{data.title}</div>
            </>
          )}
        </div>
      </div>
      <div className="candidate-rows">
        {visibleFields.map((f, i) => (
          <div key={i} className="candidate-row">
            <span className="candidate-label">{f.label}</span>
            {editable ? (
              <input
                className="edit-input"
                value={data[f.key] || ''}
                placeholder={f.label}
                onChange={e => onChange(f.key, e.target.value)}
              />
            ) : (
              <span className="candidate-value">{data[f.key]}</span>
            )}
          </div>
        ))}
      </div>
    </div>
  );
}

// ── Section Tabs ──────────────────────────────────────────
const TABS = [
  { id: 'all',        label: 'All' },
  { id: 'summary',    label: '📋 Summary' },
  { id: 'skills',     label: '🛠 Skills' },
  { id: 'experience', label: '💼 Experience' },
  { id: 'education',  label: '🎓 Education' },
  { id: 'projects',   label: '🚀 Projects' },
];

function SectionTabs({ active, onChange, data }) {
  const available = TABS.filter(t => {
    if (t.id === 'all')        return true;
    if (t.id === 'summary')    return data.summary?.length > 0 || data.key_points?.length > 0;
    if (t.id === 'skills')     return data.technical_skills?.length > 0;
    if (t.id === 'experience') return data.professional_experience?.length > 0;
    if (t.id === 'education')  return data.education?.length > 0 || data.certifications?.length > 0 || data.career_timeline?.length > 0;
    if (t.id === 'projects')   return data.projects?.length > 0;
    return false;
  });
  return (
    <div className="section-tabs">
      {available.map(t => (
        <button key={t.id} className={`section-tab ${active === t.id ? 'active' : ''}`} onClick={() => onChange(t.id)}>
          {t.label}
          {t.id === 'projects' && data.projects?.length > 0 && (
            <span className="tab-count">{data.projects.length}</span>
          )}
        </button>
      ))}
    </div>
  );
}

// ── Collapsible Section ───────────────────────────────────
function CollapsibleSection({ title, defaultOpen = true, children, onCopy }) {
  const [open, setOpen] = useState(defaultOpen);
  return (
    <div className="collapsible-section">
      <div className="collapsible-header" onClick={() => setOpen(o => !o)}>
        <div className="collapsible-left">
          <span className={`collapse-arrow ${open ? 'open' : ''}`}>
            <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5">
              <polyline points="6 9 12 15 18 9"/>
            </svg>
          </span>
          <h3 className="section-title">{title}</h3>
        </div>
        {onCopy && (
          <button className="copy-section-btn" onClick={(e) => { e.stopPropagation(); onCopy(); }} title="Copy to clipboard">
            <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
              <rect x="9" y="9" width="13" height="13" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/>
            </svg>
            Copy
          </button>
        )}
      </div>
      {open && <div className="collapsible-body">{children}</div>}
    </div>
  );
}


// ── Editable list of plain strings (summary, key points, certs) ──
function EditableBulletList({ items, onChange, placeholder = 'Enter text…' }) {
  const list = items || [];
  const update = (i, val) => { const next = [...list]; next[i] = val; onChange(next); };
  const remove = (i) => onChange(list.filter((_, idx) => idx !== i));
  const add = () => onChange([...list, '']);
  return (
    <div className="edit-list">
      {list.map((item, i) => (
        <div key={i} className="edit-list-row">
          <textarea
            className="edit-textarea"
            rows={2}
            value={item}
            placeholder={placeholder}
            onChange={e => update(i, e.target.value)}
          />
          <button className="edit-remove-btn" onClick={() => remove(i)}>✕</button>
        </div>
      ))}
      <button className="edit-add-btn" onClick={add}>+ Add line</button>
    </div>
  );
}

// ── Editable technical skills (category + detail) ──
function EditableSkillsList({ items, onChange }) {
  const list = items || [];
  const update = (i, field, val) =>
    onChange(list.map((it, idx) => (idx === i ? { ...it, [field]: val } : it)));
  const remove = (i) => onChange(list.filter((_, idx) => idx !== i));
  const add = () => onChange([...list, { category: '', detail: '' }]);
  return (
    <div className="edit-list">
      {list.map((it, i) => (
        <div key={i} className="edit-row-inline">
          <input className="edit-input" placeholder="Category"
            value={it.category || ''} onChange={e => update(i, 'category', e.target.value)} />
          <input className="edit-input" placeholder="Detail"
            value={it.detail || ''} onChange={e => update(i, 'detail', e.target.value)} />
          <button className="edit-remove-btn" onClick={() => remove(i)}>✕</button>
        </div>
      ))}
      <button className="edit-add-btn" onClick={add}>+ Add skill</button>
    </div>
  );
}

// ── Editable education entries ──
function EditableEducationList({ items, onChange }) {
  const list = items || [];
  const update = (i, field, val) =>
    onChange(list.map((it, idx) => (idx === i ? { ...it, [field]: val } : it)));
  const remove = (i) => onChange(list.filter((_, idx) => idx !== i));
  const add = () => onChange([...list, { institution: '', location: '', year: '', degree: '' }]);
  return (
    <div className="edit-list">
      {list.map((it, i) => (
        <div key={i} className="edit-edu-row">
          <input className="edit-input" placeholder="Institution" value={it.institution || ''} onChange={e => update(i, 'institution', e.target.value)} />
          <input className="edit-input" placeholder="Location" value={it.location || ''} onChange={e => update(i, 'location', e.target.value)} />
          <input className="edit-input" placeholder="Year (e.g. 2018-2022)" value={it.year || ''} onChange={e => update(i, 'year', e.target.value)} />
          <input className="edit-input" placeholder="Degree" value={it.degree || ''} onChange={e => update(i, 'degree', e.target.value)} />
          <button className="edit-remove-btn" onClick={() => remove(i)}>✕</button>
        </div>
      ))}
      <button className="edit-add-btn" onClick={add}>+ Add education</button>
    </div>
  );
}

// ── Editable career timeline (company + duration) ──
function EditableTimelineList({ items, onChange }) {
  const list = items || [];
  const update = (i, field, val) =>
    onChange(list.map((it, idx) => (idx === i ? { ...it, [field]: val } : it)));
  const remove = (i) => onChange(list.filter((_, idx) => idx !== i));
  const add = () => onChange([...list, { company: '', duration: '' }]);
  return (
    <div className="edit-list">
      {list.map((it, i) => (
        <div key={i} className="edit-row-inline">
          <input className="edit-input" placeholder="Company"
            value={it.company || ''} onChange={e => update(i, 'company', e.target.value)} />
          <input className="edit-input" placeholder="Duration (e.g. Sep 2019 – Oct 2024)"
            value={it.duration || ''} onChange={e => update(i, 'duration', e.target.value)} />
          <button className="edit-remove-btn" onClick={() => remove(i)}>✕</button>
        </div>
      ))}
      <button className="edit-add-btn" onClick={add}>+ Add timeline entry</button>
    </div>
  );
}


// ── Editable experience / projects (shared shape) ──
function EditableExperienceList({ items, onChange, kind = 'experience' }) {
  const list = items || [];
  const update = (i, field, val) =>
    onChange(list.map((it, idx) => (idx === i ? { ...it, [field]: val } : it)));
  const updateResp = (i, respItems) => update(i, 'responsibilities', respItems);
  const remove = (i) => onChange(list.filter((_, idx) => idx !== i));
  const add = () => onChange([...list, {
    duration: '', role: '', company: '', location: '',
    project: '', client: '', technologies: '', about_client: '',
    responsibilities: []
  }]);

  const fields = kind === 'projects'
    ? [['duration','Duration'],['role','Role'],['project','Project'],['client','Client'],['technologies','Technologies'],['about_client','About Client']]
    : [['duration','Duration'],['role','Role'],['company','Company'],['location','Location']];

  return (
    <div className="edit-list">
      {list.map((it, i) => (
        <div key={i} className="edit-exp-block">
          <div className="edit-exp-grid">
            {fields.map(([key, label]) => (
              <input key={key} className="edit-input" placeholder={label}
                value={it[key] || ''} onChange={e => update(i, key, e.target.value)} />
            ))}
          </div>
          <div className="edit-exp-resp-label">Responsibilities</div>
          <EditableBulletList
            items={it.responsibilities || []}
            onChange={updateResp.bind(null, i)}
            placeholder="Responsibility…"
          />
          <button className="edit-remove-btn edit-remove-block" onClick={() => remove(i)}>✕ Remove entry</button>
        </div>
      ))}
      <button className="edit-add-btn" onClick={add}>+ Add {kind === 'projects' ? 'project' : 'experience'}</button>
    </div>
  );
}


// ── Result Panel ──────────────────────────────────────────
function ResultPanel({ result, onReset, onDownload, downloading, processingTime, onToast, onDataChange, onSaveToSharePoint }) {
  const d = result.data;
  const [activeTab, setActiveTab] = useState('all');
  const [fontSize, setFontSize]   = useState(13);
  const [editMode, setEditMode]   = useState(false);
  const outputRef = useRef();

  const show = (sec) => activeTab === 'all' || activeTab === sec;

  const copyText = (text) => {
    navigator.clipboard.writeText(text);
    onToast('Copied to clipboard', 'success');
  };

  // Generic updater: mutate a field on a cloned copy of data, push up to App
  const updateField = (key, value) => {
    onDataChange({ ...d, [key]: value });
  };

  const summaryText = (d.summary || []).join('\n');

  return (
    <div className="result-panel">
      {/* Header */}
      <div className="result-header">
        <div className="result-meta">
          <div className="success-dot"></div>
          <span className="result-filename">{result.filename}</span>
          <span className="result-badge">
            <svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5">
              <polyline points="20 6 9 17 4 12"/>
            </svg>
            Formatted Successfully
          </span>
          {processingTime && (
            <span className="processing-time">
              <svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                <circle cx="12" cy="12" r="10"/><polyline points="12 6 12 12 16 14"/>
              </svg>
              {processingTime}s
            </span>
          )}
        </div>
        <div className="result-actions">
          <button className="action-btn" onClick={onReset}>
            <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
              <polyline points="1 4 1 10 7 10"/><path d="M3.51 15a9 9 0 1 0 .49-4.62"/>
            </svg>
            New Resume
          </button>

          <button
            className={`action-btn ${editMode ? 'action-btn-active' : ''}`}
            onClick={() => setEditMode(m => !m)}
          >
            <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
              <path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/>
              <path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"/>
            </svg>
            {editMode ? 'Done Editing' : 'Edit'}
          </button>

          <div className="download-dropdown">
            <button className={`download-btn ${downloading ? 'loading' : ''}`} disabled={downloading}>
              {downloading ? (
                <><div className="btn-spinner"></div>Generating…</>
              ) : (
                <>
                  <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5">
                    <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
                    <polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/>
                  </svg>
                  Download ⬇
                </>
              )}
            </button>
            {!downloading && (
              <div className="dropdown-menu">
                <div onClick={() => onDownload("docx")}>Download DOCX</div>
                <div onClick={() => onDownload("pdf")}>Download PDF</div>
                <div className="dropdown-sep"></div>
                <div onClick={() => onSaveToSharePoint("docx")}>Save DOCX to SharePoint</div>
                <div onClick={() => onSaveToSharePoint("pdf")}>Save PDF to SharePoint</div>
              </div>
            )}
          </div>
        </div>
      </div>

      {/* Sticky candidate card + tabs + zoom — always visible */}
      <div className="result-sticky-top">
        <CandidateCard
          data={d}
          editable={editMode}
          onChange={updateField}
        />
        <div className="tabs-zoom-row">
          <SectionTabs active={activeTab} onChange={setActiveTab} data={d} />
          <div className="zoom-controls">
            <button className="zoom-btn" onClick={() => setFontSize(s => Math.max(10, s - 1))} title="Decrease font size">
              <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5"><line x1="5" y1="12" x2="19" y2="12"/></svg>
            </button>
            <span className="zoom-label">{fontSize}px</span>
            <button className="zoom-btn" onClick={() => setFontSize(s => Math.min(20, s + 1))} title="Increase font size">
              <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5"><line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/></svg>
            </button>
          </div>
        </div>
      </div>

      {/* Scrollable preview */}
      <div className="resume-output" ref={outputRef} style={{ fontSize }}>

        {show('summary') && (editMode || d.summary?.length > 0) && (
          <CollapsibleSection title="Professional Summary" onCopy={!editMode ? () => copyText(summaryText) : null}>
            {editMode ? (
              <EditableBulletList items={d.summary} onChange={(v) => updateField('summary', v)} placeholder="Summary line…" />
            ) : (
              d.summary.map((s, i) => <p key={i} className="resume-line bullet">• {s}</p>)
            )}
          </CollapsibleSection>
        )}

        {show('summary') && (editMode || d.key_points?.length > 0) && (
          <CollapsibleSection title="Key Points">
            {editMode ? (
              <EditableBulletList items={d.key_points} onChange={(v) => updateField('key_points', v)} placeholder="Key point…" />
            ) : (
              d.key_points.map((k, i) => <p key={i} className="resume-line bullet">• {k}</p>)
            )}
          </CollapsibleSection>
        )}

        {/* ⬇️ NEW: Accomplishments */}
        {show('summary') && (editMode || d.accomplishments?.length > 0) && (
          <CollapsibleSection title="Accomplishments">
            {editMode ? (
              <EditableBulletList items={d.accomplishments} onChange={(v) => updateField('accomplishments', v)} placeholder="Accomplishment…" />
            ) : (
              d.accomplishments.map((a, i) => <p key={i} className="resume-line bullet">• {a}</p>)
            )}
          </CollapsibleSection>
        )}

        {show('skills') && (editMode || d.technical_skills?.length > 0) && (
          <CollapsibleSection
            title="Technical Skills"
            onCopy={!editMode ? () => copyText(d.technical_skills.map(s => `${s.category}: ${s.detail}`).join('\n')) : null}
          >
            {editMode ? (
              <EditableSkillsList items={d.technical_skills} onChange={(v) => updateField('technical_skills', v)} />
            ) : (
              d.technical_skills.map((s, i) => (
                <p key={i} className="resume-line"><strong>{s.category}:</strong> {s.detail}</p>
              ))
            )}
          </CollapsibleSection>
        )}

        {show('education') && (editMode || d.certifications?.length > 0) && (
          <CollapsibleSection title="Certifications">
            {editMode ? (
              <EditableBulletList items={d.certifications} onChange={(v) => updateField('certifications', v)} placeholder="Certification…" />
            ) : (
              d.certifications.map((c, i) => <p key={i} className="resume-line bullet">• {c}</p>)
            )}
          </CollapsibleSection>
        )}

        {show('education') && (editMode || d.education?.length > 0) && (
          <CollapsibleSection title="Education">
            {editMode ? (
              <EditableEducationList items={d.education} onChange={(v) => updateField('education', v)} />
            ) : (
              d.education.map((e, i) => (
                <div key={i} className="edu-block">
                  <div className="edu-degree">{e.degree}</div>
                  <div className="edu-inst">{e.institution}{e.location ? `, ${e.location}` : ''} · {e.year}</div>
                </div>
              ))
            )}
          </CollapsibleSection>
        )}

        {/* ⬇️ NEW: Career Timeline */}
        {show('education') && (editMode || d.career_timeline?.length > 0) && (
          <CollapsibleSection title="Career Timeline">
            {editMode ? (
              <EditableTimelineList items={d.career_timeline} onChange={(v) => updateField('career_timeline', v)} />
            ) : (
              d.career_timeline.map((c, i) => (
                <p key={i} className="resume-line bullet">• {c.company}{c.duration ? ` — ${c.duration}` : ''}</p>
              ))
            )}
          </CollapsibleSection>
        )}


        {show('experience') && (editMode || d.professional_experience?.length > 0) && (
          <CollapsibleSection title="Professional Experience">
            {editMode ? (
              <EditableExperienceList
                items={d.professional_experience}
                onChange={(v) => updateField('professional_experience', v)}
                kind="experience"
              />
            ) : (
              d.professional_experience.map((exp, i) => (
                <div key={i} className="experience-block">
                  <p className="company">{exp.company}</p>
                  <p className="role">{exp.role}</p>
                  {exp.responsibilities?.map((r, j) => (
                    <p key={j} className="resume-line bullet">• {r}</p>
                  ))}
                </div>
              ))
            )}
          </CollapsibleSection>
        )}

        {show('projects') && (editMode || d.projects?.length > 0) && (
          <CollapsibleSection title={`Projects (${d.projects?.length || 0})`} defaultOpen={activeTab === 'projects'}>
            {editMode ? (
              <EditableExperienceList
                items={d.projects}
                onChange={(v) => updateField('projects', v)}
                kind="projects"
              />
            ) : (
              d.projects.map((p, i) => (
                <div key={i} className="job-block">
                  <div className="job-top">
                    <span className="job-company">{p.project} — {p.client}</span>
                    <span className="job-duration">{p.duration}</span>
                  </div>
                  <div className="job-title">{p.role} · {p.technologies}</div>
                  {p.responsibilities?.slice(0, 3).map((r, j) => (
                    <p key={j} className="resume-line bullet">• {r}</p>
                  ))}
                  {p.responsibilities?.length > 3 && (
                    <p className="resume-line more-badge">+{p.responsibilities.length - 3} more in DOCX</p>
                  )}
                </div>
              ))
            )}
          </CollapsibleSection>
        )}

        <div className="download-hint">
          <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
            <circle cx="12" cy="12" r="10"/><line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/>
          </svg>
          {editMode
            ? 'Editing mode — changes apply instantly and will be included in the download.'
            : 'All content preserved in full. Download DOCX to get the complete Nsight-formatted document.'}
        </div>
      </div>
    </div>
  );
}

// ── Scroll to Top ─────────────────────────────────────────
function ScrollToTop() {
  const [visible, setVisible] = useState(false);
  useEffect(() => {
    const onScroll = () => setVisible(window.scrollY > 300);
    window.addEventListener('scroll', onScroll);
    return () => window.removeEventListener('scroll', onScroll);
  }, []);
  if (!visible) return null;
  return (
    <button className="scroll-top-btn" onClick={() => window.scrollTo({ top: 0, behavior: 'smooth' })} title="Back to top">
      <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5">
        <polyline points="18 15 12 9 6 15"/>
      </svg>
    </button>
  );
}


// ── SharePoint Picker ─────────────────────────────────────
function SharePointPicker({ onPick, onClose }) {
  const [files, setFiles]     = useState([]);
  const [loading, setLoading] = useState(true);
  const [error, setError]     = useState(null);
  const [q, setQ]             = useState('');

  useEffect(() => {
    axios.get(`${API_BASE}/sharepoint/files`)
      .then(r => setFiles(r.data.files))
      .catch(e => setError(e.response?.data?.error || 'Could not load SharePoint files.'))
      .finally(() => setLoading(false));
  }, []);

  const filtered = files.filter(f => f.name.toLowerCase().includes(q.toLowerCase()));

  return (
    <div className="sp-overlay" onClick={onClose}>
      <div className="sp-modal" onClick={e => e.stopPropagation()}>
        <div className="sp-head">
          <h3>Select resume from SharePoint</h3>
          <button className="toast-close" onClick={onClose}>×</button>
        </div>
        <input className="edit-input" placeholder="Search by name…" value={q}
               onChange={e => setQ(e.target.value)} />
        <div className="sp-list">
          {loading && <p className="sp-msg">Loading from SharePoint…</p>}
          {error && <p className="sp-msg sp-err">{error}</p>}
          {!loading && !error && filtered.length === 0 && <p className="sp-msg">No resumes found</p>}
          {filtered.slice(0, 200).map(f => (
            <div key={f.id} className="sp-item" onClick={() => onPick(f)}>
              <span className="sp-name">{f.name}</span>
              <span className="sp-meta">
                {(f.size / 1024).toFixed(0)} KB · {new Date(f.modified).toLocaleDateString('en-IN', { day: '2-digit', month: 'short', year: 'numeric' })}
              </span>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}


// ── App ───────────────────────────────────────────────────
export default function App() {
  const [theme, setTheme]             = useState(() => localStorage.getItem('nsight_theme') || 'light');
  const [file, setFile]               = useState(null);
  const [isDragging, setIsDragging]   = useState(false);
  const [loading, setLoading]         = useState(false);
  const [result, setResult]           = useState(null);
  const [error, setError]             = useState(null);
  const [downloading, setDownloading] = useState(false);
  const [history, setHistory]         = useState(loadHistory);
  const [step, setStep]               = useState(1);
  const [toast, setToast]             = useState(null);
  const [stats, setStats]             = useState(getStats);
  const [processingTime, setProcessingTime] = useState(null);
  const [elapsed, setElapsed]         = useState(0);
  const timerRef                      = useRef(null);
  const [spOpen, setSpOpen] = useState(false);
  // Persist theme
  useEffect(() => { localStorage.setItem('nsight_theme', theme); }, [theme]);

  // Step sync
  useEffect(() => {
    if (result)       setStep(3);
    else if (loading) setStep(2);
    else              setStep(1);
  }, [result, loading]);

  const showToast = (message, type = 'success') => {
    setToast({ message, type });
  };

  const runFormat = async (doRequest) => {
  setLoading(true); setError(null); setResult(null); setElapsed(0);
  const startTime = Date.now();
  timerRef.current = setInterval(() => {
    setElapsed(Math.floor((Date.now() - startTime) / 1000));
  }, 1000);
  try {
    const res = await doRequest();
    setProcessingTime(((Date.now() - startTime) / 1000).toFixed(1));
    setResult(res.data);
    setHistory(saveToHistory(res.data.filename, res.data.data));
    setStats(incrementStats());
    showToast('Resume formatted successfully!', 'success');
  } catch (err) {
    setError(err.response?.data?.error || 'Something went wrong. Make sure the backend is running.');
  } finally {
    clearInterval(timerRef.current);
    setLoading(false);
  }
};

const handleFormat = () => {
  if (!file) return;
  const fd = new FormData();
  fd.append('file', file);
  runFormat(() => axios.post(`${API_BASE}/format-resume`, fd,
    { headers: { 'Content-Type': 'multipart/form-data' } }));
};

const handleSharePointFormat = (f) => {
  setSpOpen(false);
  runFormat(() => axios.post(`${API_BASE}/sharepoint/format`, { item_id: f.id, name: f.name }));
};
  

  const handleDownload = async (format = "docx") => {
  if (!result) return;
  setDownloading(true);

  try {
    const res = await axios.post(
      `${API_BASE}/download-file`,   // 👈 CHANGED
      {
        data: result.data,
        filename: result.filename,
        format: format              // 👈 NEW
      },
      { responseType: 'blob' }
    );

    const blob = new Blob([res.data]);
    const url = window.URL.createObjectURL(blob);

    const link = document.createElement('a');
    link.href = url;

            const baseName = buildDownloadName(
      result.data,
      result.filename.replace(/\.[^.]+$/, '')
    );
    link.setAttribute('download', `${baseName}_Nsight.${format === 'pdf' ? 'pdf' : 'docx'}`);

    document.body.appendChild(link);
    link.click();
    link.remove();

    window.URL.revokeObjectURL(url);

    showToast(
      format === "pdf"
        ? 'Nsight PDF downloaded successfully!'
        : 'Nsight DOCX downloaded successfully!',
      'success'
    );

  } catch {
    showToast('Download failed. Check backend terminal.', 'error');
  } finally {
    setDownloading(false);
  }
};

const handleSaveToSharePoint = async (format = 'docx') => {
  if (!result) return;
  setDownloading(true);
  try {
    const res = await axios.post(`${API_BASE}/sharepoint/upload`, {
      data: result.data, filename: result.filename, format
    });
    showToast(`Saved to SharePoint: ${res.data.name}`, 'success');
  } catch (err) {
    showToast(err.response?.data?.error || 'SharePoint upload failed.', 'error');
  } finally {
    setDownloading(false);
  }
};

  const handleReset = () => { setFile(null); setResult(null); setError(null); setStep(1); setProcessingTime(null); };
  // ← ADD THIS NEW FUNCTION HERE
  const handleDataChange = (newData) => {
    setResult(prev => ({ ...prev, data: newData }));
  };

  const handleHistoryReload = (entry) => {
    setResult({ filename: entry.filename, data: entry.data });
    showToast(`Loaded: ${entry.name}`, 'success');
  };

  const handleHistoryDelete = (id) => {
    const updated = history.filter(e => e.id !== id);
    setHistory(updated);
    localStorage.setItem(HISTORY_KEY, JSON.stringify(updated));
  };

  const handleHistoryClear = () => {
    localStorage.removeItem(HISTORY_KEY); setHistory([]);
  };

  return (
    <div className={`app ${theme}`}>
      {/* Toast */}
      {toast && <Toast message={toast.message} type={toast.type} onClose={() => setToast(null)} />}

      {/* ⬇️ NEW: SharePoint picker modal */}
      {spOpen && <SharePointPicker onPick={handleSharePointFormat} onClose={() => setSpOpen(false)} />}

      {/* Header */}
      <header className="header">
        <div className="logo-wrapper">
          <img src="/image.png" alt="Nsight" className="logo-img" />
        </div>
        <div className="header-center">
          <div className="header-badge">
            <span className="title-ai">
              TalentFlow AI
            </span>

            <span className="title-dot">
              ●
            </span>

            <span className="title-resume">
              Resume Formatter
            </span>
          </div>
        </div>
        <div className="header-right">
          <ThemeToggle theme={theme} onToggle={() => setTheme(t => t === 'dark' ? 'light' : 'dark')} />
        </div>
      </header>

      <main className="main">
        <ProgressSteps step={step} />

        <div className="dashboard-grid">
          {/* ── Left column: primary workspace ── */}
          <div className="dashboard-main"> 
            {!result && !loading && (
              <>
                <div className="hero">
                  <div className="hero-tag">Powered by Nsight</div>
                  <h1 className="hero-title"><span className="hero-accent">Transform Your Resume</span></h1>
                </div>

                <StatsCards count={stats.count} />

                <div className="upload-card">
                  <div className="card-header">
                    <div className="step-dot">01</div>
                    <span>Upload Candidate Resume</span>
                  </div>
                  <UploadZone onFileSelect={setFile} file={file} isDragging={isDragging} setIsDragging={setIsDragging} />
                  {/* ⬇️ NEW: SharePoint button */}
                  <button className="sp-btn" onClick={() => setSpOpen(true)}>
                    <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                      <path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/>
                    </svg>
                    Choose from SharePoint
                  </button>
                  {error && (
                    <div className="error-banner">
                      <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                        <circle cx="12" cy="12" r="10"/><line x1="15" y1="9" x2="9" y2="15"/><line x1="9" y1="9" x2="15" y2="15"/>
                      </svg>
                      {error}
                    </div>
                  )}
                  <button className={`format-btn ${!file ? 'disabled' : ''}`} onClick={handleFormat} disabled={!file}>
                    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                      <polygon points="13 2 3 14 12 14 11 22 21 10 12 10 13 2"/>
                    </svg>
                    Format with AI
                  </button>
                  <div className="features-row">
                    {[
                      { icon: '✏️', label: 'Grammar & Spelling Fix' },
                      { icon: '📄', label: 'Complete Content Preservation' },
                      { icon: '🏢', label: 'Standard Nsight Format' },
                    ].map((f, i) => (
                      <div key={i} className="feature-chip"><span>{f.icon}</span><span>{f.label}</span></div>
                    ))}
                  </div>
                </div>
              </>
            )}

            {loading && <LoadingSpinner elapsed={elapsed} />}

            {result && !loading && (
              <ResultPanel
                result={result}
                onReset={handleReset}
                onDownload={handleDownload}
                downloading={downloading}
                processingTime={processingTime}
                onToast={showToast}
                onDataChange={handleDataChange}
                onSaveToSharePoint={handleSaveToSharePoint} 
              />
            )}
          </div>

          {/* ── Right column: persistent sidebar ── */}
          <aside className="dashboard-sidebar">
            <ResumeHistory history={history} onReload={handleHistoryReload} onDelete={handleHistoryDelete} onClear={handleHistoryClear} />
          </aside>
        </div>
      </main>

      <footer className="footer">
        © 2026 Nsight Inc. · <a href="https://www.nsight-inc.com" target="_blank" rel="noreferrer">nsight-inc.com</a>
      </footer>

      <ScrollToTop />
    </div>
  );
}
