import { useState, useEffect, useMemo, useCallback, useRef, useDeferredValue } from "react";
import * as XLSX from "xlsx";
import { jsPDF } from "jspdf";
import autoTable from "jspdf-autotable";
import { BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer, PieChart, Pie, Cell, LineChart, Line, CartesianGrid, Legend, RadarChart, Radar, PolarGrid, PolarAngleAxis, PolarRadiusAxis } from "recharts";

const PROGRAMS = ["BCA", "BTECH", "BBA", "MBA"];
const BATCHES = ["2023", "2024", "2025"];
const TERMS = ["Semester 1", "Semester 2", "Semester 3", "Semester 4", "Semester 5", "Semester 6", "Semester 7", "Semester 8"];

const COLORS = {
  bg: "#0B0F1A",
  card: "#131828",
  cardAlt: "#1A2035",
  border: "#1E2A45",
  accent: "#6C63FF",
  accentLight: "#8B83FF",
  accentGlow: "rgba(108,99,255,0.15)",
  success: "#00D68F",
  warning: "#FFAA00",
  danger: "#FF3D71",
  dangerLight: "rgba(255,61,113,0.12)",
  text: "#E4E8F1",
  textMuted: "#7B8AB8",
  textDim: "#4A5578",
  white: "#FFFFFF",
  chartColors: ["#6C63FF", "#00D68F", "#FFAA00", "#FF3D71", "#00C9DB", "#FF6B9D", "#A78BFA", "#34D399"],
};

const sampleStudents = [
  { id: "STU001", name: "Aarav Sharma", program: "BTECH", batch: "2023", email: "aarav@mail.com", phone: "9876543210", fatherName: "", motherName: "", aadharId: "" },
  { id: "STU002", name: "Priya Patel", program: "BCA", batch: "2024", email: "priya@mail.com", phone: "9876543211", fatherName: "", motherName: "", aadharId: "" },
  { id: "STU003", name: "Rohan Gupta", program: "MBA", batch: "2023", email: "rohan@mail.com", phone: "9876543212", fatherName: "", motherName: "", aadharId: "" },
  { id: "STU004", name: "Neha Singh", program: "BBA", batch: "2025", email: "neha@mail.com", phone: "9876543213", fatherName: "", motherName: "", aadharId: "" },
  { id: "STU005", name: "Vikram Joshi", program: "BTECH", batch: "2024", email: "vikram@mail.com", phone: "9876543214", fatherName: "", motherName: "", aadharId: "" },
  { id: "STU006", name: "Ananya Reddy", program: "BCA", batch: "2023", email: "ananya@mail.com", phone: "9876543215", fatherName: "", motherName: "", aadharId: "" },
  { id: "STU007", name: "Karan Mehta", program: "BTECH", batch: "2025", email: "karan@mail.com", phone: "9876543216", fatherName: "", motherName: "", aadharId: "" },
  { id: "STU008", name: "Divya Nair", program: "MBA", batch: "2024", email: "divya@mail.com", phone: "9876543217", fatherName: "", motherName: "", aadharId: "" },
];

const sampleAttendance = [
  { studentName: "Aarav Sharma", program: "BTECH", batch: "2023", subject: "Data Structures", term: "Semester 1", attendance: 92 },
  { studentName: "Aarav Sharma", program: "BTECH", batch: "2023", subject: "Mathematics", term: "Semester 1", attendance: 78 },
  { studentName: "Aarav Sharma", program: "BTECH", batch: "2023", subject: "Physics", term: "Semester 1", attendance: 85 },
  { studentName: "Priya Patel", program: "BCA", batch: "2024", subject: "Programming", term: "Semester 1", attendance: 65 },
  { studentName: "Priya Patel", program: "BCA", batch: "2024", subject: "Database", term: "Semester 1", attendance: 88 },
  { studentName: "Rohan Gupta", program: "MBA", batch: "2023", subject: "Marketing", term: "Semester 1", attendance: 45 },
  { studentName: "Rohan Gupta", program: "MBA", batch: "2023", subject: "Finance", term: "Semester 1", attendance: 72 },
  { studentName: "Neha Singh", program: "BBA", batch: "2025", subject: "Accounting", term: "Semester 1", attendance: 91 },
  { studentName: "Neha Singh", program: "BBA", batch: "2025", subject: "Economics", term: "Semester 1", attendance: 58 },
  { studentName: "Vikram Joshi", program: "BTECH", batch: "2024", subject: "Data Structures", term: "Semester 1", attendance: 34 },
  { studentName: "Vikram Joshi", program: "BTECH", batch: "2024", subject: "Mathematics", term: "Semester 2", attendance: 71 },
  { studentName: "Ananya Reddy", program: "BCA", batch: "2023", subject: "Programming", term: "Semester 1", attendance: 95 },
  { studentName: "Ananya Reddy", program: "BCA", batch: "2023", subject: "Database", term: "Semester 2", attendance: 82 },
  { studentName: "Karan Mehta", program: "BTECH", batch: "2025", subject: "Physics", term: "Semester 1", attendance: 47 },
  { studentName: "Karan Mehta", program: "BTECH", batch: "2025", subject: "Data Structures", term: "Semester 1", attendance: 62 },
  { studentName: "Divya Nair", program: "MBA", batch: "2024", subject: "Marketing", term: "Semester 1", attendance: 88 },
  { studentName: "Divya Nair", program: "MBA", batch: "2024", subject: "Finance", term: "Semester 2", attendance: 76 },
];

// Icons as SVG components
const Icons = {
  Dashboard: () => <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><rect x="3" y="3" width="7" height="7" /><rect x="14" y="3" width="7" height="7" /><rect x="3" y="14" width="7" height="7" /><rect x="14" y="14" width="7" height="7" /></svg>,
  Students: () => <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2" /><circle cx="9" cy="7" r="4" /><path d="M23 21v-2a4 4 0 0 0-3-3.87" /><path d="M16 3.13a4 4 0 0 1 0 7.75" /></svg>,
  Upload: () => <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4" /><polyline points="17 8 12 3 7 8" /><line x1="12" y1="3" x2="12" y2="15" /></svg>,
  Analytics: () => <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><line x1="18" y1="20" x2="18" y2="10" /><line x1="12" y1="20" x2="12" y2="4" /><line x1="6" y1="20" x2="6" y2="14" /></svg>,
  Print: () => <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><polyline points="6 9 6 2 18 2 18 9" /><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2" /><rect x="6" y="14" width="12" height="8" /></svg>,
  Search: () => <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><circle cx="11" cy="11" r="8" /><line x1="21" y1="21" x2="16.65" y2="16.65" /></svg>,
  Plus: () => <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><line x1="12" y1="5" x2="12" y2="19" /><line x1="5" y1="12" x2="19" y2="12" /></svg>,
  Alert: () => <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z" /><line x1="12" y1="9" x2="12" y2="13" /><line x1="12" y1="17" x2="12.01" y2="17" /></svg>,
  Close: () => <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><line x1="18" y1="6" x2="6" y2="18" /><line x1="6" y1="6" x2="18" y2="18" /></svg>,
  Check: () => <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><polyline points="20 6 9 17 4 12" /></svg>,
  Trash: () => <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><polyline points="3 6 5 6 21 6" /><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2" /></svg>,
  Eye: () => <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z" /><circle cx="12" cy="12" r="3" /></svg>,
  Download: () => <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4" /><polyline points="7 10 12 15 17 10" /><line x1="12" y1="15" x2="12" y2="3" /></svg>,
  Filter: () => <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><polygon points="22 3 2 3 10 12.46 10 19 14 21 14 12.46 22 3" /></svg>,
  Edit: () => <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7" /><path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z" /></svg>,
};

// Print utility
function printContent(elementId, title) {
  const content = document.getElementById(elementId);
  if (!content) return;
  const win = window.open("", "_blank");
  win.document.write(`<!DOCTYPE html><html><head><title>${title}</title><style>
    body { font-family: 'Segoe UI', sans-serif; padding: 30px; color: #1a1a2e; }
    table { width: 100%; border-collapse: collapse; margin: 20px 0; }
    th, td { border: 1px solid #ddd; padding: 10px 14px; text-align: left; font-size: 13px; }
    th { background: #6C63FF; color: white; font-weight: 600; }
    tr:nth-child(even) { background: #f8f9ff; }
    h1 { color: #1a1a2e; font-size: 22px; margin-bottom: 4px; }
    h2 { color: #6C63FF; font-size: 16px; font-weight: 500; margin-top: 4px; }
    .low { color: #FF3D71; font-weight: bold; }
    .badge { display: inline-block; padding: 2px 10px; border-radius: 12px; font-size: 11px; font-weight: 600; }
    @media print { body { padding: 10px; } }
  </style></head><body>`);
  win.document.write(`<h1>${title}</h1><h2>Generated on ${new Date().toLocaleDateString()}</h2>`);
  win.document.write(content.innerHTML);
  win.document.write("</body></html>");
  win.document.close();
  setTimeout(() => { win.print(); }, 400);
}

// Badge component
function Badge({ text, color }) {
  return (
    <span style={{
      display: "inline-block", padding: "3px 12px", borderRadius: "20px", fontSize: "11px",
      fontWeight: 600, background: color + "22", color: color, letterSpacing: "0.5px",
    }}>{text}</span>
  );
}

// Stat Card
function StatCard({ label, value, icon, color, sub }) {
  return (
    <div style={{
      background: COLORS.card, borderRadius: 16, padding: "22px 24px", border: `1px solid ${COLORS.border}`,
      position: "relative", overflow: "hidden", flex: 1, minWidth: 200,
    }}>
      <div style={{ position: "absolute", top: 0, left: 0, right: 0, height: 3, background: `linear-gradient(90deg, ${color}, transparent)` }} />
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between" }}>
        <div>
          <div style={{ color: COLORS.textMuted, fontSize: 12, fontWeight: 500, textTransform: "uppercase", letterSpacing: 1.2, marginBottom: 8 }}>{label}</div>
          <div style={{ color: COLORS.white, fontSize: 32, fontWeight: 700, fontFamily: "'DM Sans', sans-serif" }}>{value}</div>
          {sub && <div style={{ color: COLORS.textMuted, fontSize: 12, marginTop: 4 }}>{sub}</div>}
        </div>
        <div style={{
          width: 48, height: 48, borderRadius: 14, background: color + "18", display: "flex",
          alignItems: "center", justifyContent: "center", color: color,
        }}>{icon}</div>
      </div>
    </div>
  );
}

// Custom Tooltip
function CustomTooltip({ active, payload, label }) {
  if (!active || !payload?.length) return null;
  return (
    <div style={{
      background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 10, padding: "10px 16px",
      boxShadow: "0 8px 32px rgba(0,0,0,0.4)",
    }}>
      <div style={{ color: COLORS.textMuted, fontSize: 11, marginBottom: 4 }}>{label}</div>
      {payload.map((p, i) => (
        <div key={i} style={{ color: p.color || COLORS.accent, fontSize: 14, fontWeight: 600 }}>
          {p.name}: {typeof p.value === "number" ? p.value.toFixed(1) : p.value}%
        </div>
      ))}
    </div>
  );
}

// Modal component
function Modal({ isOpen, onClose, title, children, width = 560 }) {
  if (!isOpen) return null;
  return (
    <div style={{
      position: "fixed", inset: 0, zIndex: 1000, display: "flex", alignItems: "center", justifyContent: "center",
      background: "rgba(0,0,0,0.6)", backdropFilter: "blur(4px)",
    }} onClick={onClose}>
      <div style={{
        background: COLORS.card, borderRadius: 20, padding: 0, width, maxWidth: "92vw", maxHeight: "85vh",
        overflowY: "auto", border: `1px solid ${COLORS.border}`, boxShadow: "0 24px 80px rgba(0,0,0,0.5)",
      }} onClick={e => e.stopPropagation()}>
        <div style={{
          display: "flex", alignItems: "center", justifyContent: "space-between", padding: "20px 28px",
          borderBottom: `1px solid ${COLORS.border}`,
        }}>
          <h3 style={{ color: COLORS.white, margin: 0, fontSize: 18, fontWeight: 600 }}>{title}</h3>
          <button onClick={onClose} style={{
            background: "none", border: "none", color: COLORS.textMuted, cursor: "pointer", padding: 4,
          }}><Icons.Close /></button>
        </div>
        <div style={{ padding: "24px 28px" }}>{children}</div>
      </div>
    </div>
  );
}

// Input component
function Input({ label, ...props }) {
  return (
    <div style={{ marginBottom: 16 }}>
      {label && <label style={{ color: COLORS.textMuted, fontSize: 12, fontWeight: 500, display: "block", marginBottom: 6, textTransform: "uppercase", letterSpacing: 0.8 }}>{label}</label>}
      <input {...props} style={{
        width: "100%", padding: "10px 14px", background: COLORS.bg, border: `1px solid ${COLORS.border}`,
        borderRadius: 10, color: COLORS.text, fontSize: 14, outline: "none", boxSizing: "border-box",
        transition: "border-color 0.2s", ...(props.style || {}),
      }} onFocus={e => e.target.style.borderColor = COLORS.accent}
        onBlur={e => e.target.style.borderColor = COLORS.border} />
    </div>
  );
}

function Select({ label, options, ...props }) {
  return (
    <div style={{ marginBottom: 16 }}>
      {label && <label style={{ color: COLORS.textMuted, fontSize: 12, fontWeight: 500, display: "block", marginBottom: 6, textTransform: "uppercase", letterSpacing: 0.8 }}>{label}</label>}
      <select {...props} style={{
        width: "100%", padding: "10px 14px", background: COLORS.bg, border: `1px solid ${COLORS.border}`,
        borderRadius: 10, color: COLORS.text, fontSize: 14, outline: "none", boxSizing: "border-box",
        cursor: "pointer", ...(props.style || {}),
      }}>
        {options.map(o => <option key={typeof o === "string" ? o : o.value} value={typeof o === "string" ? o : o.value}>
          {typeof o === "string" ? o : o.label}
        </option>)}
      </select>
    </div>
  );
}

function Button({ children, variant = "primary", size = "md", icon, ...props }) {
  const styles = {
    primary: { background: COLORS.accent, color: COLORS.white, border: "none" },
    secondary: { background: COLORS.cardAlt, color: COLORS.text, border: `1px solid ${COLORS.border}` },
    danger: { background: COLORS.danger + "22", color: COLORS.danger, border: `1px solid ${COLORS.danger}44` },
    ghost: { background: "transparent", color: COLORS.textMuted, border: "none" },
  };
  const sizes = {
    sm: { padding: "6px 14px", fontSize: 12 },
    md: { padding: "10px 20px", fontSize: 13 },
    lg: { padding: "12px 28px", fontSize: 14 },
  };
  return (
    <button {...props} style={{
      ...styles[variant], ...sizes[size], borderRadius: 10, fontWeight: 600, cursor: "pointer",
      display: "inline-flex", alignItems: "center", gap: 8, transition: "all 0.2s",
      opacity: props.disabled ? 0.5 : 1, letterSpacing: 0.3, ...(props.style || {}),
    }}>
      {icon}{children}
    </button>
  );
}

// ─── MAIN APP ───
export default function StudentDashboard() {
  const [activeTab, setActiveTab] = useState("dashboard");
  const [students, setStudents] = useState(() => {
    try { const saved = localStorage.getItem("sh_students"); return saved ? JSON.parse(saved) : sampleStudents; }
    catch { return sampleStudents; }
  });
  const [attendance, setAttendance] = useState(() => {
    try { const saved = localStorage.getItem("sh_attendance"); return saved ? JSON.parse(saved) : sampleAttendance; }
    catch { return sampleAttendance; }
  });
  const [thresholdPct, setThresholdPct] = useState(() => {
    try { const saved = localStorage.getItem("sh_threshold"); return saved ? Number(saved) : 75; }
    catch { return 75; }
  });
  const [showAddStudent, setShowAddStudent] = useState(false);
  const [showStudentDetail, setShowStudentDetail] = useState(null);
  const [studentDetailSem, setStudentDetailSem] = useState("All");
  const [searchQuery, setSearchQuery] = useState("");
  const [filterProgram, setFilterProgram] = useState("All");
  const [filterBatch, setFilterBatch] = useState("All");
  const [filterSubject, setFilterSubject] = useState("All");
  const [filterTerm, setFilterTerm] = useState("All");
  const [uploadStatus, setUploadStatus] = useState(null);
  const [analyticsView, setAnalyticsView] = useState("program");
  const [analyticsProgram, setAnalyticsProgram] = useState("All");
  const [newStudent, setNewStudent] = useState({ id: "", name: "", program: "BTECH", batch: "2024", email: "", phone: "", fatherName: "", motherName: "", aadharId: "" });
  const [showEditStudent, setShowEditStudent] = useState(null);
  const [editStudent, setEditStudent] = useState(null);
  const [showClearConfirm, setShowClearConfirm] = useState(null);
  const [showBulkEmail, setShowBulkEmail] = useState(false);
  const [bulkEmailProgram, setBulkEmailProgram] = useState("All");
  const [emailSending, setEmailSending] = useState(false);
  const [detainedSort, setDetainedSort] = useState("id");
  const [detainedCourse, setDetainedCourse] = useState("All");
  const [detainedBatch, setDetainedBatch] = useState("All");
  const [detainedSemester, setDetainedSemester] = useState("All");
  const [delCourse, setDelCourse] = useState("");
  const [delBatch, setDelBatch] = useState("");
  const [delSem, setDelSem] = useState("");
  const [delStudent, setDelStudent] = useState("");
  const [detainedSelSubjects, setDetainedSelSubjects] = useState(() => new Set());
  const [studentTabProgram, setStudentTabProgram] = useState("All");
  const [studentTabBatch, setStudentTabBatch] = useState("All");
  const [studentSearch, setStudentSearch] = useState("");
  const [studentTabSemester, setStudentTabSemester] = useState("All");
  const [editingAttIdx, setEditingAttIdx] = useState(null);
  const [editingAttName, setEditingAttName] = useState("");
  const [enlargedChart, setEnlargedChart] = useState(null);
  const [dashCourse, setDashCourse] = useState("All");
  const [dashBatch, setDashBatch] = useState("All");
  const [heatCourse, setHeatCourse] = useState("All");
  const [heatBatch, setHeatBatch] = useState("All");
  const [mstData, setMstData] = useState(() => {
    try { const saved = localStorage.getItem("sh_mst"); return saved ? JSON.parse(saved) : []; }
    catch { return []; }
  });
  const [mstCourse, setMstCourse] = useState("All");
  const [mstBatch, setMstBatch] = useState("All");
  const [editingMST, setEditingMST] = useState(null); // { idx, field }
  const [mstSubjectFilter, setMstSubjectFilter] = useState("All");
  const [tableCourse, setTableCourse] = useState("All");
  const [tableBatch, setTableBatch] = useState("All");
  const [mstSearch, setMstSearch] = useState("");
  const [mstSemester, setMstSemester] = useState("All");
  const allMstCols = ["ID", "Name", "Course", "Batch", "Sem", "Subject", "MST /30", "Assign", "Attend", "CA /20", "End Term /50", "Prac", "Theory", "Final"];
  const [mstVisibleCols, setMstVisibleCols] = useState(() => new Set(allMstCols));
  const fileRef = useRef();
  const studentImportRef = useRef();
  const mstFileRef = useRef();
  const subjectsFileRef = useRef();

  // ─── SUBJECTS DATA ───
  const [subjectsData, setSubjectsData] = useState(() => {
    try { const saved = localStorage.getItem("sh_subjects"); return saved ? JSON.parse(saved) : {}; }
    catch { return {}; }
  });
  const [subjCourse, setSubjCourse] = useState("");
  const [subjSemester, setSubjSemester] = useState("");
  const [editingSubjIdx, setEditingSubjIdx] = useState(null);
  const [editingSubjName, setEditingSubjName] = useState("");
  const [subjectMismatch, setSubjectMismatch] = useState(null); // { records, unmatched, mappings, pendingRecords }

  // Persist to localStorage
  useEffect(() => { localStorage.setItem("sh_students", JSON.stringify(students)); }, [students]);
  useEffect(() => { localStorage.setItem("sh_attendance", JSON.stringify(attendance)); }, [attendance]);
  useEffect(() => { localStorage.setItem("sh_threshold", String(thresholdPct)); }, [thresholdPct]);
  useEffect(() => { localStorage.setItem("sh_mst", JSON.stringify(mstData)); }, [mstData]);
  useEffect(() => { localStorage.setItem("sh_subjects", JSON.stringify(subjectsData)); }, [subjectsData]);

  const subjects = useMemo(() => [...new Set(attendance.map(a => a.subject))].sort(), [attendance]);
  const terms = useMemo(() => [...new Set(attendance.map(a => a.term))].sort(), [attendance]);
  const studentBatches = useMemo(() => [...new Set(students.map(s => s.batch))].sort(), [students]);

  // Normalize semester: "Semester 5" / "Sem 5" / "5" → "5"
  const normSem = useCallback((s) => String(s || "").replace(/semester\s*/i, "").replace(/sem\s*/i, "").trim(), []);

  // All unique normalized semesters from both attendance and MST data
  const allSemesters = useMemo(() => {
    const set = new Set();
    attendance.forEach(a => { const n = normSem(a.term); if (n) set.add(n); });
    mstData.forEach(m => { const n = normSem(m.semester); if (n) set.add(n); });
    return [...set].sort((a, b) => (parseInt(a) || 0) - (parseInt(b) || 0));
  }, [attendance, mstData, normSem]);

  // Deferred search values for lag-free typing
  const deferredSearchQuery = useDeferredValue(searchQuery);
  const deferredStudentSearch = useDeferredValue(studentSearch);

  // Filtered attendance
  const filteredAttendance = useMemo(() => {
    return attendance.filter(a => {
      if (filterProgram !== "All" && a.program !== filterProgram) return false;
      if (filterBatch !== "All" && a.batch !== filterBatch) return false;
      if (filterSubject !== "All" && a.subject !== filterSubject) return false;
      if (filterTerm !== "All" && a.term !== filterTerm) return false;
      if (deferredSearchQuery && !a.studentName.toLowerCase().includes(deferredSearchQuery.toLowerCase())) return false;
      return true;
    });
  }, [attendance, filterProgram, filterBatch, filterSubject, filterTerm, deferredSearchQuery]);

  const lowAttendance = useMemo(() => attendance.filter(a => a.attendance < thresholdPct), [attendance, thresholdPct]);

  // Detained by subject — groups detained student names per subject, with program and roll number
  const detainedBySubject = useMemo(() => {
    const map = {};
    attendance.filter(a => a.attendance < thresholdPct).forEach(a => {
      if (!map[a.subject]) map[a.subject] = { subject: a.subject, students: [] };
      if (!map[a.subject].students.find(s => s.name === a.studentName && s.program === a.program && s.batch === a.batch)) {
        const stu = students.find(s => s.name === a.studentName && s.program === a.program && String(s.batch) === String(a.batch));
        map[a.subject].students.push({
          name: a.studentName,
          rollNo: stu ? stu.id : "N/A",
          program: a.program,
          batch: a.batch,
          term: a.term || "",
          attendance: a.attendance,
        });
      }
    });
    return Object.values(map);
  }, [attendance, thresholdPct, students]);

  // Analytics data — filtered by analyticsProgram for subject/student/batch views
  const analyticsAttendance = useMemo(() => {
    if (analyticsProgram === "All") return attendance;
    return attendance.filter(a => a.program === analyticsProgram);
  }, [attendance, analyticsProgram]);

  const programStats = useMemo(() => {
    const map = {};
    attendance.forEach(a => {
      if (!map[a.program]) map[a.program] = { program: a.program, total: 0, count: 0, low: 0 };
      map[a.program].total += a.attendance;
      map[a.program].count++;
      if (a.attendance < thresholdPct) map[a.program].low++;
    });
    return Object.values(map).map(m => ({ ...m, avg: m.total / m.count }));
  }, [attendance, thresholdPct]);

  const subjectStats = useMemo(() => {
    const map = {};
    analyticsAttendance.forEach(a => {
      if (!map[a.subject]) map[a.subject] = { subject: a.subject, total: 0, count: 0, low: 0 };
      map[a.subject].total += a.attendance;
      map[a.subject].count++;
      if (a.attendance < thresholdPct) map[a.subject].low++;
    });
    return Object.values(map).map(m => ({ ...m, avg: m.total / m.count }));
  }, [analyticsAttendance, thresholdPct]);

  const batchStats = useMemo(() => {
    const map = {};
    analyticsAttendance.forEach(a => {
      if (!map[a.batch]) map[a.batch] = { batch: a.batch, total: 0, count: 0, low: 0 };
      map[a.batch].total += a.attendance;
      map[a.batch].count++;
      if (a.attendance < thresholdPct) map[a.batch].low++;
    });
    return Object.values(map).map(m => ({ ...m, avg: m.total / m.count }));
  }, [analyticsAttendance, thresholdPct]);

  const studentStats = useMemo(() => {
    const map = {};
    analyticsAttendance.forEach(a => {
      if (!map[a.studentName]) map[a.studentName] = { name: a.studentName, program: a.program, batch: a.batch, total: 0, count: 0, low: 0 };
      map[a.studentName].total += a.attendance;
      map[a.studentName].count++;
      if (a.attendance < thresholdPct) map[a.studentName].low++;
    });
    return Object.values(map).map(m => ({ ...m, avg: m.total / m.count }));
  }, [analyticsAttendance, thresholdPct]);

  const overallAvg = useMemo(() => {
    if (!attendance.length) return 0;
    return attendance.reduce((s, a) => s + a.attendance, 0) / attendance.length;
  }, [attendance]);

  // ── NEW DASHBOARD METRICS ──

  // 3. Subject Difficulty Heatmap — { subject, program, avg }
  const heatmapData = useMemo(() => {
    const map = {};
    attendance.forEach(a => {
      const key = `${a.program}_${a.subject}`;
      if (!map[key]) map[key] = { program: a.program, subject: a.subject, total: 0, count: 0 };
      map[key].total += a.attendance;
      map[key].count++;
    });
    return Object.values(map).map(m => ({ ...m, avg: +(m.total / m.count).toFixed(1) }));
  }, [attendance]);

  // 4. Pass/Fail Ratio per Course
  const passFailData = useMemo(() => {
    const map = {};
    studentStats.forEach(s => {
      if (!map[s.program]) map[s.program] = { program: s.program, pass: 0, fail: 0 };
      if (s.avg >= thresholdPct) map[s.program].pass++; else map[s.program].fail++;
    });
    return Object.values(map).map(m => ({ ...m, total: m.pass + m.fail, passRate: m.total > 0 ? +((m.pass / (m.pass + m.fail)) * 100).toFixed(1) : 0 }));
  }, [studentStats, thresholdPct]);

  // 5. Attendance Distribution — 10% buckets
  const distributionData = useMemo(() => {
    const buckets = Array.from({ length: 10 }, (_, i) => ({ range: `${i * 10}-${i * 10 + 10}%`, min: i * 10, max: i * 10 + 10, count: 0 }));
    attendance.forEach(a => {
      const idx = Math.min(Math.floor(a.attendance / 10), 9);
      buckets[idx].count++;
    });
    return buckets;
  }, [attendance]);

  // 6. Detained Count by Subject
  const detainedBySubjectChart = useMemo(() => {
    return detainedBySubject.map(d => ({ subject: d.subject, count: d.students.length }))
      .sort((a, b) => b.count - a.count);
  }, [detainedBySubject]);

  // 7. Normalized Attendance Score (Z-Score, Bayesian Shrinkage, Percentile Rank)
  const normalizedScores = useMemo(() => {
    if (!attendance.length) return [];
    const overallMean = attendance.reduce((s, a) => s + a.attendance, 0) / attendance.length;
    // Per-program stats
    const progMap = {};
    attendance.forEach(a => {
      if (!progMap[a.program]) progMap[a.program] = { program: a.program, total: 0, count: 0, values: [] };
      progMap[a.program].total += a.attendance;
      progMap[a.program].count++;
      progMap[a.program].values.push(a.attendance);
    });
    const programs = Object.values(progMap);
    const courseAvgs = programs.map(p => p.total / p.count);
    const courseMean = courseAvgs.reduce((s, v) => s + v, 0) / courseAvgs.length;
    const courseStd = Math.sqrt(courseAvgs.reduce((s, v) => s + Math.pow(v - courseMean, 2), 0) / courseAvgs.length) || 1;
    // Bayesian shrinkage factor
    const K = 30;
    // Sorted all attendance for percentile
    const sortedAll = [...attendance.map(a => a.attendance)].sort((a, b) => a - b);
    return programs.map(p => {
      const avg = p.total / p.count;
      const zScore = +((avg - courseMean) / courseStd).toFixed(2);
      const bayesian = +(overallMean + (p.count / (p.count + K)) * (avg - overallMean)).toFixed(1);
      // Percentile: median student's rank in overall distribution
      const median = p.values.sort((a, b) => a - b)[Math.floor(p.values.length / 2)];
      const rank = sortedAll.filter(v => v <= median).length;
      const percentile = +((rank / sortedAll.length) * 100).toFixed(0);
      return {
        program: p.program, n: p.count, rawAvg: +avg.toFixed(1),
        zScore, bayesian, percentile,
      };
    }).sort((a, b) => b.bayesian - a.bayesian);
  }, [attendance]);

  // Dashboard-filtered attendance
  const dashAttendance = useMemo(() => {
    return attendance.filter(a =>
      (dashCourse === "All" || a.program === dashCourse) &&
      (dashBatch === "All" || a.batch === dashBatch)
    );
  }, [attendance, dashCourse, dashBatch]);

  // ─── MST Computed Analytics ───
  const mstFiltered = useMemo(() => {
    return mstData.filter(m =>
      (mstCourse === "All" || m.course === mstCourse) &&
      (mstBatch === "All" || m.batch === mstBatch) &&
      (mstSemester === "All" || m.semester === mstSemester)
    );
  }, [mstData, mstCourse, mstBatch, mstSemester]);

  // Build set of lab subjects from attendance data
  const labSubjects = useMemo(() => {
    const labs = new Set();
    attendance.forEach(a => {
      if (a.subject && a.subject.toLowerCase().endsWith('lab')) labs.add(a.subject);
    });
    return labs;
  }, [attendance]);

  // Enhanced MST data: map practical marks to lab subject (display layer, not altering stored data)
  const mstEnhanced = useMemo(() => {
    return mstFiltered.map(m => {
      const hasPractical = m.practical > 0;
      // Find matching lab subject: "Subject Lab" or "Subject lab"
      let labSubject = null;
      if (hasPractical) {
        for (const lab of labSubjects) {
          // Check if the lab subject starts with the current subject name
          const base = lab.replace(/\s+lab$/i, '').trim().toLowerCase();
          if (m.subject.trim().toLowerCase() === base) {
            labSubject = lab;
            break;
          }
        }
        // Fallback: just append " Lab" if no exact match found
        if (!labSubject) labSubject = m.subject + " Lab";
      }
      // Compute overallTheory & finalMarks for legacy data that may not have them
      const endTerm = m.endTerm || 0;
      const overallTheory = m.overallTheory || +(m.mstMarks + m.caTotal + endTerm).toFixed(1);
      const finalMarks = m.finalMarks || (hasPractical ? +(0.7 * overallTheory + 0.3 * m.practical).toFixed(1) : overallTheory);
      return { ...m, labSubject, hasLab: hasPractical && labSubject !== null, endTerm, overallTheory, finalMarks };
    });
  }, [mstFiltered, labSubjects]);

  const mstOverallStats = useMemo(() => {
    if (!mstEnhanced.length) return { count: 0, avgMST: 0, avgCA: 0, avgPrac: 0, avgInternal: 0, avgEndTerm: 0, avgTheory: 0, avgFinal: 0, uniqueStudents: 0, labCount: 0 };
    const withLab = mstEnhanced.filter(m => m.hasLab);
    const sum = mstEnhanced.reduce((s, m) => ({
      mst: s.mst + m.mstMarks, ca: s.ca + m.caTotal, internal: s.internal + m.internalTotal,
      endTerm: s.endTerm + (m.endTerm || 0), theory: s.theory + (m.overallTheory || 0), final: s.final + (m.finalMarks || 0),
    }), { mst: 0, ca: 0, internal: 0, endTerm: 0, theory: 0, final: 0 });
    const pracSum = withLab.reduce((s, m) => s + m.practical, 0);
    const n = mstEnhanced.length;
    return {
      count: n,
      uniqueStudents: new Set(mstEnhanced.map(m => m.studentId)).size,
      avgMST: +(sum.mst / n).toFixed(1),
      avgCA: +(sum.ca / n).toFixed(1),
      avgPrac: withLab.length ? +(pracSum / withLab.length).toFixed(1) : 0,
      avgInternal: +(sum.internal / n).toFixed(1),
      avgEndTerm: +(sum.endTerm / n).toFixed(1),
      avgTheory: +(sum.theory / n).toFixed(1),
      avgFinal: +(sum.final / n).toFixed(1),
      labCount: withLab.length,
    };
  }, [mstEnhanced]);

  const mstCourseStats = useMemo(() => {
    const map = {};
    mstEnhanced.forEach(m => {
      if (!map[m.course]) map[m.course] = { course: m.course, mst: 0, ca: 0, prac: 0, internal: 0, n: 0 };
      map[m.course].mst += m.mstMarks; map[m.course].ca += m.caTotal;
      map[m.course].prac += m.practical; map[m.course].internal += m.internalTotal;
      map[m.course].n++;
    });
    return Object.values(map).map(c => ({
      course: c.course, avgMST: +(c.mst / c.n).toFixed(1), avgCA: +(c.ca / c.n).toFixed(1),
      avgPrac: +(c.prac / c.n).toFixed(1), avgInternal: +(c.internal / c.n).toFixed(1), n: c.n,
    })).sort((a, b) => b.avgInternal - a.avgInternal);
  }, [mstEnhanced]);

  const mstSubjectStats = useMemo(() => {
    const map = {};
    mstEnhanced.forEach(m => {
      if (!map[m.subject]) map[m.subject] = { subject: m.subject, mst: 0, ca: 0, prac: 0, internal: 0, n: 0 };
      map[m.subject].mst += m.mstMarks; map[m.subject].ca += m.caTotal;
      map[m.subject].prac += m.practical; map[m.subject].internal += m.internalTotal;
      map[m.subject].n++;
    });
    return Object.values(map).map(s => ({
      subject: s.subject, avgMST: +(s.mst / s.n).toFixed(1), avgCA: +(s.ca / s.n).toFixed(1),
      avgPrac: +(s.prac / s.n).toFixed(1), avgInternal: +(s.internal / s.n).toFixed(1), n: s.n,
    })).sort((a, b) => b.avgInternal - a.avgInternal);
  }, [mstEnhanced]);

  const mstBatchStats = useMemo(() => {
    const map = {};
    mstEnhanced.forEach(m => {
      if (!map[m.batch]) map[m.batch] = { batch: m.batch, mst: 0, ca: 0, prac: 0, internal: 0, n: 0 };
      map[m.batch].mst += m.mstMarks; map[m.batch].ca += m.caTotal;
      map[m.batch].prac += m.practical; map[m.batch].internal += m.internalTotal;
      map[m.batch].n++;
    });
    return Object.values(map).map(b => ({
      batch: b.batch, avgMST: +(b.mst / b.n).toFixed(1), avgCA: +(b.ca / b.n).toFixed(1),
      avgPrac: +(b.prac / b.n).toFixed(1), avgInternal: +(b.internal / b.n).toFixed(1), n: b.n,
    })).sort((a, b) => a.batch.localeCompare(b.batch));
  }, [mstEnhanced]);

  const mstDistribution = useMemo(() => {
    const ranges = [
      { label: "0-6", min: 0, max: 6 }, { label: "7-12", min: 7, max: 12 },
      { label: "13-18", min: 13, max: 18 }, { label: "19-24", min: 19, max: 24 },
      { label: "25-30", min: 25, max: 30 },
    ];
    return ranges.map(r => ({ range: r.label, count: mstEnhanced.filter(m => m.mstMarks >= r.min && m.mstMarks <= r.max).length, min: r.min }));
  }, [mstEnhanced]);

  const mstTopBottom = useMemo(() => {
    if (!mstEnhanced.length) return { top: [], bottom: [] };
    // Aggregate per student
    const map = {};
    mstEnhanced.forEach(m => {
      const key = m.studentId;
      if (!map[key]) map[key] = { id: m.studentId, name: m.studentName, course: m.course, batch: m.batch, totalInt: 0, subjects: 0 };
      map[key].totalInt += m.internalTotal; map[key].subjects++;
    });
    const arr = Object.values(map).map(s => ({ ...s, avgInternal: +(s.totalInt / s.subjects).toFixed(1) }));
    const sorted = arr.sort((a, b) => b.avgInternal - a.avgInternal);
    return { top: sorted.slice(0, 5), bottom: [...sorted].reverse().slice(0, 5) };
  }, [mstEnhanced]);

  const mstRiskStudents = useMemo(() => {
    if (!mstEnhanced.length) return [];
    const map = {};
    mstEnhanced.forEach(m => {
      const key = m.studentId;
      if (!map[key]) map[key] = { id: m.studentId, name: m.studentName, course: m.course, batch: m.batch, weakComponents: 0, details: [] };
      const mstPct = (m.mstMarks / 30) * 100;
      const caPct = (m.caTotal / 20) * 100;
      let weak = 0;
      if (mstPct < 40) weak++;
      if (caPct < 40) weak++;
      if (weak >= 1) {
        map[key].weakComponents += weak;
        map[key].details.push({ subject: m.subject, mst: m.mstMarks, ca: m.caTotal, mstPct: +mstPct.toFixed(0), caPct: +caPct.toFixed(0) });
      }
    });
    return Object.values(map).filter(s => s.weakComponents >= 2).sort((a, b) => b.weakComponents - a.weakComponents);
  }, [mstEnhanced]);

  // Excel upload handler — with subject matching
  const handleFileUpload = (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const wb = XLSX.read(evt.target.result, { type: "binary" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const data = XLSX.utils.sheet_to_json(ws);
        const newRecords = data.map(row => ({
          studentName: row["Student Name"] || row["student name"] || row["Name"] || row["name"] || "",
          program: (row["Program"] || row["program"] || "").toUpperCase(),
          batch: String(row["Batch"] || row["batch"] || ""),
          subject: row["Subject"] || row["subject"] || "",
          term: row["Term"] || row["term"] || row["Semester"] || row["semester"] || row["Sem"] || row["sem"] || "",
          attendance: parseFloat(row["Attendance %age"] || row["Attendance"] || row["attendance"] || row["Attendance %"] || 0),
        })).filter(r => r.studentName && r.program);

        // Check if subjects registry exists for any of the uploaded course/batch/semester combos
        const hasRegistry = Object.keys(subjectsData).length > 0;
        if (!hasRegistry) {
          // No subjects imported yet — import all records directly
          setAttendance(prev => [...prev, ...newRecords]);
          setUploadStatus({ type: "success", msg: `Uploaded ${newRecords.length} attendance records successfully!` });
          setTimeout(() => setUploadStatus(null), 5000);
          return;
        }

        // Match subjects against registry
        const matched = [];
        const unmatchedMap = {}; // subjectName -> { records, possibleMatches }
        newRecords.forEach(rec => {
          const registeredNames = getRegisteredSubjectNames(rec.program, rec.batch, rec.term);
          if (registeredNames.length === 0) {
            // No subjects registered for this combo — import as-is
            matched.push(rec);
            return;
          }
          const uploadedSubj = rec.subject.trim().toLowerCase();
          const match = registeredNames.find(r => r.original.trim().toLowerCase() === uploadedSubj);
          if (match) {
            matched.push(rec);
          } else {
            const key = `${rec.subject}|||${rec.program}|||${rec.batch}|||${rec.term}`;
            if (!unmatchedMap[key]) {
              unmatchedMap[key] = {
                subject: rec.subject,
                program: rec.program,
                batch: rec.batch,
                term: rec.term,
                records: [],
                possibleMatches: registeredNames.map(r => r.original),
                mapping: "", // user will choose
              };
            }
            unmatchedMap[key].records.push(rec);
          }
        });

        const unmatchedList = Object.values(unmatchedMap);
        if (unmatchedList.length === 0) {
          // All matched
          setAttendance(prev => [...prev, ...matched]);
          setUploadStatus({ type: "success", msg: `Uploaded ${matched.length} attendance records — all subjects matched!` });
          setTimeout(() => setUploadStatus(null), 5000);
        } else {
          // Show mismatch resolution modal
          setSubjectMismatch({
            matched,
            unmatched: unmatchedList,
          });
        }
      } catch (err) {
        setUploadStatus({ type: "error", msg: "Error parsing file. Please check the format." });
        setTimeout(() => setUploadStatus(null), 5000);
      }
    };
    reader.readAsBinaryString(file);
    e.target.value = "";
  };

  // MST Excel upload handler
  const handleMSTUpload = (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const wb = XLSX.read(evt.target.result, { type: "binary" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const data = XLSX.utils.sheet_to_json(ws);
        // Build attendance lookup: studentName_course_batch -> avg %
        const attLookup = {};
        attendance.forEach(a => {
          const key = `${a.studentName.toLowerCase().trim()}_${a.program}_${a.batch}`;
          if (!attLookup[key]) attLookup[key] = { total: 0, count: 0 };
          attLookup[key].total += a.attendance;
          attLookup[key].count++;
        });
        const newRecords = data.map(row => {
          const studentId = String(row["Student ID"] || row["student id"] || row["StudentID"] || "").trim();
          const studentName = String(row["Student Name"] || row["student name"] || row["Name"] || "").trim();
          const course = (row["Course"] || row["course"] || row["Program"] || row["program"] || "").toString().toUpperCase().trim();
          const batch = String(row["Batch"] || row["batch"] || "").trim();
          const subject = String(row["Subject Name"] || row["Subject"] || row["subject"] || row["subject name"] || "").trim();
          const mstMarks = Math.min(30, Math.max(0, parseFloat(row["MST Marks"] || row["MST marks"] || row["mst marks"] || row["MST"] || 0) || 0));
          const assignments = Math.min(10, Math.max(0, parseFloat(row["CA (Assignments)"] || row["CA"] || row["ca"] || row["Assignments"] || row["assignments"] || 0) || 0));
          const pracRaw = row["Practical Marks"] || row["Practical marks"] || row["practical marks"] || row["Practical"] || row["practical"] || "";
          const practical = (pracRaw === "" || String(pracRaw).trim().toUpperCase() === "NA") ? 0 : Math.max(0, parseFloat(pracRaw) || 0);
          const endTermRaw = row["End Term Marks"] || row["End Term"] || row["end term"] || row["End term marks"] || row["ETM"] || "";
          const endTerm = (endTermRaw === "" || String(endTermRaw).trim().toUpperCase() === "NA") ? 0 : Math.min(50, Math.max(0, parseFloat(endTermRaw) || 0));
          const semester = String(row["Semester"] || row["semester"] || row["Sem"] || row["sem"] || "").trim();
          // Auto-generate attendance score
          const attKey = `${studentName.toLowerCase()}_${course}_${batch}`;
          const attData = attLookup[attKey];
          const attendanceScore = attData ? Math.min(10, Math.round((attData.total / attData.count / 100) * 10)) : 5;
          const caTotal = +(assignments + attendanceScore).toFixed(1);
          const internalTotal = +(mstMarks + caTotal).toFixed(1);
          // Overall Theory = MST + CA(assign+attend) + End Term (out of 100)
          const overallTheory = +(mstMarks + caTotal + endTerm).toFixed(1);
          // Final Marks = 0.7 * Overall Theory + 0.3 * Practical
          const finalMarks = practical > 0 ? +(0.7 * overallTheory + 0.3 * practical).toFixed(1) : overallTheory;
          return {
            studentId, studentName, course, batch, subject, semester,
            mstMarks, assignments, attendanceScore, caTotal,
            practical, internalTotal, endTerm, overallTheory, finalMarks,
          };
        }).filter(r => r.studentName && r.course);
        setMstData(prev => [...prev, ...newRecords]);
        setUploadStatus({ type: "success", msg: `Uploaded ${newRecords.length} MST records (attendance scores auto-generated)` });
        setTimeout(() => setUploadStatus(null), 5000);
      } catch (err) {
        setUploadStatus({ type: "error", msg: "Error parsing MST file. Please check the format." });
        setTimeout(() => setUploadStatus(null), 5000);
      }
    };
    reader.readAsBinaryString(file);
    e.target.value = "";
  };

  // MST template download
  const downloadMSTTemplate = () => {
    const template = [{ "Student ID": "STU001", "Student Name": "John Doe", "Course": "BTECH", "Batch": "2024", "Semester": "1", "Subject Name": "Data Structures", "MST Marks": 25, "CA (Assignments)": 8, "End Term Marks": 35, "Practical Marks": 40 }];
    const ws = XLSX.utils.json_to_sheet(template);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Result Template");
    XLSX.writeFile(wb, "result_marks_template.xlsx");
  };

  // MST JSON template download
  const downloadMSTTemplateJSON = () => {
    const template = [
      {
        "Student ID": "STU001",
        "Student Name": "John Doe",
        "Course": "BTECH",
        "Batch": "2024",
        "Semester": "1",
        "Subject Name": "Data Structures",
        "MST Marks": 25,
        "CA (Assignments)": 8,
        "End Term Marks": 35,
        "Practical Marks": 40
      },
      {
        "Student ID": "STU002",
        "Student Name": "Jane Smith",
        "Course": "BTECH",
        "Batch": "2024",
        "Semester": "1",
        "Subject Name": "Mathematics",
        "MST Marks": 22,
        "CA (Assignments)": 7,
        "End Term Marks": 40,
        "Practical Marks": "NA"
      }
    ];
    const blob = new Blob([JSON.stringify(template, null, 2)], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "result_marks_template.json";
    a.click();
    URL.revokeObjectURL(url);
  };

  const addStudent = () => {
    if (!newStudent.name) return;
    const id = newStudent.id?.trim() || ("STU" + String(students.length + 1).padStart(3, "0"));
    setStudents(prev => [...prev, { ...newStudent, id }]);
    setNewStudent({ id: "", name: "", program: "BTECH", batch: "2024", email: "", phone: "", fatherName: "", motherName: "", aadharId: "" });
    setShowAddStudent(false);
  };

  const deleteStudent = (id) => {
    const stu = students.find(s => s.id === id);
    if (stu) {
      setStudents(prev => prev.filter(s => s.id !== id));
      setAttendance(prev => prev.filter(a => a.studentName !== stu.name));
    }
  };

  const getStudentAttendance = (name, program, batch) => attendance.filter(a => a.studentName === name && (!program || a.program === program) && (!batch || String(a.batch) === String(batch)));

  const exportData = () => {
    const ws = XLSX.utils.json_to_sheet(filteredAttendance.map(a => ({
      "Student Name": a.studentName, "Program": a.program, "Batch": a.batch,
      "Subject": a.subject, "Term": a.term, "Attendance %": a.attendance,
      "Status": a.attendance < thresholdPct ? "LOW" : "OK",
    })));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Attendance");
    XLSX.writeFile(wb, "attendance_report.xlsx");
  };

  const downloadTemplate = () => {
    const ws = XLSX.utils.json_to_sheet([{
      "Student Name": "John Doe", "Program": "BTECH", "Batch": "2024",
      "Subject": "Data Structures", "Term": "Semester 1", "Attendance %age": 85,
    }]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Template");
    XLSX.writeFile(wb, "attendance_template.xlsx");
  };

  // ─── CLEAR DATA ───
  const clearData = (type) => {
    if (type === "students") { setStudents([]); setAttendance([]); }
    else if (type === "attendance") { setAttendance([]); }
    else if (type === "mst") { setMstData([]); }
    else if (type === "all") { setStudents([]); setAttendance([]); setMstData([]); }
    setShowClearConfirm(null);
    setUploadStatus({ type: "success", msg: `Cleared ${type === "all" ? "all data" : type + " data"} successfully.` });
    setTimeout(() => setUploadStatus(null), 4000);
  };

  // ─── EXPORT ALL (EXCEL) ───
  const exportAllExcel = () => {
    const wb = XLSX.utils.book_new();
    // Students sheet
    const studentsData = students.map(s => ({ "Student ID": s.id, "Name": s.name, "Program": s.program, "Batch": s.batch, "Email": s.email, "Phone": s.phone, "Father's Name": s.fatherName || "", "Mother's Name": s.motherName || "", "Aadhar ID": s.aadharId || "" }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(studentsData.length ? studentsData : [{}]), "Students");
    // Attendance sheet
    const attData = attendance.map(a => ({ "Student Name": a.studentName, "Program": a.program, "Batch": a.batch, "Subject": a.subject, "Term": a.term, "Attendance %": a.attendance, "Status": a.attendance < thresholdPct ? "LOW" : "OK" }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(attData.length ? attData : [{}]), "Attendance");
    // Program Analytics
    const progData = programStats.map(p => ({ "Program": p.program, "Total Records": p.count, "Avg Attendance": Number(p.avg.toFixed(1)), "Below Threshold": p.low, "Status": p.avg >= thresholdPct ? "PASS" : "FAIL" }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(progData.length ? progData : [{}]), "Program Analytics");
    // Subject Analytics
    const subjData = subjectStats.map(s => ({ "Subject": s.subject, "Records": s.count, "Avg Attendance": Number(s.avg.toFixed(1)), "Below Threshold": s.low }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(subjData.length ? subjData : [{}]), "Subject Analytics");
    // Student Analytics
    const stuData = [...studentStats].sort((a, b) => b.avg - a.avg).map((s, i) => ({ "Rank": i + 1, "Student": s.name, "Program": s.program, "Batch": s.batch, "Subjects": s.count, "Avg Attendance": Number(s.avg.toFixed(1)), "Low Subjects": s.low }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(stuData.length ? stuData : [{}]), "Student Analytics");
    XLSX.writeFile(wb, "student_hub_full_report.xlsx");
  };

  // ─── EXPORT ALL (JSON) ───
  const exportAllJSON = () => {
    const data = {
      exportDate: new Date().toISOString(),
      threshold: thresholdPct,
      students: students.map(s => {
        const att = attendance.filter(a => a.studentName === s.name && a.program === s.program && String(a.batch) === String(s.batch));
        const avg = att.length ? att.reduce((sum, a) => sum + a.attendance, 0) / att.length : null;
        return {
          ...s,
          attendanceRecords: att,
          avgAttendance: avg !== null ? Number(avg.toFixed(1)) : null,
          status: avg !== null ? (avg >= thresholdPct ? "PASS" : "FAIL") : "NO DATA",
          totalSubjects: att.length,
          lowSubjects: att.filter(a => a.attendance < thresholdPct).length,
        };
      }),
      summary: {
        totalStudents: students.length,
        totalRecords: attendance.length,
        overallAvg: Number(overallAvg.toFixed(1)),
        programAnalytics: programStats.map(p => ({ ...p, avg: Number(p.avg.toFixed(1)) })),
        subjectAnalytics: subjectStats.map(s => ({ ...s, avg: Number(s.avg.toFixed(1)) })),
      },
    };
    const blob = new Blob([JSON.stringify(data, null, 2)], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url; a.download = "student_hub_data.json"; a.click();
    URL.revokeObjectURL(url);
  };

  // ─── IMPORT STUDENTS FROM EXCEL ───
  const handleStudentImport = (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const wb = XLSX.read(evt.target.result, { type: "binary" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const data = XLSX.utils.sheet_to_json(ws);
        const existingIds = new Set(students.map(s => s.id));
        const existingNames = new Set(students.map(s => s.name.toLowerCase()));
        const imported = [];
        data.forEach(row => {
          const name = row["Student Name"] || row["Name"] || row["name"] || "";
          const id = row["Student ID"] || row["student id"] || row["ID"] || "";
          if (!name) return;
          if (id && existingIds.has(id)) return;
          if (existingNames.has(name.toLowerCase())) return;
          imported.push({
            id: id || "STU" + String(students.length + imported.length + 1).padStart(3, "0"),
            name,
            program: (row["Program"] || row["program"] || "BTECH").toUpperCase(),
            batch: String(row["Batch"] || row["batch"] || "2024"),
            email: row["Email"] || row["email"] || "",
            phone: String(row["Phone"] || row["Phone No."] || row["phone"] || ""),
            fatherName: row["Father's Name"] || row["Father Name"] || row["fatherName"] || "",
            motherName: row["Mother's Name"] || row["Mother Name"] || row["motherName"] || "",
            aadharId: String(row["Aadhar ID"] || row["Aadhaar ID"] || row["aadharId"] || ""),
          });
          existingIds.add(imported[imported.length - 1].id);
          existingNames.add(name.toLowerCase());
        });
        if (imported.length) setStudents(prev => [...prev, ...imported]);
        setUploadStatus({ type: "success", msg: `Imported ${imported.length} student(s) successfully!${data.length - imported.length > 0 ? ` ${data.length - imported.length} duplicates skipped.` : ""}` });
        setTimeout(() => setUploadStatus(null), 5000);
      } catch (err) {
        setUploadStatus({ type: "error", msg: "Error parsing student file. Please check the format." });
        setTimeout(() => setUploadStatus(null), 5000);
      }
    };
    reader.readAsBinaryString(file);
    e.target.value = "";
  };

  // ─── EDIT STUDENT ───
  const startEditStudent = (s) => {
    setEditStudent({ ...s });
    setShowEditStudent(s);
  };

  const saveEditStudent = () => {
    if (!editStudent || !editStudent.name) return;
    const originalId = showEditStudent.id;
    const oldName = showEditStudent.name;
    const newName = editStudent.name;
    setStudents(prev => prev.map(s => s.id === originalId ? { ...editStudent } : s));
    if (oldName !== newName) {
      setAttendance(prev => prev.map(a => a.studentName === oldName ? { ...a, studentName: newName } : a));
    }
    setShowEditStudent(null);
    setEditStudent(null);
  };

  // ─── DOWNLOAD STUDENT TEMPLATE ───
  const downloadStudentTemplate = () => {
    const ws = XLSX.utils.json_to_sheet([{
      "Student ID": "STU001", "Student Name": "John Doe", "Program": "BTECH", "Batch": "2024",
      "Email": "john@mail.com", "Phone No.": "9876543210", "Father's Name": "Mr. Doe", "Mother's Name": "Mrs. Doe", "Aadhar ID": "1234-5678-9012",
    }]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Student Template");
    XLSX.writeFile(wb, "student_import_template.xlsx");
  };

  // ─── EXPORT DETAINED STUDENTS (EXCEL) ───
  const exportDetainedExcel = () => {
    const wb = XLSX.utils.book_new();

    // Use current filter selection
    const filteredData = detainedBySubject.filter(d => detainedSelSubjects.size === 0 || detainedSelSubjects.has(d.subject)).map(d => ({
      subject: d.subject,
      students: d.students.filter(s =>
        (detainedCourse === "All" || s.program === detainedCourse) &&
        (detainedBatch === "All" || s.batch === detainedBatch) &&
        (detainedSemester === "All" || s.term === detainedSemester)
      ),
    })).filter(d => d.students.length > 0);

    // Collect unique course+batch combos from filtered data
    const combos = {};
    filteredData.forEach(d => {
      d.students.forEach(s => {
        const key = `${s.program}_${s.batch}`;
        if (!combos[key]) combos[key] = { program: s.program, batch: s.batch };
      });
    });

    Object.values(combos).forEach(({ program, batch }) => {
      const subjectsForSheet = [];
      filteredData.forEach(d => {
        const studs = d.students.filter(s => s.program === program && s.batch === batch);
        if (studs.length > 0) {
          const sorted = [...studs].sort((a, b) => detainedSort === "id" ? a.rollNo.localeCompare(b.rollNo) : a.name.localeCompare(b.name));
          subjectsForSheet.push({ subject: d.subject, students: sorted });
        }
      });
      if (subjectsForSheet.length === 0) return;

      const maxRows = Math.max(...subjectsForSheet.map(s => s.students.length));
      const wsData = [];
      const headerRow = [];
      subjectsForSheet.forEach(s => { headerRow.push(s.subject, "", ""); });
      wsData.push(headerRow);
      const subHeaderRow = [];
      subjectsForSheet.forEach(() => { subHeaderRow.push("Student ID", "Name", "Attendance %"); });
      wsData.push(subHeaderRow);
      for (let r = 0; r < maxRows; r++) {
        const row = [];
        subjectsForSheet.forEach(s => {
          if (r < s.students.length) {
            row.push(s.students[r].rollNo, s.students[r].name, s.students[r].attendance);
          } else {
            row.push("", "", "");
          }
        });
        wsData.push(row);
      }

      const ws = XLSX.utils.aoa_to_sheet(wsData);
      ws["!merges"] = subjectsForSheet.map((_, i) => ({
        s: { r: 0, c: i * 3 }, e: { r: 0, c: i * 3 + 2 },
      }));
      ws["!cols"] = subjectsForSheet.flatMap(() => [{ wch: 14 }, { wch: 22 }, { wch: 14 }]);

      const sheetName = `${program}_${batch}`;
      XLSX.utils.book_append_sheet(wb, ws, sheetName.substring(0, 31));
    });

    if (wb.SheetNames.length === 0) {
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet([{ "Info": "No detained students found" }]), "Summary");
    }
    XLSX.writeFile(wb, "detained_students_report.xlsx");
  };

  // ─── EXPORT DETAINED STUDENTS (PDF) ───
  const exportDetainedPDF = () => {
    const doc = new jsPDF();
    doc.setFontSize(18);
    doc.setFont("helvetica", "bold");
    doc.text("Detained Students Report", 14, 20);
    doc.setFontSize(10);
    doc.setFont("helvetica", "normal");
    const filterLabel = `${detainedCourse === "All" ? "All Courses" : detainedCourse} | ${detainedBatch === "All" ? "All Batches" : "Batch " + detainedBatch}${detainedSemester !== "All" ? " | Sem " + detainedSemester : ""}`;
    doc.text(`Below ${thresholdPct}% Threshold  |  ${filterLabel}  |  ${new Date().toLocaleDateString()}`, 14, 28);
    let yPos = 36;

    // Use current filter selection
    const filteredData = detainedBySubject.filter(d => detainedSelSubjects.size === 0 || detainedSelSubjects.has(d.subject)).map(d => ({
      subject: d.subject,
      students: d.students.filter(s =>
        (detainedCourse === "All" || s.program === detainedCourse) &&
        (detainedBatch === "All" || s.batch === detainedBatch) &&
        (detainedSemester === "All" || s.term === detainedSemester)
      ),
    })).filter(d => d.students.length > 0);

    const combos = {};
    filteredData.forEach(d => {
      d.students.forEach(s => {
        const key = `${s.program}_${s.batch}`;
        if (!combos[key]) combos[key] = { program: s.program, batch: s.batch };
      });
    });

    Object.values(combos).forEach(({ program, batch }) => {
      const rows = [];
      filteredData.forEach(d => {
        [...d.students.filter(s => s.program === program && s.batch === batch)]
          .sort((a, b) => detainedSort === "id" ? a.rollNo.localeCompare(b.rollNo) : a.name.localeCompare(b.name))
          .forEach(s => {
            rows.push([s.rollNo, s.name, d.subject, `${s.attendance}%`, "DETAINED"]);
          });
      });
      if (rows.length === 0) return;

      if (yPos > 240) { doc.addPage(); yPos = 20; }
      doc.setFontSize(14);
      doc.setFont("helvetica", "bold");
      doc.text(`${program} — Batch ${batch}`, 14, yPos);
      yPos += 4;

      autoTable(doc, {
        startY: yPos,
        head: [["Roll No", "Student Name", "Subject", "Attendance", "Status"]],
        body: rows,
        theme: "grid",
        headStyles: { fillColor: [59, 130, 246], fontSize: 9, fontStyle: "bold" },
        bodyStyles: { fontSize: 8 },
        columnStyles: { 4: { textColor: [220, 38, 38], fontStyle: "bold" } },
        margin: { left: 14 },
      });
      yPos = doc.lastAutoTable.finalY + 14;
    });

    doc.save("detained_students_report.pdf");
  };

  // ─── GENERATE INDIVIDUAL STUDENT PDF ───
  const generateStudentPDF = (studentName) => {
    const s = students.find(st => st.name === studentName);
    const att = attendance.filter(a => a.studentName === studentName && (!s || (a.program === s.program && String(a.batch) === String(s.batch))));
    const avg = att.length ? att.reduce((sum, a) => sum + a.attendance, 0) / att.length : 0;

    const doc = new jsPDF();
    // Header
    doc.setFontSize(18);
    doc.setFont("helvetica", "bold");
    doc.text("Student Attendance Report", 14, 20);
    doc.setDrawColor(59, 130, 246);
    doc.setLineWidth(0.5);
    doc.line(14, 24, 196, 24);

    // Student Info
    doc.setFontSize(12);
    doc.setFont("helvetica", "bold");
    doc.text(studentName, 14, 34);
    doc.setFontSize(9);
    doc.setFont("helvetica", "normal");
    const info = [];
    if (s) {
      info.push(`Roll No: ${s.id}`);
      info.push(`Program: ${s.program}  |  Batch: ${s.batch}`);
      if (s.email) info.push(`Email: ${s.email}`);
      if (s.phone) info.push(`Phone: ${s.phone}`);
      if (s.fatherName) info.push(`Father: ${s.fatherName}`);
      if (s.motherName) info.push(`Mother: ${s.motherName}`);
    }
    info.forEach((line, i) => doc.text(line, 14, 42 + i * 5));

    // Overall Average
    const infoEndY = 42 + info.length * 5 + 4;
    doc.setFontSize(11);
    doc.setFont("helvetica", "bold");
    doc.text(`Overall Attendance: ${avg.toFixed(1)}%`, 14, infoEndY);
    doc.setFontSize(9);
    doc.setFont("helvetica", "normal");
    doc.text(`Status: ${avg >= thresholdPct ? "PASS" : "FAIL"}  |  Threshold: ${thresholdPct}%`, 14, infoEndY + 6);

    // Attendance Table
    if (att.length > 0) {
      autoTable(doc, {
        startY: infoEndY + 12,
        head: [["Subject", "Term", "Attendance %", "Status"]],
        body: att.map(a => [a.subject, a.term, `${a.attendance}%`, a.attendance >= thresholdPct ? "PASS" : "FAIL"]),
        theme: "grid",
        headStyles: { fillColor: [59, 130, 246], fontSize: 9, fontStyle: "bold" },
        bodyStyles: { fontSize: 8 },
        columnStyles: {
          3: { fontStyle: "bold" },
        },
        didParseCell: (data) => {
          if (data.column.index === 3 && data.section === "body") {
            data.cell.styles.textColor = data.cell.raw === "FAIL" ? [220, 38, 38] : [22, 163, 74];
          }
        },
        margin: { left: 14 },
      });
    }

    // MST Marks Table
    const studentMST = mstEnhanced.filter(m =>
      m.studentName.toLowerCase().trim() === studentName.toLowerCase().trim() &&
      s && m.course === s.program && m.batch === s.batch
    );
    if (studentMST.length > 0) {
      let mstStartY = doc.lastAutoTable ? doc.lastAutoTable.finalY + 10 : infoEndY + 12;
      doc.setFontSize(11);
      doc.setFont("helvetica", "bold");
      doc.text("Result Detail", 14, mstStartY);
      const avgTheory = +(studentMST.reduce((sum, m) => sum + (m.overallTheory || 0), 0) / studentMST.length).toFixed(1);
      const avgFinal = +(studentMST.reduce((sum, m) => sum + (m.finalMarks || 0), 0) / studentMST.length).toFixed(1);
      doc.setFontSize(9);
      doc.setFont("helvetica", "normal");
      doc.text(`Avg Theory: ${avgTheory}  |  Avg Final: ${avgFinal}  (0.7×Theory + 0.3×Prac)`, 14, mstStartY + 6);
      autoTable(doc, {
        startY: mstStartY + 10,
        head: [["Subject", "MST /30", "Assign", "Attend", "CA /20", "End Term /50", "Lab", "Theory", "Final"]],
        body: studentMST.map(m => [
          m.subject,
          String(m.mstMarks),
          String(m.assignments),
          String(m.attendanceScore),
          String(m.caTotal),
          String(m.endTerm || 0),
          m.hasLab ? `${m.labSubject}: ${m.practical}` : "—",
          String(m.overallTheory || 0),
          String(m.finalMarks || 0),
        ]),
        theme: "grid",
        headStyles: { fillColor: [108, 99, 255], fontSize: 7, fontStyle: "bold" },
        bodyStyles: { fontSize: 7 },
        columnStyles: { 7: { fontStyle: "bold" }, 8: { fontStyle: "bold" } },
        didParseCell: (data) => {
          if (data.column.index === 8 && data.section === "body") {
            const val = parseFloat(data.cell.raw);
            data.cell.styles.textColor = val < 40 ? [220, 38, 38] : val >= 60 ? [22, 163, 74] : [180, 130, 0];
          }
          if (data.column.index === 1 && data.section === "body") {
            const val = parseFloat(data.cell.raw);
            if (val < 12) data.cell.styles.textColor = [220, 38, 38];
          }
        },
        margin: { left: 14 },
      });
    }

    // Footer
    const pageHeight = doc.internal.pageSize.height;
    doc.setFontSize(7);
    doc.setTextColor(150);
    doc.text(`Generated on ${new Date().toLocaleString()}  |  Student Hub`, 14, pageHeight - 10);

    return doc;
  };

  // ─── BULK DOWNLOAD ALL STUDENT PDFS ───
  const bulkDownloadReports = (programFilter) => {
    const targetStudents = programFilter === "All" ? students : students.filter(s => s.program === programFilter);
    if (!targetStudents.length) return;

    targetStudents.forEach(s => {
      const att = attendance.filter(a => a.studentName === s.name && a.program === s.program && String(a.batch) === String(s.batch));
      if (att.length === 0) return;
      const doc = generateStudentPDF(s.name);
      doc.save(`${s.id}_${s.name.replace(/\s+/g, "_")}_attendance_report.pdf`);
    });

    setUploadStatus({ type: "success", msg: `Downloaded reports for ${targetStudents.filter(s => attendance.some(a => a.studentName === s.name && a.program === s.program && String(a.batch) === String(s.batch))).length} students.` });
    setTimeout(() => setUploadStatus(null), 5000);
  };

  // ─── BULK EMAIL REPORTS ───
  const bulkEmailReports = (programFilter) => {
    const targetStudents = programFilter === "All" ? students : students.filter(s => s.program === programFilter);
    const studentsWithEmail = targetStudents.filter(s => s.email && attendance.some(a => a.studentName === s.name && a.program === s.program && String(a.batch) === String(s.batch)));

    if (!studentsWithEmail.length) {
      setUploadStatus({ type: "error", msg: "No students with email addresses and attendance records found." });
      setTimeout(() => setUploadStatus(null), 4000);
      return;
    }

    setEmailSending(true);
    // Generate and download PDFs first
    studentsWithEmail.forEach(s => {
      const doc = generateStudentPDF(s.name);
      doc.save(`${s.id}_${s.name.replace(/\s+/g, "_")}_attendance_report.pdf`);
    });

    // Open mailto: for bulk email
    const emailList = studentsWithEmail.map(s => s.email).join(",");
    const subject = encodeURIComponent(`Attendance Report - ${new Date().toLocaleDateString()}`);
    const body = encodeURIComponent(`Dear Student,\n\nPlease find your attendance report attached.\n\nNote: Reports have been downloaded to your system. Please attach the corresponding PDF for each student.\n\nRegards,\nStudent Hub`);
    window.open(`mailto:${emailList}?subject=${subject}&body=${body}`, "_self");

    setEmailSending(false);
    setShowBulkEmail(false);
    setUploadStatus({ type: "success", msg: `Generated ${studentsWithEmail.length} PDF reports and opened email client. Attach the downloaded PDFs to the email.` });
    setTimeout(() => setUploadStatus(null), 8000);
  };

  // Program distribution for pie chart
  const programDistribution = useMemo(() => {
    const map = {};
    students.forEach(s => { map[s.program] = (map[s.program] || 0) + 1; });
    return Object.entries(map).map(([name, value]) => ({ name, value }));
  }, [students]);

  // ─── SUBJECTS IMPORT HANDLER ───
  const handleSubjectsImport = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const json = JSON.parse(evt.target.result);
        const subjectsMap = json.subjects || json;
        const merged = { ...subjectsData };
        let totalImported = 0;
        Object.entries(subjectsMap).forEach(([courseBatch, semesters]) => {
          if (!merged[courseBatch]) merged[courseBatch] = {};
          Object.entries(semesters).forEach(([sem, subjectsList]) => {
            if (!merged[courseBatch][sem]) merged[courseBatch][sem] = [];
            subjectsList.forEach(subj => {
              const exists = merged[courseBatch][sem].some(s => s.code === subj.code);
              if (!exists) {
                merged[courseBatch][sem].push({
                  code: subj.code || "",
                  name: subj.name || "",
                  lectureCredits: subj.lectureCredits || 0,
                  labCredits: subj.labCredits || 0,
                  hasPractical: subj.labCredits > 0,
                  totalWeeklyHours: subj.totalWeeklyHours || 0,
                });
                totalImported++;
              }
            });
          });
        });
        setSubjectsData(merged);
        if (!subjCourse && Object.keys(merged).length > 0) setSubjCourse(Object.keys(merged).sort()[0]);
        setUploadStatus({ type: "success", msg: `Imported ${totalImported} subjects successfully!` });
        setTimeout(() => setUploadStatus(null), 5000);
      } catch (err) {
        setUploadStatus({ type: "error", msg: "Error parsing subjects JSON. Please check the format." });
        setTimeout(() => setUploadStatus(null), 5000);
      }
    };
    reader.readAsText(file);
    e.target.value = "";
  };

  // ─── SUBJECT MATCHING UTILITIES ───
  const getRegisteredSubjectNames = useCallback((program, batch, semester) => {
    const key = `${program} ${batch}`;
    const semKey = semester.replace(/semester\s*/i, "Sem ").replace(/^sem\s*/i, "Sem ");
    const subjects = subjectsData[key]?.[semKey] || [];
    const names = [];
    subjects.forEach(s => {
      names.push({ original: s.name, type: "theory", code: s.code });
      if (s.labCredits > 0) {
        names.push({ original: s.name + " Lab", type: "lab", code: s.code, parentName: s.name });
      }
    });
    return names;
  }, [subjectsData]);

  const sidebarItems = [
    { id: "dashboard", label: "Dashboard", icon: <Icons.Dashboard /> },
    { id: "students", label: "Students", icon: <Icons.Students /> },
    { id: "subjects", label: "Subjects", icon: <Icons.Edit /> },
    { id: "attendance", label: "Attendance", icon: <Icons.Upload /> },
    { id: "mst", label: "Result Analysis", icon: <Icons.Analytics /> },
    { id: "analytics", label: "Analytics", icon: <Icons.Analytics /> },
  ];

  return (
    <div style={{
      display: "flex", minHeight: "100vh", background: COLORS.bg, fontFamily: "'DM Sans', 'Segoe UI', system-ui, sans-serif",
      color: COLORS.text,
    }}>
      <link href="https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700&family=JetBrains+Mono:wght@400;500&display=swap" rel="stylesheet" />
      <style>{`
        * { box-sizing: border-box; }
        .sh-grid-5 { display: grid; grid-template-columns: repeat(5, 1fr); gap: 14px; }
        .sh-grid-2 { display: grid; grid-template-columns: 1fr 1fr; gap: 16px; }
        .sh-grid-3 { display: grid; grid-template-columns: 1fr 1fr 1fr; gap: 16px; }
        .sh-filter-row { display: flex; gap: 8px; flex-wrap: wrap; align-items: center; }
        .sh-sidebar { width: 240px; min-width: 180px; }
        .sh-main { flex: 1; margin-left: 240px; padding: 28px 32px; max-width: calc(100vw - 240px); }
        @media (max-width: 1400px) {
          .sh-grid-5 { grid-template-columns: repeat(3, 1fr); }
        }
        @media (max-width: 1100px) {
          .sh-grid-5 { grid-template-columns: repeat(2, 1fr); }
          .sh-grid-3 { grid-template-columns: 1fr 1fr; }
          .sh-grid-2 { grid-template-columns: 1fr; }
          .sh-sidebar { width: 200px; min-width: 160px; }
          .sh-main { margin-left: 200px; max-width: calc(100vw - 200px); padding: 20px 20px; }
        }
        @media (max-width: 800px) {
          .sh-grid-5 { grid-template-columns: 1fr; }
          .sh-grid-3 { grid-template-columns: 1fr; }
          .sh-sidebar { width: 64px; min-width: 64px; }
          .sh-main { margin-left: 64px; max-width: calc(100vw - 64px); padding: 16px 12px; }
        }
      `}</style>

      {/* Sidebar */}
      <div style={{
        width: 240, background: COLORS.card, borderRight: `1px solid ${COLORS.border}`, padding: "24px 0",
        display: "flex", flexDirection: "column", position: "fixed", top: 0, left: 0, bottom: 0, zIndex: 100,
      }}>
        <div style={{ padding: "0 24px", marginBottom: 40 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
            <div style={{
              width: 38, height: 38, borderRadius: 12, background: `linear-gradient(135deg, ${COLORS.accent}, ${COLORS.accentLight})`,
              display: "flex", alignItems: "center", justifyContent: "center", fontWeight: 700, fontSize: 16, color: COLORS.white,
            }}>S</div>
            <div>
              <div style={{ color: COLORS.white, fontWeight: 700, fontSize: 16, letterSpacing: -0.3 }}>StudentHub</div>
              <div style={{ color: COLORS.textDim, fontSize: 11 }}>Management Suite</div>
            </div>
          </div>
        </div>

        <nav style={{ flex: 1, padding: "0 12px" }}>
          {sidebarItems.map(item => (
            <button key={item.id} onClick={() => setActiveTab(item.id)} style={{
              width: "100%", display: "flex", alignItems: "center", gap: 12, padding: "11px 16px",
              borderRadius: 10, border: "none", cursor: "pointer", marginBottom: 4, transition: "all 0.2s",
              background: activeTab === item.id ? COLORS.accentGlow : "transparent",
              color: activeTab === item.id ? COLORS.accent : COLORS.textMuted,
              fontWeight: activeTab === item.id ? 600 : 400, fontSize: 14,
            }}>
              {item.icon}<span>{item.label}</span>
              {activeTab === item.id && <div style={{
                width: 4, height: 4, borderRadius: 4, background: COLORS.accent, marginLeft: "auto",
              }} />}
            </button>
          ))}
        </nav>

        <div style={{ padding: "0 16px" }}>
          <div style={{
            background: COLORS.bg, borderRadius: 14, padding: 16, border: `1px solid ${COLORS.border}`, marginBottom: 12,
          }}>
            <div style={{ color: COLORS.textMuted, fontSize: 11, marginBottom: 6, textTransform: "uppercase", letterSpacing: 0.8 }}>Threshold</div>
            <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
              <input type="range" min="0" max="100" value={thresholdPct}
                onChange={e => setThresholdPct(Number(e.target.value))}
                style={{ flex: 1, accentColor: COLORS.accent }} />
              <span style={{ color: COLORS.accent, fontWeight: 700, fontSize: 16, fontFamily: "'JetBrains Mono', monospace", minWidth: 42, textAlign: "right" }}>{thresholdPct}%</span>
            </div>
          </div>
          <button onClick={() => setShowClearConfirm("all")} style={{
            width: "100%", padding: "10px 14px", borderRadius: 10, border: `1px solid ${COLORS.danger}44`,
            background: COLORS.dangerLight, color: COLORS.danger, fontSize: 12, fontWeight: 600,
            cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center", gap: 8,
          }}><Icons.Trash /> Clear Data</button>
        </div>
      </div>

      {/* Main Content */}
      <div className="sh-main">
        {/* ─── DASHBOARD ─── */}
        {activeTab === "dashboard" && (
          <div>
            <div style={{ marginBottom: 28 }}>
              <h1 style={{ color: COLORS.white, fontSize: 26, fontWeight: 700, margin: 0, letterSpacing: -0.5 }}>Dashboard</h1>
              <p style={{ color: COLORS.textMuted, fontSize: 14, margin: "4px 0 0" }}>Overview of student attendance and performance</p>
            </div>

            {/* Stat Cards */}
            <div style={{ display: "flex", gap: 16, marginBottom: 28, flexWrap: "wrap" }}>
              <StatCard label="Total Students" value={students.length} icon={<Icons.Students />} color={COLORS.accent} sub={`${PROGRAMS.length} programs`} />
              <StatCard label="Avg Attendance" value={overallAvg.toFixed(1) + "%"} icon={<Icons.Analytics />} color={COLORS.success} sub="Across all subjects" />
              <StatCard label="Below Threshold" value={lowAttendance.length} icon={<Icons.Alert />} color={COLORS.danger}
                sub={`Below ${thresholdPct}% attendance`} />
              <StatCard label="Total Records" value={attendance.length} icon={<Icons.Upload />} color={COLORS.warning} sub={`${subjects.length} subjects tracked`} />
            </div>

            {/* Top Performers & At-Risk */}
            {studentStats.length > 0 && (
              <div className="sh-grid-2" style={{ marginBottom: 16 }}>
                <div style={{ background: COLORS.card, borderRadius: 16, padding: 20, border: `1px solid ${COLORS.border}` }}>
                  <h3 style={{ color: COLORS.success, fontSize: 14, fontWeight: 600, margin: "0 0 12px", display: "flex", alignItems: "center", gap: 8 }}>
                    🏆 Top Performers
                  </h3>
                  <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
                    {[...studentStats].sort((a, b) => b.avg - a.avg).slice(0, 5).map((s, i) => {
                      const medal = i === 0 ? "🥇" : i === 1 ? "🥈" : i === 2 ? "🥉" : `#${i + 1}`;
                      return (
                        <div key={i} style={{
                          display: "flex", alignItems: "center", gap: 10, padding: "8px 12px",
                          background: COLORS.bg, borderRadius: 10, border: `1px solid ${COLORS.border}`,
                        }}>
                          <span style={{ fontSize: 14, minWidth: 24, textAlign: "center" }}>{medal}</span>
                          <span style={{ color: COLORS.white, fontSize: 13, fontWeight: 500, flex: 1 }}>{s.name}</span>
                          <Badge text={s.program} color={COLORS.chartColors[PROGRAMS.indexOf(s.program)] || COLORS.accent} />
                          <span style={{
                            fontWeight: 700, fontFamily: "'JetBrains Mono', monospace", fontSize: 12,
                            color: COLORS.success, background: COLORS.success + "18", padding: "2px 8px", borderRadius: 6,
                          }}>{s.avg.toFixed(1)}%</span>
                        </div>
                      );
                    })}
                  </div>
                </div>
                <div style={{ background: COLORS.card, borderRadius: 16, padding: 20, border: `1px solid ${COLORS.border}` }}>
                  <h3 style={{ color: COLORS.danger, fontSize: 14, fontWeight: 600, margin: "0 0 12px", display: "flex", alignItems: "center", gap: 8 }}>
                    ⚠️ At-Risk Students
                  </h3>
                  <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
                    {[...studentStats].sort((a, b) => a.avg - b.avg).slice(0, 5).map((s, i) => (
                      <div key={i} style={{
                        display: "flex", alignItems: "center", gap: 10, padding: "8px 12px",
                        background: COLORS.bg, borderRadius: 10, border: `1px solid ${COLORS.danger}22`,
                      }}>
                        <span style={{ color: COLORS.danger, fontWeight: 700, fontFamily: "'JetBrains Mono', monospace", fontSize: 12, minWidth: 24, textAlign: "center" }}>#{i + 1}</span>
                        <span style={{ color: COLORS.white, fontSize: 13, fontWeight: 500, flex: 1 }}>{s.name}</span>
                        <Badge text={s.program} color={COLORS.chartColors[PROGRAMS.indexOf(s.program)] || COLORS.accent} />
                        <span style={{
                          fontWeight: 700, fontFamily: "'JetBrains Mono', monospace", fontSize: 12,
                          color: COLORS.danger, background: COLORS.dangerLight, padding: "2px 8px", borderRadius: 6,
                        }}>{s.avg.toFixed(1)}%</span>
                        <span style={{ color: COLORS.danger, fontSize: 10, fontWeight: 600 }}>{s.low} low</span>
                      </div>
                    ))}
                  </div>
                </div>
              </div>
            )}

            {/* Dashboard Course + Batch Filter */}
            {attendance.length > 0 && (
              <div style={{ display: "flex", gap: 10, flexWrap: "wrap", marginBottom: 16, alignItems: "center" }}>
                <span style={{ color: COLORS.textMuted, fontSize: 12, fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.8 }}>Filter Charts:</span>
                <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
                  {["All", ...PROGRAMS].map(p => (
                    <button key={p} onClick={() => { setDashCourse(p); if (p !== dashCourse) setDashBatch("All"); }}
                      style={{
                        padding: "5px 14px", borderRadius: 8, border: "none", cursor: "pointer",
                        background: dashCourse === p ? COLORS.accent : COLORS.card,
                        color: dashCourse === p ? "#fff" : COLORS.textDim,
                        fontSize: 12, fontWeight: 600, transition: "all 0.2s",
                      }}>{p}</button>
                  ))}
                </div>
                <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
                  {["All", ...studentBatches].map(b => (
                    <button key={b} onClick={() => setDashBatch(b)}
                      style={{
                        padding: "5px 14px", borderRadius: 8, border: "none", cursor: "pointer",
                        background: dashBatch === b ? COLORS.accentLight : COLORS.card,
                        color: dashBatch === b ? "#fff" : COLORS.textDim,
                        fontSize: 12, fontWeight: 600, transition: "all 0.2s",
                      }}>{b}</button>
                  ))}
                </div>
              </div>
            )}

            {/* Charts Row 1 — Program Attendance & Student Distribution */}
            <div className="sh-grid-2" style={{ marginBottom: 16 }}>
              <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}`, cursor: "pointer" }}
                onClick={() => setEnlargedChart({
                  title: "Attendance by Program", render: (h) => (
                    <ResponsiveContainer width="100%" height={h}>
                      <BarChart data={programStats}>
                        <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                        <XAxis dataKey="program" stroke={COLORS.textDim} fontSize={12} interval={0} label={{ value: 'Program', position: 'insideBottom', offset: -4, style: { fill: COLORS.textDim, fontSize: 11 } }} />
                        <YAxis stroke={COLORS.textDim} fontSize={12} domain={[0, 100]} label={{ value: 'Attendance %', angle: -90, position: 'insideLeft', style: { fill: COLORS.textDim, fontSize: 11 } }} />
                        <Tooltip content={<CustomTooltip />} />
                        <Bar dataKey="avg" name="Avg Attendance" radius={[6, 6, 0, 0]}>
                          {programStats.map((_, i) => (
                            <Cell key={i} fill={COLORS.chartColors[i % COLORS.chartColors.length]} />
                          ))}
                        </Bar>
                      </BarChart>
                    </ResponsiveContainer>
                  )
                })}>
                <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: "0 0 4px", display: "flex", alignItems: "center", gap: 8 }}>
                  Attendance by Program
                  <span style={{ fontSize: 10, color: COLORS.textDim, fontWeight: 400 }}>click to enlarge</span>
                </h3>
                <ResponsiveContainer width="100%" height={240}>
                  <BarChart data={programStats}>
                    <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                    <XAxis dataKey="program" stroke={COLORS.textDim} fontSize={12} interval={0} />
                    <YAxis stroke={COLORS.textDim} fontSize={12} domain={[0, 100]} label={{ value: 'Attendance %', angle: -90, position: 'insideLeft', style: { fill: COLORS.textDim, fontSize: 11 } }} />
                    <Tooltip content={<CustomTooltip />} />
                    <Bar dataKey="avg" name="Avg Attendance" radius={[6, 6, 0, 0]}>
                      {programStats.map((_, i) => (
                        <Cell key={i} fill={COLORS.chartColors[i % COLORS.chartColors.length]} />
                      ))}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              </div>

              <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}`, cursor: "pointer" }}
                onClick={() => setEnlargedChart({
                  title: "Student Distribution", render: (h) => (
                    <ResponsiveContainer width="100%" height={h}>
                      <PieChart>
                        <Pie data={programDistribution} dataKey="value" nameKey="name" cx="50%" cy="50%"
                          outerRadius={180} innerRadius={100} paddingAngle={4}>
                          {programDistribution.map((_, i) => (
                            <Cell key={i} fill={COLORS.chartColors[i % COLORS.chartColors.length]} />
                          ))}
                        </Pie>
                        <Tooltip content={({ active, payload }) => {
                          if (!active || !payload?.length) return null;
                          return (
                            <div style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 10, padding: "8px 14px" }}>
                              <div style={{ color: COLORS.white, fontSize: 13, fontWeight: 600 }}>{payload[0].name}: {payload[0].value}</div>
                            </div>
                          );
                        }} />
                        <Legend wrapperStyle={{ fontSize: 13, color: COLORS.textMuted }} />
                      </PieChart>
                    </ResponsiveContainer>
                  )
                })}>
                <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: "0 0 4px", display: "flex", alignItems: "center", gap: 8 }}>
                  Student Distribution
                  <span style={{ fontSize: 10, color: COLORS.textDim, fontWeight: 400 }}>click to enlarge</span>
                </h3>
                <ResponsiveContainer width="100%" height={240}>
                  <PieChart>
                    <Pie data={programDistribution} dataKey="value" nameKey="name" cx="50%" cy="50%"
                      outerRadius={90} innerRadius={55} paddingAngle={4}>
                      {programDistribution.map((_, i) => (
                        <Cell key={i} fill={COLORS.chartColors[i % COLORS.chartColors.length]} />
                      ))}
                    </Pie>
                    <Tooltip content={({ active, payload }) => {
                      if (!active || !payload?.length) return null;
                      return (
                        <div style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 10, padding: "8px 14px" }}>
                          <div style={{ color: COLORS.white, fontSize: 13, fontWeight: 600 }}>{payload[0].name}: {payload[0].value}</div>
                        </div>
                      );
                    }} />
                    <Legend wrapperStyle={{ fontSize: 12, color: COLORS.textMuted }} />
                  </PieChart>
                </ResponsiveContainer>
              </div>
            </div>

            {/* Charts Row 2 — Subject-wise & Batch Comparison */}
            <div className="sh-grid-2" style={{ marginBottom: 16 }}>
              <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}`, cursor: "pointer" }}
                onClick={() => setEnlargedChart({
                  title: "Subject-wise Average", render: (h) => (
                    <ResponsiveContainer width="100%" height={h}>
                      <BarChart data={subjectStats} layout="vertical">
                        <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                        <XAxis type="number" domain={[0, 100]} stroke={COLORS.textDim} fontSize={12} label={{ value: 'Attendance %', position: 'insideBottom', offset: -4, style: { fill: COLORS.textDim, fontSize: 11 } }} />
                        <YAxis type="category" dataKey="subject" stroke={COLORS.textDim} fontSize={11} width={160} />
                        <Tooltip content={<CustomTooltip />} />
                        <Bar dataKey="avg" name="Avg Attendance" radius={[0, 6, 6, 0]}>
                          {subjectStats.map((entry, i) => (
                            <Cell key={i} fill={entry.avg < thresholdPct ? COLORS.danger : COLORS.chartColors[i % COLORS.chartColors.length]} />
                          ))}
                        </Bar>
                      </BarChart>
                    </ResponsiveContainer>
                  )
                })}>
                <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: "0 0 4px", display: "flex", alignItems: "center", gap: 8 }}>
                  Subject-wise Average
                  <span style={{ fontSize: 10, color: COLORS.textDim, fontWeight: 400 }}>click to enlarge</span>
                </h3>
                <ResponsiveContainer width="100%" height={240}>
                  <BarChart data={subjectStats} layout="vertical">
                    <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                    <XAxis type="number" domain={[0, 100]} stroke={COLORS.textDim} fontSize={11} label={{ value: 'Attendance %', position: 'insideBottom', offset: -2, style: { fill: COLORS.textDim, fontSize: 11 } }} />
                    <YAxis type="category" dataKey="subject" stroke={COLORS.textDim} fontSize={10} width={120} />
                    <Tooltip content={<CustomTooltip />} />
                    <Bar dataKey="avg" name="Avg Attendance" radius={[0, 6, 6, 0]}>
                      {subjectStats.map((entry, i) => (
                        <Cell key={i} fill={entry.avg < thresholdPct ? COLORS.danger : COLORS.chartColors[i % COLORS.chartColors.length]} />
                      ))}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              </div>

              <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}`, cursor: "pointer" }}
                onClick={() => setEnlargedChart({
                  title: "Batch Comparison", render: (h) => (
                    <ResponsiveContainer width="100%" height={h}>
                      <BarChart data={batchStats}>
                        <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                        <XAxis dataKey="batch" stroke={COLORS.textDim} fontSize={13} interval={0} label={{ value: 'Batch', position: 'insideBottom', offset: -4, style: { fill: COLORS.textDim, fontSize: 11 } }} />
                        <YAxis stroke={COLORS.textDim} fontSize={12} domain={[0, 100]} label={{ value: 'Attendance %', angle: -90, position: 'insideLeft', style: { fill: COLORS.textDim, fontSize: 11 } }} />
                        <Tooltip content={<CustomTooltip />} />
                        <Bar dataKey="avg" name="Avg Attendance" radius={[6, 6, 0, 0]} fill={COLORS.accentLight} />
                      </BarChart>
                    </ResponsiveContainer>
                  )
                })}>
                <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: "0 0 4px", display: "flex", alignItems: "center", gap: 8 }}>
                  Batch Comparison
                  <span style={{ fontSize: 10, color: COLORS.textDim, fontWeight: 400 }}>click to enlarge</span>
                </h3>
                <ResponsiveContainer width="100%" height={240}>
                  <BarChart data={batchStats}>
                    <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                    <XAxis dataKey="batch" stroke={COLORS.textDim} fontSize={12} interval={0} label={{ value: 'Batch', position: 'insideBottom', offset: -4, style: { fill: COLORS.textDim, fontSize: 11 } }} />
                    <YAxis stroke={COLORS.textDim} fontSize={12} domain={[0, 100]} label={{ value: 'Attendance %', angle: -90, position: 'insideLeft', style: { fill: COLORS.textDim, fontSize: 11 } }} />
                    <Tooltip content={<CustomTooltip />} />
                    <Bar dataKey="avg" name="Avg Attendance" radius={[6, 6, 0, 0]} fill={COLORS.accentLight} />
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>

            {/* Charts Row 3 — Pass/Fail Ratio & Attendance Distribution */}
            {attendance.length > 0 && (
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16, marginBottom: 16 }}>
                <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}`, cursor: "pointer" }}
                  onClick={() => setEnlargedChart({
                    title: "Pass/Fail Ratio by Course", render: (h) => (
                      <ResponsiveContainer width="100%" height={h}>
                        <BarChart data={passFailData}>
                          <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                          <XAxis dataKey="program" stroke={COLORS.textDim} fontSize={13} interval={0} label={{ value: 'Program', position: 'insideBottom', offset: -4, style: { fill: COLORS.textDim, fontSize: 11 } }} />
                          <YAxis stroke={COLORS.textDim} fontSize={12} label={{ value: 'Students', angle: -90, position: 'insideLeft', style: { fill: COLORS.textDim, fontSize: 11 } }} />
                          <Tooltip content={<CustomTooltip />} />
                          <Legend wrapperStyle={{ fontSize: 12, color: COLORS.textMuted }} />
                          <Bar dataKey="pass" name="Pass" fill={COLORS.success} stackId="a" radius={[0, 0, 0, 0]} />
                          <Bar dataKey="fail" name="Fail" fill={COLORS.danger} stackId="a" radius={[4, 4, 0, 0]} />
                        </BarChart>
                      </ResponsiveContainer>
                    )
                  })}>
                  <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: "0 0 4px", display: "flex", alignItems: "center", gap: 8 }}>
                    Pass/Fail Ratio by Course
                    <span style={{ fontSize: 10, color: COLORS.textDim, fontWeight: 400 }}>click to enlarge</span>
                  </h3>
                  <ResponsiveContainer width="100%" height={240}>
                    <BarChart data={passFailData}>
                      <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                      <XAxis dataKey="program" stroke={COLORS.textDim} fontSize={12} interval={0} />
                      <YAxis stroke={COLORS.textDim} fontSize={11} label={{ value: 'Students', angle: -90, position: 'insideLeft', style: { fill: COLORS.textDim, fontSize: 11 } }} />
                      <Tooltip content={<CustomTooltip />} />
                      <Legend wrapperStyle={{ fontSize: 11, color: COLORS.textMuted }} />
                      <Bar dataKey="pass" name="Pass" fill={COLORS.success} stackId="a" radius={[0, 0, 0, 0]} />
                      <Bar dataKey="fail" name="Fail" fill={COLORS.danger} stackId="a" radius={[4, 4, 0, 0]} />
                    </BarChart>
                  </ResponsiveContainer>
                </div>

                <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}`, cursor: "pointer" }}
                  onClick={() => setEnlargedChart({
                    title: "Attendance Distribution", render: (h) => (
                      <ResponsiveContainer width="100%" height={h}>
                        <BarChart data={distributionData}>
                          <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                          <XAxis dataKey="range" stroke={COLORS.textDim} fontSize={12} interval={0} label={{ value: 'Attendance Range', position: 'insideBottom', offset: -4, style: { fill: COLORS.textDim, fontSize: 11 } }} />
                          <YAxis stroke={COLORS.textDim} fontSize={12} label={{ value: 'Records', angle: -90, position: 'insideLeft', style: { fill: COLORS.textDim, fontSize: 11 } }} />
                          <Tooltip content={<CustomTooltip />} />
                          <Bar dataKey="count" name="Records" radius={[6, 6, 0, 0]}>
                            {distributionData.map((entry, i) => (
                              <Cell key={i} fill={entry.min < thresholdPct ? COLORS.danger : COLORS.success} opacity={0.85} />
                            ))}
                          </Bar>
                        </BarChart>
                      </ResponsiveContainer>
                    )
                  })}>
                  <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: "0 0 4px", display: "flex", alignItems: "center", gap: 8 }}>
                    Attendance Distribution
                    <span style={{ fontSize: 10, color: COLORS.textDim, fontWeight: 400 }}>click to enlarge</span>
                  </h3>
                  <ResponsiveContainer width="100%" height={240}>
                    <BarChart data={distributionData}>
                      <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                      <XAxis dataKey="range" stroke={COLORS.textDim} fontSize={10} interval={0} angle={-25} textAnchor="end" height={45} />
                      <YAxis stroke={COLORS.textDim} fontSize={11} label={{ value: 'Records', angle: -90, position: 'insideLeft', style: { fill: COLORS.textDim, fontSize: 11 } }} />
                      <Tooltip content={<CustomTooltip />} />
                      <Bar dataKey="count" name="Records" radius={[6, 6, 0, 0]}>
                        {distributionData.map((entry, i) => (
                          <Cell key={i} fill={entry.min < thresholdPct ? COLORS.danger : COLORS.success} opacity={0.85} />
                        ))}
                      </Bar>
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              </div>
            )}

            {/* Charts Row 4 — Detained by Subject Chart */}
            {detainedBySubjectChart.length > 0 && (
              <div style={{ display: "grid", gridTemplateColumns: "1fr", gap: 16, marginBottom: 16 }}>
                <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}`, cursor: "pointer" }}
                  onClick={() => setEnlargedChart({
                    title: "Detained Count by Subject", render: (h) => (
                      <ResponsiveContainer width="100%" height={h}>
                        <BarChart data={detainedBySubjectChart} layout="vertical">
                          <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                          <XAxis type="number" stroke={COLORS.textDim} fontSize={12} label={{ value: 'Detained Students', position: 'insideBottom', offset: -4, style: { fill: COLORS.textDim, fontSize: 11 } }} />
                          <YAxis type="category" dataKey="subject" stroke={COLORS.textDim} fontSize={12} width={180} />
                          <Tooltip content={<CustomTooltip />} />
                          <Bar dataKey="count" name="Detained Students" radius={[0, 6, 6, 0]} fill={COLORS.danger}>
                            {detainedBySubjectChart.map((_, i) => (
                              <Cell key={i} fill={COLORS.danger} opacity={0.7 + (i / detainedBySubjectChart.length) * 0.3} />
                            ))}
                          </Bar>
                        </BarChart>
                      </ResponsiveContainer>
                    )
                  })}>
                  <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: "0 0 4px", display: "flex", alignItems: "center", gap: 8 }}>
                    Detained Count by Subject
                    <span style={{ fontSize: 10, color: COLORS.textDim, fontWeight: 400 }}>click to enlarge</span>
                  </h3>
                  <ResponsiveContainer width="100%" height={280}>
                    <BarChart data={detainedBySubjectChart} layout="vertical">
                      <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                      <XAxis type="number" stroke={COLORS.textDim} fontSize={11} label={{ value: 'Detained Students', position: 'insideBottom', offset: -4, style: { fill: COLORS.textDim, fontSize: 11 } }} />
                      <YAxis type="category" dataKey="subject" stroke={COLORS.textDim} fontSize={10} width={120} />
                      <Tooltip content={<CustomTooltip />} />
                      <Bar dataKey="count" name="Detained Students" radius={[0, 6, 6, 0]} fill={COLORS.danger}>
                        {detainedBySubjectChart.map((_, i) => (
                          <Cell key={i} fill={COLORS.danger} opacity={0.7 + (i / detainedBySubjectChart.length) * 0.3} />
                        ))}
                      </Bar>
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              </div>
            )}

            {/* Normalized Course Comparison */}
            {normalizedScores.length > 0 && (
              <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}`, marginBottom: 16 }}>
                <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 4 }}>
                  <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: 0 }}>Normalized Attendance Comparison</h3>
                  <span style={{ fontSize: 10, color: COLORS.textDim, background: COLORS.bg, padding: "3px 8px", borderRadius: 6 }}>Size-adjusted</span>
                </div>
                <p style={{ color: COLORS.textDim, fontSize: 11, margin: "0 0 16px", lineHeight: 1.5 }}>
                  Accounts for different sample sizes. <strong style={{ color: COLORS.accent }}>Bayesian Score</strong> shrinks small-sample courses toward the overall mean (K=30), giving a fairer comparison.
                </p>
                <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
                  {/* Table */}
                  <div style={{ overflowX: "auto" }}>
                    <table style={{ borderCollapse: "collapse", width: "100%" }}>
                      <thead>
                        <tr>
                          {["Program", "N", "Raw Avg", "Bayesian", "Z-Score", "Percentile"].map(h => (
                            <th key={h} style={{ padding: "8px 10px", textAlign: h === "Program" ? "left" : "center", color: COLORS.textMuted, fontSize: 10, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.5, borderBottom: `1px solid ${COLORS.border}` }}>{h}</th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {normalizedScores.map((s, i) => {
                          const zColor = s.zScore >= 0.5 ? COLORS.success : s.zScore <= -0.5 ? COLORS.danger : COLORS.warning;
                          return (
                            <tr key={i}>
                              <td style={{ padding: "7px 10px", color: COLORS.white, fontSize: 13, fontWeight: 600, borderBottom: `1px solid ${COLORS.border}22` }}>
                                <span style={{ display: "inline-block", width: 8, height: 8, borderRadius: "50%", background: COLORS.chartColors[i % COLORS.chartColors.length], marginRight: 8 }} />
                                {s.program}
                              </td>
                              <td style={{ padding: "7px 10px", textAlign: "center", color: COLORS.textDim, fontSize: 12, fontFamily: "'JetBrains Mono', monospace", borderBottom: `1px solid ${COLORS.border}22` }}>{s.n}</td>
                              <td style={{ padding: "7px 10px", textAlign: "center", color: COLORS.textMuted, fontSize: 12, fontFamily: "'JetBrains Mono', monospace", borderBottom: `1px solid ${COLORS.border}22` }}>{s.rawAvg}%</td>
                              <td style={{ padding: "7px 10px", textAlign: "center", borderBottom: `1px solid ${COLORS.border}22` }}>
                                <span style={{ fontWeight: 800, fontSize: 13, fontFamily: "'JetBrains Mono', monospace", color: COLORS.accent }}>{s.bayesian}%</span>
                              </td>
                              <td style={{ padding: "7px 10px", textAlign: "center", borderBottom: `1px solid ${COLORS.border}22` }}>
                                <span style={{ fontWeight: 700, fontSize: 12, fontFamily: "'JetBrains Mono', monospace", color: zColor, background: zColor + "18", padding: "2px 8px", borderRadius: 5 }}>{s.zScore > 0 ? "+" : ""}{s.zScore}</span>
                              </td>
                              <td style={{ padding: "7px 10px", textAlign: "center", borderBottom: `1px solid ${COLORS.border}22` }}>
                                <span style={{ fontWeight: 600, fontSize: 12, fontFamily: "'JetBrains Mono', monospace", color: COLORS.textMuted }}>P{s.percentile}</span>
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                  {/* Bar Chart — Bayesian Score */}
                  <div style={{ cursor: "pointer" }}
                    onClick={() => setEnlargedChart({
                      title: "Normalized Attendance (Bayesian)", render: (h) => (
                        <ResponsiveContainer width="100%" height={h}>
                          <BarChart data={normalizedScores} layout="vertical">
                            <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                            <XAxis type="number" domain={[0, 100]} stroke={COLORS.textDim} fontSize={12} label={{ value: 'Bayesian Score %', position: 'insideBottom', offset: -4, style: { fill: COLORS.textDim, fontSize: 11 } }} />
                            <YAxis type="category" dataKey="program" stroke={COLORS.textDim} fontSize={13} width={100} />
                            <Tooltip content={({ active, payload }) => {
                              if (!active || !payload?.length) return null;
                              const d = payload[0].payload;
                              return (
                                <div style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 10, padding: "10px 14px" }}>
                                  <div style={{ color: COLORS.white, fontSize: 13, fontWeight: 700 }}>{d.program}</div>
                                  <div style={{ color: COLORS.textDim, fontSize: 11, marginTop: 4 }}>Raw: {d.rawAvg}% (n={d.n})</div>
                                  <div style={{ color: COLORS.accent, fontSize: 12, fontWeight: 600 }}>Bayesian: {d.bayesian}%</div>
                                  <div style={{ color: COLORS.textDim, fontSize: 11 }}>Z: {d.zScore} · P{d.percentile}</div>
                                </div>
                              );
                            }} />
                            <Bar dataKey="bayesian" name="Bayesian Score" radius={[0, 6, 6, 0]}>
                              {normalizedScores.map((_, i) => (
                                <Cell key={i} fill={COLORS.chartColors[i % COLORS.chartColors.length]} />
                              ))}
                            </Bar>
                          </BarChart>
                        </ResponsiveContainer>
                      )
                    })}>
                    <h4 style={{ color: COLORS.textMuted, fontSize: 11, fontWeight: 600, margin: "0 0 8px", display: "flex", alignItems: "center", gap: 6 }}>
                      BAYESIAN ADJUSTED SCORE
                      <span style={{ fontSize: 10, color: COLORS.textDim, fontWeight: 400 }}>click to enlarge</span>
                    </h4>
                    <ResponsiveContainer width="100%" height={normalizedScores.length * 50 + 40}>
                      <BarChart data={normalizedScores} layout="vertical">
                        <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                        <XAxis type="number" domain={[0, 100]} stroke={COLORS.textDim} fontSize={10} />
                        <YAxis type="category" dataKey="program" stroke={COLORS.textDim} fontSize={11} width={80} />
                        <Tooltip content={({ active, payload }) => {
                          if (!active || !payload?.length) return null;
                          const d = payload[0].payload;
                          return (
                            <div style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 10, padding: "10px 14px" }}>
                              <div style={{ color: COLORS.white, fontSize: 13, fontWeight: 700 }}>{d.program}</div>
                              <div style={{ color: COLORS.textDim, fontSize: 11, marginTop: 4 }}>Raw: {d.rawAvg}% (n={d.n})</div>
                              <div style={{ color: COLORS.accent, fontSize: 12, fontWeight: 600 }}>Bayesian: {d.bayesian}%</div>
                            </div>
                          );
                        }} />
                        <Bar dataKey="bayesian" name="Bayesian Score" radius={[0, 6, 6, 0]}>
                          {normalizedScores.map((_, i) => (
                            <Cell key={i} fill={COLORS.chartColors[i % COLORS.chartColors.length]} />
                          ))}
                        </Bar>
                      </BarChart>
                    </ResponsiveContainer>
                  </div>
                </div>
                <div style={{ marginTop: 12, padding: "10px 14px", background: COLORS.bg, borderRadius: 10, border: `1px solid ${COLORS.border}` }}>
                  <p style={{ color: COLORS.textDim, fontSize: 10, margin: 0, lineHeight: 1.6 }}>
                    <strong style={{ color: COLORS.textMuted }}>N</strong> = student×subject records &nbsp;·&nbsp;
                    <strong style={{ color: COLORS.textMuted }}>Raw Avg</strong> = simple mean &nbsp;·&nbsp;
                    <strong style={{ color: COLORS.accent }}>Bayesian</strong> = overall_avg + (n/(n+30)) × (course_avg − overall_avg) &nbsp;·&nbsp;
                    <strong style={{ color: COLORS.textMuted }}>Z-Score</strong> = std deviations from mean &nbsp;·&nbsp;
                    <strong style={{ color: COLORS.textMuted }}>Percentile</strong> = median student's rank
                  </p>
                </div>
              </div>
            )}

            {/* Subject Difficulty Heatmap */}
            {heatmapData.length > 0 && (() => {
              const filtered = heatmapData.filter(d =>
                (heatCourse === "All" || d.program === heatCourse) &&
                (heatBatch === "All" || attendance.some(a => a.program === d.program && a.subject === d.subject && a.batch === heatBatch))
              );
              const heatPrograms = heatCourse === "All" ? [...new Set(filtered.map(d => d.program))].sort() : [heatCourse];
              const heatSubjects = [...new Set(filtered.map(d => d.subject))].sort();
              const allBatches = [...new Set(attendance.filter(a => heatCourse === "All" || a.program === heatCourse).map(a => a.batch))].sort();
              // Recompute averages with batch filter applied
              const lookup = {};
              if (heatBatch === "All") {
                filtered.forEach(d => { lookup[`${d.program}_${d.subject}`] = d.avg; });
              } else {
                const map = {};
                attendance.filter(a => a.batch === heatBatch && (heatCourse === "All" || a.program === heatCourse)).forEach(a => {
                  const key = `${a.program}_${a.subject}`;
                  if (!map[key]) map[key] = { total: 0, count: 0 };
                  map[key].total += a.attendance;
                  map[key].count++;
                });
                Object.entries(map).forEach(([key, v]) => { lookup[key] = +(v.total / v.count).toFixed(1); });
              }
              const getColor = (val) => {
                if (val === null) return COLORS.bg;
                if (val >= 85) return "#22c55e";
                if (val >= 75) return "#84cc16";
                if (val >= 60) return "#eab308";
                if (val >= 45) return "#f97316";
                return "#ef4444";
              };
              return (
                <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}`, marginBottom: 16 }}>
                  <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: "0 0 4px" }}>Subject Difficulty Heatmap</h3>
                  <p style={{ color: COLORS.textDim, fontSize: 11, margin: "0 0 12px" }}>Darker red = lower attendance, Greener = higher attendance</p>
                  <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 14, alignItems: "center" }}>
                    <span style={{ color: COLORS.textMuted, fontSize: 11, fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.6 }}>Course:</span>
                    {["All", ...PROGRAMS].map(p => (
                      <button key={p} onClick={() => { setHeatCourse(p); if (p !== heatCourse) setHeatBatch("All"); }}
                        style={{
                          padding: "4px 12px", borderRadius: 7, border: "none", cursor: "pointer",
                          background: heatCourse === p ? COLORS.accent : COLORS.bg,
                          color: heatCourse === p ? "#fff" : COLORS.textDim,
                          fontSize: 11, fontWeight: 600, transition: "all 0.2s",
                        }}>{p}</button>
                    ))}
                    <span style={{ color: COLORS.textMuted, fontSize: 11, fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.6, marginLeft: 8 }}>Batch:</span>
                    {["All", ...allBatches].map(b => (
                      <button key={b} onClick={() => setHeatBatch(b)}
                        style={{
                          padding: "4px 12px", borderRadius: 7, border: "none", cursor: "pointer",
                          background: heatBatch === b ? COLORS.accentLight : COLORS.bg,
                          color: heatBatch === b ? "#fff" : COLORS.textDim,
                          fontSize: 11, fontWeight: 600, transition: "all 0.2s",
                        }}>{b}</button>
                    ))}
                  </div>
                  {heatSubjects.length > 0 ? (
                    <div style={{ overflowX: "auto" }}>
                      <table style={{ borderCollapse: "collapse", width: "100%" }}>
                        <thead>
                          <tr>
                            <th style={{ padding: "8px 12px", textAlign: "left", color: COLORS.textMuted, fontSize: 11, fontWeight: 600, borderBottom: `1px solid ${COLORS.border}` }}>Subject</th>
                            {heatPrograms.map(p => (
                              <th key={p} style={{ padding: "8px 12px", textAlign: "center", color: COLORS.textMuted, fontSize: 11, fontWeight: 600, borderBottom: `1px solid ${COLORS.border}`, minWidth: 70 }}>{p}</th>
                            ))}
                          </tr>
                        </thead>
                        <tbody>
                          {heatSubjects.map((subj, si) => (
                            <tr key={si}>
                              <td style={{ padding: "6px 12px", color: COLORS.white, fontSize: 12, fontWeight: 500, borderBottom: `1px solid ${COLORS.border}22` }}>{subj}</td>
                              {heatPrograms.map(prog => {
                                const val = lookup[`${prog}_${subj}`] ?? null;
                                return (
                                  <td key={prog} style={{ padding: "6px 12px", textAlign: "center", borderBottom: `1px solid ${COLORS.border}22` }}>
                                    {val !== null ? (
                                      <span style={{
                                        display: "inline-block", padding: "4px 10px", borderRadius: 6,
                                        background: getColor(val) + "22", color: getColor(val),
                                        fontWeight: 700, fontSize: 12, fontFamily: "'JetBrains Mono', monospace",
                                      }}>{val}%</span>
                                    ) : <span style={{ color: COLORS.textDim, fontSize: 10 }}>—</span>}
                                  </td>
                                );
                              })}
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  ) : <p style={{ color: COLORS.textDim, fontSize: 12, textAlign: "center", padding: 20 }}>No data for selected filters</p>}
                </div>
              );
            })()}

            {/* Enlarged Chart Modal */}
            {enlargedChart && (
              <div onClick={() => setEnlargedChart(null)} style={{
                position: "fixed", inset: 0, background: "rgba(0,0,0,0.8)", zIndex: 9999,
                display: "flex", alignItems: "center", justifyContent: "center", padding: 40,
              }}>
                <div onClick={e => e.stopPropagation()} style={{
                  background: COLORS.card, borderRadius: 20, padding: 32, border: `1px solid ${COLORS.border}`,
                  width: "90vw", maxWidth: 1100, maxHeight: "85vh", overflow: "auto",
                }}>
                  <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
                    <h2 style={{ color: COLORS.white, fontSize: 20, fontWeight: 700, margin: 0 }}>{enlargedChart.title}</h2>
                    <button onClick={() => setEnlargedChart(null)} style={{
                      background: COLORS.bg, border: `1px solid ${COLORS.border}`, borderRadius: 8,
                      color: COLORS.textDim, fontSize: 18, cursor: "pointer", padding: "4px 10px",
                    }}>✕</button>
                  </div>
                  {enlargedChart.render(500)}
                </div>
              </div>
            )}

            {/* Detained by Subject — Filter by Course & Batch */}
            {
              detainedBySubject.length > 0 && (() => {
                // Collect unique programs and batches from detained data
                const detainedPrograms = [...new Set(detainedBySubject.flatMap(d => d.students.map(s => s.program)))].sort();
                const detainedBatches = [...new Set(detainedBySubject.flatMap(d => d.students.filter(s => detainedCourse === "All" || s.program === detainedCourse).map(s => s.batch)))].sort();
                const detainedSemesters = [...new Set(detainedBySubject.flatMap(d => d.students.filter(s =>
                  (detainedCourse === "All" || s.program === detainedCourse) &&
                  (detainedBatch === "All" || s.batch === detainedBatch)
                ).map(s => s.term).filter(Boolean)))].sort();

                // Subjects available for the selected course+batch+semester (before subject filter)
                const availableSubjects = [...new Set(detainedBySubject.filter(d =>
                  d.students.some(s =>
                    (detainedCourse === "All" || s.program === detainedCourse) &&
                    (detainedBatch === "All" || s.batch === detainedBatch) &&
                    (detainedSemester === "All" || s.term === detainedSemester)
                  )
                ).map(d => d.subject))].sort();

                // Filter subjects to only show students matching current course+batch
                const filteredSubjects = detainedBySubject.filter(d => (detainedSelSubjects.size === 0 || detainedSelSubjects.has(d.subject)) && availableSubjects.includes(d.subject)).map(d => ({
                  subject: d.subject,
                  students: d.students.filter(s =>
                    (detainedCourse === "All" || s.program === detainedCourse) &&
                    (detainedBatch === "All" || s.batch === detainedBatch) &&
                    (detainedSemester === "All" || s.term === detainedSemester)
                  ),
                })).filter(d => d.students.length > 0);

                const totalDetained = filteredSubjects.reduce((sum, d) => sum + d.students.length, 0);

                return (
                  <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}` }}>
                    <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 16, flexWrap: "wrap", gap: 10 }}>
                      <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: 0 }}>Detained Students by Subject</h3>
                      <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
                        <div style={{ display: "flex", gap: 2, background: COLORS.bg, borderRadius: 8, padding: 2, border: `1px solid ${COLORS.border}` }}>
                          {[{ id: "id", label: "By ID" }, { id: "name", label: "By Name" }].map(o => (
                            <button key={o.id} onClick={() => setDetainedSort(o.id)} style={{
                              padding: "4px 12px", borderRadius: 6, border: "none", cursor: "pointer", fontSize: 11,
                              fontWeight: detainedSort === o.id ? 600 : 400,
                              background: detainedSort === o.id ? COLORS.accent : "transparent",
                              color: detainedSort === o.id ? COLORS.white : COLORS.textMuted,
                            }}>{o.label}</button>
                          ))}
                        </div>
                        <Button variant="secondary" size="sm" icon={<Icons.Download />} onClick={exportDetainedExcel}>Excel</Button>
                        <Button variant="danger" size="sm" icon={<Icons.Download />} onClick={exportDetainedPDF}>PDF</Button>
                      </div>
                    </div>

                    {/* Course + Batch selectors */}
                    <div style={{ display: "flex", gap: 16, marginBottom: 16, flexWrap: "wrap", alignItems: "flex-end" }}>
                      <div>
                        <div style={{ color: COLORS.textMuted, fontSize: 10, fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.8, marginBottom: 6 }}>Course</div>
                        <div style={{ display: "flex", gap: 4, flexWrap: "wrap" }}>
                          {["All", ...detainedPrograms].map(p => (
                            <button key={p} onClick={() => { setDetainedCourse(p); setDetainedBatch("All"); setDetainedSemester("All"); setDetainedSelSubjects(new Set()); }} style={{
                              padding: "5px 14px", borderRadius: 7, border: "none", cursor: "pointer", fontSize: 11,
                              fontWeight: detainedCourse === p ? 600 : 400, transition: "all 0.15s",
                              background: detainedCourse === p ? COLORS.accent : COLORS.bg,
                              color: detainedCourse === p ? COLORS.white : COLORS.textMuted,
                              border: `1px solid ${detainedCourse === p ? COLORS.accent : COLORS.border}`,
                            }}>{p}</button>
                          ))}
                        </div>
                      </div>
                      <div>
                        <div style={{ color: COLORS.textMuted, fontSize: 10, fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.8, marginBottom: 6 }}>Batch</div>
                        <div style={{ display: "flex", gap: 4, flexWrap: "wrap" }}>
                          {["All", ...detainedBatches].map(b => (
                            <button key={b} onClick={() => { setDetainedBatch(b); setDetainedSemester("All"); setDetainedSelSubjects(new Set()); }} style={{
                              padding: "5px 14px", borderRadius: 7, border: "none", cursor: "pointer", fontSize: 11,
                              fontWeight: detainedBatch === b ? 600 : 400, transition: "all 0.15s",
                              background: detainedBatch === b ? COLORS.accent : COLORS.bg,
                              color: detainedBatch === b ? COLORS.white : COLORS.textMuted,
                              border: `1px solid ${detainedBatch === b ? COLORS.accent : COLORS.border}`,
                            }}>{b}</button>
                          ))}
                        </div>
                      </div>
                      {detainedSemesters.length > 0 && <div>
                        <div style={{ color: COLORS.textMuted, fontSize: 10, fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.8, marginBottom: 6 }}>Semester</div>
                        <div style={{ display: "flex", gap: 4, flexWrap: "wrap" }}>
                          {["All", ...detainedSemesters].map(s => (
                            <button key={s} onClick={() => { setDetainedSemester(s); setDetainedSelSubjects(new Set()); }} style={{
                              padding: "5px 14px", borderRadius: 7, border: "none", cursor: "pointer", fontSize: 11,
                              fontWeight: detainedSemester === s ? 600 : 400, transition: "all 0.15s",
                              background: detainedSemester === s ? COLORS.warning : COLORS.bg,
                              color: detainedSemester === s ? COLORS.white : COLORS.textMuted,
                              border: `1px solid ${detainedSemester === s ? COLORS.warning : COLORS.border}`,
                            }}>{s === "All" ? "All" : `Sem ${s}`}</button>
                          ))}
                        </div>
                      </div>}
                      {/* Subject multi-select */}
                      <div style={{ flex: "1 1 100%" }}>
                        <div style={{ color: COLORS.textMuted, fontSize: 10, fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.8, marginBottom: 6, display: "flex", alignItems: "center", gap: 8 }}>
                          Subjects
                          <button onClick={() => { setDetainedSelSubjects(new Set(availableSubjects)); }}
                            style={{ padding: "2px 8px", borderRadius: 4, border: `1px solid ${COLORS.border}`, background: "none", cursor: "pointer", color: COLORS.textDim, fontSize: 9, fontWeight: 600 }}>All</button>
                          <button onClick={() => setDetainedSelSubjects(new Set())}
                            style={{ padding: "2px 8px", borderRadius: 4, border: `1px solid ${COLORS.border}`, background: "none", cursor: "pointer", color: COLORS.textDim, fontSize: 9, fontWeight: 600 }}>None</button>
                        </div>
                        <div style={{ display: "flex", gap: 4, flexWrap: "wrap" }}>
                          {availableSubjects.map(sub => {
                            const isOn = detainedSelSubjects.size === 0 || detainedSelSubjects.has(sub);
                            return (
                              <button key={sub} onClick={() => setDetainedSelSubjects(prev => {
                                const next = new Set(prev.size === 0 ? availableSubjects : prev);
                                if (next.has(sub)) next.delete(sub); else next.add(sub);
                                return next;
                              })} style={{
                                padding: "4px 10px", borderRadius: 6, border: "none", cursor: "pointer", fontSize: 10,
                                fontWeight: isOn ? 600 : 400, transition: "all 0.15s", whiteSpace: "nowrap",
                                background: isOn ? COLORS.chartColors[2] + "30" : COLORS.bg,
                                color: isOn ? COLORS.chartColors[2] : COLORS.textDim,
                                textDecoration: isOn ? "none" : "line-through",
                                border: `1px solid ${isOn ? COLORS.chartColors[2] + "55" : COLORS.border}`,
                              }}>{sub}</button>
                            );
                          })}
                        </div>
                      </div>
                      <div style={{ marginLeft: "auto", color: COLORS.textDim, fontSize: 12 }}>
                        <span style={{ fontWeight: 700, color: COLORS.danger, fontFamily: "'JetBrains Mono', monospace" }}>{totalDetained}</span> detained in <span style={{ fontWeight: 600, color: COLORS.white }}>{filteredSubjects.length}</span> subjects
                      </div>
                    </div>

                    {filteredSubjects.length > 0 ? (
                      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(320px, 1fr))", gap: 10 }}>
                        {filteredSubjects.map((d, si) => {
                          const sorted = [...d.students].sort((a, b) => detainedSort === "id" ? a.rollNo.localeCompare(b.rollNo) : a.name.localeCompare(b.name));
                          return (
                            <div key={si} style={{ background: COLORS.bg, borderRadius: 12, padding: 14, border: `1px solid ${COLORS.border}` }}>
                              <div style={{ color: COLORS.white, fontWeight: 600, fontSize: 13, marginBottom: 8 }}>{d.subject}</div>
                              <div style={{ display: "flex", flexDirection: "column", gap: 3 }}>
                                {sorted.map((s, j) => (
                                  <div key={j} style={{
                                    display: "flex", alignItems: "center", gap: 8, padding: "3px 8px", borderRadius: 6,
                                    background: COLORS.dangerLight, border: `1px solid ${COLORS.danger}22`,
                                  }}>
                                    <span style={{ color: COLORS.danger, fontWeight: 600, fontSize: 10, fontFamily: "'JetBrains Mono', monospace", minWidth: 55 }}>{s.rollNo}</span>
                                    <span style={{ color: COLORS.danger, fontSize: 11, fontWeight: 500, flex: 1 }}>{s.name}</span>
                                    <span style={{ color: COLORS.danger, fontWeight: 700, fontSize: 10, fontFamily: "'JetBrains Mono', monospace" }}>{s.attendance}%</span>
                                  </div>
                                ))}
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    ) : (
                      <div style={{ padding: 24, textAlign: "center", color: COLORS.textDim, fontSize: 13 }}>No detained students for this selection</div>
                    )}
                  </div>
                );
              })()
            }
          </div >
        )
        }

        {/* ─── STUDENTS TAB ─── */}
        {
          activeTab === "students" && (
            <div>
              <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 24 }}>
                <div>
                  <h1 style={{ color: COLORS.white, fontSize: 26, fontWeight: 700, margin: 0 }}>Students</h1>
                  <p style={{ color: COLORS.textMuted, fontSize: 14, margin: "4px 0 0" }}>Manage student database</p>
                </div>
                <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                  <input ref={studentImportRef} type="file" accept=".xlsx,.xls,.csv" onChange={handleStudentImport} style={{ display: "none" }} />
                  <Button variant="secondary" size="sm" icon={<Icons.Download />} onClick={downloadStudentTemplate}>Template</Button>
                  <Button variant="secondary" size="sm" icon={<Icons.Upload />} onClick={() => studentImportRef.current?.click()}>Import</Button>
                  <Button variant="secondary" size="sm" icon={<Icons.Download />} onClick={exportAllExcel}>Export Excel</Button>
                  <Button variant="secondary" size="sm" icon={<Icons.Download />} onClick={exportAllJSON}>Export JSON</Button>
                  <Button variant="secondary" size="sm" icon={<Icons.Print />} onClick={() => printContent("students-print", "Student Directory")}>Print</Button>
                  <Button variant="primary" size="sm" icon={<Icons.Plus />} onClick={() => setShowAddStudent(true)}>Add Student</Button>
                </div>
              </div>

              {/* Course Selector */}
              <div style={{ marginBottom: 14 }}>
                <div style={{ color: COLORS.textMuted, fontSize: 11, fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.8, marginBottom: 8 }}>Course</div>
                <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
                  {["All", ...PROGRAMS].map(p => {
                    const count = p === "All" ? students.length : students.filter(s => s.program === p).length;
                    return (
                      <button key={p} onClick={() => setStudentTabProgram(p)} style={{
                        padding: "7px 16px", borderRadius: 8, border: "none", cursor: "pointer", fontSize: 12,
                        fontWeight: studentTabProgram === p ? 600 : 400, transition: "all 0.2s",
                        background: studentTabProgram === p ? COLORS.accent : COLORS.card,
                        color: studentTabProgram === p ? COLORS.white : COLORS.textMuted,
                        border: `1px solid ${studentTabProgram === p ? COLORS.accent : COLORS.border}`,
                        display: "flex", alignItems: "center", gap: 6,
                      }}>
                        {p}
                        <span style={{
                          background: studentTabProgram === p ? "rgba(255,255,255,0.2)" : COLORS.bg,
                          padding: "1px 7px", borderRadius: 6, fontSize: 10, fontWeight: 700,
                          fontFamily: "'JetBrains Mono', monospace",
                        }}>{count}</span>
                      </button>
                    );
                  })}
                </div>
              </div>

              {/* Batch Selector */}
              <div style={{ display: "flex", gap: 12, marginBottom: 20, flexWrap: "wrap", alignItems: "center" }}>
                <div>
                  <div style={{ color: COLORS.textMuted, fontSize: 11, fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.8, marginBottom: 8 }}>Batch</div>
                  <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
                    {["All", ...studentBatches].map(b => {
                      const count = b === "All"
                        ? (studentTabProgram === "All" ? students.length : students.filter(s => s.program === studentTabProgram).length)
                        : students.filter(s => s.batch === b && (studentTabProgram === "All" || s.program === studentTabProgram)).length;
                      return (
                        <button key={b} onClick={() => setStudentTabBatch(b)} style={{
                          padding: "7px 16px", borderRadius: 8, border: "none", cursor: "pointer", fontSize: 12,
                          fontWeight: studentTabBatch === b ? 600 : 400, transition: "all 0.2s",
                          background: studentTabBatch === b ? COLORS.accent : COLORS.card,
                          color: studentTabBatch === b ? COLORS.white : COLORS.textMuted,
                          border: `1px solid ${studentTabBatch === b ? COLORS.accent : COLORS.border}`,
                          display: "flex", alignItems: "center", gap: 6,
                        }}>
                          {b}
                          <span style={{
                            background: studentTabBatch === b ? "rgba(255,255,255,0.2)" : COLORS.bg,
                            padding: "1px 7px", borderRadius: 6, fontSize: 10, fontWeight: 700,
                            fontFamily: "'JetBrains Mono', monospace",
                          }}>{count}</span>
                        </button>
                      );
                    })}
                  </div>
                </div>
                <div style={{ position: "relative", minWidth: 220, marginLeft: "auto" }}>
                  <span style={{ position: "absolute", left: 12, top: "50%", transform: "translateY(-50%)", color: COLORS.textDim }}><Icons.Search /></span>
                  <input placeholder="Search by name or ID..." value={studentSearch} onChange={e => setStudentSearch(e.target.value)}
                    style={{
                      width: "100%", padding: "10px 14px 10px 40px", background: COLORS.card, border: `1px solid ${COLORS.border}`,
                      borderRadius: 10, color: COLORS.text, fontSize: 13, outline: "none", boxSizing: "border-box",
                    }} />
                </div>
              </div>

              {/* Semester Selector */}
              <div style={{ marginBottom: 20 }}>
                <div style={{ color: COLORS.textMuted, fontSize: 11, fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.8, marginBottom: 8 }}>Semester</div>
                <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
                  {["All", ...allSemesters].map(sem => (
                    <button key={sem} onClick={() => setStudentTabSemester(sem)} style={{
                      padding: "7px 16px", borderRadius: 8, border: "none", cursor: "pointer", fontSize: 12,
                      fontWeight: studentTabSemester === sem ? 600 : 400, transition: "all 0.2s",
                      background: studentTabSemester === sem ? COLORS.accent : COLORS.card,
                      color: studentTabSemester === sem ? COLORS.white : COLORS.textMuted,
                      border: `1px solid ${studentTabSemester === sem ? COLORS.accent : COLORS.border}`,
                    }}>{sem === "All" ? "All" : `Sem ${sem}`}</button>
                  ))}
                </div>
              </div>

              <div id="students-print" style={{ background: COLORS.card, borderRadius: 16, border: `1px solid ${COLORS.border}`, overflow: "hidden" }}>
                <table style={{ width: "100%", borderCollapse: "collapse" }}>
                  <thead>
                    <tr>{["ID", "Name", "Program", "Batch", "Email", "Avg Attendance", "Avg Marks", "Status", "Actions"].map(h => (
                      <th key={h} style={{
                        padding: "14px 16px", textAlign: "left", color: COLORS.textMuted, fontSize: 11,
                        fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.8,
                        borderBottom: `1px solid ${COLORS.border}`, background: COLORS.cardAlt,
                      }}>{h}</th>
                    ))}</tr>
                  </thead>
                  <tbody>
                    {students
                      .filter(s => {
                        if (studentTabProgram !== "All" && s.program !== studentTabProgram) return false;
                        if (studentTabBatch !== "All" && s.batch !== studentTabBatch) return false;
                        if (deferredStudentSearch) {
                          const q = deferredStudentSearch.toLowerCase();
                          if (!s.name.toLowerCase().includes(q) && !s.id.toLowerCase().includes(q)) return false;
                        }
                        return true;
                      })
                      .map((s, i) => {
                        const allAtt = getStudentAttendance(s.name, s.program, s.batch);
                        const att = studentTabSemester === "All" ? allAtt : allAtt.filter(a => normSem(a.term) === studentTabSemester);
                        const avg = att.length ? (att.reduce((sum, a) => sum + a.attendance, 0) / att.length) : null;
                        const allMarks = mstEnhanced.filter(m => m.studentName.toLowerCase().trim() === s.name.toLowerCase().trim() && m.course === s.program && m.batch === s.batch);
                        const stuMarks = studentTabSemester === "All" ? allMarks : allMarks.filter(m => normSem(m.semester) === studentTabSemester);
                        const avgMarks = stuMarks.length ? +(stuMarks.reduce((sum, m) => sum + (m.finalMarks || 0), 0) / stuMarks.length).toFixed(1) : null;
                        return (
                          <tr key={s.id} style={{ borderBottom: `1px solid ${COLORS.border}22`, background: i % 2 === 0 ? "transparent" : COLORS.bg + "33" }}>
                            <td style={{ padding: "12px 16px", fontFamily: "'JetBrains Mono', monospace", fontSize: 12, color: COLORS.textDim }}>{s.id}</td>
                            <td style={{ padding: "12px 16px", fontWeight: 600, color: COLORS.white, fontSize: 13 }}>{s.name}</td>
                            <td style={{ padding: "12px 16px" }}><Badge text={s.program} color={COLORS.chartColors[PROGRAMS.indexOf(s.program)] || COLORS.accent} /></td>
                            <td style={{ padding: "12px 16px", color: COLORS.textMuted, fontSize: 13 }}>{s.batch}</td>
                            <td style={{ padding: "12px 16px", color: COLORS.textMuted, fontSize: 13 }}>{s.email || "—"}</td>
                            <td style={{ padding: "12px 16px" }}>
                              {avg !== null ? (
                                <span style={{
                                  fontWeight: 700, fontFamily: "'JetBrains Mono', monospace", fontSize: 13,
                                  color: avg < thresholdPct ? COLORS.danger : COLORS.success,
                                  background: avg < thresholdPct ? COLORS.dangerLight : COLORS.success + "18",
                                  padding: "3px 10px", borderRadius: 8,
                                }}>{avg.toFixed(1)}%</span>
                              ) : <span style={{ color: COLORS.textDim, fontSize: 12 }}>No data</span>}
                            </td>
                            <td style={{ padding: "12px 16px" }}>
                              {avgMarks !== null ? (
                                <span style={{
                                  fontWeight: 700, fontFamily: "'JetBrains Mono', monospace", fontSize: 13,
                                  color: avgMarks < 40 ? COLORS.danger : avgMarks >= 60 ? COLORS.success : COLORS.warning,
                                  background: avgMarks < 40 ? COLORS.dangerLight : avgMarks >= 60 ? COLORS.success + "18" : COLORS.warning + "18",
                                  padding: "3px 10px", borderRadius: 8,
                                }}>{avgMarks}</span>
                              ) : <span style={{ color: COLORS.textDim, fontSize: 12 }}>No data</span>}
                            </td>
                            <td style={{ padding: "12px 16px" }}>
                              {avg !== null
                                ? <Badge text={avg >= thresholdPct ? "PASS" : "FAIL"} color={avg >= thresholdPct ? COLORS.success : COLORS.danger} />
                                : <span style={{ color: COLORS.textDim, fontSize: 11 }}>—</span>}
                            </td>
                            <td style={{ padding: "12px 16px" }}>
                              <div style={{ display: "flex", gap: 6 }}>
                                <button onClick={() => setShowStudentDetail(s)} title="View Details" style={{
                                  background: COLORS.accentGlow, border: "none", borderRadius: 8, padding: "6px 8px",
                                  cursor: "pointer", color: COLORS.accent, display: "flex", alignItems: "center",
                                }}><Icons.Eye /></button>
                                <button onClick={() => startEditStudent(s)} title="Edit" style={{
                                  background: COLORS.warning + "18", border: "none", borderRadius: 8, padding: "6px 8px",
                                  cursor: "pointer", color: COLORS.warning, display: "flex", alignItems: "center",
                                }}><Icons.Edit /></button>
                                <button onClick={() => deleteStudent(s.id)} title="Delete" style={{
                                  background: COLORS.dangerLight, border: "none", borderRadius: 8, padding: "6px 8px",
                                  cursor: "pointer", color: COLORS.danger, display: "flex", alignItems: "center",
                                }}><Icons.Trash /></button>
                              </div>
                            </td>
                          </tr>
                        );
                      })}
                  </tbody>
                </table>
              </div>
            </div>
          )
        }

        {/* ─── SUBJECTS TAB ─── */}
        {activeTab === "subjects" && (
          <div>
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 24 }}>
              <div>
                <h1 style={{ color: COLORS.white, fontSize: 26, fontWeight: 700, margin: 0 }}>Subjects</h1>
                <p style={{ color: COLORS.textMuted, fontSize: 14, margin: "4px 0 0" }}>Manage semester subjects for all courses &amp; batches</p>
              </div>
              <div style={{ display: "flex", gap: 10 }}>
                <Button variant="primary" size="sm" icon={<Icons.Upload />} onClick={() => subjectsFileRef.current?.click()}>Import JSON</Button>
                <input ref={subjectsFileRef} type="file" accept=".json" onChange={handleSubjectsImport} style={{ display: "none" }} />
                {Object.keys(subjectsData).length > 0 && (
                  <Button variant="danger" size="sm" icon={<Icons.Trash />} onClick={() => {
                    if (window.confirm("Clear ALL subjects data?")) {
                      setSubjectsData({});
                      setSubjCourse("");
                      setSubjSemester("");
                      setUploadStatus({ type: "success", msg: "Cleared all subjects data." });
                      setTimeout(() => setUploadStatus(null), 4000);
                    }
                  }}>Clear Subjects</Button>
                )}
              </div>
            </div>

            {uploadStatus && (
              <div style={{
                padding: "12px 20px", borderRadius: 12, marginBottom: 20, display: "flex", alignItems: "center", gap: 10,
                background: uploadStatus.type === "success" ? COLORS.success + "18" : COLORS.dangerLight,
                border: `1px solid ${uploadStatus.type === "success" ? COLORS.success + "44" : COLORS.danger + "44"}`,
                color: uploadStatus.type === "success" ? COLORS.success : COLORS.danger,
              }}>
                {uploadStatus.type === "success" ? <Icons.Check /> : <Icons.Alert />}
                <span style={{ fontSize: 13, fontWeight: 500 }}>{uploadStatus.msg}</span>
              </div>
            )}

            {/* Empty state */}
            {Object.keys(subjectsData).length === 0 && (
              <div style={{
                background: COLORS.card, borderRadius: 16, padding: 48, border: `2px dashed ${COLORS.border}`,
                textAlign: "center", cursor: "pointer", transition: "all 0.3s",
              }} onClick={() => subjectsFileRef.current?.click()}>
                <div style={{ color: COLORS.accent, marginBottom: 16 }}>
                  <svg width="48" height="48" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.5"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z" /><polyline points="14 2 14 8 20 8" /><line x1="12" y1="18" x2="12" y2="12" /><line x1="9" y1="15" x2="15" y2="15" /></svg>
                </div>
                <div style={{ color: COLORS.white, fontWeight: 600, fontSize: 16, marginBottom: 6 }}>No subjects imported yet</div>
                <div style={{ color: COLORS.textDim, fontSize: 13, maxWidth: 400, margin: "0 auto" }}>
                  Click here or use the "Import JSON" button to upload your subjects export file.
                  The file should contain subjects organized by Course, Batch, and Semester.
                </div>
              </div>
            )}

            {/* Browse subjects */}
            {Object.keys(subjectsData).length > 0 && (() => {
              const courseKeys = Object.keys(subjectsData).sort();
              const activeCourse = subjCourse || courseKeys[0] || "";
              const semesters = activeCourse && subjectsData[activeCourse] ? Object.keys(subjectsData[activeCourse]).sort((a, b) => {
                const na = parseInt(a.replace(/\D/g, "")) || 0;
                const nb = parseInt(b.replace(/\D/g, "")) || 0;
                return na - nb;
              }) : [];
              const activeSem = subjSemester && semesters.includes(subjSemester) ? subjSemester : (semesters[0] || "");
              const currentSubjects = (activeCourse && activeSem && subjectsData[activeCourse]?.[activeSem]) || [];
              const totalCredits = currentSubjects.reduce((s, sub) => s + sub.lectureCredits + sub.labCredits, 0);
              const totalHours = currentSubjects.reduce((s, sub) => s + (sub.totalWeeklyHours || 0), 0);
              const labCount = currentSubjects.filter(s => s.hasPractical).length;

              return (
                <div>
                  {/* Stats row */}
                  <div style={{ display: "flex", gap: 16, marginBottom: 20, flexWrap: "wrap" }}>
                    <StatCard label="Course-Batches" value={courseKeys.length} icon={<Icons.Dashboard />} color={COLORS.accent} sub="Imported groups" />
                    <StatCard label="Subjects" value={currentSubjects.length} icon={<Icons.Edit />} color={COLORS.success} sub={`${activeCourse} / ${activeSem}`} />
                    <StatCard label="Total Credits" value={totalCredits} icon={<Icons.Analytics />} color={COLORS.warning} sub={`${labCount} with lab`} />
                    <StatCard label="Weekly Hours" value={totalHours} icon={<Icons.Analytics />} color="#00C9DB" sub="For selected semester" />
                  </div>

                  {/* Course selector */}
                  <div style={{
                    background: COLORS.card, borderRadius: 14, padding: 20, border: `1px solid ${COLORS.border}`, marginBottom: 16,
                  }}>
                    <div style={{ color: COLORS.textMuted, fontSize: 11, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.8, marginBottom: 10 }}>Course & Batch</div>
                    <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                      {courseKeys.map(k => (
                        <button key={k} onClick={() => { setSubjCourse(k); setSubjSemester(""); setEditingSubjIdx(null); }}
                          style={{
                            padding: "8px 18px", borderRadius: 10, border: "none", cursor: "pointer",
                            background: activeCourse === k ? COLORS.accent : COLORS.bg,
                            color: activeCourse === k ? "#fff" : COLORS.textDim,
                            fontSize: 13, fontWeight: 600, transition: "all 0.2s",
                          }}>{k}</button>
                      ))}
                    </div>
                  </div>

                  {/* Semester selector */}
                  {semesters.length > 0 && (
                    <div style={{
                      background: COLORS.card, borderRadius: 14, padding: 20, border: `1px solid ${COLORS.border}`, marginBottom: 20,
                    }}>
                      <div style={{ color: COLORS.textMuted, fontSize: 11, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.8, marginBottom: 10 }}>Semester</div>
                      <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                        {semesters.map(s => (
                          <button key={s} onClick={() => { setSubjSemester(s); setEditingSubjIdx(null); }}
                            style={{
                              padding: "8px 18px", borderRadius: 10, border: "none", cursor: "pointer",
                              background: activeSem === s ? COLORS.accentLight : COLORS.bg,
                              color: activeSem === s ? "#fff" : COLORS.textDim,
                              fontSize: 13, fontWeight: 600, transition: "all 0.2s",
                            }}>{s}</button>
                        ))}
                      </div>
                    </div>
                  )}

                  {/* Subjects table */}
                  {currentSubjects.length > 0 && (
                    <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}` }}>
                      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 16 }}>
                        <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: 0 }}>
                          {activeCourse} — {activeSem}
                          <span style={{ color: COLORS.textDim, fontWeight: 400, fontSize: 12, marginLeft: 10 }}>{currentSubjects.length} subjects</span>
                        </h3>
                      </div>
                      <div style={{ overflowX: "auto" }}>
                        <table style={{ width: "100%", borderCollapse: "collapse" }}>
                          <thead>
                            <tr>
                              {["#", "Code", "Subject Name", "Lecture Cr", "Lab Cr", "Lab?", "Weekly Hrs", "Actions"].map(h => (
                                <th key={h} style={{
                                  padding: "10px 14px", textAlign: "left", color: COLORS.textMuted, fontSize: 11,
                                  fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.8,
                                  borderBottom: `1px solid ${COLORS.border}`, whiteSpace: "nowrap",
                                }}>{h}</th>
                              ))}
                            </tr>
                          </thead>
                          <tbody>
                            {currentSubjects.map((sub, idx) => (
                              <tr key={sub.code || idx} style={{ borderBottom: `1px solid ${COLORS.border}22` }}>
                                <td style={{ padding: "10px 14px", color: COLORS.textDim, fontSize: 12, fontFamily: "'JetBrains Mono', monospace" }}>{idx + 1}</td>
                                <td style={{ padding: "10px 14px" }}>
                                  <span style={{ color: COLORS.accent, fontFamily: "'JetBrains Mono', monospace", fontSize: 12, fontWeight: 600 }}>{sub.code}</span>
                                </td>
                                <td style={{ padding: "10px 14px", minWidth: 200 }}>
                                  {editingSubjIdx === idx ? (
                                    <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
                                      <input
                                        value={editingSubjName}
                                        onChange={e => setEditingSubjName(e.target.value)}
                                        autoFocus
                                        onKeyDown={e => {
                                          if (e.key === "Enter" && editingSubjName.trim()) {
                                            setSubjectsData(prev => {
                                              const copy = JSON.parse(JSON.stringify(prev));
                                              copy[activeCourse][activeSem][idx].name = editingSubjName.trim();
                                              return copy;
                                            });
                                            setEditingSubjIdx(null);
                                          } else if (e.key === "Escape") {
                                            setEditingSubjIdx(null);
                                          }
                                        }}
                                        style={{
                                          padding: "5px 10px", background: COLORS.bg, border: `1px solid ${COLORS.accent}`,
                                          borderRadius: 6, color: COLORS.white, fontSize: 13, flex: 1, outline: "none",
                                        }}
                                      />
                                      <button onClick={() => {
                                        if (editingSubjName.trim()) {
                                          setSubjectsData(prev => {
                                            const copy = JSON.parse(JSON.stringify(prev));
                                            copy[activeCourse][activeSem][idx].name = editingSubjName.trim();
                                            return copy;
                                          });
                                          setEditingSubjIdx(null);
                                        }
                                      }} style={{ background: COLORS.success + "22", border: "none", borderRadius: 6, padding: "4px 8px", cursor: "pointer", color: COLORS.success }}>
                                        <Icons.Check />
                                      </button>
                                      <button onClick={() => setEditingSubjIdx(null)} style={{ background: COLORS.dangerLight, border: "none", borderRadius: 6, padding: "4px 8px", cursor: "pointer", color: COLORS.danger }}>
                                        <Icons.Close />
                                      </button>
                                    </div>
                                  ) : (
                                    <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                                      <span style={{ color: COLORS.white, fontSize: 13, fontWeight: 500 }}>{sub.name}</span>
                                      {sub.hasPractical && (
                                        <span style={{ fontSize: 10, color: COLORS.warning, background: COLORS.warning + "18", padding: "1px 6px", borderRadius: 4, fontWeight: 600 }}>+ Lab</span>
                                      )}
                                    </div>
                                  )}
                                </td>
                                <td style={{ padding: "10px 14px", color: COLORS.text, fontSize: 13, fontWeight: 600, textAlign: "center" }}>{sub.lectureCredits}</td>
                                <td style={{ padding: "10px 14px", color: sub.labCredits > 0 ? COLORS.warning : COLORS.textDim, fontSize: 13, fontWeight: 600, textAlign: "center" }}>{sub.labCredits}</td>
                                <td style={{ padding: "10px 14px", textAlign: "center" }}>
                                  {sub.hasPractical ? (
                                    <span style={{ color: COLORS.success, fontWeight: 700, fontSize: 12 }}>✓</span>
                                  ) : (
                                    <span style={{ color: COLORS.textDim, fontSize: 12 }}>—</span>
                                  )}
                                </td>
                                <td style={{ padding: "10px 14px", color: COLORS.text, fontSize: 13, fontWeight: 600, textAlign: "center" }}>{sub.totalWeeklyHours || "—"}</td>
                                <td style={{ padding: "10px 14px" }}>
                                  <div style={{ display: "flex", gap: 6 }}>
                                    <button onClick={() => { setEditingSubjIdx(idx); setEditingSubjName(sub.name); }}
                                      style={{ background: COLORS.accent + "18", border: "none", borderRadius: 6, padding: "5px 8px", cursor: "pointer", color: COLORS.accent }}
                                      title="Edit name">
                                      <Icons.Edit />
                                    </button>
                                    <button onClick={() => {
                                      if (window.confirm(`Delete "${sub.name}" (${sub.code})?`)) {
                                        setSubjectsData(prev => {
                                          const copy = JSON.parse(JSON.stringify(prev));
                                          copy[activeCourse][activeSem].splice(idx, 1);
                                          if (copy[activeCourse][activeSem].length === 0) delete copy[activeCourse][activeSem];
                                          if (Object.keys(copy[activeCourse] || {}).length === 0) delete copy[activeCourse];
                                          return copy;
                                        });
                                        setEditingSubjIdx(null);
                                      }
                                    }} style={{ background: COLORS.dangerLight, border: "none", borderRadius: 6, padding: "5px 8px", cursor: "pointer", color: COLORS.danger }}
                                      title="Delete subject">
                                      <Icons.Trash />
                                    </button>
                                  </div>
                                </td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>

                      {/* Theory + Lab variants preview */}
                      <div style={{ marginTop: 20, padding: 16, background: COLORS.bg, borderRadius: 12, border: `1px solid ${COLORS.border}` }}>
                        <div style={{ color: COLORS.textMuted, fontSize: 11, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.8, marginBottom: 10 }}>
                          Attendance Matching Names (Theory + Lab Variants)
                        </div>
                        <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                          {currentSubjects.flatMap(s => {
                            const items = [{ name: s.name, type: "theory" }];
                            if (s.hasPractical) items.push({ name: s.name + " Lab", type: "lab" });
                            return items;
                          }).map((item, i) => (
                            <span key={i} style={{
                              padding: "4px 12px", borderRadius: 8, fontSize: 12, fontWeight: 500,
                              background: item.type === "theory" ? COLORS.accent + "18" : COLORS.warning + "18",
                              color: item.type === "theory" ? COLORS.accent : COLORS.warning,
                              border: `1px solid ${item.type === "theory" ? COLORS.accent + "33" : COLORS.warning + "33"}`,
                            }}>{item.name}</span>
                          ))}
                        </div>
                      </div>

                      {/* ─── Subject Mapping Comparison ─── */}
                      {(() => {
                        // Parse activeCourse "BTECH 2024" → program + batch
                        const parts = activeCourse.split(" ");
                        const courseProgram = parts.slice(0, -1).join(" ");
                        const courseBatch = parts[parts.length - 1];
                        // Normalize semester key → attendance term format
                        // subjectsData key: "Sem 1", attendance term: "Semester 1" or "1" etc.
                        const semNum = activeSem.replace(/\D/g, "");

                        // JSON subjects (theory + lab variants)
                        const jsonSubjects = currentSubjects.flatMap(s => {
                          const items = [{ name: s.name, code: s.code, type: "theory", lectureCredits: s.lectureCredits, labCredits: s.labCredits }];
                          if (s.hasPractical) items.push({ name: s.name + " Lab", code: s.code, type: "lab", lectureCredits: 0, labCredits: s.labCredits });
                          return items;
                        });
                        const jsonNameSet = new Set(jsonSubjects.map(s => s.name.trim().toLowerCase()));

                        // Attendance subjects for this program/batch/semester
                        const attSubjects = [...new Set(
                          attendance
                            .filter(a => {
                              if (a.program !== courseProgram) return false;
                              if (String(a.batch) !== String(courseBatch)) return false;
                              // Match term/semester loosely
                              const aTerm = (a.term || "").replace(/\D/g, "");
                              return aTerm === semNum;
                            })
                            .map(a => a.subject)
                        )].sort();
                        const attNameSet = new Set(attSubjects.map(s => s.trim().toLowerCase()));

                        // MST subjects for this program/batch/semester
                        const mstSubjects = [...new Set(
                          mstData
                            .filter(m => {
                              if (m.course !== courseProgram) return false;
                              if (String(m.batch) !== String(courseBatch)) return false;
                              const mSem = (m.semester || "").replace(/\D/g, "");
                              return mSem === semNum;
                            })
                            .map(m => m.subject)
                        )].sort();
                        const mstNameSet = new Set(mstSubjects.map(s => s.trim().toLowerCase()));

                        // Compute comparison
                        const matched = jsonSubjects.filter(s => attNameSet.has(s.name.trim().toLowerCase()) || mstNameSet.has(s.name.trim().toLowerCase()));
                        const jsonOnly = jsonSubjects.filter(s => !attNameSet.has(s.name.trim().toLowerCase()) && !mstNameSet.has(s.name.trim().toLowerCase()));
                        const attOnly = attSubjects.filter(s => !jsonNameSet.has(s.trim().toLowerCase()));
                        const mstOnly = mstSubjects.filter(s => !jsonNameSet.has(s.trim().toLowerCase()) && !attNameSet.has(s.trim().toLowerCase()));

                        const hasAnyData = attSubjects.length > 0 || mstSubjects.length > 0;

                        return (
                          <div style={{ marginTop: 20, padding: 20, background: COLORS.bg, borderRadius: 14, border: `1px solid ${COLORS.border}` }}>
                            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 16 }}>
                              <div>
                                <div style={{ color: COLORS.white, fontSize: 14, fontWeight: 700 }}>📊 Subject Mapping Comparison</div>
                                <div style={{ color: COLORS.textDim, fontSize: 11, marginTop: 2 }}>
                                  JSON Subjects vs Attendance & Result Data — {courseProgram} {courseBatch} / {activeSem}
                                </div>
                              </div>
                              <div style={{ display: "flex", gap: 12 }}>
                                <span style={{ fontSize: 11, color: COLORS.success, fontWeight: 600 }}>✅ {matched.length} matched</span>
                                <span style={{ fontSize: 11, color: COLORS.warning, fontWeight: 600 }}>⚠️ {attOnly.length + mstOnly.length} data-only</span>
                                <span style={{ fontSize: 11, color: COLORS.textDim, fontWeight: 600 }}>📋 {jsonOnly.length} JSON-only</span>
                              </div>
                            </div>

                            {!hasAnyData ? (
                              <div style={{ padding: 20, textAlign: "center", color: COLORS.textDim, fontSize: 12 }}>
                                No attendance or result data found for {courseProgram} {courseBatch} / {activeSem}.<br />
                                Upload attendance or result data to see the comparison.
                              </div>
                            ) : (
                              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
                                {/* Left — JSON Subjects */}
                                <div>
                                  <div style={{ color: COLORS.accent, fontSize: 11, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.8, marginBottom: 10 }}>
                                    📋 JSON Subjects ({jsonSubjects.length})
                                  </div>
                                  <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
                                    {jsonSubjects.map((s, i) => {
                                      const inAtt = attNameSet.has(s.name.trim().toLowerCase());
                                      const inMst = mstNameSet.has(s.name.trim().toLowerCase());
                                      const isMatched = inAtt || inMst;
                                      return (
                                        <div key={i} style={{
                                          padding: "8px 12px", borderRadius: 10,
                                          background: isMatched ? COLORS.success + "0A" : COLORS.card,
                                          border: `1px solid ${isMatched ? COLORS.success + "33" : COLORS.border}`,
                                          display: "flex", alignItems: "center", gap: 8,
                                        }}>
                                          <span style={{ fontSize: 12, minWidth: 18 }}>{isMatched ? "✅" : "📋"}</span>
                                          <div style={{ flex: 1, minWidth: 0 }}>
                                            <div style={{ color: COLORS.white, fontSize: 12, fontWeight: 500 }}>{s.name}</div>
                                            <div style={{ color: COLORS.textDim, fontSize: 10, display: "flex", gap: 8, marginTop: 2 }}>
                                              <span style={{ fontFamily: "'JetBrains Mono', monospace" }}>{s.code}</span>
                                              {s.type === "theory" && <span>L:{s.lectureCredits} P:{s.labCredits}</span>}
                                              {s.type === "lab" && <span style={{ color: COLORS.warning }}>Lab variant</span>}
                                            </div>
                                          </div>
                                          <div style={{ display: "flex", gap: 4 }}>
                                            {inAtt && <span style={{ fontSize: 8, padding: "2px 6px", borderRadius: 4, background: COLORS.success + "18", color: COLORS.success, fontWeight: 700 }}>ATT</span>}
                                            {inMst && <span style={{ fontSize: 8, padding: "2px 6px", borderRadius: 4, background: COLORS.accent + "18", color: COLORS.accent, fontWeight: 700 }}>MST</span>}
                                          </div>
                                        </div>
                                      );
                                    })}
                                  </div>
                                </div>

                                {/* Right — Attendance & MST Subjects */}
                                <div>
                                  <div style={{ color: COLORS.success, fontSize: 11, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.8, marginBottom: 10 }}>
                                    📂 Data Subjects ({new Set([...attSubjects, ...mstSubjects]).size})
                                  </div>
                                  <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
                                    {[...new Set([...attSubjects, ...mstSubjects])].sort().map((subj, i) => {
                                      const inJson = jsonNameSet.has(subj.trim().toLowerCase());
                                      const inAtt = attSubjects.includes(subj);
                                      const inMst = mstSubjects.includes(subj);
                                      return (
                                        <div key={i} style={{
                                          padding: "8px 12px", borderRadius: 10,
                                          background: inJson ? COLORS.success + "0A" : COLORS.warning + "0A",
                                          border: `1px solid ${inJson ? COLORS.success + "33" : COLORS.warning + "33"}`,
                                          display: "flex", alignItems: "center", gap: 8,
                                        }}>
                                          <span style={{ fontSize: 12, minWidth: 18 }}>{inJson ? "✅" : "⚠️"}</span>
                                          <div style={{ flex: 1, minWidth: 0 }}>
                                            <div style={{ color: COLORS.white, fontSize: 12, fontWeight: 500 }}>{subj}</div>
                                            {!inJson && (
                                              <div style={{ color: COLORS.warning, fontSize: 10, marginTop: 2 }}>Not in JSON subjects — may need mapping</div>
                                            )}
                                          </div>
                                          <div style={{ display: "flex", gap: 4 }}>
                                            {inAtt && <span style={{ fontSize: 8, padding: "2px 6px", borderRadius: 4, background: COLORS.success + "18", color: COLORS.success, fontWeight: 700 }}>ATT</span>}
                                            {inMst && <span style={{ fontSize: 8, padding: "2px 6px", borderRadius: 4, background: COLORS.accent + "18", color: COLORS.accent, fontWeight: 700 }}>MST</span>}
                                          </div>
                                        </div>
                                      );
                                    })}
                                  </div>
                                </div>
                              </div>
                            )}
                          </div>
                        );
                      })()}
                    </div>
                  )}
                </div>
              );
            })()}
          </div>
        )}

        {/* ─── ATTENDANCE TAB ─── */}
        {
          activeTab === "attendance" && (
            <div>
              <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 24 }}>
                <div>
                  <h1 style={{ color: COLORS.white, fontSize: 26, fontWeight: 700, margin: 0 }}>Attendance</h1>
                  <p style={{ color: COLORS.textMuted, fontSize: 14, margin: "4px 0 0" }}>Upload, view & manage attendance records</p>
                </div>
                <div style={{ display: "flex", gap: 10 }}>
                  <Button variant="secondary" icon={<Icons.Download />} onClick={downloadTemplate} size="sm">Template</Button>
                  <Button variant="secondary" icon={<Icons.Download />} onClick={exportData} size="sm">Export</Button>
                  <Button variant="primary" size="sm" onClick={() => setShowBulkEmail(true)}>✉ Email Reports</Button>
                  <Button variant="secondary" icon={<Icons.Print />} size="sm"
                    onClick={() => printContent("attendance-print", "Attendance Report")}>Print</Button>
                </div>
              </div>

              {/* Upload Section */}
              <div style={{
                background: COLORS.card, borderRadius: 16, padding: 28, border: `2px dashed ${COLORS.border}`,
                marginBottom: 24, textAlign: "center", cursor: "pointer", transition: "all 0.3s",
              }} onClick={() => fileRef.current?.click()}
                onDragOver={e => { e.preventDefault(); e.currentTarget.style.borderColor = COLORS.accent; }}
                onDragLeave={e => { e.currentTarget.style.borderColor = COLORS.border; }}
                onDrop={e => {
                  e.preventDefault(); e.currentTarget.style.borderColor = COLORS.border;
                  const file = e.dataTransfer.files[0];
                  if (file) { const dt = new DataTransfer(); dt.items.add(file); fileRef.current.files = dt.files; handleFileUpload({ target: { files: [file], value: "" } }); }
                }}>
                <input ref={fileRef} type="file" accept=".xlsx,.xls,.csv" onChange={handleFileUpload} style={{ display: "none" }} />
                <div style={{ color: COLORS.accent, marginBottom: 12 }}>
                  <svg width="40" height="40" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.5"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4" /><polyline points="17 8 12 3 7 8" /><line x1="12" y1="3" x2="12" y2="15" /></svg>
                </div>
                <div style={{ color: COLORS.white, fontWeight: 600, fontSize: 15, marginBottom: 6 }}>Drop your Excel file here or click to browse</div>
                <div style={{ color: COLORS.textDim, fontSize: 13 }}>
                  Expected columns: Student Name, Program, Batch, Subject, Term, Attendance %age
                </div>
              </div>

              {uploadStatus && (
                <div style={{
                  padding: "12px 20px", borderRadius: 12, marginBottom: 20, display: "flex", alignItems: "center", gap: 10,
                  background: uploadStatus.type === "success" ? COLORS.success + "18" : COLORS.dangerLight,
                  border: `1px solid ${uploadStatus.type === "success" ? COLORS.success + "44" : COLORS.danger + "44"}`,
                  color: uploadStatus.type === "success" ? COLORS.success : COLORS.danger,
                }}>
                  {uploadStatus.type === "success" ? <Icons.Check /> : <Icons.Alert />}
                  <span style={{ fontSize: 13, fontWeight: 500 }}>{uploadStatus.msg}</span>
                </div>
              )}

              {/* Manage Data — cascading deletion */}
              {attendance.length > 0 && (() => {
                const delCourses = [...new Set(attendance.map(a => a.program))].sort();
                const delBatches = delCourse ? [...new Set(attendance.filter(a => a.program === delCourse).map(a => a.batch))].sort() : [];
                const delSems = (delCourse && delBatch) ? [...new Set(attendance.filter(a => a.program === delCourse && a.batch === delBatch).map(a => a.term).filter(Boolean))].sort() : [];
                const delStudents = (delCourse && delBatch && delSem) ? [...new Set(attendance.filter(a => a.program === delCourse && a.batch === delBatch && a.term === delSem).map(a => a.studentName))].sort() : [];
                const matchCount = attendance.filter(a => a.program === delCourse && a.batch === delBatch && a.term === delSem).length;
                const stuCount = delStudent ? attendance.filter(a => a.program === delCourse && a.batch === delBatch && a.term === delSem && a.studentName === delStudent).length : 0;
                const selStyle = { padding: "7px 12px", borderRadius: 8, border: `1px solid ${COLORS.border}`, background: COLORS.bg, color: COLORS.white, fontSize: 12, fontWeight: 600, cursor: "pointer", outline: "none", minWidth: 140 };
                return (
                  <div style={{ background: COLORS.card, borderRadius: 14, padding: 20, border: `1px solid ${COLORS.border}`, marginBottom: 20 }}>
                    <h3 style={{ color: COLORS.white, fontSize: 14, fontWeight: 600, margin: "0 0 14px", display: "flex", alignItems: "center", gap: 8 }}>🗑️ Manage Attendance Data</h3>
                    <div className="sh-filter-row" style={{ gap: 12 }}>
                      {/* Step 1: Course */}
                      <div>
                        <div style={{ color: COLORS.textMuted, fontSize: 9, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.8, marginBottom: 4 }}>1. Course</div>
                        <select value={delCourse} onChange={e => { setDelCourse(e.target.value); setDelBatch(""); setDelSem(""); setDelStudent(""); }} style={selStyle}>
                          <option value="">Select Course</option>
                          {delCourses.map(c => <option key={c} value={c}>{c}</option>)}
                        </select>
                      </div>
                      {/* Step 2: Batch */}
                      {delCourse && <div>
                        <div style={{ color: COLORS.textMuted, fontSize: 9, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.8, marginBottom: 4 }}>2. Batch</div>
                        <select value={delBatch} onChange={e => { setDelBatch(e.target.value); setDelSem(""); setDelStudent(""); }} style={selStyle}>
                          <option value="">Select Batch</option>
                          {delBatches.map(b => <option key={b} value={b}>{b}</option>)}
                        </select>
                      </div>}
                      {/* Step 3: Semester */}
                      {delCourse && delBatch && <div>
                        <div style={{ color: COLORS.textMuted, fontSize: 9, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.8, marginBottom: 4 }}>3. Semester</div>
                        <select value={delSem} onChange={e => { setDelSem(e.target.value); setDelStudent(""); }} style={selStyle}>
                          <option value="">Select Semester</option>
                          {delSems.map(s => <option key={s} value={s}>Sem {s}</option>)}
                        </select>
                      </div>}
                      {/* Step 4: Student (optional) */}
                      {delCourse && delBatch && delSem && <div>
                        <div style={{ color: COLORS.textMuted, fontSize: 9, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.8, marginBottom: 4 }}>4. Student <span style={{ fontWeight: 400, color: COLORS.textDim }}>(optional)</span></div>
                        <select value={delStudent} onChange={e => setDelStudent(e.target.value)} style={selStyle}>
                          <option value="">All Students</option>
                          {delStudents.map(n => <option key={n} value={n}>{n}</option>)}
                        </select>
                      </div>}
                      {/* Delete actions */}
                      {delCourse && delBatch && delSem && <div style={{ display: "flex", gap: 8, alignItems: "flex-end", marginLeft: "auto" }}>
                        {!delStudent && <Button variant="danger" size="sm" onClick={() => {
                          if (window.confirm(`Delete all ${matchCount} records for ${delCourse} > ${delBatch} > Sem ${delSem}?`)) {
                            setAttendance(prev => prev.filter(a => !(a.program === delCourse && a.batch === delBatch && a.term === delSem)));
                            setDelSem(""); setDelStudent("");
                            setUploadStatus({ type: "success", msg: `Deleted ${matchCount} records (${delCourse} / ${delBatch} / Sem ${delSem})` });
                            setTimeout(() => setUploadStatus(null), 4000);
                          }
                        }}>Delete Semester ({matchCount})</Button>}
                        {delStudent && <Button variant="danger" size="sm" onClick={() => {
                          if (window.confirm(`Delete ${stuCount} records for "${delStudent}" in ${delCourse} > ${delBatch} > Sem ${delSem}?`)) {
                            setAttendance(prev => prev.filter(a => !(a.program === delCourse && a.batch === delBatch && a.term === delSem && a.studentName === delStudent)));
                            setDelStudent("");
                            setUploadStatus({ type: "success", msg: `Deleted ${stuCount} records for ${delStudent}` });
                            setTimeout(() => setUploadStatus(null), 4000);
                          }
                        }}>Delete Student ({stuCount})</Button>}
                      </div>}
                    </div>
                  </div>
                );
              })()}

              {/* Filters */}
              <div style={{
                display: "flex", gap: 12, marginBottom: 20, flexWrap: "wrap", alignItems: "center",
                background: COLORS.card, padding: "16px 20px", borderRadius: 14, border: `1px solid ${COLORS.border}`,
              }}>
                <span style={{ color: COLORS.textDim, fontSize: 12 }}><Icons.Filter /></span>
                <select value={filterProgram} onChange={e => setFilterProgram(e.target.value)} style={{
                  padding: "8px 12px", background: COLORS.bg, border: `1px solid ${COLORS.border}`,
                  borderRadius: 8, color: COLORS.text, fontSize: 13, cursor: "pointer",
                }}>
                  <option value="All">All Programs</option>
                  {PROGRAMS.map(p => <option key={p} value={p}>{p}</option>)}
                </select>
                <select value={filterBatch} onChange={e => setFilterBatch(e.target.value)} style={{
                  padding: "8px 12px", background: COLORS.bg, border: `1px solid ${COLORS.border}`,
                  borderRadius: 8, color: COLORS.text, fontSize: 13, cursor: "pointer",
                }}>
                  <option value="All">All Batches</option>
                  {BATCHES.map(b => <option key={b} value={b}>{b}</option>)}
                </select>
                <select value={filterSubject} onChange={e => setFilterSubject(e.target.value)} style={{
                  padding: "8px 12px", background: COLORS.bg, border: `1px solid ${COLORS.border}`,
                  borderRadius: 8, color: COLORS.text, fontSize: 13, cursor: "pointer",
                }}>
                  <option value="All">All Subjects</option>
                  {subjects.map(s => <option key={s} value={s}>{s}</option>)}
                </select>
                <select value={filterTerm} onChange={e => setFilterTerm(e.target.value)} style={{
                  padding: "8px 12px", background: COLORS.bg, border: `1px solid ${COLORS.border}`,
                  borderRadius: 8, color: COLORS.text, fontSize: 13, cursor: "pointer",
                }}>
                  <option value="All">All Terms</option>
                  {terms.map(t => <option key={t} value={t}>{t}</option>)}
                </select>
                <div style={{ position: "relative", flex: 1, minWidth: 180 }}>
                  <span style={{ position: "absolute", left: 10, top: "50%", transform: "translateY(-50%)", color: COLORS.textDim }}><Icons.Search /></span>
                  <input placeholder="Search by name..." value={searchQuery} onChange={e => setSearchQuery(e.target.value)} style={{
                    width: "100%", padding: "8px 12px 8px 36px", background: COLORS.bg, border: `1px solid ${COLORS.border}`,
                    borderRadius: 8, color: COLORS.text, fontSize: 13, outline: "none", boxSizing: "border-box",
                  }} />
                </div>
              </div>

              <div id="attendance-print" style={{ background: COLORS.card, borderRadius: 16, border: `1px solid ${COLORS.border}`, overflow: "hidden" }}>
                <table style={{ width: "100%", borderCollapse: "collapse" }}>
                  <thead>
                    <tr>{["Student", "Program", "Batch", "Subject", "Term", "Attendance", "Actions"].map(h => (
                      <th key={h} style={{
                        padding: "14px 16px", textAlign: "left", color: COLORS.textMuted, fontSize: 11,
                        fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.8,
                        borderBottom: `1px solid ${COLORS.border}`, background: COLORS.cardAlt,
                      }}>{h}</th>
                    ))}</tr>
                  </thead>
                  <tbody>
                    {(() => {
                      // Build reference→index map once
                      const idxMap = new Map();
                      attendance.forEach((rec, idx) => idxMap.set(rec, idx));
                      return filteredAttendance.map((a, i) => {
                        const globalIdx = idxMap.get(a);
                        return (
                          <tr key={i} style={{
                            borderBottom: `1px solid ${COLORS.border}22`,
                            background: a.attendance < thresholdPct ? COLORS.dangerLight : (i % 2 === 0 ? "transparent" : COLORS.bg + "33"),
                          }}>
                            <td style={{ padding: "11px 16px", fontWeight: 500, color: COLORS.white, fontSize: 13 }}>
                              {editingAttIdx === globalIdx ? (
                                <input value={editingAttName} onChange={e => setEditingAttName(e.target.value)}
                                  onKeyDown={e => {
                                    if (e.key === "Enter" && editingAttName.trim()) {
                                      setAttendance(prev => prev.map((rec, ri) => ri === globalIdx ? { ...rec, studentName: editingAttName.trim() } : rec));
                                      setEditingAttIdx(null);
                                    } else if (e.key === "Escape") setEditingAttIdx(null);
                                  }}
                                  autoFocus
                                  style={{
                                    padding: "4px 8px", background: COLORS.bg, border: `1px solid ${COLORS.accent}`,
                                    borderRadius: 6, color: COLORS.white, fontSize: 13, outline: "none", width: "100%", boxSizing: "border-box",
                                  }} />
                              ) : a.studentName}
                            </td>
                            <td style={{ padding: "11px 16px" }}><Badge text={a.program} color={COLORS.chartColors[PROGRAMS.indexOf(a.program)] || COLORS.accent} /></td>
                            <td style={{ padding: "11px 16px", color: COLORS.textMuted, fontSize: 13 }}>{a.batch}</td>
                            <td style={{ padding: "11px 16px", color: COLORS.textMuted, fontSize: 13 }}>{a.subject}</td>
                            <td style={{ padding: "11px 16px", color: COLORS.textMuted, fontSize: 13 }}>{a.term}</td>
                            <td style={{ padding: "11px 16px" }}>
                              <span style={{
                                fontWeight: 700, fontFamily: "'JetBrains Mono', monospace", fontSize: 13,
                                color: a.attendance < thresholdPct ? COLORS.danger : COLORS.success,
                                background: a.attendance < thresholdPct ? COLORS.danger + "22" : COLORS.success + "18",
                                padding: "3px 10px", borderRadius: 8,
                              }}>{a.attendance}%</span>
                            </td>
                            <td style={{ padding: "11px 16px" }}>
                              <div style={{ display: "flex", gap: 4 }}>
                                {editingAttIdx === globalIdx ? (
                                  <>
                                    <button onClick={() => {
                                      if (editingAttName.trim()) {
                                        setAttendance(prev => prev.map((rec, ri) => ri === globalIdx ? { ...rec, studentName: editingAttName.trim() } : rec));
                                        setEditingAttIdx(null);
                                      }
                                    }} title="Save" style={{
                                      background: COLORS.success + "18", border: "none", borderRadius: 6, padding: "4px 8px",
                                      cursor: "pointer", color: COLORS.success, fontSize: 11, fontWeight: 600,
                                    }}>✓</button>
                                    <button onClick={() => setEditingAttIdx(null)} title="Cancel" style={{
                                      background: COLORS.dangerLight, border: "none", borderRadius: 6, padding: "4px 8px",
                                      cursor: "pointer", color: COLORS.danger, fontSize: 11, fontWeight: 600,
                                    }}>✕</button>
                                  </>
                                ) : (
                                  <button onClick={() => { setEditingAttIdx(globalIdx); setEditingAttName(a.studentName); }} title="Edit Name" style={{
                                    background: COLORS.warning + "18", border: "none", borderRadius: 6, padding: "4px 6px",
                                    cursor: "pointer", color: COLORS.warning, display: "flex", alignItems: "center",
                                  }}><Icons.Edit /></button>
                                )}
                                <button onClick={() => setAttendance(prev => prev.filter((_, ri) => ri !== globalIdx))} title="Delete" style={{
                                  background: COLORS.dangerLight, border: "none", borderRadius: 6, padding: "4px 6px",
                                  cursor: "pointer", color: COLORS.danger, display: "flex", alignItems: "center",
                                }}><Icons.Trash /></button>
                              </div>
                            </td>
                          </tr>
                        );
                      });
                    })()}
                  </tbody>
                </table>
                {filteredAttendance.length === 0 && (
                  <div style={{ padding: 40, textAlign: "center", color: COLORS.textDim }}>No records match your filters</div>
                )}
              </div>
            </div>
          )
        }

        {/* ─── MST ANALYSIS TAB ─── */}
        {activeTab === "mst" && (
          <div>
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 24 }}>
              <div>
                <h1 style={{ fontSize: 24, fontWeight: 700, margin: 0, color: COLORS.white }}>Result Analysis</h1>
                <p style={{ color: COLORS.textDim, fontSize: 13, margin: "4px 0 0" }}>MST · CA · End Term · Overall Theory · Final Result</p>
              </div>
              <div style={{ display: "flex", gap: 8 }}>
                <input type="file" ref={mstFileRef} accept=".xlsx,.xls,.csv" onChange={handleMSTUpload} style={{ display: "none" }} />
                <Button size="sm" onClick={() => mstFileRef.current?.click()} icon={<Icons.Upload />}>Upload Result Data</Button>
                <Button size="sm" variant="ghost" onClick={downloadMSTTemplate} icon={<Icons.Download />}>Excel Template</Button>
                <Button size="sm" variant="ghost" onClick={downloadMSTTemplateJSON} icon={<Icons.Download />}>JSON Template</Button>
                {mstData.length > 0 && (
                  <Button size="sm" variant="ghost" onClick={() => setMstData([])} style={{ color: COLORS.danger }}>Clear Data</Button>
                )}
              </div>
            </div>

            {uploadStatus && (
              <div style={{ padding: "10px 16px", borderRadius: 10, marginBottom: 16, fontSize: 13, fontWeight: 500, background: uploadStatus.type === "success" ? COLORS.success + "18" : COLORS.dangerLight, color: uploadStatus.type === "success" ? COLORS.success : COLORS.danger, border: `1px solid ${uploadStatus.type === "success" ? COLORS.success + "33" : COLORS.danger + "33"}` }}>
                {uploadStatus.msg}
              </div>
            )}

            {mstData.length === 0 ? (
              <div style={{ textAlign: "center", padding: "80px 20px", color: COLORS.textDim }}>
                <div style={{ fontSize: 48, marginBottom: 16 }}>📊</div>
                <h2 style={{ color: COLORS.white, fontSize: 20, fontWeight: 600, margin: "0 0 8px" }}>No Result Data Yet</h2>
                <p style={{ fontSize: 14, maxWidth: 440, margin: "0 auto 20px" }}>Upload an Excel file with: Student ID, Name, Course, Batch, Semester, Subject, MST Marks, CA (Assignments), End Term Marks, Practical Marks</p>
                <div style={{ display: "flex", gap: 12, justifyContent: "center" }}>
                  <Button onClick={() => mstFileRef.current?.click()} icon={<Icons.Upload />}>Upload Excel</Button>
                  <Button variant="ghost" onClick={downloadMSTTemplate} icon={<Icons.Download />}>Excel Template</Button>
                  <Button variant="ghost" onClick={downloadMSTTemplateJSON} icon={<Icons.Download />}>JSON Template</Button>
                </div>
              </div>
            ) : (
              <>
                {/* Course & Batch Filters */}
                <div style={{ display: "flex", gap: 10, flexWrap: "wrap", marginBottom: 20, alignItems: "center" }}>
                  <span style={{ color: COLORS.textMuted, fontSize: 11, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.8 }}>Course:</span>
                  {["All", ...PROGRAMS].map(p => (
                    <button key={p} onClick={() => { setMstCourse(p); if (p !== mstCourse) { setMstBatch("All"); setMstSemester("All"); } }}
                      style={{ padding: "5px 14px", borderRadius: 8, border: "none", cursor: "pointer", background: mstCourse === p ? COLORS.accent : COLORS.card, color: mstCourse === p ? "#fff" : COLORS.textDim, fontSize: 12, fontWeight: 600, transition: "all 0.2s" }}>{p}</button>
                  ))}
                  <span style={{ color: COLORS.textMuted, fontSize: 11, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.8, marginLeft: 12 }}>Batch:</span>
                  {["All", ...new Set(mstData.map(m => m.batch))].map(b => (
                    <button key={b} onClick={() => { setMstBatch(b); setMstSemester("All"); }}
                      style={{ padding: "5px 14px", borderRadius: 8, border: "none", cursor: "pointer", background: mstBatch === b ? COLORS.accentLight : COLORS.card, color: mstBatch === b ? "#fff" : COLORS.textDim, fontSize: 12, fontWeight: 600, transition: "all 0.2s" }}>{b}</button>
                  ))}
                  <span style={{ color: COLORS.textMuted, fontSize: 11, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.8, marginLeft: 12 }}>Semester:</span>
                  {["All", ...new Set(mstData.filter(m => m.semester).map(m => m.semester))].sort().map(s => (
                    <button key={s} onClick={() => setMstSemester(s)}
                      style={{ padding: "5px 14px", borderRadius: 8, border: "none", cursor: "pointer", background: mstSemester === s ? COLORS.warning : COLORS.card, color: mstSemester === s ? "#fff" : COLORS.textDim, fontSize: 12, fontWeight: 600, transition: "all 0.2s" }}>{s === "All" ? "All" : `Sem ${s}`}</button>
                  ))}
                </div>

                {/* Stat Cards */}
                <div className="sh-grid-5" style={{ marginBottom: 20 }}>
                  <StatCard label="Total Records" value={mstOverallStats.count} icon="📋" color={COLORS.accent} sub={`${mstOverallStats.uniqueStudents} students`} />
                  <StatCard label="Avg MST" value={`${mstOverallStats.avgMST}/30`} icon="📝" color={COLORS.chartColors[0]} sub={`${((mstOverallStats.avgMST / 30) * 100).toFixed(0)}%`} />
                  <StatCard label="Avg End Term" value={`${mstOverallStats.avgEndTerm}/50`} icon="📄" color={COLORS.chartColors[3]} sub={`${((mstOverallStats.avgEndTerm / 50) * 100).toFixed(0)}%`} />
                  <StatCard label="Avg Theory" value={`${mstOverallStats.avgTheory}`} icon="📊" color={COLORS.chartColors[1]} sub="MST+CA+ET" />
                  <StatCard label="Avg Final" value={mstOverallStats.avgFinal} icon="🎯" color={COLORS.success} sub="0.7×Theory+0.3×Prac" />
                </div>

                {/* Charts Row 1 — MST Distribution & Course Comparison */}
                <div className="sh-grid-2" style={{ marginBottom: 16 }}>
                  <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}`, cursor: "pointer" }}
                    onClick={() => setEnlargedChart({
                      title: "MST Score Distribution", render: (h) => (
                        <ResponsiveContainer width="100%" height={h}>
                          <BarChart data={mstDistribution}>
                            <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                            <XAxis dataKey="range" stroke={COLORS.textDim} fontSize={12} label={{ value: 'Score Range', position: 'insideBottom', offset: -4, style: { fill: COLORS.textDim, fontSize: 11 } }} />
                            <YAxis stroke={COLORS.textDim} fontSize={12} label={{ value: 'Students', angle: -90, position: 'insideLeft', style: { fill: COLORS.textDim, fontSize: 11 } }} />
                            <Tooltip content={<CustomTooltip />} />
                            <Bar dataKey="count" name="Students" radius={[6, 6, 0, 0]}>
                              {mstDistribution.map((entry, i) => (
                                <Cell key={i} fill={entry.min < 13 ? COLORS.danger : entry.min < 19 ? COLORS.warning : COLORS.success} opacity={0.85} />
                              ))}
                            </Bar>
                          </BarChart>
                        </ResponsiveContainer>
                      )
                    })}>
                    <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: "0 0 4px", display: "flex", alignItems: "center", gap: 8 }}>
                      MST Score Distribution
                      <span style={{ fontSize: 10, color: COLORS.textDim, fontWeight: 400 }}>click to enlarge</span>
                    </h3>
                    <ResponsiveContainer width="100%" height={240}>
                      <BarChart data={mstDistribution}>
                        <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                        <XAxis dataKey="range" stroke={COLORS.textDim} fontSize={11} />
                        <YAxis stroke={COLORS.textDim} fontSize={11} label={{ value: 'Students', angle: -90, position: 'insideLeft', style: { fill: COLORS.textDim, fontSize: 11 } }} />
                        <Tooltip content={<CustomTooltip />} />
                        <Bar dataKey="count" name="Students" radius={[6, 6, 0, 0]}>
                          {mstDistribution.map((entry, i) => (
                            <Cell key={i} fill={entry.min < 13 ? COLORS.danger : entry.min < 19 ? COLORS.warning : COLORS.success} opacity={0.85} />
                          ))}
                        </Bar>
                      </BarChart>
                    </ResponsiveContainer>
                  </div>

                  {/* Course-wise Grouped Bar */}
                  <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}`, cursor: "pointer" }}
                    onClick={() => setEnlargedChart({
                      title: "Course-wise Average Marks", render: (h) => (
                        <ResponsiveContainer width="100%" height={h}>
                          <BarChart data={mstCourseStats}>
                            <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                            <XAxis dataKey="course" stroke={COLORS.textDim} fontSize={12} label={{ value: 'Course', position: 'insideBottom', offset: -4, style: { fill: COLORS.textDim, fontSize: 11 } }} />
                            <YAxis stroke={COLORS.textDim} fontSize={12} label={{ value: 'Avg Marks', angle: -90, position: 'insideLeft', style: { fill: COLORS.textDim, fontSize: 11 } }} />
                            <Tooltip content={<CustomTooltip />} />
                            <Legend wrapperStyle={{ fontSize: 12, color: COLORS.textMuted }} />
                            <Bar dataKey="avgMST" name="MST /30" fill={COLORS.chartColors[0]} radius={[4, 4, 0, 0]} />
                            <Bar dataKey="avgCA" name="CA /20" fill={COLORS.chartColors[1]} radius={[4, 4, 0, 0]} />
                            <Bar dataKey="avgPrac" name="Practical" fill={COLORS.chartColors[2]} radius={[4, 4, 0, 0]} />
                          </BarChart>
                        </ResponsiveContainer>
                      )
                    })}>
                    <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: "0 0 4px", display: "flex", alignItems: "center", gap: 8 }}>
                      Course-wise Average Marks
                      <span style={{ fontSize: 10, color: COLORS.textDim, fontWeight: 400 }}>click to enlarge</span>
                    </h3>
                    <ResponsiveContainer width="100%" height={240}>
                      <BarChart data={mstCourseStats}>
                        <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                        <XAxis dataKey="course" stroke={COLORS.textDim} fontSize={11} />
                        <YAxis stroke={COLORS.textDim} fontSize={11} />
                        <Tooltip content={<CustomTooltip />} />
                        <Legend wrapperStyle={{ fontSize: 11, color: COLORS.textMuted }} />
                        <Bar dataKey="avgMST" name="MST /30" fill={COLORS.chartColors[0]} radius={[4, 4, 0, 0]} />
                        <Bar dataKey="avgCA" name="CA /20" fill={COLORS.chartColors[1]} radius={[4, 4, 0, 0]} />
                        <Bar dataKey="avgPrac" name="Practical" fill={COLORS.chartColors[2]} radius={[4, 4, 0, 0]} />
                      </BarChart>
                    </ResponsiveContainer>
                  </div>
                </div>

                {/* Charts Row 2 — Batch Comparison & Subject-wise Performance */}
                <div className="sh-grid-2" style={{ marginBottom: 16 }}>
                  <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}`, cursor: "pointer" }}
                    onClick={() => setEnlargedChart({
                      title: "Batch-wise Internal Total", render: (h) => (
                        <ResponsiveContainer width="100%" height={h}>
                          <BarChart data={mstBatchStats}>
                            <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                            <XAxis dataKey="batch" stroke={COLORS.textDim} fontSize={12} label={{ value: 'Batch', position: 'insideBottom', offset: -4, style: { fill: COLORS.textDim, fontSize: 11 } }} />
                            <YAxis stroke={COLORS.textDim} fontSize={12} domain={[0, 50]} label={{ value: 'Internal Total /50', angle: -90, position: 'insideLeft', style: { fill: COLORS.textDim, fontSize: 11 } }} />
                            <Tooltip content={<CustomTooltip />} />
                            <Bar dataKey="avgInternal" name="Avg Internal /50" radius={[6, 6, 0, 0]}>
                              {mstBatchStats.map((_, i) => (
                                <Cell key={i} fill={COLORS.chartColors[i % COLORS.chartColors.length]} />
                              ))}
                            </Bar>
                          </BarChart>
                        </ResponsiveContainer>
                      )
                    })}>
                    <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: "0 0 4px", display: "flex", alignItems: "center", gap: 8 }}>
                      Batch-wise Internal Total
                      <span style={{ fontSize: 10, color: COLORS.textDim, fontWeight: 400 }}>click to enlarge</span>
                    </h3>
                    <ResponsiveContainer width="100%" height={240}>
                      <BarChart data={mstBatchStats}>
                        <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                        <XAxis dataKey="batch" stroke={COLORS.textDim} fontSize={11} />
                        <YAxis stroke={COLORS.textDim} fontSize={11} domain={[0, 50]} />
                        <Tooltip content={<CustomTooltip />} />
                        <Bar dataKey="avgInternal" name="Avg Internal /50" radius={[6, 6, 0, 0]}>
                          {mstBatchStats.map((_, i) => (
                            <Cell key={i} fill={COLORS.chartColors[i % COLORS.chartColors.length]} />
                          ))}
                        </Bar>
                      </BarChart>
                    </ResponsiveContainer>
                  </div>

                  {/* Subject-wise horizontal bar */}
                  <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}`, cursor: "pointer" }}
                    onClick={() => setEnlargedChart({
                      title: "Subject-wise Average Internal", render: (h) => (
                        <ResponsiveContainer width="100%" height={h}>
                          <BarChart data={mstSubjectStats} layout="vertical">
                            <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                            <XAxis type="number" domain={[0, 50]} stroke={COLORS.textDim} fontSize={12} label={{ value: 'Internal Total /50', position: 'insideBottom', offset: -4, style: { fill: COLORS.textDim, fontSize: 11 } }} />
                            <YAxis type="category" dataKey="subject" stroke={COLORS.textDim} fontSize={12} width={180} />
                            <Tooltip content={<CustomTooltip />} />
                            <Bar dataKey="avgInternal" name="Avg Internal" radius={[0, 6, 6, 0]}>
                              {mstSubjectStats.map((entry, i) => (
                                <Cell key={i} fill={entry.avgInternal < 20 ? COLORS.danger : COLORS.chartColors[i % COLORS.chartColors.length]} />
                              ))}
                            </Bar>
                          </BarChart>
                        </ResponsiveContainer>
                      )
                    })}>
                    <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: "0 0 4px", display: "flex", alignItems: "center", gap: 8 }}>
                      Subject-wise Performance
                      <span style={{ fontSize: 10, color: COLORS.textDim, fontWeight: 400 }}>click to enlarge</span>
                    </h3>
                    <ResponsiveContainer width="100%" height={Math.max(200, mstSubjectStats.length * 35 + 40)}>
                      <BarChart data={mstSubjectStats} layout="vertical">
                        <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                        <XAxis type="number" domain={[0, 50]} stroke={COLORS.textDim} fontSize={10} />
                        <YAxis type="category" dataKey="subject" stroke={COLORS.textDim} fontSize={10} width={120} />
                        <Tooltip content={<CustomTooltip />} />
                        <Bar dataKey="avgInternal" name="Avg Internal" radius={[0, 6, 6, 0]}>
                          {mstSubjectStats.map((entry, i) => (
                            <Cell key={i} fill={entry.avgInternal < 20 ? COLORS.danger : COLORS.chartColors[i % COLORS.chartColors.length]} />
                          ))}
                        </Bar>
                      </BarChart>
                    </ResponsiveContainer>
                  </div>
                </div>

                {/* Component Breakdown — Stacked Bar */}
                {mstCourseStats.length > 0 && (
                  <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}`, marginBottom: 16, cursor: "pointer" }}
                    onClick={() => setEnlargedChart({
                      title: "Marks Component Breakdown by Course", render: (h) => (
                        <ResponsiveContainer width="100%" height={h}>
                          <BarChart data={mstCourseStats}>
                            <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                            <XAxis dataKey="course" stroke={COLORS.textDim} fontSize={12} />
                            <YAxis stroke={COLORS.textDim} fontSize={12} label={{ value: 'Avg Marks', angle: -90, position: 'insideLeft', style: { fill: COLORS.textDim, fontSize: 11 } }} />
                            <Tooltip content={<CustomTooltip />} />
                            <Legend wrapperStyle={{ fontSize: 12, color: COLORS.textMuted }} />
                            <Bar dataKey="avgMST" name="MST /30" stackId="a" fill={COLORS.chartColors[0]} />
                            <Bar dataKey="avgCA" name="CA /20" stackId="a" fill={COLORS.chartColors[1]} radius={[4, 4, 0, 0]} />
                          </BarChart>
                        </ResponsiveContainer>
                      )
                    })}>
                    <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: "0 0 4px", display: "flex", alignItems: "center", gap: 8 }}>
                      Component Breakdown (MST + CA = Internal /50)
                      <span style={{ fontSize: 10, color: COLORS.textDim, fontWeight: 400 }}>click to enlarge</span>
                    </h3>
                    <ResponsiveContainer width="100%" height={260}>
                      <BarChart data={mstCourseStats}>
                        <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                        <XAxis dataKey="course" stroke={COLORS.textDim} fontSize={11} />
                        <YAxis stroke={COLORS.textDim} fontSize={11} />
                        <Tooltip content={<CustomTooltip />} />
                        <Legend wrapperStyle={{ fontSize: 11, color: COLORS.textMuted }} />
                        <Bar dataKey="avgMST" name="MST /30" stackId="a" fill={COLORS.chartColors[0]} />
                        <Bar dataKey="avgCA" name="CA /20" stackId="a" fill={COLORS.chartColors[1]} radius={[4, 4, 0, 0]} />
                      </BarChart>
                    </ResponsiveContainer>
                  </div>
                )}

                {/* Non-Visual Metrics Row */}
                <div className="sh-grid-3" style={{ marginBottom: 16 }}>
                  {/* Class Statistics */}
                  <div style={{ background: COLORS.card, borderRadius: 16, padding: 20, border: `1px solid ${COLORS.border}` }}>
                    <h3 style={{ color: COLORS.white, fontSize: 14, fontWeight: 600, margin: "0 0 14px" }}>📊 Class Statistics</h3>
                    {(() => {
                      const vals = mstEnhanced.map(m => m.internalTotal);
                      if (!vals.length) return <p style={{ color: COLORS.textDim, fontSize: 12 }}>No data</p>;
                      const sorted = [...vals].sort((a, b) => a - b);
                      const mean = +(vals.reduce((s, v) => s + v, 0) / vals.length).toFixed(1);
                      const median = vals.length % 2 === 0 ? +((sorted[vals.length / 2 - 1] + sorted[vals.length / 2]) / 2).toFixed(1) : sorted[Math.floor(vals.length / 2)];
                      const stdDev = +(Math.sqrt(vals.reduce((s, v) => s + Math.pow(v - mean, 2), 0) / vals.length)).toFixed(1);
                      const stats = [
                        { label: "Mean", value: `${mean}/50`, color: COLORS.accent },
                        { label: "Median", value: `${median}/50`, color: COLORS.chartColors[1] },
                        { label: "Std Dev", value: stdDev, color: COLORS.warning },
                        { label: "Min", value: `${Math.min(...vals)}/50`, color: COLORS.danger },
                        { label: "Max", value: `${Math.max(...vals)}/50`, color: COLORS.success },
                        { label: "Pass Rate", value: `${((vals.filter(v => v >= 20).length / vals.length) * 100).toFixed(0)}%`, color: COLORS.success },
                      ];
                      return (
                        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8 }}>
                          {stats.map((s, i) => (
                            <div key={i} style={{ padding: "8px 12px", background: COLORS.bg, borderRadius: 10, border: `1px solid ${COLORS.border}` }}>
                              <div style={{ fontSize: 10, color: COLORS.textDim, fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.5, marginBottom: 2 }}>{s.label}</div>
                              <div style={{ fontSize: 16, fontWeight: 800, fontFamily: "'JetBrains Mono', monospace", color: s.color }}>{s.value}</div>
                            </div>
                          ))}
                        </div>
                      );
                    })()}
                  </div>

                  {/* Top 5 Performers */}
                  <div style={{ background: COLORS.card, borderRadius: 16, padding: 20, border: `1px solid ${COLORS.border}` }}>
                    <h3 style={{ color: COLORS.white, fontSize: 14, fontWeight: 600, margin: "0 0 14px" }}>🏆 Top 5 Performers</h3>
                    {mstTopBottom.top.map((s, i) => (
                      <div key={i} style={{ display: "flex", alignItems: "center", gap: 10, padding: "8px 0", borderBottom: i < 4 ? `1px solid ${COLORS.border}22` : "none" }}>
                        <span style={{ width: 22, height: 22, borderRadius: "50%", background: i === 0 ? "#FFD700" : i === 1 ? "#C0C0C0" : i === 2 ? "#CD7F32" : COLORS.bg, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 10, fontWeight: 800, color: i < 3 ? "#000" : COLORS.textDim }}>{i + 1}</span>
                        <div style={{ flex: 1, minWidth: 0 }}>
                          <div style={{ color: COLORS.white, fontSize: 13, fontWeight: 500, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{s.name}</div>
                          <div style={{ color: COLORS.textDim, fontSize: 10 }}>{s.course} · {s.batch}</div>
                        </div>
                        <span style={{ fontWeight: 800, fontSize: 14, fontFamily: "'JetBrains Mono', monospace", color: COLORS.success }}>{s.avgInternal}/50</span>
                      </div>
                    ))}
                  </div>

                  {/* Bottom 5 / At-Risk */}
                  <div style={{ background: COLORS.card, borderRadius: 16, padding: 20, border: `1px solid ${COLORS.border}` }}>
                    <h3 style={{ color: COLORS.white, fontSize: 14, fontWeight: 600, margin: "0 0 14px" }}>⚠️ Bottom 5 Performers</h3>
                    {mstTopBottom.bottom.map((s, i) => (
                      <div key={i} style={{ display: "flex", alignItems: "center", gap: 10, padding: "8px 0", borderBottom: i < 4 ? `1px solid ${COLORS.border}22` : "none" }}>
                        <span style={{ width: 22, height: 22, borderRadius: "50%", background: COLORS.dangerLight, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 10, fontWeight: 800, color: COLORS.danger }}>{i + 1}</span>
                        <div style={{ flex: 1, minWidth: 0 }}>
                          <div style={{ color: COLORS.white, fontSize: 13, fontWeight: 500, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{s.name}</div>
                          <div style={{ color: COLORS.textDim, fontSize: 10 }}>{s.course} · {s.batch}</div>
                        </div>
                        <span style={{ fontWeight: 800, fontSize: 14, fontFamily: "'JetBrains Mono', monospace", color: COLORS.danger }}>{s.avgInternal}/50</span>
                      </div>
                    ))}
                  </div>
                </div>

                {/* At-Risk Students */}
                {mstRiskStudents.length > 0 && (
                  <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.danger}33`, marginBottom: 16 }}>
                    <h3 style={{ color: COLORS.danger, fontSize: 15, fontWeight: 600, margin: "0 0 4px" }}>🚨 At-Risk Students</h3>
                    <p style={{ color: COLORS.textDim, fontSize: 11, margin: "0 0 14px" }}>Students scoring below 40% in 2+ components (MST or CA) across subjects</p>
                    <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(300px, 1fr))", gap: 10 }}>
                      {mstRiskStudents.slice(0, 12).map((s, i) => (
                        <div key={i} style={{ padding: "12px 16px", background: COLORS.bg, borderRadius: 12, border: `1px solid ${COLORS.danger}22` }}>
                          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 6 }}>
                            <div>
                              <span style={{ color: COLORS.white, fontSize: 13, fontWeight: 600 }}>{s.name}</span>
                              <span style={{ color: COLORS.textDim, fontSize: 10, marginLeft: 8 }}>{s.id}</span>
                            </div>
                            <Badge text={`${s.weakComponents} weak`} color={COLORS.danger} />
                          </div>
                          <div style={{ color: COLORS.textDim, fontSize: 10 }}>{s.course} · {s.batch}</div>
                          <div style={{ marginTop: 6, display: "flex", gap: 6, flexWrap: "wrap" }}>
                            {s.details.map((d, j) => (
                              <span key={j} style={{ fontSize: 10, padding: "2px 8px", borderRadius: 5, background: COLORS.dangerLight, color: COLORS.danger }}>
                                {d.subject}: MST {d.mstPct}% · CA {d.caPct}%
                              </span>
                            ))}
                          </div>
                        </div>
                      ))}
                    </div>
                  </div>
                )}

                {/* Full Data Table */}
                <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}`, marginBottom: 16 }}>
                  <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginTop: 8, marginBottom: 8, flexWrap: "wrap", gap: 8 }}>
                    <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: 0, display: "flex", alignItems: "center", gap: 8 }}>📋 All MST Records <span style={{ fontSize: 10, color: COLORS.textDim, fontWeight: 400 }}>click any marks cell to edit</span></h3>
                    <input type="text" placeholder="🔍 Search student name..." value={mstSearch} onChange={e => setMstSearch(e.target.value)}
                      style={{ padding: "6px 14px", borderRadius: 8, border: `1px solid ${COLORS.border}`, background: COLORS.bg, color: COLORS.white, fontSize: 12, width: 220, outline: "none" }} />
                  </div>
                  {/* Column Visibility Toggles */}
                  <div className="sh-filter-row" style={{ marginBottom: 6, gap: 4 }}>
                    <span style={{ color: COLORS.textMuted, fontSize: 10, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.8, marginRight: 4 }}>Columns:</span>
                    {allMstCols.map(col => (
                      <button key={col}
                        onClick={() => setMstVisibleCols(prev => {
                          const next = new Set(prev);
                          if (next.has(col) && next.size > 2) next.delete(col); else next.add(col);
                          return next;
                        })}
                        style={{
                          padding: "3px 8px", borderRadius: 5, border: "none", cursor: "pointer", fontSize: 10, fontWeight: 600, transition: "all 0.15s", whiteSpace: "nowrap",
                          background: mstVisibleCols.has(col) ? COLORS.accent + "30" : COLORS.bg,
                          color: mstVisibleCols.has(col) ? COLORS.accent : COLORS.textDim + "80",
                          textDecoration: mstVisibleCols.has(col) ? "none" : "line-through"
                        }}>
                        {col}
                      </button>
                    ))}
                    <button onClick={() => setMstVisibleCols(new Set(allMstCols))}
                      style={{ padding: "3px 8px", borderRadius: 5, border: `1px solid ${COLORS.border}`, background: "none", cursor: "pointer", color: COLORS.textDim, fontSize: 9, fontWeight: 600 }}>Show All</button>
                  </div>
                  {/* Course / Batch / Subject Filter */}
                  {(() => {
                    const allCourses = [...new Set(mstEnhanced.map(m => m.course))].sort();
                    const filteredByC = tableCourse === "All" ? mstEnhanced : mstEnhanced.filter(m => m.course === tableCourse);
                    const allBatches = [...new Set(filteredByC.map(m => m.batch))].sort();
                    const filteredByCB = tableBatch === "All" ? filteredByC : filteredByC.filter(m => m.batch === tableBatch);
                    const allSubjects = [...new Set(filteredByCB.map(m => m.subject))].sort();
                    return (
                      <div className="sh-filter-row" style={{ marginBottom: 12, marginTop: 8, gap: 10 }}>
                        <span style={{ color: COLORS.textMuted, fontSize: 10, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.8 }}>Course:</span>
                        <select value={tableCourse} onChange={e => { setTableCourse(e.target.value); setTableBatch("All"); setMstSubjectFilter("All"); }}
                          style={{ padding: "5px 10px", borderRadius: 8, border: `1px solid ${COLORS.border}`, background: COLORS.bg, color: COLORS.white, fontSize: 12, fontWeight: 600, cursor: "pointer", outline: "none" }}>
                          <option value="All">All</option>
                          {allCourses.map(c => <option key={c} value={c}>{c}</option>)}
                        </select>
                        <span style={{ color: COLORS.textMuted, fontSize: 10, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.8 }}>Batch:</span>
                        <select value={tableBatch} onChange={e => { setTableBatch(e.target.value); setMstSubjectFilter("All"); }}
                          style={{ padding: "5px 10px", borderRadius: 8, border: `1px solid ${COLORS.border}`, background: COLORS.bg, color: COLORS.white, fontSize: 12, fontWeight: 600, cursor: "pointer", outline: "none" }}>
                          <option value="All">All</option>
                          {allBatches.map(b => <option key={b} value={b}>{b}</option>)}
                        </select>
                        <span style={{ color: COLORS.textMuted, fontSize: 10, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.8, marginLeft: 6 }}>Subject:</span>
                        <button onClick={() => setMstSubjectFilter("All")}
                          style={{ padding: "4px 12px", borderRadius: 7, border: "none", cursor: "pointer", background: mstSubjectFilter === "All" ? COLORS.accent : COLORS.bg, color: mstSubjectFilter === "All" ? "#fff" : COLORS.textDim, fontSize: 11, fontWeight: 600, transition: "all 0.2s" }}>All</button>
                        {allSubjects.map(sub => (
                          <button key={sub} onClick={() => setMstSubjectFilter(sub)}
                            style={{ padding: "4px 12px", borderRadius: 7, border: "none", cursor: "pointer", background: mstSubjectFilter === sub ? COLORS.accent : COLORS.bg, color: mstSubjectFilter === sub ? "#fff" : COLORS.textDim, fontSize: 11, fontWeight: 600, transition: "all 0.2s", whiteSpace: "nowrap" }}>{sub}</button>
                        ))}
                      </div>
                    );
                  })()}
                  <div style={{ overflowX: "auto", maxHeight: 500, overflowY: "auto" }}>
                    <table style={{ borderCollapse: "collapse", width: "100%", minWidth: 900 }}>
                      <thead>
                        <tr>
                          {["ID", "Name", "Course", "Batch", "Sem", "Subject", "MST /30", "Assign", "Attend", "CA /20", "End Term /50", "Prac", "Theory", "Final", ""].filter(h => !h || mstVisibleCols.has(h)).map(h => (
                            <th key={h} style={{ padding: "6px 8px", textAlign: h === "Name" || h === "Subject" ? "left" : "center", color: COLORS.textMuted, fontSize: 9, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.4, borderBottom: `1px solid ${COLORS.border}`, position: "sticky", top: 0, background: COLORS.card, zIndex: 1, whiteSpace: "nowrap" }}>{h}</th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {mstEnhanced.filter(m =>
                          (tableCourse === "All" || m.course === tableCourse) &&
                          (tableBatch === "All" || m.batch === tableBatch) &&
                          (mstSubjectFilter === "All" || m.subject === mstSubjectFilter) &&
                          (!mstSearch || m.studentName.toLowerCase().includes(mstSearch.toLowerCase()))
                        ).map((m, i) => {
                          const intPct = (m.internalTotal / 50) * 100;
                          const rowColor = intPct < 40 ? COLORS.danger + "08" : "transparent";
                          // Find actual index in mstData for editing
                          const realIdx = mstData.indexOf(mstData.find(d => d.studentId === m.studentId && d.subject === m.subject && d.course === m.course && d.batch === m.batch));
                          const isEditing = (field) => editingMST && editingMST.idx === realIdx && editingMST.field === field;
                          const editInput = (field, max, width = 44) => {
                            if (isEditing(field)) {
                              return (
                                <input
                                  autoFocus
                                  type="number"
                                  min={0}
                                  max={max}
                                  step="any"
                                  defaultValue={m[field]}
                                  onBlur={(e) => {
                                    let v = parseFloat(e.target.value) || 0;
                                    if (max) v = Math.min(max, Math.max(0, v));
                                    else v = Math.max(0, v);
                                    setMstData(prev => {
                                      const updated = [...prev];
                                      const rec = { ...updated[realIdx] };
                                      rec[field] = +v.toFixed(1);
                                      rec.caTotal = +(rec.assignments + rec.attendanceScore).toFixed(1);
                                      rec.internalTotal = +(rec.mstMarks + rec.caTotal).toFixed(1);
                                      rec.overallTheory = +(rec.mstMarks + rec.caTotal + (rec.endTerm || 0)).toFixed(1);
                                      rec.finalMarks = rec.practical > 0 ? +(0.7 * rec.overallTheory + 0.3 * rec.practical).toFixed(1) : rec.overallTheory;
                                      updated[realIdx] = rec;
                                      return updated;
                                    });
                                    setEditingMST(null);
                                  }}
                                  onKeyDown={(e) => { if (e.key === "Enter") e.target.blur(); if (e.key === "Escape") setEditingMST(null); }}
                                  style={{ width, padding: "2px 4px", background: COLORS.bg, border: `1px solid ${COLORS.accent}`, borderRadius: 4, color: COLORS.white, fontSize: 12, fontFamily: "'JetBrains Mono', monospace", textAlign: "center", outline: "none" }}
                                />
                              );
                            }
                            return null;
                          };
                          const vc = (col, jsx) => mstVisibleCols.has(col) ? jsx : null;
                          return (
                            <tr key={i} style={{ background: rowColor }}>
                              {vc("ID", <td style={{ padding: "6px 10px", textAlign: "center", color: COLORS.textDim, fontSize: 11, fontFamily: "'JetBrains Mono', monospace", borderBottom: `1px solid ${COLORS.border}15` }}>{m.studentId}</td>)}
                              {vc("Name", <td style={{ padding: "6px 10px", color: COLORS.white, fontSize: 12, fontWeight: 500, borderBottom: `1px solid ${COLORS.border}15`, cursor: "pointer" }}
                                onClick={() => !isEditing("studentName") && setEditingMST({ idx: realIdx, field: "studentName" })}>
                                {isEditing("studentName") ? (
                                  <input
                                    autoFocus
                                    type="text"
                                    defaultValue={m.studentName}
                                    onBlur={(e) => {
                                      const v = e.target.value.trim();
                                      if (v) {
                                        setMstData(prev => {
                                          const updated = [...prev];
                                          updated[realIdx] = { ...updated[realIdx], studentName: v };
                                          return updated;
                                        });
                                      }
                                      setEditingMST(null);
                                    }}
                                    onKeyDown={(e) => { if (e.key === "Enter") e.target.blur(); if (e.key === "Escape") setEditingMST(null); }}
                                    style={{ width: 140, padding: "2px 6px", background: COLORS.bg, border: `1px solid ${COLORS.accent}`, borderRadius: 4, color: COLORS.white, fontSize: 12, outline: "none" }}
                                  />
                                ) : m.studentName}
                              </td>)}
                              {vc("Course", <td style={{ padding: "6px 10px", textAlign: "center", borderBottom: `1px solid ${COLORS.border}15` }}>
                                <Badge text={m.course} color={COLORS.chartColors[PROGRAMS.indexOf(m.course) % COLORS.chartColors.length]} />
                              </td>)}
                              {vc("Batch", <td style={{ padding: "6px 8px", textAlign: "center", color: COLORS.textDim, fontSize: 12, borderBottom: `1px solid ${COLORS.border}15` }}>{m.batch}</td>)}
                              {vc("Sem", <td style={{ padding: "6px 8px", textAlign: "center", color: COLORS.textDim, fontSize: 11, borderBottom: `1px solid ${COLORS.border}15` }}>{m.semester || "—"}</td>)}
                              {vc("Subject", <td style={{ padding: "6px 8px", color: COLORS.textMuted, fontSize: 12, borderBottom: `1px solid ${COLORS.border}15` }}>{m.subject}</td>)}
                              {vc("MST /30", <td style={{ padding: "6px 10px", textAlign: "center", fontFamily: "'JetBrains Mono', monospace", fontSize: 12, fontWeight: 600, color: m.mstMarks < 12 ? COLORS.danger : COLORS.white, borderBottom: `1px solid ${COLORS.border}15`, cursor: "pointer" }}
                                onClick={() => !isEditing("mstMarks") && setEditingMST({ idx: realIdx, field: "mstMarks" })}>
                                {editInput("mstMarks", 30) || m.mstMarks}
                              </td>)}
                              {vc("Assign", <td style={{ padding: "6px 10px", textAlign: "center", fontFamily: "'JetBrains Mono', monospace", fontSize: 12, color: COLORS.textMuted, borderBottom: `1px solid ${COLORS.border}15`, cursor: "pointer" }}
                                onClick={() => !isEditing("assignments") && setEditingMST({ idx: realIdx, field: "assignments" })}>
                                {editInput("assignments", 10) || m.assignments}
                              </td>)}
                              {vc("Attend", <td style={{ padding: "6px 10px", textAlign: "center", fontFamily: "'JetBrains Mono', monospace", fontSize: 12, color: COLORS.textMuted, borderBottom: `1px solid ${COLORS.border}15` }}>{m.attendanceScore}</td>)}
                              {vc("CA /20", <td style={{ padding: "6px 8px", textAlign: "center", fontFamily: "'JetBrains Mono', monospace", fontSize: 12, fontWeight: 600, color: m.caTotal < 8 ? COLORS.danger : COLORS.accent, borderBottom: `1px solid ${COLORS.border}15` }}>{m.caTotal}</td>)}
                              {vc("End Term /50", <td style={{ padding: "6px 8px", textAlign: "center", fontFamily: "'JetBrains Mono', monospace", fontSize: 12, color: COLORS.textMuted, borderBottom: `1px solid ${COLORS.border}15`, cursor: "pointer" }}
                                onClick={() => !isEditing("endTerm") && setEditingMST({ idx: realIdx, field: "endTerm" })}>
                                {editInput("endTerm", 50) || (m.endTerm || 0)}
                              </td>)}
                              {vc("Prac", <td style={{ padding: "6px 10px", textAlign: "center", fontFamily: "'JetBrains Mono', monospace", fontSize: 12, color: COLORS.textMuted, borderBottom: `1px solid ${COLORS.border}15`, cursor: "pointer" }}
                                onClick={() => !isEditing("practical") && setEditingMST({ idx: realIdx, field: "practical" })}>
                                {isEditing("practical") ? editInput("practical", null) : (
                                  m.hasLab ? (
                                    <span title={m.labSubject} style={{ display: "inline-flex", alignItems: "center", gap: 4 }}>
                                      <span style={{ fontSize: 9, color: COLORS.accent, fontWeight: 600, background: COLORS.accentGlow, padding: "1px 5px", borderRadius: 4 }}>{m.labSubject}</span>
                                      <span style={{ fontWeight: 600 }}>{m.practical}</span>
                                    </span>
                                  ) : <span style={{ color: COLORS.textDim, fontSize: 10 }}>—</span>
                                )}
                              </td>)}
                              {vc("Theory", <td style={{ padding: "6px 8px", textAlign: "center", fontFamily: "'JetBrains Mono', monospace", fontSize: 12, fontWeight: 700, color: COLORS.chartColors[1], borderBottom: `1px solid ${COLORS.border}15` }}>{m.overallTheory}</td>)}
                              {vc("Final", <td style={{ padding: "6px 8px", textAlign: "center", fontFamily: "'JetBrains Mono', monospace", fontSize: 13, fontWeight: 800, color: m.finalMarks < 40 ? COLORS.danger : m.finalMarks >= 60 ? COLORS.success : COLORS.warning, borderBottom: `1px solid ${COLORS.border}15` }}>{m.finalMarks}</td>)}
                              <td style={{ padding: "6px 4px", textAlign: "center", borderBottom: `1px solid ${COLORS.border}15` }}>
                                <button onClick={() => {
                                  if (window.confirm(`Delete record: ${m.studentName} - ${m.subject}?`)) {
                                    setMstData(prev => prev.filter((_, idx) => idx !== realIdx));
                                  }
                                }}
                                  style={{ background: "none", border: "none", cursor: "pointer", color: COLORS.danger, fontSize: 13, padding: 2, opacity: 0.5 }}
                                  title="Delete record">✕</button>
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                  <div style={{ marginTop: 10, display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                    <span style={{ color: COLORS.textDim, fontSize: 11 }}>Showing {mstEnhanced.filter(m => (tableCourse === "All" || m.course === tableCourse) && (tableBatch === "All" || m.batch === tableBatch) && (mstSubjectFilter === "All" || m.subject === mstSubjectFilter) && (!mstSearch || m.studentName.toLowerCase().includes(mstSearch.toLowerCase()))).length} of {mstEnhanced.length} records{tableCourse !== "All" ? ` · ${tableCourse}` : ""}{tableBatch !== "All" ? ` · ${tableBatch}` : ""}{mstSubjectFilter !== "All" ? ` · ${mstSubjectFilter}` : ""}{mstSearch ? ` · "${mstSearch}"` : ""} · Rows in red = Internal below 40%</span>
                  </div>
                </div>
              </>
            )}
          </div>
        )}

        {/* ─── ANALYTICS TAB ─── */}
        {
          activeTab === "analytics" && (
            <div>
              <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 24 }}>
                <div>
                  <h1 style={{ color: COLORS.white, fontSize: 26, fontWeight: 700, margin: 0 }}>Analytics</h1>
                  <p style={{ color: COLORS.textMuted, fontSize: 14, margin: "4px 0 0" }}>Deep dive into attendance patterns</p>
                </div>
                <Button variant="secondary" icon={<Icons.Print />} onClick={() => printContent("analytics-print", "Analytics Report")}>Print Report</Button>
              </div>

              {/* View Toggle */}
              <div style={{
                display: "flex", gap: 4, marginBottom: 24, background: COLORS.card, padding: 4, borderRadius: 12,
                border: `1px solid ${COLORS.border}`, width: "fit-content",
              }}>
                {[
                  { id: "program", label: "By Program" },
                  { id: "subject", label: "By Subject" },
                  { id: "student", label: "By Student" },
                  { id: "batch", label: "By Batch" },
                ].map(v => (
                  <button key={v.id} onClick={() => setAnalyticsView(v.id)} style={{
                    padding: "8px 20px", borderRadius: 10, border: "none", cursor: "pointer", fontSize: 13,
                    fontWeight: analyticsView === v.id ? 600 : 400, transition: "all 0.2s",
                    background: analyticsView === v.id ? COLORS.accent : "transparent",
                    color: analyticsView === v.id ? COLORS.white : COLORS.textMuted,
                  }}>{v.label}</button>
                ))}
              </div>

              {/* Program Filter for Subject/Student/Batch views */}
              {analyticsView !== "program" && (
                <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 20 }}>
                  <span style={{ color: COLORS.textMuted, fontSize: 12, fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.8 }}>Filter by Course:</span>
                  {["All", ...PROGRAMS].map(p => (
                    <button key={p} onClick={() => setAnalyticsProgram(p)} style={{
                      padding: "6px 16px", borderRadius: 8, border: "none", cursor: "pointer", fontSize: 12,
                      fontWeight: analyticsProgram === p ? 600 : 400, transition: "all 0.2s",
                      background: analyticsProgram === p ? COLORS.accent : COLORS.card,
                      color: analyticsProgram === p ? COLORS.white : COLORS.textMuted,
                      border: `1px solid ${analyticsProgram === p ? COLORS.accent : COLORS.border}`,
                    }}>{p}</button>
                  ))}
                </div>
              )}

              <div id="analytics-print">
                {/* Program View */}
                {analyticsView === "program" && (
                  <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
                    <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}` }}>
                      <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: "0 0 20px" }}>Average Attendance by Program</h3>
                      <ResponsiveContainer width="100%" height={300}>
                        <BarChart data={programStats}>
                          <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                          <XAxis dataKey="program" stroke={COLORS.textDim} fontSize={12} interval={0} />
                          <YAxis stroke={COLORS.textDim} fontSize={12} domain={[0, 100]} label={{ value: 'Attendance %', angle: -90, position: 'insideLeft', style: { fill: COLORS.textDim, fontSize: 11 } }} />
                          <Tooltip content={<CustomTooltip />} />
                          <Bar dataKey="avg" name="Avg Attendance" radius={[6, 6, 0, 0]}>
                            {programStats.map((e, i) => <Cell key={i} fill={e.avg < thresholdPct ? COLORS.danger : COLORS.chartColors[i]} />)}
                          </Bar>
                        </BarChart>
                      </ResponsiveContainer>
                    </div>
                    <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}` }}>
                      <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: "0 0 20px" }}>Low Attendance Count by Program</h3>
                      <ResponsiveContainer width="100%" height={300}>
                        <BarChart data={programStats}>
                          <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                          <XAxis dataKey="program" stroke={COLORS.textDim} fontSize={12} interval={0} />
                          <YAxis stroke={COLORS.textDim} fontSize={12} label={{ value: 'Count', angle: -90, position: 'insideLeft', style: { fill: COLORS.textDim, fontSize: 11 } }} />
                          <Tooltip content={({ active, payload, label }) => {
                            if (!active || !payload?.length) return null;
                            return (
                              <div style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 10, padding: "8px 14px" }}>
                                <div style={{ color: COLORS.textMuted, fontSize: 11 }}>{label}</div>
                                <div style={{ color: COLORS.danger, fontWeight: 600 }}>{payload[0].value} records below {thresholdPct}%</div>
                              </div>
                            );
                          }} />
                          <Bar dataKey="low" name="Low Records" radius={[6, 6, 0, 0]} fill={COLORS.danger} />
                        </BarChart>
                      </ResponsiveContainer>
                    </div>
                    <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}`, gridColumn: "1 / -1" }}>
                      <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: "0 0 16px" }}>Program Summary</h3>
                      <table style={{ width: "100%", borderCollapse: "collapse" }}>
                        <thead>
                          <tr>{["Program", "Total Records", "Avg Attendance", "Below Threshold", "Status"].map(h => (
                            <th key={h} style={{
                              padding: "12px 16px", textAlign: "left", color: COLORS.textMuted, fontSize: 11,
                              fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.8, borderBottom: `1px solid ${COLORS.border}`,
                            }}>{h}</th>
                          ))}</tr>
                        </thead>
                        <tbody>
                          {programStats.map((p, i) => (
                            <tr key={p.program} style={{ borderBottom: `1px solid ${COLORS.border}22` }}>
                              <td style={{ padding: "12px 16px" }}><Badge text={p.program} color={COLORS.chartColors[i]} /></td>
                              <td style={{ padding: "12px 16px", color: COLORS.text, fontSize: 13 }}>{p.count}</td>
                              <td style={{ padding: "12px 16px" }}>
                                <span style={{ color: p.avg < thresholdPct ? COLORS.danger : COLORS.success, fontWeight: 700, fontFamily: "'JetBrains Mono', monospace" }}>{p.avg.toFixed(1)}%</span>
                              </td>
                              <td style={{ padding: "12px 16px", color: p.low > 0 ? COLORS.danger : COLORS.textMuted, fontWeight: p.low > 0 ? 600 : 400, fontSize: 13 }}>{p.low}</td>
                              <td style={{ padding: "12px 16px" }}>
                                {p.avg >= thresholdPct
                                  ? <Badge text="PASS" color={COLORS.success} />
                                  : <Badge text="FAIL" color={COLORS.danger} />}
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </div>
                )}

                {/* Subject View */}
                {analyticsView === "subject" && (
                  <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
                    <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}`, gridColumn: "1 / -1" }}>
                      <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: "0 0 20px" }}>Subject-wise Attendance Comparison</h3>
                      <ResponsiveContainer width="100%" height={350}>
                        <BarChart data={subjectStats}>
                          <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                          <XAxis dataKey="subject" stroke={COLORS.textDim} fontSize={10} angle={-30} textAnchor="end" height={80} interval={0} tick={{ dx: -5 }} />
                          <YAxis stroke={COLORS.textDim} fontSize={12} domain={[0, 100]} label={{ value: 'Attendance %', angle: -90, position: 'insideLeft', style: { fill: COLORS.textDim, fontSize: 11 } }} />
                          <Tooltip content={<CustomTooltip />} />
                          <Bar dataKey="avg" name="Avg Attendance" radius={[6, 6, 0, 0]}>
                            {subjectStats.map((e, i) => <Cell key={i} fill={e.avg < thresholdPct ? COLORS.danger : COLORS.chartColors[i % COLORS.chartColors.length]} />)}
                          </Bar>
                        </BarChart>
                      </ResponsiveContainer>
                    </div>
                    {subjectStats.length <= 8 && (
                      <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}`, gridColumn: "1 / -1" }}>
                        <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: "0 0 20px" }}>Subject Performance Radar</h3>
                        <ResponsiveContainer width="100%" height={350}>
                          <RadarChart data={subjectStats}>
                            <PolarGrid stroke={COLORS.border} />
                            <PolarAngleAxis dataKey="subject" stroke={COLORS.textDim} fontSize={11} />
                            <PolarRadiusAxis domain={[0, 100]} stroke={COLORS.textDim} fontSize={10} />
                            <Radar name="Avg Attendance" dataKey="avg" stroke={COLORS.accent} fill={COLORS.accent} fillOpacity={0.25} />
                          </RadarChart>
                        </ResponsiveContainer>
                      </div>
                    )}
                    <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}`, gridColumn: "1 / -1" }}>
                      <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: "0 0 16px" }}>Subject Details</h3>
                      <table style={{ width: "100%", borderCollapse: "collapse" }}>
                        <thead>
                          <tr>{["Subject", "Records", "Avg Attendance", "Below Threshold", "Status"].map(h => (
                            <th key={h} style={{
                              padding: "12px 16px", textAlign: "left", color: COLORS.textMuted, fontSize: 11,
                              fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.8, borderBottom: `1px solid ${COLORS.border}`,
                            }}>{h}</th>
                          ))}</tr>
                        </thead>
                        <tbody>
                          {subjectStats.map((s, i) => (
                            <tr key={s.subject} style={{ borderBottom: `1px solid ${COLORS.border}22` }}>
                              <td style={{ padding: "12px 16px", color: COLORS.white, fontWeight: 500, fontSize: 13 }}>{s.subject}</td>
                              <td style={{ padding: "12px 16px", color: COLORS.textMuted, fontSize: 13 }}>{s.count}</td>
                              <td style={{ padding: "12px 16px" }}>
                                <span style={{ color: s.avg < thresholdPct ? COLORS.danger : COLORS.success, fontWeight: 700, fontFamily: "'JetBrains Mono', monospace" }}>{s.avg.toFixed(1)}%</span>
                              </td>
                              <td style={{ padding: "12px 16px", color: s.low > 0 ? COLORS.danger : COLORS.textMuted, fontWeight: 600, fontSize: 13 }}>{s.low}</td>
                              <td style={{ padding: "12px 16px" }}>
                                {s.avg >= thresholdPct
                                  ? <Badge text="PASS" color={COLORS.success} />
                                  : <Badge text="FAIL" color={COLORS.danger} />}
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </div>
                )}

                {/* Student View */}
                {analyticsView === "student" && (
                  <div>
                    <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}`, marginBottom: 16 }}>
                      <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: "0 0 20px" }}>Student Performance Overview</h3>
                      <ResponsiveContainer width="100%" height={350}>
                        <BarChart data={[...studentStats].sort((a, b) => b.avg - a.avg)}>
                          <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                          <XAxis dataKey="name" stroke={COLORS.textDim} fontSize={9} angle={-35} textAnchor="end" height={90} interval={0} tick={{ dx: -5 }} />
                          <YAxis stroke={COLORS.textDim} fontSize={12} domain={[0, 100]} label={{ value: 'Attendance %', angle: -90, position: 'insideLeft', style: { fill: COLORS.textDim, fontSize: 11 } }} />
                          <Tooltip content={<CustomTooltip />} />
                          <Bar dataKey="avg" name="Avg Attendance" radius={[6, 6, 0, 0]}>
                            {[...studentStats].sort((a, b) => b.avg - a.avg).map((e, i) => (
                              <Cell key={i} fill={e.avg < thresholdPct ? COLORS.danger : COLORS.success} />
                            ))}
                          </Bar>
                        </BarChart>
                      </ResponsiveContainer>
                    </div>
                    <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}` }}>
                      <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: "0 0 16px" }}>Student Ranking</h3>
                      <table style={{ width: "100%", borderCollapse: "collapse" }}>
                        <thead>
                          <tr>{["Rank", "Student", "Program", "Batch", "Subjects", "Avg Attendance", "Low Subjects"].map(h => (
                            <th key={h} style={{
                              padding: "12px 16px", textAlign: "left", color: COLORS.textMuted, fontSize: 11,
                              fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.8, borderBottom: `1px solid ${COLORS.border}`,
                            }}>{h}</th>
                          ))}</tr>
                        </thead>
                        <tbody>
                          {[...studentStats].sort((a, b) => b.avg - a.avg).map((s, i) => (
                            <tr key={s.name} style={{
                              borderBottom: `1px solid ${COLORS.border}22`,
                              background: s.avg < thresholdPct ? COLORS.dangerLight : "transparent",
                            }}>
                              <td style={{ padding: "12px 16px", color: i < 3 ? COLORS.warning : COLORS.textDim, fontWeight: 700, fontSize: 14, fontFamily: "'JetBrains Mono', monospace" }}>
                                {i === 0 ? "🥇" : i === 1 ? "🥈" : i === 2 ? "🥉" : `#${i + 1}`}
                              </td>
                              <td style={{ padding: "12px 16px", color: COLORS.white, fontWeight: 600, fontSize: 13 }}>{s.name}</td>
                              <td style={{ padding: "12px 16px" }}><Badge text={s.program} color={COLORS.accent} /></td>
                              <td style={{ padding: "12px 16px", color: COLORS.textMuted, fontSize: 13 }}>{s.batch}</td>
                              <td style={{ padding: "12px 16px", color: COLORS.textMuted, fontSize: 13 }}>{s.count}</td>
                              <td style={{ padding: "12px 16px" }}>
                                <span style={{
                                  fontWeight: 700, fontFamily: "'JetBrains Mono', monospace", fontSize: 13,
                                  color: s.avg < thresholdPct ? COLORS.danger : COLORS.success,
                                }}>{s.avg.toFixed(1)}%</span>
                              </td>
                              <td style={{ padding: "12px 16px", color: s.low > 0 ? COLORS.danger : COLORS.success, fontWeight: 600, fontSize: 13 }}>{s.low}</td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </div>
                )}

                {/* Batch View */}
                {analyticsView === "batch" && (
                  <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
                    <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}` }}>
                      <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: "0 0 20px" }}>Batch-wise Average Attendance</h3>
                      <ResponsiveContainer width="100%" height={300}>
                        <BarChart data={batchStats}>
                          <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                          <XAxis dataKey="batch" stroke={COLORS.textDim} fontSize={12} interval={0} />
                          <YAxis stroke={COLORS.textDim} fontSize={12} domain={[0, 100]} label={{ value: 'Attendance %', angle: -90, position: 'insideLeft', style: { fill: COLORS.textDim, fontSize: 11 } }} />
                          <Tooltip content={<CustomTooltip />} />
                          <Bar dataKey="avg" name="Avg Attendance" radius={[6, 6, 0, 0]}>
                            {batchStats.map((e, i) => <Cell key={i} fill={COLORS.chartColors[i]} />)}
                          </Bar>
                        </BarChart>
                      </ResponsiveContainer>
                    </div>
                    <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}` }}>
                      <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: "0 0 20px" }}>Records per Batch</h3>
                      <ResponsiveContainer width="100%" height={300}>
                        <PieChart>
                          <Pie data={batchStats} dataKey="count" nameKey="batch" cx="50%" cy="50%" outerRadius={100} innerRadius={60} paddingAngle={4}>
                            {batchStats.map((_, i) => <Cell key={i} fill={COLORS.chartColors[i]} />)}
                          </Pie>
                          <Tooltip />
                          <Legend wrapperStyle={{ fontSize: 12, color: COLORS.textMuted }} />
                        </PieChart>
                      </ResponsiveContainer>
                    </div>
                    <div style={{ background: COLORS.card, borderRadius: 16, padding: 24, border: `1px solid ${COLORS.border}`, gridColumn: "1 / -1" }}>
                      <h3 style={{ color: COLORS.white, fontSize: 15, fontWeight: 600, margin: "0 0 16px" }}>Batch Summary</h3>
                      <table style={{ width: "100%", borderCollapse: "collapse" }}>
                        <thead>
                          <tr>{["Batch", "Records", "Avg Attendance", "Below Threshold", "Health"].map(h => (
                            <th key={h} style={{
                              padding: "12px 16px", textAlign: "left", color: COLORS.textMuted, fontSize: 11,
                              fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.8, borderBottom: `1px solid ${COLORS.border}`,
                            }}>{h}</th>
                          ))}</tr>
                        </thead>
                        <tbody>
                          {batchStats.map((b, i) => (
                            <tr key={b.batch} style={{ borderBottom: `1px solid ${COLORS.border}22` }}>
                              <td style={{ padding: "12px 16px", color: COLORS.white, fontWeight: 600, fontSize: 14 }}>{b.batch}</td>
                              <td style={{ padding: "12px 16px", color: COLORS.textMuted, fontSize: 13 }}>{b.count}</td>
                              <td style={{ padding: "12px 16px" }}>
                                <span style={{ color: b.avg < thresholdPct ? COLORS.danger : COLORS.success, fontWeight: 700, fontFamily: "'JetBrains Mono', monospace" }}>{b.avg.toFixed(1)}%</span>
                              </td>
                              <td style={{ padding: "12px 16px", color: b.low > 0 ? COLORS.danger : COLORS.textMuted, fontWeight: 600 }}>{b.low}</td>
                              <td style={{ padding: "12px 16px" }}>
                                {b.avg >= thresholdPct
                                  ? <Badge text="PASS" color={COLORS.success} />
                                  : <Badge text="FAIL" color={COLORS.danger} />}
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </div>
                )}
              </div>
            </div>
          )
        }

        {/* ─── MODALS ─── */}

        {/* Add Student Modal */}
        <Modal isOpen={showAddStudent} onClose={() => setShowAddStudent(false)} title="Add New Student" width={600}>
          <Input label="Student ID" placeholder="Auto-generated if empty" value={newStudent.id || ""}
            onChange={e => setNewStudent(p => ({ ...p, id: e.target.value }))} />
          <Input label="Full Name" placeholder="Enter student name" value={newStudent.name}
            onChange={e => setNewStudent(p => ({ ...p, name: e.target.value }))} />
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
            <Select label="Program" value={newStudent.program}
              onChange={e => setNewStudent(p => ({ ...p, program: e.target.value }))}
              options={PROGRAMS} />
            <Select label="Batch" value={newStudent.batch}
              onChange={e => setNewStudent(p => ({ ...p, batch: e.target.value }))}
              options={BATCHES} />
          </div>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
            <Input label="Email" type="email" placeholder="student@email.com" value={newStudent.email}
              onChange={e => setNewStudent(p => ({ ...p, email: e.target.value }))} />
            <Input label="Phone" placeholder="Phone number" value={newStudent.phone}
              onChange={e => setNewStudent(p => ({ ...p, phone: e.target.value }))} />
          </div>
          <div style={{ color: COLORS.textMuted, fontSize: 11, fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.8, marginBottom: 10, marginTop: 4 }}>Optional Details</div>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
            <Input label="Father's Name" placeholder="Father's name" value={newStudent.fatherName}
              onChange={e => setNewStudent(p => ({ ...p, fatherName: e.target.value }))} />
            <Input label="Mother's Name" placeholder="Mother's name" value={newStudent.motherName}
              onChange={e => setNewStudent(p => ({ ...p, motherName: e.target.value }))} />
          </div>
          <Input label="Aadhar ID" placeholder="XXXX-XXXX-XXXX" value={newStudent.aadharId}
            onChange={e => setNewStudent(p => ({ ...p, aadharId: e.target.value }))} />
          <div style={{ display: "flex", gap: 10, justifyContent: "flex-end", marginTop: 8 }}>
            <Button variant="secondary" onClick={() => setShowAddStudent(false)}>Cancel</Button>
            <Button variant="primary" icon={<Icons.Check />} onClick={addStudent} disabled={!newStudent.name}>Add Student</Button>
          </div>
        </Modal>

        {/* Student Detail Modal */}
        <Modal isOpen={!!showStudentDetail} onClose={() => { setShowStudentDetail(null); setStudentDetailSem("All"); }} title="Student Profile" width={700}>
          {showStudentDetail && (() => {
            const s = showStudentDetail;
            const allAtt = getStudentAttendance(s.name, s.program, s.batch);
            const allMarks = mstEnhanced.filter(m =>
              m.studentName.toLowerCase().trim() === s.name.toLowerCase().trim() &&
              m.course === s.program && m.batch === s.batch
            );

            // Derive available semesters for this student from both attendance and MST
            const studentSemesters = [...new Set([
              ...allAtt.map(a => normSem(a.term)),
              ...allMarks.map(m => normSem(m.semester)),
            ])].filter(Boolean).sort((a, b) => (parseInt(a) || 0) - (parseInt(b) || 0));

            // Filter by selected semester
            const att = studentDetailSem === "All" ? allAtt : allAtt.filter(a => normSem(a.term) === studentDetailSem);
            const studentMarks = studentDetailSem === "All" ? allMarks : allMarks.filter(m => normSem(m.semester) === studentDetailSem);

            const avg = att.length ? att.reduce((sum, a) => sum + a.attendance, 0) / att.length : 0;
            const hasAnyData = att.length > 0 || studentMarks.length > 0;

            return (
              <div>
                <div style={{ display: "flex", gap: 20, marginBottom: 20 }}>
                  <div style={{
                    width: 72, height: 72, borderRadius: 18,
                    background: `linear-gradient(135deg, ${COLORS.accent}, ${COLORS.accentLight})`,
                    display: "flex", alignItems: "center", justifyContent: "center",
                    fontSize: 28, fontWeight: 700, color: COLORS.white, flexShrink: 0,
                  }}>{s.name.charAt(0)}</div>
                  <div style={{ flex: 1 }}>
                    <h2 style={{ color: COLORS.white, margin: "0 0 4px", fontSize: 20, fontWeight: 700 }}>{s.name}</h2>
                    <div style={{ display: "flex", gap: 8, marginBottom: 8 }}>
                      <Badge text={s.program} color={COLORS.accent} />
                      <Badge text={`Batch ${s.batch}`} color={COLORS.warning} />
                    </div>
                    <div style={{ color: COLORS.textMuted, fontSize: 13 }}>
                      {s.email && <span style={{ marginRight: 16 }}>📧 {s.email}</span>}
                      {s.phone && <span>📱 {s.phone}</span>}
                    </div>
                    {(s.fatherName || s.motherName || s.aadharId) && (
                      <div style={{ display: "flex", gap: 16, marginTop: 6, flexWrap: "wrap" }}>
                        {s.fatherName && <span style={{ color: COLORS.textDim, fontSize: 12 }}>Father: <span style={{ color: COLORS.textMuted }}>{s.fatherName}</span></span>}
                        {s.motherName && <span style={{ color: COLORS.textDim, fontSize: 12 }}>Mother: <span style={{ color: COLORS.textMuted }}>{s.motherName}</span></span>}
                        {s.aadharId && <span style={{ color: COLORS.textDim, fontSize: 12 }}>Aadhar: <span style={{ color: COLORS.textMuted, fontFamily: "'JetBrains Mono', monospace" }}>{s.aadharId}</span></span>}
                      </div>
                    )}
                  </div>
                  {att.length > 0 && (
                    <div style={{ textAlign: "right" }}>
                      <div style={{ color: COLORS.textMuted, fontSize: 11, textTransform: "uppercase", letterSpacing: 0.8, marginBottom: 4 }}>Attendance</div>
                      <div style={{
                        fontSize: 28, fontWeight: 700, fontFamily: "'JetBrains Mono', monospace",
                        color: avg < thresholdPct ? COLORS.danger : COLORS.success,
                      }}>{avg.toFixed(1)}%</div>
                    </div>
                  )}
                </div>

                {/* Semester Picker */}
                {studentSemesters.length > 0 && (
                  <div style={{ marginBottom: 20 }}>
                    <div style={{ color: COLORS.textMuted, fontSize: 10, fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.8, marginBottom: 8 }}>Semester</div>
                    <div style={{ display: "flex", gap: 4, flexWrap: "wrap" }}>
                      {["All", ...studentSemesters].map(sem => (
                        <button key={sem} onClick={() => setStudentDetailSem(sem)} style={{
                          padding: "5px 14px", borderRadius: 8, border: "none", cursor: "pointer", fontSize: 12,
                          fontWeight: studentDetailSem === sem ? 600 : 400, transition: "all 0.2s",
                          background: studentDetailSem === sem ? COLORS.accent : COLORS.bg,
                          color: studentDetailSem === sem ? COLORS.white : COLORS.textMuted,
                          border: `1px solid ${studentDetailSem === sem ? COLORS.accent : COLORS.border}`,
                        }}>{sem === "All" ? "All Semesters" : `Sem ${sem}`}</button>
                      ))}
                    </div>
                  </div>
                )}

                {hasAnyData ? (
                  <div id="student-detail-print">
                    {/* Attendance Section */}
                    {att.length > 0 && (
                      <>
                        <h4 style={{ color: COLORS.textMuted, fontSize: 12, fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.8, marginBottom: 12 }}>Subject-wise Attendance</h4>
                        <table style={{ width: "100%", borderCollapse: "collapse" }}>
                          <thead>
                            <tr>{["Subject", "Term", "Attendance", "Status"].map(h => (
                              <th key={h} style={{
                                padding: "10px 14px", textAlign: "left", color: COLORS.textMuted, fontSize: 11,
                                fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.8, borderBottom: `1px solid ${COLORS.border}`,
                              }}>{h}</th>
                            ))}</tr>
                          </thead>
                          <tbody>
                            {att.map((a, i) => (
                              <tr key={i} style={{ borderBottom: `1px solid ${COLORS.border}22` }}>
                                <td style={{ padding: "10px 14px", color: COLORS.white, fontSize: 13, fontWeight: 500 }}>{a.subject}</td>
                                <td style={{ padding: "10px 14px", color: COLORS.textMuted, fontSize: 13 }}>{a.term}</td>
                                <td style={{ padding: "10px 14px" }}>
                                  <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                                    <div style={{ flex: 1, height: 6, background: COLORS.bg, borderRadius: 3 }}>
                                      <div style={{
                                        width: `${a.attendance}%`, height: "100%", borderRadius: 3,
                                        background: a.attendance < thresholdPct ? COLORS.danger : COLORS.success,
                                      }} />
                                    </div>
                                    <span style={{
                                      fontWeight: 700, fontFamily: "'JetBrains Mono', monospace", fontSize: 12,
                                      color: a.attendance < thresholdPct ? COLORS.danger : COLORS.success, minWidth: 42,
                                    }}>{a.attendance}%</span>
                                  </div>
                                </td>
                                <td style={{ padding: "10px 14px" }}>
                                  {a.attendance < thresholdPct
                                    ? <Badge text="LOW" color={COLORS.danger} />
                                    : <Badge text="OK" color={COLORS.success} />}
                                </td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </>
                    )}

                    {/* Marks / Result Section — independent of attendance */}
                    {studentMarks.length > 0 && (() => {
                      const avgMST = +(studentMarks.reduce((sum, m) => sum + m.mstMarks, 0) / studentMarks.length).toFixed(1);
                      const avgCA = +(studentMarks.reduce((sum, m) => sum + m.caTotal, 0) / studentMarks.length).toFixed(1);
                      const avgTheory = +(studentMarks.reduce((sum, m) => sum + (m.overallTheory || 0), 0) / studentMarks.length).toFixed(1);
                      const avgFinal = +(studentMarks.reduce((sum, m) => sum + (m.finalMarks || 0), 0) / studentMarks.length).toFixed(1);
                      return (
                        <div style={{ marginTop: att.length > 0 ? 24 : 0, borderTop: att.length > 0 ? `1px solid ${COLORS.border}` : "none", paddingTop: att.length > 0 ? 20 : 0 }}>
                          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 12 }}>
                            <h4 style={{ color: COLORS.textMuted, fontSize: 12, fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.8, margin: 0 }}>Result Detail</h4>
                            <div style={{ display: "flex", gap: 12 }}>
                              <span style={{ fontSize: 11, color: COLORS.textDim }}>Avg MST: <strong style={{ color: COLORS.chartColors[0], fontFamily: "'JetBrains Mono', monospace" }}>{avgMST}/30</strong></span>
                              <span style={{ fontSize: 11, color: COLORS.textDim }}>Avg Theory: <strong style={{ color: COLORS.chartColors[1], fontFamily: "'JetBrains Mono', monospace" }}>{avgTheory}</strong></span>
                              <span style={{ fontSize: 11, color: COLORS.textDim }}>Avg Final: <strong style={{ color: avgFinal >= 40 ? COLORS.success : COLORS.danger, fontFamily: "'JetBrains Mono', monospace" }}>{avgFinal}</strong></span>
                            </div>
                          </div>
                          <table style={{ width: "100%", borderCollapse: "collapse" }}>
                            <thead>
                              <tr>{["Subject", "Sem", "MST /30", "Assign", "Attend", "CA /20", "End Term /50", "Lab", "Theory", "Final"].map(h => (
                                <th key={h} style={{
                                  padding: "6px 8px", textAlign: h === "Subject" ? "left" : "center", color: COLORS.textMuted, fontSize: 9,
                                  fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.4, borderBottom: `1px solid ${COLORS.border}`,
                                }}>{h}</th>
                              ))}</tr>
                            </thead>
                            <tbody>
                              {studentMarks.map((m, i) => (
                                <tr key={i} style={{ borderBottom: `1px solid ${COLORS.border}22` }}>
                                  <td style={{ padding: "6px 8px", color: COLORS.white, fontSize: 12, fontWeight: 500 }}>{m.subject}</td>
                                  <td style={{ padding: "6px 8px", textAlign: "center", color: COLORS.textDim, fontSize: 11 }}>{m.semester || "—"}</td>
                                  <td style={{ padding: "6px 8px", textAlign: "center", fontFamily: "'JetBrains Mono', monospace", fontSize: 12, fontWeight: 600, color: m.mstMarks < 12 ? COLORS.danger : COLORS.white }}>{m.mstMarks}</td>
                                  <td style={{ padding: "6px 8px", textAlign: "center", fontFamily: "'JetBrains Mono', monospace", fontSize: 12, color: COLORS.textMuted }}>{m.assignments}</td>
                                  <td style={{ padding: "6px 8px", textAlign: "center", fontFamily: "'JetBrains Mono', monospace", fontSize: 12, color: COLORS.textMuted }}>{m.attendanceScore}</td>
                                  <td style={{ padding: "6px 8px", textAlign: "center", fontFamily: "'JetBrains Mono', monospace", fontSize: 12, fontWeight: 600, color: m.caTotal < 8 ? COLORS.danger : COLORS.accent }}>{m.caTotal}</td>
                                  <td style={{ padding: "6px 8px", textAlign: "center", fontFamily: "'JetBrains Mono', monospace", fontSize: 12, color: COLORS.textMuted }}>{m.endTerm || 0}</td>
                                  <td style={{ padding: "6px 8px", textAlign: "center", fontFamily: "'JetBrains Mono', monospace", fontSize: 12 }}>
                                    {m.hasLab ? (
                                      <span style={{ display: "inline-flex", alignItems: "center", gap: 4 }}>
                                        <span style={{ fontSize: 9, color: COLORS.accent, fontWeight: 600, background: COLORS.accentGlow, padding: "1px 5px", borderRadius: 4 }}>{m.labSubject}</span>
                                        <span style={{ fontWeight: 600, color: COLORS.textMuted }}>{m.practical}</span>
                                      </span>
                                    ) : <span style={{ color: COLORS.textDim, fontSize: 10 }}>—</span>}
                                  </td>
                                  <td style={{ padding: "6px 8px", textAlign: "center", fontFamily: "'JetBrains Mono', monospace", fontSize: 12, fontWeight: 700, color: COLORS.chartColors[1] }}>{m.overallTheory}</td>
                                  <td style={{ padding: "6px 8px", textAlign: "center", fontFamily: "'JetBrains Mono', monospace", fontSize: 13, fontWeight: 800, color: (m.finalMarks || 0) < 40 ? COLORS.danger : (m.finalMarks || 0) >= 60 ? COLORS.success : COLORS.warning }}>{m.finalMarks}</td>
                                </tr>
                              ))}
                            </tbody>
                          </table>
                        </div>
                      );
                    })()}
                  </div>
                ) : (
                  <div style={{ padding: 24, textAlign: "center", color: COLORS.textDim, background: COLORS.bg, borderRadius: 12 }}>
                    No attendance or result records found for this student{studentDetailSem !== "All" ? ` in Semester ${studentDetailSem}` : ""}
                  </div>
                )}
                {hasAnyData && (
                  <div style={{ display: "flex", justifyContent: "flex-end", gap: 8, marginTop: 16 }}>
                    <Button variant="secondary" size="sm" icon={<Icons.Download />}
                      onClick={() => { const doc = generateStudentPDF(s.name); doc.save(`${s.id}_${s.name.replace(/\s+/g, '_')}_report.pdf`); }}>
                      Download PDF
                    </Button>
                    <Button variant="secondary" size="sm" icon={<Icons.Print />}
                      onClick={() => printContent("student-detail-print", `${s.name} - Student Report`)}>
                      Print Report
                    </Button>
                  </div>
                )}
              </div>
            );
          })()}
        </Modal>

        {/* Edit Student Modal */}
        <Modal isOpen={!!showEditStudent} onClose={() => { setShowEditStudent(null); setEditStudent(null); }} title="Edit Student" width={600}>
          {editStudent && (
            <>
              <Input label="Student ID" placeholder="Student ID" value={editStudent.id}
                onChange={e => setEditStudent(p => ({ ...p, id: e.target.value }))} />
              <Input label="Full Name" placeholder="Student name" value={editStudent.name}
                onChange={e => setEditStudent(p => ({ ...p, name: e.target.value }))} />
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
                <Select label="Program" value={editStudent.program}
                  onChange={e => setEditStudent(p => ({ ...p, program: e.target.value }))}
                  options={PROGRAMS} />
                <Select label="Batch" value={editStudent.batch}
                  onChange={e => setEditStudent(p => ({ ...p, batch: e.target.value }))}
                  options={BATCHES} />
              </div>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
                <Input label="Email" type="email" placeholder="student@email.com" value={editStudent.email}
                  onChange={e => setEditStudent(p => ({ ...p, email: e.target.value }))} />
                <Input label="Phone" placeholder="Phone number" value={editStudent.phone}
                  onChange={e => setEditStudent(p => ({ ...p, phone: e.target.value }))} />
              </div>
              <div style={{ color: COLORS.textMuted, fontSize: 11, fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.8, marginBottom: 10, marginTop: 4 }}>Optional Details</div>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
                <Input label="Father's Name" placeholder="Father's name" value={editStudent.fatherName || ""}
                  onChange={e => setEditStudent(p => ({ ...p, fatherName: e.target.value }))} />
                <Input label="Mother's Name" placeholder="Mother's name" value={editStudent.motherName || ""}
                  onChange={e => setEditStudent(p => ({ ...p, motherName: e.target.value }))} />
              </div>
              <Input label="Aadhar ID" placeholder="XXXX-XXXX-XXXX" value={editStudent.aadharId || ""}
                onChange={e => setEditStudent(p => ({ ...p, aadharId: e.target.value }))} />
              <div style={{ display: "flex", gap: 10, justifyContent: "flex-end", marginTop: 8 }}>
                <Button variant="secondary" onClick={() => { setShowEditStudent(null); setEditStudent(null); }}>Cancel</Button>
                <Button variant="primary" icon={<Icons.Check />} onClick={saveEditStudent} disabled={!editStudent.name}>Save Changes</Button>
              </div>
            </>
          )}
        </Modal>

        {/* Subject Mismatch Resolution Modal */}
        <Modal isOpen={!!subjectMismatch} onClose={() => setSubjectMismatch(null)} title="Subject Mismatch — Resolve Before Import" width={720}>
          {subjectMismatch && (
            <div>
              <div style={{
                padding: "12px 16px", borderRadius: 10, marginBottom: 16,
                background: COLORS.warning + "14", border: `1px solid ${COLORS.warning}33`,
              }}>
                <div style={{ color: COLORS.warning, fontSize: 13, fontWeight: 600, marginBottom: 4 }}>
                  ⚠️ {subjectMismatch.unmatched.length} subject(s) from the uploaded file don't match any registered subject.
                </div>
                <div style={{ color: COLORS.textMuted, fontSize: 12 }}>
                  {subjectMismatch.matched.length} records matched successfully. Please resolve the mismatches below.
                </div>
              </div>

              <div style={{ maxHeight: 400, overflowY: "auto", marginBottom: 20 }}>
                {subjectMismatch.unmatched.map((um, idx) => (
                  <div key={idx} style={{
                    background: COLORS.bg, borderRadius: 12, padding: 16, border: `1px solid ${COLORS.border}`,
                    marginBottom: 10,
                  }}>
                    <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 10 }}>
                      <div>
                        <span style={{ color: COLORS.danger, fontWeight: 600, fontSize: 14 }}>"{um.subject}"</span>
                        <span style={{ color: COLORS.textDim, fontSize: 12, marginLeft: 8 }}>
                          {um.program} / {um.batch} / {um.term}
                        </span>
                      </div>
                      <Badge text={`${um.records.length} records`} color={COLORS.warning} />
                    </div>
                    <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
                      <span style={{ color: COLORS.textMuted, fontSize: 12, fontWeight: 600, whiteSpace: "nowrap" }}>Map to:</span>
                      <select
                        value={um.mapping || ""}
                        onChange={e => {
                          setSubjectMismatch(prev => {
                            const copy = { ...prev, unmatched: [...prev.unmatched] };
                            copy.unmatched[idx] = { ...copy.unmatched[idx], mapping: e.target.value };
                            return copy;
                          });
                        }}
                        style={{
                          flex: 1, padding: "8px 12px", background: COLORS.card, border: `1px solid ${COLORS.border}`,
                          borderRadius: 8, color: COLORS.text, fontSize: 13, cursor: "pointer", outline: "none",
                        }}
                      >
                        <option value="">— Skip (Import As-Is) —</option>
                        {um.possibleMatches.map(pm => (
                          <option key={pm} value={pm}>{pm}</option>
                        ))}
                      </select>
                    </div>
                  </div>
                ))}
              </div>

              <div style={{ display: "flex", gap: 10 }}>
                <Button variant="primary" style={{ flex: 1 }} onClick={() => {
                  const allRecords = [...subjectMismatch.matched];
                  subjectMismatch.unmatched.forEach(um => {
                    um.records.forEach(rec => {
                      if (um.mapping) {
                        allRecords.push({ ...rec, subject: um.mapping });
                      } else {
                        allRecords.push(rec); // import as-is
                      }
                    });
                  });
                  setAttendance(prev => [...prev, ...allRecords]);
                  const remapped = subjectMismatch.unmatched.filter(u => u.mapping).length;
                  setUploadStatus({
                    type: "success",
                    msg: `Uploaded ${allRecords.length} records. ${remapped} subject(s) remapped, ${subjectMismatch.unmatched.length - remapped} imported as-is.`,
                  });
                  setTimeout(() => setUploadStatus(null), 6000);
                  setSubjectMismatch(null);
                }}>
                  <Icons.Check /> Confirm & Import All ({subjectMismatch.matched.length + subjectMismatch.unmatched.reduce((s, u) => s + u.records.length, 0)} records)
                </Button>
                <Button variant="secondary" onClick={() => setSubjectMismatch(null)}>Cancel</Button>
              </div>
            </div>
          )}
        </Modal>

        {/* Clear Data Confirmation Modal */}
        <Modal isOpen={!!showClearConfirm} onClose={() => setShowClearConfirm(null)} title="Clear Data" width={420}>
          <div style={{ textAlign: "center", padding: "8px 0 20px" }}>
            <div style={{ color: COLORS.danger, marginBottom: 16 }}>
              <svg width="48" height="48" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round"><path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z" /><line x1="12" y1="9" x2="12" y2="13" /><line x1="12" y1="17" x2="12.01" y2="17" /></svg>
            </div>
            <h3 style={{ color: COLORS.white, fontSize: 18, fontWeight: 600, margin: "0 0 8px" }}>Are you sure?</h3>
            <p style={{ color: COLORS.textMuted, fontSize: 14, margin: 0, lineHeight: 1.5 }}>This will permanently delete all data. This action cannot be undone.</p>
          </div>
          <div style={{ display: "flex", gap: 8, marginBottom: 8 }}>
            <Button variant="danger" style={{ flex: 1 }} onClick={() => clearData("students")} icon={<Icons.Students />}>Clear Students</Button>
            <Button variant="danger" style={{ flex: 1 }} onClick={() => clearData("attendance")} icon={<Icons.Upload />}>Clear Attendance</Button>
          </div>
          <Button variant="danger" style={{ width: "100%" }} onClick={() => clearData("all")} icon={<Icons.Trash />}>Clear All Data</Button>
          <div style={{ marginTop: 12 }}>
            <Button variant="secondary" style={{ width: "100%" }} onClick={() => setShowClearConfirm(null)}>Cancel</Button>
          </div>
        </Modal>

        {/* Bulk Email Reports Modal */}
        <Modal isOpen={showBulkEmail} onClose={() => setShowBulkEmail(false)} title="Bulk Email / Download Reports" width={520}>
          <div style={{ marginBottom: 20 }}>
            <p style={{ color: COLORS.textMuted, fontSize: 13, margin: "0 0 16px", lineHeight: 1.6 }}>
              Generate individual PDF attendance reports and email them to students. Select a course to filter, or choose "All" for everyone.
            </p>
            <div style={{ display: "flex", gap: 6, marginBottom: 16, flexWrap: "wrap" }}>
              {["All", ...PROGRAMS].map(p => (
                <button key={p} onClick={() => setBulkEmailProgram(p)} style={{
                  padding: "7px 18px", borderRadius: 8, border: "none", cursor: "pointer", fontSize: 12,
                  fontWeight: bulkEmailProgram === p ? 600 : 400,
                  background: bulkEmailProgram === p ? COLORS.accent : COLORS.bg,
                  color: bulkEmailProgram === p ? COLORS.white : COLORS.textMuted,
                  border: `1px solid ${bulkEmailProgram === p ? COLORS.accent : COLORS.border}`,
                }}>{p}</button>
              ))}
            </div>

            {(() => {
              const filtered = bulkEmailProgram === "All" ? students : students.filter(s => s.program === bulkEmailProgram);
              const withAtt = filtered.filter(s => attendance.some(a => a.studentName === s.name && a.program === s.program && String(a.batch) === String(s.batch)));
              const withEmail = withAtt.filter(s => s.email);
              return (
                <div style={{ background: COLORS.bg, borderRadius: 12, padding: 16, border: `1px solid ${COLORS.border}`, marginBottom: 16 }}>
                  <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 12, textAlign: "center" }}>
                    <div>
                      <div style={{ color: COLORS.accent, fontSize: 24, fontWeight: 700, fontFamily: "'JetBrains Mono', monospace" }}>{filtered.length}</div>
                      <div style={{ color: COLORS.textMuted, fontSize: 11, textTransform: "uppercase" }}>Total Students</div>
                    </div>
                    <div>
                      <div style={{ color: COLORS.success, fontSize: 24, fontWeight: 700, fontFamily: "'JetBrains Mono', monospace" }}>{withAtt.length}</div>
                      <div style={{ color: COLORS.textMuted, fontSize: 11, textTransform: "uppercase" }}>With Attendance</div>
                    </div>
                    <div>
                      <div style={{ color: COLORS.warning, fontSize: 24, fontWeight: 700, fontFamily: "'JetBrains Mono', monospace" }}>{withEmail.length}</div>
                      <div style={{ color: COLORS.textMuted, fontSize: 11, textTransform: "uppercase" }}>With Email</div>
                    </div>
                  </div>
                </div>
              );
            })()}

            <div style={{ display: "flex", gap: 10, flexDirection: "column" }}>
              <Button variant="primary" style={{ width: "100%" }}
                onClick={() => bulkDownloadReports(bulkEmailProgram)}
                disabled={emailSending}>
                <Icons.Download /> Download All PDFs ({bulkEmailProgram})
              </Button>
              <Button variant="secondary" style={{ width: "100%", background: COLORS.accent + "18", color: COLORS.accent, border: `1px solid ${COLORS.accent}44` }}
                onClick={() => bulkEmailReports(bulkEmailProgram)}
                disabled={emailSending}>
                ✉ Download PDFs & Open Email ({bulkEmailProgram})
              </Button>
              <p style={{ color: COLORS.textDim, fontSize: 11, margin: "4px 0 0", lineHeight: 1.5, textAlign: "center" }}>
                PDFs are downloaded to your system. The email button also opens your email client with all student addresses pre-filled — attach the PDFs manually.
              </p>
            </div>
          </div>
          <Button variant="secondary" style={{ width: "100%" }} onClick={() => setShowBulkEmail(false)}>Close</Button>
        </Modal>
      </div >
    </div >
  );
}
