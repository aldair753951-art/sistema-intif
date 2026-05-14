/**
 * @file INTIF_Sistema.jsx
 * @description Sistema de Gestión de Asistencia - Instituto Técnico Isabel Flores
 * @version 3.0.0 - Avance 2
 * @author Proyecto Integrador I - UTP 2026
 */

import { useState, useMemo, useEffect } from "react";
import jsPDF from "jspdf";
import autoTable from "jspdf-autotable";
import * as XLSX from "xlsx";

// ─── API BASE ────────────────────────────────────────────────────────────────
const API = "http://localhost:5000/api";

// ─── DATOS FALLBACK (si el backend no responde) ──────────────────────────────
const USUARIOS_LOCAL = [
  { id: 1, usuario: "mrodriguez", contrasena: "docente123", rol: "docente", nombre: "María Rodríguez" },
  { id: 2, usuario: "jperez", contrasena: "docente123", rol: "docente", nombre: "Jorge Pérez" },
  { id: 3, usuario: "admin", contrasena: "admin123", rol: "administrativo", nombre: "Ana Torres" },
  { id: 4, usuario: "aperez", contrasena: "alumno123", rol: "alumno", nombre: "Ana Pérez" },
];

const CURSOS_LOCAL = [
  { id: 1, nombre: "Diseño Industrial A", docente_id: 1, horario: "08:00 - 10:00", dias: "Lun/Mié/Vie", capacidad: 28 },
  { id: 2, nombre: "Cosmetología B", docente_id: 2, horario: "10:00 - 12:00", dias: "Mar/Jue", capacidad: 25 },
  { id: 3, nombre: "Barber Shop Básico", docente_id: 2, horario: "14:00 - 16:00", dias: "Lun/Mié", capacidad: 20 },
  { id: 4, nombre: "Serigrafía y Estampado", docente_id: 1, horario: "16:00 - 18:00", dias: "Mar/Vie", capacidad: 22 },
];

const ALUMNOS_LOCAL = [
  { id: 1, nombre: "Ana Pérez", codigo: "13880", dni: "76543210", programa: "Diseño Industrial A", usuario_id: 4 },
  { id: 2, nombre: "Luis Rojas", codigo: "13285", dni: "76543211", programa: "Cosmetología B", usuario_id: null },
  { id: 3, nombre: "Juan Díaz", codigo: "13284", dni: "76543212", programa: "Diseño Industrial A", usuario_id: null },
  { id: 4, nombre: "María Soto", codigo: "13286", dni: "76543213", programa: "Diseño Industrial A", usuario_id: null },
  { id: 5, nombre: "Carlos López", codigo: "13290", dni: "76543214", programa: "Barber Shop Básico", usuario_id: null },
  { id: 6, nombre: "Sofía Martínez", codigo: "13292", dni: "76543215", programa: "Cosmetología B", usuario_id: null },
];

const MATRICULAS_LOCAL = [
  { id: 1, alumno_id: 1, curso_id: 1, fecha: "2026-01-15", estado: "Activo" },
  { id: 2, alumno_id: 2, curso_id: 2, fecha: "2026-01-15", estado: "Activo" },
  { id: 3, alumno_id: 3, curso_id: 1, fecha: "2026-01-16", estado: "Activo" },
  { id: 4, alumno_id: 4, curso_id: 1, fecha: "2026-01-16", estado: "Activo" },
  { id: 5, alumno_id: 5, curso_id: 3, fecha: "2026-01-17", estado: "Activo" },
  { id: 6, alumno_id: 6, curso_id: 2, fecha: "2026-01-17", estado: "Activo" },
];

const ASISTENCIAS_LOCAL = [
  { id: 1, alumno_id: 1, curso_id: 1, fecha: "2026-04-01", estado: "Asistió", observacion: "" },
  { id: 2, alumno_id: 3, curso_id: 1, fecha: "2026-04-01", estado: "Asistió", observacion: "" },
  { id: 3, alumno_id: 4, curso_id: 1, fecha: "2026-04-01", estado: "Falta", observacion: "" },
  { id: 4, alumno_id: 1, curso_id: 1, fecha: "2026-04-03", estado: "Asistió", observacion: "" },
  { id: 5, alumno_id: 3, curso_id: 1, fecha: "2026-04-03", estado: "Falta", observacion: "" },
  { id: 6, alumno_id: 4, curso_id: 1, fecha: "2026-04-03", estado: "Asistió", observacion: "" },
  { id: 7, alumno_id: 2, curso_id: 2, fecha: "2026-04-02", estado: "Asistió", observacion: "" },
  { id: 8, alumno_id: 6, curso_id: 2, fecha: "2026-04-02", estado: "Tardanza", observacion: "" },
];

const DOCENTES_LOCAL = [
  { id: 1, nombre: "María Rodríguez", dni: "45678901", especialidad: "Diseño Industrial", telefono: "987654321", email: "mrodriguez@intif.pe", estado: "Activo" },
  { id: 2, nombre: "Jorge Pérez", dni: "45678902", especialidad: "Cosmetología", telefono: "987654322", email: "jperez@intif.pe", estado: "Activo" },
];

// ─── UTILIDADES ──────────────────────────────────────────────────────────────
const hoy = () => new Date().toISOString().split("T")[0];
const fmtFecha = (f) => f ? f.split("-").reverse().join("/") : "-";
const colorEstado = { "Asistió": "#16a34a", "Falta": "#dc2626", "Tardanza": "#d97706", "Justificado": "#2563eb", "Activo": "#16a34a" };
const bgEstado = { "Asistió": "#dcfce7", "Falta": "#fee2e2", "Tardanza": "#fef3c7", "Justificado": "#dbeafe", "Activo": "#dcfce7" };

// ─── COMPONENTES AUXILIARES ──────────────────────────────────────────────────
const Badge = ({ estado }) => (
  <span style={{ background: bgEstado[estado] || "#f3f4f6", color: colorEstado[estado] || "#374151", padding: "2px 10px", borderRadius: 12, fontSize: 12, fontWeight: 600 }}>
    {estado}
  </span>
);

const Card = ({ children, style = {} }) => (
  <div style={{ background: "#fff", borderRadius: 12, border: "1px solid #e5e7eb", padding: "1.25rem", ...style }}>
    {children}
  </div>
);

const StatCard = ({ label, value, color = "#1e40af", icon }) => (
  <div style={{ background: "#f8fafc", borderRadius: 10, padding: "1rem 1.25rem", border: "1px solid #e2e8f0", textAlign: "center" }}>
    <div style={{ fontSize: 28, marginBottom: 4 }}>{icon}</div>
    <div style={{ fontSize: 26, fontWeight: 700, color }}>{value}</div>
    <div style={{ fontSize: 12, color: "#64748b", marginTop: 2 }}>{label}</div>
  </div>
);

const Modal = ({ title, children, onClose }) => (
  <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.4)", zIndex: 1000, display: "flex", alignItems: "center", justifyContent: "center" }}>
    <div style={{ background: "#fff", borderRadius: 16, padding: "2rem", minWidth: 380, maxWidth: 520, width: "90%", boxShadow: "0 20px 60px rgba(0,0,0,0.2)" }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "1.5rem" }}>
        <h3 style={{ margin: 0, fontSize: 18, color: "#1e293b" }}>{title}</h3>
        <button onClick={onClose} style={{ border: "none", background: "none", fontSize: 22, cursor: "pointer", color: "#94a3b8" }}>×</button>
      </div>
      {children}
    </div>
  </div>
);

const Btn = ({ children, onClick, color = "#1e40af", outline = false, small = false, disabled = false }) => (
  <button onClick={onClick} disabled={disabled} style={{
    background: outline ? "transparent" : color, color: outline ? color : "#fff",
    border: `1.5px solid ${color}`, borderRadius: 8,
    padding: small ? "4px 12px" : "8px 18px", fontSize: small ? 12 : 14,
    cursor: disabled ? "not-allowed" : "pointer", fontWeight: 600,
    opacity: disabled ? 0.5 : 1, transition: "all 0.15s"
  }}>
    {children}
  </button>
);

const Input = ({ label, value, onChange, type = "text", placeholder = "" }) => (
  <div style={{ marginBottom: "1rem" }}>
    <label style={{ fontSize: 12, fontWeight: 600, color: "#374151", display: "block", marginBottom: 6 }}>{label}</label>
    <input type={type} value={value} onChange={onChange} placeholder={placeholder}
      style={{ width: "100%", padding: "9px 12px", borderRadius: 8, border: "1.5px solid #e2e8f0", fontSize: 14, boxSizing: "border-box", fontFamily: "inherit" }} />
  </div>
);

// ─── EXPORTAR PDF ────────────────────────────────────────────────────────────
const exportarPDF = (titulo, columnas, filas) => {
  const doc = new jsPDF();
  doc.setFontSize(16);
  doc.setTextColor(30, 41, 59);
  doc.text("INTIF - " + titulo, 14, 18);
  doc.setFontSize(10);
  doc.setTextColor(100, 116, 139);
  doc.text("Instituto Técnico Isabel Flores · " + new Date().toLocaleDateString("es-PE"), 14, 26);
  autoTable(doc, {
    head: [columnas],
    body: filas,
    startY: 32,
    styles: { fontSize: 9, cellPadding: 3 },
    headStyles: { fillColor: [30, 64, 175], textColor: 255, fontStyle: "bold" },
    alternateRowStyles: { fillColor: [248, 250, 252] },
  });
  doc.save(`INTIF_${titulo.replace(/ /g, "_")}_${hoy()}.pdf`);
};

// ─── EXPORTAR EXCEL ──────────────────────────────────────────────────────────
const exportarExcel = (titulo, columnas, filas) => {
  const ws = XLSX.utils.aoa_to_sheet([columnas, ...filas]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, titulo.slice(0, 31));
  XLSX.writeFile(wb, `INTIF_${titulo.replace(/ /g, "_")}_${hoy()}.xlsx`);
};

// ─── LOGIN ───────────────────────────────────────────────────────────────────
function Login({ onLogin }) {
  const [rol, setRol] = useState("docente");
  const [usuario, setUsuario] = useState("");
  const [contrasena, setContrasena] = useState("");
  const [error, setError] = useState("");
  const [cargando, setCargando] = useState(false);

  const credencialesDemo = {
    docente: "mrodriguez / docente123",
    administrativo: "admin / admin123",
    alumno: "aperez / alumno123",
  };

  const handleLogin = async () => {
    setCargando(true);
    setError("");
    try {
      const respuesta = await fetch(`${API}/usuarios`);
      if (!respuesta.ok) throw new Error("Backend no disponible");
      const usuariosBD = await respuesta.json();
      const user = usuariosBD.find(u =>
        u.usuario === usuario && u.contrasena === contrasena && u.rol === rol
      );
      if (user) { onLogin(user); }
      else { setError("Credenciales inválidas para este rol."); }
    } catch {
      // Fallback a datos locales
      const user = USUARIOS_LOCAL.find(u =>
        u.usuario === usuario && u.contrasena === contrasena && u.rol === rol
      );
      if (user) { onLogin(user); }
      else { setError("Credenciales inválidas para este rol."); }
    } finally {
      setCargando(false);
    }
  };

  const coloresRol = { docente: "#7c3aed", administrativo: "#0f766e", alumno: "#b45309" };

  return (
    <div style={{ minHeight: "100vh", background: "linear-gradient(135deg, #1e1b4b 0%, #312e81 50%, #4c1d95 100%)", display: "flex", alignItems: "center", justifyContent: "center", fontFamily: "'Segoe UI', sans-serif" }}>
      <div style={{ display: "flex", gap: 0, borderRadius: 20, overflow: "hidden", boxShadow: "0 25px 80px rgba(0,0,0,0.4)", maxWidth: 800, width: "95%" }}>
        <div style={{ background: "rgba(255,255,255,0.08)", padding: "3rem 2.5rem", flex: 1, color: "#fff", display: "flex", flexDirection: "column", justifyContent: "center" }}>
          <div style={{ fontSize: 42, fontWeight: 900, letterSpacing: -1, marginBottom: 8 }}>INTIF</div>
          <div style={{ fontSize: 14, opacity: 0.8, marginBottom: "2rem" }}>Instituto Técnico Isabel Flores</div>
          {["Gestión académica integral", "Control de asistencias en tiempo real", "Plataforma segura y confiable", "Módulo de matrícula digital", "Reportes PDF y Excel"].map(t => (
            <div key={t} style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 12, fontSize: 13, opacity: 0.85 }}>
              <span style={{ color: "#a78bfa" }}>✓</span> {t}
            </div>
          ))}
          <div style={{ marginTop: "2rem", background: "rgba(255,255,255,0.1)", borderRadius: 10, padding: "1rem", fontSize: 11, opacity: 0.7 }}>
            <div style={{ fontWeight: 600, marginBottom: 6 }}>Credenciales de demo:</div>
            {Object.entries(credencialesDemo).map(([r, c]) => (
              <div key={r}><strong>{r}:</strong> {c}</div>
            ))}
          </div>
        </div>
        <div style={{ background: "#fff", padding: "3rem 2.5rem", flex: 1, display: "flex", flexDirection: "column", justifyContent: "center" }}>
          <h2 style={{ margin: "0 0 0.25rem", fontSize: 24, color: "#1e293b" }}>Iniciar sesión</h2>
          <p style={{ margin: "0 0 1.75rem", fontSize: 13, color: "#64748b" }}>Selecciona tu rol e ingresa tus credenciales</p>
          <div style={{ display: "flex", gap: 8, marginBottom: "1.5rem" }}>
            {["docente", "administrativo", "alumno"].map(r => (
              <button key={r} onClick={() => { setRol(r); setError(""); }} style={{
                flex: 1, padding: "8px 4px", borderRadius: 8, border: "2px solid",
                borderColor: rol === r ? coloresRol[r] : "#e2e8f0",
                background: rol === r ? coloresRol[r] : "#f8fafc",
                color: rol === r ? "#fff" : "#64748b",
                fontSize: 11, fontWeight: 600, cursor: "pointer", textTransform: "capitalize", transition: "all 0.2s"
              }}>
                {r === "docente" ? "👨‍🏫" : r === "administrativo" ? "👩‍💼" : "👩‍🎓"} {r.charAt(0).toUpperCase() + r.slice(1)}
              </button>
            ))}
          </div>
          <Input label="Usuario" value={usuario} onChange={e => { setUsuario(e.target.value); setError(""); }} placeholder="Ingresa tu usuario" />
          <Input label="Contraseña" value={contrasena} onChange={e => { setContrasena(e.target.value); setError(""); }} type="password" placeholder="Ingresa tu contraseña" />
          {error && <div style={{ background: "#fee2e2", color: "#dc2626", padding: "8px 12px", borderRadius: 8, fontSize: 12, marginBottom: "1rem" }}>{error}</div>}
          <button onClick={handleLogin} disabled={cargando} style={{
            width: "100%", padding: "12px", background: coloresRol[rol], color: "#fff",
            border: "none", borderRadius: 10, fontSize: 15, fontWeight: 700, cursor: "pointer"
          }}>
            {cargando ? "Verificando..." : "Ingresar al Sistema"}
          </button>
          <p style={{ textAlign: "center", fontSize: 11, color: "#94a3b8", marginTop: "1.5rem" }}>
            SGA-INTIF v3.0 · Universidad Tecnológica del Perú
          </p>
        </div>
      </div>
    </div>
  );
}

// ─── SIDEBAR ─────────────────────────────────────────────────────────────────
function Sidebar({ usuario, vista, setVista, onLogout }) {
  const menusRol = {
    docente: [
      { id: "dashboard", label: "Dashboard", icon: "🏠" },
      { id: "asistencia", label: "Registrar Asistencia", icon: "✅" },
      { id: "mis-cursos", label: "Mis Cursos", icon: "📚" },
      { id: "reportes", label: "Reportes", icon: "📊" },
    ],
    administrativo: [
      { id: "dashboard", label: "Dashboard", icon: "🏠" },
      { id: "matriculas", label: "Matrículas", icon: "📋" },
      { id: "alumnos", label: "Alumnos", icon: "👥" },
      { id: "docentes", label: "Docentes", icon: "👨‍🏫" },
      { id: "cursos", label: "Cursos", icon: "📚" },
      { id: "asistencia-admin", label: "Ver Asistencias", icon: "✅" },
      { id: "reportes", label: "Reportes", icon: "📊" },
    ],
    alumno: [
      { id: "dashboard", label: "Mi Perfil", icon: "🏠" },
      { id: "mi-asistencia", label: "Mi Asistencia", icon: "📅" },
      { id: "mis-notas", label: "Mis Notas", icon: "📝" },
    ],
  };

  const colores = { docente: "#7c3aed", administrativo: "#0f766e", alumno: "#b45309" };
  const color = colores[usuario.rol];
  const menus = menusRol[usuario.rol] || [];

  return (
    <div style={{ width: 240, background: "#1e293b", color: "#e2e8f0", display: "flex", flexDirection: "column", flexShrink: 0 }}>
      <div style={{ padding: "1.5rem", borderBottom: "1px solid #334155" }}>
        <div style={{ fontSize: 22, fontWeight: 900, color: "#fff" }}>INTIF</div>
        <div style={{ fontSize: 10, color: "#94a3b8", marginTop: 2 }}>Sistema de Gestión v3.0</div>
      </div>
      <div style={{ padding: "1rem 1.25rem", borderBottom: "1px solid #334155", display: "flex", alignItems: "center", gap: 10 }}>
        <div style={{ width: 38, height: 38, borderRadius: "50%", background: color, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 15, fontWeight: 700, color: "#fff", flexShrink: 0 }}>
          {usuario.nombre.split(" ").map(n => n[0]).join("").slice(0, 2)}
        </div>
        <div>
          <div style={{ fontSize: 13, fontWeight: 600, color: "#f1f5f9" }}>{usuario.nombre}</div>
          <div style={{ fontSize: 10, color: "#94a3b8", textTransform: "capitalize" }}>{usuario.rol}</div>
        </div>
      </div>
      <nav style={{ flex: 1, padding: "0.75rem" }}>
        {menus.map(m => (
          <button key={m.id} onClick={() => setVista(m.id)} style={{
            width: "100%", display: "flex", alignItems: "center", gap: 10,
            padding: "9px 12px", borderRadius: 8, border: "none", cursor: "pointer",
            background: vista === m.id ? color : "transparent",
            color: vista === m.id ? "#fff" : "#94a3b8",
            fontSize: 13, fontWeight: vista === m.id ? 600 : 400, marginBottom: 2,
            textAlign: "left", transition: "all 0.15s"
          }}>
            <span>{m.icon}</span> {m.label}
          </button>
        ))}
      </nav>
      <div style={{ padding: "1rem" }}>
        <button onClick={onLogout} style={{ width: "100%", padding: "9px", background: "transparent", border: "1px solid #334155", borderRadius: 8, color: "#94a3b8", cursor: "pointer", fontSize: 13 }}>
          🚪 Cerrar sesión
        </button>
      </div>
    </div>
  );
}

// ─── DASHBOARD DOCENTE ───────────────────────────────────────────────────────
function DashboardDocente({ usuario, alumnos, cursos, asistencias, matriculas }) {
  const misCursos = cursos.filter(c => c.docente_id === usuario.id || c.docenteId === usuario.id);
  const totalAsistencias = asistencias.filter(a => misCursos.some(c => c.id === (a.curso_id || a.cursoId)));
  const presentes = totalAsistencias.filter(a => a.estado === "Asistió").length;
  const pctAsist = totalAsistencias.length ? Math.round(presentes / totalAsistencias.length * 100) : 0;

  return (
    <div style={{ padding: "2rem", fontFamily: "'Segoe UI', sans-serif" }}>
      <h1 style={{ margin: "0 0 0.25rem", fontSize: 24, color: "#1e293b" }}>Bienvenido, {usuario.nombre.split(" ")[0]} 👋</h1>
      <p style={{ color: "#64748b", marginBottom: "1.5rem", fontSize: 14 }}>{new Date().toLocaleDateString("es-PE", { weekday: "long", year: "numeric", month: "long", day: "numeric" })}</p>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 12, marginBottom: "1.5rem" }}>
        <StatCard label="Mis cursos" value={misCursos.length} icon="📚" color="#7c3aed" />
        <StatCard label="Total alumnos" value={matriculas.filter(m => misCursos.some(c => c.id === (m.curso_id || m.cursoId))).length} icon="👥" color="#0284c7" />
        <StatCard label="Registros asistencia" value={totalAsistencias.length} icon="✅" color="#16a34a" />
        <StatCard label="% Asistencia" value={`${pctAsist}%`} icon="📊" color={pctAsist >= 80 ? "#16a34a" : "#dc2626"} />
      </div>
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: "1rem" }}>
        <Card>
          <h3 style={{ margin: "0 0 1rem", color: "#1e293b", fontSize: 16 }}>Mis cursos</h3>
          {misCursos.map(c => {
            const inscritos = matriculas.filter(m => (m.curso_id || m.cursoId) === c.id).length;
            return (
              <div key={c.id} style={{ padding: "10px 0", borderBottom: "1px solid #f1f5f9", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                <div>
                  <div style={{ fontWeight: 600, fontSize: 14 }}>{c.nombre}</div>
                  <div style={{ fontSize: 12, color: "#94a3b8" }}>{c.horario} · {c.dias}</div>
                </div>
                <span style={{ background: "#ede9fe", color: "#7c3aed", padding: "3px 10px", borderRadius: 12, fontSize: 12, fontWeight: 600 }}>{inscritos} alumnos</span>
              </div>
            );
          })}
          {misCursos.length === 0 && <p style={{ color: "#94a3b8", fontSize: 14 }}>No tienes cursos asignados.</p>}
        </Card>
        <Card>
          <h3 style={{ margin: "0 0 1rem", color: "#1e293b", fontSize: 16 }}>Últimos registros</h3>
          {totalAsistencias.slice(-5).reverse().map(a => {
            const alumno = alumnos.find(al => al.id === (a.alumno_id || a.alumnoId));
            return (
              <div key={a.id} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "7px 0", borderBottom: "1px solid #f1f5f9" }}>
                <span style={{ fontSize: 13 }}>{alumno?.nombre}</span>
                <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
                  <span style={{ fontSize: 11, color: "#94a3b8" }}>{fmtFecha(a.fecha)}</span>
                  <Badge estado={a.estado} />
                </div>
              </div>
            );
          })}
        </Card>
      </div>
    </div>
  );
}

// ─── REGISTRAR ASISTENCIA ────────────────────────────────────────────────────
function RegistrarAsistencia({ usuario, cursos, alumnos, matriculas, asistencias, setAsistencias }) {
  const misCursos = cursos.filter(c => c.docente_id === usuario.id || c.docenteId === usuario.id);
  const [cursoSel, setCursoSel] = useState(misCursos[0]?.id || "");
  const [fecha, setFecha] = useState(hoy());
  const [estados, setEstados] = useState({});
  const [guardado, setGuardado] = useState(false);

  const alumnosCurso = useMemo(() => {
    const ids = matriculas.filter(m => (m.curso_id || m.cursoId) === Number(cursoSel)).map(m => m.alumno_id || m.alumnoId);
    return alumnos.filter(a => ids.includes(a.id));
  }, [cursoSel, matriculas, alumnos]);

  const marcarTodos = (estado) => {
    const nuevo = {};
    alumnosCurso.forEach(a => { nuevo[a.id] = estado; });
    setEstados(nuevo);
  };

  const guardar = () => {
    const nuevos = alumnosCurso.map(a => ({
      id: Date.now() + a.id,
      alumno_id: a.id,
      curso_id: Number(cursoSel),
      fecha,
      estado: estados[a.id] || "Asistió",
      observacion: ""
    }));
    setAsistencias(prev => [
      ...prev.filter(a => !((a.curso_id || a.cursoId) === Number(cursoSel) && a.fecha === fecha)),
      ...nuevos
    ]);
    setGuardado(true);
    setTimeout(() => setGuardado(false), 3000);
  };

  const presentes = alumnosCurso.filter(a => (estados[a.id] || "Asistió") === "Asistió").length;

  return (
    <div style={{ padding: "2rem", fontFamily: "'Segoe UI', sans-serif" }}>
      <h2 style={{ margin: "0 0 1.5rem", fontSize: 22, color: "#1e293b" }}>Registrar asistencia</h2>
      <Card style={{ marginBottom: "1rem" }}>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: "1rem" }}>
          <div>
            <label style={{ fontSize: 12, fontWeight: 600, color: "#374151", display: "block", marginBottom: 6 }}>Curso</label>
            <select value={cursoSel} onChange={e => { setCursoSel(e.target.value); setEstados({}); }} style={{ width: "100%", padding: "9px 12px", borderRadius: 8, border: "1.5px solid #e2e8f0", fontSize: 14 }}>
              {misCursos.map(c => <option key={c.id} value={c.id}>{c.nombre}</option>)}
            </select>
          </div>
          <div>
            <label style={{ fontSize: 12, fontWeight: 600, color: "#374151", display: "block", marginBottom: 6 }}>Fecha</label>
            <input type="date" value={fecha} onChange={e => setFecha(e.target.value)} style={{ width: "100%", padding: "9px 12px", borderRadius: 8, border: "1.5px solid #e2e8f0", fontSize: 14, boxSizing: "border-box" }} />
          </div>
        </div>
      </Card>
      {alumnosCurso.length > 0 && (
        <Card>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "1rem" }}>
            <div style={{ fontSize: 14, color: "#64748b" }}>Presentes: <strong style={{ color: "#16a34a" }}>{presentes}</strong> / {alumnosCurso.length}</div>
            <div style={{ display: "flex", gap: 8 }}>
              <Btn onClick={() => marcarTodos("Asistió")} small color="#16a34a">✓ Todos presentes</Btn>
              <Btn onClick={() => marcarTodos("Falta")} small color="#dc2626">✗ Todos ausentes</Btn>
            </div>
          </div>
          <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 14 }}>
            <thead>
              <tr style={{ borderBottom: "2px solid #f1f5f9" }}>
                {["#", "Alumno", "Código", "Asistió", "Falta", "Tardanza", "Justificado"].map(h => (
                  <th key={h} style={{ padding: "8px 10px", textAlign: "left", fontSize: 12, color: "#64748b", fontWeight: 600 }}>{h}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {alumnosCurso.map((a, i) => {
                const est = estados[a.id] || "Asistió";
                return (
                  <tr key={a.id} style={{ borderBottom: "1px solid #f8fafc", background: i % 2 === 0 ? "#fff" : "#f8fafc" }}>
                    <td style={{ padding: "10px", color: "#94a3b8", fontSize: 12 }}>{i + 1}</td>
                    <td style={{ padding: "10px", fontWeight: 500 }}>{a.nombre}</td>
                    <td style={{ padding: "10px", color: "#64748b", fontSize: 13 }}>{a.codigo}</td>
                    {["Asistió", "Falta", "Tardanza", "Justificado"].map(op => (
                      <td key={op} style={{ padding: "10px", textAlign: "center" }}>
                        <input type="radio" name={`est-${a.id}`} checked={est === op} onChange={() => setEstados(prev => ({ ...prev, [a.id]: op }))} style={{ accentColor: colorEstado[op], width: 16, height: 16 }} />
                      </td>
                    ))}
                  </tr>
                );
              })}
            </tbody>
          </table>
          <div style={{ marginTop: "1.25rem", display: "flex", justifyContent: "flex-end", gap: 12, alignItems: "center" }}>
            {guardado && <span style={{ color: "#16a34a", fontSize: 14, fontWeight: 600 }}>✓ Asistencia guardada</span>}
            <Btn onClick={guardar} color="#7c3aed">💾 Guardar asistencia</Btn>
          </div>
        </Card>
      )}
      {alumnosCurso.length === 0 && cursoSel && (
        <Card><p style={{ textAlign: "center", color: "#94a3b8", padding: "2rem" }}>No hay alumnos matriculados en este curso.</p></Card>
      )}
    </div>
  );
}

// ─── DASHBOARD ADMIN ─────────────────────────────────────────────────────────
function DashboardAdmin({ alumnos, cursos, asistencias, matriculas, docentes }) {
  const presentes = asistencias.filter(a => a.estado === "Asistió").length;
  const pct = asistencias.length ? Math.round(presentes / asistencias.length * 100) : 0;

  return (
    <div style={{ padding: "2rem", fontFamily: "'Segoe UI', sans-serif" }}>
      <h1 style={{ margin: "0 0 0.25rem", fontSize: 24, color: "#1e293b" }}>Panel Administrativo</h1>
      <p style={{ color: "#64748b", marginBottom: "1.5rem", fontSize: 14 }}>Resumen general del instituto</p>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(5, 1fr)", gap: 12, marginBottom: "1.5rem" }}>
        <StatCard label="Alumnos activos" value={alumnos.length} icon="👥" color="#0284c7" />
        <StatCard label="Docentes" value={docentes.length} icon="👨‍🏫" color="#7c3aed" />
        <StatCard label="Cursos activos" value={cursos.length} icon="📚" color="#0f766e" />
        <StatCard label="Matrículas 2026" value={matriculas.length} icon="📋" color="#b45309" />
        <StatCard label="% Asistencia global" value={`${pct}%`} icon="📊" color={pct >= 80 ? "#16a34a" : "#dc2626"} />
      </div>
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: "1rem" }}>
        <Card>
          <h3 style={{ margin: "0 0 1rem", color: "#1e293b", fontSize: 16 }}>Ocupación por curso</h3>
          {cursos.map(c => {
            const inscritos = matriculas.filter(m => (m.curso_id || m.cursoId) === c.id).length;
            const pctOcup = Math.round(inscritos / c.capacidad * 100);
            return (
              <div key={c.id} style={{ marginBottom: 12 }}>
                <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 4 }}>
                  <span style={{ fontSize: 13, fontWeight: 500 }}>{c.nombre}</span>
                  <span style={{ fontSize: 12, color: "#64748b" }}>{inscritos}/{c.capacidad}</span>
                </div>
                <div style={{ background: "#f1f5f9", borderRadius: 4, height: 6 }}>
                  <div style={{ width: `${pctOcup}%`, background: pctOcup > 90 ? "#dc2626" : "#0f766e", height: "100%", borderRadius: 4 }} />
                </div>
              </div>
            );
          })}
        </Card>
        <Card>
          <h3 style={{ margin: "0 0 1rem", color: "#1e293b", fontSize: 16 }}>Asistencia por curso</h3>
          {cursos.map(c => {
            const asist = asistencias.filter(a => (a.curso_id || a.cursoId) === c.id);
            const p = asist.filter(a => a.estado === "Asistió").length;
            const pctC = asist.length ? Math.round(p / asist.length * 100) : 0;
            return (
              <div key={c.id} style={{ display: "flex", justifyContent: "space-between", padding: "8px 0", borderBottom: "1px solid #f1f5f9" }}>
                <span style={{ fontSize: 13 }}>{c.nombre}</span>
                <span style={{ fontSize: 13, fontWeight: 600, color: pctC >= 80 ? "#16a34a" : pctC >= 60 ? "#d97706" : "#dc2626" }}>{pctC}%</span>
              </div>
            );
          })}
        </Card>
      </div>
    </div>
  );
}

// ─── GESTIÓN DE ALUMNOS ──────────────────────────────────────────────────────
function GestionAlumnos({ alumnos, setAlumnos }) {
  const [modal, setModal] = useState(false);
  const [form, setForm] = useState({ nombre: "", dni: "", codigo: "", programa: "" });
  const [filtro, setFiltro] = useState("");
  const [error, setError] = useState("");
  const [msg, setMsg] = useState("");

  const setF = (k) => (e) => setForm(p => ({ ...p, [k]: e.target.value }));

  const guardar = async () => {
    setError("");
    if (!form.nombre || !form.dni || !form.codigo) { setError("Nombre, DNI y código son obligatorios."); return; }
    try {
      const res = await fetch(`${API}/alumnos`, {
        method: "POST", headers: { "Content-Type": "application/json" },
        body: JSON.stringify(form)
      });
      const data = await res.json();
      if (res.ok) {
        setAlumnos(prev => [...prev, { id: data.id || Date.now(), ...form, usuario_id: null }]);
        setModal(false); setForm({ nombre: "", dni: "", codigo: "", programa: "" });
        setMsg("Alumno registrado en la base de datos.");
        setTimeout(() => setMsg(""), 4000);
      } else { setError(data.mensaje || "Error al registrar."); }
    } catch {
      setAlumnos(prev => [...prev, { id: Date.now(), ...form, usuario_id: null }]);
      setModal(false); setForm({ nombre: "", dni: "", codigo: "", programa: "" });
      setMsg("Alumno registrado localmente.");
      setTimeout(() => setMsg(""), 4000);
    }
  };

  const eliminar = async (id) => {
    if (!window.confirm("¿Eliminar este alumno?")) return;
    try {
      await fetch(`${API}/alumnos/${id}`, { method: "DELETE" });
    } catch { }
    setAlumnos(prev => prev.filter(a => a.id !== id));
  };

  const alumnosFiltrados = alumnos.filter(a =>
    !filtro || a.nombre.toLowerCase().includes(filtro.toLowerCase()) || a.codigo?.includes(filtro) || a.dni?.includes(filtro)
  );

  return (
    <div style={{ padding: "2rem", fontFamily: "'Segoe UI', sans-serif" }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "1.5rem" }}>
        <div>
          <h2 style={{ margin: 0, fontSize: 22, color: "#1e293b" }}>Gestión de Alumnos</h2>
          <p style={{ margin: "4px 0 0", fontSize: 13, color: "#64748b" }}>{alumnos.length} alumnos registrados</p>
        </div>
        <Btn onClick={() => setModal(true)} color="#0284c7">+ Nuevo alumno</Btn>
      </div>
      {msg && <div style={{ background: "#dcfce7", color: "#16a34a", padding: "10px 14px", borderRadius: 8, marginBottom: "1rem", fontSize: 13, fontWeight: 600 }}>✓ {msg}</div>}
      <Card style={{ marginBottom: "1rem" }}>
        <input value={filtro} onChange={e => setFiltro(e.target.value)} placeholder="Buscar por nombre, código o DNI..." style={{ width: "100%", padding: "9px 14px", borderRadius: 8, border: "1.5px solid #e2e8f0", fontSize: 14, boxSizing: "border-box" }} />
      </Card>
      <Card>
        <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
          <thead>
            <tr style={{ borderBottom: "2px solid #f1f5f9" }}>
              {["Código", "Nombre completo", "DNI", "Programa", "Estado", "Acciones"].map(h => (
                <th key={h} style={{ padding: "8px 10px", textAlign: "left", fontSize: 11, color: "#64748b", fontWeight: 600 }}>{h}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {alumnosFiltrados.map((a, i) => (
              <tr key={a.id} style={{ borderBottom: "1px solid #f8fafc", background: i % 2 === 0 ? "#fff" : "#f8fafc" }}>
                <td style={{ padding: "10px", color: "#64748b", fontFamily: "monospace" }}>{a.codigo}</td>
                <td style={{ padding: "10px", fontWeight: 500 }}>{a.nombre}</td>
                <td style={{ padding: "10px", color: "#64748b" }}>{a.dni}</td>
                <td style={{ padding: "10px" }}>{a.programa || "—"}</td>
                <td style={{ padding: "10px" }}><Badge estado="Activo" /></td>
                <td style={{ padding: "10px" }}>
                  <Btn onClick={() => eliminar(a.id)} small color="#dc2626" outline>🗑 Eliminar</Btn>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
        {alumnosFiltrados.length === 0 && <p style={{ textAlign: "center", color: "#94a3b8", padding: "2rem" }}>No se encontraron alumnos.</p>}
      </Card>
      {modal && (
        <Modal title="Registrar nuevo alumno" onClose={() => { setModal(false); setError(""); }}>
          <Input label="Nombre completo" value={form.nombre} onChange={setF("nombre")} />
          <Input label="DNI (8 dígitos)" value={form.dni} onChange={setF("dni")} />
          <Input label="Código de alumno" value={form.codigo} onChange={setF("codigo")} />
          <Input label="Programa / Carrera" value={form.programa} onChange={setF("programa")} />
          {error && <div style={{ background: "#fee2e2", color: "#dc2626", padding: "8px 12px", borderRadius: 8, fontSize: 12, marginBottom: "1rem" }}>{error}</div>}
          <div style={{ display: "flex", gap: 10, justifyContent: "flex-end" }}>
            <Btn onClick={() => { setModal(false); setError(""); }} outline color="#64748b">Cancelar</Btn>
            <Btn onClick={guardar} color="#0284c7">Registrar</Btn>
          </div>
        </Modal>
      )}
    </div>
  );
}

// ─── GESTIÓN DE DOCENTES (NUEVO) ─────────────────────────────────────────────
function GestionDocentes({ docentes, setDocentes }) {
  const [modal, setModal] = useState(false);
  const [form, setForm] = useState({ nombre: "", dni: "", especialidad: "", telefono: "", email: "" });
  const [filtro, setFiltro] = useState("");
  const [error, setError] = useState("");
  const [msg, setMsg] = useState("");

  const setF = (k) => (e) => setForm(p => ({ ...p, [k]: e.target.value }));

  const guardar = async () => {
    setError("");
    if (!form.nombre || !form.dni) { setError("Nombre y DNI son obligatorios."); return; }
    if (form.dni.length !== 8) { setError("El DNI debe tener 8 dígitos."); return; }
    const duplicado = docentes.find(d => d.dni === form.dni);
    if (duplicado) { setError("Ya existe un docente con ese DNI."); return; }
    try {
      const res = await fetch(`${API}/docentes`, {
        method: "POST", headers: { "Content-Type": "application/json" },
        body: JSON.stringify(form)
      });
      const data = await res.json();
      if (res.ok) {
        setDocentes(prev => [...prev, { id: data.id || Date.now(), ...form, estado: "Activo" }]);
        setModal(false); setForm({ nombre: "", dni: "", especialidad: "", telefono: "", email: "" });
        setMsg("Docente registrado en la base de datos.");
        setTimeout(() => setMsg(""), 4000);
      } else { setError(data.mensaje || "Error al registrar."); }
    } catch {
      setDocentes(prev => [...prev, { id: Date.now(), ...form, estado: "Activo" }]);
      setModal(false); setForm({ nombre: "", dni: "", especialidad: "", telefono: "", email: "" });
      setMsg("Docente registrado localmente.");
      setTimeout(() => setMsg(""), 4000);
    }
  };

  const eliminar = async (id) => {
    if (!window.confirm("¿Eliminar este docente?")) return;
    try { await fetch(`${API}/docentes/${id}`, { method: "DELETE" }); } catch { }
    setDocentes(prev => prev.filter(d => d.id !== id));
  };

  const docentesFiltrados = docentes.filter(d =>
    !filtro || d.nombre.toLowerCase().includes(filtro.toLowerCase()) || d.especialidad?.toLowerCase().includes(filtro.toLowerCase()) || d.dni?.includes(filtro)
  );

  return (
    <div style={{ padding: "2rem", fontFamily: "'Segoe UI', sans-serif" }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "1.5rem" }}>
        <div>
          <h2 style={{ margin: 0, fontSize: 22, color: "#1e293b" }}>Gestión de Docentes</h2>
          <p style={{ margin: "4px 0 0", fontSize: 13, color: "#64748b" }}>{docentes.length} docentes registrados</p>
        </div>
        <Btn onClick={() => setModal(true)} color="#7c3aed">+ Nuevo docente</Btn>
      </div>
      {msg && <div style={{ background: "#dcfce7", color: "#16a34a", padding: "10px 14px", borderRadius: 8, marginBottom: "1rem", fontSize: 13, fontWeight: 600 }}>✓ {msg}</div>}
      <Card style={{ marginBottom: "1rem" }}>
        <input value={filtro} onChange={e => setFiltro(e.target.value)} placeholder="Buscar por nombre, especialidad o DNI..." style={{ width: "100%", padding: "9px 14px", borderRadius: 8, border: "1.5px solid #e2e8f0", fontSize: 14, boxSizing: "border-box" }} />
      </Card>
      <Card>
        <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
          <thead>
            <tr style={{ borderBottom: "2px solid #f1f5f9" }}>
              {["Nombre", "DNI", "Especialidad", "Teléfono", "Email", "Estado", "Acciones"].map(h => (
                <th key={h} style={{ padding: "8px 10px", textAlign: "left", fontSize: 11, color: "#64748b", fontWeight: 600 }}>{h}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {docentesFiltrados.map((d, i) => (
              <tr key={d.id} style={{ borderBottom: "1px solid #f8fafc", background: i % 2 === 0 ? "#fff" : "#f8fafc" }}>
                <td style={{ padding: "10px", fontWeight: 500 }}>{d.nombre}</td>
                <td style={{ padding: "10px", color: "#64748b", fontFamily: "monospace" }}>{d.dni}</td>
                <td style={{ padding: "10px" }}>{d.especialidad || "—"}</td>
                <td style={{ padding: "10px", color: "#64748b" }}>{d.telefono || "—"}</td>
                <td style={{ padding: "10px", color: "#0284c7" }}>{d.email || "—"}</td>
                <td style={{ padding: "10px" }}><Badge estado={d.estado || "Activo"} /></td>
                <td style={{ padding: "10px" }}>
                  <Btn onClick={() => eliminar(d.id)} small color="#dc2626" outline>🗑 Eliminar</Btn>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
        {docentesFiltrados.length === 0 && <p style={{ textAlign: "center", color: "#94a3b8", padding: "2rem" }}>No se encontraron docentes.</p>}
      </Card>
      {modal && (
        <Modal title="Registrar nuevo docente" onClose={() => { setModal(false); setError(""); }}>
          <Input label="Nombre completo *" value={form.nombre} onChange={setF("nombre")} />
          <Input label="DNI (8 dígitos) *" value={form.dni} onChange={setF("dni")} />
          <Input label="Especialidad" value={form.especialidad} onChange={setF("especialidad")} />
          <Input label="Teléfono" value={form.telefono} onChange={setF("telefono")} />
          <Input label="Email" value={form.email} onChange={setF("email")} type="email" />
          {error && <div style={{ background: "#fee2e2", color: "#dc2626", padding: "8px 12px", borderRadius: 8, fontSize: 12, marginBottom: "1rem" }}>{error}</div>}
          <div style={{ display: "flex", gap: 10, justifyContent: "flex-end" }}>
            <Btn onClick={() => { setModal(false); setError(""); }} outline color="#64748b">Cancelar</Btn>
            <Btn onClick={guardar} color="#7c3aed">Registrar docente</Btn>
          </div>
        </Modal>
      )}
    </div>
  );
}

// ─── GESTIÓN DE MATRÍCULAS ───────────────────────────────────────────────────
function GestionMatriculas({ alumnos, cursos, matriculas, setMatriculas }) {
  const [modal, setModal] = useState(false);
  const [alumnoSel, setAlumnoSel] = useState("");
  const [cursoSel, setCursoSel] = useState("");
  const [filtro, setFiltro] = useState("");
  const [error, setError] = useState("");
  const [msg, setMsg] = useState("");

  const crearMatricula = () => {
    setError("");
    if (!alumnoSel || !cursoSel) { setError("Selecciona alumno y curso."); return; }
    const existe = matriculas.find(m => (m.alumno_id || m.alumnoId) === Number(alumnoSel) && (m.curso_id || m.cursoId) === Number(cursoSel));
    if (existe) { setError("El alumno ya está matriculado en este curso."); return; }
    setMatriculas(prev => [...prev, { id: Date.now(), alumno_id: Number(alumnoSel), curso_id: Number(cursoSel), fecha: hoy(), estado: "Activo" }]);
    setModal(false); setAlumnoSel(""); setCursoSel("");
    setMsg("Matrícula registrada."); setTimeout(() => setMsg(""), 3000);
  };

  const eliminar = (id) => {
    if (window.confirm("¿Eliminar esta matrícula?")) setMatriculas(prev => prev.filter(m => m.id !== id));
  };

  const matriculasFiltradas = matriculas.filter(m => {
    const a = alumnos.find(al => al.id === (m.alumno_id || m.alumnoId));
    const c = cursos.find(cu => cu.id === (m.curso_id || m.cursoId));
    return !filtro || a?.nombre.toLowerCase().includes(filtro.toLowerCase()) || c?.nombre.toLowerCase().includes(filtro.toLowerCase());
  });

  return (
    <div style={{ padding: "2rem", fontFamily: "'Segoe UI', sans-serif" }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "1.5rem" }}>
        <div>
          <h2 style={{ margin: 0, fontSize: 22, color: "#1e293b" }}>Gestión de Matrículas</h2>
          <p style={{ margin: "4px 0 0", fontSize: 13, color: "#64748b" }}>Año académico 2026 · {matriculas.length} matrículas</p>
        </div>
        <Btn onClick={() => setModal(true)} color="#0f766e">+ Nueva matrícula</Btn>
      </div>
      {msg && <div style={{ background: "#dcfce7", color: "#16a34a", padding: "10px 14px", borderRadius: 8, marginBottom: "1rem", fontSize: 13, fontWeight: 600 }}>✓ {msg}</div>}
      <Card style={{ marginBottom: "1rem" }}>
        <input value={filtro} onChange={e => setFiltro(e.target.value)} placeholder="Buscar por alumno o curso..." style={{ width: "100%", padding: "9px 14px", borderRadius: 8, border: "1.5px solid #e2e8f0", fontSize: 14, boxSizing: "border-box" }} />
      </Card>
      <Card>
        <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
          <thead>
            <tr style={{ borderBottom: "2px solid #f1f5f9" }}>
              {["Alumno", "Código", "Curso", "Fecha Matrícula", "Estado", "Acciones"].map(h => (
                <th key={h} style={{ padding: "8px 10px", textAlign: "left", fontSize: 11, color: "#64748b", fontWeight: 600 }}>{h}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {matriculasFiltradas.map((m, i) => {
              const alumno = alumnos.find(a => a.id === (m.alumno_id || m.alumnoId));
              const curso = cursos.find(c => c.id === (m.curso_id || m.cursoId));
              return (
                <tr key={m.id} style={{ borderBottom: "1px solid #f8fafc", background: i % 2 === 0 ? "#fff" : "#f8fafc" }}>
                  <td style={{ padding: "10px", fontWeight: 500 }}>{alumno?.nombre || "—"}</td>
                  <td style={{ padding: "10px", color: "#64748b" }}>{alumno?.codigo || "—"}</td>
                  <td style={{ padding: "10px" }}>{curso?.nombre || "—"}</td>
                  <td style={{ padding: "10px", color: "#64748b" }}>{fmtFecha(m.fecha)}</td>
                  <td style={{ padding: "10px" }}><Badge estado={m.estado} /></td>
                  <td style={{ padding: "10px" }}>
                    <Btn onClick={() => eliminar(m.id)} small color="#dc2626" outline>🗑 Eliminar</Btn>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
        {matriculasFiltradas.length === 0 && <p style={{ textAlign: "center", color: "#94a3b8", padding: "2rem" }}>No se encontraron matrículas.</p>}
      </Card>
      {modal && (
        <Modal title="Nueva Matrícula" onClose={() => { setModal(false); setError(""); }}>
          <div style={{ marginBottom: "1rem" }}>
            <label style={{ fontSize: 12, fontWeight: 600, color: "#374151", display: "block", marginBottom: 6 }}>Alumno</label>
            <select value={alumnoSel} onChange={e => setAlumnoSel(e.target.value)} style={{ width: "100%", padding: "9px 12px", borderRadius: 8, border: "1.5px solid #e2e8f0", fontSize: 14 }}>
              <option value="">-- Seleccionar alumno --</option>
              {alumnos.map(a => <option key={a.id} value={a.id}>{a.nombre} ({a.codigo})</option>)}
            </select>
          </div>
          <div style={{ marginBottom: "1rem" }}>
            <label style={{ fontSize: 12, fontWeight: 600, color: "#374151", display: "block", marginBottom: 6 }}>Curso</label>
            <select value={cursoSel} onChange={e => setCursoSel(e.target.value)} style={{ width: "100%", padding: "9px 12px", borderRadius: 8, border: "1.5px solid #e2e8f0", fontSize: 14 }}>
              <option value="">-- Seleccionar curso --</option>
              {cursos.map(c => {
                const ins = matriculas.filter(m => (m.curso_id || m.cursoId) === c.id).length;
                return <option key={c.id} value={c.id}>{c.nombre} ({ins}/{c.capacidad})</option>;
              })}
            </select>
          </div>
          {error && <div style={{ background: "#fee2e2", color: "#dc2626", padding: "8px 12px", borderRadius: 8, fontSize: 12, marginBottom: "1rem" }}>{error}</div>}
          <div style={{ display: "flex", gap: 10, justifyContent: "flex-end" }}>
            <Btn onClick={() => { setModal(false); setError(""); }} outline color="#64748b">Cancelar</Btn>
            <Btn onClick={crearMatricula} color="#0f766e">Registrar matrícula</Btn>
          </div>
        </Modal>
      )}
    </div>
  );
}

// ─── REPORTES CON DESCARGA PDF Y EXCEL ──────────────────────────────────────
function Reportes({ alumnos, cursos, asistencias, matriculas, docentes }) {
  const [tab, setTab] = useState("asistencia");
  const [cursofiltro, setCursofiltro] = useState("");

  // Datos reporte asistencia
  const datosAsistencia = alumnos.map(a => {
    const asistA = asistencias.filter(as => (as.alumno_id || as.alumnoId) === a.id && (!cursofiltro || (as.curso_id || as.cursoId) === Number(cursofiltro)));
    const presentes = asistA.filter(as => as.estado === "Asistió").length;
    const faltas = asistA.filter(as => as.estado === "Falta").length;
    const tardanzas = asistA.filter(as => as.estado === "Tardanza").length;
    const pct = asistA.length ? Math.round(presentes / asistA.length * 100) : 0;
    return { ...a, total: asistA.length, presentes, faltas, tardanzas, pct };
  }).filter(a => a.total > 0);

  // Datos reporte matrículas
  const datosMatriculas = matriculas.map(m => {
    const alumno = alumnos.find(a => a.id === (m.alumno_id || m.alumnoId));
    const curso = cursos.find(c => c.id === (m.curso_id || m.cursoId));
    return { alumno: alumno?.nombre || "—", codigo: alumno?.codigo || "—", curso: curso?.nombre || "—", horario: curso?.horario || "—", fecha: fmtFecha(m.fecha), estado: m.estado };
  });

  // Datos reporte docentes
  const datosDocentes = docentes.map(d => ({
    nombre: d.nombre, dni: d.dni, especialidad: d.especialidad || "—",
    telefono: d.telefono || "—", email: d.email || "—", estado: d.estado || "Activo"
  }));

  const handleDescargar = (formato) => {
    if (tab === "asistencia") {
      const cols = ["Alumno", "Código", "Programa", "Total Clases", "Asistencias", "Faltas", "Tardanzas", "% Asistencia"];
      const filas = datosAsistencia.map(a => [a.nombre, a.codigo, a.programa || "—", a.total, a.presentes, a.faltas, a.tardanzas, `${a.pct}%`]);
      if (formato === "pdf") exportarPDF("Reporte de Asistencia", cols, filas);
      else exportarExcel("Asistencia", cols, filas);
    } else if (tab === "matriculas") {
      const cols = ["Alumno", "Código", "Curso", "Horario", "Fecha Matrícula", "Estado"];
      const filas = datosMatriculas.map(m => [m.alumno, m.codigo, m.curso, m.horario, m.fecha, m.estado]);
      if (formato === "pdf") exportarPDF("Reporte de Matrículas", cols, filas);
      else exportarExcel("Matriculas", cols, filas);
    } else {
      const cols = ["Nombre", "DNI", "Especialidad", "Teléfono", "Email", "Estado"];
      const filas = datosDocentes.map(d => [d.nombre, d.dni, d.especialidad, d.telefono, d.email, d.estado]);
      if (formato === "pdf") exportarPDF("Reporte de Docentes", cols, filas);
      else exportarExcel("Docentes", cols, filas);
    }
  };

  const tabs = [
    { id: "asistencia", label: "📅 Asistencia" },
    { id: "matriculas", label: "📋 Matrículas" },
    { id: "docentes", label: "👨‍🏫 Docentes" },
  ];

  return (
    <div style={{ padding: "2rem", fontFamily: "'Segoe UI', sans-serif" }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "1.5rem" }}>
        <div>
          <h2 style={{ margin: 0, fontSize: 22, color: "#1e293b" }}>Reportes</h2>
          <p style={{ margin: "4px 0 0", fontSize: 13, color: "#64748b" }}>Genera y descarga reportes en PDF o Excel</p>
        </div>
        <div style={{ display: "flex", gap: 8 }}>
          <Btn onClick={() => handleDescargar("pdf")} color="#dc2626">📄 Descargar PDF</Btn>
          <Btn onClick={() => handleDescargar("excel")} color="#16a34a">📊 Descargar Excel</Btn>
        </div>
      </div>

      {/* Tabs */}
      <div style={{ display: "flex", gap: 4, marginBottom: "1.25rem", background: "#f1f5f9", borderRadius: 10, padding: 4 }}>
        {tabs.map(t => (
          <button key={t.id} onClick={() => setTab(t.id)} style={{
            flex: 1, padding: "8px 16px", borderRadius: 8, border: "none", cursor: "pointer",
            background: tab === t.id ? "#fff" : "transparent",
            color: tab === t.id ? "#1e293b" : "#64748b",
            fontWeight: tab === t.id ? 600 : 400, fontSize: 13,
            boxShadow: tab === t.id ? "0 1px 4px rgba(0,0,0,0.1)" : "none", transition: "all 0.2s"
          }}>{t.label}</button>
        ))}
      </div>

      {/* Filtro por curso (solo en asistencia) */}
      {tab === "asistencia" && (
        <Card style={{ marginBottom: "1rem" }}>
          <select value={cursofiltro} onChange={e => setCursofiltro(e.target.value)} style={{ width: "100%", padding: "9px 12px", borderRadius: 8, border: "1.5px solid #e2e8f0", fontSize: 14 }}>
            <option value="">Todos los cursos</option>
            {cursos.map(c => <option key={c.id} value={c.id}>{c.nombre}</option>)}
          </select>
        </Card>
      )}

      {/* Tabla asistencia */}
      {tab === "asistencia" && (
        <Card>
          <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
            <thead>
              <tr style={{ borderBottom: "2px solid #f1f5f9" }}>
                {["Alumno", "Código", "Programa", "Total", "Asistencias", "Faltas", "Tardanzas", "% Asistencia"].map(h => (
                  <th key={h} style={{ padding: "8px 10px", textAlign: "left", fontSize: 11, color: "#64748b", fontWeight: 600 }}>{h}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {datosAsistencia.map((a, i) => (
                <tr key={a.id} style={{ borderBottom: "1px solid #f8fafc", background: i % 2 === 0 ? "#fff" : "#f8fafc" }}>
                  <td style={{ padding: "10px", fontWeight: 500 }}>{a.nombre}</td>
                  <td style={{ padding: "10px", color: "#64748b" }}>{a.codigo}</td>
                  <td style={{ padding: "10px", color: "#64748b" }}>{a.programa || "—"}</td>
                  <td style={{ padding: "10px", textAlign: "center" }}>{a.total}</td>
                  <td style={{ padding: "10px", textAlign: "center", color: "#16a34a", fontWeight: 600 }}>{a.presentes}</td>
                  <td style={{ padding: "10px", textAlign: "center", color: "#dc2626", fontWeight: 600 }}>{a.faltas}</td>
                  <td style={{ padding: "10px", textAlign: "center", color: "#d97706", fontWeight: 600 }}>{a.tardanzas}</td>
                  <td style={{ padding: "10px" }}>
                    <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                      <div style={{ flex: 1, background: "#f1f5f9", borderRadius: 4, height: 8 }}>
                        <div style={{ width: `${a.pct}%`, background: a.pct >= 80 ? "#16a34a" : a.pct >= 60 ? "#d97706" : "#dc2626", height: "100%", borderRadius: 4 }} />
                      </div>
                      <span style={{ fontSize: 12, fontWeight: 600, color: a.pct >= 80 ? "#16a34a" : "#dc2626", minWidth: 36 }}>{a.pct}%</span>
                    </div>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
          {datosAsistencia.length === 0 && <p style={{ textAlign: "center", color: "#94a3b8", padding: "2rem" }}>No hay registros de asistencia.</p>}
        </Card>
      )}

      {/* Tabla matrículas */}
      {tab === "matriculas" && (
        <Card>
          <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
            <thead>
              <tr style={{ borderBottom: "2px solid #f1f5f9" }}>
                {["Alumno", "Código", "Curso", "Horario", "Fecha Matrícula", "Estado"].map(h => (
                  <th key={h} style={{ padding: "8px 10px", textAlign: "left", fontSize: 11, color: "#64748b", fontWeight: 600 }}>{h}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {datosMatriculas.map((m, i) => (
                <tr key={i} style={{ borderBottom: "1px solid #f8fafc", background: i % 2 === 0 ? "#fff" : "#f8fafc" }}>
                  <td style={{ padding: "10px", fontWeight: 500 }}>{m.alumno}</td>
                  <td style={{ padding: "10px", color: "#64748b" }}>{m.codigo}</td>
                  <td style={{ padding: "10px" }}>{m.curso}</td>
                  <td style={{ padding: "10px", color: "#64748b" }}>{m.horario}</td>
                  <td style={{ padding: "10px", color: "#64748b" }}>{m.fecha}</td>
                  <td style={{ padding: "10px" }}><Badge estado={m.estado} /></td>
                </tr>
              ))}
            </tbody>
          </table>
        </Card>
      )}

      {/* Tabla docentes */}
      {tab === "docentes" && (
        <Card>
          <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
            <thead>
              <tr style={{ borderBottom: "2px solid #f1f5f9" }}>
                {["Nombre", "DNI", "Especialidad", "Teléfono", "Email", "Estado"].map(h => (
                  <th key={h} style={{ padding: "8px 10px", textAlign: "left", fontSize: 11, color: "#64748b", fontWeight: 600 }}>{h}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {datosDocentes.map((d, i) => (
                <tr key={i} style={{ borderBottom: "1px solid #f8fafc", background: i % 2 === 0 ? "#fff" : "#f8fafc" }}>
                  <td style={{ padding: "10px", fontWeight: 500 }}>{d.nombre}</td>
                  <td style={{ padding: "10px", color: "#64748b", fontFamily: "monospace" }}>{d.dni}</td>
                  <td style={{ padding: "10px" }}>{d.especialidad}</td>
                  <td style={{ padding: "10px", color: "#64748b" }}>{d.telefono}</td>
                  <td style={{ padding: "10px", color: "#0284c7" }}>{d.email}</td>
                  <td style={{ padding: "10px" }}><Badge estado={d.estado} /></td>
                </tr>
              ))}
            </tbody>
          </table>
        </Card>
      )}
    </div>
  );
}

// ─── VISTA ALUMNO ─────────────────────────────────────────────────────────────
function DashboardAlumno({ usuario, alumnos, asistencias, matriculas, cursos }) {
  const alumno = alumnos.find(a => a.usuario_id === usuario.id || a.usuarioId === usuario.id);
  if (!alumno) return <div style={{ padding: "2rem", color: "#64748b" }}>No se encontró perfil de alumno.</div>;
  const misMatriculas = matriculas.filter(m => (m.alumno_id || m.alumnoId) === alumno.id);
  const misAsistencias = asistencias.filter(a => (a.alumno_id || a.alumnoId) === alumno.id);
  const presentes = misAsistencias.filter(a => a.estado === "Asistió").length;
  const pct = misAsistencias.length ? Math.round(presentes / misAsistencias.length * 100) : 0;

  return (
    <div style={{ padding: "2rem", fontFamily: "'Segoe UI', sans-serif" }}>
      <div style={{ display: "flex", alignItems: "center", gap: "1.5rem", marginBottom: "1.5rem" }}>
        <div style={{ width: 60, height: 60, borderRadius: "50%", background: "#b45309", color: "#fff", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22, fontWeight: 700 }}>
          {alumno.nombre.split(" ").map(n => n[0]).join("").slice(0, 2)}
        </div>
        <div>
          <h1 style={{ margin: 0, fontSize: 22, color: "#1e293b" }}>{alumno.nombre}</h1>
          <p style={{ margin: "4px 0 0", fontSize: 13, color: "#64748b" }}>Código: {alumno.codigo} · {alumno.programa}</p>
        </div>
      </div>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 12, marginBottom: "1.5rem" }}>
        <StatCard label="Cursos matriculados" value={misMatriculas.length} icon="📚" color="#7c3aed" />
        <StatCard label="Días registrados" value={misAsistencias.length} icon="📅" color="#0284c7" />
        <StatCard label="Asistencias" value={presentes} icon="✅" color="#16a34a" />
        <StatCard label="% Asistencia" value={`${pct}%`} icon="📊" color={pct >= 80 ? "#16a34a" : "#dc2626"} />
      </div>
      <Card>
        <h3 style={{ margin: "0 0 1rem", color: "#1e293b", fontSize: 16 }}>Mis cursos</h3>
        {misMatriculas.map(m => {
          const curso = cursos.find(c => c.id === (m.curso_id || m.cursoId));
          const asist = asistencias.filter(a => (a.alumno_id || a.alumnoId) === alumno.id && (a.curso_id || a.cursoId) === (m.curso_id || m.cursoId));
          const p = asist.filter(a => a.estado === "Asistió").length;
          const pc = asist.length ? Math.round(p / asist.length * 100) : 0;
          return (
            <div key={m.id} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "10px 0", borderBottom: "1px solid #f1f5f9" }}>
              <div>
                <div style={{ fontWeight: 600, fontSize: 14 }}>{curso?.nombre}</div>
                <div style={{ fontSize: 12, color: "#94a3b8" }}>{curso?.horario} · {curso?.dias}</div>
              </div>
              <div style={{ textAlign: "right" }}>
                <div style={{ fontSize: 18, fontWeight: 700, color: pc >= 80 ? "#16a34a" : "#dc2626" }}>{pc}%</div>
                <div style={{ fontSize: 11, color: "#94a3b8" }}>{p}/{asist.length} clases</div>
              </div>
            </div>
          );
        })}
      </Card>
    </div>
  );
}

function MiAsistencia({ usuario, alumnos, asistencias, cursos }) {
  const alumno = alumnos.find(a => a.usuario_id === usuario.id || a.usuarioId === usuario.id);
  const [cursofiltro, setCursofiltro] = useState("");
  if (!alumno) return <div style={{ padding: "2rem" }}>Sin perfil de alumno.</div>;

  const misAsistencias = asistencias
    .filter(a => (a.alumno_id || a.alumnoId) === alumno.id && (!cursofiltro || (a.curso_id || a.cursoId) === Number(cursofiltro)))
    .sort((a, b) => b.fecha.localeCompare(a.fecha));

  const presentes = misAsistencias.filter(a => a.estado === "Asistió").length;
  const pct = misAsistencias.length ? Math.round(presentes / misAsistencias.length * 100) : 0;

  const descargarMiReporte = (formato) => {
    const cols = ["Fecha", "Curso", "Estado"];
    const filas = misAsistencias.map(a => {
      const curso = cursos.find(c => c.id === (a.curso_id || a.cursoId));
      return [fmtFecha(a.fecha), curso?.nombre || "—", a.estado];
    });
    if (formato === "pdf") exportarPDF(`Mi Asistencia - ${alumno.nombre}`, cols, filas);
    else exportarExcel("Mi Asistencia", cols, filas);
  };

  return (
    <div style={{ padding: "2rem", fontFamily: "'Segoe UI', sans-serif" }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "1.5rem" }}>
        <h2 style={{ margin: 0, fontSize: 22, color: "#1e293b" }}>Mi historial de asistencia</h2>
        <div style={{ display: "flex", gap: 8 }}>
          <Btn onClick={() => descargarMiReporte("pdf")} color="#dc2626" small>📄 PDF</Btn>
          <Btn onClick={() => descargarMiReporte("excel")} color="#16a34a" small>📊 Excel</Btn>
        </div>
      </div>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(3, 1fr)", gap: 12, marginBottom: "1.5rem" }}>
        <StatCard label="Total clases" value={misAsistencias.length} icon="📅" color="#0284c7" />
        <StatCard label="Asistencias" value={presentes} icon="✅" color="#16a34a" />
        <StatCard label="% Asistencia" value={`${pct}%`} icon="📊" color={pct >= 80 ? "#16a34a" : "#dc2626"} />
      </div>
      <Card style={{ marginBottom: "1rem" }}>
        <select value={cursofiltro} onChange={e => setCursofiltro(e.target.value)} style={{ width: "100%", padding: "9px 12px", borderRadius: 8, border: "1.5px solid #e2e8f0", fontSize: 14 }}>
          <option value="">Todos los cursos</option>
          {cursos.map(c => <option key={c.id} value={c.id}>{c.nombre}</option>)}
        </select>
      </Card>
      <Card>
        <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
          <thead>
            <tr style={{ borderBottom: "2px solid #f1f5f9" }}>
              {["Fecha", "Curso", "Estado"].map(h => (
                <th key={h} style={{ padding: "8px 10px", textAlign: "left", fontSize: 11, color: "#64748b", fontWeight: 600 }}>{h}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {misAsistencias.map((a, i) => {
              const curso = cursos.find(c => c.id === (a.curso_id || a.cursoId));
              return (
                <tr key={a.id} style={{ borderBottom: "1px solid #f8fafc", background: i % 2 === 0 ? "#fff" : "#f8fafc" }}>
                  <td style={{ padding: "10px", color: "#64748b" }}>{fmtFecha(a.fecha)}</td>
                  <td style={{ padding: "10px" }}>{curso?.nombre}</td>
                  <td style={{ padding: "10px" }}><Badge estado={a.estado} /></td>
                </tr>
              );
            })}
          </tbody>
        </table>
        {misAsistencias.length === 0 && <p style={{ textAlign: "center", color: "#94a3b8", padding: "2rem" }}>No hay registros aún.</p>}
      </Card>
    </div>
  );
}

// ─── APP PRINCIPAL ────────────────────────────────────────────────────────────
export default function App() {
  const [usuario, setUsuario] = useState(null);
  const [vista, setVista] = useState("dashboard");

  const [alumnos, setAlumnos] = useState(ALUMNOS_LOCAL);
  const [cursos, setCursos] = useState(CURSOS_LOCAL);
  const [matriculas, setMatriculas] = useState(MATRICULAS_LOCAL);
  const [asistencias, setAsistencias] = useState(ASISTENCIAS_LOCAL);
  const [docentes, setDocentes] = useState(DOCENTES_LOCAL);

  useEffect(() => {
    const cargar = async () => {
      try {
        const [rA, rC, rM, rAs, rD] = await Promise.all([
          fetch(`${API}/alumnos`), fetch(`${API}/cursos`),
          fetch(`${API}/matriculas`), fetch(`${API}/asistencias`),
          fetch(`${API}/docentes`)
        ]);
        if (rA.ok) setAlumnos(await rA.json());
        if (rC.ok) setCursos(await rC.json());
        if (rM.ok) setMatriculas(await rM.json());
        if (rAs.ok) setAsistencias(await rAs.json());
        if (rD.ok) setDocentes(await rD.json());
      } catch {
        console.log("Usando datos locales como fallback.");
      }
    };
    cargar();
  }, []);

  const handleLogin = (user) => { setUsuario(user); setVista("dashboard"); };
  const handleLogout = () => { setUsuario(null); setVista("dashboard"); };

  if (!usuario) return <Login onLogin={handleLogin} />;

  const db = { alumnos, setAlumnos, cursos, setCursos, matriculas, setMatriculas, asistencias, setAsistencias, docentes, setDocentes };

  const renderVista = () => {
    switch (vista) {
      case "dashboard":
        if (usuario.rol === "docente") return <DashboardDocente usuario={usuario} {...db} />;
        if (usuario.rol === "administrativo") return <DashboardAdmin {...db} />;
        return <DashboardAlumno usuario={usuario} {...db} />;
      case "asistencia": return <RegistrarAsistencia usuario={usuario} {...db} />;
      case "mis-cursos": return (
        <div style={{ padding: "2rem", fontFamily: "'Segoe UI', sans-serif" }}>
          <h2 style={{ margin: "0 0 1rem", color: "#1e293b" }}>Mis cursos</h2>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: "1rem" }}>
            {cursos.filter(c => (c.docente_id || c.docenteId) === usuario.id).map(c => (
              <Card key={c.id}>
                <h3 style={{ margin: "0 0 0.5rem" }}>{c.nombre}</h3>
                <p style={{ margin: 0, color: "#64748b", fontSize: 14 }}>{c.horario} · {c.dias} · Capacidad: {c.capacidad}</p>
              </Card>
            ))}
          </div>
        </div>
      );
      case "reportes": return <Reportes {...db} />;
      case "matriculas": return <GestionMatriculas {...db} />;
      case "alumnos": return <GestionAlumnos {...db} />;
      case "docentes": return <GestionDocentes {...db} />;
      case "cursos": return (
        <div style={{ padding: "2rem", fontFamily: "'Segoe UI', sans-serif" }}>
          <h2 style={{ margin: "0 0 1rem", color: "#1e293b" }}>Cursos activos</h2>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: "1rem" }}>
            {cursos.map(c => {
              const inscritos = matriculas.filter(m => (m.curso_id || m.cursoId) === c.id).length;
              const docente = docentes.find(d => d.id === (c.docente_id || c.docenteId));
              return (
                <Card key={c.id}>
                  <h3 style={{ margin: "0 0 0.5rem" }}>{c.nombre}</h3>
                  <div style={{ fontSize: 13, color: "#64748b", lineHeight: 1.8 }}>
                    <div>👨‍🏫 {docente?.nombre || "—"}</div>
                    <div>🕐 {c.horario} · {c.dias}</div>
                    <div>👥 {inscritos}/{c.capacidad} alumnos</div>
                  </div>
                </Card>
              );
            })}
          </div>
        </div>
      );
      case "asistencia-admin": return <Reportes {...db} />;
      case "mi-asistencia": return <MiAsistencia usuario={usuario} {...db} />;
      case "mis-notas": return (
        <div style={{ padding: "2rem" }}>
          <h2 style={{ margin: "0 0 1rem", color: "#1e293b" }}>Mis notas</h2>
          <Card><p style={{ color: "#64748b", fontSize: 14, textAlign: "center", padding: "2rem 0" }}>📝 Las notas se registrarán cuando el docente las ingrese al sistema.</p></Card>
        </div>
      );
      default: return <DashboardAdmin {...db} />;
    }
  };

  return (
    <div style={{ display: "flex", height: "100vh", fontFamily: "'Segoe UI', sans-serif", background: "#f8fafc" }}>
      <Sidebar usuario={usuario} vista={vista} setVista={setVista} onLogout={handleLogout} />
      <main style={{ flex: 1, overflowY: "auto" }}>{renderVista()}</main>
    </div>
  );
}
