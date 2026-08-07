import React, { useState, useEffect, useMemo } from "react";
import * as XLSX from "xlsx";

if (typeof window !== "undefined" && !window.storage) {
  window.storage = {
    get: async (key) => {
      const val = localStorage.getItem(key);
      return val ? { value: val } : null;
    },
    set: async (key, value) => {
      localStorage.setItem(key, value);
    },
  };
}

/* ---------- Utilidades de fecha ---------- */
const pad = (n) => String(n).padStart(2, "0");
const toISO = (d) =>
  `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const parseISO = (s) => {
  const [y, m, d] = s.split("-").map(Number);
  return new Date(y, m - 1, d);
};
const addDays = (d, n) => {
  const r = new Date(d);
  r.setDate(r.getDate() + n);
  return r;
};
const addMonths = (d, n) => {
  const r = new Date(d);
  r.setMonth(r.getMonth() + n);
  return r;
};
const isSameDay = (a, b) =>
  a.getFullYear() === b.getFullYear() &&
  a.getMonth() === b.getMonth() &&
  a.getDate() === b.getDate();
const formatEs = (d) =>
  d.toLocaleDateString("es-CL", {
    day: "2-digit",
    month: "long",
    year: "numeric",
  });
const formatShort = (d) =>
  d.toLocaleDateString("es-CL", { day: "2-digit", month: "short" });
const formatDateTime = (iso) =>
  new Date(iso).toLocaleString("es-CL", {
    day: "2-digit",
    month: "short",
    hour: "2-digit",
    minute: "2-digit",
  });
const monthLabel = (d) => {
  const s = d.toLocaleDateString("es-CL", { month: "long", year: "numeric" });
  return s.charAt(0).toUpperCase() + s.slice(1);
};
const getMonthGrid = (year, month) => {
  const first = new Date(year, month, 1);
  const startWeekday = (first.getDay() + 6) % 7;
  const daysInMonth = new Date(year, month + 1, 0).getDate();
  const cells = [];
  for (let i = 0; i < startWeekday; i++) cells.push(null);
  for (let d = 1; d <= daysInMonth; d++) cells.push(new Date(year, month, d));
  return cells;
};
const uid = () =>
  Math.random().toString(36).slice(2, 10) + Date.now().toString(36);

/* ---------- Feriados legales fijos (Chile) — simplificado, no incluye feriados móviles ---------- */
const FERIADOS_FIJOS = [
  { m: 1, d: 1, n: "Año Nuevo" },
  { m: 5, d: 1, n: "Día del Trabajo" },
  { m: 5, d: 21, n: "Glorias Navales" },
  { m: 7, d: 16, n: "Virgen del Carmen" },
  { m: 8, d: 15, n: "Asunción de la Virgen" },
  { m: 9, d: 18, n: "Fiestas Patrias" },
  { m: 9, d: 19, n: "Glorias del Ejército" },
  { m: 10, d: 12, n: "Encuentro de dos Mundos" },
  { m: 10, d: 31, n: "Día de las Iglesias Evangélicas" },
  { m: 11, d: 1, n: "Día de Todos los Santos" },
  { m: 12, d: 8, n: "Inmaculada Concepción" },
  { m: 12, d: 25, n: "Navidad" },
];
const isHoliday = (d) =>
  FERIADOS_FIJOS.some((f) => f.m === d.getMonth() + 1 && f.d === d.getDate());
const holidayName = (d) =>
  FERIADOS_FIJOS.find((f) => f.m === d.getMonth() + 1 && f.d === d.getDate())
    ?.n || "";

/* Calcula la fecha de término saltando feriados legales (no cuentan como día de vacaciones) */
const computeVacationEnd = (start, days) => {
  let cur = new Date(start);
  let count = 0;
  while (count < days) {
    if (!isHoliday(cur)) count++;
    if (count < days) cur = addDays(cur, 1);
  }
  return cur;
};

/* ---------- Sistemas y grupos de turno ---------- */
const GRUPOS_POR_SISTEMA = {
  CUARTO_TURNO: ["A", "B", "C", "D"],
  DOS_POR_DOS: ["A", "B"],
  NINGUNO: [],
};
const SISTEMA_LABEL = {
  CUARTO_TURNO: "Cuarto Turno",
  DOS_POR_DOS: "Dos por Dos",
  NINGUNO: "Sin sistema",
};

/* ---------- Almacenamiento persistente (artifact storage) ---------- */
const STORAGE_KEY = "personal-dashboard-v1";
async function loadState() {
  try {
    const res = await window.storage.get(STORAGE_KEY);
    return res ? JSON.parse(res.value) : null;
  } catch {
    return null;
  }
}
async function saveState(state) {
  try {
    await window.storage.set(STORAGE_KEY, JSON.stringify(state));
  } catch (e) {
    console.error("Error guardando estado:", e);
  }
}

/* ---------- Datos de ejemplo (solo si no hay nada guardado) ---------- */
const seedEmployees = [
  {
    id: uid(),
    nombre: "Marcela Rojas Fuentes",
    estamento: "PAC",
    email: "marcela.rojas@ejemplo.cl",
    turnoSistema: "CUARTO_TURNO",
    grupoTurno: "A",
    vacaciones: [],
    permisos: [],
  },
  {
    id: uid(),
    nombre: "Ignacio Salas Bravo",
    estamento: "LEY",
    email: "ignacio.salas@ejemplo.cl",
    turnoSistema: "DOS_POR_DOS",
    grupoTurno: "B",
    vacaciones: [],
    permisos: [],
  },
];

/* ---------- Mini calendario reutilizable (selector) ---------- */
function MiniCalendar({
  month,
  onMonthChange,
  selected,
  onSelect,
  inRangeCheck,
  disabledCheck,
}) {
  const cells = getMonthGrid(month.getFullYear(), month.getMonth());
  return (
    <div className="border border-slate-200 rounded-lg bg-white p-3 select-none">
      <div className="flex items-center justify-between mb-2">
        <button
          type="button"
          onClick={() => onMonthChange(addMonths(month, -1))}
          className="w-7 h-7 rounded-md hover:bg-slate-100 text-slate-600 text-sm"
        >
          ‹
        </button>
        <span className="text-sm font-semibold text-slate-800 font-display">
          {monthLabel(month)}
        </span>
        <button
          type="button"
          onClick={() => onMonthChange(addMonths(month, 1))}
          className="w-7 h-7 rounded-md hover:bg-slate-100 text-slate-600 text-sm"
        >
          ›
        </button>
      </div>
      <div className="grid grid-cols-7 gap-1 mb-1">
        {["L", "M", "X", "J", "V", "S", "D"].map((d) => (
          <div
            key={d}
            className="text-[10px] text-center text-slate-400 font-mono"
          >
            {d}
          </div>
        ))}
      </div>
      <div className="grid grid-cols-7 gap-1">
        {cells.map((d, i) => {
          if (!d) return <div key={i} />;
          const disabled = disabledCheck ? disabledCheck(d) : false;
          const isSel = selected && isSameDay(d, selected);
          const inRange = inRangeCheck ? inRangeCheck(d) : false;
          return (
            <button
              type="button"
              key={i}
              disabled={disabled}
              title={isHoliday(d) ? holidayName(d) : ""}
              onClick={() => onSelect(d)}
              className={[
                "h-8 rounded-md text-xs font-mono flex items-center justify-center transition-colors relative",
                disabled
                  ? "text-slate-300 cursor-not-allowed line-through"
                  : "hover:bg-teal-50 text-slate-700",
                inRange && !isSel ? "bg-amber-100 text-amber-800" : "",
                isSel ? "bg-teal-700 text-white font-semibold" : "",
                isHoliday(d) ? "underline decoration-red-400 decoration-2" : "",
              ].join(" ")}
            >
              {d.getDate()}
            </button>
          );
        })}
      </div>
    </div>
  );
}

/* ---------- Insignias ---------- */
function EstamentoBadge({ value }) {
  const styles =
    value === "PAC"
      ? "bg-sky-100 text-sky-700 border-sky-200"
      : "bg-indigo-100 text-indigo-700 border-indigo-200";
  return (
    <span
      className={`text-[10px] font-mono font-semibold px-1.5 py-0.5 rounded border ${styles}`}
    >
      {value}
    </span>
  );
}
function SistemaBadge({ sistema, grupo }) {
  const styles =
    sistema === "CUARTO_TURNO"
      ? "bg-orange-100 text-orange-700 border-orange-200"
      : sistema === "DOS_POR_DOS"
      ? "bg-emerald-100 text-emerald-700 border-emerald-200"
      : "bg-slate-100 text-slate-500 border-slate-200";
  return (
    <span
      className={`text-[10px] font-mono font-semibold px-1.5 py-0.5 rounded border ${styles}`}
    >
      {SISTEMA_LABEL[sistema]}
      {grupo ? ` · Grupo ${grupo}` : ""}
    </span>
  );
}
function StatusBadge({ estado }) {
  const map = {
    PENDIENTE: "bg-slate-100 text-slate-500 border-slate-200",
    APROBADO: "bg-emerald-100 text-emerald-700 border-emerald-200",
    RECHAZADO: "bg-red-100 text-red-700 border-red-200",
  };
  const text = {
    PENDIENTE: "Pendiente",
    APROBADO: "Aprobado",
    RECHAZADO: "Rechazado",
  };
  return (
    <span
      className={`text-[10px] font-mono font-semibold px-1.5 py-0.5 rounded border ${map[estado]}`}
    >
      {text[estado]}
    </span>
  );
}
function StatusButtons({ estado, onChange, disabled }) {
  if (disabled) return <StatusBadge estado={estado} />;
  return (
    <div className="flex gap-1">
      <button
        type="button"
        onClick={() =>
          onChange(estado === "APROBADO" ? "PENDIENTE" : "APROBADO")
        }
        className={`text-[11px] font-mono px-2 py-1 rounded border ${
          estado === "APROBADO"
            ? "bg-emerald-600 text-white border-emerald-600"
            : "bg-white text-emerald-700 border-emerald-300 hover:bg-emerald-50"
        }`}
      >
        ✓ Aprobado
      </button>
      <button
        type="button"
        onClick={() =>
          onChange(estado === "RECHAZADO" ? "PENDIENTE" : "RECHAZADO")
        }
        className={`text-[11px] font-mono px-2 py-1 rounded border ${
          estado === "RECHAZADO"
            ? "bg-red-600 text-white border-red-600"
            : "bg-white text-red-700 border-red-300 hover:bg-red-50"
        }`}
      >
        ✕ Rechazado
      </button>
    </div>
  );
}

/* ---------- Componente principal ---------- */
export default function DashboardVacaciones() {
  const [loaded, setLoaded] = useState(false);
  const [employees, setEmployees] = useState(seedEmployees);
  const [shiftChanges, setShiftChanges] = useState([]);
  const [auditLog, setAuditLog] = useState([]);
  const [role, setRole] = useState("ADMIN");

  const [selectedId, setSelectedId] = useState(seedEmployees[0].id);
  const [showAddEmployee, setShowAddEmployee] = useState(false);
  const [newEmp, setNewEmp] = useState({
    nombre: "",
    estamento: "PAC",
    email: "",
    turnoSistema: "CUARTO_TURNO",
    grupoTurno: "A",
  });

  const [activeTab, setActiveTab] = useState("ficha");
  const [viewMonth, setViewMonth] = useState(new Date());

  const [showVacModal, setShowVacModal] = useState(false);
  const [vacPickerMonth, setVacPickerMonth] = useState(new Date());
  const [vacForm, setVacForm] = useState({
    startDate: null,
    days: 5,
    tipo: "FLA",
  });
  const [vacError, setVacError] = useState("");

  const [showPermModal, setShowPermModal] = useState(false);
  const [permPickerMonth, setPermPickerMonth] = useState(new Date());
  const [permForm, setPermForm] = useState({ date: null });
  const [permError, setPermError] = useState("");

  const [emailPreview, setEmailPreview] = useState(null);
  const [copyStatus, setCopyStatus] = useState("");

  const [teamMonth, setTeamMonth] = useState(new Date());

  const [shiftForm, setShiftForm] = useState({
    fecha: toISO(new Date()),
    tipo: "SERVICIO",
    empId: seedEmployees[0].id,
    turnoOriginal: "",
    turnoNuevo: "",
    empId2: "",
    turnoOriginal2: "",
    turnoNuevo2: "",
    motivo: "",
  });

  const isAdmin = role === "ADMIN";

  useEffect(() => {
    (async () => {
      const saved = await loadState();
      if (saved) {
        if (saved.employees?.length) setEmployees(saved.employees);
        if (saved.shiftChanges) setShiftChanges(saved.shiftChanges);
        if (saved.auditLog) setAuditLog(saved.auditLog);
        if (saved.role) setRole(saved.role);
        if (saved.employees?.length) setSelectedId(saved.employees[0].id);
      }
      setLoaded(true);
    })();
  }, []);

  useEffect(() => {
    if (!loaded) return;
    saveState({ employees, shiftChanges, auditLog, role });
  }, [employees, shiftChanges, auditLog, role, loaded]);

  const selectedEmployee = employees.find((e) => e.id === selectedId) || null;

  const logAction = (action, detail) => {
    setAuditLog((prev) =>
      [
        {
          id: uid(),
          timestamp: new Date().toISOString(),
          actor: role,
          action,
          detail,
        },
        ...prev,
      ].slice(0, 500)
    );
  };

  const findOverlap = (emp, start, end) =>
    emp.vacaciones.find(
      (v) =>
        start <= parseISO(v.inactiveEnd) && end >= parseISO(v.inactiveStart)
    );
  const isInsideAnyInactive = (emp, date) =>
    emp.vacaciones.some(
      (v) =>
        date >= parseISO(v.inactiveStart) && date <= parseISO(v.inactiveEnd)
    );
  const isVacationDay = (emp, date) =>
    emp.vacaciones.some(
      (v) => date >= parseISO(v.start) && date <= parseISO(v.end)
    );

  const handleAddEmployee = (e) => {
    e.preventDefault();
    if (!newEmp.nombre.trim() || !newEmp.email.trim()) return;
    const emp = {
      id: uid(),
      nombre: newEmp.nombre.trim(),
      estamento: newEmp.estamento,
      email: newEmp.email.trim(),
      turnoSistema: newEmp.turnoSistema,
      grupoTurno: newEmp.grupoTurno || null,
      vacaciones: [],
      permisos: [],
    };
    setEmployees((prev) => [...prev, emp]);
    setSelectedId(emp.id);
    logAction("Alta de personal", `${emp.nombre} (${emp.estamento})`);
    setNewEmp({
      nombre: "",
      estamento: "PAC",
      email: "",
      turnoSistema: "CUARTO_TURNO",
      grupoTurno: "A",
    });
    setShowAddEmployee(false);
  };

  const handleRemoveEmployee = (id) => {
    const emp = employees.find((e) => e.id === id);
    setEmployees((prev) => prev.filter((e) => e.id !== id));
    if (emp) logAction("Baja de personal", emp.nombre);
    if (selectedId === id) {
      const rest = employees.filter((e) => e.id !== id);
      setSelectedId(rest[0]?.id || null);
    }
  };

  const buildEmail = (emp, period) => ({
    to: emp.email,
    subject: `Solicitud de vacaciones registrada – ${emp.nombre}`,
    body: [
      `Estimado/a ${emp.nombre},`,
      "",
      "Se ha registrado tu solicitud de vacaciones con el siguiente detalle:",
      `- Estamento: ${emp.estamento}`,
      `- Tipo: ${
        period.tipo === "FLA"
          ? "FLA (Feriado Legal Adicional)"
          : "Vacaciones nocivas"
      }`,
      `- Fecha de inicio: ${formatEs(parseISO(period.start))}`,
      `- Fecha de término: ${formatEs(parseISO(period.end))}`,
      `- Días solicitados: ${period.days}`,
      `- Estado actual: Pendiente de aprobación`,
      "",
      `A contar de esta solicitud queda registrado un período de inactivación de 4 meses, entre el ${formatEs(
        parseISO(period.inactiveStart)
      )} y el ${formatEs(parseISO(period.inactiveEnd))}.`,
      "",
      "Saludos cordiales.",
    ].join("\n"),
  });

  const buildStatusEmail = (emp, item, kind, estado) => {
    const estadoTxt = estado === "APROBADO" ? "APROBADA" : "RECHAZADA";
    if (kind === "vacacion") {
      return {
        to: emp.email,
        subject: `Vacaciones ${estadoTxt.toLowerCase()} – ${emp.nombre}`,
        body: [
          `Estimado/a ${emp.nombre},`,
          "",
          `Tu solicitud de vacaciones (${item.tipo}) del ${formatEs(
            parseISO(item.start)
          )} al ${formatEs(parseISO(item.end))} ha sido ${estadoTxt}.`,
          "",
          "Saludos cordiales.",
        ].join("\n"),
      };
    }
    return {
      to: emp.email,
      subject: `Permiso administrativo ${estadoTxt.toLowerCase()} – ${
        emp.nombre
      }`,
      body: [
        `Estimado/a ${emp.nombre},`,
        "",
        `Tu permiso administrativo del ${formatEs(
          parseISO(item.date)
        )} ha sido ${estadoTxt}.`,
        "",
        "Saludos cordiales.",
      ].join("\n"),
    };
  };

  const openEmailPreview = (emp, period) => {
    setEmailPreview(buildEmail(emp, period));
    setCopyStatus("");
  };
  const copyEmailBody = async () => {
    if (!emailPreview) return;
    try {
      await navigator.clipboard.writeText(
        `Para: ${emailPreview.to}\nAsunto: ${emailPreview.subject}\n\n${emailPreview.body}`
      );
      setCopyStatus("Copiado al portapapeles.");
    } catch {
      setCopyStatus(
        "No se pudo copiar automáticamente. Selecciona el texto manualmente."
      );
    }
  };

  const openVacModal = () => {
    setVacForm({ startDate: null, days: 5, tipo: "FLA" });
    setVacError("");
    setVacPickerMonth(new Date());
    setShowVacModal(true);
  };

  const confirmVacation = () => {
    if (!selectedEmployee) return;
    if (!vacForm.startDate) {
      setVacError("Selecciona una fecha de inicio en el calendario.");
      return;
    }
    const days = Math.min(30, Math.max(1, Number(vacForm.days) || 1));
    const start = vacForm.startDate;
    const end = computeVacationEnd(start, days);
    const overlap = findOverlap(selectedEmployee, start, end);
    if (overlap) {
      setVacError(
        `No es posible registrar: la fecha cae dentro del período de inactivación (${formatEs(
          parseISO(overlap.inactiveStart)
        )} – ${formatEs(
          parseISO(overlap.inactiveEnd)
        )}) de vacaciones anteriores.`
      );
      return;
    }
    const inactiveStart = start;
    const inactiveEnd = addDays(addMonths(start, 4), -1);
    const period = {
      id: uid(),
      start: toISO(start),
      end: toISO(end),
      days,
      tipo: vacForm.tipo,
      inactiveStart: toISO(inactiveStart),
      inactiveEnd: toISO(inactiveEnd),
      estado: "PENDIENTE",
    };
    setEmployees((prev) =>
      prev.map((emp) =>
        emp.id === selectedEmployee.id
          ? { ...emp, vacaciones: [...emp.vacaciones, period] }
          : emp
      )
    );
    logAction(
      "Vacaciones solicitadas",
      `${selectedEmployee.nombre}: ${period.tipo} ${period.start} → ${period.end}`
    );
    setShowVacModal(false);
    setViewMonth(start);
    openEmailPreview(selectedEmployee, period);
  };

  const setVacationEstado = (periodId, estado) => {
    const period = selectedEmployee.vacaciones.find((v) => v.id === periodId);
    setEmployees((prev) =>
      prev.map((emp) =>
        emp.id !== selectedEmployee.id
          ? emp
          : {
              ...emp,
              vacaciones: emp.vacaciones.map((v) =>
                v.id === periodId ? { ...v, estado } : v
              ),
            }
      )
    );
    logAction(
      `Vacaciones ${estado.toLowerCase()}`,
      `${selectedEmployee.nombre}: ${period.start} → ${period.end}`
    );
    if (estado === "APROBADO" || estado === "RECHAZADO") {
      setEmailPreview(
        buildStatusEmail(selectedEmployee, period, "vacacion", estado)
      );
      setCopyStatus("");
    }
  };

  const setPermisoEstado = (permId, estado) => {
    const perm = selectedEmployee.permisos.find((p) => p.id === permId);
    setEmployees((prev) =>
      prev.map((emp) =>
        emp.id !== selectedEmployee.id
          ? emp
          : {
              ...emp,
              permisos: emp.permisos.map((p) =>
                p.id === permId ? { ...p, estado } : p
              ),
            }
      )
    );
    logAction(
      `Permiso administrativo ${estado.toLowerCase()}`,
      `${selectedEmployee.nombre}: ${perm.date}`
    );
    if (estado === "APROBADO" || estado === "RECHAZADO") {
      setEmailPreview(
        buildStatusEmail(selectedEmployee, perm, "permiso", estado)
      );
      setCopyStatus("");
    }
  };

  const openPermModal = () => {
    setPermForm({ date: null });
    setPermError("");
    setPermPickerMonth(new Date());
    setShowPermModal(true);
  };

  const confirmPermiso = () => {
    if (!selectedEmployee) return;
    if (selectedEmployee.permisos.length >= 6) {
      setPermError(
        "Este funcionario ya alcanzó el máximo de 6 permisos administrativos."
      );
      return;
    }
    if (!permForm.date) {
      setPermError("Selecciona una fecha en el calendario.");
      return;
    }
    const d = permForm.date;
    if (isVacationDay(selectedEmployee, d)) {
      setPermError(
        "Esa fecha coincide con un día de vacaciones ya registrado."
      );
      return;
    }
    if (selectedEmployee.permisos.some((p) => isSameDay(parseISO(p.date), d))) {
      setPermError(
        "Ya existe un permiso administrativo registrado en esa fecha."
      );
      return;
    }
    const newPerm = { id: uid(), date: toISO(d), estado: "PENDIENTE" };
    setEmployees((prev) =>
      prev.map((emp) =>
        emp.id === selectedEmployee.id
          ? { ...emp, permisos: [...emp.permisos, newPerm] }
          : emp
      )
    );
    logAction(
      "Permiso administrativo solicitado",
      `${selectedEmployee.nombre}: ${newPerm.date}`
    );
    setShowPermModal(false);
  };

  const getDayInfo = (emp, date) => {
    if (!emp) return null;
    for (const v of emp.vacaciones)
      if (date >= parseISO(v.start) && date <= parseISO(v.end))
        return { type: "vacation", period: v };
    const perm = emp.permisos.find((p) => isSameDay(parseISO(p.date), date));
    if (perm) return { type: "permiso", perm };
    for (const v of emp.vacaciones)
      if (date >= parseISO(v.inactiveStart) && date <= parseISO(v.inactiveEnd))
        return { type: "inactive", period: v };
    return null;
  };

  const mainCells = useMemo(
    () => getMonthGrid(viewMonth.getFullYear(), viewMonth.getMonth()),
    [viewMonth]
  );
  const teamCells = useMemo(
    () =>
      getMonthGrid(teamMonth.getFullYear(), teamMonth.getMonth()).filter(
        Boolean
      ),
    [teamMonth]
  );

  const coverageAlerts = useMemo(() => {
    const alerts = [];
    teamCells.forEach((d) => {
      const byGroup = {};
      employees.forEach((emp) => {
        const onVac = emp.vacaciones.some(
          (v) =>
            v.estado !== "RECHAZADO" &&
            d >= parseISO(v.start) &&
            d <= parseISO(v.end)
        );
        if (onVac) {
          const key = `${emp.turnoSistema}|${emp.grupoTurno || "-"}`;
          (byGroup[key] = byGroup[key] || []).push(emp.nombre);
        }
      });
      Object.entries(byGroup).forEach(([key, names]) => {
        if (names.length >= 2) {
          const [sistema, grupo] = key.split("|");
          alerts.push({ date: d, sistema, grupo, names });
        }
      });
    });
    return alerts;
  }, [teamCells, employees]);

  const empById = (id) => employees.find((e) => e.id === id);
  const turnoOptionsFor = (empId) => {
    const emp = empById(empId);
    return emp ? GRUPOS_POR_SISTEMA[emp.turnoSistema] : [];
  };

  const addShiftChange = (e) => {
    e.preventDefault();
    if (
      !shiftForm.empId ||
      !shiftForm.turnoOriginal ||
      !shiftForm.turnoNuevo ||
      !shiftForm.fecha
    )
      return;
    if (
      shiftForm.tipo === "ENTRE_PERSONAL" &&
      (!shiftForm.empId2 || !shiftForm.turnoOriginal2 || !shiftForm.turnoNuevo2)
    )
      return;
    setShiftChanges((prev) => [{ id: uid(), ...shiftForm }, ...prev]);
    setEmployees((prev) =>
      prev.map((emp) => {
        if (emp.id === shiftForm.empId)
          return { ...emp, grupoTurno: shiftForm.turnoNuevo };
        if (shiftForm.tipo === "ENTRE_PERSONAL" && emp.id === shiftForm.empId2)
          return { ...emp, grupoTurno: shiftForm.turnoNuevo2 };
        return emp;
      })
    );
    const a = empById(shiftForm.empId);
    logAction(
      "Cambio de turno",
      `${a?.nombre}: ${shiftForm.turnoOriginal} → ${shiftForm.turnoNuevo}${
        shiftForm.tipo === "ENTRE_PERSONAL"
          ? ` / ${empById(shiftForm.empId2)?.nombre}: ${
              shiftForm.turnoOriginal2
            } → ${shiftForm.turnoNuevo2}`
          : ""
      }`
    );
    setShiftForm((f) => ({
      ...f,
      turnoOriginal: "",
      turnoNuevo: "",
      empId2: "",
      turnoOriginal2: "",
      turnoNuevo2: "",
      motivo: "",
    }));
  };

  const removeShiftChange = (id) => {
    setShiftChanges((prev) => prev.filter((s) => s.id !== id));
    logAction("Cambio de turno eliminado", id);
  };

  const exportExcel = () => {
    const rows = [];
    employees.forEach((emp) => {
      emp.vacaciones.forEach((v) =>
        rows.push({
          Funcionario: emp.nombre,
          Estamento: emp.estamento,
          Sistema: SISTEMA_LABEL[emp.turnoSistema],
          Grupo: emp.grupoTurno || "-",
          Tipo: `Vacaciones ${v.tipo}`,
          Inicio: v.start,
          Termino: v.end,
          Dias: v.days,
          Estado: v.estado,
        })
      );
      emp.permisos.forEach((p) =>
        rows.push({
          Funcionario: emp.nombre,
          Estamento: emp.estamento,
          Sistema: SISTEMA_LABEL[emp.turnoSistema],
          Grupo: emp.grupoTurno || "-",
          Tipo: "Permiso administrativo",
          Inicio: p.date,
          Termino: p.date,
          Dias: 1,
          Estado: p.estado,
        })
      );
    });
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Reporte");
    const wsTurnos = XLSX.utils.json_to_sheet(
      shiftChanges.map((s) => ({
        Fecha: s.fecha,
        Tipo: s.tipo === "SERVICIO" ? "Por servicio" : "Entre funcionarios",
        Funcionario: empById(s.empId)?.nombre,
        De: s.turnoOriginal,
        A: s.turnoNuevo,
        FuncionarioB: empById(s.empId2)?.nombre || "",
        DeB: s.turnoOriginal2 || "",
        AB: s.turnoNuevo2 || "",
        Motivo: s.motivo || "",
      }))
    );
    XLSX.utils.book_append_sheet(wb, wsTurnos, "Cambios de turno");
    XLSX.writeFile(wb, `reporte-personal-${toISO(new Date())}.xlsx`);
  };

  if (!loaded) {
    return (
      <div className="min-h-screen bg-slate-50 flex items-center justify-center font-mono text-slate-400 text-sm">
        Cargando datos guardados…
      </div>
    );
  }

  return (
    <div
      className="min-h-screen bg-slate-50 text-slate-800"
      style={{ fontFamily: "'Inter', sans-serif" }}
    >
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@500;600;700&family=Inter:wght@400;500;600&family=IBM+Plex+Mono:wght@400;500;600&display=swap');
        .font-display { font-family: 'Space Grotesk', sans-serif; }
        .font-mono { font-family: 'IBM Plex Mono', monospace; }
        @media print {
          .no-print { display: none !important; }
          body { background: white !important; }
        }
      `}</style>
      <header className="bg-slate-900 text-slate-100 border-b-4 border-amber-400 no-print">
        <div className="max-w-6xl mx-auto px-6 py-5 flex items-center justify-between flex-wrap gap-3">
          <div>
            <p className="font-mono text-[11px] tracking-widest text-amber-400 mb-1">
              CONTROL DE PERSONAL — PARTE N° 001
            </p>
            <h1 className="font-display text-2xl font-700 tracking-tight">
              Vacaciones, Permisos &amp; Turnos
            </h1>
          </div>
          <div className="flex items-center gap-3">
            <div className="font-mono text-xs text-slate-400 text-right">
              <p className="text-slate-500">Personal registrado</p>
              <p className="text-slate-100 text-lg">
                {String(employees.length).padStart(2, "0")}
              </p>
            </div>
            <div className="flex rounded-lg overflow-hidden border border-slate-700">
              <button
                onClick={() => setRole("ADMIN")}
                className={`text-xs font-mono px-3 py-1.5 ${
                  isAdmin
                    ? "bg-amber-400 text-amber-950"
                    : "bg-slate-800 text-slate-400 hover:text-slate-200"
                }`}
              >
                Administrador
              </button>
              <button
                onClick={() => setRole("FUNCIONARIO")}
                className={`text-xs font-mono px-3 py-1.5 ${
                  !isAdmin
                    ? "bg-amber-400 text-amber-950"
                    : "bg-slate-800 text-slate-400 hover:text-slate-200"
                }`}
              >
                Funcionario
              </button>
            </div>
          </div>
        </div>
        <div className="max-w-6xl mx-auto px-6 flex gap-1 border-t border-slate-800">
          {[
            ["ficha", "Ficha individual"],
            ["equipo", "Calendario de equipo"],
            ["turnos", "Cambios de turno"],
            ...(isAdmin ? [["auditoria", "Auditoría"]] : []),
          ].map(([key, label]) => (
            <button
              key={key}
              onClick={() => setActiveTab(key)}
              className={`font-mono text-xs px-4 py-2.5 border-b-2 transition-colors ${
                activeTab === key
                  ? "border-amber-400 text-amber-300"
                  : "border-transparent text-slate-400 hover:text-slate-200"
              }`}
            >
              {label}
            </button>
          ))}
        </div>
      </header>
      {!isAdmin && (
        <div className="max-w-6xl mx-auto px-6 pt-4 no-print">
          <p className="text-xs bg-amber-50 border border-amber-200 text-amber-800 rounded-lg px-3 py-2 font-mono">
            Modo funcionario: solo puedes solicitar vacaciones y permisos.
            Aprobación, cambios de turno y auditoría requieren rol
            Administrador.
          </p>
        </div>
      )}

      {/* ===================== MODAL SOLICITAR VACACIONES ===================== */}
      {showVacModal && selectedEmployee && (
        <div className="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-4">
          <div className="bg-white rounded-xl shadow-xl max-w-md w-full p-6 space-y-4">
            <div className="flex items-center justify-between">
              <h3 className="font-display font-700 text-lg">
                Solicitar vacaciones
              </h3>
              <button
                onClick={() => setShowVacModal(false)}
                className="text-slate-400 hover:text-slate-600 font-mono text-sm"
              >
                ✕
              </button>
            </div>
            {vacError && (
              <p className="text-xs bg-red-50 border border-red-200 text-red-700 rounded-lg p-3 font-mono">
                {vacError}
              </p>
            )}
            <div className="space-y-3">
              <div>
                <label className="block text-xs font-mono text-slate-500 mb-1">
                  Tipo de vacaciones
                </label>
                <select
                  value={vacForm.tipo}
                  onChange={(e) =>
                    setVacForm({ ...vacForm, tipo: e.target.value })
                  }
                  className="w-full text-sm border border-slate-300 rounded-lg px-3 py-2"
                >
                  <option value="FLA">FLA (Feriado Legal Adicional)</option>
                  <option value="NOCIVA">Vacaciones nocivas</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-mono text-slate-500 mb-1">
                  Cantidad de días hábiles
                </label>
                <input
                  type="number"
                  min="1"
                  max="30"
                  value={vacForm.days}
                  onChange={(e) =>
                    setVacForm({ ...vacForm, days: e.target.value })
                  }
                  className="w-full text-sm border border-slate-300 rounded-lg px-3 py-2 font-mono"
                />
              </div>
              <div>
                <label className="block text-xs font-mono text-slate-500 mb-1">
                  Selecciona la fecha de inicio
                </label>
                <MiniCalendar
                  month={vacPickerMonth}
                  onMonthChange={setVacPickerMonth}
                  selected={vacForm.startDate}
                  onSelect={(d) => setVacForm({ ...vacForm, startDate: d })}
                  disabledCheck={(d) =>
                    isInsideAnyInactive(selectedEmployee, d)
                  }
                />
                {vacForm.startDate && (
                  <p className="text-xs font-mono text-teal-700 mt-2">
                    Inicio: {formatEs(vacForm.startDate)} → Término estimado:{" "}
                    {formatEs(
                      computeVacationEnd(
                        vacForm.startDate,
                        Number(vacForm.days) || 1
                      )
                    )}
                  </p>
                )}
              </div>
            </div>
            <div className="flex justify-end gap-2 pt-2">
              <button
                onClick={() => setShowVacModal(false)}
                className="px-4 py-2 rounded-lg text-sm border border-slate-300 text-slate-600 hover:bg-slate-50"
              >
                Cancelar
              </button>
              <button
                onClick={confirmVacation}
                className="px-4 py-2 rounded-lg text-sm bg-teal-700 text-white hover:bg-teal-800 font-medium"
              >
                Confirmar solicitud
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ===================== MODAL SOLICITAR PERMISO ===================== */}
      {showPermModal && selectedEmployee && (
        <div className="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-4">
          <div className="bg-white rounded-xl shadow-xl max-w-md w-full p-6 space-y-4">
            <div className="flex items-center justify-between">
              <h3 className="font-display font-700 text-lg">
                Solicitar permiso administrativo
              </h3>
              <button
                onClick={() => setShowPermModal(false)}
                className="text-slate-400 hover:text-slate-600 font-mono text-sm"
              >
                ✕
              </button>
            </div>
            {permError && (
              <p className="text-xs bg-red-50 border border-red-200 text-red-700 rounded-lg p-3 font-mono">
                {permError}
              </p>
            )}
            <div className="space-y-3">
              <div>
                <label className="block text-xs font-mono text-slate-500 mb-1">
                  Selecciona la fecha del permiso
                </label>
                <MiniCalendar
                  month={permPickerMonth}
                  onMonthChange={setPermPickerMonth}
                  selected={permForm.date}
                  onSelect={(d) => setPermForm({ ...permForm, date: d })}
                />
                {permForm.date && (
                  <p className="text-xs font-mono text-blue-700 mt-2">
                    Fecha seleccionada: {formatEs(permForm.date)}
                  </p>
                )}
              </div>
            </div>
            <div className="flex justify-end gap-2 pt-2">
              <button
                onClick={() => setShowPermModal(false)}
                className="px-4 py-2 rounded-lg text-sm border border-slate-300 text-slate-600 hover:bg-slate-50"
              >
                Cancelar
              </button>
              <button
                onClick={confirmPermiso}
                className="px-4 py-2 rounded-lg text-sm bg-blue-600 text-white hover:bg-blue-700 font-medium"
              >
                Confirmar permiso
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ===================== MODAL VISTA PREVIA CORREO ===================== */}
      {emailPreview && (
        <div className="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-4">
          <div className="bg-white rounded-xl shadow-xl max-w-lg w-full p-6 space-y-4">
            <div className="flex items-center justify-between">
              <h3 className="font-display font-700 text-lg">
                Notificación por correo electrónico
              </h3>
              <button
                onClick={() => setEmailPreview(null)}
                className="text-slate-400 hover:text-slate-600 font-mono text-sm"
              >
                ✕
              </button>
            </div>
            <div className="bg-slate-50 border border-slate-200 rounded-lg p-4 font-mono text-xs space-y-2">
              <p>
                <strong className="text-slate-500">Para:</strong>{" "}
                {emailPreview.to}
              </p>
              <p>
                <strong className="text-slate-500">Asunto:</strong>{" "}
                {emailPreview.subject}
              </p>
              <hr className="border-slate-200 my-2" />
              <div className="whitespace-pre-wrap text-slate-700">
                {emailPreview.body}
              </div>
            </div>
            {copyStatus && (
              <p className="text-xs text-emerald-600 font-mono">{copyStatus}</p>
            )}
            <div className="flex justify-end gap-2 pt-2">
              <button
                onClick={copyEmailBody}
                className="px-4 py-2 rounded-lg text-sm border border-slate-300 text-slate-700 hover:bg-slate-50 font-mono"
              >
                Copiar correo
              </button>
              <button
                onClick={() => setEmailPreview(null)}
                className="px-4 py-2 rounded-lg text-sm bg-slate-900 text-white hover:bg-slate-800"
              >
                Cerrar
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ===================== TAB: FICHA INDIVIDUAL ===================== */}
      {activeTab === "ficha" && (
        <div className="max-w-6xl mx-auto px-6 py-6 grid grid-cols-1 lg:grid-cols-[280px_1fr] gap-6">
          <aside className="space-y-3 no-print">
            <div className="flex items-center justify-between">
              <h2 className="font-display font-600 text-sm text-slate-500 tracking-wide uppercase">
                Personal
              </h2>
              {isAdmin && (
                <button
                  onClick={() => setShowAddEmployee((s) => !s)}
                  className="text-xs font-mono px-2 py-1 rounded bg-teal-700 text-white hover:bg-teal-800"
                >
                  + Agregar
                </button>
              )}
            </div>
            {showAddEmployee && isAdmin && (
              <form
                onSubmit={handleAddEmployee}
                className="bg-white border border-slate-200 rounded-lg p-3 space-y-2"
              >
                <input
                  required
                  placeholder="Nombre completo"
                  value={newEmp.nombre}
                  onChange={(e) =>
                    setNewEmp({ ...newEmp, nombre: e.target.value })
                  }
                  className="w-full text-sm border border-slate-300 rounded px-2 py-1.5 focus:outline-none focus:ring-2 focus:ring-teal-500"
                />
                <input
                  required
                  type="email"
                  placeholder="correo@institucion.cl"
                  value={newEmp.email}
                  onChange={(e) =>
                    setNewEmp({ ...newEmp, email: e.target.value })
                  }
                  className="w-full text-sm border border-slate-300 rounded px-2 py-1.5 focus:outline-none focus:ring-2 focus:ring-teal-500"
                />
                <select
                  value={newEmp.estamento}
                  onChange={(e) =>
                    setNewEmp({ ...newEmp, estamento: e.target.value })
                  }
                  className="w-full text-sm border border-slate-300 rounded px-2 py-1.5"
                >
                  <option value="PAC">PAC</option>
                  <option value="LEY">LEY</option>
                </select>
                <select
                  value={newEmp.turnoSistema}
                  onChange={(e) => {
                    const sistema = e.target.value;
                    setNewEmp({
                      ...newEmp,
                      turnoSistema: sistema,
                      grupoTurno: GRUPOS_POR_SISTEMA[sistema][0] || "",
                    });
                  }}
                  className="w-full text-sm border border-slate-300 rounded px-2 py-1.5"
                >
                  <option value="CUARTO_TURNO">
                    Sistema Cuarto Turno (A-D)
                  </option>
                  <option value="DOS_POR_DOS">Sistema Dos por Dos (A-B)</option>
                  <option value="NINGUNO">Sin sistema de turno</option>
                </select>
                {GRUPOS_POR_SISTEMA[newEmp.turnoSistema].length > 0 && (
                  <select
                    value={newEmp.grupoTurno}
                    onChange={(e) =>
                      setNewEmp({ ...newEmp, grupoTurno: e.target.value })
                    }
                    className="w-full text-sm border border-slate-300 rounded px-2 py-1.5"
                  >
                    {GRUPOS_POR_SISTEMA[newEmp.turnoSistema].map((g) => (
                      <option key={g} value={g}>
                        Grupo {g}
                      </option>
                    ))}
                  </select>
                )}
                <button
                  type="submit"
                  className="w-full text-sm bg-slate-900 text-white rounded px-2 py-1.5 hover:bg-slate-800"
                >
                  Guardar
                </button>
              </form>
            )}
            <ul className="space-y-1.5">
              {employees.map((emp) => (
                <li key={emp.id}>
                  <button
                    onClick={() => {
                      setSelectedId(emp.id);
                      setViewMonth(new Date());
                    }}
                    className={`w-full text-left px-3 py-2 rounded-lg border flex flex-col gap-1 transition-colors ${
                      emp.id === selectedId
                        ? "bg-teal-700 border-teal-700 text-white"
                        : "bg-white border-slate-200 hover:border-teal-300"
                    }`}
                  >
                    <span className="text-sm truncate">{emp.nombre}</span>
                    <span className="flex gap-1.5 flex-wrap">
                      <EstamentoBadge value={emp.estamento} />
                      <SistemaBadge
                        sistema={emp.turnoSistema}
                        grupo={emp.grupoTurno}
                      />
                    </span>
                  </button>
                  {emp.id === selectedId && isAdmin && (
                    <button
                      onClick={() => handleRemoveEmployee(emp.id)}
                      className="text-[11px] text-slate-400 hover:text-red-500 mt-1 ml-1 font-mono"
                    >
                      eliminar registro
                    </button>
                  )}
                </li>
              ))}
            </ul>
          </aside>
          <main className="space-y-6">
            {!selectedEmployee ? (
              <div className="bg-white border border-slate-200 rounded-xl p-10 text-center text-slate-400">
                Agrega o selecciona un funcionario para comenzar.
              </div>
            ) : (
              <>
                <div className="bg-white border border-slate-200 rounded-xl p-5 flex flex-wrap items-center justify-between gap-4">
                  <div>
                    <div className="flex items-center gap-2 mb-1 flex-wrap">
                      <h2 className="font-display text-lg font-700">
                        {selectedEmployee.nombre}
                      </h2>
                      <EstamentoBadge value={selectedEmployee.estamento} />
                      <SistemaBadge
                        sistema={selectedEmployee.turnoSistema}
                        grupo={selectedEmployee.grupoTurno}
                      />
                    </div>
                    <p className="text-sm text-slate-500 font-mono">
                      {selectedEmployee.email}
                    </p>
                  </div>
                  <div className="flex gap-2 no-print">
                    <button
                      onClick={openVacModal}
                      className="text-sm font-medium px-3 py-2 rounded-lg bg-amber-400 text-amber-950 hover:bg-amber-300"
                    >
                      Solicitar vacaciones
                    </button>
                    <button
                      onClick={openPermModal}
                      disabled={selectedEmployee.permisos.length >= 6}
                      className="text-sm font-medium px-3 py-2 rounded-lg bg-blue-600 text-white hover:bg-blue-700 disabled:opacity-40 disabled:cursor-not-allowed"
                    >
                      Permiso administrativo ({selectedEmployee.permisos.length}
                      /6)
                    </button>
                  </div>
                </div>
                <div className="bg-white border border-slate-200 rounded-xl p-5">
                  <div className="flex items-center justify-between mb-4">
                    <button
                      onClick={() => setViewMonth(addMonths(viewMonth, -1))}
                      className="w-8 h-8 rounded-md hover:bg-slate-100 text-slate-600 no-print"
                    >
                      ‹
                    </button>
                    <h3 className="font-display font-600 text-base">
                      {monthLabel(viewMonth)}
                    </h3>
                    <button
                      onClick={() => setViewMonth(addMonths(viewMonth, 1))}
                      className="w-8 h-8 rounded-md hover:bg-slate-100 text-slate-600 no-print"
                    >
                      ›
                    </button>
                  </div>
                  <div className="grid grid-cols-7 gap-1.5 mb-1.5">
                    {["Lun", "Mar", "Mié", "Jue", "Vie", "Sáb", "Dom"].map(
                      (d) => (
                        <div
                          key={d}
                          className="text-center text-[11px] font-mono text-slate-400"
                        >
                          {d}
                        </div>
                      )
                    )}
                  </div>
                  <div className="grid grid-cols-7 gap-1.5">
                    {mainCells.map((d, i) => {
                      if (!d) return <div key={i} />;
                      const info = getDayInfo(selectedEmployee, d);
                      let cellClasses = "bg-slate-50 text-slate-600";
                      let numberClasses = "";
                      let label = "";
                      if (info?.type === "vacation") {
                        cellClasses =
                          info.period.tipo === "FLA"
                            ? "bg-teal-600 text-white"
                            : "bg-purple-600 text-white";
                        label = info.period.tipo;
                      } else if (info?.type === "inactive") {
                        cellClasses = "bg-amber-200";
                        numberClasses = "text-red-600 font-bold";
                      } else if (info?.type === "permiso") {
                        cellClasses = "bg-blue-50 ring-2 ring-blue-500";
                        label = "P.A.";
                      }
                      return (
                        <div
                          key={i}
                          className={`h-14 rounded-md flex flex-col items-center justify-center font-mono text-xs ${cellClasses} ${
                            isHoliday(d) ? "border-2 border-red-400" : ""
                          }`}
                          title={isHoliday(d) ? holidayName(d) : ""}
                        >
                          <span className={numberClasses}>{d.getDate()}</span>
                          {label && (
                            <span className="text-[9px] leading-none mt-0.5 opacity-90">
                              {label}
                            </span>
                          )}
                        </div>
                      );
                    })}
                  </div>
                  <div className="flex flex-wrap gap-4 mt-4 pt-4 border-t border-slate-100 text-[11px] font-mono text-slate-500">
                    <span className="flex items-center gap-1.5">
                      <span className="w-3 h-3 rounded bg-teal-600 inline-block" />{" "}
                      Vacaciones FLA
                    </span>
                    <span className="flex items-center gap-1.5">
                      <span className="w-3 h-3 rounded bg-purple-600 inline-block" />{" "}
                      Vacaciones nocivas
                    </span>
                    <span className="flex items-center gap-1.5">
                      <span className="w-3 h-3 rounded bg-amber-200 inline-block border border-red-300" />{" "}
                      Inactivación (4 meses) — número en rojo
                    </span>
                    <span className="flex items-center gap-1.5">
                      <span className="w-3 h-3 rounded bg-blue-50 ring-2 ring-blue-500 inline-block" />{" "}
                      Permiso administrativo
                    </span>
                    <span className="flex items-center gap-1.5">
                      <span className="w-3 h-3 rounded border-2 border-red-400 inline-block" />{" "}
                      Feriado legal
                    </span>
                  </div>
                </div>
                <div className="space-y-3">
                  <h3 className="font-display font-600 text-sm text-slate-500 tracking-wide uppercase">
                    Períodos de vacaciones
                  </h3>
                  {selectedEmployee.vacaciones.length === 0 && (
                    <p className="text-sm text-slate-400 bg-white border border-slate-200 rounded-lg p-4">
                      Aún no hay vacaciones registradas.
                    </p>
                  )}
                  {selectedEmployee.vacaciones
                    .slice()
                    .sort((a, b) => (a.start < b.start ? 1 : -1))
                    .map((v) => (
                      <div
                        key={v.id}
                        className="bg-white border border-slate-200 rounded-lg p-4"
                      >
                        <div className="flex flex-wrap items-center justify-between gap-3">
                          <div>
                            <div className="flex items-center gap-2 mb-1 flex-wrap">
                              <p className="font-medium text-sm">
                                {v.tipo === "FLA" ? "FLA" : "Nociva"} ·{" "}
                                {formatEs(parseISO(v.start))} —{" "}
                                {formatEs(parseISO(v.end))}{" "}
                                <span className="text-slate-400 font-mono text-xs">
                                  ({v.days} días)
                                </span>
                              </p>
                              <StatusBadge estado={v.estado} />
                            </div>
                            <p className="text-xs text-red-600 font-mono">
                              Inactivo hasta {formatEs(parseISO(v.inactiveEnd))}
                            </p>
                          </div>
                          <div className="flex flex-col items-end gap-2 no-print">
                            <StatusButtons
                              estado={v.estado}
                              onChange={(e) => setVacationEstado(v.id, e)}
                              disabled={!isAdmin}
                            />
                            <button
                              onClick={() =>
                                openEmailPreview(selectedEmployee, v)
                              }
                              className="text-xs font-mono px-2.5 py-1.5 rounded bg-slate-900 text-white hover:bg-slate-800"
                            >
                              Enviar correo
                            </button>
                          </div>
                        </div>
                      </div>
                    ))}
                </div>
                <div className="space-y-3">
                  <h3 className="font-display font-600 text-sm text-slate-500 tracking-wide uppercase">
                    Permisos administrativos
                  </h3>
                  {selectedEmployee.permisos.length === 0 && (
                    <p className="text-sm text-slate-400 bg-white border border-slate-200 rounded-lg p-4">
                      Aún no hay permisos administrativos registrados.
                    </p>
                  )}
                  {selectedEmployee.permisos
                    .slice()
                    .sort((a, b) => (a.date < b.date ? 1 : -1))
                    .map((p) => (
                      <div
                        key={p.id}
                        className="bg-white border border-slate-200 rounded-lg p-3 flex items-center justify-between gap-3"
                      >
                        <div className="flex items-center gap-2">
                          <span className="text-sm font-medium">
                            {formatEs(parseISO(p.date))}
                          </span>
                          <StatusBadge estado={p.estado} />
                        </div>
                        <div className="no-print">
                          <StatusButtons
                            estado={p.estado}
                            onChange={(e) => setPermisoEstado(p.id, e)}
                            disabled={!isAdmin}
                          />
                        </div>
                      </div>
                    ))}
                </div>
              </>
            )}
          </main>
        </div>
      )}

      {/* ===================== TAB: CALENDARIO DE EQUIPO ===================== */}
      {activeTab === "equipo" && (
        <div className="max-w-6xl mx-auto px-6 py-6 space-y-4">
          <div className="flex justify-end gap-2 no-print">
            <button
              onClick={exportExcel}
              className="text-sm font-mono px-3 py-1.5 rounded bg-emerald-600 text-white hover:bg-emerald-700"
            >
              Exportar a Excel
            </button>
            <button
              onClick={() => window.print()}
              className="text-sm font-mono px-3 py-1.5 rounded bg-slate-700 text-white hover:bg-slate-800"
            >
              Imprimir / PDF
            </button>
          </div>
          <div className="bg-white border border-slate-200 rounded-xl p-5">
            <div className="flex items-center justify-between mb-4">
              <button
                onClick={() => setTeamMonth(addMonths(teamMonth, -1))}
                className="w-8 h-8 rounded-md hover:bg-slate-100 text-slate-600 no-print"
              >
                ‹
              </button>
              <h3 className="font-display font-600 text-base">
                Personal en vacaciones — {monthLabel(teamMonth)}
              </h3>
              <button
                onClick={() => setTeamMonth(addMonths(teamMonth, 1))}
                className="w-8 h-8 rounded-md hover:bg-slate-100 text-slate-600 no-print"
              >
                ›
              </button>
            </div>
            <div className="overflow-x-auto">
              <table className="border-collapse w-full">
                <thead>
                  <tr>
                    <th className="text-left text-xs font-mono text-slate-400 sticky left-0 bg-white pr-3 pb-2 min-w-[160px]">
                      Funcionario
                    </th>
                    {teamCells.map((d) => (
                      <th
                        key={d.toISOString()}
                        className={`text-[10px] font-mono font-normal w-6 pb-2 ${
                          isHoliday(d) ? "text-red-500" : "text-slate-400"
                        }`}
                      >
                        {d.getDate()}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {employees.map((emp) => (
                    <tr key={emp.id} className="border-t border-slate-100">
                      <td className="text-xs py-2 pr-3 sticky left-0 bg-white whitespace-nowrap">
                        {emp.nombre} <EstamentoBadge value={emp.estamento} />
                      </td>
                      {teamCells.map((d) => {
                        const v = emp.vacaciones.find(
                          (v) => d >= parseISO(v.start) && d <= parseISO(v.end)
                        );
                        const p = emp.permisos.find((p) =>
                          isSameDay(parseISO(p.date), d)
                        );
                        let cls = "";
                        if (v)
                          cls =
                            v.tipo === "FLA" ? "bg-teal-600" : "bg-purple-600";
                        else if (p) cls = "bg-blue-500";
                        return (
                          <td key={d.toISOString()} className="p-0.5">
                            <div
                              className={`h-5 rounded-sm ${cls}`}
                              title={
                                v
                                  ? `${emp.nombre}: ${v.tipo} (${formatShort(
                                      parseISO(v.start)
                                    )}–${formatShort(parseISO(v.end))})`
                                  : p
                                  ? `${emp.nombre}: permiso administrativo`
                                  : ""
                              }
                            />
                          </td>
                        );
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div className="flex flex-wrap gap-4 mt-4 pt-4 border-t border-slate-100 text-[11px] font-mono text-slate-500">
              <span className="flex items-center gap-1.5">
                <span className="w-3 h-3 rounded bg-teal-600 inline-block" />{" "}
                Vacaciones FLA
              </span>
              <span className="flex items-center gap-1.5">
                <span className="w-3 h-3 rounded bg-purple-600 inline-block" />{" "}
                Vacaciones nocivas
              </span>
              <span className="flex items-center gap-1.5">
                <span className="w-3 h-3 rounded bg-blue-500 inline-block" />{" "}
                Permiso administrativo
              </span>
              <span className="flex items-center gap-1.5 text-red-500">
                Números en rojo = feriado legal
              </span>
            </div>
          </div>
          <div className="bg-white border border-slate-200 rounded-xl p-5">
            <h3 className="font-display font-600 text-sm text-slate-500 tracking-wide uppercase mb-3">
              Alertas de cobertura — {monthLabel(teamMonth)}
            </h3>
            <p className="text-xs text-slate-400 mb-3">
              Días donde 2 o más funcionarios del mismo sistema/grupo de turno
              coinciden de vacaciones.
            </p>
            {coverageAlerts.length === 0 ? (
              <p className="text-sm text-emerald-600">
                Sin coincidencias de riesgo este mes.
              </p>
            ) : (
              <ul className="space-y-1.5">
                {coverageAlerts.map((a, i) => (
                  <li
                    key={i}
                    className="text-sm bg-red-50 border border-red-100 text-red-700 rounded px-3 py-1.5"
                  >
                    ⚠ {formatEs(a.date)} · {SISTEMA_LABEL[a.sistema]}
                    {a.grupo !== "-" ? ` Grupo ${a.grupo}` : ""}:{" "}
                    {a.names.join(", ")}
                  </li>
                ))}
              </ul>
            )}
          </div>
        </div>
      )}

      {/* ===================== TAB: CAMBIOS DE TURNO ===================== */}
      {activeTab === "turnos" && (
        <div className="max-w-6xl mx-auto px-6 py-6 space-y-6">
          {isAdmin ? (
            <form
              onSubmit={addShiftChange}
              className="bg-white border border-slate-200 rounded-xl p-5 space-y-4"
            >
              <h3 className="font-display font-700 text-base">
                Registrar cambio de turno
              </h3>
              <div className="flex gap-4 text-sm">
                <label className="flex items-center gap-1.5">
                  <input
                    type="radio"
                    checked={shiftForm.tipo === "SERVICIO"}
                    onChange={() =>
                      setShiftForm({ ...shiftForm, tipo: "SERVICIO" })
                    }
                  />{" "}
                  Cambio realizado por el servicio
                </label>
                <label className="flex items-center gap-1.5">
                  <input
                    type="radio"
                    checked={shiftForm.tipo === "ENTRE_PERSONAL"}
                    onChange={() =>
                      setShiftForm({ ...shiftForm, tipo: "ENTRE_PERSONAL" })
                    }
                  />{" "}
                  Cambio entre funcionarios
                </label>
              </div>
              <div className="grid sm:grid-cols-2 gap-3">
                <label className="text-sm">
                  <span className="block text-slate-500 mb-1">
                    Fecha del cambio
                  </span>
                  <input
                    type="date"
                    value={shiftForm.fecha}
                    onChange={(e) =>
                      setShiftForm({ ...shiftForm, fecha: e.target.value })
                    }
                    className="w-full border border-slate-300 rounded px-2 py-1.5"
                  />
                </label>
                <label className="text-sm">
                  <span className="block text-slate-500 mb-1">
                    Funcionario {shiftForm.tipo === "ENTRE_PERSONAL" ? "A" : ""}
                  </span>
                  <select
                    value={shiftForm.empId}
                    onChange={(e) =>
                      setShiftForm({
                        ...shiftForm,
                        empId: e.target.value,
                        turnoOriginal: "",
                        turnoNuevo: "",
                      })
                    }
                    className="w-full border border-slate-300 rounded px-2 py-1.5"
                  >
                    {employees.map((emp) => (
                      <option key={emp.id} value={emp.id}>
                        {emp.nombre} — {SISTEMA_LABEL[emp.turnoSistema]}
                        {emp.grupoTurno ? ` (Grupo ${emp.grupoTurno})` : ""}
                      </option>
                    ))}
                  </select>
                </label>
                <label className="text-sm">
                  <span className="block text-slate-500 mb-1">
                    Turno original (grupo)
                  </span>
                  <select
                    value={shiftForm.turnoOriginal}
                    onChange={(e) =>
                      setShiftForm({
                        ...shiftForm,
                        turnoOriginal: e.target.value,
                      })
                    }
                    className="w-full border border-slate-300 rounded px-2 py-1.5"
                  >
                    <option value="">Selecciona...</option>
                    {turnoOptionsFor(shiftForm.empId).map((t) => (
                      <option key={t} value={t}>
                        Turno {t}
                      </option>
                    ))}
                  </select>
                </label>
                <label className="text-sm">
                  <span className="block text-slate-500 mb-1">
                    Turno nuevo (grupo)
                  </span>
                  <select
                    value={shiftForm.turnoNuevo}
                    onChange={(e) =>
                      setShiftForm({ ...shiftForm, turnoNuevo: e.target.value })
                    }
                    className="w-full border border-slate-300 rounded px-2 py-1.5"
                  >
                    <option value="">Selecciona...</option>
                    {turnoOptionsFor(shiftForm.empId).map((t) => (
                      <option key={t} value={t}>
                        Turno {t}
                      </option>
                    ))}
                  </select>
                </label>
              </div>
              {shiftForm.tipo === "ENTRE_PERSONAL" && (
                <div className="grid sm:grid-cols-2 gap-3 pt-2 border-t border-slate-100">
                  <label className="text-sm">
                    <span className="block text-slate-500 mb-1">
                      Funcionario B
                    </span>
                    <select
                      value={shiftForm.empId2}
                      onChange={(e) =>
                        setShiftForm({
                          ...shiftForm,
                          empId2: e.target.value,
                          turnoOriginal2: "",
                          turnoNuevo2: "",
                        })
                      }
                      className="w-full border border-slate-300 rounded px-2 py-1.5"
                    >
                      <option value="">Selecciona...</option>
                      {employees
                        .filter((e) => e.id !== shiftForm.empId)
                        .map((emp) => (
                          <option key={emp.id} value={emp.id}>
                            {emp.nombre} — {SISTEMA_LABEL[emp.turnoSistema]}
                            {emp.grupoTurno ? ` (Grupo ${emp.grupoTurno})` : ""}
                          </option>
                        ))}
                    </select>
                  </label>
                  <div />
                  <label className="text-sm">
                    <span className="block text-slate-500 mb-1">
                      Turno original B
                    </span>
                    <select
                      value={shiftForm.turnoOriginal2}
                      onChange={(e) =>
                        setShiftForm({
                          ...shiftForm,
                          turnoOriginal2: e.target.value,
                        })
                      }
                      className="w-full border border-slate-300 rounded px-2 py-1.5"
                    >
                      <option value="">Selecciona...</option>
                      {turnoOptionsFor(shiftForm.empId2).map((t) => (
                        <option key={t} value={t}>
                          Turno {t}
                        </option>
                      ))}
                    </select>
                  </label>
                  <label className="text-sm">
                    <span className="block text-slate-500 mb-1">
                      Turno nuevo B
                    </span>
                    <select
                      value={shiftForm.turnoNuevo2}
                      onChange={(e) =>
                        setShiftForm({
                          ...shiftForm,
                          turnoNuevo2: e.target.value,
                        })
                      }
                      className="w-full border border-slate-300 rounded px-2 py-1.5"
                    >
                      <option value="">Selecciona...</option>
                      {turnoOptionsFor(shiftForm.empId2).map((t) => (
                        <option key={t} value={t}>
                          Turno {t}
                        </option>
                      ))}
                    </select>
                  </label>
                </div>
              )}
              <label className="text-sm block">
                <span className="block text-slate-500 mb-1">
                  Motivo / observación (opcional)
                </span>
                <textarea
                  value={shiftForm.motivo}
                  onChange={(e) =>
                    setShiftForm({ ...shiftForm, motivo: e.target.value })
                  }
                  rows={2}
                  className="w-full border border-slate-300 `rounded px-2 py-1.5"
                />
              </label>
              <button
                type="submit"
                className="text-sm font-medium px-4 py-2 rounded-lg bg-slate-900 text-white hover:bg-slate-800"
              >
                Registrar cambio
              </button>
            </form>
          ) : (
            <p className="text-xs bg-amber-50 border border-amber-200 text-amber-800 rounded-lg px-3 py-2 font-mono">
              Solo el rol Administrador puede registrar cambios de turno. Puedes
              ver el historial abajo.
            </p>
          )}
          <div className="space-y-3">
            <h3 className="font-display font-600 text-sm text-slate-500 tracking-wide uppercase">
              Historial de cambios
            </h3>
            {shiftChanges.length === 0 && (
              <p className="text-sm text-slate-400 bg-white border border-slate-200 rounded-lg p-4">
                Sin registros todavía.
              </p>
            )}
            {shiftChanges.map((s) => {
              const empA = empById(s.empId);
              const empB = empById(s.empId2);
              return (
                <div
                  key={s.id}
                  className="bg-white border border-slate-200 rounded-lg p-4 flex items-start justify-between gap-3"
                >
                  <div className="text-sm space-y-1">
                    <p className="font-medium">
                      {formatEs(parseISO(s.fecha))} ·{" "}
                      {s.tipo === "SERVICIO"
                        ? "Cambio por servicio"
                        : "Cambio entre funcionarios"}
                    </p>
                    <p className="text-slate-600">
                      {empA?.nombre}:{" "}
                      <span className="font-mono text-xs">
                        Turno {s.turnoOriginal} → Turno {s.turnoNuevo}
                      </span>
                    </p>
                    {s.tipo === "ENTRE_PERSONAL" && empB && (
                      <p className="text-slate-600">
                        {empB.nombre}:{" "}
                        <span className="font-mono text-xs">
                          Turno {s.turnoOriginal2} → Turno {s.turnoNuevo2}
                        </span>
                      </p>
                    )}
                    {s.motivo && (
                      <p className="text-slate-400 text-xs">{s.motivo}</p>
                    )}
                  </div>
                  {isAdmin && (
                    <button
                      onClick={() => removeShiftChange(s.id)}
                      className="text-[11px] text-slate-400 hover:text-red-500 font-mono no-print"
                    >
                      eliminar
                    </button>
                  )}
                </div>
              );
            })}
          </div>
        </div>
      )}

      {/* ===================== TAB: AUDITORÍA ===================== */}
      {activeTab === "auditoria" && isAdmin && (
        <div className="max-w-6xl mx-auto px-6 py-6 space-y-4">
          <div className="bg-white border border-slate-200 rounded-xl p-5 space-y-4">
            <div className="flex items-center justify-between">
              <h3 className="font-display font-600 text-sm text-slate-500 tracking-wide uppercase">
                Registro de Auditoría y Trazabilidad
              </h3>
              <span className="text-xs font-mono text-slate-400">
                Total eventos: {auditLog.length}
              </span>
            </div>
            {auditLog.length === 0 ? (
              <p className="text-sm text-slate-400">
                Sin registros de auditoría.
              </p>
            ) : (
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs font-mono">
                  <thead>
                    <tr className="border-b border-slate-200 text-slate-400">
                      <th className="pb-2 pr-4">Fecha / Hora</th>
                      <th className="pb-2 pr-4">Actor</th>
                      <th className="pb-2 pr-4">Acción</th>
                      <th className="pb-2">Detalle</th>
                    </tr>
                  </thead>
                  <tbody>
                    {auditLog.log ? null : null}
                    {auditLog.map((log) => (
                      <tr key={log.id} className="border-b border-slate-100">
                        <td className="py-2.5 pr-4 text-slate-500 whitespace-nowrap">
                          {formatDateTime(log.timestamp)}
                        </td>
                        <td className="py-2.5 pr-4">
                          <span className="px-1.5 py-0.5 rounded bg-slate-100 text-slate-700">
                            {log.actor}
                          </span>
                        </td>
                        <td className="py-2.5 pr-4 font-medium text-slate-800">
                          {log.action}
                        </td>
                        <td className="py-2.5 text-slate-600">{log.detail}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        </div>
      )}
    </div>
  );
}
