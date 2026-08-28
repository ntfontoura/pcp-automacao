import { useState, useEffect, useMemo } from 'react';
import * as XLSX from 'xlsx';
import {
  LayoutDashboard, ClipboardList, CalendarDays, Settings as SettingsIcon,
  LogOut, Lock, User, Trash2, X, AlertTriangle, ChevronLeft, ChevronRight,
  Download, Plus,
} from 'lucide-react';
import { storage } from './storage.js';
import { ensureAuth } from './firebase.js';

/* ============================== CONSTANTES ============================== */

const ADMIN_USER = 'Admin';
const ADMIN_PASS = 'Clpai26!';

const DEFAULT_STAGES = [
  { id: 'orcamento',    nome: 'Elaboração do orçamento',                          percentual: 5,  ordem: 1, ativa: true },
  { id: 'proposta',     nome: 'Elaboração e apresentação da proposta comercial',  percentual: 5,  ordem: 2, ativa: true },
  { id: 'engenharia',   nome: 'Engenharia: projeto e esquema elétrico',           percentual: 10, ordem: 3, ativa: true },
  { id: 'aquisicao',    nome: 'Aquisição de componentes',                        percentual: 5,  ordem: 4, ativa: true },
  { id: 'montagem',     nome: 'Montagem e programação',                          percentual: 30, ordem: 5, ativa: true },
  { id: 'testes',       nome: 'Testes internos',                                 percentual: 10, ordem: 6, ativa: true },
  { id: 'startup',      nome: 'Startup e comissionamento no cliente',            percentual: 30, ordem: 7, ativa: true },
  { id: 'treinamento',  nome: 'Treinamento e encerramento da entrega técnica',   percentual: 5,  ordem: 8, ativa: true },
];

const DEFAULT_HOLIDAYS = [
  { data: '2026-01-01', nome: 'Confraternização Universal' },
  { data: '2026-04-21', nome: 'Tiradentes' },
  { data: '2026-05-01', nome: 'Dia do Trabalho' },
  { data: '2026-09-07', nome: 'Independência do Brasil' },
  { data: '2026-10-12', nome: 'Nossa Senhora Aparecida' },
  { data: '2026-11-02', nome: 'Finados' },
  { data: '2026-11-15', nome: 'Proclamação da República' },
  { data: '2026-12-25', nome: 'Natal' },
];

const BAR_COLORS = ['#21C7B0', '#F2A93B', '#7C8CF8', '#F2678B', '#A8D65C', '#4FB8E8', '#E5A6F2', '#F58B57'];

const CSS = `
@import url('https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@500;600;700&family=Inter:wght@400;500;600;700&family=IBM+Plex+Mono:wght@400;500;600&display=swap');
.pcp{ --bg:#10131A; --panel:#171B22; --panel2:#1D2229; --border:#2A303A; --text:#E8EAED; --muted:#8B93A1; --accent:#21C7B0; --accent-dim:rgba(33,199,176,.14); --amber:#F2A93B; --amber-dim:rgba(242,169,59,.14); --danger:#EF5B5B; --danger-dim:rgba(239,91,91,.14);
  background:var(--bg); color:var(--text); font-family:'Inter',ui-sans-serif,system-ui,sans-serif; }
.pcp *{ box-sizing:border-box; }
.pcp .disp{ font-family:'Space Grotesk',ui-sans-serif,system-ui,sans-serif; }
.pcp .mono{ font-family:'IBM Plex Mono',ui-monospace,SFMono-Regular,monospace; font-variant-numeric:tabular-nums; }
.pcp .card{ background:var(--panel); border:1px solid var(--border); border-radius:12px; }
.pcp .card2{ background:var(--panel2); border:1px solid var(--border); border-radius:10px; }
.pcp .muted{ color:var(--muted); }
.pcp .accent{ color:var(--accent); }
.pcp input, .pcp select{ background:var(--panel2); border:1px solid var(--border); color:var(--text); border-radius:8px; padding:8px 10px; font-family:inherit; font-size:14px; outline:none; }
.pcp input:focus, .pcp select:focus{ border-color:var(--accent); box-shadow:0 0 0 3px var(--accent-dim); }
.pcp input[type=checkbox]{ width:16px; height:16px; accent-color:var(--accent); cursor:pointer; }
.pcp input:disabled{ opacity:.4; }
.pcp .btn{ display:inline-flex; align-items:center; gap:6px; padding:8px 14px; border-radius:8px; font-weight:600; font-size:13px; border:1px solid var(--border); background:var(--panel2); color:var(--text); cursor:pointer; transition:filter .15s ease; white-space:nowrap; }
.pcp .btn:hover{ filter:brightness(1.2); }
.pcp .btn:disabled{ opacity:.4; cursor:not-allowed; }
.pcp .btn-primary{ background:var(--accent); border-color:var(--accent); color:#052420; }
.pcp .btn-danger{ background:var(--danger); border-color:var(--danger); color:#2B0707; }
.pcp .tab-btn{ display:flex; align-items:center; gap:8px; padding:9px 14px; border-radius:9px; color:var(--muted); font-weight:600; font-size:13px; cursor:pointer; border:1px solid transparent; user-select:none; }
.pcp .tab-btn.active{ background:var(--panel2); color:var(--text); border-color:var(--border); }
.pcp .hatch{ background-image:repeating-linear-gradient(135deg, rgba(255,255,255,.06) 0 3px, transparent 3px 8px); }
.pcp table{ border-collapse:collapse; width:100%; }
.pcp th{ text-align:left; font-size:10.5px; text-transform:uppercase; letter-spacing:.06em; color:var(--muted); padding:9px 10px; border-bottom:1px solid var(--border); white-space:nowrap; }
.pcp td{ padding:9px 10px; border-bottom:1px solid var(--border); font-size:13.5px; }
.pcp tr:last-child td{ border-bottom:none; }
.pcp tr:hover td{ background:rgba(255,255,255,.02); }
.pcp .plan-grid{ display:grid; grid-template-columns:minmax(0,1.1fr) minmax(0,0.9fr); gap:20px; align-items:start; }
@media (max-width:900px){ .pcp .plan-grid{ grid-template-columns:1fr; } }
.pcp ::-webkit-scrollbar{ height:8px; width:8px; }
.pcp ::-webkit-scrollbar-thumb{ background:var(--border); border-radius:4px; }
`;

/* =============================== UTILITÁRIOS ============================== */

const pad2 = (n) => String(n).padStart(2, '0');
const toISO = (d) => `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
const fromISO = (s) => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); };
const fmtBR = (s) => { if (!s) return '—'; const [y, m, d] = s.split('-'); return `${d}/${m}/${y}`; };
const cmpISO = (a, b) => (a < b ? -1 : a > b ? 1 : 0);
const todayISO = () => toISO(new Date());
const generateId = () => 'p_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 8);

function buildHolidaySet(holidays) { return new Set((holidays || []).map((h) => h.data)); }

function isBusinessDay(dateISO, holidaySet) {
  const d = fromISO(dateISO);
  const dow = d.getDay();
  return dow !== 0 && dow !== 6 && !holidaySet.has(dateISO);
}

function businessDaysList(startISO, endISO, holidaySet) {
  const arr = [];
  if (!startISO || !endISO || cmpISO(endISO, startISO) < 0) return arr;
  let cur = fromISO(startISO);
  const end = fromISO(endISO);
  while (cur <= end) {
    const iso = toISO(cur);
    if (isBusinessDay(iso, holidaySet)) arr.push(iso);
    cur.setDate(cur.getDate() + 1);
  }
  return arr;
}

function nextBusinessDay(dateISO, holidaySet) {
  let cur = fromISO(dateISO);
  do { cur.setDate(cur.getDate() + 1); } while (!isBusinessDay(toISO(cur), holidaySet));
  return toISO(cur);
}

function addBusinessDaysInclusive(startISO, numDays, holidaySet) {
  if (numDays <= 0) return startISO;
  let cur = fromISO(startISO);
  let count = 0;
  let result = startISO;
  let guard = 0;
  while (count < numDays && guard < 5000) {
    guard++;
    const iso = toISO(cur);
    if (isBusinessDay(iso, holidaySet)) {
      count++;
      result = iso;
      if (count === numDays) break;
    }
    if (count < numDays) cur.setDate(cur.getDate() + 1);
  }
  return result;
}

// Método dos maiores restos: garante que a soma dos dias das etapas seja exatamente igual ao total de dias úteis
function allocateDays(percents, totalDays) {
  const raw = percents.map((p) => (p / 100) * totalDays);
  const floors = raw.map(Math.floor);
  const allocated = floors.reduce((a, b) => a + b, 0);
  const remainder = Math.round(totalDays - allocated);
  const order = raw.map((r, i) => ({ i, frac: r - floors[i] })).sort((a, b) => b.frac - a.frac);
  const days = [...floors];
  for (let k = 0; k < remainder && order.length > 0; k++) {
    days[order[k % order.length].i]++;
  }
  return days;
}

function computePlan({ dataInicial, dataFinal, stages, holidays }) {
  const errors = [];
  const active = stages.filter((s) => s.checked).sort((a, b) => a.ordem - b.ordem);
  const alocado = Math.round(active.reduce((a, s) => a + Number(s.percent || 0), 0) * 100) / 100;
  const disponivel = alocado < 100 ? Math.round((100 - alocado) * 100) / 100 : 0;
  const excedente = alocado > 100 ? Math.round((alocado - 100) * 100) / 100 : 0;

  if (!dataInicial) errors.push('Informe a data inicial.');
  if (!dataFinal) errors.push('Informe a data final.');
  if (dataInicial && dataFinal && cmpISO(dataFinal, dataInicial) < 0) errors.push('A data final não pode ser anterior à data inicial.');
  if (active.length === 0) errors.push('Selecione ao menos uma etapa.');

  const holidaySet = buildHolidaySet(holidays);
  const datesValid = dataInicial && dataFinal && cmpISO(dataFinal, dataInicial) >= 0;
  let totalDays = 0;
  if (datesValid) {
    totalDays = businessDaysList(dataInicial, dataFinal, holidaySet).length;
    if (totalDays <= 0) errors.push('O período informado não possui dias úteis.');
  }

  if (active.length > 0 && Math.abs(alocado - 100) > 0.001) {
    errors.push(
      alocado < 100
        ? `Existem ${disponivel}% do tempo ainda não distribuídos. Redistribua esse percentual entre as etapas selecionadas.`
        : `A distribuição ultrapassa 100% em ${excedente}%. Ajuste os percentuais antes de registrar o projeto.`
    );
  }

  let rows = [];
  if (errors.length === 0) {
    const daysAlloc = allocateDays(active.map((s) => Number(s.percent)), totalDays);
    active.forEach((s, idx) => {
      const start = idx === 0 ? dataInicial : nextBusinessDay(rows[idx - 1].dataFinal, holidaySet);
      let end = addBusinessDaysInclusive(start, daysAlloc[idx], holidaySet);
      if (idx === active.length - 1) end = dataFinal; // a última etapa sempre termina na data final do projeto
      rows.push({ id: s.id, nome: s.nome, ordem: s.ordem, percentual: Number(s.percent), dias: daysAlloc[idx], dataInicial: start, dataFinal: end });
    });
  }

  return { errors, alocado, disponivel, excedente, totalDays, rows };
}

function buildWeekBuckets(year, month, daysInMonth) {
  const buckets = [];
  let current = null;
  for (let d = 1; d <= daysInMonth; d++) {
    const date = new Date(year, month, d);
    const dow = date.getDay();
    if (!current || dow === 1) {
      current = { label: `Semana ${buckets.length + 1}`, days: [] };
      buckets.push(current);
    }
    current.days.push(toISO(date));
  }
  return buckets;
}

function exportProjectsXLSX(projects, fromDate, toDate) {
  const filtered = projects.filter((p) => (!fromDate || p.dataRegistro >= fromDate) && (!toDate || p.dataRegistro <= toDate));
  if (filtered.length === 0) return 0;
  const wb = XLSX.utils.book_new();
  const projRows = filtered.map((p) => ({
    ID: p.id, Cliente: p.cliente, Projeto: p.projeto,
    'Data Inicial': fmtBR(p.dataInicial), 'Data Final': fmtBR(p.dataFinal),
    'Dias Úteis': p.diasUteisTotais, 'Data de Registro': fmtBR(p.dataRegistro), 'Hora de Registro': p.horaRegistro,
  }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(projRows), 'Projetos');
  const stageRows = [];
  filtered.forEach((p) => {
    (p.etapas || []).forEach((e) => {
      stageRows.push({
        'ID Projeto': p.id, Cliente: p.cliente, Projeto: p.projeto, Ordem: e.ordem, Etapa: e.nome,
        Percentual: `${e.percentual}%`, 'Dias Úteis': e.dias, 'Data Inicial': fmtBR(e.dataInicial), 'Data Final': fmtBR(e.dataFinal),
      });
    });
  });
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(stageRows), 'Etapas');
  XLSX.writeFile(wb, `relatorio_pcp_${todayISO()}.xlsx`);
  return filtered.length;
}

/* ============================ COMPONENTES BASE ============================ */

function Banner({ type = 'warning', children }) {
  const colors = {
    warning: { bg: 'var(--amber-dim)', fg: 'var(--amber)' },
    error: { bg: 'var(--danger-dim)', fg: 'var(--danger)' },
    success: { bg: 'var(--accent-dim)', fg: 'var(--accent)' },
  };
  const c = colors[type] || colors.warning;
  return (
    <div style={{ background: c.bg, color: c.fg, border: `1px solid ${c.fg}`, borderRadius: 8, padding: '10px 14px', fontSize: 13, display: 'flex', gap: 8, alignItems: 'flex-start' }}>
      <AlertTriangle size={16} style={{ flexShrink: 0, marginTop: 1 }} />
      <div style={{ lineHeight: 1.5 }}>{children}</div>
    </div>
  );
}

function ConfirmDialog({ open, title, message, confirmLabel = 'Confirmar', danger, onConfirm, onCancel }) {
  if (!open) return null;
  return (
    <div style={{ position: 'fixed', inset: 0, background: 'rgba(0,0,0,.6)', display: 'flex', alignItems: 'center', justifyContent: 'center', padding: 16, zIndex: 60 }}>
      <div className="card" style={{ maxWidth: 440, width: '100%', padding: 20 }}>
        <div style={{ display: 'flex', gap: 10, alignItems: 'flex-start', marginBottom: 14 }}>
          <AlertTriangle size={20} color={danger ? 'var(--danger)' : 'var(--amber)'} />
          <div className="disp" style={{ fontWeight: 700, fontSize: 16 }}>{title}</div>
        </div>
        <div style={{ fontSize: 14, color: 'var(--muted)', marginBottom: 20, whiteSpace: 'pre-line' }}>{message}</div>
        <div style={{ display: 'flex', justifyContent: 'flex-end', gap: 10 }}>
          <button className="btn" onClick={onCancel}>Cancelar</button>
          <button className={danger ? 'btn btn-danger' : 'btn btn-primary'} onClick={onConfirm}>{confirmLabel}</button>
        </div>
      </div>
    </div>
  );
}

function ProjectDetailPanel({ project, onClose }) {
  if (!project) return null;
  return (
    <div style={{ position: 'fixed', inset: 0, background: 'rgba(0,0,0,.6)', display: 'flex', alignItems: 'center', justifyContent: 'center', padding: 16, zIndex: 50 }} onClick={onClose}>
      <div className="card" style={{ maxWidth: 640, width: '100%', maxHeight: '85vh', overflow: 'auto', padding: 20 }} onClick={(e) => e.stopPropagation()}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', marginBottom: 14 }}>
          <div>
            <div className="disp" style={{ fontSize: 18, fontWeight: 700 }}>{project.projeto}</div>
            <div className="muted">{project.cliente}</div>
          </div>
          <button className="btn" onClick={onClose}><X size={16} /></button>
        </div>
        <div className="mono" style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10, fontSize: 13, marginBottom: 18 }}>
          <div><span className="muted">Início </span>{fmtBR(project.dataInicial)}</div>
          <div><span className="muted">Fim </span>{fmtBR(project.dataFinal)}</div>
          <div><span className="muted">Dias úteis </span>{project.diasUteisTotais}</div>
          <div><span className="muted">Registrado em </span>{fmtBR(project.dataRegistro)} {project.horaRegistro}</div>
        </div>
        <div className="disp" style={{ fontSize: 13, fontWeight: 700, marginBottom: 8, letterSpacing: '.03em' }}>ETAPAS</div>
        <div style={{ overflowX: 'auto' }}>
          <table>
            <thead><tr><th>Etapa</th><th>%</th><th>Dias</th><th>Início</th><th>Fim</th></tr></thead>
            <tbody>
              {(project.etapas || []).map((e) => (
                <tr key={e.id || e.nome}>
                  <td>{e.nome}</td><td className="mono">{e.percentual}%</td><td className="mono">{e.dias}</td>
                  <td className="mono">{fmtBR(e.dataInicial)}</td><td className="mono">{fmtBR(e.dataFinal)}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

/* ================================ LOGIN ================================ */

function LoginScreen({ onLogin }) {
  const [user, setUser] = useState('');
  const [pass, setPass] = useState('');
  const [error, setError] = useState('');

  function submit(e) {
    e.preventDefault();
    if (user === ADMIN_USER && pass === ADMIN_PASS) { setError(''); onLogin(); }
    else setError('Usuário ou senha inválidos.');
  }

  return (
    <div className="pcp" style={{ minHeight: '640px', display: 'flex', alignItems: 'center', justifyContent: 'center', padding: 16 }}>
      <style>{CSS}</style>
      <form onSubmit={submit} className="card" style={{ width: '100%', maxWidth: 360, padding: 28 }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 10, marginBottom: 4 }}>
          <div style={{ width: 36, height: 36, borderRadius: 8, background: 'var(--accent-dim)', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
            <LayoutDashboard size={18} color="var(--accent)" />
          </div>
          <div className="disp" style={{ fontSize: 20, fontWeight: 700 }}>PCP <span className="accent">·</span> Automação</div>
        </div>
        <div className="muted" style={{ fontSize: 13, marginBottom: 22 }}>Planejamento e Controle da Produção</div>

        {error && <div style={{ marginBottom: 14 }}><Banner type="error">{error}</Banner></div>}

        <label className="muted" style={{ fontSize: 12, display: 'block', marginBottom: 6 }}>Usuário</label>
        <div style={{ position: 'relative', marginBottom: 14 }}>
          <User size={15} style={{ position: 'absolute', left: 10, top: 11, color: 'var(--muted)' }} />
          <input value={user} onChange={(e) => setUser(e.target.value)} style={{ width: '100%', paddingLeft: 32 }} placeholder="Admin" autoFocus />
        </div>
        <label className="muted" style={{ fontSize: 12, display: 'block', marginBottom: 6 }}>Senha</label>
        <div style={{ position: 'relative', marginBottom: 22 }}>
          <Lock size={15} style={{ position: 'absolute', left: 10, top: 11, color: 'var(--muted)' }} />
          <input type="password" value={pass} onChange={(e) => setPass(e.target.value)} style={{ width: '100%', paddingLeft: 32 }} placeholder="••••••••" />
        </div>
        <button type="submit" className="btn btn-primary" style={{ width: '100%', justifyContent: 'center' }}>Entrar</button>
      </form>
    </div>
  );
}

/* ============================= ABA PLANEJAMENTO ============================= */

function PlanningTab({ settings, onRegister, showToast }) {
  function buildStagesForm(s) {
    return s.stages.filter((x) => x.ativa).slice().sort((a, b) => a.ordem - b.ordem)
      .map((x) => ({ id: x.id, nome: x.nome, ordem: x.ordem, checked: true, percent: x.percentual }));
  }

  const [form, setForm] = useState({ cliente: '', projeto: '', dataInicial: '', dataFinal: '' });
  const [stagesForm, setStagesForm] = useState(() => buildStagesForm(settings));
  const [confirmOpen, setConfirmOpen] = useState(false);

  useEffect(() => { setStagesForm(buildStagesForm(settings)); }, [settings]);

  function updateStage(id, patch) { setStagesForm((prev) => prev.map((s) => (s.id === id ? { ...s, ...patch } : s))); }

  function autoDistribute() {
    setStagesForm((prev) => {
      const checked = prev.filter((s) => s.checked);
      if (checked.length === 0) return prev;
      const alocadoNow = checked.reduce((a, s) => a + Number(s.percent || 0), 0);
      const disp = Math.round((100 - alocadoNow) * 100) / 100;
      if (Math.abs(disp) < 0.001) return prev;
      const share = disp / checked.length;
      return prev.map((s) => (s.checked ? { ...s, percent: Math.max(0, Math.round((Number(s.percent || 0) + share) * 100) / 100) } : s));
    });
  }

  const plan = useMemo(
    () => computePlan({ dataInicial: form.dataInicial, dataFinal: form.dataFinal, stages: stagesForm, holidays: settings.holidays }),
    [form, stagesForm, settings]
  );

  const missingFields = [];
  if (!form.cliente.trim()) missingFields.push('Informe o nome do cliente.');
  if (!form.projeto.trim()) missingFields.push('Informe o nome do projeto.');
  const allErrors = [...missingFields, ...plan.errors];
  const canRegister = allErrors.length === 0;
  const touched = form.cliente || form.projeto || form.dataInicial || form.dataFinal;

  async function handleConfirmRegister() {
    const project = {
      id: generateId(),
      cliente: form.cliente.trim(),
      projeto: form.projeto.trim(),
      dataInicial: form.dataInicial,
      dataFinal: form.dataFinal,
      diasUteisTotais: plan.totalDays,
      dataRegistro: todayISO(),
      horaRegistro: new Date().toLocaleTimeString('pt-BR'),
      etapas: plan.rows,
      configSnapshot: { stages: settings.stages, holidays: settings.holidays },
    };
    const ok = await onRegister(project);
    setConfirmOpen(false);
    if (ok) {
      setForm({ cliente: '', projeto: '', dataInicial: '', dataFinal: '' });
      setStagesForm(buildStagesForm(settings));
    }
  }

  return (
    <div className="plan-grid">
      <div style={{ display: 'flex', flexDirection: 'column', gap: 16 }}>
        <div className="card" style={{ padding: 20 }}>
          <div className="disp" style={{ fontSize: 16, fontWeight: 700, marginBottom: 16 }}>Dados do Projeto</div>
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
            <div style={{ gridColumn: '1 / -1' }}>
              <label className="muted" style={{ fontSize: 12, display: 'block', marginBottom: 4 }}>Cliente</label>
              <input style={{ width: '100%' }} value={form.cliente} onChange={(e) => setForm((f) => ({ ...f, cliente: e.target.value }))} placeholder="Nome do cliente" />
            </div>
            <div style={{ gridColumn: '1 / -1' }}>
              <label className="muted" style={{ fontSize: 12, display: 'block', marginBottom: 4 }}>Projeto</label>
              <input style={{ width: '100%' }} value={form.projeto} onChange={(e) => setForm((f) => ({ ...f, projeto: e.target.value }))} placeholder="Nome do projeto" />
            </div>
            <div>
              <label className="muted" style={{ fontSize: 12, display: 'block', marginBottom: 4 }}>Data inicial</label>
              <input type="date" style={{ width: '100%' }} value={form.dataInicial} onChange={(e) => setForm((f) => ({ ...f, dataInicial: e.target.value }))} />
            </div>
            <div>
              <label className="muted" style={{ fontSize: 12, display: 'block', marginBottom: 4 }}>Data final</label>
              <input type="date" style={{ width: '100%' }} value={form.dataFinal} onChange={(e) => setForm((f) => ({ ...f, dataFinal: e.target.value }))} />
            </div>
          </div>
        </div>

        <div className="card" style={{ padding: 20 }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 16 }}>
            <div className="disp" style={{ fontSize: 16, fontWeight: 700 }}>Etapas</div>
            <button className="btn" onClick={autoDistribute}>Distribuir restante</button>
          </div>
          {stagesForm.map((s) => (
            <div key={s.id} className="card2" style={{ padding: '10px 12px', display: 'flex', alignItems: 'center', gap: 12, marginBottom: 8 }}>
              <input type="checkbox" checked={s.checked} onChange={(e) => updateStage(s.id, { checked: e.target.checked })} />
              <div style={{ flex: 1 }}>
                <div style={{ fontSize: 14, fontWeight: 600 }}>{s.nome}</div>
                <div className="muted mono" style={{ fontSize: 11 }}>Ordem {s.ordem}</div>
              </div>
              <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                <input
                  type="number" min="0" max="100" step="0.5" disabled={!s.checked} value={s.percent}
                  onChange={(e) => updateStage(s.id, { percent: e.target.value === '' ? '' : Number(e.target.value) })}
                  className="mono" style={{ width: 72, textAlign: 'right' }}
                />
                <span className="muted mono">%</span>
              </div>
            </div>
          ))}
        </div>
      </div>

      <div style={{ display: 'flex', flexDirection: 'column', gap: 16 }}>
        <div className="card" style={{ padding: 20 }}>
          <div className="disp" style={{ fontSize: 13, fontWeight: 700, marginBottom: 12, letterSpacing: '.03em' }}>DISTRIBUIÇÃO DO TEMPO</div>
          <div style={{ height: 10, borderRadius: 6, background: 'var(--panel2)', overflow: 'hidden' }}>
            <div style={{ height: '100%', width: `${Math.min(plan.alocado, 100)}%`, background: plan.excedente > 0 ? 'var(--danger)' : 'var(--accent)', transition: 'width .2s ease' }} />
          </div>
          <div className="mono" style={{ display: 'flex', justifyContent: 'space-between', marginTop: 12, fontSize: 14 }}>
            <div><div className="muted" style={{ fontSize: 11 }}>ALOCADO</div><b>{plan.alocado}%</b></div>
            <div><div className="muted" style={{ fontSize: 11 }}>DISPONÍVEL</div><b style={{ color: plan.disponivel > 0 ? 'var(--amber)' : 'inherit' }}>{plan.disponivel}%</b></div>
            <div><div className="muted" style={{ fontSize: 11 }}>EXCEDENTE</div><b style={{ color: plan.excedente > 0 ? 'var(--danger)' : 'inherit' }}>{plan.excedente}%</b></div>
          </div>
          {plan.totalDays > 0 && (
            <div className="muted mono" style={{ marginTop: 12, fontSize: 12 }}>
              Total de dias úteis no período: <b style={{ color: 'var(--text)' }}>{plan.totalDays}</b>
            </div>
          )}
        </div>

        {touched && allErrors.length > 0 && (
          <Banner type="warning">
            {allErrors.map((e, i) => <div key={i}>{e}</div>)}
          </Banner>
        )}

        {plan.rows.length > 0 && (
          <div className="card" style={{ overflow: 'auto' }}>
            <table>
              <thead><tr><th>Etapa</th><th>%</th><th>Dias</th><th>Início</th><th>Fim</th></tr></thead>
              <tbody>
                {plan.rows.map((r) => (
                  <tr key={r.id}>
                    <td>{r.nome}</td><td className="mono">{r.percentual}%</td><td className="mono">{r.dias}</td>
                    <td className="mono">{fmtBR(r.dataInicial)}</td><td className="mono">{fmtBR(r.dataFinal)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}

        <button className="btn btn-primary" style={{ justifyContent: 'center', padding: '12px' }} disabled={!canRegister} onClick={() => setConfirmOpen(true)}>
          Registrar Projeto
        </button>
      </div>

      <ConfirmDialog
        open={confirmOpen}
        title="Confirmar registro do projeto"
        message={`Cliente: ${form.cliente}\nProjeto: ${form.projeto}\nPeríodo: ${fmtBR(form.dataInicial)} a ${fmtBR(form.dataFinal)}\nDias úteis: ${plan.totalDays}\n\nDeseja registrar este projeto?`}
        confirmLabel="Registrar"
        onCancel={() => setConfirmOpen(false)}
        onConfirm={handleConfirmRegister}
      />
    </div>
  );
}

/* ============================= ABA PROJETOS ============================= */

function ProjectsTab({ projects, onDelete, onView, showToast }) {
  const [confirmDelete, setConfirmDelete] = useState(null);
  const [exportOpen, setExportOpen] = useState(false);
  const [range, setRange] = useState({ from: '', to: '' });

  function doExport() {
    try {
      const count = exportProjectsXLSX(projects, range.from, range.to);
      if (count === 0) { showToast('error', 'Nenhum projeto encontrado no período informado.'); return; }
      showToast('success', `Relatório exportado (${count} projeto(s)).`);
      setExportOpen(false);
    } catch (e) { showToast('error', 'Não foi possível gerar o relatório.'); }
  }

  return (
    <div>
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 16, flexWrap: 'wrap', gap: 10 }}>
        <div className="disp" style={{ fontSize: 18, fontWeight: 700 }}>
          Projetos Registrados <span className="muted mono" style={{ fontSize: 13, fontWeight: 400 }}>({projects.length})</span>
        </div>
        <button className="btn" onClick={() => setExportOpen((o) => !o)}><Download size={15} /> Exportar Relatório</button>
      </div>

      {exportOpen && (
        <div className="card2" style={{ padding: 16, marginBottom: 16, display: 'flex', gap: 12, alignItems: 'flex-end', flexWrap: 'wrap' }}>
          <div>
            <label className="muted" style={{ fontSize: 12, display: 'block', marginBottom: 4 }}>Registro de</label>
            <input type="date" value={range.from} onChange={(e) => setRange((r) => ({ ...r, from: e.target.value }))} />
          </div>
          <div>
            <label className="muted" style={{ fontSize: 12, display: 'block', marginBottom: 4 }}>Registro até</label>
            <input type="date" value={range.to} onChange={(e) => setRange((r) => ({ ...r, to: e.target.value }))} />
          </div>
          <button className="btn btn-primary" onClick={doExport}>Exportar XLSX</button>
          <button className="btn" onClick={() => setExportOpen(false)}>Cancelar</button>
        </div>
      )}

      {projects.length === 0 ? (
        <div className="card" style={{ padding: 40, textAlign: 'center' }}>
          <div className="muted">Nenhum projeto registrado ainda.</div>
        </div>
      ) : (
        <div className="card" style={{ overflow: 'auto' }}>
          <table>
            <thead><tr><th>ID</th><th>Cliente</th><th>Projeto</th><th>Início</th><th>Fim</th><th>Dias úteis</th><th>Registrado em</th><th></th></tr></thead>
            <tbody>
              {projects.map((p) => (
                <tr key={p.id} style={{ cursor: 'pointer' }}>
                  <td className="mono muted" onClick={() => onView(p)}>{p.id.slice(0, 10)}</td>
                  <td onClick={() => onView(p)}>{p.cliente}</td>
                  <td onClick={() => onView(p)}>{p.projeto}</td>
                  <td className="mono" onClick={() => onView(p)}>{fmtBR(p.dataInicial)}</td>
                  <td className="mono" onClick={() => onView(p)}>{fmtBR(p.dataFinal)}</td>
                  <td className="mono" onClick={() => onView(p)}>{p.diasUteisTotais}</td>
                  <td className="mono" onClick={() => onView(p)}>{fmtBR(p.dataRegistro)}</td>
                  <td><button className="btn" style={{ padding: 6 }} onClick={() => setConfirmDelete(p)}><Trash2 size={14} color="var(--danger)" /></button></td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}

      <ConfirmDialog
        open={!!confirmDelete}
        title="Excluir projeto"
        danger
        message={confirmDelete ? `Tem certeza de que deseja excluir o projeto "${confirmDelete.projeto}"?\nEsta ação não poderá ser desfeita.` : ''}
        confirmLabel="Excluir"
        onCancel={() => setConfirmDelete(null)}
        onConfirm={() => { onDelete(confirmDelete.id); setConfirmDelete(null); }}
      />
    </div>
  );
}

/* ============================= ABA CALENDÁRIO ============================= */

function CalendarTab({ projects, holidays, onView }) {
  const [cursor, setCursor] = useState(() => { const d = new Date(); return new Date(d.getFullYear(), d.getMonth(), 1); });
  const year = cursor.getFullYear(), month = cursor.getMonth();
  const daysInMonth = new Date(year, month + 1, 0).getDate();
  const monthStart = toISO(new Date(year, month, 1));
  const monthEnd = toISO(new Date(year, month, daysInMonth));
  const holidaySet = useMemo(() => buildHolidaySet(holidays), [holidays]);

  const overlapping = useMemo(
    () => projects.filter((p) => p.dataInicial <= monthEnd && p.dataFinal >= monthStart).sort((a, b) => cmpISO(a.dataInicial, b.dataInicial)),
    [projects, monthStart, monthEnd]
  );

  const weekBuckets = useMemo(() => buildWeekBuckets(year, month, daysInMonth), [year, month, daysInMonth]);
  const weekCounts = weekBuckets.map((w) => ({ ...w, count: projects.filter((p) => w.days.some((iso) => iso >= p.dataInicial && iso <= p.dataFinal)).length }));

  function dayOfMonth(iso) { return Number(iso.split('-')[2]); }

  const gridTemplate = `200px repeat(${daysInMonth}, minmax(26px, 1fr))`;

  return (
    <div>
      <div className="card" style={{ padding: 16, marginBottom: 16, display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: 10 }}>
        <div className="disp" style={{ fontSize: 18, fontWeight: 700, textTransform: 'capitalize' }}>
          {cursor.toLocaleDateString('pt-BR', { month: 'long', year: 'numeric' })}
        </div>
        <div style={{ display: 'flex', gap: 8 }}>
          <button className="btn" onClick={() => setCursor(new Date(year, month - 1, 1))}><ChevronLeft size={16} /></button>
          <button className="btn" onClick={() => { const d = new Date(); setCursor(new Date(d.getFullYear(), d.getMonth(), 1)); }}>Hoje</button>
          <button className="btn" onClick={() => setCursor(new Date(year, month + 1, 1))}><ChevronRight size={16} /></button>
        </div>
      </div>

      <div className="card" style={{ padding: 16, overflowX: 'auto', marginBottom: 16 }}>
        {overlapping.length === 0 ? (
          <div className="muted" style={{ padding: '24px 0', textAlign: 'center' }}>Nenhum projeto neste período.</div>
        ) : (
          <div style={{ minWidth: 200 + daysInMonth * 28 }}>
            <div style={{ display: 'grid', gridTemplateColumns: gridTemplate, alignItems: 'center' }}>
              <div className="muted" style={{ fontSize: 11, fontWeight: 700 }}>PROJETO</div>
              {Array.from({ length: daysInMonth }, (_, i) => i + 1).map((d) => {
                const iso = toISO(new Date(year, month, d));
                const off = !isBusinessDay(iso, holidaySet);
                return (
                  <div key={d} className={off ? 'hatch' : ''} style={{ textAlign: 'center', fontSize: 10, padding: '4px 0', color: 'var(--muted)' }}>{d}</div>
                );
              })}
            </div>
            {overlapping.map((p, idx) => {
              const s = cmpISO(p.dataInicial, monthStart) < 0 ? monthStart : p.dataInicial;
              const e = cmpISO(p.dataFinal, monthEnd) > 0 ? monthEnd : p.dataFinal;
              const startCol = dayOfMonth(s), endCol = dayOfMonth(e);
              const color = BAR_COLORS[idx % BAR_COLORS.length];
              return (
                <div key={p.id} style={{ display: 'grid', gridTemplateColumns: gridTemplate, alignItems: 'center', minHeight: 34, borderTop: '1px solid var(--border)' }}>
                  <div style={{ fontSize: 12, paddingRight: 8, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }} title={`${p.cliente} — ${p.projeto}`}>
                    <div style={{ fontWeight: 600 }}>{p.projeto}</div>
                    <div className="muted" style={{ fontSize: 11 }}>{p.cliente}</div>
                  </div>
                  <div style={{ gridColumn: `2 / span ${daysInMonth}`, position: 'relative', height: 20 }}>
                    <div
                      onClick={() => onView(p)}
                      style={{
                        position: 'absolute', left: `${((startCol - 1) / daysInMonth) * 100}%`,
                        width: `${((endCol - startCol + 1) / daysInMonth) * 100}%`,
                        top: 2, height: 16, background: color, borderRadius: 4, cursor: 'pointer',
                      }}
                      title={`${fmtBR(p.dataInicial)} – ${fmtBR(p.dataFinal)}`}
                    />
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </div>

      <div className="card" style={{ padding: 16 }}>
        <div className="disp" style={{ fontSize: 13, fontWeight: 700, marginBottom: 10, letterSpacing: '.03em' }}>CONCENTRAÇÃO POR SEMANA</div>
        <div style={{ display: 'flex', gap: 10, flexWrap: 'wrap' }}>
          {weekCounts.map((w, i) => (
            <div key={i} className="card2" style={{ padding: '8px 12px', minWidth: 120 }}>
              <div className="muted" style={{ fontSize: 11 }}>{w.label}</div>
              <div className="mono" style={{ fontSize: 18, fontWeight: 700, color: w.count >= 5 ? 'var(--amber)' : 'var(--text)' }}>
                {w.count} {w.count >= 5 ? '⚠️' : ''}
              </div>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}

/* ============================ ABA CONFIGURAÇÕES ============================ */

function SettingsTab({ settings, onSave, showToast }) {
  const [stagesDraft, setStagesDraft] = useState(() => settings.stages.map((s) => ({ ...s })));
  const [holidaysDraft, setHolidaysDraft] = useState(() => settings.holidays.map((h) => ({ ...h })));
  const [newHoliday, setNewHoliday] = useState({ data: '', nome: '' });
  const [saving, setSaving] = useState(false);

  useEffect(() => {
    setStagesDraft(settings.stages.map((s) => ({ ...s })));
    setHolidaysDraft(settings.holidays.map((h) => ({ ...h })));
  }, [settings]);

  const sumAtivas = Math.round(stagesDraft.filter((s) => s.ativa).reduce((a, s) => a + Number(s.percentual || 0), 0) * 100) / 100;
  const sumOk = Math.abs(sumAtivas - 100) < 0.001;

  function updateStage(id, patch) { setStagesDraft((prev) => prev.map((s) => (s.id === id ? { ...s, ...patch } : s))); }

  function addHoliday() {
    if (!newHoliday.data || !newHoliday.nome.trim()) { showToast('error', 'Informe data e descrição do feriado.'); return; }
    if (holidaysDraft.some((h) => h.data === newHoliday.data)) { showToast('error', 'Já existe um feriado cadastrado nesta data.'); return; }
    setHolidaysDraft((prev) => [...prev, { data: newHoliday.data, nome: newHoliday.nome.trim() }].sort((a, b) => cmpISO(a.data, b.data)));
    setNewHoliday({ data: '', nome: '' });
  }
  function removeHoliday(data) { setHolidaysDraft((prev) => prev.filter((h) => h.data !== data)); }

  async function handleSave() {
    if (!sumOk) { showToast('error', `A soma das etapas ativas deve ser exatamente 100% (atual: ${sumAtivas}%).`); return; }
    setSaving(true);
    await onSave({ stages: stagesDraft.slice().sort((a, b) => a.ordem - b.ordem), holidays: holidaysDraft });
    setSaving(false);
  }

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 20 }}>
      <div className="card" style={{ padding: 20 }}>
        <div className="disp" style={{ fontSize: 16, fontWeight: 700, marginBottom: 4 }}>Etapas Padrão</div>
        <div className="muted" style={{ fontSize: 13, marginBottom: 16 }}>
          Defina nome, percentual, ordem e disponibilidade de cada etapa. Alterações aqui não afetam projetos já registrados.
        </div>
        <div style={{ overflowX: 'auto' }}>
          <table>
            <thead><tr><th>Ativa</th><th>Nome</th><th>Percentual</th><th>Ordem</th></tr></thead>
            <tbody>
              {stagesDraft.slice().sort((a, b) => a.ordem - b.ordem).map((s) => (
                <tr key={s.id}>
                  <td><input type="checkbox" checked={s.ativa} onChange={(e) => updateStage(s.id, { ativa: e.target.checked })} /></td>
                  <td><input value={s.nome} onChange={(e) => updateStage(s.id, { nome: e.target.value })} style={{ width: '100%', minWidth: 220 }} /></td>
                  <td><input type="number" className="mono" step="0.5" min="0" max="100" value={s.percentual} onChange={(e) => updateStage(s.id, { percentual: e.target.value === '' ? '' : Number(e.target.value) })} style={{ width: 80 }} /></td>
                  <td><input type="number" className="mono" min="1" value={s.ordem} onChange={(e) => updateStage(s.id, { ordem: Number(e.target.value) })} style={{ width: 64 }} /></td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <div style={{ marginTop: 14 }}>
          {!sumOk && <Banner type="error">A soma dos percentuais das etapas ativas deve ser exatamente 100%. Atual: {sumAtivas}%.</Banner>}
          {sumOk && <Banner type="success">Soma das etapas ativas: {sumAtivas}%. Pronto para salvar.</Banner>}
        </div>
      </div>

      <div className="card" style={{ padding: 20 }}>
        <div className="disp" style={{ fontSize: 16, fontWeight: 700, marginBottom: 4 }}>Feriados</div>
        <div className="muted" style={{ fontSize: 13, marginBottom: 16 }}>
          Datas cadastradas não serão consideradas dias úteis no cálculo de novos projetos.
        </div>
        <div style={{ display: 'flex', gap: 10, alignItems: 'flex-end', marginBottom: 16, flexWrap: 'wrap' }}>
          <div>
            <label className="muted" style={{ fontSize: 12, display: 'block', marginBottom: 4 }}>Data</label>
            <input type="date" value={newHoliday.data} onChange={(e) => setNewHoliday((n) => ({ ...n, data: e.target.value }))} />
          </div>
          <div style={{ flex: 1, minWidth: 180 }}>
            <label className="muted" style={{ fontSize: 12, display: 'block', marginBottom: 4 }}>Descrição</label>
            <input value={newHoliday.nome} onChange={(e) => setNewHoliday((n) => ({ ...n, nome: e.target.value }))} style={{ width: '100%' }} placeholder="Ex: Independência do Brasil" />
          </div>
          <button className="btn btn-primary" onClick={addHoliday}><Plus size={15} /> Adicionar</button>
        </div>
        {holidaysDraft.length === 0 ? (
          <div className="muted" style={{ fontSize: 13 }}>Nenhum feriado cadastrado.</div>
        ) : (
          <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
            {holidaysDraft.map((h) => (
              <div key={h.data} className="card2" style={{ padding: '8px 12px', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <div><span className="mono" style={{ marginRight: 10 }}>{fmtBR(h.data)}</span>{h.nome}</div>
                <button className="btn" style={{ padding: 6 }} onClick={() => removeHoliday(h.data)}><Trash2 size={14} color="var(--danger)" /></button>
              </div>
            ))}
          </div>
        )}
      </div>

      <div>
        <button className="btn btn-primary" disabled={saving} onClick={handleSave}>{saving ? 'Salvando...' : 'Salvar Configurações'}</button>
      </div>
    </div>
  );
}

/* =================================== APP =================================== */

export default function App() {
  const [authed, setAuthed] = useState(false);
  const [loading, setLoading] = useState(true);
  const [settings, setSettings] = useState(null);
  const [projects, setProjects] = useState([]);
  const [tab, setTab] = useState('plan');
  const [toast, setToast] = useState(null);
  const [detailProject, setDetailProject] = useState(null);

  useEffect(() => { if (authed) loadAll(); }, [authed]);

  function showToast(type, msg) {
    setToast({ type, msg });
    setTimeout(() => setToast((t) => (t && t.msg === msg ? null : t)), 3500);
  }

  async function loadAll() {
    setLoading(true);
    try {
      await ensureAuth();
    } catch (e) {
      showToast('error', 'Não foi possível conectar ao banco de dados. Verifique a configuração do Firebase.');
      setLoading(false);
      return;
    }

    let loadedSettings = null;
    try {
      const res = await storage.get('pcp:settings');
      if (!res || !res.value) throw new Error('empty');
      loadedSettings = JSON.parse(res.value);
    } catch (e) {
      loadedSettings = { stages: DEFAULT_STAGES, holidays: DEFAULT_HOLIDAYS };
      try { await storage.set('pcp:settings', JSON.stringify(loadedSettings)); } catch (_e) { /* segue mesmo assim */ }
    }
    setSettings(loadedSettings);

    try {
      const list = await storage.list('pcp:project:');
      const keys = (list && list.keys) || [];
      const projs = [];
      for (const k of keys) {
        try {
          const r = await storage.get(k);
          if (r && r.value) projs.push(JSON.parse(r.value));
        } catch (_e) { /* ignora chave corrompida */ }
      }
      projs.sort((a, b) => (b.dataRegistro + b.horaRegistro).localeCompare(a.dataRegistro + a.horaRegistro));
      setProjects(projs);
    } catch (e) {
      setProjects([]);
    }
    setLoading(false);
  }

  async function saveSettings(next) {
    try {
      const result = await storage.set('pcp:settings', JSON.stringify(next));
      if (!result) throw new Error('save failed');
      setSettings(next);
      showToast('success', 'Configurações salvas.');
    } catch (e) { showToast('error', 'Não foi possível salvar as configurações.'); }
  }

  async function registerProject(project) {
    try {
      const result = await storage.set(`pcp:project:${project.id}`, JSON.stringify(project));
      if (!result) throw new Error('save failed');
      setProjects((prev) => [project, ...prev]);
      showToast('success', 'Projeto registrado com sucesso.');
      return true;
    } catch (e) { showToast('error', 'Não foi possível registrar o projeto.'); return false; }
  }

  async function deleteProject(id) {
    try {
      await storage.delete(`pcp:project:${id}`);
      setProjects((prev) => prev.filter((p) => p.id !== id));
      showToast('success', 'Projeto excluído.');
    } catch (e) { showToast('error', 'Não foi possível excluir o projeto.'); }
  }

  if (!authed) return <LoginScreen onLogin={() => setAuthed(true)} />;

  if (loading || !settings) {
    return (
      <div className="pcp" style={{ minHeight: '640px', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
        <style>{CSS}</style>
        <div className="muted mono">Carregando…</div>
      </div>
    );
  }

  const tabs = [
    { id: 'plan', label: 'Planejamento', icon: ClipboardList },
    { id: 'projects', label: 'Projetos Registrados', icon: LayoutDashboard },
    { id: 'calendar', label: 'Calendário', icon: CalendarDays },
    { id: 'settings', label: 'Configurações', icon: SettingsIcon },
  ];

  return (
    <div className="pcp" style={{ minHeight: '700px', paddingBottom: 40 }}>
      <style>{CSS}</style>
      <div style={{ borderBottom: '1px solid var(--border)', padding: '14px 20px', display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: 12 }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
          <div style={{ width: 32, height: 32, borderRadius: 8, background: 'var(--accent-dim)', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
            <LayoutDashboard size={16} color="var(--accent)" />
          </div>
          <div className="disp" style={{ fontWeight: 700, fontSize: 16 }}>PCP <span className="accent">·</span> Automação</div>
        </div>
        <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
          {tabs.map((t) => {
            const Icon = t.icon;
            return (
              <div key={t.id} className={`tab-btn ${tab === t.id ? 'active' : ''}`} onClick={() => setTab(t.id)}>
                <Icon size={15} /> {t.label}
              </div>
            );
          })}
        </div>
        <button className="btn" onClick={() => { setAuthed(false); setTab('plan'); }}><LogOut size={15} /> Sair</button>
      </div>

      <div style={{ padding: 20, maxWidth: 1200, margin: '0 auto' }}>
        {tab === 'plan' && <PlanningTab settings={settings} onRegister={registerProject} showToast={showToast} />}
        {tab === 'projects' && <ProjectsTab projects={projects} onDelete={deleteProject} onView={setDetailProject} showToast={showToast} />}
        {tab === 'calendar' && <CalendarTab projects={projects} holidays={settings.holidays} onView={setDetailProject} />}
        {tab === 'settings' && <SettingsTab settings={settings} onSave={saveSettings} showToast={showToast} />}
      </div>

      <ProjectDetailPanel project={detailProject} onClose={() => setDetailProject(null)} />

      {toast && (
        <div style={{ position: 'fixed', bottom: 20, right: 20, zIndex: 70, maxWidth: 360 }}>
          <Banner type={toast.type}>{toast.msg}</Banner>
        </div>
      )}
    </div>
  );
}
