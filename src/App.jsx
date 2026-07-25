import React, { useState, useEffect, useMemo, useRef } from "react";
import {
  Trophy,
  Users,
  CalendarDays,
  Shuffle,
  FileSpreadsheet,
  ImageIcon,
  Plus,
  X,
  Pencil,
  Trash2,
  ArrowLeftRight,
  RefreshCw,
  ListChecks,
  ChevronDown,
} from "lucide-react";
import * as XLSX from "xlsx";
import {
  LineChart,
  Line,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  Legend,
  ResponsiveContainer,
} from "recharts";

/* ---------------------------------------------------------
   TOKENS Y UTILIDADES
--------------------------------------------------------- */

const TEAM_COLORS = [
  { name: "Rojo", hex: "#E63946" },
  { name: "Azul marino", hex: "#1D3557" },
  { name: "Amarillo", hex: "#F4A300" },
  { name: "Negro", hex: "#111111" },
  { name: "Blanco", hex: "#FAFAFA" },
  { name: "Naranja", hex: "#F77F00" },
  { name: "Verde agua", hex: "#2A9D8F" },
  { name: "Morado", hex: "#7209B7" },
  { name: "Rosa", hex: "#FF4D8D" },
  { name: "Celeste", hex: "#48CAE4" },
];

const CHART_COLORS = [
  "#163C2C",
  "#D6A94A",
  "#E63946",
  "#457B9D",
  "#2A9D8F",
  "#7209B7",
  "#F77F00",
  "#48CAE4",
  "#FF4D8D",
  "#6B7A72",
  "#1D3557",
  "#3FA34D",
];

function uid() {
  return Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
}

function todayISO() {
  return new Date().toISOString().slice(0, 10);
}

function formatDate(iso) {
  if (!iso) return "";
  const [y, m, d] = iso.split("-");
  return `${d}/${m}/${y}`;
}

function getContrastColor(hex) {
  if (!hex) return "#1C1C1C";
  const c = hex.replace("#", "");
  const r = parseInt(c.substring(0, 2), 16);
  const g = parseInt(c.substring(2, 4), 16);
  const b = parseInt(c.substring(4, 6), 16);
  const yiq = (r * 299 + g * 587 + b * 114) / 1000;
  return yiq >= 150 ? "#1C1C1C" : "#F7F3EA";
}

function resultLabel(result) {
  if (!result) return "Pendiente";
  if (result === "draw") return "Empate";
  return result === "A" ? "Ganó Equipo A" : "Ganó Equipo B";
}

function computeStandings(players, matches) {
  const stats = {};
  players.forEach((p) => {
    stats[p.id] = { id: p.id, name: p.name, played: 0, points: 0 };
  });
  matches.forEach((m) => {
    if (!m.result) return;
    const aPts = m.result === "A" ? 3 : m.result === "draw" ? 1 : 0;
    const bPts = m.result === "B" ? 3 : m.result === "draw" ? 1 : 0;
    m.teamA.playerIds.forEach((pid) => {
      if (!stats[pid]) return;
      stats[pid].played += 1;
      stats[pid].points += aPts;
    });
    m.teamB.playerIds.forEach((pid) => {
      if (!stats[pid]) return;
      stats[pid].played += 1;
      stats[pid].points += bPts;
    });
  });
  return Object.values(stats).map((s) => ({
    ...s,
    ppg: s.played ? s.points / s.played : 0,
  }));
}

function shuffleArray(arr) {
  const a = [...arr];
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [a[i], a[j]] = [a[j], a[i]];
  }
  return a;
}

function balanceTeams(selected, standingsMap) {
  // Barajamos antes de ordenar para que, entre jugadores de nivel similar,
  // el resultado varíe cada vez que se pulsa "Reequilibrar".
  const withPpg = shuffleArray(selected)
    .map((p) => ({ ...p, ppg: standingsMap[p.id]?.ppg ?? 1 }))
    .sort((a, b) => b.ppg - a.ppg);
  const teamA = [];
  const teamB = [];
  let sumA = 0;
  let sumB = 0;
  withPpg.forEach((p) => {
    // Prioridad 1: que ambos equipos tengan el mismo número de jugadores.
    // Prioridad 2 (en caso de empate de tamaño): equilibrar el nivel.
    if (teamA.length < teamB.length) {
      teamA.push(p.id);
      sumA += p.ppg;
    } else if (teamB.length < teamA.length) {
      teamB.push(p.id);
      sumB += p.ppg;
    } else if (sumA <= sumB) {
      teamA.push(p.id);
      sumA += p.ppg;
    } else {
      teamB.push(p.id);
      sumB += p.ppg;
    }
  });
  return { teamA, teamB, sumA, sumB };
}

function getPlayerForm(playerId, matches) {
  const played = matches
    .map((m, idx) => ({ m, idx }))
    .filter(
      ({ m }) =>
        m.result && (m.teamA.playerIds.includes(playerId) || m.teamB.playerIds.includes(playerId))
    )
    .sort((a, b) => (a.m.date === b.m.date ? a.idx - b.idx : a.m.date < b.m.date ? -1 : 1));

  const results = played.map(({ m }) => {
    const inA = m.teamA.playerIds.includes(playerId);
    if (m.result === "draw") return "D";
    return m.result === (inA ? "A" : "B") ? "W" : "L";
  });
  return results.slice(-10);
}

function getHeadToHead(idX, idY, matches) {
  const encounters = matches
    .filter(
      (m) =>
        m.result &&
        ((m.teamA.playerIds.includes(idX) && m.teamB.playerIds.includes(idY)) ||
          (m.teamB.playerIds.includes(idX) && m.teamA.playerIds.includes(idY)))
    )
    .map((m) => {
      const xInA = m.teamA.playerIds.includes(idX);
      const xTeam = xInA ? "A" : "B";
      const outcome = m.result === "draw" ? "draw" : m.result === xTeam ? "winX" : "winY";
      return { ...m, outcome };
    })
    .sort((a, b) => (a.date < b.date ? 1 : -1));

  const winsX = encounters.filter((e) => e.outcome === "winX").length;
  const winsY = encounters.filter((e) => e.outcome === "winY").length;
  const draws = encounters.filter((e) => e.outcome === "draw").length;
  return { encounters, winsX, winsY, draws };
}

function buildEvolutionData(players, matches) {
  const sortedMatches = matches
    .map((m, idx) => ({ m, idx }))
    .filter(({ m }) => m.result)
    .sort((a, b) => (a.m.date === b.m.date ? a.idx - b.idx : a.m.date < b.m.date ? -1 : 1));

  const totals = {};
  players.forEach((p) => (totals[p.id] = 0));

  const startRow = { match: "Inicio" };
  players.forEach((p) => (startRow[p.id] = 0));
  const data = [startRow];

  sortedMatches.forEach(({ m }, i) => {
    const aPts = m.result === "A" ? 3 : m.result === "draw" ? 1 : 0;
    const bPts = m.result === "B" ? 3 : m.result === "draw" ? 1 : 0;
    m.teamA.playerIds.forEach((pid) => {
      if (totals[pid] !== undefined) totals[pid] += aPts;
    });
    m.teamB.playerIds.forEach((pid) => {
      if (totals[pid] !== undefined) totals[pid] += bPts;
    });
    const row = { match: `J${i + 1}` };
    players.forEach((p) => (row[p.id] = totals[p.id]));
    data.push(row);
  });

  return data;
}

function defaultSeasonLabel() {
  const d = new Date();
  const y = d.getFullYear();
  const m = d.getMonth() + 1;
  const startYear = m >= 7 ? y : y - 1;
  const endYear = startYear + 1;
  return `${String(startYear).slice(-2)}-${String(endYear).slice(-2)}`;
}

function nextSeasonLabel(label) {
  const m = label.match(/(\d+)\s*-\s*(\d+)/);
  if (!m) return label;
  const a = parseInt(m[1], 10);
  const b = parseInt(m[2], 10);
  const pad = (n, w) => String(n).padStart(w, "0");
  return `${pad(a + 1, m[1].length)}-${pad(b + 1, m[2].length)}`;
}

/* ---------------------------------------------------------
   ESTILOS GLOBALES (fuentes + patrón de césped + ticket)
--------------------------------------------------------- */

/* Los estilos globales (fuentes, .fa-turf, .fa-ticket, .fa-tab, .fa-scroll)
   viven ahora en src/index.css */

/* ---------------------------------------------------------
   PIEZAS REUTILIZABLES
--------------------------------------------------------- */


function ColorSwatchPicker({ value, onChange }) {
  return (
    <div className="flex flex-wrap gap-2 items-center">
      {TEAM_COLORS.map((c) => (
        <button
          key={c.hex}
          type="button"
          title={c.name}
          onClick={() => onChange(c.hex)}
          className="w-7 h-7 rounded-full border-2 flex-shrink-0"
          style={{
            backgroundColor: c.hex,
            borderColor: value === c.hex ? "#D6A94A" : "#00000022",
            boxShadow: value === c.hex ? "0 0 0 2px #D6A94A55" : "none",
          }}
        />
      ))}
      <input
        type="color"
        value={value}
        onChange={(e) => onChange(e.target.value)}
        className="w-7 h-7 rounded-full border-2 border-dashed border-gray-300 cursor-pointer"
        title="Color personalizado"
      />
    </div>
  );
}

function EmptyState({ icon: Icon, title, subtitle, action }) {
  return (
    <div className="flex flex-col items-center justify-center text-center py-16 px-6">
      <div
        className="w-16 h-16 rounded-full flex items-center justify-center mb-4"
        style={{ backgroundColor: "#163C2C0D" }}
      >
        <Icon size={28} color="#163C2C" />
      </div>
      <p className="fa-display text-lg font-semibold mb-1">{title}</p>
      <p className="text-sm text-gray-500 max-w-sm mb-4">{subtitle}</p>
      {action}
    </div>
  );
}

function Pill({ children, tone = "neutral" }) {
  const tones = {
    neutral: { bg: "#F7F3EA", text: "#6B7A72", border: "#E4DCC8" },
    gold: { bg: "#FBF0D9", text: "#8A6417", border: "#EBC97A" },
    draw: { bg: "#EEF1EF", text: "#5B6B63", border: "#D8DED9" },
  };
  const t = tones[tone] || tones.neutral;
  return (
    <span
      className="text-xs font-semibold px-2.5 py-1 rounded-full border"
      style={{ backgroundColor: t.bg, color: t.text, borderColor: t.border }}
    >
      {children}
    </span>
  );
}

function FormDots({ form }) {
  if (!form || form.length === 0) {
    return <span className="text-xs text-gray-300 italic">Sin partidos</span>;
  }
  const colors = { W: "#3FA34D", L: "#D64545", D: "#D6A94A" };
  const labels = { W: "Victoria", L: "Derrota", D: "Empate" };
  return (
    <div className="flex items-center gap-1">
      {form.map((r, i) => (
        <span
          key={i}
          title={labels[r]}
          className="w-2.5 h-2.5 rounded-full flex-shrink-0"
          style={{ backgroundColor: colors[r] }}
        />
      ))}
    </div>
  );
}

/* ---------------------------------------------------------
   TICKET DE PARTIDO
--------------------------------------------------------- */

function MatchTicket({ match, playersById, onEdit, onDelete }) {
  const [confirming, setConfirming] = useState(false);
  const namesA = match.teamA.playerIds.map((id) => playersById[id]?.name || "?").join(", ");
  const namesB = match.teamB.playerIds.map((id) => playersById[id]?.name || "?").join(", ");
  const textA = getContrastColor(match.teamA.color);
  const textB = getContrastColor(match.teamB.color);

  const WIN_GLOW =
    "inset 0 0 0 6px rgba(46,148,60,0.95), inset 0 0 18px 4px rgba(46,148,60,0.55)";
  const LOSE_GLOW =
    "inset 0 0 0 6px rgba(200,50,50,0.95), inset 0 0 18px 4px rgba(200,50,50,0.55)";
  const DRAW_GLOW =
    "inset 0 0 0 6px rgba(214,169,74,0.85), inset 0 0 18px 4px rgba(214,169,74,0.45)";

  const glowA =
    match.result === "A" ? WIN_GLOW : match.result === "B" ? LOSE_GLOW : match.result === "draw" ? DRAW_GLOW : "none";
  const glowB =
    match.result === "B" ? WIN_GLOW : match.result === "A" ? LOSE_GLOW : match.result === "draw" ? DRAW_GLOW : "none";

  return (
    <div className="fa-ticket shadow-sm">
      <div className="flex items-stretch">
        <div
          className="flex-1 p-2.5 min-w-0"
          style={{ backgroundColor: match.teamA.color, color: textA, boxShadow: glowA }}
        >
          <p className="uppercase tracking-wide opacity-80 mb-0.5" style={{ fontSize: 10 }}>Equipo A</p>
          <p className="text-xs leading-snug truncate" title={namesA}>{namesA || "Sin jugadores"}</p>
        </div>
        <div className="flex flex-col items-center justify-center px-2 bg-white flex-shrink-0">
          <span className="fa-display text-sm font-bold text-gray-400">VS</span>
        </div>
        <div
          className="flex-1 p-2.5 text-right min-w-0"
          style={{ backgroundColor: match.teamB.color, color: textB, boxShadow: glowB }}
        >
          <p className="uppercase tracking-wide opacity-80 mb-0.5" style={{ fontSize: 10 }}>Equipo B</p>
          <p className="text-xs leading-snug truncate" title={namesB}>{namesB || "Sin jugadores"}</p>
        </div>
      </div>
      <div className="border-t-2 border-dashed" style={{ borderColor: "#C9C2AE" }} />
      <div className="flex items-center justify-between px-3 py-1.5 bg-white">
        <div className="flex items-center gap-1.5">
          <CalendarDays size={13} className="text-gray-400" />
          <span className="text-xs text-gray-600 fa-nums">{formatDate(match.date)}</span>
        </div>
        <Pill tone={match.result === "draw" ? "draw" : match.result ? "gold" : "neutral"}>
          {resultLabel(match.result)}
        </Pill>
        <div className="flex items-center gap-0.5">
          <button
            onClick={() => onEdit(match.id)}
            className="p-1 rounded-lg hover:bg-gray-100 text-gray-500"
            title="Editar"
          >
            <Pencil size={13} />
          </button>
          {confirming ? (
            <div className="flex items-center gap-1">
              <button
                onClick={() => onDelete(match.id)}
                className="text-xs font-semibold px-2 py-1 rounded-lg bg-red-600 text-white"
              >
                Borrar
              </button>
              <button
                onClick={() => setConfirming(false)}
                className="text-xs font-semibold px-2 py-1 rounded-lg bg-gray-100 text-gray-500"
              >
                No
              </button>
            </div>
          ) : (
            <button
              onClick={() => setConfirming(true)}
              className="p-1 rounded-lg hover:bg-red-50 text-gray-400 hover:text-red-500"
              title="Eliminar"
            >
              <Trash2 size={13} />
            </button>
          )}
        </div>
      </div>
    </div>
  );
}

/* ---------------------------------------------------------
   FORMULARIO DE PARTIDO (creación manual / edición)
--------------------------------------------------------- */

function MatchForm({ players, initial, onSave, onCancel }) {
  const [date, setDate] = useState(initial?.date || todayISO());
  const [colorA, setColorA] = useState(initial?.teamA.color || TEAM_COLORS[0].hex);
  const [colorB, setColorB] = useState(initial?.teamB.color || TEAM_COLORS[1].hex);
  const [idsA, setIdsA] = useState(new Set(initial?.teamA.playerIds || []));
  const [idsB, setIdsB] = useState(new Set(initial?.teamB.playerIds || []));
  const [result, setResult] = useState(initial?.result ?? null);

  function toggle(side, id) {
    if (side === "A") {
      const s = new Set(idsA);
      s.has(id) ? s.delete(id) : s.add(id);
      setIdsA(s);
      const sB = new Set(idsB);
      sB.delete(id);
      setIdsB(sB);
    } else {
      const s = new Set(idsB);
      s.has(id) ? s.delete(id) : s.add(id);
      setIdsB(s);
      const sA = new Set(idsA);
      sA.delete(id);
      setIdsA(sA);
    }
  }

  function handleSave() {
    onSave({
      id: initial?.id || uid(),
      date,
      teamA: { color: colorA, playerIds: Array.from(idsA) },
      teamB: { color: colorB, playerIds: Array.from(idsB) },
      result,
    });
  }

  const resultOptions = [
    { value: "A", label: "Ganó Equipo A" },
    { value: "draw", label: "Empate" },
    { value: "B", label: "Ganó Equipo B" },
    { value: null, label: "Pendiente" },
  ];

  return (
    <div className="fa-ticket p-5 mb-5">
      <div className="flex items-center justify-between mb-4">
        <p className="fa-display font-semibold text-base">
          {initial ? "Editar partido" : "Nuevo partido manual"}
        </p>
        <button onClick={onCancel} className="p-1 rounded-lg hover:bg-gray-100 text-gray-400">
          <X size={18} />
        </button>
      </div>

      <div className="mb-4">
        <label className="text-xs uppercase tracking-wide text-gray-500 font-semibold">Fecha</label>
        <input
          type="date"
          value={date}
          onChange={(e) => setDate(e.target.value)}
          className="block mt-1 border border-gray-200 rounded-lg px-3 py-2 text-sm"
        />
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 gap-4 mb-4">
        {[
          { side: "A", color: colorA, setColor: setColorA, ids: idsA, label: "Equipo A" },
          { side: "B", color: colorB, setColor: setColorB, ids: idsB, label: "Equipo B" },
        ].map((team) => (
          <div key={team.side} className="border border-gray-200 rounded-xl p-3">
            <p className="text-xs uppercase tracking-wide text-gray-500 font-semibold mb-2">
              {team.label}
            </p>
            <ColorSwatchPicker value={team.color} onChange={team.setColor} />
            <div className="mt-3 max-h-40 overflow-y-auto fa-scroll pr-1 space-y-1">
              {players.map((p) => (
                <label
                  key={p.id}
                  className="flex items-center gap-2 text-sm py-1 px-1.5 rounded-lg hover:bg-gray-50 cursor-pointer"
                >
                  <input
                    type="checkbox"
                    checked={team.ids.has(p.id)}
                    onChange={() => toggle(team.side, p.id)}
                  />
                  {p.name}
                </label>
              ))}
              {players.length === 0 && (
                <p className="text-xs text-gray-400 italic">Añade jugadores primero.</p>
              )}
            </div>
          </div>
        ))}
      </div>

      <div className="mb-5">
        <label className="text-xs uppercase tracking-wide text-gray-500 font-semibold">Resultado</label>
        <div className="flex flex-wrap gap-2 mt-1.5">
          {resultOptions.map((opt) => (
            <button
              key={String(opt.value)}
              onClick={() => setResult(opt.value)}
              className="text-sm px-3 py-1.5 rounded-full border font-medium"
              style={
                result === opt.value
                  ? { backgroundColor: "#163C2C", color: "#F7F3EA", borderColor: "#163C2C" }
                  : { backgroundColor: "#fff", color: "#6B7A72", borderColor: "#E4DCC8" }
              }
            >
              {opt.label}
            </button>
          ))}
        </div>
      </div>

      <div className="flex justify-end gap-2">
        <button
          onClick={onCancel}
          className="text-sm font-semibold px-4 py-2 rounded-lg text-gray-500 hover:bg-gray-100"
        >
          Cancelar
        </button>
        <button
          onClick={handleSave}
          className="text-sm font-semibold px-4 py-2 rounded-lg text-white"
          style={{ backgroundColor: "#163C2C" }}
        >
          Guardar partido
        </button>
      </div>
    </div>
  );
}

/* ---------------------------------------------------------
   TAB: REGISTRO DE PARTIDOS
--------------------------------------------------------- */

function RegistroTab({ players, matches, playersById, setMatches, goToPlayers }) {
  const [showForm, setShowForm] = useState(false);
  const [editingId, setEditingId] = useState(null);

  const editingMatch = matches.find((m) => m.id === editingId) || null;
  const sorted = [...matches].sort((a, b) => (a.date < b.date ? 1 : -1));

  function handleSave(match) {
    setMatches((prev) => {
      const exists = prev.some((m) => m.id === match.id);
      return exists ? prev.map((m) => (m.id === match.id ? match : m)) : [...prev, match];
    });
    setShowForm(false);
    setEditingId(null);
  }

  if (players.length === 0) {
    return (
      <EmptyState
        icon={ListChecks}
        title="Todavía no hay jugadores"
        subtitle="Añade a tus compañeros en la pestaña Jugadores antes de registrar el primer partido."
        action={
          <button
            onClick={goToPlayers}
            className="text-sm font-semibold px-4 py-2 rounded-lg text-white"
            style={{ backgroundColor: "#163C2C" }}
          >
            Ir a Jugadores
          </button>
        }
      />
    );
  }

  return (
    <div>
      <div className="flex items-center justify-between mb-4">
        <p className="fa-display text-xl font-semibold">Registro de partidos</p>
        {!showForm && !editingId && (
          <button
            onClick={() => setShowForm(true)}
            className="flex items-center gap-1.5 text-sm font-semibold px-3.5 py-2 rounded-lg text-white"
            style={{ backgroundColor: "#163C2C" }}
          >
            <Plus size={16} /> Nuevo partido
          </button>
        )}
      </div>

      {showForm && (
        <MatchForm players={players} onSave={handleSave} onCancel={() => setShowForm(false)} />
      )}
      {editingMatch && (
        <MatchForm
          players={players}
          initial={editingMatch}
          onSave={handleSave}
          onCancel={() => setEditingId(null)}
        />
      )}

      {sorted.length === 0 && !showForm ? (
        <EmptyState
          icon={CalendarDays}
          title="Aún no hay partidos"
          subtitle="Registra el primer encuentro para empezar a llevar la cuenta."
        />
      ) : (
        <div className="space-y-2">
          {sorted.map((m) => (
            <MatchTicket
              key={m.id}
              match={m}
              playersById={playersById}
              onEdit={(id) => {
                setShowForm(false);
                setEditingId(id);
              }}
              onDelete={(id) => setMatches((prev) => prev.filter((mm) => mm.id !== id))}
            />
          ))}
        </div>
      )}
    </div>
  );
}

/* ---------------------------------------------------------
   TAB: CLASIFICACIÓN
--------------------------------------------------------- */

function HeadToHeadPanel({ players, matches, playersById }) {
  const [idX, setIdX] = useState(players[0]?.id || "");
  const [idY, setIdY] = useState(players[1]?.id || "");

  const validY = players.filter((p) => p.id !== idX);
  useEffect(() => {
    if (idY === idX) setIdY(validY[0]?.id || "");
  }, [idX]); // eslint-disable-line react-hooks/exhaustive-deps

  if (players.length < 2) return null;

  const h2h = idX && idY ? getHeadToHead(idX, idY, matches) : null;
  const nameX = playersById[idX]?.name;
  const nameY = playersById[idY]?.name;

  return (
    <div className="fa-ticket p-4 mt-5">
      <p className="fa-display font-semibold text-base mb-3">Enfrentamientos directos</p>
      <div className="flex flex-wrap items-center gap-2 mb-4">
        <select
          value={idX}
          onChange={(e) => setIdX(e.target.value)}
          className="border border-gray-200 rounded-lg px-3 py-2 text-sm"
        >
          {players.map((p) => (
            <option key={p.id} value={p.id}>
              {p.name}
            </option>
          ))}
        </select>
        <span className="text-sm text-gray-400 fa-display">vs</span>
        <select
          value={idY}
          onChange={(e) => setIdY(e.target.value)}
          className="border border-gray-200 rounded-lg px-3 py-2 text-sm"
        >
          {validY.map((p) => (
            <option key={p.id} value={p.id}>
              {p.name}
            </option>
          ))}
        </select>
      </div>

      {!h2h || h2h.encounters.length === 0 ? (
        <p className="text-sm text-gray-400 italic">
          {nameX} y {nameY} todavía no han jugado nunca en equipos rivales.
        </p>
      ) : (
        <>
          <div className="flex items-center justify-center gap-4 mb-4 py-3 rounded-xl" style={{ backgroundColor: "#F7F3EA" }}>
            <div className="text-center">
              <p className="fa-display text-2xl font-bold" style={{ color: "#163C2C" }}>
                {h2h.winsX}
              </p>
              <p className="text-xs text-gray-500" style={{ maxWidth: 90 }}>{nameX}</p>
            </div>
            <div className="text-center">
              <p className="fa-display text-2xl font-bold text-gray-400">{h2h.draws}</p>
              <p className="text-xs text-gray-500">Empates</p>
            </div>
            <div className="text-center">
              <p className="fa-display text-2xl font-bold" style={{ color: "#163C2C" }}>
                {h2h.winsY}
              </p>
              <p className="text-xs text-gray-500" style={{ maxWidth: 90 }}>{nameY}</p>
            </div>
          </div>
          <div className="space-y-1.5 max-h-64 overflow-y-auto fa-scroll pr-1">
            {h2h.encounters.map((e) => (
              <div
                key={e.id}
                className="flex items-center justify-between text-sm px-3 py-2 rounded-lg"
                style={{ backgroundColor: "#FBF9F4" }}
              >
                <span className="text-gray-500 fa-nums">{formatDate(e.date)}</span>
                <span className="font-medium">
                  {e.outcome === "draw"
                    ? "Empate"
                    : e.outcome === "winX"
                    ? `Ganó ${nameX}`
                    : `Ganó ${nameY}`}
                </span>
              </div>
            ))}
          </div>
        </>
      )}
    </div>
  );
}

function EvolutionChart({ players, matches, standings }) {
  const colorMap = useMemo(() => {
    const m = {};
    players.forEach((p, i) => (m[p.id] = CHART_COLORS[i % CHART_COLORS.length]));
    return m;
  }, [players]);

  const standingsMap = useMemo(() => {
    const m = {};
    standings.forEach((s) => (m[s.id] = s));
    return m;
  }, [standings]);

  const defaultSelected = useMemo(() => {
    if (players.length <= 6) return new Set(players.map((p) => p.id));
    const topIds = [...standings]
      .sort((a, b) => b.points - a.points)
      .slice(0, 6)
      .map((s) => s.id);
    return new Set(topIds);
  }, [players, standings]);

  const [selected, setSelected] = useState(defaultSelected);

  function toggle(id) {
    const s = new Set(selected);
    s.has(id) ? s.delete(id) : s.add(id);
    setSelected(s);
  }

  const playedMatches = matches.filter((m) => m.result).length;
  const data = useMemo(() => buildEvolutionData(players, matches), [players, matches]);

  if (playedMatches === 0) {
    return (
      <div className="fa-ticket p-4 mt-5">
        <p className="fa-display font-semibold text-base mb-1">Evolución de la clasificación</p>
        <p className="text-sm text-gray-400 italic">
          En cuanto haya partidos con resultado, aquí verás cómo evolucionan los puntos de cada jugador.
        </p>
      </div>
    );
  }

  return (
    <div className="fa-ticket p-4 mt-5">
      <p className="fa-display font-semibold text-base mb-3">Evolución de la clasificación</p>

      <div className="flex flex-wrap gap-1.5 mb-3">
        {players.map((p) => {
          const active = selected.has(p.id);
          return (
            <button
              key={p.id}
              onClick={() => toggle(p.id)}
              className="flex items-center gap-1.5 text-xs font-medium px-2.5 py-1 rounded-full border"
              style={
                active
                  ? { backgroundColor: colorMap[p.id] + "1A", borderColor: colorMap[p.id], color: colorMap[p.id] }
                  : { backgroundColor: "#fff", borderColor: "#E4DCC8", color: "#B3AC9C" }
              }
            >
              <span
                className="w-2 h-2 rounded-full flex-shrink-0"
                style={{ backgroundColor: active ? colorMap[p.id] : "#E4DCC8" }}
              />
              {p.name}
            </button>
          );
        })}
      </div>

      <div style={{ width: "100%", height: 280 }}>
        <ResponsiveContainer>
          <LineChart data={data} margin={{ top: 5, right: 12, left: -12, bottom: 0 }}>
            <CartesianGrid stroke="#E4DCC8" strokeDasharray="3 3" vertical={false} />
            <XAxis dataKey="match" tick={{ fontSize: 11, fill: "#6B7A72" }} axisLine={{ stroke: "#E4DCC8" }} tickLine={false} />
            <YAxis
              allowDecimals={false}
              tick={{ fontSize: 11, fill: "#6B7A72" }}
              axisLine={{ stroke: "#E4DCC8" }}
              tickLine={false}
              width={28}
            />
            <Tooltip
              contentStyle={{ borderRadius: 10, border: "1px solid #E4DCC8", fontSize: 12 }}
              labelStyle={{ fontWeight: 600, color: "#1C1C1C" }}
            />
            {players
              .filter((p) => selected.has(p.id))
              .map((p) => (
                <Line
                  key={p.id}
                  type="monotone"
                  dataKey={p.id}
                  name={p.name}
                  stroke={colorMap[p.id]}
                  strokeWidth={2.5}
                  dot={{ r: 2.5 }}
                  activeDot={{ r: 5 }}
                />
              ))}
            <Legend wrapperStyle={{ fontSize: 12 }} />
          </LineChart>
        </ResponsiveContainer>
      </div>
    </div>
  );
}

function ClasificacionTab({ standings, matches, players, playersById, goToPlayers, hasPlayers }) {
  const [sortBy, setSortBy] = useState("points");

  const sorted = [...standings].sort((a, b) => {
    if (sortBy === "points") return b.points - a.points || b.ppg - a.ppg;
    return b.ppg - a.ppg || b.points - a.points;
  });

  if (!hasPlayers) {
    return (
      <EmptyState
        icon={Trophy}
        title="Sin jugadores todavía"
        subtitle="La clasificación aparecerá aquí en cuanto añadas jugadores y registres partidos."
        action={
          <button
            onClick={goToPlayers}
            className="text-sm font-semibold px-4 py-2 rounded-lg text-white"
            style={{ backgroundColor: "#163C2C" }}
          >
            Ir a Jugadores
          </button>
        }
      />
    );
  }

  const medalColor = (i) => (i === 0 ? "#D6A94A" : i === 1 ? "#B8C0C8" : i === 2 ? "#C98A56" : null);

  return (
    <div>
      <p className="fa-display text-xl font-semibold mb-4">Clasificación</p>
      <div className="flex gap-2 mb-3">
        <button
          onClick={() => setSortBy("points")}
          className="text-xs font-semibold px-3 py-1.5 rounded-full border"
          style={
            sortBy === "points"
              ? { backgroundColor: "#163C2C", color: "#F7F3EA", borderColor: "#163C2C" }
              : { backgroundColor: "#fff", color: "#6B7A72", borderColor: "#E4DCC8" }
          }
        >
          Ordenar por puntos totales
        </button>
        <button
          onClick={() => setSortBy("ppg")}
          className="text-xs font-semibold px-3 py-1.5 rounded-full border"
          style={
            sortBy === "ppg"
              ? { backgroundColor: "#163C2C", color: "#F7F3EA", borderColor: "#163C2C" }
              : { backgroundColor: "#fff", color: "#6B7A72", borderColor: "#E4DCC8" }
          }
        >
          Ordenar por puntos/partido
        </button>
      </div>

      <div className="fa-ticket overflow-x-auto fa-scroll">
        <div style={{ minWidth: 600 }}>
          <div
            className="flex items-center gap-3 px-4 py-2.5 text-xs uppercase tracking-wide text-gray-500 font-semibold border-b border-dashed"
            style={{ borderColor: "#C9C2AE" }}
          >
            <div style={{ width: 24 }}>#</div>
            <div className="flex-1">Jugador</div>
            <div style={{ width: 40 }} className="text-center">PJ</div>
            <div style={{ width: 40 }} className="text-center">Pts</div>
            <div style={{ width: 60 }} className="text-center">Pts/p.</div>
            <div style={{ width: 130 }} className="text-right">Últimos partidos</div>
          </div>
          {sorted.map((s, i) => (
            <div
              key={s.id}
              className="flex items-center gap-3 px-4 py-3 text-sm"
              style={{ backgroundColor: i % 2 ? "#FBF9F4" : "#FFFFFF" }}
            >
              <div style={{ width: 24, color: medalColor(i) || "#9AA5A0" }} className="fa-nums font-semibold">
                {i + 1}
              </div>
              <div className="flex-1 font-medium truncate">{s.name}</div>
              <div style={{ width: 40 }} className="text-center fa-nums text-gray-500">
                {s.played}
              </div>
              <div style={{ width: 40 }} className="text-center fa-nums font-semibold">
                {s.points}
              </div>
              <div style={{ width: 60 }} className="text-center fa-nums text-gray-500">
                {s.ppg.toFixed(2)}
              </div>
              <div style={{ width: 130 }} className="flex justify-end">
                <FormDots form={getPlayerForm(s.id, matches)} />
              </div>
            </div>
          ))}
        </div>
      </div>

      <EvolutionChart players={players} matches={matches} standings={standings} />

      <HeadToHeadPanel players={players} matches={matches} playersById={playersById} />
    </div>
  );
}

/* ---------------------------------------------------------
   TAB: CREADOR DE PARTIDOS
--------------------------------------------------------- */

function CreadorTab({ players, standings, onSaveMatch, goToPlayers }) {
  const [selected, setSelected] = useState(new Set());
  const [teams, setTeams] = useState(null); // {teamA:[ids], teamB:[ids], sumA, sumB}
  const [colorA, setColorA] = useState(TEAM_COLORS[0].hex);
  const [colorB, setColorB] = useState(TEAM_COLORS[1].hex);
  const [date, setDate] = useState(todayISO());

  const standingsMap = useMemo(() => {
    const m = {};
    standings.forEach((s) => (m[s.id] = s));
    return m;
  }, [standings]);

  const playersById = useMemo(() => {
    const m = {};
    players.forEach((p) => (m[p.id] = p));
    return m;
  }, [players]);

  function toggleSelected(id) {
    const s = new Set(selected);
    s.has(id) ? s.delete(id) : s.add(id);
    setSelected(s);
    setTeams(null);
  }

  function generate() {
    const chosen = Array.from(selected).map((id) => playersById[id]);
    setTeams(balanceTeams(chosen, standingsMap));
  }

  function moveSide(id, from) {
    setTeams((prev) => {
      const teamA = prev.teamA.filter((x) => x !== id);
      const teamB = prev.teamB.filter((x) => x !== id);
      if (from === "A") teamB.push(id);
      else teamA.push(id);
      const sumA = teamA.reduce((acc, pid) => acc + (standingsMap[pid]?.ppg ?? 1), 0);
      const sumB = teamB.reduce((acc, pid) => acc + (standingsMap[pid]?.ppg ?? 1), 0);
      return { teamA, teamB, sumA, sumB };
    });
  }

  function handleSave() {
    onSaveMatch({
      id: uid(),
      date,
      teamA: { color: colorA, playerIds: teams.teamA },
      teamB: { color: colorB, playerIds: teams.teamB },
      result: null,
    });
    setSelected(new Set());
    setTeams(null);
  }

  if (players.length === 0) {
    return (
      <EmptyState
        icon={Shuffle}
        title="Necesitas jugadores para armar equipos"
        subtitle="Añade a tus compañeros en la pestaña Jugadores para poder seleccionarlos aquí."
        action={
          <button
            onClick={goToPlayers}
            className="text-sm font-semibold px-4 py-2 rounded-lg text-white"
            style={{ backgroundColor: "#163C2C" }}
          >
            Ir a Jugadores
          </button>
        }
      />
    );
  }

  return (
    <div>
      <p className="fa-display text-xl font-semibold mb-1">Creador de partidos</p>
      <p className="text-sm text-gray-500 mb-4">
        Elige quién juega hoy (lo ideal son 10) y genera dos equipos lo más igualados posible según la clasificación.
      </p>

      <div className="fa-ticket p-4 mb-4">
        <p className="text-xs uppercase tracking-wide text-gray-500 font-semibold mb-2">
          Jugadores disponibles · {selected.size} seleccionados
        </p>
        <div className="flex flex-wrap gap-2">
          {players.map((p) => {
            const ppg = standingsMap[p.id]?.ppg ?? 0;
            const active = selected.has(p.id);
            return (
              <button
                key={p.id}
                onClick={() => toggleSelected(p.id)}
                className="text-sm px-3 py-1.5 rounded-full border font-medium flex items-center gap-1.5"
                style={
                  active
                    ? { backgroundColor: "#163C2C", color: "#F7F3EA", borderColor: "#163C2C" }
                    : { backgroundColor: "#fff", color: "#3a3a3a", borderColor: "#E4DCC8" }
                }
              >
                {p.name}
                <span className="fa-nums text-xs opacity-70">{ppg.toFixed(1)}</span>
              </button>
            );
          })}
        </div>
        <button
          onClick={generate}
          disabled={selected.size < 2}
          className="mt-4 flex items-center gap-1.5 text-sm font-semibold px-4 py-2 rounded-lg text-white disabled:opacity-40"
          style={{ backgroundColor: "#D6A94A" }}
        >
          <Shuffle size={16} /> Generar equipos equilibrados
        </button>
      </div>

      {teams && (
        <div className="fa-ticket p-4">
          <div className="flex items-center justify-between mb-3">
            <p className="fa-display font-semibold">Equipos propuestos</p>
            <button
              onClick={generate}
              className="flex items-center gap-1 text-xs font-semibold px-3 py-1.5 rounded-full border border-gray-200 text-gray-500 hover:bg-gray-50"
            >
              <RefreshCw size={13} /> Reequilibrar
            </button>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-2 gap-4 mb-4">
            {[
              { side: "A", ids: teams.teamA, sum: teams.sumA, color: colorA, setColor: setColorA },
              { side: "B", ids: teams.teamB, sum: teams.sumB, color: colorB, setColor: setColorB },
            ].map((team) => (
              <div key={team.side} className="border border-gray-200 rounded-xl p-3">
                <div className="flex items-center justify-between mb-2">
                  <p className="text-xs uppercase tracking-wide text-gray-500 font-semibold">
                    Equipo {team.side}
                  </p>
                  <span className="text-xs fa-nums text-gray-400">
                    fuerza media {team.ids.length ? (team.sum / team.ids.length).toFixed(2) : "0.00"}
                  </span>
                </div>
                <ColorSwatchPicker value={team.color} onChange={team.setColor} />
                <div className="mt-3 space-y-1">
                  {team.ids.map((id) => (
                    <div
                      key={id}
                      className="flex items-center justify-between text-sm px-2 py-1.5 rounded-lg bg-gray-50"
                    >
                      <span>{playersById[id]?.name}</span>
                      <button
                        onClick={() => moveSide(id, team.side)}
                        className="p-1 rounded-md text-gray-400 hover:text-gray-700 hover:bg-gray-200"
                        title="Mover al otro equipo"
                      >
                        <ArrowLeftRight size={14} />
                      </button>
                    </div>
                  ))}
                </div>
              </div>
            ))}
          </div>

          <div className="flex items-center gap-3 mb-4">
            <label className="text-xs uppercase tracking-wide text-gray-500 font-semibold">Fecha</label>
            <input
              type="date"
              value={date}
              onChange={(e) => setDate(e.target.value)}
              className="border border-gray-200 rounded-lg px-3 py-1.5 text-sm"
            />
          </div>

          <button
            onClick={handleSave}
            className="text-sm font-semibold px-4 py-2 rounded-lg text-white"
            style={{ backgroundColor: "#163C2C" }}
          >
            Guardar como partido pendiente
          </button>
        </div>
      )}
    </div>
  );
}

/* ---------------------------------------------------------
   TAB: JUGADORES
--------------------------------------------------------- */

function PlayerHistoryModal({ player, matches, playersById, standingsMap, onClose }) {
  const history = matches
    .filter((m) => m.teamA.playerIds.includes(player.id) || m.teamB.playerIds.includes(player.id))
    .map((m, idx) => ({ m, idx }))
    .sort((a, b) => (a.m.date === b.m.date ? b.idx - a.idx : a.m.date < b.m.date ? 1 : -1))
    .map(({ m }) => {
      const inA = m.teamA.playerIds.includes(player.id);
      const own = inA ? m.teamA : m.teamB;
      const rival = inA ? m.teamB : m.teamA;
      let outcome = "Pendiente";
      if (m.result) {
        if (m.result === "draw") outcome = "Empate";
        else outcome = m.result === (inA ? "A" : "B") ? "Victoria" : "Derrota";
      }
      const rivalNames = rival.playerIds.map((id) => playersById[id]?.name || "?").join(", ");
      return { id: m.id, date: m.date, ownColor: own.color, outcome, rivalNames };
    });

  const s = standingsMap[player.id];
  const outcomeTone = { Victoria: "#3FA34D", Derrota: "#D64545", Empate: "#D6A94A", Pendiente: "#9AA5A0" };

  return (
    <div
      className="fixed inset-0 flex items-center justify-center p-4 z-50"
      style={{ backgroundColor: "#00000066" }}
      onClick={onClose}
    >
      <div
        className="fa-ticket p-5 w-full max-w-lg overflow-y-auto fa-scroll"
        style={{ maxHeight: "85vh" }}
        onClick={(e) => e.stopPropagation()}
      >
        <div className="flex items-center justify-between mb-1">
          <p className="fa-display text-lg font-semibold">{player.name}</p>
          <button onClick={onClose} className="p-1 rounded-lg hover:bg-gray-100 text-gray-400">
            <X size={18} />
          </button>
        </div>
        <p className="text-xs text-gray-400 mb-3 fa-nums">
          {s?.played ?? 0} partidos · {s?.points ?? 0} pts · {(s?.ppg ?? 0).toFixed(2)} pts/partido
        </p>

        {history.length === 0 ? (
          <p className="text-sm text-gray-400 italic py-6 text-center">
            Todavía no ha jugado ningún partido.
          </p>
        ) : (
          <div className="space-y-1.5">
            {history.map((h) => (
              <div
                key={h.id}
                className="flex items-center gap-3 text-sm px-3 py-2 rounded-lg"
                style={{ backgroundColor: "#FBF9F4" }}
              >
                <span
                  className="w-2.5 h-2.5 rounded-full flex-shrink-0"
                  style={{ backgroundColor: h.ownColor, boxShadow: "0 0 0 1px #00000022" }}
                />
                <span className="text-gray-500 fa-nums" style={{ width: 70, flexShrink: 0 }}>
                  {formatDate(h.date)}
                </span>
                <span className="flex-1 text-gray-600 truncate" title={h.rivalNames}>
                  vs {h.rivalNames || "?"}
                </span>
                <span className="font-semibold flex-shrink-0" style={{ color: outcomeTone[h.outcome] }}>
                  {h.outcome}
                </span>
              </div>
            ))}
          </div>
        )}
      </div>
    </div>
  );
}

function JugadoresTab({ players, matches, playersById, standings, setPlayers }) {
  const [name, setName] = useState("");
  const [confirmingId, setConfirmingId] = useState(null);
  const [viewingPlayer, setViewingPlayer] = useState(null);
  const standingsMap = useMemo(() => {
    const m = {};
    standings.forEach((s) => (m[s.id] = s));
    return m;
  }, [standings]);

  function addPlayer() {
    const trimmed = name.trim();
    if (!trimmed) return;
    setPlayers((prev) => [...prev, { id: uid(), name: trimmed }]);
    setName("");
  }

  return (
    <div>
      <p className="fa-display text-xl font-semibold mb-4">Jugadores</p>

      <div className="flex gap-2 mb-5">
        <input
          value={name}
          onChange={(e) => setName(e.target.value)}
          onKeyDown={(e) => e.key === "Enter" && addPlayer()}
          placeholder="Nombre del jugador"
          className="flex-1 border border-gray-200 rounded-lg px-3 py-2 text-sm"
        />
        <button
          onClick={addPlayer}
          className="flex items-center gap-1.5 text-sm font-semibold px-4 py-2 rounded-lg text-white"
          style={{ backgroundColor: "#163C2C" }}
        >
          <Plus size={16} /> Añadir
        </button>
      </div>

      {players.length === 0 ? (
        <EmptyState
          icon={Users}
          title="Añade a tus compañeros"
          subtitle="Escribe un nombre arriba y pulsa Añadir para empezar a construir tu plantilla."
        />
      ) : (
        <>
          <p className="text-xs text-gray-400 mb-2">Toca un jugador para ver su historial de partidos.</p>
          <div className="fa-ticket overflow-hidden">
            <div className="grid grid-cols-12 px-4 py-2.5 text-xs uppercase tracking-wide text-gray-500 font-semibold border-b border-dashed" style={{ borderColor: "#C9C2AE" }}>
              <div className="col-span-6">Nombre</div>
              <div className="col-span-2 text-center">PJ</div>
              <div className="col-span-2 text-center">Pts</div>
              <div className="col-span-2 text-right">Acciones</div>
            </div>
            {players.map((p, i) => (
              <div
                key={p.id}
                className="grid grid-cols-12 px-4 py-2.5 items-center text-sm"
                style={{ backgroundColor: i % 2 ? "#FBF9F4" : "#FFFFFF" }}
              >
                <button
                  onClick={() => setViewingPlayer(p)}
                  className="col-span-6 font-medium text-left hover:underline"
                  style={{ color: "#163C2C" }}
                >
                  {p.name}
                </button>
                <div className="col-span-2 text-center fa-nums text-gray-500">
                  {standingsMap[p.id]?.played ?? 0}
                </div>
                <div className="col-span-2 text-center fa-nums text-gray-500">
                  {standingsMap[p.id]?.points ?? 0}
                </div>
                <div className="col-span-2 flex justify-end">
                  {confirmingId === p.id ? (
                    <div className="flex items-center gap-1">
                      <button
                        onClick={() => {
                          setPlayers((prev) => prev.filter((pp) => pp.id !== p.id));
                          setConfirmingId(null);
                        }}
                        className="text-xs font-semibold px-2 py-1 rounded-lg bg-red-600 text-white"
                      >
                        Borrar
                      </button>
                      <button
                        onClick={() => setConfirmingId(null)}
                        className="text-xs font-semibold px-2 py-1 rounded-lg bg-gray-100 text-gray-500"
                      >
                        No
                      </button>
                    </div>
                  ) : (
                    <button
                      onClick={() => setConfirmingId(p.id)}
                      className="p-1.5 rounded-lg text-gray-400 hover:text-red-500 hover:bg-red-50"
                    >
                      <Trash2 size={15} />
                    </button>
                  )}
                </div>
              </div>
            ))}
          </div>
        </>
      )}

      {viewingPlayer && (
        <PlayerHistoryModal
          player={viewingPlayer}
          matches={matches}
          playersById={playersById}
          standingsMap={standingsMap}
          onClose={() => setViewingPlayer(null)}
        />
      )}
    </div>
  );
}

/* ---------------------------------------------------------
   EXPORTACIÓN
--------------------------------------------------------- */

function openOrDownload(url, filename) {
  let opened = null;
  try {
    opened = window.open(url, "_blank");
  } catch (e) {
    opened = null;
  }
  if (!opened) {
    try {
      const link = document.createElement("a");
      link.href = url;
      link.download = filename;
      link.rel = "noopener";
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
    } catch (e) {
      // último recurso: no se pudo abrir ni descargar
    }
  }
}

function exportExcel(players, matches, standings) {
  const sorted = [...standings].sort((a, b) => b.points - a.points || b.ppg - a.ppg);
  const playersById = {};
  players.forEach((p) => (playersById[p.id] = p));

  const wsStandings = XLSX.utils.json_to_sheet(
    sorted.map((s, i) => ({
      Posición: i + 1,
      Jugador: s.name,
      "Partidos jugados": s.played,
      Puntos: s.points,
      "Puntos por partido": Number(s.ppg.toFixed(2)),
    }))
  );

  const wsMatches = XLSX.utils.json_to_sheet(
    [...matches]
      .sort((a, b) => (a.date < b.date ? 1 : -1))
      .map((m) => ({
        Fecha: formatDate(m.date),
        "Equipo A": m.teamA.playerIds.map((id) => playersById[id]?.name).join(", "),
        "Equipo B": m.teamB.playerIds.map((id) => playersById[id]?.name).join(", "),
        Resultado: resultLabel(m.result),
      }))
  );

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, wsStandings, "Clasificación");
  XLSX.utils.book_append_sheet(wb, wsMatches, "Partidos");

  const wbout = XLSX.write(wb, { bookType: "xlsx", type: "array" });
  const blob = new Blob([wbout], { type: "application/octet-stream" });
  const url = URL.createObjectURL(blob);
  openOrDownload(url, "futbol-amigos.xlsx");
  setTimeout(() => URL.revokeObjectURL(url), 30000);
}

function exportStandingsImage(standings) {
  const sorted = [...standings].sort((a, b) => b.points - a.points || b.ppg - a.ppg);
  const rowH = 46;
  const headerH = 96;
  const footerH = 40;
  const width = 720;
  const height = headerH + sorted.length * rowH + footerH + 20;

  const canvas = document.createElement("canvas");
  canvas.width = width * 2;
  canvas.height = height * 2;
  const ctx = canvas.getContext("2d");
  ctx.scale(2, 2);

  // fondo
  ctx.fillStyle = "#F7F3EA";
  ctx.fillRect(0, 0, width, height);

  // cabecera
  ctx.fillStyle = "#163C2C";
  ctx.fillRect(0, 0, width, headerH);
  ctx.fillStyle = "#D6A94A";
  ctx.beginPath();
  ctx.arc(40, headerH / 2, 18, 0, Math.PI * 2);
  ctx.fill();
  ctx.fillStyle = "#F7F3EA";
  ctx.font = "bold 26px Arial";
  ctx.fillText("Clasificación", 72, headerH / 2 - 6);
  ctx.font = "13px Arial";
  ctx.fillStyle = "#C9D6CC";
  ctx.fillText(`Generado el ${formatDate(todayISO())}`, 72, headerH / 2 + 16);

  // columnas
  const colX = { pos: 24, name: 70, played: 460, points: 550, ppg: 640 };
  ctx.font = "bold 12px Arial";
  ctx.fillStyle = "#8A8A8A";
  ctx.fillText("#", colX.pos, headerH + 20);
  ctx.fillText("JUGADOR", colX.name, headerH + 20);
  ctx.fillText("PJ", colX.played, headerH + 20);
  ctx.fillText("PTS", colX.points, headerH + 20);
  ctx.fillText("PTS/P", colX.ppg, headerH + 20);

  sorted.forEach((s, i) => {
    const y = headerH + 30 + i * rowH;
    ctx.fillStyle = i % 2 ? "#FBF9F4" : "#FFFFFF";
    ctx.fillRect(0, y, width, rowH);

    const medal = i === 0 ? "#D6A94A" : i === 1 ? "#B8C0C8" : i === 2 ? "#C98A56" : "#333333";
    ctx.fillStyle = medal;
    ctx.font = "bold 16px Arial";
    ctx.fillText(String(i + 1), colX.pos, y + rowH / 2 + 6);

    ctx.fillStyle = "#1C1C1C";
    ctx.font = "600 16px Arial";
    ctx.fillText(s.name, colX.name, y + rowH / 2 + 6);

    ctx.fillStyle = "#6B7A72";
    ctx.font = "15px Arial";
    ctx.fillText(String(s.played), colX.played, y + rowH / 2 + 6);

    ctx.fillStyle = "#1C1C1C";
    ctx.font = "bold 15px Arial";
    ctx.fillText(String(s.points), colX.points, y + rowH / 2 + 6);

    ctx.fillStyle = "#6B7A72";
    ctx.font = "15px Arial";
    ctx.fillText(s.ppg.toFixed(2), colX.ppg, y + rowH / 2 + 6);
  });

  ctx.fillStyle = "#B9B2A0";
  ctx.font = "12px Arial";
  ctx.fillText("Fútbol con los colegas", colX.name, height - 14);

  const url = canvas.toDataURL("image/png");
  openOrDownload(url, "clasificacion.png");
}

function PastSeasonModal({ season, onClose }) {
  const standings = computeStandings(season.playersSnapshot, season.matches).sort(
    (a, b) => b.points - a.points || b.ppg - a.ppg
  );
  return (
    <div
      className="fixed inset-0 flex items-center justify-center p-4 z-50"
      style={{ backgroundColor: "#00000066" }}
      onClick={onClose}
    >
      <div
        className="fa-ticket p-5 w-full max-w-lg overflow-y-auto fa-scroll"
        style={{ maxHeight: "85vh" }}
        onClick={(e) => e.stopPropagation()}
      >
        <div className="flex items-center justify-between mb-4">
          <p className="fa-display text-lg font-semibold">Temporada {season.label}</p>
          <button onClick={onClose} className="p-1 rounded-lg hover:bg-gray-100 text-gray-400">
            <X size={18} />
          </button>
        </div>
        <p className="text-xs text-gray-400 mb-3">
          Cerrada el {formatDate(season.endedAt)} · {season.matches.length} partidos jugados
        </p>
        <div className="space-y-1">
          {standings.map((s, i) => (
            <div
              key={s.id}
              className="flex items-center gap-3 px-3 py-2 rounded-lg text-sm"
              style={{ backgroundColor: i % 2 ? "#FBF9F4" : "#FFFFFF" }}
            >
              <span
                className="fa-nums font-semibold"
                style={{ width: 20, color: i === 0 ? "#D6A94A" : i === 1 ? "#B8C0C8" : i === 2 ? "#C98A56" : "#9AA5A0" }}
              >
                {i + 1}
              </span>
              <span className="flex-1 font-medium truncate">{s.name}</span>
              <span className="fa-nums text-gray-500" style={{ width: 40 }}>{s.played} PJ</span>
              <span className="fa-nums font-semibold" style={{ width: 50 }}>{s.points} pts</span>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}

function SeasonBar({ seasonLabel, setSeasonLabel, seasonHistory, matchCount, onEndSeason, onReopenSeason }) {
  const [editing, setEditing] = useState(false);
  const [draftLabel, setDraftLabel] = useState(seasonLabel);
  const [confirming, setConfirming] = useState(false);
  const [nextLabel, setNextLabel] = useState(nextSeasonLabel(seasonLabel));
  const [showHistory, setShowHistory] = useState(false);
  const [viewingSeason, setViewingSeason] = useState(null);
  const [reopeningId, setReopeningId] = useState(null);

  return (
    <div className="max-w-3xl mx-auto px-5 pt-4 flex items-center justify-between flex-wrap gap-2 text-sm">
      <div className="flex items-center gap-2">
        <span className="text-gray-400">Temporada</span>
        {editing ? (
          <input
            autoFocus
            value={draftLabel}
            onChange={(e) => setDraftLabel(e.target.value)}
            onBlur={() => {
              setSeasonLabel(draftLabel.trim() || seasonLabel);
              setEditing(false);
            }}
            onKeyDown={(e) => e.key === "Enter" && e.target.blur()}
            className="border border-gray-200 rounded-lg px-2 py-1 text-sm w-24 fa-nums"
          />
        ) : (
          <button
            onClick={() => {
              setDraftLabel(seasonLabel);
              setEditing(true);
            }}
            className="fa-display font-semibold fa-nums px-2 py-0.5 rounded-lg hover:bg-gray-100"
            style={{ color: "#163C2C" }}
          >
            {seasonLabel}
          </button>
        )}
        {seasonHistory.length > 0 && (
          <button
            onClick={() => setShowHistory(true)}
            className="text-xs text-gray-400 underline hover:text-gray-600"
          >
            Ver temporadas anteriores ({seasonHistory.length})
          </button>
        )}
      </div>

      {confirming ? (
        <div className="flex items-center gap-2 flex-wrap">
          <span className="text-xs text-gray-500">Nueva temporada:</span>
          <input
            value={nextLabel}
            onChange={(e) => setNextLabel(e.target.value)}
            className="border border-gray-200 rounded-lg px-2 py-1 text-xs w-20 fa-nums"
          />
          <button
            onClick={() => {
              onEndSeason(nextLabel);
              setConfirming(false);
            }}
            className="text-xs font-semibold px-3 py-1.5 rounded-lg text-white"
            style={{ backgroundColor: "#163C2C" }}
          >
            Confirmar
          </button>
          <button
            onClick={() => setConfirming(false)}
            className="text-xs font-semibold px-2 py-1.5 rounded-lg text-gray-400 hover:bg-gray-100"
          >
            Cancelar
          </button>
        </div>
      ) : (
        <button
          onClick={() => {
            setNextLabel(nextSeasonLabel(seasonLabel));
            setConfirming(true);
          }}
          disabled={matchCount === 0}
          className="text-xs font-semibold px-3 py-1.5 rounded-lg border disabled:opacity-30"
          style={{ borderColor: "#E4DCC8", color: "#6B7A72" }}
          title={matchCount === 0 ? "Registra al menos un partido antes de cerrar la temporada" : ""}
        >
          Fin de temporada
        </button>
      )}

      {showHistory && (
        <div
          className="fixed inset-0 flex items-center justify-center p-4 z-50"
          style={{ backgroundColor: "#00000066" }}
          onClick={() => setShowHistory(false)}
        >
          <div
            className="fa-ticket p-5 w-full max-w-sm overflow-y-auto fa-scroll"
            style={{ maxHeight: "75vh" }}
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-center justify-between mb-3">
              <p className="fa-display font-semibold">Temporadas anteriores</p>
              <button onClick={() => setShowHistory(false)} className="p-1 rounded-lg hover:bg-gray-100 text-gray-400">
                <X size={18} />
              </button>
            </div>
            <div className="space-y-2">
              {seasonHistory.map((s) => (
                <div key={s.id} className="rounded-lg bg-gray-50 overflow-hidden">
                  <button
                    onClick={() => setViewingSeason(s)}
                    className="w-full flex items-center justify-between text-sm px-3 py-2.5 hover:bg-gray-100 text-left"
                  >
                    <span className="font-medium fa-nums">Temporada {s.label}</span>
                    <span className="text-xs text-gray-400">{s.matches.length} partidos</span>
                  </button>
                  <div className="px-3 pb-2.5 flex justify-end">
                    {reopeningId === s.id ? (
                      <div className="flex items-center gap-1.5">
                        <span className="text-xs text-gray-500">
                          {matchCount > 0
                            ? `Esto archivará la temporada ${seasonLabel} en curso. ¿Reabrir?`
                            : "¿Reabrir esta temporada?"}
                        </span>
                        <button
                          onClick={() => {
                            onReopenSeason(s.id);
                            setReopeningId(null);
                            setShowHistory(false);
                          }}
                          className="text-xs font-semibold px-2 py-1 rounded-lg text-white"
                          style={{ backgroundColor: "#163C2C" }}
                        >
                          Sí, reabrir
                        </button>
                        <button
                          onClick={() => setReopeningId(null)}
                          className="text-xs font-semibold px-2 py-1 rounded-lg bg-gray-100 text-gray-500"
                        >
                          No
                        </button>
                      </div>
                    ) : (
                      <button
                        onClick={() => setReopeningId(s.id)}
                        className="flex items-center gap-1 text-xs font-semibold px-2 py-1 rounded-lg text-gray-500 hover:bg-gray-200"
                      >
                        <RefreshCw size={12} /> Reabrir
                      </button>
                    )}
                  </div>
                </div>
              ))}
            </div>
          </div>
        </div>
      )}

      {viewingSeason && (
        <PastSeasonModal season={viewingSeason} onClose={() => setViewingSeason(null)} />
      )}
    </div>
  );
}

/* ---------------------------------------------------------
   APP PRINCIPAL
--------------------------------------------------------- */

const TABS = [
  { id: "registro", label: "Registro", icon: CalendarDays },
  { id: "clasificacion", label: "Clasificación", icon: Trophy },
  { id: "creador", label: "Crear partido", icon: Shuffle },
  { id: "jugadores", label: "Jugadores", icon: Users },
];

export default function App() {
  const [players, setPlayers] = useState([]);
  const [matches, setMatches] = useState([]);
  const [seasonLabel, setSeasonLabel] = useState(defaultSeasonLabel());
  const [seasonHistory, setSeasonHistory] = useState([]);
  const [activeTab, setActiveTab] = useState("registro");
  const [loaded, setLoaded] = useState(false);

  useEffect(() => {
    try {
      const raw = localStorage.getItem("futbol-data");
      if (raw) {
        const parsed = JSON.parse(raw);
        setPlayers(parsed.players || []);
        setMatches(parsed.matches || []);
        setSeasonLabel(parsed.seasonLabel || defaultSeasonLabel());
        setSeasonHistory(parsed.seasonHistory || []);
      }
    } catch (e) {
      // sin datos previos todavía
    } finally {
      setLoaded(true);
    }
  }, []);

  useEffect(() => {
    if (!loaded) return;
    try {
      localStorage.setItem(
        "futbol-data",
        JSON.stringify({ players, matches, seasonLabel, seasonHistory })
      );
    } catch (e) {
      // guardado best-effort (p. ej. modo privado sin cuota disponible)
    }
  }, [players, matches, seasonLabel, seasonHistory, loaded]);

  function endSeason(newLabel) {
    setSeasonHistory((prev) => [
      { id: uid(), label: seasonLabel, endedAt: todayISO(), matches, playersSnapshot: players },
      ...prev,
    ]);
    setMatches([]);
    setSeasonLabel(newLabel || nextSeasonLabel(seasonLabel));
  }

  function reopenSeason(seasonId) {
    const archived = seasonHistory.find((s) => s.id === seasonId);
    if (!archived) return;
    setSeasonHistory((prev) => {
      const withoutReopened = prev.filter((s) => s.id !== seasonId);
      // La temporada activa que se estaba jugando se guarda en el histórico
      // (si tenía partidos) para no perder nada al reabrir la anterior.
      if (matches.length > 0) {
        return [
          { id: uid(), label: seasonLabel, endedAt: todayISO(), matches, playersSnapshot: players },
          ...withoutReopened,
        ];
      }
      return withoutReopened;
    });
    setMatches(archived.matches);
    setSeasonLabel(archived.label);
  }

  const playersById = useMemo(() => {
    const m = {};
    players.forEach((p) => (m[p.id] = p));
    return m;
  }, [players]);

  const standings = useMemo(() => computeStandings(players, matches), [players, matches]);

  return (
    <div className="fa-root min-h-screen" style={{ backgroundColor: "#F7F3EA" }}>

      <div className="fa-turf px-5 pt-7 pb-14">
        <div className="max-w-3xl mx-auto flex items-center justify-between flex-wrap gap-3">
          <div>
            <p className="fa-display text-2xl md:text-3xl font-bold" style={{ color: "#F7F3EA" }}>
              Fútbol con los colegas
            </p>
            <p className="text-sm mt-1" style={{ color: "#B7C9BE" }}>
              Partidos, clasificación y equipos equilibrados para el grupo.
            </p>
          </div>
          <div className="flex gap-2">
            <button
              onClick={() => exportExcel(players, matches, standings)}
              className="flex items-center gap-1.5 text-xs font-semibold px-3 py-2 rounded-lg"
              style={{ backgroundColor: "#F7F3EA", color: "#163C2C" }}
            >
              <FileSpreadsheet size={14} /> Excel
            </button>
            <button
              onClick={() => exportStandingsImage(standings)}
              className="flex items-center gap-1.5 text-xs font-semibold px-3 py-2 rounded-lg border"
              style={{ borderColor: "#F7F3EA55", color: "#F7F3EA" }}
            >
              <ImageIcon size={14} /> Imagen
            </button>
          </div>
        </div>
      </div>

      <SeasonBar
        seasonLabel={seasonLabel}
        setSeasonLabel={setSeasonLabel}
        seasonHistory={seasonHistory}
        matchCount={matches.length}
        onEndSeason={endSeason}
        onReopenSeason={reopenSeason}
      />

      <div className="max-w-3xl mx-auto px-5 mt-3">
        <div className="flex gap-1 mb-6">
          {TABS.map((t) => {
            const Icon = t.icon;
            const active = activeTab === t.id;
            return (
              <button
                key={t.id}
                onClick={() => setActiveTab(t.id)}
                className="fa-tab flex-1 flex flex-col items-center gap-1 py-3 px-2 text-xs font-semibold"
                style={{
                  backgroundColor: active ? "#FFFFFF" : "#EFEAE0",
                  color: active ? "#163C2C" : "#8A9089",
                  boxShadow: active ? "0 2px 10px rgba(0,0,0,0.08)" : "none",
                }}
              >
                <Icon size={17} />
                {t.label}
              </button>
            );
          })}
        </div>

        <div className="pb-16">
          {activeTab === "registro" && (
            <RegistroTab
              players={players}
              matches={matches}
              playersById={playersById}
              setMatches={setMatches}
              goToPlayers={() => setActiveTab("jugadores")}
            />
          )}
          {activeTab === "clasificacion" && (
            <ClasificacionTab
              standings={standings}
              matches={matches}
              players={players}
              playersById={playersById}
              hasPlayers={players.length > 0}
              goToPlayers={() => setActiveTab("jugadores")}
            />
          )}
          {activeTab === "creador" && (
            <CreadorTab
              players={players}
              standings={standings}
              onSaveMatch={(m) => {
                setMatches((prev) => [...prev, m]);
                setActiveTab("registro");
              }}
              goToPlayers={() => setActiveTab("jugadores")}
            />
          )}
          {activeTab === "jugadores" && (
            <JugadoresTab
              players={players}
              matches={matches}
              playersById={playersById}
              standings={standings}
              setPlayers={setPlayers}
            />
          )}
        </div>
      </div>
    </div>
  );
}
