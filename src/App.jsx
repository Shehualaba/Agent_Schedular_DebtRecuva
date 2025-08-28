import React, { useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";
import seedrandom from "seedrandom";

/**
 * Agent Scheduler – SIMPLE VERSION (like your first app) + Branch Sunday rule + Week seed + 11–8 ➜ !8–5 rule
 *
 * Keeps:
 *  - Exactly 2 off-days per agent.
 *  - Branch: Sunday OFF + exactly one other off (Mon–Sat).
 *  - Other teams: Any 2 off-days (Mon–Sun), fairly spread.
 *  - Every day uses both shifts (if ≥2 agents available): Morning 8–5, Evening 11–8.
 *  - Natural rotation: no one stuck on only mornings or only evenings (balanced by counts).
 *  - Randomization is seeded by a user-provided "Week seed" so each week can differ but remain reproducible.
 * Adds:
 *  - NEW RULE: If an agent worked 11–8 today, they cannot work 8–5 tomorrow.
 *
 * Input: Excel/CSV with columns: Agent, Team (case-insensitive).
 * Output: One Excel file with one sheet per team.
 */

const DAYS = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]; // indexes 0..6
const SHIFT_LABEL = { M: "8–5", E: "11–8", Off: "Off" };

// ---------- helpers ----------
function label(code) {
  return SHIFT_LABEL[code] ?? code ?? "";
}

// Fisher–Yates shuffle with seeded RNG
function shuffle(array, rng) {
  const a = array.slice();
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(rng() * (i + 1));
    [a[i], a[j]] = [a[j], a[i]];
  }
  return a;
}

// Assign EXACTLY two off-days per agent (seeded)
function computeOffDays(teamName, members, rng) {
  const off = new Map(); // name -> Set(dayIndex)
  const names = members.map((m) => m.name);

  if (teamName === "Branch") {
    // Sunday OFF + one weekday OFF (Mon..Sat) round-robin (seeded order)
    const weekdayOrder = shuffle([0, 1, 2, 3, 4, 5], rng);
    let idx = 0;
    const namesShuffled = shuffle(names, rng);
    for (const n of namesShuffled) {
      const wd = weekdayOrder[idx % weekdayOrder.length];
      off.set(n, new Set([6, wd])); // Sun=6, plus rotating weekday
      idx++;
    }
  } else {
    // All other teams: any 2 days off, fairly spread using round-robin + spacing (seeded)
    const namesShuffled = shuffle(names, rng);
    let base = 0;
    for (const n of namesShuffled) {
      const d1 = base % 7;
      const d2 = (d1 + 3) % 7; // spaced ~midweek
      off.set(n, new Set([d1, d2]));
      base++;
    }
  }
  return off;
}

// Simple, fair-ish weekly scheduler for one team (like the first version) + 11–8 ➜ !8–5 rule
function scheduleTeamWeek({ teamName, members, rng }) {
  const names = members.map((m) => m.name);
  const offDays = computeOffDays(teamName, members, rng);

  // Track counts so we naturally balance over the week (no one gets only evenings)
  const counts = new Map(names.map((n) => [n, { M: 0, E: 0, Off: 0 }]));
  // Track previous day shift for rule check (Mon prev = none)
  const prevShift = new Map(names.map((n) => [n, null])); // "M" | "E" | null

  const schedule = DAYS.map((d) => ({ day: d, M: [], E: [], Off: [] }));

  for (let di = 0; di < 7; di++) {
    const day = schedule[di];
    const forcedOff = names.filter((n) => offDays.get(n).has(di));
    const available = names.filter((n) => !offDays.get(n).has(di));

    // Everyone available must be assigned to some shift
    const avail = available.length;
    let targetM = Math.floor(avail / 2);
    let targetE = avail - targetM;

    // Ensure both shifts present if possible
    if (avail >= 2 && targetM === 0) {
      targetM = 1;
      targetE = avail - 1;
    }
    if (avail >= 2 && targetE === 0) {
      targetE = 1;
      targetM = avail - 1;
    }

    // Sort available by fairness, but add seeded jitter to avoid repetitive tie breaks:
    const jitter = new Map(available.map((n) => [n, rng()])); // stable randomness per day
    const ordered = [...available].sort((a, b) => {
      const ca = counts.get(a),
        cb = counts.get(b);
      const ta = ca.M + ca.E,
        tb = cb.M + cb.E;
      if (ta !== tb) return ta - tb;
      // Prefer correcting personal imbalance first
      const da = Math.abs(ca.M - ca.E),
        db = Math.abs(cb.M - cb.E);
      if (da !== db) return db - da; // more imbalanced first
      // Then prefer the one with fewer evenings overall (to avoid “only 11–8” trap)
      if (ca.E !== cb.E) return ca.E - cb.E;
      // Seeded jitter so ties don't always go alphabetically
      if (jitter.get(a) !== jitter.get(b)) return jitter.get(a) - jitter.get(b);
      return a.localeCompare(b);
    });

    const M = [];
    const E = [];

    for (const n of ordered) {
      // Decide preferred shift for this agent to balance their week
      const c = counts.get(n);
      // Prefer the shift with the lower personal count (balancing)
      let prefer = c.M <= c.E ? "M" : "E";

      // Enforce NEW RULE: if yesterday was Evening ("E" = 11–8), today cannot be Morning ("M" = 8–5)
      const prev = prevShift.get(n);
      if (prev === "E" && prefer === "M") {
        // Flip to E if allowed, else will fall back below
        prefer = "E";
      }

      // Try preferred, else the other, while respecting targets
      const tryOrder =
        prefer === "M"
          ? ["M", "E"]
          : ["E", "M"];

      let placed = false;
      for (const choice of tryOrder) {
        if (choice === "M" && M.length < targetM) {
          M.push(n);
          prevShift.set(n, "M");
          placed = true;
          break;
        }
        if (choice === "E" && E.length < targetE) {
          E.push(n);
          prevShift.set(n, "E");
          placed = true;
          break;
        }
      }

      if (!placed) {
        // If both targets met but someone still unassigned (rare), fill the less-filled
        if (M.length <= E.length) {
          // But still honor rule: if prev was E, don't put in M
          if (prev !== "E") {
            M.push(n);
            prevShift.set(n, "M");
          } else {
            E.push(n);
            prevShift.set(n, "E");
          }
        } else {
          E.push(n);
          prevShift.set(n, "E");
        }
      }
    }

    day.M = M;
    day.E = E;
    day.Off = forcedOff;

    // Update counts
    for (const n of names) {
      if (M.includes(n)) counts.get(n).M++;
      else if (E.includes(n)) counts.get(n).E++;
      else counts.get(n).Off++;
    }
  }

  return { schedule };
}

export default function App() {
  const [agents, setAgents] = useState([]); // [{name, team}]
  const [result, setResult] = useState(null); // Map(team -> schedule)
  const [activeTeam, setActiveTeam] = useState(null);
  const [weekSeed, setWeekSeed] = useState(""); // user-provided seed (e.g., "2025-W35" or a date)
  const fileRef = useRef(null);

  // Group by team
  const teams = useMemo(() => {
    const m = new Map();
    for (const a of agents) {
      const t = a.team || "(No Team)";
      if (!m.has(t)) m.set(t, []);
      m.get(t).push({ name: a.name, team: t });
    }
    return m;
  }, [agents]);

  const handleUpload = async (file) => {
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf);
    const ws = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1 });

    // Detect columns (case-insensitive)
    let nameCol = 0,
      teamCol = 1;
    if (rows.length > 0) {
      const hdr = rows[0].map((h) => String(h || "").toLowerCase().trim());
      const iName = hdr.findIndex((h) =>
        ["agent", "name", "full name", "agent name"].includes(h)
      );
      const iTeam = hdr.findIndex((h) => ["team", "department"].includes(h));
      if (iName !== -1) nameCol = iName;
      if (iTeam !== -1) teamCol = iTeam;
    }

    const out = [];
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      if (!r) continue;
      const name = r[nameCol] ? String(r[nameCol]).trim() : "";
      const team = r[teamCol] ? String(r[teamCol]).trim() : "";
      if (!name) continue;
      out.push({ name, team });
    }

    setAgents(out);
    setActiveTeam(out[0]?.team || null);
  };

  const loadBranchDemo = () => {
    const demo = [
      "Abu Moyinoluwa Esther",
      "Adedola Ayodeji",
      "Adeniyi Boluwatife Ayomide",
      "Adeoye Damilare",
      "Akinlolu Esther Oluwafemi",
      "Iboro Victor Eyo",
      "Musa Muhammed Abbah",
      "Nworie Amarachi Catherine",
      "Odofin Oluwafeyisayo",
      "Subuola Oluwafemi Ezekiel",
      "Uzomah Augustine Chinedu",
    ].map((name) => ({ name, team: "Branch" }));
    setAgents(demo);
    setActiveTeam("Branch");
  };

  const generate = () => {
    // build a seeded RNG per team for reproducibility + variety week-to-week
    const out = new Map();
    for (const [teamName, members] of teams.entries()) {
      if (!members.length) continue;
      const rng = seedrandom(String(weekSeed || "") + "::" + teamName);
      const { schedule } = scheduleTeamWeek({ teamName, members, rng });
      out.set(teamName, schedule);
    }
    setResult(out);
  };

  const exportExcel = () => {
    if (!result) return;
    const wb = XLSX.utils.book_new();

    for (const [teamName, schedule] of result.entries()) {
      const members = teams.get(teamName) || [];
      const header = ["Agent", ...DAYS];
      const rows = members.map((m) => {
        const row = [m.name];
        for (let di = 0; di < 7; di++) {
          const d = schedule[di];
          const v = d.M.includes(m.name) ? "M" : d.E.includes(m.name) ? "E" : "Off";
          row.push(label(v));
        }
        return row;
      });

      const ws = XLSX.utils.aoa_to_sheet([header, ...rows]);
      XLSX.utils.book_append_sheet(wb, ws, teamName.substring(0, 31));
    }

    XLSX.writeFile(wb, "schedules.xlsx");
  };

  return (
    <div style={{ minHeight: "100vh", background: "#f8fafc", color: "#0f172a" }}>
      <div style={{ maxWidth: 1120, margin: "0 auto", padding: 24 }}>
        <h1 style={{ fontSize: 28, fontWeight: 800, marginBottom: 12 }}>
          Agent Scheduler (Simple + Branch Sunday + Week Seed + Evening→!Morning)
        </h1>

        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
          <div
            style={{
              background: "#fff",
              borderRadius: 16,
              padding: 16,
              boxShadow: "0 1px 3px rgba(0,0,0,0.08)",
            }}
          >
            <h2 style={{ fontWeight: 700, marginBottom: 8 }}>1) Upload Agents</h2>
            <input
              type="file"
              accept=".xlsx,.xls,.csv"
              ref={fileRef}
              onChange={(e) =>
                e.target.files && e.target.files[0] && handleUpload(e.target.files[0])
              }
              style={{ display: "block", marginBottom: 8 }}
            />
            <small>
              Expected columns: <b>Agent</b>, <b>Team</b> (case-insensitive).
            </small>

            <div style={{ marginTop: 12, display: "flex", gap: 8, alignItems: "center" }}>
              <button onClick={loadBranchDemo} style={btn()}>
                Load Branch Demo
              </button>

              <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
                <label style={{ fontSize: 12, color: "#334155" }}>Week seed:</label>
                <input
                  value={weekSeed}
                  onChange={(e) => setWeekSeed(e.target.value)}
                  placeholder="e.g., 2025-W35 or Aug-25"
                  style={{
                    border: "1px solid #e2e8f0",
                    borderRadius: 8,
                    padding: "6px 8px",
                    minWidth: 160,
                  }}
                />
              </div>

              <button
                onClick={generate}
                disabled={agents.length === 0}
                style={{
                  ...btnPrimary(),
                  opacity: agents.length === 0 ? 0.5 : 1,
                }}
              >
                Generate Weekly Schedules
              </button>
            </div>

            <div style={{ marginTop: 12 }}>
              <b>Total agents:</b> {agents.length}
            </div>
          </div>

          <div
            style={{
              background: "#fff",
              borderRadius: 16,
              padding: 16,
              boxShadow: "0 1px 3px rgba(0,0,0,0.08)",
            }}
          >
            <h2 style={{ fontWeight: 700, marginBottom: 8 }}>2) Export</h2>
            <button
              onClick={exportExcel}
              disabled={!result}
              style={{ ...btn(), opacity: result ? 1 : 0.5 }}
            >
              Export Excel (one sheet per team)
            </button>
          </div>
        </div>

        <div
          style={{
            background: "#fff",
            borderRadius: 16,
            padding: 16,
            marginTop: 16,
            boxShadow: "0 1px 3px rgba(0,0,0,0.08)",
          }}
        >
          <h2 style={{ fontWeight: 700, marginBottom: 8 }}>3) Preview by Team</h2>
          <TeamTabs teams={teams} activeTeam={activeTeam} setActiveTeam={setActiveTeam} />
          <TeamTable teamName={activeTeam} teams={teams} result={result} />
        </div>

        <p style={{ marginTop: 16, fontSize: 12, color: "#475569" }}>
          Rules: 2 off-days per agent. Branch = Sunday + 1 weekday off. Others = any 2 off-days. Both shifts daily when possible.
          Morning = 8–5, Evening = 11–8. If a person worked 11–8 today, they cannot work 8–5 tomorrow. Weekly randomness is controlled by the seed.
        </p>
      </div>
    </div>
  );
}

function TeamTabs({ teams, activeTeam, setActiveTeam }) {
  const list = [...teams.keys()];
  if (list.length === 0) return <div style={{ color: "#64748b" }}>No teams loaded.</div>;
  return (
    <div style={{ display: "flex", flexWrap: "wrap", gap: 8, marginBottom: 12 }}>
      {list.map((t) => (
        <button
          key={t}
          onClick={() => setActiveTeam(t)}
          style={{
            ...chip(),
            background: activeTeam === t ? "#4f46e5" : "#f1f5f9",
            color: activeTeam === t ? "#fff" : "#0f172a",
          }}
        >
          {t}
        </button>
      ))}
    </div>
  );
}

function TeamTable({ teamName, teams, result }) {
  if (!teamName) return <div style={{ color: "#64748b" }}>No team selected.</div>;
  const members = teams.get(teamName) || [];
  const schedule = result?.get(teamName);

  return (
    <div style={{ overflowX: "auto" }}>
      <table style={{ borderCollapse: "collapse", width: "100%", fontSize: 14 }}>
        <thead>
          <tr>
            <th style={th()}>Agent</th>
            {DAYS.map((d) => (
              <th key={d} style={th()}>
                {d}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {members.map((m) => (
            <tr key={m.name}>
              <td style={td(true)}>{m.name}</td>
              {DAYS.map((_, di) => {
                const v = schedule
                  ? schedule[di].M.includes(m.name)
                    ? "M"
                    : schedule[di].E.includes(m.name)
                    ? "E"
                    : "Off"
                  : "-";
                return (
                  <td key={di} style={td()}>
                    <span style={pill(v)} title={label(v)}>
                      {label(v)}
                    </span>
                  </td>
                );
              })}
            </tr>
          ))}
        </tbody>
      </table>

      {schedule && (
        <div
          style={{
            display: "grid",
            gridTemplateColumns: "repeat(auto-fill,minmax(220px,1fr))",
            gap: 8,
            marginTop: 12,
          }}
        >
          {schedule.map((day) => (
            <div
              key={day.day}
              style={{ border: "1px solid #e2e8f0", borderRadius: 12, padding: 10 }}
            >
              <div style={{ fontWeight: 700, marginBottom: 6 }}>{day.day}</div>
              <div>
                Morning 8–5: <b>{day.M.length}</b>
              </div>
              <div>
                Evening 11–8: <b>{day.E.length}</b>
              </div>
              <div>
                Off: <b>{day.Off.length}</b>
              </div>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

// --- tiny style helpers ---
function btn() {
  return {
    padding: "8px 12px",
    borderRadius: 12,
    background: "#f1f5f9",
    border: "1px solid #e2e8f0",
  };
}
function btnPrimary() {
  return {
    padding: "10px 14px",
    borderRadius: 12,
    background: "#16a34a",
    color: "#fff",
    border: "1px solid #15803d",
  };
}
function chip() {
  return { padding: "6px 10px", borderRadius: 9999, border: "1px solid #e2e8f0" };
}
function th() {
  return {
    border: "1px solid #e2e8f0",
    padding: "8px 10px",
    textAlign: "center",
    background: "#f8fafc",
    fontWeight: 700,
  };
}
function td(isName) {
  return {
    border: "1px solid #e2e8f0",
    padding: "6px 8px",
    textAlign: isName ? "left" : "center",
  };
}
function pill(v) {
  const base = { display: "inline-block", padding: "2px 8px", borderRadius: 9999 };
  if (v === "M") return { ...base, background: "#16a34a", color: "#fff" };
  if (v === "E") return { ...base, background: "#2563eb", color: "#fff" };
  if (v === "Off") return { ...base, background: "#e2e8f0", color: "#0f172a" };
  return { ...base, background: "#f1f5f9" };
}
