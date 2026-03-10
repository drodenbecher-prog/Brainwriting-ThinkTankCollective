import { useState, useEffect, useRef } from "react";
import * as XLSX from "xlsx";

// ─── FIREBASE ────────────────────────────────────────────────────────
const FIREBASE_URL =
  "https://brainwriting-b4903-default-rtdb.europe-west1.firebasedatabase.app";
const SECRET = "brainwriteTTC";

function keyToPath(k: string) {
  if (k.startsWith("sess:")) return `${SECRET}/sessions/${k.slice(5)}`;
  if (k.startsWith("ans:")) return `${SECRET}/answers/${k.slice(4)}`;
  return k;
}

const S = {
  async get(k: string) {
    try {
      const res = await fetch(`${FIREBASE_URL}/${keyToPath(k)}.json`);
      if (!res.ok) return null;
      return await res.json();
    } catch (e) {
      console.error("FB get:", e);
      return null;
    }
  },
  async set(k: string, v: any) {
    try {
      await fetch(`${FIREBASE_URL}/${keyToPath(k)}.json`, {
        method: "PUT",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(v),
      });
    } catch (e) {
      console.error("FB set:", e);
    }
  },
  async del(k: string) {
    try {
      await fetch(`${FIREBASE_URL}/${keyToPath(k)}.json`, { method: "DELETE" });
    } catch (e) {
      console.error("FB del:", e);
    }
  },
  async list() {
    try {
      const res = await fetch(
        `${FIREBASE_URL}/${SECRET}/sessions.json?shallow=true`
      );
      if (!res.ok) return [];
      const data = await res.json();
      return data ? Object.keys(data).map((k: string) => `sess:${k}`) : [];
    } catch {
      return [];
    }
  },
};

const normalizeArr = (data) => {
  if (!data) return [];
  if (Array.isArray(data)) return data.filter(Boolean);
  return Object.values(data).filter(Boolean);
};
const normalizeSession = (sess) => {
  if (!sess) return null;
  return {
    ...sess,
    rounds: normalizeArr(sess.rounds),
    participants: normalizeArr(sess.participants),
  };
};

// ─── HELPERS ─────────────────────────────────────────────────────────
const uid = () => Math.random().toString(36).slice(2, 10);
const randomCode = () => Math.random().toString(36).slice(2, 8).toUpperCase();

const msRemaining = (sess) => {
  if (!sess?.rounds?.length) return 0;
  const total = (sess.rounds[sess.roundIndex]?.seconds ?? 20) * 1000;
  if (sess.roundState === "running")
    return Math.max(
      0,
      total - (sess.elapsed || 0) * 1000 - (Date.now() - sess.startedAt)
    );
  if (sess.roundState === "paused")
    return Math.max(0, total - (sess.elapsed || 0) * 1000);
  if (sess.roundState === "done") return 0;
  return total;
};

const formatTime = (ms) => {
  const s = Math.max(0, Math.ceil(ms / 1000));
  const m = Math.floor(s / 60),
    sec = s % 60;
  if (m === 0) return `${sec}s`;
  return sec === 0 ? `${m}m` : `${m}m ${String(sec).padStart(2, "0")}s`;
};
const formatSec = (s) => {
  const m = Math.floor(s / 60),
    sec = s % 60;
  if (m === 0) return `${s}s`;
  return sec === 0 ? `${m} min` : `${m}m ${sec}s`;
};

const getBuildSource = (sess, answers, myId) => {
  if (!sess || sess.roundIndex === 0) return null;
  const prevIndex = sess.roundIndex - 1;
  const prev = answers.filter((a) => Number(a.roundIndex) === prevIndex);
  if (prev.length === 0) return null;
  const sorted = [...(sess.participants || [])].sort(
    (a, b) => a.joinedAt - b.joinedAt
  );
  const myPos = sorted.findIndex((p) => p.id === myId);
  if (myPos === -1) return null;
  const srcId = sorted[(myPos - 1 + sorted.length) % sorted.length]?.id;
  return prev.find((a) => String(a.participantId) === String(srcId)) || null;
};

// ─── DEMO SESSIES ─────────────────────────────────────────────────────
const DEMO_SESSIONS = [
  {
    title: "Productinnovatie Demo",
    rounds: [
      {
        question:
          "Welk nieuw product of dienst zou jouw organisatie kunnen lanceren om klanten beter te helpen?",
        type: "free",
        hint: "",
        seconds: 20,
      },
      {
        question:
          "Bouw voort op het idee van je collega en maak het concreter.",
        type: "build",
        hint: "",
        seconds: 20,
      },
      {
        question:
          "Bekijk het idee vanuit het perspectief van een sceptische klant.",
        type: "perspective",
        hint: "Stel je voor: je bent een klant die dit product nog nooit heeft gebruikt.",
        seconds: 20,
      },
    ],
  },
  {
    title: "Teamverbetering Demo",
    rounds: [
      {
        question:
          "Wat is de grootste belemmering voor effectief samenwerken in ons team?",
        type: "free",
        hint: "",
        seconds: 20,
      },
      {
        question:
          "Bouw voort op de belemmering van je collega: welke oplossing zie jij?",
        type: "build",
        hint: "",
        seconds: 20,
      },
    ],
  },
  {
    title: "Klantbeleving Demo",
    rounds: [
      {
        question:
          "Op welk moment in de klantreis laten we de meeste kansen liggen?",
        type: "free",
        hint: "",
        seconds: 20,
      },
      {
        question:
          "Bedenk een onverwachte manier om de klantbeleving te verbeteren.",
        type: "perspective",
        hint: "Denk als een klant die voor de eerste keer contact heeft met ons.",
        seconds: 20,
      },
      {
        question: "Bouw voort op het idee van je collega.",
        type: "build",
        hint: "",
        seconds: 20,
      },
    ],
  },
];

// ─── KLEUREN ─────────────────────────────────────────────────────────
const C = {
  bg: "#1a3adb",
  surface: "#162faa",
  card: "#162faa",
  border: "#2a4de0",
  input: "#0f2299",
  yellow: "#f5d000",
  neonblue: "#00cfff",
  red: "#e8442a",
  pink: "#f06fa0",
  green: "#3dbe3d",
  text: "#ffffff",
  muted: "#a0b4f8",
};

const TC = { free: C.yellow, build: C.pink, perspective: C.green };
const TI = { free: "◆", build: "⊕", perspective: "◎" };
const TL = {
  free: "Vrij antwoord",
  build: "Voortbouwen op ander",
  perspective: "Ander perspectief",
};

const TIME_OPTS = [
  { l: "15s", v: 15 },
  { l: "20s", v: 20 },
  { l: "30s", v: 30 },
  { l: "45s", v: 45 },
  { l: "1m", v: 60 },
  { l: "90s", v: 90 },
  { l: "2m", v: 120 },
  { l: "3m", v: 180 },
  { l: "5m", v: 300 },
];

// ─── UI COMPONENTEN ───────────────────────────────────────────────────
function Btn({
  children,
  onClick,
  color = C.yellow,
  disabled = false,
  full = false,
  ghost = false,
  size = "md",
}) {
  const [hov, setHov] = useState(false);
  const pad =
    size === "sm" ? "6px 13px" : size === "lg" ? "14px 32px" : "9px 18px";
  const fs = size === "sm" ? 11 : size === "lg" ? 15 : 13;
  return (
    <button
      onClick={onClick}
      disabled={disabled}
      onMouseEnter={() => setHov(true)}
      onMouseLeave={() => setHov(false)}
      style={{
        width: full ? "100%" : "auto",
        padding: pad,
        fontSize: fs,
        fontFamily: "'Montserrat',sans-serif",
        fontWeight: 700,
        borderRadius: 8,
        border: `2px solid ${color}`,
        background: ghost ? "transparent" : hov ? color : color + "33",
        color: ghost ? (hov ? C.surface : color) : hov ? C.surface : color,
        opacity: disabled ? 0.4 : 1,
        cursor: disabled ? "not-allowed" : "pointer",
        transition: "all .15s",
        boxShadow: hov ? `0 0 14px ${color}60` : "none",
      }}
    >
      {children}
    </button>
  );
}

function HeroCard({ label, sub, color, icon, onClick, neon = false }) {
  const [hov, setHov] = useState(false);
  return (
    <button
      onClick={onClick}
      onMouseEnter={() => setHov(true)}
      onMouseLeave={() => setHov(false)}
      style={{
        background: hov ? color + "28" : C.card,
        border: `2px solid ${hov ? color : C.border}`,
        borderRadius: 16,
        padding: "28px 32px",
        textAlign: "left",
        color: C.text,
        minWidth: 190,
        cursor: "pointer",
        transition: "all .18s",
        transform: hov ? "translateY(-4px)" : "none",
        boxShadow: hov
          ? neon
            ? `0 0 24px ${color}90, 0 16px 40px ${color}50`
            : `0 16px 40px ${color}40`
          : "none",
        fontFamily: "'Montserrat',sans-serif",
      }}
    >
      <div
        style={{
          fontSize: 32,
          color,
          marginBottom: 12,
          textShadow: hov && neon ? `0 0 16px ${color}` : "none",
        }}
      >
        {icon}
      </div>
      <div style={{ fontWeight: 700, fontSize: 15 }}>{label}</div>
      <div
        style={{ color: C.muted, fontSize: 12, marginTop: 4, fontWeight: 500 }}
      >
        {sub}
      </div>
    </button>
  );
}

function Card({ children, style = {} }) {
  return (
    <div
      style={{
        background: C.card,
        border: `1.5px solid ${C.border}`,
        borderRadius: 14,
        padding: 20,
        ...style,
      }}
    >
      {children}
    </div>
  );
}

function Badge({ color, children }) {
  return (
    <span
      style={{
        display: "inline-flex",
        alignItems: "center",
        gap: 4,
        padding: "4px 12px",
        borderRadius: 100,
        background: color + "25",
        color,
        border: `1px solid ${color}50`,
        fontSize: 11,
        fontWeight: 700,
        letterSpacing: 0.8,
        textTransform: "uppercase",
        fontFamily: "'Montserrat',sans-serif",
      }}
    >
      {children}
    </span>
  );
}

function ProgressBar({ current, total }) {
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
      <span
        style={{
          fontSize: 12,
          color: C.muted,
          whiteSpace: "nowrap",
          fontFamily: "'Montserrat',sans-serif",
          fontWeight: 600,
        }}
      >
        {current + 1} / {total}
      </span>
      <div
        style={{
          flex: 1,
          height: 4,
          background: C.surface,
          borderRadius: 2,
          border: `1px solid ${C.border}`,
        }}
      >
        <div
          style={{
            height: "100%",
            width: `${((current + 1) / total) * 100}%`,
            background: `linear-gradient(90deg,${C.neonblue},${C.yellow})`,
            borderRadius: 2,
            transition: "width .4s",
          }}
        />
      </div>
    </div>
  );
}

function InputField({
  label,
  value,
  onChange,
  placeholder,
  multiline = false,
  rows = 3,
  mono = false,
}) {
  const base = {
    width: "100%",
    padding: "10px 14px",
    background: C.input,
    border: `1.5px solid ${C.border}`,
    borderRadius: 8,
    color: "#ffffff",
    fontSize: 14,
    fontFamily: mono ? "monospace" : "'Montserrat',sans-serif",
    marginTop: 6,
    outline: "none",
    boxSizing: "border-box",
    display: "block",
    fontWeight: 500,
  };
  return (
    <div style={{ marginBottom: 16 }}>
      {label && (
        <label
          style={{
            fontSize: 11,
            color: C.muted,
            textTransform: "uppercase",
            letterSpacing: 1.5,
            fontFamily: "'Montserrat',sans-serif",
            fontWeight: 700,
          }}
        >
          {label}
        </label>
      )}
      {multiline ? (
        <textarea
          rows={rows}
          spellCheck={false}
          style={{ ...base, resize: "vertical" }}
          value={value}
          onChange={onChange}
          placeholder={placeholder}
        />
      ) : (
        <input
          style={base}
          value={value}
          onChange={onChange}
          placeholder={placeholder}
        />
      )}
    </div>
  );
}

function Spinner({ color = C.yellow }) {
  return (
    <div
      style={{
        width: 40,
        height: 40,
        borderRadius: "50%",
        border: `3px solid ${color}`,
        borderTopColor: "transparent",
        animation: "spin 1s linear infinite",
        margin: "0 auto 24px",
      }}
    />
  );
}

function Clock({ sess }) {
  const [ms, setMs] = useState(() => msRemaining(sess));
  useEffect(() => {
    setMs(msRemaining(sess));
    if (sess?.roundState !== "running") return;
    const id = setInterval(() => setMs(msRemaining(sess)), 200);
    return () => clearInterval(id);
  }, [sess?.roundState, sess?.startedAt, sess?.elapsed, sess?.roundIndex]);

  const total = (sess?.rounds?.[sess?.roundIndex]?.seconds ?? 20) * 1000;
  const pct = total > 0 ? Math.min(1, 1 - ms / total) : 0;
  const low = ms < 10000 && ms > 0 && sess?.roundState === "running";
  const col = low ? C.red : C.yellow;
  const LBL = {
    running: "Loopt",
    paused: "Gepauzeerd",
    done: "Afgerond",
    waiting: "Wacht op start",
  };

  return (
    <div>
      <div
        style={{
          fontFamily: "'Montserrat',sans-serif",
          fontSize: 52,
          fontWeight: 800,
          color: col,
          lineHeight: 1,
          transition: "color .3s",
          animation: low ? "pulse 1s ease infinite" : "none",
          textShadow: `0 0 30px ${col}50`,
        }}
      >
        {formatTime(ms)}
      </div>
      <div
        style={{
          height: 5,
          background: C.surface,
          borderRadius: 3,
          marginTop: 10,
          overflow: "hidden",
          border: `1px solid ${C.border}`,
        }}
      >
        <div
          style={{
            height: "100%",
            width: `${pct * 100}%`,
            background: `linear-gradient(90deg,${C.neonblue},${C.yellow})`,
            borderRadius: 3,
            transition: "width .25s linear",
          }}
        />
      </div>
      <div
        style={{
          fontSize: 10,
          color: C.muted,
          marginTop: 5,
          textTransform: "uppercase",
          letterSpacing: 1.5,
          fontFamily: "'Montserrat',sans-serif",
          fontWeight: 600,
        }}
      >
        {LBL[sess?.roundState] ?? "—"}
      </div>
    </div>
  );
}

// ─── EXCEL EXPORT ─────────────────────────────────────────────────────
function downloadExcel(sess, answers) {
  const rows = [];
  sess.rounds.forEach((r, i) => {
    const ra = answers.filter((a) => a.roundIndex === i);
    (ra.length > 0 ? ra : [null]).forEach((a) => {
      rows.push({
        Sessie: sess.title,
        Code: sess.code,
        Ronde: i + 1,
        Type: TL[r.type],
        Vraag: r.question,
        Perspectief: r.hint || "",
        Tijdslimiet: formatSec(r.seconds),
        Deelnemer: a?.participantName ?? "(geen antwoord)",
        Antwoord: a?.answer ?? "",
        Tijdstip: a ? new Date(a.timestamp).toLocaleString("nl-NL") : "",
      });
    });
  });
  const ws = XLSX.utils.json_to_sheet(rows);
  ws["!cols"] = [16, 10, 7, 20, 40, 25, 12, 15, 50, 20].map((w) => ({
    wch: w,
  }));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Antwoorden");
  XLSX.writeFile(wb, `BrainWrite_${sess.title.replace(/\s+/g, "_")}.xlsx`);
}

// ─── LANDING ─────────────────────────────────────────────────────────
function Landing({ goFacilitator, goJoin, goAdmin, goResume }) {
  return (
    <div
      style={{
        minHeight: "100vh",
        display: "flex",
        flexDirection: "column",
        alignItems: "center",
        justifyContent: "center",
        padding: 24,
        textAlign: "center",
        background: `radial-gradient(ellipse 70% 60% at 70% 20%,${C.neonblue}18,transparent),
                  radial-gradient(ellipse 60% 50% at 20% 80%,${C.pink}15,transparent),${C.bg}`,
      }}
    >
      <div style={{ maxWidth: 480, width: "100%" }}>
        <div
          style={{
            display: "inline-block",
            padding: "4px 16px",
            borderRadius: 100,
            background: C.yellow + "20",
            border: `1px solid ${C.yellow}50`,
            fontSize: 10,
            color: C.yellow,
            letterSpacing: 5,
            textTransform: "uppercase",
            marginBottom: 22,
            fontWeight: 700,
            fontFamily: "'Montserrat',sans-serif",
          }}
        >
          Creatief denken in groepen
        </div>
        <h1
          style={{
            fontFamily: "'Montserrat',sans-serif",
            fontSize: "clamp(48px,9vw,88px)",
            fontWeight: 800,
            lineHeight: 0.9,
            color: C.text,
            marginBottom: 20,
            letterSpacing: -2,
          }}
        >
          Brain
          <span
            style={{ color: C.yellow, textShadow: `0 0 40px ${C.yellow}50` }}
          >
            Write
          </span>
        </h1>
        <p
          style={{
            color: C.muted,
            fontSize: 15,
            lineHeight: 1.7,
            marginBottom: 40,
            fontFamily: "'Montserrat',sans-serif",
            fontWeight: 500,
          }}
        >
          Gestructureerde ideeënsessies voor teams.
          <br />
          Faciliteer rondes, bouw voort op elkaars input.
        </p>

        {/* ── Twee grote knoppen — altijd even groot ── */}
        {/* ── Twee grote knoppen — naast elkaar, altijd even groot ── */}
        <div
          style={{
            display: "flex",
            flexDirection: "row",
            gap: 14,
            marginBottom: 16,
            width: "100%",
            alignItems: "stretch",
          }}
        >
          <button
            onClick={goFacilitator}
            style={{
              flex: 1,
              padding: "28px 20px",
              background: C.card,
              border: `2px solid ${C.border}`,
              borderRadius: 16,
              textAlign: "left",
              color: C.text,
              cursor: "pointer",
              fontFamily: "'Montserrat',sans-serif",
              transition: "all .18s",
            }}
            onMouseEnter={(e) => {
              e.currentTarget.style.borderColor = C.neonblue;
              e.currentTarget.style.background = C.neonblue + "22";
              e.currentTarget.style.boxShadow = `0 0 24px ${C.neonblue}60`;
              e.currentTarget.style.transform = "translateY(-4px)";
            }}
            onMouseLeave={(e) => {
              e.currentTarget.style.borderColor = C.border;
              e.currentTarget.style.background = C.card;
              e.currentTarget.style.boxShadow = "none";
              e.currentTarget.style.transform = "none";
            }}
          >
            <div style={{ fontSize: 28, color: C.neonblue, marginBottom: 10 }}>
              ⊞
            </div>
            <div style={{ fontWeight: 700, fontSize: 16, marginBottom: 4 }}>
              Sessie voorbereiden
            </div>
            <div style={{ color: C.muted, fontSize: 12, fontWeight: 500 }}>
              Maak een nieuwe sessie aan
            </div>
          </button>

          <button
            onClick={goJoin}
            style={{
              flex: 1,
              padding: "28px 20px",
              background: C.card,
              border: `2px solid ${C.border}`,
              borderRadius: 16,
              textAlign: "left",
              color: C.text,
              cursor: "pointer",
              fontFamily: "'Montserrat',sans-serif",
              transition: "all .18s",
            }}
            onMouseEnter={(e) => {
              e.currentTarget.style.borderColor = C.pink;
              e.currentTarget.style.background = C.pink + "22";
              e.currentTarget.style.boxShadow = `0 0 24px ${C.pink}60`;
              e.currentTarget.style.transform = "translateY(-4px)";
            }}
            onMouseLeave={(e) => {
              e.currentTarget.style.borderColor = C.border;
              e.currentTarget.style.background = C.card;
              e.currentTarget.style.boxShadow = "none";
              e.currentTarget.style.transform = "none";
            }}
          >
            <div style={{ fontSize: 28, color: C.pink, marginBottom: 10 }}>
              →
            </div>
            <div style={{ fontWeight: 700, fontSize: 16, marginBottom: 4 }}>
              Deelnemen
            </div>
            <div style={{ color: C.muted, fontSize: 12, fontWeight: 500 }}>
              Ik heb een sessiecode
            </div>
          </button>
        </div>

        {/* ── Sessie hervatten ── */}
        <button
          onClick={goResume}
          style={{
            width: "100%",
            background: C.yellow + "15",
            border: `1.5px solid ${C.yellow}40`,
            borderRadius: 12,
            padding: "14px 24px",
            cursor: "pointer",
            color: C.yellow,
            fontSize: 13,
            fontWeight: 700,
            marginBottom: 20,
            fontFamily: "'Montserrat',sans-serif",
            transition: "all .18s",
          }}
          onMouseEnter={(e) => {
            e.currentTarget.style.background = C.yellow + "28";
            e.currentTarget.style.borderColor = C.yellow;
          }}
          onMouseLeave={(e) => {
            e.currentTarget.style.background = C.yellow + "15";
            e.currentTarget.style.borderColor = C.yellow + "40";
          }}
        >
          🔑 Eerder aangemaakte sessie hervatten
        </button>

        {/* ── Admin ── */}
        <button
          onClick={goAdmin}
          style={{
            background: "none",
            border: "none",
            color: C.muted,
            cursor: "pointer",
            fontSize: 12,
            fontFamily: "'Montserrat',sans-serif",
            fontWeight: 600,
            opacity: 0.5,
            transition: "opacity .2s",
          }}
          onMouseEnter={(e) => (e.currentTarget.style.opacity = 1)}
          onMouseLeave={(e) => (e.currentTarget.style.opacity = 0.5)}
        >
          ⚙ Admin
        </button>
      </div>
    </div>
  );
}

// ─── ADMIN: SESSIE BEWERKEN ───────────────────────────────────────────
function AdminEdit({
  sess: initSess,
  onBack,
  onSaved,
  backLabel = "← Terug naar sessie",
}) {
  const mkR = () => ({
    id: uid(),
    question: "",
    type: "free",
    hint: "",
    seconds: 20,
  });
  const [sess, setSess] = useState(initSess);
  const [busy, setBusy] = useState(false);
  const [saved, setSaved] = useState(false);

  const updRound = (id, k, v) =>
    setSess((s) => ({
      ...s,
      rounds: s.rounds.map((r) => (r.id === id ? { ...r, [k]: v } : r)),
    }));
  const addRound = () =>
    setSess((s) => ({ ...s, rounds: [...s.rounds, mkR()] }));
  const remRound = (id) =>
    setSess((s) => ({ ...s, rounds: s.rounds.filter((r) => r.id !== id) }));

  const save = async () => {
    setBusy(true);
    await S.set(`sess:${sess.code}`, sess);
    setBusy(false);
    setSaved(true);
    setTimeout(() => {
      setSaved(false);
      onSaved(sess);
    }, 900);
  };

  return (
    <div style={{ maxWidth: 700, margin: "0 auto", padding: "44px 24px 80px" }}>
      <button
        onClick={onBack}
        style={{
          background: "none",
          border: "none",
          color: C.muted,
          cursor: "pointer",
          fontSize: 13,
          fontFamily: "'Montserrat',sans-serif",
          fontWeight: 600,
          marginBottom: 32,
        }}
      >
        {backLabel}
      </button>
      <h2
        style={{
          fontFamily: "'Montserrat',sans-serif",
          fontSize: 28,
          fontWeight: 800,
          marginBottom: 4,
          color: C.text,
        }}
      >
        Sessie bewerken
      </h2>
      <p
        style={{
          color: C.muted,
          fontSize: 13,
          marginBottom: 28,
          fontFamily: "'Montserrat',sans-serif",
        }}
      >
        Code: <strong style={{ color: C.yellow }}>{sess.code}</strong>
      </p>

      <InputField
        label="Sessienaam"
        value={sess.title}
        onChange={(e) => setSess((s) => ({ ...s, title: e.target.value }))}
      />

      <div style={{ marginTop: 16 }}>
        <div
          style={{
            display: "flex",
            justifyContent: "space-between",
            alignItems: "center",
            marginBottom: 14,
          }}
        >
          <div
            style={{
              fontSize: 11,
              color: C.muted,
              textTransform: "uppercase",
              letterSpacing: 1.5,
              fontFamily: "'Montserrat',sans-serif",
              fontWeight: 700,
            }}
          >
            Rondes ({sess.rounds.length})
          </div>
          <Btn size="sm" color={C.pink} onClick={addRound}>
            + Ronde toevoegen
          </Btn>
        </div>

        {sess.rounds.map((r, i) => (
          <Card
            key={r.id}
            style={{ marginBottom: 12, borderColor: TC[r.type] + "60" }}
          >
            <div
              style={{
                display: "flex",
                justifyContent: "space-between",
                alignItems: "center",
                marginBottom: 12,
              }}
            >
              <Badge color={TC[r.type]}>
                {TI[r.type]} Ronde {i + 1}
              </Badge>
              {sess.rounds.length > 1 && (
                <button
                  onClick={() => remRound(r.id)}
                  style={{
                    background: "none",
                    border: "none",
                    color: C.muted,
                    cursor: "pointer",
                    fontSize: 12,
                    fontFamily: "'Montserrat',sans-serif",
                  }}
                >
                  ✕ Verwijder
                </button>
              )}
            </div>

            <div
              style={{
                display: "flex",
                gap: 6,
                marginBottom: 12,
                flexWrap: "wrap",
              }}
            >
              {["free", "build", "perspective"].map((k) => (
                <button
                  key={k}
                  onClick={() => updRound(r.id, "type", k)}
                  style={{
                    padding: "3px 10px",
                    borderRadius: 100,
                    cursor: "pointer",
                    border: `1.5px solid ${r.type === k ? TC[k] : C.border}`,
                    background: r.type === k ? TC[k] + "25" : "transparent",
                    color: r.type === k ? TC[k] : C.muted,
                    fontSize: 11,
                    fontFamily: "'Montserrat',sans-serif",
                    fontWeight: 600,
                    transition: "all .12s",
                  }}
                >
                  {TI[k]} {TL[k]}
                </button>
              ))}
            </div>

            <InputField
              label="Vraag"
              multiline
              rows={2}
              value={r.question}
              onChange={(e) => updRound(r.id, "question", e.target.value)}
              placeholder={
                r.type === "build"
                  ? "Welk onderwerp bouwen deelnemers op voort?"
                  : r.type === "perspective"
                  ? "Wat is de kernvraag?"
                  : "Wat wil je weten?"
              }
            />

            {r.type === "perspective" && (
              <InputField
                label="Perspectief-instructie"
                value={r.hint}
                onChange={(e) => updRound(r.id, "hint", e.target.value)}
                placeholder="Bijv: Beantwoord dit als klant"
              />
            )}

            <div>
              <div
                style={{
                  fontSize: 11,
                  color: C.muted,
                  textTransform: "uppercase",
                  letterSpacing: 1.5,
                  marginBottom: 8,
                  fontFamily: "'Montserrat',sans-serif",
                  fontWeight: 700,
                }}
              >
                Tijdslimiet
              </div>
              <div
                style={{
                  display: "flex",
                  gap: 5,
                  flexWrap: "wrap",
                  marginBottom: 8,
                }}
              >
                {TIME_OPTS.map((o) => {
                  const sel = r.seconds === o.v;
                  return (
                    <button
                      key={o.v}
                      onClick={() => updRound(r.id, "seconds", o.v)}
                      style={{
                        padding: "4px 10px",
                        borderRadius: 6,
                        cursor: "pointer",
                        border: `1.5px solid ${sel ? C.yellow : C.border}`,
                        background: sel ? C.yellow + "25" : "transparent",
                        color: sel ? C.yellow : C.muted,
                        fontSize: 11,
                        fontFamily: "'Montserrat',sans-serif",
                        fontWeight: 600,
                      }}
                    >
                      {o.l}
                    </button>
                  );
                })}
              </div>
              <div
                style={{
                  display: "flex",
                  alignItems: "center",
                  gap: 8,
                  flexWrap: "wrap",
                }}
              >
                <span
                  style={{
                    fontSize: 12,
                    color: C.muted,
                    fontFamily: "'Montserrat',sans-serif",
                  }}
                >
                  Of typ seconden:
                </span>
                <input
                  type="number"
                  min={5}
                  max={300}
                  value={r.seconds}
                  onChange={(e) =>
                    updRound(
                      r.id,
                      "seconds",
                      Math.min(300, Math.max(5, parseInt(e.target.value) || 5))
                    )
                  }
                  style={{
                    width: 64,
                    padding: "4px 8px",
                    background: C.input,
                    border: `1.5px solid ${C.border}`,
                    borderRadius: 6,
                    color: "#ffffff",
                    fontSize: 12,
                    textAlign: "center",
                    fontFamily: "'Montserrat',sans-serif",
                    outline: "none",
                  }}
                />
                <span
                  style={{
                    fontSize: 12,
                    color: C.yellow,
                    fontWeight: 700,
                    fontFamily: "'Montserrat',sans-serif",
                  }}
                >
                  = {formatSec(r.seconds)}
                </span>
              </div>
            </div>
          </Card>
        ))}
      </div>

      <div style={{ marginTop: 24 }}>
        <Btn
          size="lg"
          full
          color={saved ? C.green : C.yellow}
          disabled={busy}
          onClick={save}
        >
          {saved
            ? "✓ Opgeslagen!"
            : busy
            ? "Opslaan…"
            : "Wijzigingen opslaan →"}
        </Btn>
      </div>
    </div>
  );
}

// ─── ADMIN PANEL ──────────────────────────────────────────────────────
function Admin({ onBack, onOpenSession }) {
  const [sessions, setSessions] = useState([]);
  const [loading, setLoading] = useState(true);
  const [creating, setCreating] = useState(false);
  const [editSess, setEditSess] = useState(null);
  const [confirm, setConfirm] = useState(null);
  const [showTrash, setShowTrash] = useState(false);
  const [loggedIn, setLoggedIn] = useState(false);
  const [loginUser, setLoginUser] = useState("");
  const [loginPass, setLoginPass] = useState("");
  const [loginErr, setLoginErr] = useState("");

  const loadSessions = async () => {
    setLoading(true);
    const keys = await S.list();
    const all = await Promise.all(keys.map((k) => S.get(k)));
    setSessions(
      all
        .filter(Boolean)
        .map(normalizeSession)
        .sort((a, b) => (b.createdAt || 0) - (a.createdAt || 0))
    );
    setLoading(false);
  };

  useEffect(() => {
    if (loggedIn) loadSessions();
  }, [loggedIn]);

  const handleLogin = () => {
    if (loginUser === "TTCDiego" && loginPass === "TTC2026") {
      setLoggedIn(true);
      setLoginErr("");
    } else {
      setLoginErr("Gebruikersnaam of wachtwoord onjuist.");
    }
  };

  if (!loggedIn)
    return (
      <div
        style={{
          minHeight: "100vh",
          display: "flex",
          alignItems: "center",
          justifyContent: "center",
          padding: 24,
          background: `radial-gradient(ellipse 60% 50% at 50% 50%,${C.yellow}12,transparent),${C.bg}`,
        }}
      >
        <div style={{ width: "100%", maxWidth: 380 }}>
          <button
            onClick={onBack}
            style={{
              background: "none",
              border: "none",
              color: C.muted,
              cursor: "pointer",
              fontSize: 13,
              fontFamily: "'Montserrat',sans-serif",
              fontWeight: 600,
              marginBottom: 36,
            }}
          >
            ← Terug
          </button>
          <div style={{ fontSize: 42, marginBottom: 16, textAlign: "center" }}>
            ⚙
          </div>
          <h2
            style={{
              fontFamily: "'Montserrat',sans-serif",
              fontSize: 28,
              fontWeight: 800,
              marginBottom: 6,
              color: C.text,
              textAlign: "center",
            }}
          >
            Admin login
          </h2>
          <p
            style={{
              color: C.muted,
              fontSize: 13,
              marginBottom: 28,
              fontFamily: "'Montserrat',sans-serif",
              textAlign: "center",
            }}
          >
            Alleen voor beheerders.
          </p>
          <InputField
            label="Gebruikersnaam"
            value={loginUser}
            onChange={(e) => setLoginUser(e.target.value)}
            placeholder="Gebruikersnaam"
          />
          <InputField
            label="Wachtwoord"
            value={loginPass}
            onChange={(e) => setLoginPass(e.target.value)}
            placeholder="Wachtwoord"
          />
          {loginErr && (
            <div
              style={{
                background: C.red + "20",
                border: `1px solid ${C.red}50`,
                borderRadius: 8,
                padding: "10px 14px",
                marginBottom: 14,
              }}
            >
              <p
                style={{
                  color: C.red,
                  fontSize: 13,
                  fontWeight: 700,
                  fontFamily: "'Montserrat',sans-serif",
                }}
              >
                {loginErr}
              </p>
            </div>
          )}
          <Btn size="lg" full color={C.yellow} onClick={handleLogin}>
            Inloggen →
          </Btn>
        </div>
      </div>
    );

  if (editSess)
    return (
      <AdminEdit
        sess={editSess}
        onBack={() => setEditSess(null)}
        onSaved={() => {
          setEditSess(null);
          loadSessions();
        }}
      />
    );

  const createDemo = async (template) => {
    setCreating(true);
    const sess = {
      code: randomCode(),
      title: template.title,
      status: "lobby",
      rounds: template.rounds.map((r) => ({ ...r, id: uid() })),
      roundIndex: 0,
      roundState: "waiting",
      startedAt: null,
      elapsed: 0,
      participants: [],
      createdAt: Date.now(),
      isDemo: true,
    };
    await S.set(`sess:${sess.code}`, sess);
    await S.set(`ans:${sess.code}`, []);
    await loadSessions();
    setCreating(false);
  };

  const deleteSession = async (code) => {
    const raw = await S.get(`sess:${code}`);
    const sess = normalizeSession(raw);
    if (!sess) return;
    const deleted = { ...sess, deletedAt: Date.now(), status: "deleted" };
    await S.set(`sess:${code}`, deleted);
    setConfirm(null);
    await loadSessions();
  };

  const restoreSession = async (sess) => {
    const restored = { ...sess, status: "lobby", deletedAt: null };
    await S.set(`sess:${sess.code}`, restored);
    await loadSessions();
  };

  const deleteForever = async (code) => {
    await S.del(`sess:${code}`);
    await S.del(`ans:${code}`);
    await loadSessions();
  };

  const restartSession = async (sess) => {
    const fresh = {
      ...sess,
      status: "lobby",
      roundIndex: 0,
      roundState: "waiting",
      startedAt: null,
      elapsed: 0,
      participants: [],
    };
    await S.set(`sess:${sess.code}`, fresh);
    await S.set(`ans:${sess.code}`, []);
    await loadSessions();
  };

  const downloadAnswers = async (sess) => {
    const raw = await S.get(`ans:${sess.code}`);
    downloadExcel(sess, normalizeArr(raw));
  };

  const STATUS_COLOR = { lobby: C.yellow, active: C.green, finished: C.muted };
  const STATUS_LBL = { lobby: "Lobby", active: "Actief", finished: "Afgerond" };

  const activeSessions = sessions.filter((s) => s.status !== "deleted");
  const deletedSessions = sessions.filter((s) => s.status === "deleted");

  return (
    <div style={{ maxWidth: 900, margin: "0 auto", padding: "44px 24px 80px" }}>
      <div
        style={{
          display: "flex",
          justifyContent: "space-between",
          alignItems: "center",
          marginBottom: 32,
        }}
      >
        <button
          onClick={onBack}
          style={{
            background: "none",
            border: "none",
            color: C.muted,
            cursor: "pointer",
            fontSize: 13,
            fontFamily: "'Montserrat',sans-serif",
            fontWeight: 600,
          }}
        >
          ← Terug
        </button>
        <Btn size="sm" ghost color={C.muted} onClick={() => setLoggedIn(false)}>
          Uitloggen
        </Btn>
      </div>

      <h2
        style={{
          fontFamily: "'Montserrat',sans-serif",
          fontSize: 32,
          fontWeight: 800,
          marginBottom: 6,
          color: C.text,
        }}
      >
        Admin — Sessies
      </h2>
      <p
        style={{
          color: C.muted,
          fontSize: 14,
          marginBottom: 36,
          fontFamily: "'Montserrat',sans-serif",
        }}
      >
        Beheer sessies, bewerk vragen, of maak een demo aan.
      </p>

      {/* ── DEMO AANMAKEN ── */}
      <Card style={{ marginBottom: 28 }}>
        <div
          style={{
            fontSize: 11,
            color: C.muted,
            textTransform: "uppercase",
            letterSpacing: 1.5,
            marginBottom: 14,
            fontFamily: "'Montserrat',sans-serif",
            fontWeight: 700,
          }}
        >
          ✦ Demo sessies aanmaken
        </div>
        <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
          {DEMO_SESSIONS.map((d) => (
            <Btn
              key={d.title}
              size="sm"
              color={C.neonblue}
              disabled={creating}
              onClick={() => createDemo(d)}
            >
              + {d.title}
            </Btn>
          ))}
        </div>
      </Card>

      {/* ── TOGGLE ACTIEF / PRULLENBAK ── */}
      <div
        style={{ display: "flex", gap: 10, marginBottom: 20, flexWrap: "wrap" }}
      >
        <Btn
          size="sm"
          color={!showTrash ? C.yellow : C.muted}
          ghost={showTrash}
          onClick={() => setShowTrash(false)}
        >
          📋 Actieve sessies ({activeSessions.length})
        </Btn>
        <Btn
          size="sm"
          color={showTrash ? C.red : C.muted}
          ghost={!showTrash}
          onClick={() => setShowTrash(true)}
        >
          🗑 Prullenbak ({deletedSessions.length})
        </Btn>
        <Btn size="sm" ghost color={C.muted} onClick={loadSessions}>
          ↻ Verversen
        </Btn>
      </div>

      {loading ? (
        <div style={{ textAlign: "center", padding: 40 }}>
          <Spinner />
        </div>
      ) : !showTrash ? (
        // ── ACTIEVE SESSIES ──
        activeSessions.length === 0 ? (
          <Card>
            <div
              style={{
                color: C.muted,
                textAlign: "center",
                padding: "24px 0",
                fontFamily: "'Montserrat',sans-serif",
              }}
            >
              Nog geen sessies gevonden.
            </div>
          </Card>
        ) : (
          <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
            {activeSessions.map((s) => (
              <Card
                key={s.code}
                style={{
                  borderColor:
                    s.status === "active" ? C.green + "60" : C.border,
                }}
              >
                {confirm === s.code ? (
                  <div
                    style={{
                      display: "flex",
                      alignItems: "center",
                      justifyContent: "space-between",
                      flexWrap: "wrap",
                      gap: 10,
                    }}
                  >
                    <span
                      style={{
                        color: C.red,
                        fontWeight: 700,
                        fontSize: 14,
                        fontFamily: "'Montserrat',sans-serif",
                      }}
                    >
                      "{s.title}" naar prullenbak?
                    </span>
                    <div style={{ display: "flex", gap: 8 }}>
                      <Btn
                        size="sm"
                        color={C.red}
                        onClick={() => deleteSession(s.code)}
                      >
                        Ja, verwijder
                      </Btn>
                      <Btn
                        size="sm"
                        ghost
                        color={C.muted}
                        onClick={() => setConfirm(null)}
                      >
                        Annuleer
                      </Btn>
                    </div>
                  </div>
                ) : (
                  <>
                    <div style={{ marginBottom: 12 }}>
                      <div
                        style={{
                          display: "flex",
                          alignItems: "center",
                          gap: 8,
                          marginBottom: 5,
                          flexWrap: "wrap",
                        }}
                      >
                        <span
                          style={{
                            fontWeight: 700,
                            fontSize: 16,
                            fontFamily: "'Montserrat',sans-serif",
                            color: C.text,
                          }}
                        >
                          {s.title}
                        </span>
                        {s.isDemo && <Badge color={C.pink}>Demo</Badge>}
                        <Badge color={STATUS_COLOR[s.status] || C.muted}>
                          {STATUS_LBL[s.status] || s.status}
                        </Badge>
                      </div>
                      <div
                        style={{
                          fontSize: 12,
                          color: C.muted,
                          fontFamily: "'Montserrat',sans-serif",
                        }}
                      >
                        Code:{" "}
                        <strong style={{ color: C.yellow }}>{s.code}</strong>
                        {" · "}
                        {s.rounds?.length} rondes
                        {" · "}
                        {s.participants?.length || 0} deelnemers
                        {s.createdAt &&
                          " · " +
                            new Date(s.createdAt).toLocaleDateString("nl-NL")}
                      </div>
                    </div>
                    <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                      <Btn
                        size="sm"
                        color={C.yellow}
                        onClick={() => onOpenSession(s)}
                      >
                        Openen →
                      </Btn>
                      <Btn
                        size="sm"
                        color={C.neonblue}
                        onClick={() => setEditSess(s)}
                      >
                        ✏ Bewerken
                      </Btn>
                      {s.status === "finished" && (
                        <>
                          <Btn
                            size="sm"
                            color={C.green}
                            onClick={() => restartSession(s)}
                          >
                            ↺ Opnieuw starten
                          </Btn>
                          <Btn
                            size="sm"
                            color={C.pink}
                            onClick={() => downloadAnswers(s)}
                          >
                            📥 Download Excel
                          </Btn>
                        </>
                      )}
                      <Btn
                        size="sm"
                        ghost
                        color={C.red}
                        onClick={() => setConfirm(s.code)}
                      >
                        🗑 Verwijder
                      </Btn>
                    </div>
                  </>
                )}
              </Card>
            ))}
          </div>
        )
      ) : // ── PRULLENBAK ──
      deletedSessions.length === 0 ? (
        <Card>
          <div
            style={{
              color: C.muted,
              textAlign: "center",
              padding: "24px 0",
              fontFamily: "'Montserrat',sans-serif",
            }}
          >
            Prullenbak is leeg.
          </div>
        </Card>
      ) : (
        <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
          {deletedSessions.map((s) => (
            <Card
              key={s.code}
              style={{ borderColor: C.red + "40", opacity: 0.85 }}
            >
              <div style={{ marginBottom: 12 }}>
                <div
                  style={{
                    display: "flex",
                    alignItems: "center",
                    gap: 8,
                    marginBottom: 5,
                    flexWrap: "wrap",
                  }}
                >
                  <span
                    style={{
                      fontWeight: 700,
                      fontSize: 16,
                      fontFamily: "'Montserrat',sans-serif",
                      color: C.muted,
                    }}
                  >
                    {s.title}
                  </span>
                  {s.isDemo && <Badge color={C.pink}>Demo</Badge>}
                  <Badge color={C.red}>Verwijderd</Badge>
                </div>
                <div
                  style={{
                    fontSize: 12,
                    color: C.muted,
                    fontFamily: "'Montserrat',sans-serif",
                  }}
                >
                  Code: <strong style={{ color: C.yellow }}>{s.code}</strong>
                  {" · "}
                  {s.rounds?.length} rondes
                  {s.deletedAt &&
                    " · Verwijderd op " +
                      new Date(s.deletedAt).toLocaleDateString("nl-NL")}
                </div>
              </div>
              <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                <Btn
                  size="sm"
                  color={C.green}
                  onClick={() => restoreSession(s)}
                >
                  ↺ Terugzetten
                </Btn>
                <Btn
                  size="sm"
                  color={C.pink}
                  onClick={() => downloadAnswers(s)}
                >
                  📥 Download Excel
                </Btn>
                <Btn
                  size="sm"
                  ghost
                  color={C.red}
                  onClick={() => deleteForever(s.code)}
                >
                  ✕ Definitief verwijderen
                </Btn>
              </div>
            </Card>
          ))}
        </div>
      )}
    </div>
  );
}

// ─── RONDE KAART (setup) ──────────────────────────────────────────────
function RoundCard({ round, index, total, onUpdate, onRemove }) {
  return (
    <Card style={{ marginBottom: 12, borderColor: TC[round.type] + "60" }}>
      <div
        style={{
          display: "flex",
          justifyContent: "space-between",
          alignItems: "center",
          marginBottom: 12,
        }}
      >
        <span
          style={{
            color: TC[round.type],
            fontWeight: 700,
            fontSize: 13,
            fontFamily: "'Montserrat',sans-serif",
          }}
        >
          {TI[round.type]} Ronde {index + 1}
        </span>
        {total > 1 && (
          <button
            onClick={() => onRemove(round.id)}
            style={{
              background: "none",
              border: "none",
              color: C.muted,
              cursor: "pointer",
              fontSize: 12,
              fontFamily: "'Montserrat',sans-serif",
            }}
          >
            ✕ Verwijder
          </button>
        )}
      </div>
      <div
        style={{ display: "flex", gap: 6, marginBottom: 14, flexWrap: "wrap" }}
      >
        {["free", "build", "perspective"].map((k) => (
          <button
            key={k}
            onClick={() => onUpdate(round.id, "type", k)}
            style={{
              padding: "4px 12px",
              borderRadius: 100,
              cursor: "pointer",
              border: `1.5px solid ${round.type === k ? TC[k] : C.border}`,
              background: round.type === k ? TC[k] + "25" : "transparent",
              color: round.type === k ? TC[k] : C.muted,
              fontSize: 12,
              fontFamily: "'Montserrat',sans-serif",
              fontWeight: 600,
              transition: "all .12s",
            }}
          >
            {TI[k]} {TL[k]}
          </button>
        ))}
      </div>
      <InputField
        label="Vraag"
        multiline
        rows={2}
        value={round.question}
        onChange={(e) => onUpdate(round.id, "question", e.target.value)}
        placeholder={
          round.type === "build"
            ? "Welk onderwerp bouwen deelnemers op voort?"
            : round.type === "perspective"
            ? "Wat is de kernvraag?"
            : "Wat wil je weten?"
        }
      />
      {round.type === "perspective" && (
        <InputField
          label="Perspectief-instructie"
          value={round.hint}
          onChange={(e) => onUpdate(round.id, "hint", e.target.value)}
          placeholder="Bijv: Beantwoord dit als klant"
        />
      )}
      <div>
        <div
          style={{
            fontSize: 11,
            color: C.muted,
            textTransform: "uppercase",
            letterSpacing: 1.5,
            marginBottom: 8,
            fontFamily: "'Montserrat',sans-serif",
            fontWeight: 700,
          }}
        >
          Tijdslimiet
        </div>
        <div
          style={{ display: "flex", gap: 5, flexWrap: "wrap", marginBottom: 8 }}
        >
          {TIME_OPTS.map((o) => {
            const sel = round.seconds === o.v;
            return (
              <button
                key={o.v}
                onClick={() => onUpdate(round.id, "seconds", o.v)}
                style={{
                  padding: "4px 10px",
                  borderRadius: 6,
                  cursor: "pointer",
                  border: `1.5px solid ${sel ? C.yellow : C.border}`,
                  background: sel ? C.yellow + "25" : "transparent",
                  color: sel ? C.yellow : C.muted,
                  fontSize: 11,
                  fontFamily: "'Montserrat',sans-serif",
                  fontWeight: 600,
                  transition: "all .12s",
                }}
              >
                {o.l}
              </button>
            );
          })}
        </div>
        <div
          style={{
            display: "flex",
            alignItems: "center",
            gap: 8,
            flexWrap: "wrap",
          }}
        >
          <span
            style={{
              fontSize: 12,
              color: C.muted,
              fontFamily: "'Montserrat',sans-serif",
            }}
          >
            Of typ seconden (5–300):
          </span>
          <input
            type="number"
            min={5}
            max={300}
            value={round.seconds}
            onChange={(e) =>
              onUpdate(
                round.id,
                "seconds",
                Math.min(300, Math.max(5, parseInt(e.target.value) || 5))
              )
            }
            style={{
              width: 64,
              padding: "4px 8px",
              background: C.input,
              border: `1.5px solid ${C.border}`,
              borderRadius: 6,
              color: "#ffffff",
              fontSize: 12,
              textAlign: "center",
              fontFamily: "'Montserrat',sans-serif",
              outline: "none",
            }}
          />
          <span
            style={{
              fontSize: 12,
              color: C.yellow,
              fontWeight: 700,
              fontFamily: "'Montserrat',sans-serif",
            }}
          >
            = {formatSec(round.seconds)}
          </span>
        </div>
      </div>
    </Card>
  );
}

// ─── FACILITATOR: SETUP ───────────────────────────────────────────────
function FSetup({ onBack, onCreate }) {
  const mkR = () => ({
    id: uid(),
    question: "",
    type: "free",
    hint: "",
    seconds: 20,
  });
  const [title, setTitle] = useState("");
  const [rounds, setRounds] = useState([mkR()]);
  const [err, setErr] = useState("");
  const [busy, setBusy] = useState(false);

  const updRound = (id, k, v) =>
    setRounds((r) => r.map((x) => (x.id === id ? { ...x, [k]: v } : x)));
  const remRound = (id) => setRounds((r) => r.filter((x) => x.id !== id));

  const create = async () => {
    if (!title.trim()) return setErr("Geef je sessie een naam.");
    if (rounds.some((r) => !r.question.trim()))
      return setErr("Elke ronde heeft een vraag nodig.");
    setBusy(true);
    const sess = {
      code: randomCode(),
      title: title.trim(),
      status: "lobby",
      rounds,
      roundIndex: 0,
      roundState: "waiting",
      startedAt: null,
      elapsed: 0,
      participants: [],
      createdAt: Date.now(),
    };
    await S.set(`sess:${sess.code}`, sess);
    await S.set(`ans:${sess.code}`, []);
    setBusy(false);
    onCreate(sess.code, sess);
  };

  return (
    <div style={{ maxWidth: 700, margin: "0 auto", padding: "44px 24px 80px" }}>
      <button
        onClick={onBack}
        style={{
          background: "none",
          border: "none",
          color: C.muted,
          cursor: "pointer",
          fontSize: 13,
          fontFamily: "'Montserrat',sans-serif",
          fontWeight: 600,
          marginBottom: 32,
        }}
      >
        ← Terug
      </button>
      <h2
        style={{
          fontFamily: "'Montserrat',sans-serif",
          fontSize: 34,
          fontWeight: 800,
          marginBottom: 6,
          color: C.text,
        }}
      >
        Sessie aanmaken
      </h2>
      <p
        style={{
          color: C.muted,
          fontSize: 14,
          marginBottom: 36,
          fontFamily: "'Montserrat',sans-serif",
        }}
      >
        Stel rondes in en deel daarna de code met je team.
      </p>
      <InputField
        label="Sessienaam"
        value={title}
        onChange={(e) => setTitle(e.target.value)}
        placeholder="Bijv: Productbrainstorm Q2"
      />
      <div style={{ marginTop: 28 }}>
        <div
          style={{
            display: "flex",
            justifyContent: "space-between",
            alignItems: "center",
            marginBottom: 14,
          }}
        >
          <h3
            style={{
              fontSize: 14,
              fontWeight: 700,
              color: C.text,
              fontFamily: "'Montserrat',sans-serif",
            }}
          >
            Rondes ({rounds.length})
          </h3>
          <Btn
            size="sm"
            color={C.pink}
            onClick={() => setRounds((r) => [...r, mkR()])}
          >
            + Ronde toevoegen
          </Btn>
        </div>
        {rounds.map((r, i) => (
          <RoundCard
            key={r.id}
            round={r}
            index={i}
            total={rounds.length}
            onUpdate={updRound}
            onRemove={remRound}
          />
        ))}
      </div>
      {err && (
        <p
          style={{
            color: C.red,
            fontSize: 13,
            marginTop: 8,
            fontWeight: 700,
            fontFamily: "'Montserrat',sans-serif",
          }}
        >
          {err}
        </p>
      )}
      <div style={{ marginTop: 32 }}>
        <Btn size="lg" full color={C.neonblue} disabled={busy} onClick={create}>
          {busy ? "Aanmaken…" : "Sessie aanmaken →"}
        </Btn>
      </div>
    </div>
  );
}

// ─── FACILITATOR: LOBBY ───────────────────────────────────────────────
function FLobby({ sess, setSess, code, onEnd }) {
  const [copied, setCopied] = useState(false);
  const [editing, setEditing] = useState(false);

  const copy = () => {
    navigator.clipboard.writeText(code).catch(() => {});
    setCopied(true);
    setTimeout(() => setCopied(false), 2000);
  };

  const startSession = async () => {
    const upd = { ...sess, status: "active", roundState: "waiting" };
    await S.set(`sess:${code}`, upd);
    setSess(upd);
  };

  const endSession = async () => {
    const upd = { ...sess, status: "finished", roundState: "done" };
    await S.set(`sess:${code}`, upd);
    setSess(upd);
    onEnd();
  };

  // Inline bewerken via AdminEdit
  if (editing)
    return (
      <AdminEdit
        sess={sess}
        onBack={() => setEditing(false)}
        onSaved={(updated) => {
          setSess(updated);
          setEditing(false);
        }}
      />
    );

  const nPart = sess.participants?.length ?? 0;

  return (
    <div
      style={{
        maxWidth: 620,
        margin: "0 auto",
        padding: "52px 24px",
        textAlign: "center",
      }}
    >
      <div
        style={{
          fontSize: 10,
          color: C.yellow,
          letterSpacing: 4,
          textTransform: "uppercase",
          marginBottom: 16,
          fontWeight: 700,
          fontFamily: "'Montserrat',sans-serif",
        }}
      >
        Sessie gereed
      </div>
      <h2
        style={{
          fontFamily: "'Montserrat',sans-serif",
          fontSize: 28,
          fontWeight: 800,
          marginBottom: 12,
          color: C.text,
        }}
      >
        {sess.title}
      </h2>

      {/* Bewerken knop */}
      <div style={{ marginBottom: 28 }}>
        <Btn
          size="sm"
          ghost
          color={C.neonblue}
          onClick={() => setEditing(true)}
        >
          ✏ Sessie bewerken
        </Btn>
      </div>

      <div
        style={{
          background: `linear-gradient(135deg,${C.surface},${C.input})`,
          border: `2px solid ${C.yellow}50`,
          borderRadius: 18,
          padding: "32px 44px",
          marginBottom: 24,
          display: "inline-block",
          boxShadow: `0 0 60px ${C.yellow}15`,
        }}
      >
        <div
          style={{
            fontSize: 11,
            color: C.muted,
            letterSpacing: 3,
            textTransform: "uppercase",
            marginBottom: 12,
            fontFamily: "'Montserrat',sans-serif",
            fontWeight: 700,
          }}
        >
          Sessiecode — deel dit met je team
        </div>
        <div
          style={{
            fontFamily: "'Montserrat',sans-serif",
            fontSize: 64,
            fontWeight: 800,
            color: C.yellow,
            letterSpacing: 12,
            lineHeight: 1,
            textShadow: `0 0 40px ${C.yellow}50`,
          }}
        >
          {code}
        </div>
        <div style={{ marginTop: 18 }}>
          <Btn size="sm" ghost color={C.yellow} onClick={copy}>
            {copied ? "✓ Gekopieerd!" : "Kopieer code"}
          </Btn>
        </div>
      </div>

      <div
        style={{
          background: C.pink + "18",
          border: `1.5px solid ${C.pink}40`,
          borderRadius: 12,
          padding: "16px 20px",
          fontSize: 13,
          color: C.pink,
          lineHeight: 1.9,
          marginBottom: 28,
          textAlign: "left",
          fontFamily: "'Montserrat',sans-serif",
        }}
      >
        <strong style={{ color: C.text }}>Zo loggen deelnemers in:</strong>
        <br />
        1. Open een <strong>nieuw tabblad</strong>
        <br />
        2. Ga naar jouw app-link
        <br />
        3. Klik op <strong>"Deelnemen"</strong>
        <br />
        4. Voer code <strong style={{ color: C.yellow }}>{code}</strong> in +
        naam
      </div>

      <Card style={{ marginBottom: 24, textAlign: "left" }}>
        <div
          style={{
            fontSize: 11,
            color: C.muted,
            textTransform: "uppercase",
            letterSpacing: 1.5,
            marginBottom: 14,
            fontFamily: "'Montserrat',sans-serif",
            fontWeight: 700,
          }}
        >
          Ingelogde deelnemers ({nPart})
        </div>
        {nPart === 0 ? (
          <div
            style={{
              color: C.muted,
              fontSize: 14,
              padding: "8px 0",
              fontFamily: "'Montserrat',sans-serif",
            }}
          >
            Nog niemand ingelogd. Wachten…
          </div>
        ) : (
          <div
            style={{
              display: "grid",
              gridTemplateColumns: "repeat(auto-fill,minmax(130px,1fr))",
              gap: 8,
            }}
          >
            {sess.participants.map((p) => (
              <div
                key={p.id}
                style={{
                  background: C.green + "20",
                  border: `1.5px solid ${C.green}40`,
                  borderRadius: 8,
                  padding: "8px 12px",
                  fontSize: 14,
                  color: C.green,
                  fontWeight: 700,
                  fontFamily: "'Montserrat',sans-serif",
                }}
              >
                ✓ {p.name}
              </div>
            ))}
          </div>
        )}
      </Card>

      <Btn
        size="lg"
        full
        disabled={nPart === 0}
        color={nPart > 0 ? C.yellow : C.muted}
        onClick={startSession}
      >
        {nPart === 0
          ? "Wachten op deelnemers…"
          : `▶ Sessie starten met ${nPart} deelnemer${nPart !== 1 ? "s" : ""}`}
      </Btn>
      {nPart > 0 && (
        <div style={{ marginTop: 10 }}>
          <Btn full ghost color={C.red} onClick={endSession}>
            ✕ Sessie annuleren
          </Btn>
        </div>
      )}
    </div>
  );
}

// ─── FACILITATOR: LIVE ────────────────────────────────────────────────
function FLive({ sess, setSess, answers, code, onEnd }) {
  const cur = sess.rounds[sess.roundIndex];
  const curAns = answers.filter((a) => a.roundIndex === sess.roundIndex);
  const isLast = sess.roundIndex === sess.rounds.length - 1;
  const save = async (upd) => {
    await S.set(`sess:${code}`, upd);
    setSess(upd);
  };

  const endSessionNow = async () => {
    const upd = { ...sess, status: "finished", roundState: "done" };
    await S.set(`sess:${code}`, upd);
    setSess(upd);
    onEnd();
  };

  return (
    <div style={{ maxWidth: 1100, margin: "0 auto", padding: "28px 20px" }}>
      <div
        style={{
          display: "flex",
          justifyContent: "space-between",
          alignItems: "flex-start",
          marginBottom: 22,
          gap: 16,
          flexWrap: "wrap",
        }}
      >
        <div>
          <div
            style={{
              fontSize: 10,
              color: C.yellow,
              letterSpacing: 3,
              textTransform: "uppercase",
              fontWeight: 700,
              fontFamily: "'Montserrat',sans-serif",
            }}
          >
            Facilitator · Live
          </div>
          <h2
            style={{
              fontFamily: "'Montserrat',sans-serif",
              fontSize: 26,
              fontWeight: 800,
              marginTop: 2,
              color: C.text,
            }}
          >
            {sess.title}
          </h2>
        </div>
        <div
          style={{
            display: "flex",
            alignItems: "center",
            gap: 10,
            flexWrap: "wrap",
          }}
        >
          <Card
            style={{
              padding: "8px 20px",
              textAlign: "center",
              borderColor: C.yellow + "50",
            }}
          >
            <div
              style={{
                fontSize: 9,
                color: C.muted,
                letterSpacing: 2,
                textTransform: "uppercase",
                fontFamily: "'Montserrat',sans-serif",
                fontWeight: 700,
              }}
            >
              Code
            </div>
            <div
              style={{
                fontFamily: "'Montserrat',sans-serif",
                fontSize: 28,
                fontWeight: 800,
                color: C.yellow,
                letterSpacing: 6,
              }}
            >
              {code}
            </div>
          </Card>
          <Btn ghost color={C.red} size="sm" onClick={endSessionNow}>
            ✕ Beëindig sessie
          </Btn>
        </div>
      </div>

      <div style={{ marginBottom: 20 }}>
        <ProgressBar current={sess.roundIndex} total={sess.rounds.length} />
      </div>

      <div
        style={{
          display: "grid",
          gridTemplateColumns: "minmax(250px,290px) 1fr",
          gap: 16,
          alignItems: "start",
        }}
      >
        <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
          <Card>
            <Badge color={TC[cur.type]}>
              {TI[cur.type]} {TL[cur.type]}
            </Badge>
            <p
              style={{
                fontFamily: "'Montserrat',sans-serif",
                fontSize: 16,
                fontWeight: 600,
                lineHeight: 1.5,
                marginTop: 10,
                color: C.text,
              }}
            >
              {cur.question}
            </p>
            {cur.type === "perspective" && cur.hint && (
              <div
                style={{
                  marginTop: 8,
                  padding: "8px 12px",
                  background: C.green + "20",
                  borderRadius: 6,
                  color: C.green,
                  fontSize: 13,
                  border: `1px solid ${C.green}40`,
                  fontFamily: "'Montserrat',sans-serif",
                }}
              >
                ◎ {cur.hint}
              </div>
            )}
            <div
              style={{
                marginTop: 18,
                paddingTop: 16,
                borderTop: `1px solid ${C.border}`,
              }}
            >
              <Clock sess={sess} />
            </div>
            <div
              style={{
                marginTop: 16,
                display: "flex",
                flexDirection: "column",
                gap: 8,
              }}
            >
              {sess.roundState === "waiting" && (
                <Btn
                  full
                  color={C.yellow}
                  onClick={() =>
                    save({
                      ...sess,
                      roundState: "running",
                      startedAt: Date.now(),
                      elapsed: 0,
                    })
                  }
                >
                  ▶ Start ronde {sess.roundIndex + 1}
                </Btn>
              )}
              {sess.roundState === "running" && (
                <>
                  <Btn
                    full
                    ghost
                    color={C.pink}
                    onClick={() =>
                      save({
                        ...sess,
                        roundState: "paused",
                        elapsed:
                          (sess.elapsed || 0) +
                          (Date.now() - sess.startedAt) / 1000,
                      })
                    }
                  >
                    ⏸ Pauzeer
                  </Btn>
                  <Btn
                    full
                    ghost
                    color={C.red}
                    onClick={() => save({ ...sess, roundState: "done" })}
                  >
                    ■ Beëindig ronde
                  </Btn>
                </>
              )}
              {sess.roundState === "paused" && (
                <>
                  <Btn
                    full
                    color={C.yellow}
                    onClick={() =>
                      save({
                        ...sess,
                        roundState: "running",
                        startedAt: Date.now(),
                      })
                    }
                  >
                    ▶ Hervat
                  </Btn>
                  <Btn
                    full
                    ghost
                    color={C.red}
                    onClick={() => save({ ...sess, roundState: "done" })}
                  >
                    ■ Beëindig ronde
                  </Btn>
                </>
              )}
              {sess.roundState === "done" && (
                <>
                  <div
                    style={{
                      textAlign: "center",
                      color: C.green,
                      fontSize: 13,
                      fontWeight: 700,
                      fontFamily: "'Montserrat',sans-serif",
                    }}
                  >
                    ✓ Ronde afgerond
                  </div>
                  <Btn
                    full
                    color={C.yellow}
                    onClick={() => {
                      const n = sess.roundIndex + 1;
                      n >= sess.rounds.length
                        ? save({
                            ...sess,
                            status: "finished",
                            roundState: "done",
                          })
                        : save({
                            ...sess,
                            roundIndex: n,
                            roundState: "waiting",
                            startedAt: null,
                            elapsed: 0,
                          });
                    }}
                  >
                    {isLast ? "Sessie afsluiten →" : "Volgende ronde →"}
                  </Btn>
                </>
              )}
            </div>
          </Card>

          <Card>
            <div
              style={{
                fontSize: 11,
                color: C.muted,
                textTransform: "uppercase",
                letterSpacing: 1.5,
                marginBottom: 10,
                fontFamily: "'Montserrat',sans-serif",
                fontWeight: 700,
              }}
            >
              Deelnemers ({sess.participants.length})
            </div>
            {sess.participants.map((p) => (
              <div
                key={p.id}
                style={{
                  display: "flex",
                  justifyContent: "space-between",
                  padding: "6px 0",
                  borderBottom: `1px solid ${C.border}`,
                }}
              >
                <span
                  style={{
                    fontSize: 14,
                    color: C.text,
                    fontFamily: "'Montserrat',sans-serif",
                  }}
                >
                  {p.name}
                </span>
                <span
                  style={{
                    fontSize: 11,
                    fontWeight: 700,
                    fontFamily: "'Montserrat',sans-serif",
                    color: curAns.some((a) => a.participantId === p.id)
                      ? C.green
                      : C.muted,
                  }}
                >
                  {curAns.some((a) => a.participantId === p.id)
                    ? "✓ ingediend"
                    : "—"}
                </span>
              </div>
            ))}
          </Card>
        </div>

        <div>
          <div
            style={{
              display: "flex",
              justifyContent: "space-between",
              alignItems: "center",
              marginBottom: 10,
            }}
          >
            <span
              style={{
                fontSize: 11,
                color: C.muted,
                textTransform: "uppercase",
                letterSpacing: 1.5,
                fontFamily: "'Montserrat',sans-serif",
                fontWeight: 700,
              }}
            >
              Live antwoorden
            </span>
            <span
              style={{
                fontSize: 13,
                fontWeight: 700,
                fontFamily: "'Montserrat',sans-serif",
                color:
                  curAns.length === sess.participants.length &&
                  sess.participants.length > 0
                    ? C.green
                    : C.muted,
              }}
            >
              {curAns.length} / {sess.participants.length}
            </span>
          </div>
          {curAns.length === 0 ? (
            <Card>
              <div
                style={{
                  color: C.muted,
                  textAlign: "center",
                  padding: "28px 0",
                  fontSize: 14,
                  fontFamily: "'Montserrat',sans-serif",
                }}
              >
                {sess.roundState === "waiting"
                  ? "Start de ronde om antwoorden te ontvangen."
                  : "Wachten op antwoorden…"}
              </div>
            </Card>
          ) : (
            <div
              style={{
                display: "grid",
                gridTemplateColumns: "repeat(auto-fill,minmax(220px,1fr))",
                gap: 10,
              }}
            >
              {curAns.map((a) => (
                <Card
                  key={a.id}
                  style={{
                    borderColor: TC[cur.type] + "60",
                    background: C.input,
                  }}
                >
                  <div
                    style={{
                      fontSize: 11,
                      color: TC[cur.type],
                      marginBottom: 8,
                      fontWeight: 700,
                      fontFamily: "'Montserrat',sans-serif",
                    }}
                  >
                    {a.participantName}
                  </div>
                  <p
                    style={{
                      fontSize: 14,
                      lineHeight: 1.65,
                      color: "#ffffff",
                      fontFamily: "'Montserrat',sans-serif",
                    }}
                  >
                    {a.answer}
                  </p>
                </Card>
              ))}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}

// ─── RESULTATEN ───────────────────────────────────────────────────────
function Results({ sess, answers, onReset }) {
  return (
    <div style={{ maxWidth: 900, margin: "0 auto", padding: "52px 24px" }}>
      <div style={{ textAlign: "center", marginBottom: 48 }}>
        <div style={{ fontSize: 56, marginBottom: 8 }}>🎉</div>
        <h2
          style={{
            fontFamily: "'Montserrat',sans-serif",
            fontSize: 38,
            fontWeight: 800,
            color: C.text,
          }}
        >
          Sessie afgerond
        </h2>
        <p
          style={{
            color: C.muted,
            marginTop: 8,
            fontSize: 15,
            fontFamily: "'Montserrat',sans-serif",
          }}
        >
          {sess.title} · {sess.rounds.length} rondes ·{" "}
          {sess.participants.length} deelnemers
        </p>
        <div
          style={{
            display: "flex",
            gap: 12,
            justifyContent: "center",
            marginTop: 24,
            flexWrap: "wrap",
          }}
        >
          <Btn
            size="lg"
            color={C.yellow}
            onClick={() => downloadExcel(sess, answers)}
          >
            📥 Download Excel
          </Btn>
          <Btn ghost color={C.pink} onClick={onReset}>
            ← Nieuwe sessie
          </Btn>
        </div>
      </div>
      {sess.rounds.map((r, i) => {
        const ra = answers.filter((a) => a.roundIndex === i);
        return (
          <div key={r.id} style={{ marginBottom: 36 }}>
            <div
              style={{
                display: "flex",
                alignItems: "center",
                gap: 10,
                marginBottom: 12,
                flexWrap: "wrap",
              }}
            >
              <Badge color={TC[r.type]}>
                {TI[r.type]} Ronde {i + 1}
              </Badge>
              <span
                style={{
                  color: C.text,
                  fontSize: 15,
                  fontFamily: "'Montserrat',sans-serif",
                  fontWeight: 700,
                }}
              >
                {r.question}
              </span>
              <span
                style={{
                  color: C.muted,
                  fontSize: 12,
                  fontFamily: "'Montserrat',sans-serif",
                }}
              >
                ({formatSec(r.seconds)})
              </span>
            </div>
            {ra.length === 0 ? (
              <p
                style={{
                  color: C.muted,
                  fontSize: 14,
                  fontFamily: "'Montserrat',sans-serif",
                }}
              >
                Geen antwoorden ontvangen.
              </p>
            ) : (
              <div
                style={{
                  display: "grid",
                  gridTemplateColumns: "repeat(auto-fill,minmax(200px,1fr))",
                  gap: 8,
                }}
              >
                {ra.map((a) => (
                  <Card
                    key={a.id}
                    style={{
                      borderColor: TC[r.type] + "50",
                      background: C.input,
                    }}
                  >
                    <div
                      style={{
                        fontSize: 11,
                        color: TC[r.type],
                        marginBottom: 6,
                        fontWeight: 700,
                        fontFamily: "'Montserrat',sans-serif",
                      }}
                    >
                      {a.participantName}
                    </div>
                    <p
                      style={{
                        fontSize: 14,
                        lineHeight: 1.65,
                        color: "#ffffff",
                        fontFamily: "'Montserrat',sans-serif",
                      }}
                    >
                      {a.answer}
                    </p>
                  </Card>
                ))}
              </div>
            )}
          </div>
        );
      })}
    </div>
  );
}

// ─── DEELNEMER: INLOGGEN ──────────────────────────────────────────────
function FResume({ onBack, onFound }) {
  const [code, setCode] = useState("");
  const [err, setErr] = useState("");
  const [busy, setBusy] = useState(false);

  const find = async () => {
    if (!code.trim()) return setErr("Voer je sessiecode in.");
    setBusy(true);
    setErr("");
    const zoekCode = code.toUpperCase().trim();
    const raw = await S.get(`sess:${zoekCode}`);
    const sess = normalizeSession(raw);
    if (!sess) {
      setBusy(false);
      return setErr(`Sessie '${zoekCode}' niet gevonden.`);
    }
    setBusy(false);
    onFound(sess);
  };

  return (
    <div
      style={{
        minHeight: "100vh",
        display: "flex",
        alignItems: "center",
        justifyContent: "center",
        padding: 24,
        background: `radial-gradient(ellipse 60% 50% at 50% 50%,${C.neonblue}15,transparent),${C.bg}`,
      }}
    >
      <div style={{ width: "100%", maxWidth: 440 }}>
        <button
          onClick={onBack}
          style={{
            background: "none",
            border: "none",
            color: C.muted,
            cursor: "pointer",
            fontSize: 13,
            fontFamily: "'Montserrat',sans-serif",
            fontWeight: 600,
            marginBottom: 36,
          }}
        >
          ← Terug
        </button>
        <div style={{ fontSize: 42, marginBottom: 16, textAlign: "center" }}>
          🔑
        </div>
        <h2
          style={{
            fontFamily: "'Montserrat',sans-serif",
            fontSize: 32,
            fontWeight: 800,
            marginBottom: 6,
            color: C.text,
            textAlign: "center",
          }}
        >
          Sessie hervatten
        </h2>
        <p
          style={{
            color: C.muted,
            fontSize: 14,
            marginBottom: 28,
            fontFamily: "'Montserrat',sans-serif",
            textAlign: "center",
          }}
        >
          Voer de code in van je eerder aangemaakte sessie.
        </p>
        <InputField
          label="Jouw sessiecode"
          value={code}
          onChange={(e) => setCode(e.target.value.toUpperCase())}
          placeholder="Bijv: K7X2QP"
          mono
        />
        {err && (
          <div
            style={{
              background: C.red + "20",
              border: `1px solid ${C.red}50`,
              borderRadius: 8,
              padding: "10px 14px",
              marginBottom: 14,
            }}
          >
            <p
              style={{
                color: C.red,
                fontSize: 13,
                fontWeight: 700,
                fontFamily: "'Montserrat',sans-serif",
              }}
            >
              {err}
            </p>
          </div>
        )}
        <Btn size="lg" full color={C.neonblue} disabled={busy} onClick={find}>
          {busy ? "Zoeken…" : "Sessie ophalen →"}
        </Btn>
        <div
          style={{
            marginTop: 20,
            padding: "14px 18px",
            background: C.yellow + "12",
            border: `1px solid ${C.yellow}30`,
            borderRadius: 10,
          }}
        >
          <p
            style={{
              color: C.yellow,
              fontSize: 12,
              fontFamily: "'Montserrat',sans-serif",
              fontWeight: 600,
            }}
          >
            💡 Tip: bewaar je sessiecode altijd na het aanmaken — je hebt hem
            nodig om terug te komen.
          </p>
        </div>
      </div>
    </div>
  );
}
function Join({ onBack, onJoined }) {
  const [code, setCode] = useState("");
  const [name, setName] = useState("");
  const [err, setErr] = useState("");
  const [busy, setBusy] = useState(false);

  const join = async () => {
    if (!code.trim()) return setErr("Voer een sessiecode in.");
    if (!name.trim()) return setErr("Voer je naam in.");
    setBusy(true);
    setErr("");
    const zoekCode = code.toUpperCase().trim();
    const raw = await S.get(`sess:${zoekCode}`);
    const sess = normalizeSession(raw);
    if (!sess) {
      setBusy(false);
      return setErr(`Sessie '${zoekCode}' niet gevonden.`);
    }
    if (sess.status === "finished") {
      setBusy(false);
      return setErr("Sessie is al afgelopen.");
    }
    const myId = uid();
    const me = { id: myId, name: name.trim(), joinedAt: Date.now() };
    const upd = {
      ...sess,
      participants: [
        ...sess.participants.filter((p) => p.name !== me.name),
        me,
      ],
    };
    await S.set(`sess:${upd.code}`, upd);
    setBusy(false);
    onJoined(upd.code, myId, me.name);
  };

  return (
    <div
      style={{
        minHeight: "100vh",
        display: "flex",
        alignItems: "center",
        justifyContent: "center",
        padding: 24,
        background: `radial-gradient(ellipse 60% 50% at 50% 50%,${C.neonblue}12,transparent),${C.bg}`,
      }}
    >
      <div style={{ width: "100%", maxWidth: 440 }}>
        <button
          onClick={onBack}
          style={{
            background: "none",
            border: "none",
            color: C.muted,
            cursor: "pointer",
            fontSize: 13,
            fontFamily: "'Montserrat',sans-serif",
            fontWeight: 600,
            marginBottom: 36,
          }}
        >
          ← Terug
        </button>
        <h2
          style={{
            fontFamily: "'Montserrat',sans-serif",
            fontSize: 36,
            fontWeight: 800,
            marginBottom: 6,
            color: C.text,
          }}
        >
          Deelnemen
        </h2>
        <p
          style={{
            color: C.muted,
            fontSize: 14,
            marginBottom: 28,
            fontFamily: "'Montserrat',sans-serif",
          }}
        >
          Voer de code in die de facilitator met je heeft gedeeld.
        </p>
        <InputField
          label="Sessiecode"
          value={code}
          onChange={(e) => setCode(e.target.value.toUpperCase())}
          placeholder="Bijv: ABC123"
          mono
        />
        <InputField
          label="Jouw naam"
          value={name}
          onChange={(e) => setName(e.target.value)}
          placeholder="Voornaam"
        />
        {err && (
          <div
            style={{
              background: C.red + "20",
              border: `1px solid ${C.red}50`,
              borderRadius: 8,
              padding: "10px 14px",
              marginBottom: 14,
            }}
          >
            <p
              style={{
                color: C.red,
                fontSize: 13,
                fontWeight: 700,
                fontFamily: "'Montserrat',sans-serif",
              }}
            >
              {err}
            </p>
          </div>
        )}
        <Btn size="lg" full color={C.pink} disabled={busy} onClick={join}>
          {busy ? "Verbinden…" : "Deelnemen →"}
        </Btn>
      </div>
    </div>
  );
}

// ─── DEELNEMER: SESSIE ────────────────────────────────────────────────
function PSession({ code, myId, myName }) {
  const [sess, setSess] = useState(null);
  const [answers, setAnswers] = useState([]);
  const [text, setText] = useState("");
  const [saving, setSaving] = useState(false);
  const textRef = useRef("");
  const sessRef = useRef(null);

  useEffect(() => {
    textRef.current = text;
  }, [text]);
  useEffect(() => {
    sessRef.current = sess;
  }, [sess]);

  useEffect(() => {
    const poll = async () => {
      const raw = await S.get(`sess:${code}`);
      const s = normalizeSession(raw);
      if (s) setSess(s);
      const a = await S.get(`ans:${code}`);
      if (a) setAnswers(normalizeArr(a));
    };
    poll();
    const id = setInterval(poll, 1000);
    return () => clearInterval(id);
  }, [code]);

  useEffect(() => {
    setText("");
  }, [sess?.roundIndex]);

  const submit = async (forceText) => {
    const answerText = forceText ?? textRef.current;
    if (!answerText?.trim() || saving) return;
    const currentSess = sessRef.current;
    if (!currentSess) return;
    setSaving(true);
    const ans = {
      id: uid(),
      roundIndex: currentSess.roundIndex,
      participantId: myId,
      participantName: myName,
      answer: answerText.trim(),
      timestamp: Date.now(),
    };
    const existing = normalizeArr(await S.get(`ans:${code}`));
    const upd = [
      ...existing.filter(
        (a) => !(a.roundIndex === ans.roundIndex && a.participantId === myId)
      ),
      ans,
    ];
    await S.set(`ans:${code}`, upd);
    setAnswers(upd);
    setSaving(false);
  };

  useEffect(() => {
    if (sess?.roundState !== "done") return;
    const hasAns = answers.some(
      (a) => a.roundIndex === sess.roundIndex && a.participantId === myId
    );
    if (!hasAns && textRef.current.trim()) submit(textRef.current);
  }, [sess?.roundState]);

  if (!sess)
    return (
      <div
        style={{
          minHeight: "100vh",
          display: "flex",
          alignItems: "center",
          justifyContent: "center",
          background: C.bg,
        }}
      >
        <div style={{ textAlign: "center" }}>
          <Spinner />
          <p style={{ color: C.muted, fontFamily: "'Montserrat',sans-serif" }}>
            Verbinden…
          </p>
        </div>
      </div>
    );

  if (sess.status === "lobby")
    return (
      <div
        style={{
          minHeight: "100vh",
          display: "flex",
          alignItems: "center",
          justifyContent: "center",
          padding: 24,
          background: C.bg,
        }}
      >
        <div style={{ textAlign: "center", maxWidth: 420 }}>
          <Spinner />
          <h3
            style={{
              fontFamily: "'Montserrat',sans-serif",
              fontSize: 26,
              fontWeight: 800,
              color: C.text,
            }}
          >
            Je bent ingelogd, {myName}!
          </h3>
          <p
            style={{
              color: C.muted,
              marginTop: 10,
              fontSize: 15,
              fontFamily: "'Montserrat',sans-serif",
            }}
          >
            Wachten tot de facilitator de sessie start…
          </p>
          <div
            style={{
              marginTop: 20,
              padding: "12px 18px",
              background: C.green + "15",
              border: `1.5px solid ${C.green}40`,
              borderRadius: 10,
              color: C.green,
              fontSize: 14,
              fontWeight: 700,
              fontFamily: "'Montserrat',sans-serif",
            }}
          >
            ✓ Ingelogd als {myName}
          </div>
          <p
            style={{
              color: C.muted,
              fontSize: 12,
              marginTop: 12,
              fontFamily: "'Montserrat',sans-serif",
            }}
          >
            Aanwezig: {sess.participants?.map((p) => p.name).join(", ")}
          </p>
        </div>
      </div>
    );

  if (sess.status === "finished")
    return (
      <div
        style={{
          minHeight: "100vh",
          display: "flex",
          alignItems: "center",
          justifyContent: "center",
          background: C.bg,
        }}
      >
        <div style={{ textAlign: "center" }}>
          <div style={{ fontSize: 64, marginBottom: 16 }}>🎉</div>
          <h2
            style={{
              fontFamily: "'Montserrat',sans-serif",
              fontSize: 32,
              fontWeight: 800,
              color: C.text,
            }}
          >
            Sessie afgerond!
          </h2>
          <p
            style={{
              color: C.muted,
              marginTop: 10,
              fontSize: 16,
              fontFamily: "'Montserrat',sans-serif",
            }}
          >
            Bedankt voor je deelname, {myName}!
          </p>
        </div>
      </div>
    );

  const cur = sess.rounds?.[sess.roundIndex];
  const hasAns = answers.some(
    (a) => a.roundIndex === sess.roundIndex && a.participantId === myId
  );
  const buildSrc =
    cur?.type === "build" ? getBuildSource(sess, answers, myId) : null;

  if (sess.roundState === "waiting")
    return (
      <div
        style={{
          minHeight: "100vh",
          display: "flex",
          alignItems: "center",
          justifyContent: "center",
          padding: 24,
          background: C.bg,
        }}
      >
        <div style={{ textAlign: "center", maxWidth: 440 }}>
          <Spinner color={C.pink} />
          <h3
            style={{
              fontFamily: "'Montserrat',sans-serif",
              fontSize: 24,
              fontWeight: 800,
              color: C.text,
            }}
          >
            Ronde {sess.roundIndex + 1} start zo…
          </h3>
          <p
            style={{
              color: C.muted,
              fontSize: 14,
              marginTop: 8,
              fontFamily: "'Montserrat',sans-serif",
            }}
          >
            De facilitator start de ronde.
          </p>
          <div style={{ marginTop: 24 }}>
            <ProgressBar current={sess.roundIndex} total={sess.rounds.length} />
          </div>
        </div>
      </div>
    );

  if (hasAns)
    return (
      <div
        style={{
          minHeight: "100vh",
          display: "flex",
          alignItems: "center",
          justifyContent: "center",
          padding: 24,
          background: C.bg,
        }}
      >
        <div style={{ textAlign: "center", maxWidth: 460 }}>
          <div style={{ fontSize: 56, marginBottom: 14, color: C.green }}>
            ✓
          </div>
          <h3
            style={{
              fontFamily: "'Montserrat',sans-serif",
              fontSize: 26,
              fontWeight: 800,
              color: C.green,
            }}
          >
            Antwoord ingediend!
          </h3>
          <p
            style={{
              color: C.muted,
              marginTop: 8,
              fontSize: 15,
              fontFamily: "'Montserrat',sans-serif",
            }}
          >
            {sess.roundState === "done"
              ? "Ronde klaar — facilitator gaat zo door."
              : "Goed! Wachten op de anderen…"}
          </p>
          <div style={{ marginTop: 28 }}>
            <Clock sess={sess} />
          </div>
          <div style={{ marginTop: 20 }}>
            <ProgressBar current={sess.roundIndex} total={sess.rounds.length} />
          </div>
        </div>
      </div>
    );

  return (
    <div
      style={{
        minHeight: "100vh",
        display: "flex",
        flexDirection: "column",
        background: C.bg,
      }}
    >
      <div
        style={{
          padding: "16px 28px",
          display: "flex",
          justifyContent: "space-between",
          alignItems: "center",
          borderBottom: `1px solid ${C.border}`,
        }}
      >
        <div style={{ flex: 1, maxWidth: 400 }}>
          <ProgressBar current={sess.roundIndex} total={sess.rounds.length} />
        </div>
        <div style={{ marginLeft: 24, flexShrink: 0 }}>
          <Clock sess={sess} />
        </div>
      </div>

      <div
        style={{
          flex: 1,
          display: "flex",
          alignItems: "center",
          justifyContent: "center",
          padding: "40px 32px",
        }}
      >
        <div style={{ width: "100%", maxWidth: 760 }}>
          <div style={{ marginBottom: 24 }}>
            <Badge color={TC[cur.type]}>
              {TI[cur.type]} {TL[cur.type]}
            </Badge>
          </div>

          {sess.roundState === "done" && (
            <div
              style={{
                marginBottom: 22,
                padding: "10px 16px",
                background: C.red + "20",
                border: `1.5px solid ${C.red}50`,
                borderRadius: 8,
                color: C.red,
                fontSize: 13,
                fontWeight: 700,
                fontFamily: "'Montserrat',sans-serif",
              }}
            >
              ⏰ Tijd is om — wordt automatisch ingediend.
            </div>
          )}

          {cur.type === "perspective" && cur.hint && (
            <div
              style={{
                marginBottom: 24,
                padding: "14px 20px",
                background: C.green + "18",
                border: `1.5px solid ${C.green}40`,
                borderRadius: 12,
              }}
            >
              <div
                style={{
                  fontSize: 10,
                  color: C.green,
                  textTransform: "uppercase",
                  letterSpacing: 1.5,
                  marginBottom: 6,
                  fontFamily: "'Montserrat',sans-serif",
                  fontWeight: 700,
                }}
              >
                Perspectief-instructie
              </div>
              <div
                style={{
                  color: C.text,
                  fontSize: 15,
                  fontFamily: "'Montserrat',sans-serif",
                  fontWeight: 500,
                }}
              >
                {cur.hint}
              </div>
            </div>
          )}

          <h1
            style={{
              fontFamily: "'Montserrat',sans-serif",
              fontSize: "clamp(28px,5vw,52px)",
              fontWeight: 800,
              lineHeight: 1.2,
              color: C.text,
              marginBottom: 36,
              letterSpacing: -1,
            }}
          >
            {cur.question}
          </h1>

          {cur.type === "build" && (
            <div
              style={{
                marginBottom: 28,
                padding: 20,
                background: buildSrc ? C.pink + "12" : C.surface,
                border: `1.5px solid ${buildSrc ? C.pink + "60" : C.border}`,
                borderRadius: 14,
              }}
            >
              {buildSrc ? (
                <>
                  <div
                    style={{
                      fontSize: 10,
                      color: C.pink,
                      textTransform: "uppercase",
                      letterSpacing: 1.5,
                      marginBottom: 12,
                      fontWeight: 700,
                      fontFamily: "'Montserrat',sans-serif",
                    }}
                  >
                    ⊕ Bouw voort op het antwoord van {buildSrc.participantName}
                  </div>
                  <p
                    style={{
                      fontSize: 16,
                      lineHeight: 1.75,
                      color: "#ffffff",
                      fontStyle: "italic",
                      background: C.pink + "10",
                      padding: "14px 18px",
                      borderRadius: 8,
                      borderLeft: `4px solid ${C.pink}`,
                      fontFamily: "'Montserrat',sans-serif",
                      fontWeight: 500,
                    }}
                  >
                    "{buildSrc.answer}"
                  </p>
                  <div
                    style={{
                      fontSize: 12,
                      color: C.muted,
                      marginTop: 8,
                      fontFamily: "'Montserrat',sans-serif",
                    }}
                  >
                    — {buildSrc.participantName}
                  </div>
                </>
              ) : (
                <p
                  style={{
                    color: C.muted,
                    fontSize: 14,
                    fontFamily: "'Montserrat',sans-serif",
                  }}
                >
                  Geen vorig antwoord beschikbaar — beantwoord de vraag
                  zelfstandig.
                </p>
              )}
            </div>
          )}

          <textarea
            value={text}
            onChange={(e) => setText(e.target.value)}
            spellCheck={false}
            placeholder={`Jouw antwoord, ${myName}…`}
            rows={5}
            style={{
              width: "100%",
              padding: "18px 20px",
              background: C.input,
              border: `2px solid ${text.trim() ? TC[cur.type] : C.border}`,
              borderRadius: 14,
              color: "#ffffff",
              fontSize: 17,
              fontFamily: "'Montserrat',sans-serif",
              fontWeight: 500,
              lineHeight: 1.65,
              resize: "vertical",
              outline: "none",
              display: "block",
              marginBottom: 20,
              boxSizing: "border-box",
              transition: "border-color .2s",
            }}
          />

          <Btn
            size="lg"
            full
            color={C.yellow}
            disabled={!text.trim() || saving}
            onClick={() => submit()}
          >
            {saving ? "Opslaan…" : "Antwoord indienen →"}
          </Btn>
        </div>
      </div>
    </div>
  );
}

// ─── APP ROOT ─────────────────────────────────────────────────────────
export default function App() {
  const [screen, setScreen] = useState("landing");
  const [sess, setSess] = useState(null);
  const [answers, setAnswers] = useState([]);
  const [code, setCode] = useState("");
  const [myId, setMyId] = useState("");
  const [myName, setMyName] = useState("");

  useEffect(() => {
    if (!["f-lobby", "f-live"].includes(screen) || !code) return;
    const poll = async () => {
      const raw = await S.get(`sess:${code}`);
      const s = normalizeSession(raw);
      if (!s) return;
      setSess(s);
      const a = await S.get(`ans:${code}`);
      if (a) setAnswers(normalizeArr(a));
      if (s.status === "active" && screen === "f-lobby") setScreen("f-live");
      if (s.status === "finished" && screen === "f-live") setScreen("results");
    };
    poll();
    const id = setInterval(poll, 1000);
    return () => clearInterval(id);
  }, [screen, code]);

  useEffect(() => {
    if (screen !== "f-live" || !sess || sess.roundState !== "running") return;
    const rem = msRemaining(sess);
    if (rem <= 0) {
      const upd = { ...sess, roundState: "done" };
      setSess(upd);
      S.set(`sess:${code}`, upd);
      return;
    }
    const t = setTimeout(() => {
      setSess((prev) => {
        if (!prev || prev.roundState !== "running") return prev;
        const upd = { ...prev, roundState: "done" };
        S.set(`sess:${code}`, upd);
        return upd;
      });
    }, rem);
    return () => clearTimeout(t);
  }, [screen, sess?.roundState, sess?.startedAt, sess?.roundIndex]);

  const openSession = (s) => {
    const ns = normalizeSession(s);
    setCode(ns.code);
    setSess(ns);
    if (ns.status === "lobby") setScreen("f-lobby");
    else if (ns.status === "active") setScreen("f-live");
    else if (ns.status === "finished") setScreen("results");
  };

  const reset = () => {
    setSess(null);
    setAnswers([]);
    setCode("");
    setMyId("");
    setMyName("");
    setScreen("landing");
  };

  return (
    <>
      <link
        rel="stylesheet"
        href="https://fonts.googleapis.com/css2?family=Montserrat:wght@400;500;600;700;800&display=swap"
      />
      <style>{`
        *, *::before, *::after { box-sizing:border-box; margin:0; padding:0; }
        html, body { background:#1a3adb; }
        textarea, input { font-family:'Montserrat',sans-serif; color:#ffffff; }
        textarea::placeholder, input::placeholder { color:#6a7fd4; }
        @keyframes spin  { to { transform:rotate(360deg); } }
        @keyframes pulse { 0%,100%{opacity:1} 50%{opacity:.35} }
        ::-webkit-scrollbar { width:4px; }
        ::-webkit-scrollbar-thumb { background:#2a4de0; border-radius:2px; }
      `}</style>
      <div
        style={{
          minHeight: "100vh",
          background: C.bg,
          color: C.text,
          fontFamily: "'Montserrat',sans-serif",
        }}
      >
        {screen === "landing" && (
          <Landing
            goFacilitator={() => setScreen("f-setup")}
            goJoin={() => setScreen("p-join")}
            goAdmin={() => setScreen("admin")}
            goResume={() => setScreen("f-resume")}
          />
        )}
        {screen === "admin" && (
          <Admin
            onBack={() => setScreen("landing")}
            onOpenSession={openSession}
          />
        )}
        {screen === "f-setup" && (
          <FSetup
            onBack={() => setScreen("landing")}
            onCreate={(c, s) => {
              setCode(c);
              setSess(s);
              setScreen("f-lobby");
            }}
          />
        )}

        {/* ── NIEUW: sessie hervatten ── */}
        {screen === "f-resume" && (
          <FResume
            onBack={() => setScreen("landing")}
            onFound={(s) => openSession(s)}
          />
        )}

        {screen === "f-lobby" && sess && (
          <FLobby sess={sess} setSess={setSess} code={code} onEnd={reset} />
        )}
        {screen === "f-live" && sess && (
          <FLive
            sess={sess}
            setSess={setSess}
            answers={answers}
            code={code}
            onEnd={reset}
          />
        )}
        {screen === "results" && sess && (
          <Results sess={sess} answers={answers} onReset={reset} />
        )}
        {screen === "p-join" && (
          <Join
            onBack={() => setScreen("landing")}
            onJoined={(c, id, nm) => {
              setCode(c);
              setMyId(id);
              setMyName(nm);
              setScreen("p-session");
            }}
          />
        )}
        {screen === "p-session" && (
          <PSession code={code} myId={myId} myName={myName} />
        )}
      </div>
    </>
  );
}
