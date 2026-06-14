import { useState } from "react";
import PptxGenJS from "pptxgenjs";

// ── TOKENS ───────────────────────────────────────────────────────
const C = {
  navy: "#0F1D3A", navyMid: "#1A3160", navyLight: "#234080",
  amber: "#F5A623", amberLight: "#FFC85C",
  slate: "#EEF2FA", slateDeep: "#C5D0E6",
  white: "#FFFFFF", green: "#1DB87A", red: "#E05252",
  text: "#0F1D3A", textMid: "#4A5A7A", textLight: "#8A9BBB",
  teal: "#0891B2", purple: "#7C3AED", orange: "#EA580C",
};
const HEX = {
  navy: "0F1D3A", navyMid: "1A3160", navyLight: "234080",
  amber: "F5A623", amberLight: "FFC85C",
  slate: "EEF2FA", slateDeep: "C5D0E6",
  white: "FFFFFF", green: "1DB87A",
  teal: "0891B2", purple: "7C3AED", orange: "EA580C",
  textMid: "4A5A7A", textLight: "8A9BBB",
};

const COMPETENCIAS = [
  { id: "tecnica",   label: "Técnica",                icon: "⚙️", cor: C.teal,   hex: HEX.teal },
  { id: "lideranca", label: "Liderança & Pessoas",    icon: "🧭", cor: C.purple, hex: HEX.purple },
  { id: "negocio",   label: "Visão de Negócio",       icon: "📊", cor: C.amber,  hex: HEX.amber },
  { id: "pessoal",   label: "Desenvolvimento Pessoal",icon: "🌱", cor: C.green,  hex: HEX.green },
];

const SUGESTOES = {
  tecnica:   ["Fazer curso na minha área", "Obter certificação técnica", "Aprender nova ferramenta", "Participar de projeto desafiador"],
  lideranca: ["Facilitar reunião ou apresentação", "Mentorizar um colega", "Curso de comunicação", "Conduzir workshop no time"],
  negocio:   ["Mapear processo crítico", "Participar de reunião estratégica", "Estudar indicadores da área", "Visitar outra área"],
  pessoal:   ["Rotina de exercícios 3x/semana", "Sessões de coaching/terapia", "Ler 1 livro por mês", "Aprender idioma"],
};

const BADGES = [
  { id: "start",  icon: "🚀", nome: "Decolagem",    desc: "Adicionou a primeira ação",        cor: C.amber,  cond: u => u.acoes.length >= 1 },
  { id: "done1",  icon: "✅", nome: "Realizador",    desc: "Concluiu a primeira ação",         cor: C.green,  cond: u => u.acoes.filter(a => a.ok).length >= 1 },
  { id: "done3",  icon: "🔥", nome: "Consistente",   desc: "Concluiu 3 ações",                cor: C.orange, cond: u => u.acoes.filter(a => a.ok).length >= 3 },
  { id: "reflex", icon: "💡", nome: "Reflexivo",     desc: "Registrou um aprendizado",        cor: C.amber,  cond: u => u.acoes.some(a => a.ap?.length > 10) },
  { id: "multi",  icon: "🗺️", nome: "Explorador",    desc: "Tem ações em 3 competências",     cor: C.teal,   cond: u => new Set(u.acoes.map(a => a.competencia)).size >= 3 },
  { id: "plan5",  icon: "📅", nome: "Planejador",    desc: "Cadastrou 5+ ações",              cor: C.purple, cond: u => u.acoes.length >= 5 },
  { id: "done5",  icon: "🏅", nome: "Determinado",   desc: "Concluiu 5 ações",                cor: C.amber,  cond: u => u.acoes.filter(a => a.ok).length >= 5 },
  { id: "full",   icon: "🌟", nome: "PDI Completo",  desc: "Tem ações em todas as 4 áreas",   cor: C.green,  cond: u => new Set(u.acoes.map(a => a.competencia)).size >= 4 },
  { id: "master", icon: "🏆", nome: "Mestre do PDI", desc: "Concluiu 7+ ações",               cor: C.amber,  cond: u => u.acoes.filter(a => a.ok).length >= 7 },
];

// ── HELPERS ──────────────────────────────────────────────────────
function calcXP(acoes) {
  return acoes.reduce((s, a) => s + (a.ok ? 100 : 5) + (a.ap?.length > 10 ? 25 : 0), 0);
}
const NIVEIS = [
  { num: 1, nome: "Iniciante",     min: 0,    max: 150 },
  { num: 2, nome: "Comprometido",  min: 150,  max: 400 },
  { num: 3, nome: "Em Evolução",   min: 400,  max: 700 },
  { num: 4, nome: "Referência",    min: 700,  max: 1100 },
  { num: 5, nome: "Mestre do PDI", min: 1100, max: 9999 },
];
function calcNivel(xp) { return NIVEIS.find(n => xp < n.max) || NIVEIS[4]; }
function getBadges(u)  { return BADGES.filter(b => b.cond(u)).map(b => b.id); }
function fmtData(d)    {
  if (!d) return "–";
  try { return new Date(d + "T12:00:00").toLocaleDateString("pt-BR", { day: "2-digit", month: "short", year: "numeric" }); }
  catch { return d; }
}

// ── GERAR PPTX ────────────────────────────────────────────────────
async function gerarPPTX(usuario) {
  const pres = new PptxGenJS();
  pres.layout = "LAYOUT_16x9";
  pres.title  = `PDI – ${usuario.nome}`;

  const xp    = calcXP(usuario.acoes);
  const nivel = calcNivel(xp);
  const bIds  = getBadges(usuario);
  const bNomes= bIds.map(id => BADGES.find(b => b.id === id)?.nome).filter(Boolean);
  const concl = usuario.acoes.filter(a => a.ok).length;
  const total = usuario.acoes.length;
  const pct   = total > 0 ? Math.round(concl / total * 100) : 0;
  const hoje  = new Date().toLocaleDateString("pt-BR");
  const mk    = () => ({ type: "outer", color: "000000", blur: 8, offset: 3, angle: 45, opacity: 0.13 });

  // SLIDE 1 – CAPA
  {
    const sl = pres.addSlide();
    sl.background = { color: HEX.navy };
    sl.addShape(pres.shapes.RECTANGLE, { x: 6.2, y: 0, w: 3.8, h: 5.625, fill: { color: HEX.navyLight }, line: { color: HEX.navyLight } });
    sl.addText("MEU PDI", { x: 0.5, y: 0.55, w: 5.5, h: 0.45, fontSize: 11, bold: true, color: HEX.amber, charSpacing: 5, fontFace: "Arial" });
    sl.addText("Plano de\nDesenvolvimento\nIndividual", { x: 0.5, y: 1.05, w: 5.5, h: 2.1, fontSize: 32, bold: true, color: HEX.white, fontFace: "Calibri", lineSpacingMultiple: 1.1 });
    sl.addText(usuario.nome || "Participante", { x: 0.5, y: 3.25, w: 5.5, h: 0.55, fontSize: 18, bold: true, color: HEX.amber, fontFace: "Calibri" });
    sl.addText(usuario.cargo || "", { x: 0.5, y: 3.8, w: 5.5, h: 0.4, fontSize: 12, color: HEX.slateDeep, fontFace: "Arial" });
    sl.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y: 4.42, w: 2.8, h: 0.4, fill: { color: HEX.amber }, rectRadius: 0.1 });
    sl.addText(`NÍVEL ${nivel.num}  ·  ${nivel.nome.toUpperCase()}`, { x: 0.5, y: 4.42, w: 2.8, h: 0.4, fontSize: 9, bold: true, color: HEX.navy, align: "center", fontFace: "Arial", margin: 0 });
    sl.addText(hoje, { x: 0.5, y: 4.95, w: 5.5, h: 0.3, fontSize: 9, color: HEX.textLight, fontFace: "Arial" });

    [
      { v: `${xp}`,       l: "XP Acumulado" },
      { v: `${concl}/${total}`, l: "Ações Concluídas" },
      { v: `${pct}%`,     l: "Progresso" },
      { v: `${bIds.length}`, l: "Conquistas" },
    ].forEach((s, i) => {
      const y = 0.5 + i * 1.22;
      sl.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 6.45, y, w: 3.1, h: 1.0, fill: { color: HEX.navy }, rectRadius: 0.08, shadow: mk() });
      sl.addText(s.v, { x: 6.45, y: y + 0.04, w: 3.1, h: 0.52, fontSize: 24, bold: true, color: HEX.amber, align: "center", fontFace: "Calibri", margin: 0 });
      sl.addText(s.l, { x: 6.45, y: y + 0.58, w: 3.1, h: 0.28, fontSize: 9, color: HEX.slateDeep, align: "center", fontFace: "Arial", margin: 0 });
    });
  }

  // SLIDE 2 – MISSÃO & PROGRESSO
  {
    const sl = pres.addSlide();
    sl.background = { color: HEX.slate };
    sl.addText("VISÃO GERAL", { x: 0.5, y: 0.3, w: 9, h: 0.3, fontSize: 9, bold: true, color: HEX.textLight, charSpacing: 3, fontFace: "Arial" });
    sl.addText("Missão & Progresso", { x: 0.5, y: 0.55, w: 9, h: 0.65, fontSize: 24, bold: true, color: HEX.navy, fontFace: "Calibri" });

    if (usuario.missao) {
      sl.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y: 1.3, w: 9, h: 1.05, fill: { color: HEX.navyMid }, rectRadius: 0.12, shadow: mk() });
      sl.addText(`"${usuario.missao}"`, { x: 0.5, y: 1.3, w: 9, h: 1.05, fontSize: 13, color: HEX.white, italic: true, valign: "middle", fontFace: "Calibri", margin: 16 });
    }

    const barY = usuario.missao ? 2.55 : 1.5;
    sl.addText("PROGRESSO GERAL", { x: 0.5, y: barY, w: 8, h: 0.28, fontSize: 9, bold: true, color: HEX.textLight, charSpacing: 2, fontFace: "Arial" });
    sl.addText(`${pct}%`, { x: 8.6, y: barY, w: 0.9, h: 0.28, fontSize: 13, bold: true, color: HEX.amber, align: "right", fontFace: "Calibri", margin: 0 });
    sl.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y: barY + 0.33, w: 9, h: 0.2, fill: { color: HEX.slateDeep }, rectRadius: 0.05 });
    if (pct > 0) sl.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y: barY + 0.33, w: Math.max(9 * pct / 100, 0.15), h: 0.2, fill: { color: HEX.green }, rectRadius: 0.05 });

    const compY = barY + 0.8;
    sl.addText("POR COMPETÊNCIA", { x: 0.5, y: compY, w: 9, h: 0.28, fontSize: 9, bold: true, color: HEX.textLight, charSpacing: 2, fontFace: "Arial" });
    COMPETENCIAS.forEach((comp, i) => {
      const t  = usuario.acoes.filter(a => a.competencia === comp.id).length;
      const f  = usuario.acoes.filter(a => a.competencia === comp.id && a.ok).length;
      const p2 = t > 0 ? f / t : 0;
      const ry = compY + 0.36 + i * 0.46;
      sl.addText(`${comp.label}`, { x: 0.5, y: ry, w: 3.5, h: 0.3, fontSize: 11, color: HEX.navy, fontFace: "Arial", valign: "middle", margin: 0 });
      sl.addText(`${f}/${t}`, { x: 8.7, y: ry, w: 0.8, h: 0.3, fontSize: 10, color: HEX.textMid, align: "right", fontFace: "Arial", margin: 0 });
      sl.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 4.0, y: ry + 0.07, w: 4.5, h: 0.15, fill: { color: HEX.slateDeep }, rectRadius: 0.04 });
      if (p2 > 0) sl.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 4.0, y: ry + 0.07, w: Math.max(4.5 * p2, 0.1), h: 0.15, fill: { color: comp.hex }, rectRadius: 0.04 });
    });
  }

  // SLIDES 3–6 – POR COMPETÊNCIA
  COMPETENCIAS.forEach(comp => {
    const acoes = usuario.acoes.filter(a => a.competencia === comp.id);
    if (!acoes.length) return;

    const sl = pres.addSlide();
    sl.background = { color: HEX.white };
    sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 1.3, fill: { color: comp.hex }, line: { color: comp.hex } });
    sl.addText(comp.label.toUpperCase(), { x: 0.5, y: 0.12, w: 9, h: 0.38, fontSize: 10, bold: true, color: HEX.white, charSpacing: 2, fontFace: "Arial", margin: 0 });
    sl.addText("Ações de Desenvolvimento", { x: 0.5, y: 0.48, w: 8, h: 0.58, fontSize: 20, bold: true, color: HEX.white, fontFace: "Calibri", margin: 0 });

    const fc = acoes.filter(a => a.ok).length;
    sl.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 8.2, y: 0.22, w: 1.35, h: 0.72, fill: { color: HEX.white, transparency: 18 }, rectRadius: 0.1 });
    sl.addText(`${fc}/${acoes.length}`, { x: 8.2, y: 0.25, w: 1.35, h: 0.38, fontSize: 18, bold: true, color: HEX.navy, align: "center", fontFace: "Calibri", margin: 0 });
    sl.addText("concluídas", { x: 8.2, y: 0.62, w: 1.35, h: 0.22, fontSize: 7.5, color: HEX.navy, align: "center", fontFace: "Arial", margin: 0 });

    acoes.slice(0, 4).forEach((acao, i) => {
      const cardH = 0.94, cardY = 1.45 + i * (cardH + 0.1), cardX = 0.45;
      sl.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: cardX, y: cardY, w: 9.1, h: cardH, fill: { color: acao.ok ? "F0FBF6" : HEX.slate }, rectRadius: 0.1, shadow: mk() });
      sl.addShape(pres.shapes.OVAL, { x: cardX + 0.14, y: cardY + 0.26, w: 0.38, h: 0.38, fill: { color: acao.ok ? HEX.green : HEX.slateDeep } });
      if (acao.ok) sl.addText("✓", { x: cardX + 0.14, y: cardY + 0.26, w: 0.38, h: 0.38, fontSize: 11, bold: true, color: HEX.white, align: "center", valign: "middle", margin: 0, fontFace: "Arial" });
      sl.addText(acao.titulo, { x: cardX + 0.65, y: cardY + 0.1, w: 5.8, h: 0.42, fontSize: 12, bold: true, color: acao.ok ? HEX.textLight : HEX.navy, fontFace: "Calibri", margin: 0 });
      if (acao.meta) sl.addText(`Meta: ${acao.meta}`, { x: cardX + 0.65, y: cardY + 0.54, w: 5.6, h: 0.28, fontSize: 8.5, color: HEX.textMid, fontFace: "Arial", margin: 0 });
      if (acao.prazo) {
        sl.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: cardX + 6.55, y: cardY + 0.22, w: 2.1, h: 0.46, fill: { color: comp.hex, transparency: 85 }, rectRadius: 0.08 });
        sl.addText(`${fmtData(acao.prazo)}`, { x: cardX + 6.55, y: cardY + 0.22, w: 2.1, h: 0.46, fontSize: 9, color: comp.hex, align: "center", valign: "middle", fontFace: "Arial", margin: 0, bold: true });
      }
      if (acao.ap) sl.addText(`💡 ${acao.ap}`, { x: cardX + 0.65, y: cardY + 0.54, w: 7.8, h: 0.28, fontSize: 8, color: HEX.navyMid, italic: true, fontFace: "Arial", margin: 0 });
    });

    if (acoes.length > 4) sl.addText(`+ ${acoes.length - 4} ações adicionais`, { x: 0.5, y: 5.3, w: 9, h: 0.22, fontSize: 9, color: HEX.textLight, align: "center", fontFace: "Arial" });
  });

  // SLIDE FINAL – CONQUISTAS
  {
    const sl = pres.addSlide();
    sl.background = { color: HEX.navy };
    sl.addText("CONQUISTAS", { x: 0.5, y: 0.3, w: 9, h: 0.38, fontSize: 10, bold: true, color: HEX.amber, charSpacing: 4, fontFace: "Arial" });
    sl.addText("Badges Desbloqueados", { x: 0.5, y: 0.65, w: 9, h: 0.6, fontSize: 24, bold: true, color: HEX.white, fontFace: "Calibri" });

    const cols = 3, cardW = 2.85, cardH = 0.98, gapX = 0.18, gapY = 0.12, startX = 0.42, startY = 1.45;
    BADGES.forEach((badge, i) => {
      const col = i % cols, row = Math.floor(i / cols);
      const x = startX + col * (cardW + gapX);
      const y = startY + row * (cardH + gapY);
      const on = bIds.includes(badge.id);
      sl.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: cardW, h: cardH, fill: { color: on ? HEX.navyLight : HEX.navyMid }, rectRadius: 0.1, shadow: on ? mk() : undefined });
      if (on) sl.addShape(pres.shapes.RECTANGLE, { x, y, w: cardW, h: 0.04, fill: { color: HEX.amber }, line: { color: HEX.amber } });
      sl.addText(badge.nome, { x, y: y + 0.12, w: cardW, h: 0.38, fontSize: 10, bold: true, color: on ? HEX.white : HEX.textLight, align: "center", fontFace: "Arial", margin: 0 });
      sl.addText(badge.desc, { x, y: y + 0.52, w: cardW, h: 0.36, fontSize: 8, color: on ? HEX.slateDeep : HEX.textLight, align: "center", fontFace: "Arial", margin: 0 });
      if (on) sl.addText("✓", { x: x + cardW - 0.38, y: y + 0.08, w: 0.28, h: 0.28, fontSize: 10, bold: true, color: HEX.amber, align: "center", fontFace: "Arial", margin: 0 });
    });

    sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 5.3, w: 10, h: 0.325, fill: { color: HEX.navyLight }, line: { color: HEX.navyLight } });
    sl.addText(`${usuario.nome}  ·  ${xp} XP  ·  Nível ${nivel.num}: ${nivel.nome}  ·  ${hoje}`, { x: 0.5, y: 5.31, w: 9, h: 0.3, fontSize: 9, color: HEX.slateDeep, align: "center", fontFace: "Arial", margin: 0 });
  }

  await pres.writeFile({ fileName: `PDI_${(usuario.nome || "participante").replace(/ /g, "_")}.pptx` });
}

// ── COMPONENTES UI ────────────────────────────────────────────────
function PBar({ value, max, cor, h = 7 }) {
  const p = max > 0 ? Math.min(100, Math.round(value / max * 100)) : 0;
  return (
    <div style={{ background: C.slateDeep, borderRadius: 99, height: h, overflow: "hidden", width: "100%" }}>
      <div style={{ width: `${p}%`, height: "100%", background: cor || C.amber, borderRadius: 99, transition: "width .5s ease" }} />
    </div>
  );
}
function Tag({ label, cor }) {
  return <span style={{ fontSize: 10, fontWeight: 700, padding: "2px 8px", borderRadius: 99, background: cor + "20", color: cor, border: `1px solid ${cor}44` }}>{label}</span>;
}
function BadgeCard({ badge, on }) {
  return (
    <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 5, padding: "11px 8px", borderRadius: 13, background: on ? `linear-gradient(135deg,${C.navyMid},${C.navyLight})` : C.slate, border: `2px solid ${on ? badge.cor : C.slateDeep}`, opacity: on ? 1 : 0.42, transition: "all .3s" }}>
      <span style={{ fontSize: 24, filter: on ? "none" : "grayscale(1)" }}>{badge.icon}</span>
      <span style={{ fontSize: 9.5, fontWeight: 700, textAlign: "center", color: on ? C.white : C.textMid, lineHeight: 1.2 }}>{badge.nome}</span>
      <span style={{ fontSize: 8.5, textAlign: "center", color: on ? C.slateDeep : C.textLight, lineHeight: 1.3 }}>{badge.desc}</span>
    </div>
  );
}

// ── ONBOARDING ────────────────────────────────────────────────────
function Onboarding({ onStart }) {
  const [nome, setNome]     = useState("");
  const [cargo, setCargo]   = useState("");
  const [missao, setMissao] = useState("");
  return (
    <div style={{ minHeight: "100vh", background: `linear-gradient(160deg,${C.navy},${C.navyLight})`, display: "flex", alignItems: "center", justifyContent: "center", padding: 20 }}>
      <div style={{ background: C.white, borderRadius: 20, padding: 28, width: "100%", maxWidth: 400, boxShadow: "0 20px 60px rgba(0,0,0,.35)" }}>
        <div style={{ textAlign: "center", marginBottom: 22 }}>
          <div style={{ fontSize: 42, marginBottom: 8 }}>🎯</div>
          <div style={{ fontWeight: 800, fontSize: 20, color: C.navy }}>Meu PDI</div>
          <div style={{ fontSize: 12, color: C.textMid, marginTop: 4 }}>Plano de Desenvolvimento Individual</div>
        </div>
        <div style={{ display: "flex", flexDirection: "column", gap: 11 }}>
          {[
            { label: "SEU NOME *", val: nome, set: setNome, ph: "Como você se chama?" },
            { label: "CARGO / ÁREA", val: cargo, set: setCargo, ph: "Ex: Analista de RH" },
          ].map(f => (
            <div key={f.label}>
              <label style={{ fontSize: 10, fontWeight: 700, color: C.textMid, display: "block", marginBottom: 4 }}>{f.label}</label>
              <input value={f.val} onChange={e => f.set(e.target.value)} placeholder={f.ph}
                style={{ width: "100%", padding: "9px 11px", border: `1.5px solid ${C.slateDeep}`, borderRadius: 9, fontSize: 13, outline: "none", background: C.slate }} />
            </div>
          ))}
          <div>
            <label style={{ fontSize: 10, fontWeight: 700, color: C.textMid, display: "block", marginBottom: 4 }}>MISSÃO DE VIDA (opcional)</label>
            <textarea value={missao} onChange={e => setMissao(e.target.value)} placeholder="O que você quer deixar de legado?"
              style={{ width: "100%", padding: "9px 11px", border: `1.5px solid ${C.slateDeep}`, borderRadius: 9, fontSize: 12, outline: "none", background: C.slate, resize: "vertical", minHeight: 55 }} />
          </div>
          <button onClick={() => nome.trim() && onStart({ nome: nome.trim(), cargo: cargo.trim(), missao: missao.trim() })}
            style={{ marginTop: 4, padding: 13, background: nome.trim() ? C.navy : "#C5D0E6", color: nome.trim() ? C.white : C.textMid, border: "none", borderRadius: 12, fontWeight: 800, fontSize: 14, cursor: nome.trim() ? "pointer" : "default" }}>
            Começar meu PDI →
          </button>
        </div>
        <div style={{ marginTop: 14, padding: "9px 12px", background: C.slate, borderRadius: 9, fontSize: 11, color: C.textMid, textAlign: "center" }}>
          Ganhe XP, desbloqueie conquistas e baixe seu PDI em PowerPoint! 🏆
        </div>
      </div>
    </div>
  );
}

// ── APP PRINCIPAL ─────────────────────────────────────────────────
export default function App() {
  const [iniciado, setIniciado] = useState(false);
  const [perfil, setPerfil]     = useState({ nome: "", cargo: "", missao: "" });
  const [acoes, setAcoes]       = useState([]);
  const [aba, setAba]           = useState("dashboard");
  const [novaAcao, setNovaAcao] = useState({ titulo: "", competencia: "tecnica", prazo: "", meta: "" });
  const [editAp, setEditAp]     = useState(null);
  const [filtro, setFiltro]     = useState("todas");
  const [aiLoad, setAiLoad]     = useState(false);
  const [aiResp, setAiResp]     = useState("");
  const [dlLoad, setDlLoad]     = useState(false);
  const [dlMsg, setDlMsg]       = useState("");

  const usuario = { ...perfil, acoes };
  const xp      = calcXP(acoes);
  const nivel   = calcNivel(xp);
  const badges  = getBadges(usuario);
  const concl   = acoes.filter(a => a.ok).length;
  const pct     = acoes.length > 0 ? Math.round(concl / acoes.length * 100) : 0;

  function addAcao() {
    if (!novaAcao.titulo.trim()) return;
    setAcoes(p => [...p, { ...novaAcao, id: Date.now(), ok: false, ap: "" }]);
    setNovaAcao({ titulo: "", competencia: "tecnica", prazo: "", meta: "" });
  }
  function concluir(id) { setAcoes(p => p.map(a => a.id === id ? { ...a, ok: true } : a)); }
  function salvarAp(id, txt) { setAcoes(p => p.map(a => a.id === id ? { ...a, ap: txt } : a)); setEditAp(null); }
  function remover(id) { setAcoes(p => p.filter(a => a.id !== id)); }

  const filtradas = filtro === "todas" ? acoes : acoes.filter(a => a.competencia === filtro);

  async function pedirIA() {
    setAiLoad(true); setAiResp("");
    try {
      const feitas = acoes.filter(a => a.ok).map(a => a.titulo).join("; ") || "nenhuma";
      const emAnd  = acoes.filter(a => !a.ok).map(a => a.titulo).join("; ") || "nenhuma";
      const r = await fetch("https://api.anthropic.com/v1/messages", {
        method: "POST", headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ model: "claude-sonnet-4-6", max_tokens: 1000, messages: [{ role: "user", content:
          `Você é coach de desenvolvimento profissional. Analise o PDI de ${perfil.nome}${perfil.cargo ? `, ${perfil.cargo}` : ""}.
Ações concluídas: ${feitas}
Em andamento: ${emAnd}
${perfil.missao ? `Missão: ${perfil.missao}` : ""}
Dê 3 orientações práticas e motivadoras. Lista numerada, linguagem direta.` }] })
      });
      const d = await r.json();
      setAiResp(d.content?.[0]?.text || "Não foi possível gerar sugestões.");
    } catch { setAiResp("Erro ao conectar. Tente novamente."); }
    setAiLoad(false);
  }

  async function handlePPTX() {
    setDlLoad(true); setDlMsg("");
    try {
      await gerarPPTX(usuario);
      setDlMsg("✅ Download iniciado! Verifique sua pasta de downloads.");
    } catch (e) {
      setDlMsg("❌ Erro ao gerar arquivo. Tente novamente.");
      console.error(e);
    }
    setDlLoad(false);
    setTimeout(() => setDlMsg(""), 5000);
  }

  if (!iniciado) return <Onboarding onStart={p => { setPerfil(p); setIniciado(true); }} />;

  const ABAS = [
    { id: "dashboard", icon: "🏠", label: "Início" },
    { id: "acoes",     icon: "📋", label: "Ações" },
    { id: "badges",    icon: "🏅", label: "Conquistas" },
    { id: "ia",        icon: "🤖", label: "Coach" },
    { id: "baixar",    icon: "📥", label: "Baixar" },
  ];

  const xpInNivel = xp - nivel.min;
  const xpSpan    = nivel.max - nivel.min;

  return (
    <div style={{ fontFamily: "'Inter','Segoe UI',sans-serif", background: C.slate, minHeight: "100vh", color: C.text }}>
      <style>{`
        @keyframes pop { 0%{transform:scale(.5) rotateY(90deg);opacity:0} 70%{transform:scale(1.08)} 100%{transform:scale(1);opacity:1} }
        @keyframes in  { from{opacity:0;transform:translateY(8px)} to{opacity:1;transform:translateY(0)} }
        * { box-sizing: border-box; } input,textarea,select { font-family: inherit; }
      `}</style>

      {/* HEADER */}
      <div style={{ background: `linear-gradient(135deg,${C.navy},${C.navyLight})`, padding: "16px 16px 0", color: C.white }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 10 }}>
          <div>
            <div style={{ fontSize: 9, color: C.slateDeep, fontWeight: 700, letterSpacing: 1.4, textTransform: "uppercase", marginBottom: 2 }}>PDI · Treinamento</div>
            <div style={{ fontSize: 18, fontWeight: 800 }}>{perfil.nome}</div>
            {perfil.cargo && <div style={{ fontSize: 10, color: C.slateDeep }}>{perfil.cargo}</div>}
          </div>
          <div style={{ textAlign: "right" }}>
            <div style={{ background: C.amber, color: C.navy, fontWeight: 800, fontSize: 10, padding: "3px 11px", borderRadius: 99, marginBottom: 3 }}>Nv {nivel.num} · {nivel.nome}</div>
            <div style={{ fontSize: 9, color: C.slateDeep }}>{xp} XP · {concl}/{acoes.length} ações</div>
          </div>
        </div>
        <div style={{ marginBottom: 12 }}>
          <div style={{ display: "flex", justifyContent: "space-between", fontSize: 9, color: C.slateDeep, marginBottom: 3 }}>
            <span>XP para próximo nível</span><span>{Math.min(xp, nivel.max)}/{nivel.max}</span>
          </div>
          <PBar value={xpInNivel} max={xpSpan} cor={C.amber} h={5} />
        </div>
        <div style={{ display: "flex", gap: 1 }}>
          {ABAS.map(a => (
            <button key={a.id} onClick={() => setAba(a.id)} style={{ flex: 1, padding: "7px 2px", border: "none", background: aba === a.id ? C.white : "transparent", color: aba === a.id ? C.navy : C.slateDeep, fontWeight: aba === a.id ? 700 : 400, fontSize: 8.5, borderRadius: "5px 5px 0 0", cursor: "pointer" }}>
              <div style={{ fontSize: 13 }}>{a.icon}</div>
              <div style={{ marginTop: 1 }}>{a.label}</div>
            </button>
          ))}
        </div>
      </div>

      <div style={{ padding: 14, animation: "in .2s ease" }} key={aba}>

        {aba === "dashboard" && (
          <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 8 }}>
              {[{ l: "Total", v: acoes.length, i: "📋", c: C.navyLight }, { l: "Concluídas", v: concl, i: "✅", c: C.green }, { l: "Conquistas", v: badges.length, i: "🏅", c: C.amber }].map(x => (
                <div key={x.l} style={{ background: C.white, borderRadius: 12, padding: "12px 8px", textAlign: "center", boxShadow: "0 2px 6px rgba(15,29,58,.07)", border: `2px solid ${x.c}22` }}>
                  <div style={{ fontSize: 19 }}>{x.i}</div>
                  <div style={{ fontSize: 22, fontWeight: 800, color: x.c, lineHeight: 1.1 }}>{x.v}</div>
                  <div style={{ fontSize: 9, color: C.textMid, marginTop: 1 }}>{x.l}</div>
                </div>
              ))}
            </div>
            <div style={{ background: C.white, borderRadius: 14, padding: 14, boxShadow: "0 2px 6px rgba(15,29,58,.07)" }}>
              <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 8 }}>
                <span style={{ fontWeight: 700, fontSize: 13 }}>Progresso Geral</span>
                <span style={{ fontWeight: 800, color: C.amber, fontSize: 14 }}>{pct}%</span>
              </div>
              <PBar value={concl} max={Math.max(acoes.length, 1)} cor={C.green} />
            </div>
            <div style={{ background: C.white, borderRadius: 14, padding: 14, boxShadow: "0 2px 6px rgba(15,29,58,.07)" }}>
              <div style={{ fontWeight: 700, fontSize: 13, marginBottom: 10 }}>Por Competência</div>
              {COMPETENCIAS.map(comp => {
                const t = acoes.filter(a => a.competencia === comp.id).length;
                const f = acoes.filter(a => a.competencia === comp.id && a.ok).length;
                return (<div key={comp.id} style={{ marginBottom: 9 }}>
                  <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 3 }}>
                    <span style={{ fontSize: 12 }}>{comp.icon} {comp.label}</span>
                    <span style={{ fontSize: 10, color: C.textMid }}>{f}/{t}</span>
                  </div>
                  <PBar value={f} max={Math.max(t, 1)} cor={comp.cor} h={6} />
                </div>);
              })}
            </div>
            {perfil.missao && (
              <div style={{ background: `linear-gradient(135deg,${C.navyMid},${C.navyLight})`, borderRadius: 14, padding: 14 }}>
                <div style={{ fontSize: 9, color: C.amber, fontWeight: 700, textTransform: "uppercase", letterSpacing: 1, marginBottom: 6 }}>Missão de Vida</div>
                <div style={{ color: C.white, fontSize: 13, lineHeight: 1.6, fontStyle: "italic" }}>"{perfil.missao}"</div>
              </div>
            )}
          </div>
        )}

        {aba === "acoes" && (
          <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
            <div style={{ background: C.white, borderRadius: 14, padding: 14, boxShadow: "0 2px 6px rgba(15,29,58,.07)" }}>
              <div style={{ fontWeight: 700, fontSize: 13, marginBottom: 10, color: C.navy }}>+ Nova Ação</div>
              <input value={novaAcao.titulo} onChange={e => setNovaAcao(n => ({ ...n, titulo: e.target.value }))} placeholder="O que você vai desenvolver?"
                style={{ width: "100%", padding: "9px 11px", border: `1.5px solid ${C.slateDeep}`, borderRadius: 9, fontSize: 12, marginBottom: 8, outline: "none", background: C.slate }} />
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 7, marginBottom: 8 }}>
                <select value={novaAcao.competencia} onChange={e => setNovaAcao(n => ({ ...n, competencia: e.target.value }))}
                  style={{ padding: "8px 9px", border: `1.5px solid ${C.slateDeep}`, borderRadius: 9, fontSize: 11, background: C.slate, outline: "none" }}>
                  {COMPETENCIAS.map(c => <option key={c.id} value={c.id}>{c.icon} {c.label}</option>)}
                </select>
                <input type="date" value={novaAcao.prazo} onChange={e => setNovaAcao(n => ({ ...n, prazo: e.target.value }))}
                  style={{ padding: "8px 9px", border: `1.5px solid ${C.slateDeep}`, borderRadius: 9, fontSize: 11, background: C.slate, outline: "none" }} />
              </div>
              <input value={novaAcao.meta} onChange={e => setNovaAcao(n => ({ ...n, meta: e.target.value }))} placeholder="Resultado esperado (opcional)"
                style={{ width: "100%", padding: "8px 11px", border: `1.5px solid ${C.slateDeep}`, borderRadius: 9, fontSize: 11, marginBottom: 10, outline: "none", background: C.slate }} />
              <div style={{ marginBottom: 10 }}>
                <div style={{ fontSize: 9, color: C.textMid, fontWeight: 700, marginBottom: 5, textTransform: "uppercase", letterSpacing: .8 }}>Sugestões rápidas</div>
                <div style={{ display: "flex", flexWrap: "wrap", gap: 4 }}>
                  {SUGESTOES[novaAcao.competencia]?.map(s => (
                    <button key={s} onClick={() => setNovaAcao(n => ({ ...n, titulo: s }))}
                      style={{ fontSize: 9.5, padding: "3px 9px", borderRadius: 99, border: `1px solid ${C.slateDeep}`, background: C.slate, color: C.textMid, cursor: "pointer" }}>{s}</button>
                  ))}
                </div>
              </div>
              <button onClick={addAcao} style={{ width: "100%", padding: 11, background: C.navy, color: C.white, border: "none", borderRadius: 9, fontWeight: 700, fontSize: 13, cursor: "pointer" }}>Adicionar · +5 XP</button>
            </div>
            <div style={{ display: "flex", gap: 5, flexWrap: "wrap" }}>
              <button onClick={() => setFiltro("todas")} style={{ padding: "4px 11px", borderRadius: 99, border: `1.5px solid ${filtro === "todas" ? C.navy : C.slateDeep}`, background: filtro === "todas" ? C.navy : C.white, color: filtro === "todas" ? C.white : C.textMid, fontSize: 10, fontWeight: 600, cursor: "pointer" }}>Todas</button>
              {COMPETENCIAS.map(c => <button key={c.id} onClick={() => setFiltro(c.id)} style={{ padding: "4px 11px", borderRadius: 99, border: `1.5px solid ${filtro === c.id ? c.cor : C.slateDeep}`, background: filtro === c.id ? c.cor : C.white, color: filtro === c.id ? C.white : C.textMid, fontSize: 10, fontWeight: 600, cursor: "pointer" }}>{c.icon}</button>)}
            </div>
            {filtradas.length === 0 && <div style={{ textAlign: "center", padding: 36, color: C.textMid }}><div style={{ fontSize: 34, marginBottom: 8 }}>📋</div><div style={{ fontWeight: 600 }}>Nenhuma ação ainda</div></div>}
            {filtradas.map(acao => {
              const comp = COMPETENCIAS.find(c => c.id === acao.competencia);
              return (
                <div key={acao.id} style={{ background: C.white, borderRadius: 14, padding: 13, boxShadow: "0 2px 6px rgba(15,29,58,.07)", borderLeft: `4px solid ${acao.ok ? C.green : comp?.cor}` }}>
                  <div style={{ display: "flex", gap: 5, marginBottom: 5, flexWrap: "wrap", alignItems: "center", justifyContent: "space-between" }}>
                    <div style={{ display: "flex", gap: 5, flexWrap: "wrap" }}>
                      <Tag label={comp?.label || ""} cor={comp?.cor || C.navy} />
                      {acao.prazo && <Tag label={`📅 ${fmtData(acao.prazo)}`} cor={C.textLight} />}
                      {acao.ok && <Tag label="✅ Concluída" cor={C.green} />}
                    </div>
                    <button onClick={() => remover(acao.id)} style={{ background: "none", border: "none", color: C.textLight, fontSize: 16, cursor: "pointer" }}>×</button>
                  </div>
                  <div style={{ fontWeight: 700, fontSize: 13, color: acao.ok ? C.textMid : C.text, marginBottom: acao.meta ? 4 : 0 }}>{acao.titulo}</div>
                  {acao.meta && <div style={{ fontSize: 10, color: C.textLight, background: C.slate, borderRadius: 6, padding: "4px 8px", marginBottom: 6 }}>🎯 {acao.meta}</div>}
                  {!acao.ok && <button onClick={() => concluir(acao.id)} style={{ width: "100%", padding: "7px", background: C.green + "15", color: C.green, border: `1.5px solid ${C.green}44`, borderRadius: 8, fontWeight: 700, fontSize: 11, cursor: "pointer", marginTop: 6 }}>Marcar como concluída · +100 XP</button>}
                  {acao.ok && (editAp === acao.id ? (
                    <div>
                      <textarea id={`ap-${acao.id}`} defaultValue={acao.ap} placeholder="O que você aprendeu?"
                        style={{ width: "100%", padding: "7px 9px", fontSize: 11, border: `1.5px solid ${C.slateDeep}`, borderRadius: 8, background: C.slate, minHeight: 55, resize: "vertical", marginTop: 6 }} />
                      <button onClick={() => salvarAp(acao.id, document.getElementById(`ap-${acao.id}`).value)}
                        style={{ marginTop: 5, padding: "5px 13px", background: C.amber, color: C.navy, border: "none", borderRadius: 7, fontWeight: 700, fontSize: 11, cursor: "pointer" }}>Salvar +25 XP</button>
                    </div>
                  ) : (
                    <div onClick={() => setEditAp(acao.id)} style={{ fontSize: 11, color: C.textMid, background: C.slate, borderRadius: 8, padding: "6px 9px", cursor: "pointer", borderLeft: `3px solid ${C.amber}`, marginTop: 6 }}>
                      {acao.ap || "💡 Clique para registrar seu aprendizado..."}
                    </div>
                  ))}
                </div>
              );
            })}
          </div>
        )}

        {aba === "badges" && (
          <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
            <div style={{ background: `linear-gradient(135deg,${C.navy},${C.navyLight})`, borderRadius: 14, padding: 16, textAlign: "center", color: C.white }}>
              <div style={{ fontSize: 34 }}>🏆</div>
              <div style={{ fontWeight: 800, fontSize: 20, marginTop: 4 }}>{badges.length}/{BADGES.length}</div>
              <div style={{ color: C.slateDeep, fontSize: 11, marginBottom: 10 }}>conquistas desbloqueadas</div>
              <PBar value={badges.length} max={BADGES.length} cor={C.amber} />
            </div>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 9 }}>
              {BADGES.map(b => <BadgeCard key={b.id} badge={b} on={badges.includes(b.id)} />)}
            </div>
          </div>
        )}

        {aba === "ia" && (
          <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
            <div style={{ background: `linear-gradient(135deg,${C.navyMid},${C.navyLight})`, borderRadius: 14, padding: 16, color: C.white, textAlign: "center" }}>
              <div style={{ fontSize: 30 }}>🤖</div>
              <div style={{ fontWeight: 800, fontSize: 15, marginTop: 6 }}>Coach de PDI com IA</div>
              <div style={{ color: C.slateDeep, fontSize: 11, marginTop: 4 }}>Orientações para {perfil.nome}</div>
            </div>
            <div style={{ background: C.white, borderRadius: 14, padding: 14, boxShadow: "0 2px 6px rgba(15,29,58,.07)" }}>
              <div style={{ fontSize: 12, color: C.textMid, marginBottom: 12 }}>A IA analisa seu progresso e sugere os próximos passos.</div>
              <button onClick={pedirIA} disabled={aiLoad} style={{ width: "100%", padding: 12, background: aiLoad ? C.slateDeep : C.amber, color: aiLoad ? C.textMid : C.navy, border: "none", borderRadius: 10, fontWeight: 800, fontSize: 13, cursor: aiLoad ? "default" : "pointer" }}>
                {aiLoad ? "⏳ Analisando..." : "✨ Gerar Orientações"}
              </button>
            </div>
            {aiResp && <div style={{ background: C.white, borderRadius: 14, padding: 14, boxShadow: "0 2px 6px rgba(15,29,58,.07)", borderLeft: `4px solid ${C.amber}` }}>
              <div style={{ fontWeight: 700, fontSize: 12, marginBottom: 8, color: C.navy }}>💡 Coach diz:</div>
              <div style={{ fontSize: 12, color: C.textMid, lineHeight: 1.7, whiteSpace: "pre-wrap" }}>{aiResp}</div>
            </div>}
          </div>
        )}

        {aba === "baixar" && (
          <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
            <div style={{ background: `linear-gradient(135deg,${C.navy},${C.navyLight})`, borderRadius: 14, padding: 16, color: C.white, textAlign: "center" }}>
              <div style={{ fontSize: 34 }}>📊</div>
              <div style={{ fontWeight: 800, fontSize: 15, marginTop: 6 }}>Baixar meu PDI</div>
              <div style={{ color: C.slateDeep, fontSize: 11, marginTop: 4 }}>Arquivo PowerPoint com todos os seus dados</div>
            </div>
            <div style={{ background: C.white, borderRadius: 14, padding: 14, boxShadow: "0 2px 6px rgba(15,29,58,.07)" }}>
              <div style={{ fontWeight: 700, fontSize: 13, marginBottom: 10 }}>O arquivo vai incluir</div>
              {["Capa com nome, XP e nível", "Slide de missão e progresso por competência", "Um slide por competência com suas ações", "Slide de conquistas (badges)"].map((item, i) => (
                <div key={i} style={{ display: "flex", alignItems: "center", gap: 8, padding: "6px 0", borderBottom: `1px solid ${C.slate}`, fontSize: 12 }}>
                  <span style={{ color: C.green, fontWeight: 700 }}>✓</span><span>{item}</span>
                </div>
              ))}
            </div>
            <div style={{ background: C.white, borderRadius: 14, padding: 14, boxShadow: "0 2px 6px rgba(15,29,58,.07)" }}>
              <div style={{ fontWeight: 700, fontSize: 13, marginBottom: 8 }}>Resumo atual</div>
              {[{ l: "Nome", v: perfil.nome }, { l: "Cargo", v: perfil.cargo || "–" }, { l: "XP", v: `${xp} pontos` }, { l: "Nível", v: `${nivel.num} – ${nivel.nome}` }, { l: "Progresso", v: `${concl}/${acoes.length} (${pct}%)` }, { l: "Conquistas", v: `${badges.length}/${BADGES.length}` }].map(r => (
                <div key={r.l} style={{ display: "flex", justifyContent: "space-between", padding: "5px 0", borderBottom: `1px solid ${C.slate}`, fontSize: 12 }}>
                  <span style={{ color: C.textMid }}>{r.l}</span><span style={{ fontWeight: 600 }}>{r.v}</span>
                </div>
              ))}
            </div>
            <button onClick={handlePPTX} disabled={dlLoad} style={{ width: "100%", padding: 14, background: dlLoad ? C.slateDeep : C.navy, color: dlLoad ? C.textMid : C.white, border: "none", borderRadius: 12, fontWeight: 800, fontSize: 14, cursor: dlLoad ? "default" : "pointer", boxShadow: `0 4px 16px ${C.navy}44` }}>
              {dlLoad ? "⏳ Gerando PowerPoint..." : "📊 Baixar PDI em PowerPoint (.pptx)"}
            </button>
            {dlMsg && <div style={{ background: dlMsg.startsWith("✅") ? C.green + "18" : C.red + "18", border: `1.5px solid ${dlMsg.startsWith("✅") ? C.green : C.red}44`, borderRadius: 10, padding: 12, textAlign: "center", fontWeight: 700, color: dlMsg.startsWith("✅") ? C.green : C.red, fontSize: 12 }}>{dlMsg}</div>}
            <div style={{ background: C.slate, borderRadius: 10, padding: 12 }}>
              <div style={{ fontSize: 10, color: C.textMid, lineHeight: 1.6 }}>📌 Abre no PowerPoint, Google Slides ou LibreOffice. Você pode editar e compartilhar como quiser.</div>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
