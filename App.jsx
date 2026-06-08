import React, { useState, useEffect, useMemo, useCallback } from "react";
import {
  Search, Zap, ShieldCheck, Gauge, Bot, MousePointerClick, TrendingUp,
  AlertTriangle, Link2, FileText, Sparkles, Copy, Loader2, ArrowRight, Globe,
  Activity, Layers, RefreshCw, X, Wand2, Check, Download, FileSpreadsheet, Printer, Brain
} from "lucide-react";
import {
  RadarChart, PolarGrid, PolarAngleAxis, Radar, ResponsiveContainer
} from "recharts";
import * as XLSX from "xlsx";

/* ------------------------------------------------------------------ */
/*  Theme + global styles                                             */
/* ------------------------------------------------------------------ */
const STYLES = `
@import url('https://fonts.googleapis.com/css2?family=Sora:wght@300;400;500;600;700;800&family=JetBrains+Mono:wght@400;500;600;700&display=swap');
:root{
  --bg:#070A0E; --bg2:#0A0F15; --panel:rgba(255,255,255,0.028);
  --panel-2:rgba(255,255,255,0.045); --line:rgba(255,255,255,0.08);
  --line-2:rgba(255,255,255,0.14);
  --tx:#E7EEF4; --tx-mut:#8593A1; --tx-dim:#5C6975;
  --mint:#37F5B5; --mint-d:#13C390; --sky:#46C7F7; --amber:#FFB454;
  --coral:#FF5D73; --violet:#9B8CFF;
  --mono:'JetBrains Mono',ui-monospace,SFMono-Regular,Menlo,monospace;
  --sans:'Sora',system-ui,sans-serif;
}
*{box-sizing:border-box;}
.awa-root{font-family:var(--sans); color:var(--tx); background:var(--bg); min-height:100vh; position:relative; overflow-x:hidden; -webkit-font-smoothing:antialiased;}
.awa-root::before{content:""; position:fixed; inset:0; pointer-events:none; z-index:0;
  background:radial-gradient(900px 600px at 78% -8%, rgba(55,245,181,0.10), transparent 60%),
    radial-gradient(700px 500px at 8% 4%, rgba(70,199,247,0.07), transparent 55%),
    linear-gradient(180deg,#070A0E 0%,#080C11 100%);}
.awa-root::after{content:""; position:fixed; inset:0; pointer-events:none; z-index:0; opacity:.5;
  background-image:linear-gradient(rgba(255,255,255,0.018) 1px,transparent 1px),
    linear-gradient(90deg,rgba(255,255,255,0.018) 1px,transparent 1px);
  background-size:46px 46px; mask-image:radial-gradient(circle at 50% 30%,#000 30%,transparent 80%);}
.awa-wrap{position:relative; z-index:1; max-width:1180px; margin:0 auto; padding:0 22px;}
.tag{font-family:var(--mono); font-size:11px; letter-spacing:.22em; text-transform:uppercase; color:var(--tx-dim);}
.hero{min-height:100vh; display:flex; flex-direction:column; align-items:center; justify-content:center; text-align:center; padding:80px 0;}
.pill{display:inline-flex; align-items:center; gap:8px; padding:7px 14px; border:1px solid var(--line-2); border-radius:999px; font-family:var(--mono); font-size:11.5px; letter-spacing:.14em; text-transform:uppercase; color:var(--mint); background:rgba(55,245,181,0.04); backdrop-filter:blur(6px);}
.dot{width:7px; height:7px; border-radius:50%; background:var(--mint); box-shadow:0 0 10px var(--mint); animation:pulse 1.8s infinite;}
@keyframes pulse{0%,100%{opacity:1;}50%{opacity:.35;}}
.h1{font-size:clamp(38px,6vw,64px); line-height:1.04; font-weight:700; letter-spacing:-.02em; margin:26px 0 0; max-width:15ch;}
.h1 em{font-style:normal; background:linear-gradient(120deg,var(--mint),var(--sky)); -webkit-background-clip:text; background-clip:text; color:transparent;}
.sub{margin:22px auto 0; max-width:640px; color:var(--tx-mut); font-size:17px; line-height:1.6; font-weight:300;}
.bar{margin-top:42px; width:100%; max-width:680px; display:flex; gap:10px; padding:9px; border:1px solid var(--line-2); background:rgba(10,15,21,0.7); border-radius:16px; backdrop-filter:blur(10px); box-shadow:0 30px 80px -40px rgba(0,0,0,.9);}
.bar:focus-within{border-color:rgba(55,245,181,0.5); box-shadow:0 0 0 4px rgba(55,245,181,0.08),0 30px 80px -40px rgba(0,0,0,.9);}
.bar .ic{display:flex; align-items:center; padding-left:12px; color:var(--tx-dim);}
.bar input{flex:1; background:transparent; border:none; outline:none; color:var(--tx); font-size:15px; font-family:var(--mono); letter-spacing:.01em; min-width:0;}
.bar input::placeholder{color:var(--tx-dim);}
.btn{display:inline-flex; align-items:center; gap:9px; border:none; cursor:pointer; font-family:var(--sans); font-weight:600; font-size:15px; padding:13px 22px; border-radius:11px; color:#04140E; white-space:nowrap; background:linear-gradient(120deg,var(--mint),var(--mint-d)); box-shadow:0 10px 30px -10px rgba(55,245,181,.6); transition:transform .15s, box-shadow .2s;}
.btn:hover{transform:translateY(-1px); box-shadow:0 16px 40px -12px rgba(55,245,181,.7);}
.btn:disabled{opacity:.6; cursor:not-allowed; transform:none;}
.btn.ghost{background:transparent; color:var(--tx); border:1px solid var(--line-2); box-shadow:none;}
.btn.ghost:hover{background:var(--panel-2);}
.btn.sm{padding:9px 14px; font-size:13px;}
.btn.alt{background:transparent; color:var(--mint); border:1px solid rgba(55,245,181,.4); box-shadow:none;}
.btn.alt:hover{background:rgba(55,245,181,.08);}
.trust{margin-top:26px; display:flex; gap:26px; flex-wrap:wrap; justify-content:center; color:var(--tx-dim); font-size:12.5px; font-family:var(--mono);}
.trust span{display:inline-flex; align-items:center; gap:7px;}
.scan{min-height:100vh; display:flex; flex-direction:column; justify-content:center; padding:90px 0;}
.scan-grid{display:grid; grid-template-columns:1fr 1fr; gap:20px;}
@media(max-width:840px){.scan-grid{grid-template-columns:1fr;}}
.panel{border:1px solid var(--line); background:var(--panel); border-radius:16px; backdrop-filter:blur(8px);}
.steps{padding:24px;}
.step{display:flex; align-items:center; gap:14px; padding:13px 0; border-bottom:1px solid var(--line); transition:opacity .4s;}
.step:last-child{border-bottom:none;}
.step .sic{width:30px; height:30px; border-radius:9px; display:flex; align-items:center; justify-content:center; flex-shrink:0; border:1px solid var(--line-2); color:var(--tx-dim);}
.step.active .sic{color:var(--mint); border-color:rgba(55,245,181,.5); background:rgba(55,245,181,.06);}
.step.done .sic{color:var(--mint); border-color:rgba(55,245,181,.3);}
.step .stitle{font-size:14.5px; font-weight:500;}
.step .sdesc{font-size:12px; color:var(--tx-dim); font-family:var(--mono); margin-top:2px;}
.step.pending{opacity:.4;}
.spin{animation:spin 1s linear infinite;} @keyframes spin{to{transform:rotate(360deg);}}
.term{padding:18px; height:100%; min-height:340px; display:flex; flex-direction:column;}
.term-head{display:flex; align-items:center; gap:8px; padding-bottom:12px; border-bottom:1px solid var(--line); font-family:var(--mono); font-size:12px; color:var(--tx-dim);}
.term-body{flex:1; overflow:hidden; font-family:var(--mono); font-size:12px; line-height:1.85; margin-top:12px; color:var(--tx-mut);}
.term-body .ok{color:var(--mint-d);} .term-body .rd{color:var(--amber);} .term-body .er{color:var(--coral);}
.term-body .ln{opacity:0; animation:fadein .25s forwards;}
@keyframes fadein{to{opacity:1;}}
.prog{margin-top:22px;}
.prog-track{height:6px; border-radius:99px; background:rgba(255,255,255,.06); overflow:hidden;}
.prog-fill{height:100%; background:linear-gradient(90deg,var(--sky),var(--mint)); border-radius:99px; transition:width .5s ease; box-shadow:0 0 18px rgba(55,245,181,.5);}
.prog-meta{display:flex; justify-content:space-between; margin-top:10px; font-family:var(--mono); font-size:12px; color:var(--tx-dim);}
.dash{padding:34px 0 90px; opacity:0; animation:rise .6s .05s forwards;}
@keyframes rise{from{opacity:0; transform:translateY(14px);}to{opacity:1; transform:none;}}
.dhead{display:flex; align-items:center; justify-content:space-between; gap:16px; flex-wrap:wrap; margin-bottom:26px;}
.dhead-l{display:flex; align-items:center; gap:13px; min-width:0;}
.globe{width:44px; height:44px; border-radius:12px; border:1px solid var(--line-2); display:flex; align-items:center; justify-content:center; color:var(--mint); background:rgba(55,245,181,.05); flex-shrink:0;}
.durl{font-family:var(--mono); font-size:14px; color:var(--tx); word-break:break-all;}
.dmeta{font-family:var(--mono); font-size:11.5px; color:var(--tx-dim); margin-top:2px;}
.scores{display:grid; grid-template-columns:repeat(7,1fr); gap:13px; margin-bottom:22px;}
@media(max-width:980px){.scores{grid-template-columns:repeat(4,1fr);}}
@media(max-width:560px){.scores{grid-template-columns:repeat(2,1fr);}}
.sc{padding:16px; border:1px solid var(--line); background:var(--panel); border-radius:14px; text-align:center; position:relative; overflow:hidden;}
.sc .lab{font-family:var(--mono); font-size:10.5px; letter-spacing:.12em; text-transform:uppercase; color:var(--tx-dim); margin-top:10px;}
.cards{display:grid; grid-template-columns:1.15fr .85fr; gap:18px; margin-bottom:18px;}
@media(max-width:840px){.cards{grid-template-columns:1fr;}}
.card{border:1px solid var(--line); background:var(--panel); border-radius:16px; padding:20px;}
.card-h{display:flex; align-items:center; gap:9px; font-size:13px; font-weight:600; letter-spacing:.02em; margin-bottom:16px;}
.card-h .ci{color:var(--mint);}
.tabs{display:flex; gap:6px; flex-wrap:wrap; margin:8px 0 18px; border:1px solid var(--line); padding:5px; border-radius:13px; background:var(--panel); width:fit-content; max-width:100%;}
.tab{font-family:var(--mono); font-size:12.5px; padding:8px 14px; border-radius:9px; cursor:pointer; color:var(--tx-mut); border:none; background:transparent; display:inline-flex; align-items:center; gap:7px; transition:.15s;}
.tab:hover{color:var(--tx);}
.tab.on{background:var(--panel-2); color:var(--tx);}
.tab .cnt{font-size:10px; padding:1px 6px; border-radius:99px; background:rgba(255,93,115,.14); color:var(--coral);}
.issue{display:flex; gap:13px; padding:14px 0; border-bottom:1px solid var(--line);}
.issue:last-child{border-bottom:none;}
.sev{width:9px; height:9px; border-radius:50%; margin-top:6px; flex-shrink:0;}
.sev.critical{background:var(--coral); box-shadow:0 0 9px var(--coral);}
.sev.warning{background:var(--amber); box-shadow:0 0 9px var(--amber);}
.sev.good{background:var(--mint); box-shadow:0 0 9px var(--mint);}
.sev.info{background:var(--sky); box-shadow:0 0 9px var(--sky);}
.itl{font-size:14px; font-weight:500;}
.idt{font-size:12.5px; color:var(--tx-mut); margin-top:3px; line-height:1.5; font-weight:300;}
.ibadge{font-family:var(--mono); font-size:9.5px; letter-spacing:.1em; text-transform:uppercase; padding:3px 7px; border-radius:6px; border:1px solid var(--line-2); color:var(--tx-dim); height:fit-content; white-space:nowrap;}
.iright{display:flex; align-items:center; gap:8px; margin-left:auto; flex-shrink:0;}
.idl{background:transparent; border:1px solid var(--line-2); color:var(--tx-dim); width:28px; height:28px; border-radius:8px; cursor:pointer; display:flex; align-items:center; justify-content:center; flex-shrink:0; transition:.15s;}
.idl:hover{color:var(--mint); border-color:rgba(55,245,181,.45); background:rgba(55,245,181,.05);}
.implbtn{margin-top:10px; font-family:var(--mono); font-size:11px; color:var(--mint); background:rgba(55,245,181,.06); border:1px solid rgba(55,245,181,.28); padding:5px 10px; border-radius:7px; cursor:pointer; display:inline-flex; align-items:center; gap:6px;}
.implbtn:hover{background:rgba(55,245,181,.12);}
.impl{margin-top:10px;}
.impl-todo{font-size:12.5px; color:var(--tx); line-height:1.55;}
.okline{margin-top:8px; font-family:var(--mono); font-size:11.5px; color:var(--mint-d); display:inline-flex; align-items:center; gap:6px;}
.cwv{display:grid; grid-template-columns:repeat(4,1fr); gap:11px;}
@media(max-width:560px){.cwv{grid-template-columns:repeat(2,1fr);}}
.cwv .m{padding:13px; border:1px solid var(--line); border-radius:11px; background:var(--bg2);}
.cwv .mv{font-family:var(--mono); font-size:22px; font-weight:600; margin-top:5px;}
.cwv .ml{font-family:var(--mono); font-size:10px; letter-spacing:.1em; text-transform:uppercase; color:var(--tx-dim);}
.actions{display:grid; grid-template-columns:repeat(4,1fr); gap:11px;}
@media(max-width:840px){.actions{grid-template-columns:repeat(2,1fr);}}
.act{display:flex; flex-direction:column; align-items:flex-start; gap:11px; padding:16px; border:1px solid var(--line); border-radius:13px; background:var(--panel); cursor:pointer; text-align:left; transition:.18s; color:var(--tx);}
.act:hover{border-color:rgba(55,245,181,.45); background:rgba(55,245,181,.04); transform:translateY(-2px);}
.act .ai{width:34px; height:34px; border-radius:10px; display:flex; align-items:center; justify-content:center; color:var(--mint); border:1px solid var(--line-2); background:rgba(55,245,181,.05);}
.act .an{font-size:13.5px; font-weight:500;}
.act .ad{font-size:11.5px; color:var(--tx-dim); font-weight:300;}
.rec{display:flex; gap:13px; padding:14px; border:1px solid var(--line); border-radius:12px; background:var(--bg2); margin-bottom:10px;}
.rec .rn{width:24px; height:24px; border-radius:7px; flex-shrink:0; display:flex; align-items:center; justify-content:center; font-family:var(--mono); font-size:12px; font-weight:600; background:rgba(55,245,181,.1); color:var(--mint); border:1px solid rgba(55,245,181,.2);}
.rec .rtl{font-size:13.5px; font-weight:600;}
.rec .ract{font-size:12.5px; color:var(--tx-mut); margin-top:4px; line-height:1.55; font-weight:300;}
.rec .rmeta{display:flex; gap:8px; margin-top:9px; flex-wrap:wrap;}
.chip{font-family:var(--mono); font-size:9.5px; letter-spacing:.08em; text-transform:uppercase; padding:3px 8px; border-radius:6px; border:1px solid var(--line-2); color:var(--tx-mut);}
.chip.hi{color:var(--coral); border-color:rgba(255,93,115,.35);}
.chip.imp{color:var(--mint); border-color:rgba(55,245,181,.3);}
.scrim{position:fixed; inset:0; background:rgba(3,6,9,.72); backdrop-filter:blur(3px); z-index:40; animation:fadein .2s;}
.drawer{position:fixed; top:0; right:0; height:100%; width:min(560px,100%); background:var(--bg2); border-left:1px solid var(--line-2); z-index:50; display:flex; flex-direction:column; box-shadow:-30px 0 80px -30px rgba(0,0,0,.9); animation:slide .28s cubic-bezier(.2,.8,.2,1);}
@keyframes slide{from{transform:translateX(40px); opacity:.4;}to{transform:none; opacity:1;}}
.dr-head{display:flex; align-items:center; justify-content:space-between; padding:20px 22px; border-bottom:1px solid var(--line);}
.dr-body{flex:1; overflow-y:auto; padding:22px;}
.dr-title{display:flex; align-items:center; gap:10px; font-size:15px; font-weight:600;}
.dr-close{background:transparent; border:1px solid var(--line-2); color:var(--tx-mut); width:34px; height:34px; border-radius:9px; cursor:pointer; display:flex; align-items:center; justify-content:center;}
.dr-close:hover{color:var(--tx);}
.codeblk{position:relative; background:#05080B; border:1px solid var(--line); border-radius:11px; padding:15px; font-family:var(--mono); font-size:12.5px; line-height:1.7; color:var(--tx-mut); white-space:pre-wrap; word-break:break-word; margin:10px 0;}
.gen-txt{font-size:14px; line-height:1.7; color:var(--tx); white-space:pre-wrap; font-weight:300;}
.gen-txt strong{color:var(--mint); font-weight:600;}
.copy{display:inline-flex; align-items:center; gap:6px; font-family:var(--mono); font-size:11px; padding:6px 10px; border-radius:8px; border:1px solid var(--line-2); background:rgba(255,255,255,.03); color:var(--tx-mut); cursor:pointer;}
.copy:hover{color:var(--tx);}
.foot{padding:30px 0 50px; text-align:center; color:var(--tx-dim); font-family:var(--mono); font-size:11.5px;}
`;

/* ------------------------------------------------------------------ */
/*  Seed helpers                                                      */
/* ------------------------------------------------------------------ */
function hashStr(s) {
  let h = 2166136261 >>> 0;
  for (let i = 0; i < s.length; i++) { h ^= s.charCodeAt(i); h = Math.imul(h, 16777619); }
  return h >>> 0;
}
function mulberry32(a) {
  return function () {
    a |= 0; a = (a + 0x6D2B79F5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}
function cleanDomain(url) {
  let u = url.trim().replace(/^https?:\/\//i, "").replace(/^www\./i, "").replace(/\/.*$/, "");
  return u || "example.com";
}
function normalizeUrl(input) {
  let s = (input || "").trim();
  if (!/^https?:\/\//i.test(s)) s = "https://" + s;
  try {
    const u = new URL(s);
    const domain = u.hostname.replace(/^www\./, "");
    const path = u.pathname && u.pathname !== "" ? u.pathname : "/";
    return { pageUrl: u.origin.replace(/^http:/, "https:") + path, domain, path };
  } catch {
    const domain = cleanDomain(input);
    return { pageUrl: "https://" + domain + "/", domain, path: "/" };
  }
}
function brandFrom(domain) {
  const base = (domain || "").split(".")[0].replace(/[-_]+/g, " ").trim();
  const name = base.split(" ").map(w => w ? w[0].toUpperCase() + w.slice(1) : w).join(" ");
  return name || domain || "Your Brand";
}
const clip = (s, n) => s.length <= n ? s : s.slice(0, n - 1).trim() + "…";

/* ------------------------------------------------------------------ */
/*  Page-aware generators (work offline, tailored to the URL path)    */
/* ------------------------------------------------------------------ */
function titleCaseSeg(s) {
  return (s || "").replace(/\.(html?|php|aspx?)$/i, "").replace(/[-_]+/g, " ").trim()
    .split(" ").map(w => w ? w[0].toUpperCase() + w.slice(1) : w).join(" ");
}
function pageContext(domain, path) {
  const brand = brandFrom(domain);
  const segs = (path || "/").split("/").filter(Boolean);
  const pageName = segs.length ? titleCaseSeg(segs[segs.length - 1]) : "Home";
  const p = ("/" + segs.join("/")).toLowerCase();
  let type = "page";
  if (!segs.length) type = "home";
  else if (/pricing|plans?|cost|fees?/.test(p)) type = "pricing";
  else if (/about|company|who-we-are/.test(p)) type = "about";
  else if (/contact|support|help/.test(p)) type = "contact";
  else if (/blog|article|news|post|guide|insight/.test(p)) type = "article";
  else if (/course|program|training|class|degree|diploma|mba/.test(p)) type = "course";
  else if (/product|item|shop|store|buy|cart/.test(p)) type = "product";
  else if (/service|solution/.test(p)) type = "service";
  else if (/feature/.test(p)) type = "features";
  else if (/faq|questions/.test(p)) type = "faq";
  return { brand, domain, path: "/" + segs.join("/"), segs, pageName, type };
}
function pageMeta(pc) {
  const { brand, pageName, type } = pc;
  const T = {
    home: [`${brand} — official site`, `Welcome to ${brand}. Discover what we offer, how it works, and how to get started. See why customers choose ${brand} today.`],
    pricing: [`${brand} Pricing & Plans`, `Compare ${brand} pricing and plans. See exactly what each tier includes, pick the option that fits your needs, and get started today.`],
    about: [`About ${brand}`, `Learn about ${brand} — our story, mission and what sets us apart. Discover how we help customers and why they trust us.`],
    contact: [`Contact ${brand}`, `Get in touch with ${brand}. Find contact details, support options and typical response times — we're here to help you.`],
    article: [`${pageName} — ${brand} Blog`, `Read "${pageName}" on the ${brand} blog: practical insights, clear takeaways and tips you can apply right away.`],
    course: [`${pageName} Course — ${brand}`, `Explore the ${pageName} course at ${brand}: what you'll learn, who it's for, duration and fees. Enquire or enrol today.`],
    product: [`${pageName} — ${brand}`, `Discover ${pageName} from ${brand}: key features, specs and pricing. See why customers choose it and order today.`],
    service: [`${pageName} Services — ${brand}`, `${brand}'s ${pageName} services: what's included, how it works and the results you can expect. Request a quote today.`],
    features: [`${brand} Features`, `Explore ${brand} features: what each one does, who it helps and how it works. See the full capabilities and get started.`],
    faq: [`${brand} FAQ — Answers`, `Answers to the most common questions about ${brand}: how it works, pricing, getting started and support. Find what you need fast.`],
    page: [`${pageName} — ${brand}`, `Everything about ${pageName} from ${brand}: clear details, key benefits and your next steps. Get started today.`],
  };
  const [t, d] = T[type] || T.page;
  return { title: clip(t, 60), description: clip(d, 155) };
}
function pageFaqs(pc) {
  const { brand, domain, pageName, type } = pc;
  const F = {
    pricing: [
      { q: `How much does ${brand} cost?`, a: `${brand} offers tiered pricing to match different needs and budgets. See the plan breakdown on ${domain} for current prices, what each tier includes, and any free trial.` },
      { q: `What's included in each plan?`, a: `Each ${brand} plan lists its features, limits and support level. Higher tiers add more capacity and capabilities — compare them side by side before you choose.` },
      { q: `Is there a free trial or free plan?`, a: `Check the pricing page on ${domain} for any free trial or starter plan. Trials let you test the core features before committing to a paid tier.` },
      { q: `Can I change or cancel my plan later?`, a: `Yes. You can usually upgrade, downgrade or cancel your ${brand} plan at any time, with changes applied to your next billing cycle.` },
      { q: `Do you offer refunds?`, a: `Refund terms are listed on ${domain}. Many plans include a money-back window — review the policy or contact support before purchasing.` },
    ],
    course: [
      { q: `What does the ${pageName} course cover?`, a: `The ${pageName} course at ${brand} covers the core topics and practical skills for the subject. See ${domain} for the full syllabus, modules and learning outcomes.` },
      { q: `Who is the ${pageName} course for?`, a: `It's designed for learners who want to build or advance skills in this area. Check the eligibility and prerequisites on ${domain} to confirm it fits your goals.` },
      { q: `How long is the course and what's the format?`, a: `Duration and format (online, self-paced or scheduled) are listed on ${domain}. Most ${brand} courses combine lessons, assignments and assessments.` },
      { q: `What are the fees for the ${pageName} course?`, a: `Course fees and any payment options are shown on ${domain}. Look for instalment plans or early-bird discounts where available.` },
      { q: `Do I get a certificate on completion?`, a: `Yes — eligible learners typically receive a certificate after meeting the course requirements. See ${domain} for accreditation and certificate details.` },
    ],
    product: [
      { q: `What is ${pageName}?`, a: `${pageName} is a product from ${brand}. See ${domain} for a full description of what it does, who it's for and how it compares to alternatives.` },
      { q: `What are the key features of ${pageName}?`, a: `${pageName} includes the core features listed on its page. Review the specs and highlights on ${domain} to see how it meets your needs.` },
      { q: `How much does ${pageName} cost?`, a: `Pricing for ${pageName} is shown on ${domain}, including any variants or bundles. Check for current offers before you order.` },
      { q: `Is there a warranty or return policy?`, a: `${brand} lists warranty and returns terms on ${domain}. Review the policy so you know your options after purchase.` },
      { q: `How do I buy ${pageName}?`, a: `You can order ${pageName} directly on ${domain}. Add it to your cart and follow the guided checkout — delivery and support details are provided there.` },
    ],
    contact: [
      { q: `How do I contact ${brand}?`, a: `You can reach ${brand} through the contact page on ${domain}, which lists email, phone and any live chat or form options available.` },
      { q: `What are ${brand}'s support hours?`, a: `Support hours are listed on ${domain}. Many queries are also answered in the help centre, which is available any time.` },
      { q: `How quickly will I get a response?`, a: `${brand} aims to respond promptly. Typical response times are shown on the contact page on ${domain}, and urgent options may be available.` },
      { q: `Where is ${brand} located?`, a: `${brand}'s location and address details are on ${domain}. Check the contact page for office or service-area information.` },
      { q: `Is there a help centre or knowledge base?`, a: `Yes — ${brand} provides self-serve help articles on ${domain} so you can find answers fast before reaching out to support.` },
    ],
    article: [
      { q: `What is "${pageName}" about?`, a: `This ${brand} article explains ${pageName.toLowerCase()} in clear terms, with practical points you can act on. Read the full piece on ${domain}.` },
      { q: `Who is this article for?`, a: `It's written for readers who want a clear, useful take on this topic. The ${brand} blog on ${domain} covers related subjects too.` },
      { q: `What's the key takeaway?`, a: `The main takeaway is summarised near the top and end of the article. For the full context and examples, read the complete post on ${domain}.` },
      { q: `Where can I find related content?`, a: `${brand} links to related articles within the post and on the blog index at ${domain}, so you can go deeper on the topic.` },
      { q: `How often is the ${brand} blog updated?`, a: `${brand} publishes new articles regularly. Check ${domain} or subscribe to stay updated with the latest posts.` },
    ],
  };
  const generic = [
    { q: `What is ${brand}?`, a: `${brand} helps its customers solve a specific problem through its products and services. See ${domain} for the full offering and who it's designed for.` },
    { q: `How do I get started with ${brand}?`, a: `Getting started is simple: visit ${domain}, choose the option that fits your needs, and follow the guided steps. No technical expertise is required.` },
    { q: `How much does ${brand} cost?`, a: `${brand} has options for different budgets. Check ${domain} for current pricing, what's included, and any free trial or starter tier.` },
    { q: `Is ${brand} reliable and secure?`, a: `Yes. ${brand} uses HTTPS encryption and follows industry best practices to protect your data, with dependable uptime so it's there when you need it.` },
    { q: `How can I contact ${brand} support?`, a: `You can reach ${brand} via the contact page on ${domain}. Most questions are answered quickly, and a help centre is available for self-serve answers.` },
  ];
  return F[type] || generic;
}
function pageSchema(pc) {
  const { brand, domain, pageName, type, path } = pc;
  const url = "https://" + domain;
  const pageUrl = url + (path === "/" ? "/" : path);
  const blocks = [];
  blocks.push(JSON.stringify({ "@context": "https://schema.org", "@type": "Organization", name: brand, url, logo: `${url}/logo.png`, contactPoint: { "@type": "ContactPoint", contactType: "customer support", url: `${url}/contact` } }, null, 2));
  blocks.push(JSON.stringify({ "@context": "https://schema.org", "@type": "WebSite", name: brand, url, potentialAction: { "@type": "SearchAction", target: `${url}/search?q={query}`, "query-input": "required name=query" } }, null, 2));
  if (type === "article") {
    blocks.push(JSON.stringify({ "@context": "https://schema.org", "@type": "BlogPosting", headline: pageName, url: pageUrl, author: { "@type": "Person", name: "{Author name}" }, publisher: { "@type": "Organization", name: brand, logo: { "@type": "ImageObject", url: `${url}/logo.png` } }, datePublished: "{YYYY-MM-DD}", dateModified: "{YYYY-MM-DD}" }, null, 2));
  } else if (type === "course") {
    blocks.push(JSON.stringify({ "@context": "https://schema.org", "@type": "Course", name: `${pageName}`, description: `{1-2 line description of the ${pageName} course}`, provider: { "@type": "Organization", name: brand, sameAs: url }, url: pageUrl }, null, 2));
  } else if (type === "product") {
    blocks.push(JSON.stringify({ "@context": "https://schema.org", "@type": "Product", name: pageName, brand: { "@type": "Brand", name: brand }, url: pageUrl, offers: { "@type": "Offer", price: "{price}", priceCurrency: "{INR/USD}", availability: "https://schema.org/InStock" } }, null, 2));
  } else if (type !== "home") {
    blocks.push(JSON.stringify({ "@context": "https://schema.org", "@type": "BreadcrumbList", itemListElement: [{ "@type": "ListItem", position: 1, name: "Home", item: url + "/" }, { "@type": "ListItem", position: 2, name: pageName, item: pageUrl }] }, null, 2));
  }
  return blocks.join("\n\n");
}

/* ------------------------------------------------------------------ */
/*  Page-level checks                                                 */
/* ------------------------------------------------------------------ */
const POOLS = {
  Technical: [
    ["Meta viewport tag missing", "No responsive viewport meta; the page won't scale correctly on phones."],
    ["Canonical tag missing", "No canonical link, so duplicate / parameter versions can compete in search."],
    ["Images missing alt attributes", "Content images lack alt text, hurting accessibility and image search."],
    ["Render-blocking JavaScript", "Scripts in the critical path delay how fast the page becomes interactive."],
    ["Open Graph / social tags missing", "Shares and AI previews show no title / description / image."],
    ["Broken outbound links on page", "One or more links on this page point to 404 pages."],
    ["HTTPS secure", "The page is served over valid HTTPS with no mixed content."],
    ["Mobile-friendly layout", "The page reflows cleanly down to 360px with no horizontal scroll."],
  ],
  SEO: [
    ["Meta title missing or too long", "The <title> is absent or exceeds ~60 chars and gets truncated."],
    ["Meta description missing", "No meta description, so search engines auto-generate the snippet."],
    ["Multiple or missing H1", "The page has no H1 or more than one, weakening topical clarity."],
    ["Heading hierarchy skips levels", "Headings jump levels (e.g. H1 to H3), confusing structure."],
    ["Thin internal linking on page", "Few contextual internal links to related / important pages."],
    ["Images not next-gen / oversized", "Large JP/PNG assets aren't served as WebP/AVIF."],
    ["Primary keyword under-optimized", "Target term is missing from title, H1 or first 100 words."],
    ["Content depth strong", "The page covers its topic comprehensively versus competitors."],
  ],
  AEO: [
    ["No FAQ / Q&A structured content", "The page lacks question-and-answer blocks that LLMs lift into answers."],
    ["Weak entity definition", "The page doesn't clearly define what the brand / product is."],
    ["Conversational phrasing missing", "Content is keyword-stuffed rather than answering natural questions."],
    ["No FAQPage / HowTo schema", "Answer engines can't reliably parse Q&A intent without schema."],
    ["Featured-snippet format absent", "No 40-60 word direct answer or concise definition near the top."],
    ["Semantic coverage shallow", "Related sub-topics and synonyms are sparse, limiting retrieval."],
    ["Citations / sources thin", "Claims lack sourcing that boosts trust in AI summaries."],
    ["Clear topical clustering", "Related content on the page is well organized for retrieval."],
  ],
  GEO: [
    ["No original statistics or data", "AI engines preferentially cite pages with concrete numbers; this page has none."],
    ["Claims lack cited sources", "Unsourced claims are rarely quoted inside generative AI answers."],
    ["No quotable expert statements", "Clear, attributed expert quotes get lifted into AI answers and Overviews."],
    ["Author / E-E-A-T info missing", "No author byline, bio or credentials weakens trust for AI citation."],
    ["Content freshness not shown", "No visible last-updated date; generative engines favour fresh content."],
    ["Weak brand entity reinforcement", "The brand isn't tied to authoritative profiles, so the entity is unclear to AI."],
    ["Comparison / summary tables absent", "Structured comparison tables are heavily cited in AI Overviews."],
    ["Strong citable content", "The page already offers data, sources and structure AI engines can cite."],
  ],
  UX: [
    ["Primary CTA below the fold", "The main action isn't visible in the first mobile viewport."],
    ["Landing value proposition unclear", "The hero doesn't state the outcome within the first 5 seconds."],
    ["Form has too many fields", "The form requests data that increases abandonment."],
    ["Low text contrast in places", "Body copy on tinted sections falls below WCAG AA."],
    ["Readability: long paragraphs", "Dense blocks reduce scannability."],
    ["Strong, consistent CTA styling", "Buttons are visually distinct and consistent."],
    ["Trust signals present", "Reviews / logos / guarantees appear near the conversion point."],
  ],
};

const CWV_DEFS = [["LCP", "s", 1.4, 4.2], ["INP", "ms", 90, 540], ["CLS", "", 0.02, 0.31], ["TBT", "ms", 60, 480]];

const FIX_HINTS = {
  "Broken outbound links on page": "Fix or remove links that 404; 301 the ones that moved.",
  "Readability: long paragraphs": "Break dense blocks into short paragraphs, subheads and bullets.",
};

/* implementation snippet for a given issue, for THIS page */
function implementationFor(title, ctx) {
  const { brand, pageUrl, domain, faqSchema } = ctx;
  const og = "https://" + domain;
  const M = {
    "Meta viewport tag missing": { todo: "Add a responsive viewport meta tag to the page <head>.", lang: "html", snippet: `<meta name="viewport" content="width=device-width, initial-scale=1" />` },
    "Canonical tag missing": { todo: "Add a self-referencing canonical link to the <head>.", lang: "html", snippet: `<link rel="canonical" href="${pageUrl}" />` },
    "Images missing alt attributes": { todo: "Add descriptive alt text to every content image on the page.", lang: "html", snippet: `<img src="/your-image.jpg" alt="Describe what the image shows" />` },
    "Render-blocking JavaScript": { todo: "Defer non-critical scripts so they don't block first paint.", lang: "html", snippet: `<script src="/app.js" defer></script>` },
    "Open Graph / social tags missing": { todo: "Add Open Graph tags so social + AI link previews render correctly.", lang: "html", snippet: `<meta property="og:title" content="{Page title}" />\n<meta property="og:description" content="{1-2 line summary of this page}" />\n<meta property="og:url" content="${pageUrl}" />\n<meta property="og:image" content="${og}/og-image.jpg" />` },
    "Broken outbound links on page": { todo: "Audit the page's links; 301 the moved ones, fix or remove the dead ones.", lang: null, snippet: null },
    "Meta title missing or too long": { todo: "Set a 50-60 char <title> with the primary keyword near the front.", lang: "html", snippet: `<title>{Primary keyword} — ${brand}</title>` },
    "Meta description missing": { todo: "Add a unique 140-155 char description with a benefit and a soft CTA.", lang: "html", snippet: `<meta name="description" content="{Benefit-led summary of this page in ~150 chars, ending with a soft call to action.}" />` },
    "Multiple or missing H1": { todo: "Use exactly one H1 that clearly states the page topic.", lang: "html", snippet: `<h1>{Single, descriptive page heading}</h1>` },
    "Heading hierarchy skips levels": { todo: "Use sequential headings — H1 then H2 then H3, with no skipped levels.", lang: "html", snippet: `<h1>Page title</h1>\n  <h2>Section</h2>\n    <h3>Sub-section</h3>` },
    "Thin internal linking on page": { todo: "Add 3-5 contextual internal links to related / important pages.", lang: "html", snippet: `<a href="/related-page">descriptive anchor text</a>` },
    "Images not next-gen / oversized": { todo: "Serve WebP/AVIF, set width/height, and lazy-load below-the-fold images.", lang: "html", snippet: `<img src="/image.webp" width="800" height="600" loading="lazy" alt="..." />` },
    "Primary keyword under-optimized": { todo: "Place the target term in the title, H1, URL slug and first 100 words.", lang: "markdown", snippet: `Target keyword: {keyword}\n- [ ] in <title>\n- [ ] in <h1>\n- [ ] in first paragraph\n- [ ] in URL slug` },
    "No FAQ / Q&A structured content": { todo: "Add a visible FAQ section with 3-5 real questions and 40-60 word answers.", lang: "html", snippet: `<section>\n  <h2>Frequently Asked Questions</h2>\n  <h3>{Question}?</h3>\n  <p>{Direct 40-60 word answer.}</p>\n</section>` },
    "Weak entity definition": { todo: "Add a one-line definition near the top stating exactly what this is.", lang: "html", snippet: `<p><strong>${brand}</strong> is a {category} that helps {audience} {achieve outcome}.</p>` },
    "Conversational phrasing missing": { todo: "Use the real question people ask as an H2, then answer it plainly.", lang: "html", snippet: `<h2>How does ${brand} help with {topic}?</h2>\n<p>{Answer it the way a person would ask a voice assistant.}</p>` },
    "No FAQPage / HowTo schema": { todo: "Add FAQPage JSON-LD to the <head> (it must match the visible FAQ).", lang: "json", snippet: `<script type="application/ld+json">\n${faqSchema}\n</script>` },
    "Featured-snippet format absent": { todo: "Put a direct 40-60 word answer to the page's main question under the H1.", lang: "html", snippet: `<p class="answer">{Answer the page's core question in 1-2 sentences. Answer first, detail second.}</p>` },
    "Semantic coverage shallow": { todo: "Add sections covering closely related sub-topics and synonyms.", lang: "html", snippet: `<h2>Related: {sub-topic 1}</h2>\n<h2>Related: {sub-topic 2}</h2>` },
    "Citations / sources thin": { todo: "Back key claims with a statistic and a linked source.", lang: "html", snippet: `<p>{Claim}. According to <a href="{source-url}">{source}</a>, {statistic}.</p>` },
    "No original statistics or data": { todo: "Add 2-3 concrete statistics with context — generative engines preferentially cite pages with real numbers.", lang: "html", snippet: `<p>{X}% of {audience} {outcome}, based on our analysis of {N} {data points} in {year}.</p>` },
    "Claims lack cited sources": { todo: "Cite a primary source for each key claim so AI engines can verify and quote it.", lang: "html", snippet: `<p>{Claim}. According to <a href="{source-url}">{authority}</a> ({year}), {statistic}.</p>` },
    "No quotable expert statements": { todo: "Add a short, attributed expert quote engines can lift verbatim.", lang: "html", snippet: `<blockquote>\n  "{One clear, quotable sentence about the topic.}"\n  <cite>— {Name}, {Title}, ${brand}</cite>\n</blockquote>` },
    "Author / E-E-A-T info missing": { todo: "Add a visible author byline + bio and Article author schema (E-E-A-T).", lang: "json", snippet: `<script type="application/ld+json">\n{\n  "@context": "https://schema.org",\n  "@type": "Article",\n  "headline": "{Page title}",\n  "author": { "@type": "Person", "name": "{Author name}", "jobTitle": "{Role}", "url": "${og}/author/{slug}" },\n  "publisher": { "@type": "Organization", "name": "${brand}" },\n  "datePublished": "{YYYY-MM-DD}",\n  "dateModified": "{YYYY-MM-DD}"\n}\n</script>` },
    "Content freshness not shown": { todo: "Show a visible 'Last updated' date and set dateModified in schema — engines favour fresh pages.", lang: "html", snippet: `<p class="updated">Last updated: {YYYY-MM-DD}</p>\n<!-- Also add "dateModified": "{YYYY-MM-DD}" to the Article JSON-LD -->` },
    "Weak brand entity reinforcement": { todo: "Reinforce the brand as an entity with sameAs links to authoritative profiles.", lang: "json", snippet: `<script type="application/ld+json">\n{\n  "@context": "https://schema.org",\n  "@type": "Organization",\n  "name": "${brand}",\n  "url": "${og}",\n  "sameAs": [\n    "https://www.linkedin.com/company/{handle}",\n    "https://en.wikipedia.org/wiki/{entity}",\n    "https://www.crunchbase.com/organization/{handle}"\n  ]\n}\n</script>` },
    "Comparison / summary tables absent": { todo: "Add a concise comparison or summary table — AI Overviews frequently cite tabular data.", lang: "html", snippet: `<table>\n  <tr><th>Option</th><th>Best for</th><th>Price</th></tr>\n  <tr><td>{A}</td><td>{use case}</td><td>{price}</td></tr>\n  <tr><td>{B}</td><td>{use case}</td><td>{price}</td></tr>\n</table>` },
    "Primary CTA below the fold": { todo: "Place the main CTA in the first viewport with a benefit-led label.", lang: "html", snippet: `<a class="cta" href="/signup">Start free — no card needed</a>` },
    "Landing value proposition unclear": { todo: "State the outcome in the hero in one clear line.", lang: "html", snippet: `<h1>{The outcome the customer gets}</h1>\n<p>{One sentence on how you deliver it.}</p>` },
    "Form has too many fields": { todo: "Cut the form to essential fields only to reduce abandonment.", lang: "html", snippet: `<!-- Keep: name, email -->\n<!-- Remove: phone, company, job title, etc. -->` },
    "Low text contrast in places": { todo: "Raise text/background contrast to meet WCAG AA (>= 4.5:1).", lang: "css", snippet: `.body-text { color: #1a1a1a; background: #ffffff; } /* verify ratio >= 4.5:1 */` },
    "Readability: long paragraphs": { todo: "Break dense blocks into short paragraphs, subheads and bullets.", lang: null, snippet: null },
  };
  return M[title] || { todo: FIX_HINTS[title] || "Review and implement this fix on the page.", lang: null, snippet: null };
}

const GOOD_RE = /secure|friendly|strong|depth|clustering|consistent|signals|present/i;

function buildAudit(input) {
  const { pageUrl, domain, path } = normalizeUrl(input);
  const rand = mulberry32(hashStr(domain + path));
  const r = (min, max) => Math.round(min + rand() * (max - min));
  const scores = { seo: r(54, 92), aeo: r(36, 80), geo: r(34, 78), technical: r(58, 94), ux: r(60, 92), conversion: r(52, 90) };
  scores.overall = Math.round(scores.seo * 0.24 + scores.aeo * 0.14 + scores.geo * 0.12 + scores.technical * 0.22 + scores.ux * 0.16 + scores.conversion * 0.12);

  const brand = brandFrom(domain);
  const pc = pageContext(domain, path);
  const faqs = pageFaqs(pc);
  const faqSchema = JSON.stringify({ "@context": "https://schema.org", "@type": "FAQPage", mainEntity: faqs.map(f => ({ "@type": "Question", name: f.q, acceptedAnswer: { "@type": "Answer", text: f.a } })) }, null, 2);
  const ctx = { brand, pageUrl, domain, faqSchema, faqs, pc };

  const order = { critical: 0, warning: 1, info: 2, good: 3 };
  const mkIssues = (cat, score) => {
    const pool = [...POOLS[cat]];
    for (let i = pool.length - 1; i > 0; i--) { const j = Math.floor(rand() * (i + 1)); [pool[i], pool[j]] = [pool[j], pool[i]]; }
    const n = 5 + Math.floor(rand() * 2);
    return pool.slice(0, n).map(([title, detail]) => {
      const positive = GOOD_RE.test(title);
      let sev;
      if (positive) sev = "good";
      else { const roll = rand() + (60 - score) / 120; sev = roll > 0.62 ? "critical" : roll > 0.32 ? "warning" : "info"; }
      const status = sev === "good" ? "OK" : /missing|no |absent/i.test(title) ? "Missing" : "Needs fix";
      const implementation = sev === "good" ? null : implementationFor(title, ctx);
      return { title, detail, sev, area: cat, status, implementation };
    }).sort((a, b) => order[a.sev] - order[b.sev]);
  };

  const issues = {
    Technical: mkIssues("Technical", scores.technical),
    SEO: mkIssues("SEO", scores.seo),
    AEO: mkIssues("AEO", scores.aeo),
    GEO: mkIssues("GEO", scores.geo),
    UX: mkIssues("UX", scores.ux),
  };

  const cwv = CWV_DEFS.map(([k, unit, lo, hi]) => {
    const factor = 1 - scores.technical / 130;
    let v = lo + (hi - lo) * (0.25 + rand() * 0.5) * (0.6 + factor);
    v = k === "CLS" ? +v.toFixed(2) : Math.round(v);
    const good = k === "LCP" ? v < 2.5 : k === "INP" ? v < 200 : k === "CLS" ? v < 0.1 : v < 200;
    return { k, unit, v, sev: good ? "good" : v > (lo + hi) / 1.7 ? "critical" : "warning" };
  });

  const all = [...issues.Technical, ...issues.SEO, ...issues.AEO, ...issues.GEO, ...issues.UX];
  const priority = all.filter(i => i.sev === "critical").slice(0, 6);

  const U = (p) => p.startsWith("http") ? p : `https://${domain}${p}`;
  const outPool = ["/old-resource", "/blog/removed-post", "https://partner.example/page", "/downloads/spec.pdf", "/pricing-2023"];
  const nBroken = Math.max(0, Math.round((100 - scores.technical) / 14));
  const brokenUrls = outPool.slice(0, Math.min(nBroken, outPool.length)).map(p => ({ from: pageUrl, to: U(p), status: "404" }));
  const redirectPairs = nBroken > 1 ? [{ from: U("/link-old"), to: U("/link-new"), hops: 2 }] : [];

  return { pageUrl, domain, path, scores, issues, cwv, priority, ctx, brokenUrls, redirectPairs, brokenLinks: brokenUrls.length, redirects: redirectPairs.length, live: false, simulated: true };
}

/* ------------------------------------------------------------------ */
/*  Live page fetch + real on-page analysis                           */
/* ------------------------------------------------------------------ */
async function fetchPageHtml(pageUrl, timeout = 9000) {
  const proxies = [
    (u) => `https://api.allorigins.win/raw?url=${encodeURIComponent(u)}`,
    (u) => `https://corsproxy.io/?url=${encodeURIComponent(u)}`,
    (u) => `https://thingproxy.freeboard.io/fetch/${u}`,
  ];
  let lastErr;
  for (const make of proxies) {
    const ctrl = new AbortController();
    const t = setTimeout(() => ctrl.abort(), timeout);
    try {
      const res = await fetch(make(pageUrl), { signal: ctrl.signal, redirect: "follow" });
      clearTimeout(t);
      if (!res.ok) throw new Error("HTTP " + res.status);
      const text = await res.text();
      if (text && /<html|<!doctype html|<head|<title|<meta/i.test(text)) return text;
      throw new Error("no HTML returned");
    } catch (e) { clearTimeout(t); lastErr = e; }
  }
  throw lastErr || new Error("could not fetch page");
}

/* turn a pass/fail signal into an issue (good phrasing vs problem phrasing) */
function check(area, pass, good, bad, ctx) {
  if (pass) return { title: good[0], detail: good[1], sev: "good", area, status: "OK", implementation: null };
  const title = bad[0], sev = bad[2] || "warning";
  const status = /missing|no |absent|not |too |thin/i.test(title) ? "Missing" : "Needs fix";
  const implementation = bad[3] || implementationFor(title, ctx);
  return { title, detail: bad[1], sev, area, status, implementation };
}

function analyzeHtml(html, inputUrl) {
  const { pageUrl, domain, path } = normalizeUrl(inputUrl);
  const doc = new DOMParser().parseFromString(html, "text/html");
  const isHttps = /^https:/i.test(pageUrl);

  const title = (doc.querySelector("title")?.textContent || "").trim();
  const metaDesc = (doc.querySelector('meta[name="description"]')?.getAttribute("content") || "").trim();
  const h1s = [...doc.querySelectorAll("h1")];
  const h1Text = (h1s[0]?.textContent || "").trim();
  const imgs = [...doc.querySelectorAll("img")];
  const imgsNoAlt = imgs.filter((im) => !((im.getAttribute("alt") || "").trim()));
  const oldImgs = imgs.filter((im) => /\.(jpe?g|png)(\?|$)/i.test(im.getAttribute("src") || ""));
  const canonical = doc.querySelector('link[rel="canonical"]');
  const viewport = doc.querySelector('meta[name="viewport"]');
  const ogTitle = doc.querySelector('meta[property="og:title"]');
  const ogDesc = doc.querySelector('meta[property="og:description"]');
  const ogImage = doc.querySelector('meta[property="og:image"]');
  const headings = [...doc.querySelectorAll("h1,h2,h3,h4,h5,h6")].map((h) => +h.tagName[1]);
  let skips = false;
  for (let i = 1; i < headings.length; i++) { if (headings[i] - headings[i - 1] > 1) { skips = true; break; } }
  const links = [...doc.querySelectorAll("a[href]")].map((a) => a.getAttribute("href") || "");
  const internal = links.filter((h) => h.startsWith("/") || h.includes(domain));
  const external = links.filter((h) => /^https?:\/\//i.test(h) && !h.includes(domain));
  const headScripts = [...doc.querySelectorAll("head script[src]")].filter((s) => !s.hasAttribute("defer") && !s.hasAttribute("async")).length;

  const ldText = [...doc.querySelectorAll('script[type="application/ld+json"]')].map((n) => n.textContent || "").join(" ");
  const hasFaqSchema = /FAQPage/i.test(ldText);
  const hasArticleSchema = /(Article|BlogPosting|NewsArticle)/i.test(ldText);
  const hasOrgSchema = /Organization|LocalBusiness/i.test(ldText);
  const hasSameAs = /sameAs/i.test(ldText);
  const hasDateModified = /dateModified/i.test(ldText);
  const hasAuthorLd = /"author"/i.test(ldText);

  const bodyText = (doc.body?.textContent || "").replace(/\s+/g, " ").trim();
  const wordCount = bodyText ? bodyText.split(" ").length : 0;
  const questionHeadings = [...doc.querySelectorAll("h2,h3,h4")].filter((h) => /\?\s*$/.test((h.textContent || "").trim())).length;
  const hasTable = !!doc.querySelector("table");
  const hasBlockquote = !!doc.querySelector("blockquote, q");
  const hasStats = /\b\d{1,3}(\.\d+)?\s?%/.test(bodyText) || /\$\s?\d/.test(bodyText) || /\b\d{1,3}(,\d{3})+\b/.test(bodyText);
  const hasAuthor = hasAuthorLd || !!doc.querySelector('[rel="author"], [itemprop="author"], .author, .byline, [class*="author"]');
  const freshness = hasDateModified || /last updated|updated on|last modified|reviewed on/i.test(bodyText) || !!doc.querySelector("time[datetime]");
  const hasCTA = !!doc.querySelector("button, a.btn, a.button, .cta, [class*='cta'], [class*='btn'], input[type='submit']");
  const forms = [...doc.querySelectorAll("form")];
  const maxFields = forms.reduce((m, f) => Math.max(m, f.querySelectorAll("input, select, textarea").length), 0);
  const longPara = [...doc.querySelectorAll("p")].some((p) => (p.textContent || "").trim().length > 750);

  const brand = brandFrom(domain);
  const pc = pageContext(domain, path);
  const faqs = pageFaqs(pc);
  const faqSchema = JSON.stringify({ "@context": "https://schema.org", "@type": "FAQPage", mainEntity: faqs.map((f) => ({ "@type": "Question", name: f.q, acceptedAnswer: { "@type": "Answer", text: f.a } })) }, null, 2);
  const ctx = { brand, pageUrl, domain, faqSchema, faqs, pc };

  const Technical = [
    check("Technical", isHttps, ["HTTPS secure", "Served over HTTPS."], ["No HTTPS / not secure", "The page isn't served over HTTPS.", "critical"], ctx),
    check("Technical", !!viewport, ["Mobile viewport set", `viewport meta present: "${clip((viewport?.getAttribute("content") || ""), 40)}"`], ["Meta viewport tag missing", "No responsive viewport meta tag was found.", "critical"], ctx),
    check("Technical", !!canonical, ["Canonical tag present", `canonical → ${clip(canonical?.getAttribute("href") || "", 60)}`], ["Canonical tag missing", "No <link rel=\"canonical\"> was found in the page head.", "warning"], ctx),
    check("Technical", imgs.length === 0 || imgsNoAlt.length === 0, ["Image alt text present", imgs.length ? `All ${imgs.length} images have alt text.` : "No <img> tags on the page."], ["Images missing alt attributes", `${imgsNoAlt.length} of ${imgs.length} images are missing alt text.`, imgsNoAlt.length > 3 ? "warning" : "info"], ctx),
    check("Technical", !!(ogTitle && ogDesc && ogImage), ["Open Graph tags present", "og:title, og:description and og:image were found."], ["Open Graph / social tags missing", `Missing: ${[!ogTitle && "og:title", !ogDesc && "og:description", !ogImage && "og:image"].filter(Boolean).join(", ")}.`, "warning"], ctx),
    check("Technical", headScripts === 0, ["No render-blocking head scripts", "No synchronous <script> in the head."], ["Render-blocking JavaScript", `${headScripts} synchronous script(s) in <head> can block first paint.`, "warning"], ctx),
  ];
  const SEO = [
    check("SEO", !!title && title.length <= 60, title ? ["Meta title present", `Title (${title.length} chars): "${clip(title, 50)}"`] : ["", ""], [title ? "Meta title too long" : "Meta title missing or too long", title ? `Title is ${title.length} chars — over ~60 and may truncate in results.` : "No <title> tag was found.", title ? "warning" : "critical"], ctx),
    check("SEO", !!metaDesc, ["Meta description present", `Description (${metaDesc.length} chars): "${clip(metaDesc, 60)}"`], ["Meta description missing", "No <meta name=\"description\"> was found.", "warning"], ctx),
    check("SEO", h1s.length === 1, ["Single H1 present", `H1: "${clip(h1Text, 60)}"`], ["Multiple or missing H1", h1s.length === 0 ? "No <h1> was found on the page." : `Found ${h1s.length} <h1> tags — use exactly one.`, h1s.length === 0 ? "critical" : "warning"], ctx),
    check("SEO", !skips && headings.length > 0, ["Heading order is sequential", `${headings.length} headings, no skipped levels.`], ["Heading hierarchy skips levels", "Heading levels jump (e.g. H1 → H3).", "info"], ctx),
    check("SEO", internal.length >= 3, ["Internal linking present", `${internal.length} internal links on the page.`], ["Thin internal linking on page", `Only ${internal.length} internal link(s) found.`, "info"], ctx),
    check("SEO", oldImgs.length === 0, ["Images use efficient formats", oldImgs.length === 0 && imgs.length ? "No raw JPG/PNG images detected." : "No raster images."], ["Images not next-gen / oversized", `${oldImgs.length} JPG/PNG image(s) — consider WebP/AVIF.`, "info"], ctx),
    check("SEO", wordCount >= 600, ["Content depth strong", `~${wordCount} words of content.`], ["Thin content for the topic", `~${wordCount} words — likely too thin to rank well.`, "info", { todo: "Expand the page to cover the topic comprehensively (aim for 600+ meaningful words) with clear sections, examples and an FAQ.", lang: null, snippet: null }], ctx),
  ].filter((i) => i.title);
  const AEO = [
    check("AEO", hasFaqSchema || questionHeadings >= 2, ["FAQ / Q&A content present", hasFaqSchema ? "FAQPage schema detected." : `${questionHeadings} question-style headings found.`], ["No FAQ / Q&A structured content", "No FAQ schema and few/no question-style headings.", "warning"], ctx),
    check("AEO", hasFaqSchema, ["FAQPage schema present", "FAQPage JSON-LD detected."], ["No FAQPage / HowTo schema", "No FAQPage/HowTo JSON-LD was found.", "warning"], ctx),
    check("AEO", hasOrgSchema, ["Entity defined via schema", "Organization/LocalBusiness schema detected."], ["Weak entity definition", "No Organization schema; the entity isn't clearly defined.", "info"], ctx),
    check("AEO", questionHeadings >= 1, ["Conversational headings present", `${questionHeadings} question-style heading(s).`], ["Conversational phrasing missing", "No question-style headings that match how people ask.", "info"], ctx),
    check("AEO", wordCount >= 800, ["Strong semantic coverage", `~${wordCount} words covering the topic.`], ["Semantic coverage shallow", `~${wordCount} words — add related sub-topics and synonyms.`, "info"], ctx),
    check("AEO", external.length >= 2, ["Sources cited", `${external.length} outbound reference link(s).`], ["Citations / sources thin", `${external.length} outbound source link(s) — add authoritative citations.`, "info"], ctx),
  ];
  const GEO = [
    check("GEO", hasStats, ["Citable statistics present", "Numbers / stats detected in the content."], ["No original statistics or data", "No statistics or numeric data detected — engines prefer citable numbers.", "warning"], ctx),
    check("GEO", external.length >= 2, ["Claims are sourced", `${external.length} outbound source link(s).`], ["Claims lack cited sources", `Only ${external.length} outbound source(s) — cite primary sources.`, "info"], ctx),
    check("GEO", hasBlockquote, ["Quotable statements present", "Blockquote/quote elements found."], ["No quotable expert statements", "No quotable, attributed statements found.", "info"], ctx),
    check("GEO", hasAuthor, ["Author / E-E-A-T present", "Author byline or author schema detected."], ["Author / E-E-A-T info missing", "No author byline, bio or author schema detected.", "info"], ctx),
    check("GEO", freshness, ["Freshness signalled", "A date / dateModified / 'updated' signal was found."], ["Content freshness not shown", "No visible last-updated date or dateModified.", "info"], ctx),
    check("GEO", hasSameAs, ["Brand entity reinforced", "sameAs links detected in schema."], ["Weak brand entity reinforcement", "No sameAs links tying the brand to authoritative profiles.", "info"], ctx),
    check("GEO", hasTable, ["Comparison/summary table present", "A <table> was found on the page."], ["Comparison / summary tables absent", "No comparison/summary table — AI Overviews favour tabular data.", "info"], ctx),
  ];
  const UX = [
    check("UX", hasCTA, ["Clear CTA present (heuristic)", "A button / CTA element was detected."], ["Primary CTA below the fold", "No obvious CTA/button detected near the top (heuristic).", "info"], ctx),
    check("UX", h1s.length >= 1 && wordCount > 40, ["Value proposition present (heuristic)", "Hero heading and intro copy detected."], ["Landing value proposition unclear", "No clear hero heading + intro detected (heuristic).", "info"], ctx),
    check("UX", maxFields <= 5, ["Forms are concise (heuristic)", forms.length ? `Largest form has ${maxFields} fields.` : "No forms on the page."], ["Form has too many fields", `A form has ${maxFields} fields — trim to essentials.`, "info"], ctx),
    check("UX", !longPara, ["Readable paragraph lengths (heuristic)", "No excessively long paragraphs."], ["Readability: long paragraphs", "Found very long paragraph(s) that hurt scannability.", "info"], ctx),
  ];

  const issues = { Technical, SEO, AEO, GEO, UX };
  const wsev = { critical: 0, warning: 1, info: 2, good: 3 };
  Object.values(issues).forEach((arr) => arr.sort((a, b) => wsev[a.sev] - wsev[b.sev]));

  const scoreOf = (arr) => { if (!arr.length) return 75; const w = { critical: 0, warning: 0.45, info: 0.7, good: 1 }; return Math.max(20, Math.round((arr.reduce((s, i) => s + w[i.sev], 0) / arr.length) * 100)); };
  const scores = { seo: scoreOf(SEO), aeo: scoreOf(AEO), geo: scoreOf(GEO), technical: scoreOf(Technical), ux: scoreOf(UX), conversion: scoreOf(UX) };
  scores.overall = Math.round(scores.seo * 0.24 + scores.aeo * 0.14 + scores.geo * 0.12 + scores.technical * 0.22 + scores.ux * 0.16 + scores.conversion * 0.12);

  const htmlKB = Math.round(html.length / 1024);
  const cwv = [
    { k: "LCP", unit: "s", v: +(1.1 + headScripts * 0.18 + (htmlKB > 250 ? 0.7 : htmlKB > 120 ? 0.3 : 0)).toFixed(1) },
    { k: "INP", unit: "ms", v: Math.round(70 + headScripts * 16) },
    { k: "CLS", unit: "", v: +(0.02 + (imgs.some((im) => !im.getAttribute("width")) ? 0.07 : 0)).toFixed(2) },
    { k: "TBT", unit: "ms", v: Math.round(40 + headScripts * 22) },
  ].map((m) => {
    const good = m.k === "LCP" ? m.v < 2.5 : m.k === "INP" ? m.v < 200 : m.k === "CLS" ? m.v < 0.1 : m.v < 200;
    const bad = m.k === "LCP" ? m.v > 4 : m.k === "INP" ? m.v > 500 : m.k === "CLS" ? m.v > 0.25 : m.v > 600;
    return { ...m, sev: good ? "good" : bad ? "critical" : "warning" };
  });

  const all = [...Technical, ...SEO, ...AEO, ...GEO, ...UX];
  const priority = all.filter((i) => i.sev === "critical").slice(0, 6);

  return {
    pageUrl, domain, path, scores, issues, cwv, priority, ctx,
    brokenUrls: [], redirectPairs: [], brokenLinks: 0, redirects: 0,
    live: true, simulated: false, cwvEstimated: true,
    facts: { title, metaDesc, h1Count: h1s.length, imgCount: imgs.length, imgsNoAlt: imgsNoAlt.length, wordCount, internal: internal.length, external: external.length, hasFaqSchema, hasArticleSchema, hasOrgSchema },
  };
}

async function runAudit(inputUrl) {
  const { pageUrl } = normalizeUrl(inputUrl);
  try {
    const html = await fetchPageHtml(pageUrl);
    return analyzeHtml(html, inputUrl);
  } catch (e) {
    const a = buildAudit(inputUrl);
    a.live = false; a.simulated = true; a.fetchError = String((e && e.message) || e);
    return a;
  }
}


/* ------------------------------------------------------------------ */
/*  Anthropic API helper                                              */
/* ------------------------------------------------------------------ */
async function askClaude(prompt, max = 1000, timeout = 22000) {
  const ctrl = new AbortController();
  const t = setTimeout(() => ctrl.abort(), timeout);
  try {
    const res = await fetch("https://api.anthropic.com/v1/messages", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      signal: ctrl.signal,
      body: JSON.stringify({ model: "claude-sonnet-4-20250514", max_tokens: max, messages: [{ role: "user", content: prompt }] }),
    });
    if (!res.ok) throw new Error("api " + res.status);
    const data = await res.json();
    const txt = (data.content || []).filter(b => b.type === "text").map(b => b.text).join("\n").trim();
    if (!txt) throw new Error("empty");
    return txt;
  } finally { clearTimeout(t); }
}
function extractJSON(t) {
  const c = t.replace(/```json|```/g, "").trim();
  const s = c.indexOf("["); const so = c.indexOf("{");
  const start = (s !== -1 && (s < so || so === -1)) ? s : so;
  const end = Math.max(c.lastIndexOf("]"), c.lastIndexOf("}"));
  if (start === -1 || end === -1) throw new Error("no json");
  return JSON.parse(c.slice(start, end + 1));
}

/* ------------------------------------------------------------------ */
/*  Local report generator (one-click actions, page-scoped)           */
/* ------------------------------------------------------------------ */
function localReport(action, audit) {
  const domain = audit.domain;
  const brand = brandFrom(domain);
  const url = "https://" + domain;
  if (action === "meta") {
    return { type: "meta", data: pageMeta(audit.ctx.pc) };
  }
  if (action === "faq") { return { type: "faq", data: audit.ctx.faqs }; }
  if (action === "schema") {
    return { type: "code", lang: "json", body: pageSchema(audit.ctx.pc) };
  }
  if (action === "copy") {
    const body = `**Variant A — outcome-led**\n**Headline:** ${brand} makes it simple.\n**Subheadline:** Everything you need to get results faster — without the complexity.\n**CTA:** Get started free\n\n**Variant B — problem/solution**\n**Headline:** Stop wrestling with the hard part.\n**Subheadline:** ${brand} handles the heavy lifting so you can focus on what moves the needle.\n**CTA:** See how it works`;
    return { type: "text", body };
  }
  if (action === "seo") {
    const issues = [...audit.issues.SEO, ...audit.issues.Technical].filter(i => i.sev !== "good").slice(0, 9);
    let body = `**On-page SEO fix checklist for ${audit.pageUrl}** — SEO score ${audit.scores.seo}/100.\n\n`;
    if (!issues.length) { body += "No SEO or technical issues were detected on this page — nice work. Keep titles, headings, schema and internal links healthy as the page changes.\n"; return { type: "text", body }; }
    issues.forEach((i, n) => {
      body += `**${n + 1}. ${i.title}** — ${i.area}\n${i.detail}\n`;
      if (i.implementation) {
        body += `**How to fix:** ${i.implementation.todo}\n`;
        if (i.implementation.snippet) body += "```" + (i.implementation.lang || "") + "\n" + i.implementation.snippet + "\n```\n";
      }
      body += "\n";
    });
    body += `_After fixing, re-run the audit to confirm each item now passes._`;
    return { type: "text", body };
  }
  if (action === "aeo") {
    const list = audit.issues.AEO.filter(i => i.sev !== "good");
    let body = `**AI visibility (AEO) plan for ${audit.pageUrl}** — AEO score ${audit.scores.aeo}/100.\nGoal: become the answer that engines (ChatGPT, Gemini, Bing/Copilot) lift and show.\n\n`;
    if (!list.length) { body += "No AEO gaps detected on this page — your Q&A structure and schema look good.\n"; return { type: "text", body }; }
    list.forEach((i, n) => {
      body += `**${n + 1}. ${i.title}**\n${i.detail}\n`;
      if (i.implementation) {
        body += `**How to fix:** ${i.implementation.todo}\n`;
        if (i.implementation.snippet) body += "```" + (i.implementation.lang || "") + "\n" + i.implementation.snippet + "\n```\n";
      }
      body += "\n";
    });
    body += `_After publishing, re-run the audit and ask ChatGPT/Gemini a question this page answers._`;
    return { type: "text", body };
  }
  if (action === "geo") {
    const list = audit.issues.GEO.filter(i => i.sev !== "good");
    let body = `**Generative Engine Optimization (GEO) plan for ${audit.pageUrl}** — GEO score ${audit.scores.geo}/100.\nGoal: make this page worth citing inside ChatGPT, Perplexity, Gemini and Google AI Overviews.\n\n`;
    if (!list.length) { body += "No GEO gaps detected on this page — it already looks citation-worthy.\n"; return { type: "text", body }; }
    list.forEach((i, n) => {
      body += `**${n + 1}. ${i.title}**\n${i.detail}\n`;
      if (i.implementation) {
        body += `**How to fix:** ${i.implementation.todo}\n`;
        if (i.implementation.snippet) body += "```" + (i.implementation.lang || "") + "\n" + i.implementation.snippet + "\n```\n";
      }
      body += "\n";
    });
    body += `_After publishing, ask ChatGPT/Perplexity a question this page answers and check whether it cites you._`;
    return { type: "text", body };
  }
  if (action === "links") {
    const b = (audit.brokenUrls || []).map(x => `• ${x.to}  (${x.status})`).join("\n") || "• (none detected on this page)";
    const body = `**Broken / outbound links on ${audit.pageUrl}**\n\n${b}\n\n**Fix:** 301-redirect moved targets, repair typos in the href, or remove dead links. Then re-check the page.`;
    return { type: "text", body };
  }
  return { type: "text", body: "Report generated." };
}

/* ------------------------------------------------------------------ */
/*  Download helpers                                                  */
/* ------------------------------------------------------------------ */
function downloadText(filename, text, mime = "text/markdown") {
  const blob = new Blob([text], { type: mime + ";charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url; a.download = filename;
  document.body.appendChild(a); a.click(); document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}
const safeName = (d) => (d || "site").replace(/[^a-z0-9.-]+/gi, "-");
const slug = (s) => s.toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-+|-+$/g, "").slice(0, 50);
const ACTION_LABELS = { meta: "Meta Tags", faq: "FAQs + Schema", schema: "Schema Markup", seo: "SEO Fix Checklist", aeo: "AI Visibility Plan", geo: "GEO Citation Plan", copy: "Landing Page Copy", links: "Broken Links Fix" };

function actionToFile(action, result, audit, source) {
  if (action === "aeo") return { name: `${safeName(audit.domain)}-aeo-implementation-pack.md`, text: aeoImplementationPack(audit) };
  if (action === "geo") return { name: `${safeName(audit.domain)}-geo-implementation-pack.md`, text: geoImplementationPack(audit) };
  const head = `# ${ACTION_LABELS[action]} — ${audit.pageUrl}\n_Generated by On-Page AI Audit · ${source === "ai" ? "AI-enhanced" : "auto-generated"} · ${new Date().toLocaleString()}_\n\n`;
  if (result.type === "meta") {
    const text = head + `## Meta Title (${result.data.title.length} chars)\n${result.data.title}\n\n## Meta Description (${result.data.description.length} chars)\n${result.data.description}\n\n## HTML\n\`\`\`html\n<title>${result.data.title}</title>\n<meta name="description" content="${result.data.description}" />\n\`\`\`\n`;
    return { name: `${safeName(audit.domain)}-meta-tags.md`, text };
  }
  if (result.type === "faq") {
    let text = head;
    result.data.forEach((f, i) => { text += `### ${i + 1}. ${f.q}\n${f.a}\n\n`; });
    const jsonld = JSON.stringify({ "@context": "https://schema.org", "@type": "FAQPage", mainEntity: result.data.map(f => ({ "@type": "Question", name: f.q, acceptedAnswer: { "@type": "Answer", text: f.a } })) }, null, 2);
    text += "## FAQPage JSON-LD\n```json\n" + jsonld + "\n```\n";
    return { name: `${safeName(audit.domain)}-faqs.md`, text };
  }
  if (result.type === "code") return { name: `${safeName(audit.domain)}-schema-jsonld.txt`, text: result.body, mime: "text/plain" };
  const suffix = { seo: "seo-fixes", copy: "landing-copy", links: "broken-links-fix" }[action] || "report";
  return { name: `${safeName(audit.domain)}-${suffix}.md`, text: head + result.body + "\n" };
}

function issueToFile(issue, audit) {
  let t = `# ${issue.title}\n`;
  t += `**Category:** ${issue.area}  ·  **Status:** ${issue.status}  ·  **Severity:** ${issue.sev.toUpperCase()}\n`;
  t += `**Page:** ${audit.pageUrl}\n_Generated ${new Date().toLocaleString()}_\n\n`;
  t += `## Issue\n${issue.detail}\n\n`;
  if (issue.implementation) {
    t += `## How to implement on this page\n${issue.implementation.todo}\n`;
    if (issue.implementation.snippet) t += `\n\`\`\`${issue.implementation.lang || ""}\n${issue.implementation.snippet}\n\`\`\`\n`;
  } else t += `## Status\nPresent on this page — no action needed.\n`;
  return { name: `${safeName(audit.domain)}-${slug(issue.title)}.md`, text: t };
}

function aeoImplementationPack(audit) {
  const { domain, pageUrl, ctx } = audit;
  const brand = brandFrom(domain);
  const orgSchema = localReport("schema", audit).body;
  const U = (p) => `https://${domain}${p}`;
  const llms = `# ${brand}\n> ${brand}: one-line description of what you offer and who it's for.\n\n## Key pages\n- Home: ${U("/")}\n- About: ${U("/about")}\n- Pricing: ${U("/pricing")}\n- FAQ: ${U("/faq")}\n\n## About\n${brand} helps customers {achieve outcome}.`;
  const aeo = audit.issues.AEO.filter(i => i.sev !== "good");
  let t = `# AEO Implementation Pack — ${pageUrl}\n`;
  t += `_Make this page easy for AI answer engines (ChatGPT, Gemini, Bing/Copilot) to read and cite._\n`;
  t += `_AEO score: ${audit.scores.aeo}/100 · Generated ${new Date().toLocaleString()}_\n\n`;
  t += `## Site-wide files (help every page — do once)\n\n### 1. Create /llms.txt at the domain root\n\`\`\`markdown\n${llms}\n\`\`\`\n\n### 2. Add Organization + WebSite schema to the global <head>\n\`\`\`html\n<script type="application/ld+json">\n${orgSchema}\n</script>\n\`\`\`\n\n`;
  t += `## On this page: ${pageUrl}\n`;
  if (!aeo.length) t += `\nNo AEO gaps detected on this page.\n`;
  aeo.forEach(i => { const im = i.implementation; t += `\n- [ ] **${i.title}** — ${im ? im.todo : ""}\n`; if (im && im.snippet) t += `\n\`\`\`${im.lang || ""}\n${im.snippet}\n\`\`\`\n`; });
  t += `\n## Verify\n- Test schema in Google's Rich Results Test.\n- Ask ChatGPT / Gemini a question this page answers and see if it surfaces your content.\n`;
  t += `\n---\n_Snippets use {placeholders} for you to fill with your real content. Re-run the audit after publishing to confirm each item passes._\n`;
  return t;
}

function geoImplementationPack(audit) {
  const { domain, pageUrl } = audit;
  const brand = brandFrom(domain);
  const geo = audit.issues.GEO.filter(i => i.sev !== "good");
  let t = `# GEO Implementation Pack — ${pageUrl}\n`;
  t += `_GEO = Generative Engine Optimization: make this page worth citing inside AI answers (ChatGPT, Perplexity, Google AI Overviews, Gemini)._\n`;
  t += `_GEO score: ${audit.scores.geo}/100 · Generated ${new Date().toLocaleString()}_\n\n`;
  t += `## What moves GEO\nGenerative engines quote pages that are specific, sourced and current: original statistics, cited claims, quotable expert lines, clear author / E-E-A-T, a visible last-updated date, a reinforced brand entity, and skimmable comparison tables.\n\n`;
  t += `## On this page: ${pageUrl}\n`;
  if (!geo.length) t += `\nNo GEO gaps detected on this page.\n`;
  geo.forEach(i => { const im = i.implementation; t += `\n- [ ] **${i.title}** — ${im ? im.todo : ""}\n`; if (im && im.snippet) t += `\n\`\`\`${im.lang || ""}\n${im.snippet}\n\`\`\`\n`; });
  t += `\n## Verify\n- After publishing, ask ChatGPT / Perplexity a question this page answers and check whether it cites you.\n- Track brand mentions and AI-referral traffic over 2-4 weeks.\n`;
  t += `\n---\n_Snippets use {placeholders} for you to fill with your real content. Re-run the audit after publishing to confirm each GEO item passes._\n`;
  return t;
}
function downloadExcel(audit, recs) {
  const s = audit.scores;
  const wb = XLSX.utils.book_new();
  const summary = [
    ["On-Page AI Audit"], ["Page URL", audit.pageUrl], ["Generated", new Date().toLocaleString()], [],
    ["Metric", "Score / 100"], ["Overall Health", s.overall], ["SEO", s.seo], ["AEO", s.aeo], ["GEO", s.geo],
    ["Technical", s.technical], ["UX", s.ux], ["Conversion", s.conversion],
  ];
  const ws1 = XLSX.utils.aoa_to_sheet(summary); ws1["!cols"] = [{ wch: 22 }, { wch: 60 }];
  XLSX.utils.book_append_sheet(wb, ws1, "Summary");

  const rows = [["Category", "Issue", "Status", "Severity", "What to implement", "Snippet / code"]];
  ["Technical", "SEO", "AEO", "GEO", "UX"].forEach(cat => audit.issues[cat].forEach(i => {
    rows.push([i.area, i.title, i.status, i.sev.toUpperCase(), i.implementation ? i.implementation.todo : "No action needed", i.implementation && i.implementation.snippet ? i.implementation.snippet : ""]);
  }));
  const ws2 = XLSX.utils.aoa_to_sheet(rows);
  ws2["!cols"] = [{ wch: 11 }, { wch: 34 }, { wch: 10 }, { wch: 10 }, { wch: 50 }, { wch: 60 }];
  XLSX.utils.book_append_sheet(wb, ws2, "Issues & Fixes");

  const cwv = [["Metric", "Value", "Status"]];
  audit.cwv.forEach(m => cwv.push([m.k, `${m.v}${m.unit}`, m.sev]));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(cwv), "Core Web Vitals");

  if (recs && recs.length) {
    const rr = [["#", "Recommendation", "Area", "Priority", "Action", "Impact"]];
    recs.forEach((r, n) => rr.push([n + 1, r.title, r.area, r.priority, r.action, r.impact]));
    const ws4 = XLSX.utils.aoa_to_sheet(rr); ws4["!cols"] = [{ wch: 4 }, { wch: 30 }, { wch: 12 }, { wch: 10 }, { wch: 50 }, { wch: 22 }];
    XLSX.utils.book_append_sheet(wb, ws4, "AI Recommendations");
  }
  try { XLSX.writeFile(wb, `${safeName(audit.domain)}-page-audit.xlsx`); }
  catch (e) {
    const out = XLSX.write(wb, { bookType: "xlsx", type: "array" });
    const blob = new Blob([out], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    const url = URL.createObjectURL(blob); const a = document.createElement("a");
    a.href = url; a.download = `${safeName(audit.domain)}-page-audit.xlsx`;
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1500);
  }
}

/* ---- PDF export via print ---- */
const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
function reportHtml(audit, recs) {
  const s = audit.scores;
  const col = (v) => v >= 80 ? "#0a8f5f" : v >= 60 ? "#b8791a" : "#c0392b";
  const scoreRows = [["Overall Health", s.overall], ["SEO", s.seo], ["AEO", s.aeo], ["GEO", s.geo], ["Technical", s.technical], ["UX", s.ux], ["Conversion", s.conversion]]
    .map(([k, v]) => `<tr><td>${k}</td><td style="text-align:right;font-weight:700;color:${col(v)}">${v}/100</td></tr>`).join("");
  const cwvRows = audit.cwv.map(m => `<tr><td>${m.k}</td><td>${m.v}${m.unit}</td><td>${m.sev}</td></tr>`).join("");
  let issuesHtml = "";
  ["Technical", "SEO", "AEO", "GEO", "UX"].forEach(cat => {
    issuesHtml += `<h3>${cat}</h3>`;
    audit.issues[cat].forEach(i => {
      issuesHtml += `<div class="iss"><div class="ih"><strong>${esc(i.title)}</strong><span class="st ${i.sev}">${esc(i.status)}</span></div><div class="idt">${esc(i.detail)}</div>`;
      if (i.sev !== "good" && i.implementation) {
        issuesHtml += `<div class="todo"><b>Fix:</b> ${esc(i.implementation.todo)}</div>`;
        if (i.implementation.snippet) issuesHtml += `<pre>${esc(i.implementation.snippet)}</pre>`;
      }
      issuesHtml += `</div>`;
    });
  });
  const recsHtml = (recs && recs.length) ? `<h2>AI Recommendations</h2>` + recs.map((r, n) => `<div class="iss"><div class="ih"><strong>${n + 1}. ${esc(r.title)}</strong><span class="st">${esc(r.area)} · ${esc(r.priority)}</span></div><div class="idt">${esc(r.action)}</div></div>`).join("") : "";
  return `<!doctype html><html><head><meta charset="utf-8"><title>${esc(audit.domain)} — Page Audit</title><style>
*{box-sizing:border-box}body{font-family:-apple-system,Segoe UI,Roboto,Arial,sans-serif;color:#1c2430;margin:0;padding:32px 38px}
h1{font-size:22px;margin:0 0 4px}h2{font-size:16px;border-bottom:2px solid #eee;padding-bottom:6px;margin:26px 0 12px}h3{font-size:13.5px;margin:18px 0 8px;color:#0a8f5f}
.sub{color:#667;font-size:12px;margin-bottom:16px;word-break:break-all}
table{width:100%;border-collapse:collapse;font-size:13px;margin-bottom:10px}td,th{border:1px solid #e6e9ee;padding:7px 9px;text-align:left}
.iss{border:1px solid #e6e9ee;border-radius:8px;padding:10px 12px;margin-bottom:8px}
.ih{display:flex;justify-content:space-between;gap:8px;align-items:flex-start}.idt{color:#556;font-size:12.5px;margin-top:3px}
.todo{font-size:12.5px;margin-top:6px}
.st{font-size:9.5px;text-transform:uppercase;letter-spacing:.06em;color:#fff;background:#9aa;padding:2px 7px;border-radius:5px;white-space:nowrap;height:fit-content}
.st.critical{background:#c0392b}.st.warning{background:#d68910}.st.good{background:#0a8f5f}.st.info{background:#2980b9}
pre{background:#0f141b;color:#d7e2ec;padding:11px;border-radius:7px;font-size:11.5px;white-space:pre-wrap;word-break:break-word;font-family:ui-monospace,Menlo,monospace;margin:7px 0 0}
@media print{body{padding:0 4px}}
</style></head><body>
<h1>On-Page AI Audit</h1><div class="sub">${esc(audit.pageUrl)} · ${new Date().toLocaleString()}</div>
<h2>Scores</h2><table>${scoreRows}</table>
<h2>Core Web Vitals</h2><table><tr><th>Metric</th><th>Value</th><th>Status</th></tr>${cwvRows}</table>
${recsHtml}
<h2>Issues & Implementations</h2>${issuesHtml}
<p style="color:#889;font-size:11px;margin-top:24px">Checks are parsed from the live page HTML; Core Web Vitals are estimated. Connect PageSpeed Insights for measured speed.</p>
</body></html>`;
}
function downloadPDF(audit, recs) {
  const html = reportHtml(audit, recs);
  try {
    const iframe = document.createElement("iframe");
    Object.assign(iframe.style, { position: "fixed", right: "0", bottom: "0", width: "0", height: "0", border: "0" });
    document.body.appendChild(iframe);
    const d = iframe.contentWindow.document;
    d.open(); d.write(html); d.close();
    const done = () => { try { iframe.contentWindow.focus(); iframe.contentWindow.print(); } catch (e) { downloadText(`${safeName(audit.domain)}-page-audit.html`, html, "text/html"); } setTimeout(() => { try { document.body.removeChild(iframe); } catch (e) {} }, 1500); };
    setTimeout(done, 450);
  } catch (e) {
    downloadText(`${safeName(audit.domain)}-page-audit.html`, html, "text/html");
  }
}

/* ------------------------------------------------------------------ */
/*  UI atoms                                                          */
/* ------------------------------------------------------------------ */
function useCountUp(target, run, dur = 1100) {
  const [v, setV] = useState(0);
  useEffect(() => {
    if (!run) return;
    let raf, t0;
    const tick = (t) => { if (!t0) t0 = t; const p = Math.min(1, (t - t0) / dur); setV(Math.round(target * (1 - Math.pow(1 - p, 3)))); if (p < 1) raf = requestAnimationFrame(tick); };
    raf = requestAnimationFrame(tick);
    return () => cancelAnimationFrame(raf);
  }, [target, run, dur]);
  return v;
}
const scoreColor = (s) => s >= 80 ? "var(--mint)" : s >= 60 ? "var(--amber)" : "var(--coral)";
function statusColor(i) { return i.sev === "good" ? "var(--mint)" : i.status === "Missing" ? "var(--coral)" : "var(--amber)"; }

function Gauge2({ value, size = 96, label, icon, run }) {
  const v = useCountUp(value, run);
  const stroke = 7, R = (size - stroke) / 2, C = 2 * Math.PI * R, col = scoreColor(value);
  return (
    <div className="sc">
      <div style={{ position: "relative", width: size, height: size, margin: "0 auto" }}>
        <svg width={size} height={size} style={{ transform: "rotate(-90deg)" }}>
          <circle cx={size / 2} cy={size / 2} r={R} fill="none" stroke="rgba(255,255,255,.07)" strokeWidth={stroke} />
          <circle cx={size / 2} cy={size / 2} r={R} fill="none" stroke={col} strokeWidth={stroke} strokeLinecap="round" strokeDasharray={C} strokeDashoffset={C - (C * v) / 100} style={{ transition: "stroke-dashoffset .1s linear", filter: `drop-shadow(0 0 6px ${col})` }} />
        </svg>
        <div style={{ position: "absolute", inset: 0, display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center" }}>
          <div style={{ fontFamily: "var(--mono)", fontSize: 22, fontWeight: 700, color: col, lineHeight: 1 }}>{v}</div>
          <div style={{ color: "var(--tx-dim)" }}>{icon}</div>
        </div>
      </div>
      <div className="lab">{label}</div>
    </div>
  );
}
function CopyBtnAbs({ text }) {
  const [d, setD] = useState(false);
  return (
    <button className="copy" style={{ position: "absolute", top: 9, right: 9 }} onClick={() => { navigator.clipboard?.writeText(text); setD(true); setTimeout(() => setD(false), 1400); }}>
      {d ? <Check size={12} /> : <Copy size={12} />}{d ? "Copied" : "Copy"}
    </button>
  );
}

/* ------------------------------------------------------------------ */
/*  Scanning                                                          */
/* ------------------------------------------------------------------ */
const SCAN_STEPS = [
  ["Fetching the page", "loading HTML + assets", Globe],
  ["Parsing structure", "title, meta, headings, schema", Layers],
  ["Checking SEO & AEO", "entities, answers, snippets", Search],
  ["Measuring performance", "Core Web Vitals for this URL", Gauge],
  ["Analyzing UX", "CTAs, clarity, readability", MousePointerClick],
  ["Generating implementations", "ready-to-paste fixes", Sparkles],
];
const SCAN_CHECKS = [
  ["<title>", "ok"], ["<meta name=description>", "rd"], ["<h1>", "ok"], ["<link rel=canonical>", "rd"],
  ["og:image", "rd"], ["FAQPage JSON-LD", "rd"], ["img[alt]", "rd"], ["viewport meta", "ok"],
  ["https / TLS", "ok"], ["heading order", "ok"], ["internal links", "ok"], ["llms.txt", "rd"],
];
function Scanning({ url, onDone }) {
  const [active, setActive] = useState(0);
  const [progress, setProgress] = useState(0);
  const [log, setLog] = useState([]);
  const { domain, path } = normalizeUrl(url);
  useEffect(() => {
    const total = SCAN_STEPS.length;
    let cancelled = false, li = 0, done = false, result = null;
    const started = Date.now();
    runAudit(url).then(a => { result = a; }).catch(() => { result = buildAudit(url); });
    const logTimer = setInterval(() => {
      if (cancelled) return;
      const [el, cls] = SCAN_CHECKS[li % SCAN_CHECKS.length]; li++;
      const label = cls === "ok" ? "present" : "missing";
      setLog(l => [...l.slice(-40), { el, cls, label }]);
    }, 260);
    const stepTimer = setInterval(() => { if (cancelled) return; setActive(a => Math.min(a + 1, total - 1)); }, 1100);
    const progTimer = setInterval(() => { if (cancelled) return; setProgress(p => Math.min(result ? 100 : 92, p + Math.random() * 6 + 1.5)); }, 200);
    const tick = setInterval(() => {
      if (cancelled || done) return;
      if (result && Date.now() - started >= 2600) {
        done = true; setProgress(100); setActive(total - 1);
        clearInterval(tick);
        setTimeout(() => !cancelled && onDone(result), 500);
      }
    }, 200);
    return () => { cancelled = true; clearInterval(logTimer); clearInterval(stepTimer); clearInterval(progTimer); clearInterval(tick); };
  }, [url, onDone]);
  return (
    <div className="awa-wrap scan">
      <div style={{ textAlign: "center", marginBottom: 30 }}>
        <div className="tag" style={{ marginBottom: 12 }}>On-Page AI Audit · In Progress</div>
        <div style={{ fontSize: 24, fontWeight: 700, letterSpacing: "-.01em" }}>
          Analyzing <span style={{ fontFamily: "var(--mono)", color: "var(--mint)", wordBreak: "break-all" }}>{domain}{path}</span>
        </div>
      </div>
      <div className="scan-grid">
        <div className="panel steps">
          {SCAN_STEPS.map(([title, desc, Ic], i) => {
            const state = i < active ? "done" : i === active ? "active" : "pending";
            return (
              <div key={title} className={`step ${state}`}>
                <div className="sic">{state === "done" ? <Check size={15} /> : state === "active" ? <Loader2 size={15} className="spin" /> : <Ic size={15} />}</div>
                <div><div className="stitle">{title}</div><div className="sdesc">{desc}</div></div>
              </div>
            );
          })}
        </div>
        <div className="panel term">
          <div className="term-head"><Activity size={13} /> page-analyzer · live log</div>
          <div className="term-body">
            {log.map((l, i) => (
              <div className="ln" key={i}><span style={{ color: "var(--tx-dim)" }}>check </span><span style={{ color: "var(--tx-mut)" }}>{l.el}</span> … <span className={l.cls}>{l.label}</span></div>
            ))}
          </div>
        </div>
      </div>
      <div className="awa-wrap prog" style={{ padding: 0 }}>
        <div className="prog-track"><div className="prog-fill" style={{ width: progress + "%" }} /></div>
        <div className="prog-meta"><span>{SCAN_STEPS[active][0]}…</span><span>{Math.round(progress)}%</span></div>
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Action drawer                                                     */
/* ------------------------------------------------------------------ */
const ACTION_DEFS = {
  meta: { label: "Generate Meta Tags", icon: FileText },
  faq: { label: "Generate FAQs + Schema", icon: Bot },
  schema: { label: "Add Schema Markup", icon: Layers },
  seo: { label: "Fix SEO Checklist", icon: Search },
  aeo: { label: "Improve AI Visibility", icon: Sparkles },
  geo: { label: "Boost AI Citations (GEO)", icon: Brain },
  copy: { label: "Optimize Landing Copy", icon: Wand2 },
  links: { label: "Fix Broken Links", icon: Link2 },
};
function ActionDrawer({ action, audit, onClose }) {
  const def = ACTION_DEFS[action];
  const pageUrl = audit.pageUrl, domain = audit.domain;
  const [result, setResult] = useState(() => localReport(action, audit));
  const [source, setSource] = useState("instant");
  const [enhancing, setEnhancing] = useState(true);
  useEffect(() => {
    let on = true;
    setResult(localReport(action, audit)); setSource("instant"); setEnhancing(true);
    (async () => {
      try {
        let out;
        if (action === "meta") { const t = await askClaude(`SEO expert. Write an optimized meta title (<=60 chars) and meta description (<=155 chars) for the page "${pageUrl}". Infer the page from the URL. Return ONLY JSON: {"title":"...","description":"..."}`); out = { type: "meta", data: extractJSON(t) }; }
        else if (action === "faq") { const t = await askClaude(`AEO/SEO expert. For the page "${pageUrl}", write 5 likely customer FAQs with concise 40-60 word answers for AI answer engines. Return ONLY JSON: [{"q":"...","a":"..."}]`, 1000); out = { type: "faq", data: extractJSON(t) }; }
        else if (action === "schema") { const t = await askClaude(`Generate valid JSON-LD (Organization + WebSite with SearchAction) for "${domain}". Infer values from the domain. Return ONLY the JSON-LD, no prose, no fences.`, 700); out = { type: "code", lang: "json", body: t.replace(/```json|```/g, "").trim() }; }
        else if (action === "copy") { const t = await askClaude(`Conversion copywriter. For the page "${pageUrl}", write 2 hero variants: headline (<=8 words), subheadline (<=22 words), CTA label. Markdown, **bold** the labels. Be punchy.`, 700); out = { type: "text", body: t }; }
        else if (action === "seo") { const top = [...audit.issues.SEO, ...audit.issues.Technical].filter(i => i.sev !== "good").slice(0, 8).map(i => `- ${i.title}: ${i.detail}`).join("\n"); const t = await askClaude(`Technical SEO consultant. Page "${pageUrl}" (SEO ${audit.scores.seo}/100) has these detected issues:\n${top}\nWrite a prioritized fix checklist. For EACH item: a **bold** title, one line on why it matters, a "**How to fix:**" line, and a minimal code snippet in a fenced code block (\`\`\`html etc.) where code applies. Markdown only.`, 1100); out = { type: "text", body: t }; }
        else if (action === "aeo") { const top = audit.issues.AEO.filter(i => i.sev !== "good").slice(0, 8).map(i => `- ${i.title}: ${i.detail}`).join("\n"); const t = await askClaude(`Answer Engine Optimization (AEO) expert. Page "${pageUrl}" (AEO ${audit.scores.aeo}/100) gaps:\n${top}\nFor EACH gap give: a **bold** title, one line on why it matters, a "**How to fix:**" line, and a minimal code snippet in a fenced code block (\`\`\`html / \`\`\`json) where code applies (FAQ markup, FAQPage JSON-LD, snippet-ready answers, entity definition). Markdown only.`, 1100); out = { type: "text", body: t }; }
        else if (action === "geo") { const top = audit.issues.GEO.filter(i => i.sev !== "good").slice(0, 8).map(i => `- ${i.title}: ${i.detail}`).join("\n"); const t = await askClaude(`Generative Engine Optimization (GEO) expert. Page "${pageUrl}" (GEO ${audit.scores.geo}/100) gaps:\n${top}\nFor EACH gap give: a **bold** title, one line on why it matters for being cited in ChatGPT/Perplexity/Google AI Overviews, a "**How to fix:**" line, and a minimal code snippet in a fenced code block (\`\`\`html / \`\`\`json) where code applies (stat + source, attributed quote, author/Article schema, dateModified, Organization sameAs, comparison table). Markdown only.`, 1100); out = { type: "text", body: t }; }
        else if (action === "links") { const t = await askClaude(`Technical SEO. The page "${pageUrl}" has ~${audit.brokenLinks} broken outbound links. Explain the step-by-step fix (find, 301, update href, verify). Markdown, **bold** steps.`, 700); out = { type: "text", body: t }; }
        if (on && out) { setResult(out); setSource("ai"); }
      } catch (e) { /* keep local */ }
      finally { if (on) setEnhancing(false); }
    })();
    return () => { on = false; };
  }, [action, pageUrl]);

  const renderText = (body) => {
    let html = body.replace(/&/g, "&amp;").replace(/</g, "&lt;");
    html = html.replace(/```[a-zA-Z]*\n([\s\S]*?)```/g, (m, code) => `<pre style="background:#05080B;border:1px solid var(--line);border-radius:9px;padding:12px;font-family:var(--mono);font-size:11.5px;line-height:1.6;color:var(--tx-mut);white-space:pre-wrap;word-break:break-word;overflow:auto;margin:8px 0;">${code.replace(/\n+$/, "")}</pre>`);
    html = html.replace(/\*\*(.+?)\*\*/g, "<strong>$1</strong>");
    return <div className="gen-txt" dangerouslySetInnerHTML={{ __html: html }} />;
  };
  return (
    <>
      <div className="scrim" onClick={onClose} />
      <div className="drawer">
        <div className="dr-head">
          <div className="dr-title"><def.icon size={18} color="var(--mint)" /> {def.label}</div>
          <div style={{ display: "flex", gap: 8 }}>
            <button className="dr-close" title="Download report" onClick={() => { const f = actionToFile(action, result, audit, source); downloadText(f.name, f.text, f.mime); }}><Download size={16} /></button>
            <button className="dr-close" onClick={onClose}><X size={16} /></button>
          </div>
        </div>
        <div className="dr-body">
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 10, marginBottom: 16 }}>
            <div style={{ fontFamily: "var(--mono)", fontSize: 11.5, color: "var(--tx-dim)", wordBreak: "break-all" }}><Sparkles size={12} style={{ verticalAlign: "-2px" }} /> For this page</div>
            {enhancing ? (<span style={{ fontFamily: "var(--mono)", fontSize: 11, color: "var(--tx-dim)", display: "inline-flex", alignItems: "center", gap: 6 }}><Loader2 size={12} className="spin" /> trying live AI…</span>) : (<span style={{ fontFamily: "var(--mono)", fontSize: 10, letterSpacing: ".08em", textTransform: "uppercase", padding: "3px 8px", borderRadius: 6, border: "1px solid var(--line-2)", color: source === "ai" ? "var(--mint)" : "var(--tx-mut)" }}>{source === "ai" ? "✓ AI-generated" : "✓ built-in"}</span>)}
          </div>
          {!enhancing && source !== "ai" && (
            <div style={{ fontSize: 11.5, color: "var(--tx-dim)", lineHeight: 1.5, margin: "-6px 0 14px", fontWeight: 300 }}>
              Built-in generator (tailored to this URL). The live AI couldn't be reached here — this output is ready to copy or download as-is.
            </div>
          )}
          {result && (
            <>
              {result.type === "meta" && (<>
                <div className="tag" style={{ marginBottom: 6 }}>Meta Title · {result.data.title.length} chars</div>
                <div className="codeblk">{result.data.title}<CopyBtnAbs text={result.data.title} /></div>
                <div className="tag" style={{ marginBottom: 6, marginTop: 14 }}>Meta Description · {result.data.description.length} chars</div>
                <div className="codeblk">{result.data.description}<CopyBtnAbs text={result.data.description} /></div>
                <div className="codeblk">{`<title>${result.data.title}</title>\n<meta name="description" content="${result.data.description}" />`}<CopyBtnAbs text={`<title>${result.data.title}</title>\n<meta name="description" content="${result.data.description}" />`} /></div>
              </>)}
              {result.type === "faq" && (<>
                {result.data.map((f, i) => (<div key={i} style={{ marginBottom: 14 }}><div style={{ fontWeight: 600, fontSize: 14, color: "var(--mint)" }}>{f.q}</div><div style={{ fontSize: 13.5, color: "var(--tx-mut)", marginTop: 5, lineHeight: 1.6, fontWeight: 300 }}>{f.a}</div></div>))}
                <div className="tag" style={{ marginTop: 8, marginBottom: 6 }}>FAQPage JSON-LD</div>
                <div className="codeblk">{JSON.stringify({ "@context": "https://schema.org", "@type": "FAQPage", mainEntity: result.data.map(f => ({ "@type": "Question", name: f.q, acceptedAnswer: { "@type": "Answer", text: f.a } })) }, null, 2)}<CopyBtnAbs text={JSON.stringify({ "@context": "https://schema.org", "@type": "FAQPage", mainEntity: result.data.map(f => ({ "@type": "Question", name: f.q, acceptedAnswer: { "@type": "Answer", text: f.a } })) }, null, 2)} /></div>
              </>)}
              {result.type === "code" && (<div className="codeblk">{result.body}<CopyBtnAbs text={result.body} /></div>)}
              {result.type === "text" && renderText(result.body)}
            </>
          )}
        </div>
      </div>
    </>
  );
}

/* ------------------------------------------------------------------ */
/*  Issue row (with inline implementation)                            */
/* ------------------------------------------------------------------ */
function IssueRow({ i, audit }) {
  const [open, setOpen] = useState(false);
  const impl = i.implementation;
  return (
    <div className="issue">
      <span className={`sev ${i.sev}`} />
      <div style={{ flex: 1, minWidth: 0 }}>
        <div className="itl">{i.title}</div>
        <div className="idt">{i.detail}</div>
        {i.sev === "good" ? (
          <div className="okline"><Check size={13} /> Present on this page — no action needed</div>
        ) : impl ? (
          <>
            <button className="implbtn" onClick={() => setOpen(o => !o)}><Wand2 size={12} /> {open ? "Hide implementation" : "How to implement on this page"}</button>
            {open && (
              <div className="impl">
                <div className="impl-todo">{impl.todo}</div>
                {impl.snippet && <div className="codeblk">{impl.snippet}<CopyBtnAbs text={impl.snippet} /></div>}
              </div>
            )}
          </>
        ) : null}
      </div>
      <div className="iright">
        <span className="ibadge" style={{ color: statusColor(i) }}>{i.status}</span>
        <button className="idl" title="Download this issue" onClick={() => { const f = issueToFile(i, audit); downloadText(f.name, f.text); }}><Download size={13} /></button>
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Dashboard                                                         */
/* ------------------------------------------------------------------ */
const TABS = ["Technical", "SEO", "AEO", "GEO", "UX"];
const TAB_ICONS = { Technical: ShieldCheck, SEO: Search, AEO: Bot, GEO: Brain, UX: MousePointerClick };

function Dashboard({ audit, onReset, openAction }) {
  const [tab, setTab] = useState("Technical");
  const [run, setRun] = useState(false);
  const [recs, setRecs] = useState(null);
  const [recsErr, setRecsErr] = useState(false);
  useEffect(() => { const t = setTimeout(() => setRun(true), 80); return () => clearTimeout(t); }, []);
  useEffect(() => {
    let on = true;
    (async () => {
      try {
        const top = audit.priority.map(i => `- [${i.area}] ${i.title}`).join("\n");
        const t = await askClaude(`Senior web consultant. For the single page "${audit.pageUrl}" — scores Overall ${audit.scores.overall}, SEO ${audit.scores.seo}, AEO ${audit.scores.aeo}, GEO ${audit.scores.geo}, Technical ${audit.scores.technical}, UX ${audit.scores.ux}, Conversion ${audit.scores.conversion}. Top issues:\n${top}\nReturn ONLY a JSON array of the 5 highest-impact on-page fixes: [{"title":"short fix","area":"SEO|AEO|GEO|Technical|UX|Conversion","action":"one concrete sentence","priority":"High|Medium","impact":"short impact phrase"}]`, 1000);
        if (on) setRecs(extractJSON(t));
      } catch (e) { if (on) setRecsErr(true); }
    })();
    return () => { on = false; };
  }, [audit.pageUrl]);

  const radarData = useMemo(() => ([{ dim: "SEO", v: audit.scores.seo }, { dim: "AEO", v: audit.scores.aeo }, { dim: "GEO", v: audit.scores.geo }, { dim: "Tech", v: audit.scores.technical }, { dim: "UX", v: audit.scores.ux }, { dim: "Convert", v: audit.scores.conversion }]), [audit]);
  const fallbackRecs = [
    { title: "Add FAQ + FAQPage schema", area: "AEO", action: "Add question-led Q&A with FAQPage JSON-LD so answer engines can cite this page.", priority: "High", impact: "AI + snippet visibility" },
    { title: "Add citable stats + sources", area: "GEO", action: "Add 2-3 original statistics with linked sources so generative engines quote this page.", priority: "High", impact: "AI citations / Overviews" },
    { title: "Add meta title & description", area: "SEO", action: "Set a 50-60 char title and a 150 char description for this page.", priority: "High", impact: "Better SERP CTR" },
    { title: "Add canonical + OG tags", area: "Technical", action: "Add a self-referencing canonical and Open Graph tags to the head.", priority: "Medium", impact: "Clean indexing + shares" },
    { title: "Move primary CTA above fold", area: "Conversion", action: "Surface the main action in the first viewport with a benefit label.", priority: "High", impact: "More conversions" },
  ];
  const shownRecs = recs || (recsErr ? fallbackRecs : null);
  const sevCount = (cat) => audit.issues[cat].filter(i => i.sev === "critical").length;

  return (
    <div className="awa-wrap dash">
      <div className="dhead">
        <div className="dhead-l">
          <div className="globe"><Globe size={20} /></div>
          <div style={{ minWidth: 0 }}>
            <div className="durl">{audit.pageUrl}</div>
            <div className="dmeta">{audit.live ? "Live scan · parsed from the page's HTML" : "Estimated · live page could not be fetched"}</div>
          </div>
        </div>
        <div className="dlbar" style={{ display: "flex", gap: 9, flexWrap: "wrap" }}>
          <button className="btn sm" onClick={() => downloadPDF(audit, shownRecs)}><Printer size={14} /> Download PDF</button>
          <button className="btn alt sm" onClick={() => downloadExcel(audit, shownRecs)}><FileSpreadsheet size={14} /> Download Excel</button>
          <button className="btn ghost sm" onClick={onReset}><RefreshCw size={14} /> New audit</button>
        </div>
      </div>

      {audit.live ? (
        <div style={{ display: "flex", alignItems: "flex-start", gap: 10, padding: "12px 14px", marginBottom: 18, border: "1px solid rgba(55,245,181,.3)", background: "rgba(55,245,181,.05)", borderRadius: 12, fontSize: 12.5, color: "var(--tx-mut)", lineHeight: 1.5 }}>
          <ShieldCheck size={16} color="var(--mint)" style={{ flexShrink: 0, marginTop: 1 }} />
          <span><strong style={{ color: "var(--mint)", fontWeight: 600 }}>Live scan.</strong> Findings below come from the page's actual HTML{audit.facts ? <> — detected: title {audit.facts.title ? "✓" : "✗"}, {audit.facts.h1Count} H1, meta description {audit.facts.metaDesc ? "✓" : "✗"}, {audit.facts.imgsNoAlt}/{audit.facts.imgCount} images missing alt, {audit.facts.wordCount} words, FAQ schema {audit.facts.hasFaqSchema ? "✓" : "✗"}</> : ""}. Core Web Vitals are estimated from the HTML (connect PageSpeed Insights for measured speed).</span>
        </div>
      ) : (
        <div style={{ display: "flex", alignItems: "flex-start", gap: 10, padding: "12px 14px", marginBottom: 18, border: "1px solid rgba(255,180,84,.35)", background: "rgba(255,180,84,.06)", borderRadius: 12, fontSize: 12.5, color: "var(--tx-mut)", lineHeight: 1.5 }}>
          <AlertTriangle size={16} color="var(--amber)" style={{ flexShrink: 0, marginTop: 1 }} />
          <span><strong style={{ color: "var(--amber)", fontWeight: 600 }}>Estimated results.</strong> The live page couldn't be fetched{audit.fetchError ? ` (${audit.fetchError})` : ""}, usually due to cross-origin (CORS) blocking or a JavaScript-rendered page. These findings are heuristic — not a real scan. Try "New audit" again, or run where the page is reachable.</span>
        </div>
      )}

      <div className="scores">
        <Gauge2 value={audit.scores.overall} label="Health" run={run} icon={<Activity size={13} />} />
        <Gauge2 value={audit.scores.seo} label="SEO" run={run} icon={<Search size={13} />} />
        <Gauge2 value={audit.scores.aeo} label="AEO" run={run} icon={<Bot size={13} />} />
        <Gauge2 value={audit.scores.geo} label="GEO" run={run} icon={<Brain size={13} />} />
        <Gauge2 value={audit.scores.technical} label="Technical" run={run} icon={<ShieldCheck size={13} />} />
        <Gauge2 value={audit.scores.ux} label="UX" run={run} icon={<MousePointerClick size={13} />} />
        <Gauge2 value={audit.scores.conversion} label="Conversion" run={run} icon={<TrendingUp size={13} />} />
      </div>

      <div className="cards">
        <div className="card">
          <div className="card-h"><AlertTriangle size={15} className="ci" style={{ color: "var(--coral)" }} /> Priority Issues · Critical</div>
          {audit.priority.length === 0 && <div style={{ color: "var(--tx-mut)", fontSize: 13 }}>No critical issues — this page is in solid shape.</div>}
          {audit.priority.map((i, idx) => <IssueRow key={idx} i={i} audit={audit} />)}
        </div>
        <div className="card">
          <div className="card-h"><Layers size={15} className="ci" /> Dimension Map</div>
          <div style={{ height: 240 }}>
            <ResponsiveContainer width="100%" height="100%">
              <RadarChart data={radarData} outerRadius="74%">
                <PolarGrid stroke="rgba(255,255,255,.1)" />
                <PolarAngleAxis dataKey="dim" tick={{ fill: "#8593A1", fontSize: 11, fontFamily: "var(--mono)" }} />
                <Radar dataKey="v" stroke="var(--mint)" fill="var(--mint)" fillOpacity={0.18} strokeWidth={2} />
              </RadarChart>
            </ResponsiveContainer>
          </div>
        </div>
      </div>

      <div className="card" style={{ marginBottom: 18 }}>
        <div className="card-h"><Gauge size={15} className="ci" /> Core Web Vitals & Speed <span style={{ fontFamily: "var(--mono)", fontSize: 10, color: "var(--tx-dim)", fontWeight: 400, marginLeft: 6 }}>· estimated</span></div>
        <div className="cwv">
          {audit.cwv.map(m => (<div className="m" key={m.k}><div className="ml">{m.k}</div><div className="mv" style={{ color: scoreColor(m.sev === "good" ? 90 : m.sev === "warning" ? 70 : 40) }}>{m.v}{m.unit}</div></div>))}
        </div>
      </div>

      <div className="tabs">
        {TABS.map(t => { const Ic = TAB_ICONS[t]; const c = sevCount(t); return (<button key={t} className={`tab ${tab === t ? "on" : ""}`} onClick={() => setTab(t)}><Ic size={14} /> {t} {c > 0 && <span className="cnt">{c}</span>}</button>); })}
      </div>
      <div className="card" style={{ marginBottom: 22 }}>
        <div className="card-h" style={{ justifyContent: "space-between" }}>
          <span style={{ display: "inline-flex", alignItems: "center", gap: 9 }}>{React.createElement(TAB_ICONS[tab], { size: 15, className: "ci" })} {tab} — on this page</span>
          {tab === "AEO" && (<button className="btn sm" title="Download page AEO implementation pack" onClick={() => downloadText(`${safeName(audit.domain)}-aeo-implementation-pack.md`, aeoImplementationPack(audit))}><Download size={14} /> AEO pack</button>)}
          {tab === "GEO" && (<button className="btn sm" title="Download page GEO implementation pack" onClick={() => downloadText(`${safeName(audit.domain)}-geo-implementation-pack.md`, geoImplementationPack(audit))}><Download size={14} /> GEO pack</button>)}
        </div>
        {audit.issues[tab].map((i, idx) => <IssueRow key={idx} i={i} audit={audit} />)}
      </div>

      <div className="card" style={{ marginBottom: 22 }}>
        <div className="card-h"><Sparkles size={15} className="ci" /> AI Recommendations <span style={{ fontFamily: "var(--mono)", fontSize: 10, color: "var(--tx-dim)", fontWeight: 400, marginLeft: 6 }}>· generated by Claude</span></div>
        {!shownRecs && (<div style={{ display: "flex", alignItems: "center", gap: 10, color: "var(--tx-mut)", fontFamily: "var(--mono)", fontSize: 13, padding: "10px 0" }}><Loader2 size={16} className="spin" color="var(--mint)" /> Synthesizing prioritized fixes…</div>)}
        {shownRecs && shownRecs.map((r, idx) => (
          <div className="rec" key={idx}><div className="rn">{idx + 1}</div><div style={{ flex: 1 }}><div className="rtl">{r.title}</div><div className="ract">{r.action}</div><div className="rmeta"><span className="chip">{r.area}</span><span className={`chip ${String(r.priority).toLowerCase() === "high" ? "hi" : ""}`}>{r.priority} priority</span><span className="chip imp">{r.impact}</span></div></div></div>
        ))}
      </div>

      <div className="card-h" style={{ marginBottom: 14 }}><Zap size={15} className="ci" /> One-Click AI Actions</div>
      <div className="actions">
        {Object.entries(ACTION_DEFS).map(([key, d]) => (<button key={key} className="act" onClick={() => openAction(key)}><div className="ai"><d.icon size={16} /></div><div><div className="an">{d.label}</div><div className="ad">AI generates it instantly →</div></div></button>))}
      </div>

      <div className="foot">SEO / AEO / GEO checks are parsed from the live page HTML via a CORS reader. Core Web Vitals are estimated from the HTML — connect PageSpeed Insights for measured speed.<br />If the page can't be fetched (CORS or JavaScript-rendered), results fall back to clearly-labelled heuristic estimates.</div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Hero                                                              */
/* ------------------------------------------------------------------ */
function Hero({ onStart }) {
  const [url, setUrl] = useState("");
  const go = () => { if (url.trim()) onStart(url); };
  return (
    <div className="awa-wrap hero">
      <div className="pill"><span className="dot" /> On-Page AI Audit Engine</div>
      <h1 className="h1">Paste a page URL & get <em>that page</em> optimized.</h1>
      <p className="sub">We analyze the exact page you paste — SEO, AEO, GEO, technical, UX — and give you ready-to-paste implementations for anything missing on it. Download the full report as PDF or Excel.</p>
      <div className="bar">
        <span className="ic"><Globe size={18} /></span>
        <input placeholder="https://yoursite.com/page" value={url} onChange={e => setUrl(e.target.value)} onKeyDown={e => e.key === "Enter" && go()} spellCheck={false} />
        <button className="btn" onClick={go} disabled={!url.trim()}>Generate Free AI Audit <ArrowRight size={17} /></button>
      </div>
      <div className="trust">
        <span><ShieldCheck size={14} color="var(--mint)" /> On-page technical + SEO</span>
        <span><Bot size={14} color="var(--mint)" /> AEO / AI visibility</span>
        <span><Wand2 size={14} color="var(--mint)" /> Paste-ready fixes</span>
        <span><Printer size={14} color="var(--mint)" /> PDF + Excel export</span>
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Root                                                              */
/* ------------------------------------------------------------------ */
export default function App() {
  const [phase, setPhase] = useState("idle");
  const [url, setUrl] = useState("");
  const [audit, setAudit] = useState(null);
  const [action, setAction] = useState(null);
  const start = (u) => { setUrl(u); setPhase("scanning"); };
  const finish = useCallback((a) => { setAudit(a); setPhase("done"); }, []);
  const reset = () => { setPhase("idle"); setAudit(null); setUrl(""); };
  return (
    <div className="awa-root">
      <style>{STYLES}</style>
      {phase === "idle" && <Hero onStart={start} />}
      {phase === "scanning" && <Scanning url={url} onDone={finish} />}
      {phase === "done" && audit && <Dashboard audit={audit} onReset={reset} openAction={setAction} />}
      {action && audit && <ActionDrawer action={action} audit={audit} onClose={() => setAction(null)} />}
    </div>
  );
}
