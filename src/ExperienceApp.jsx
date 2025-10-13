import React, { useEffect, useMemo, useState, useRef } from "react";
import * as XLSX from "xlsx-js-style";

/**
 * ============================================
 * Fiches Expérience — SCORM 2004 (fallback 1.2)
 * Ajouts :
 *  - Bouton d’aide “?” par champ (tooltips)
 *  - Fiche “Exemple” auto au premier chargement si liste vide
 * ============================================
 */

/* ===== LZ-String minimal (URI-safe) ===== */
const LZString = (function () {
  const keyStrUriSafe = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+-$";
  const baseReverseDic = {};
  function getBaseValue(alphabet, character) {
    if (!baseReverseDic[alphabet]) {
      baseReverseDic[alphabet] = {};
      for (let i = 0; i < alphabet.length; i++) baseReverseDic[alphabet][alphabet.charAt(i)] = i;
    }
    return baseReverseDic[alphabet][character];
  }
  const LZ = {
    compressToEncodedURIComponent(input) {
      if (input == null) return "";
      return LZ._compress(input, 6, (a) => keyStrUriSafe.charAt(a));
    },
    decompressFromEncodedURIComponent(input) {
      if (input == null) return "";
      if (input === "") return null;
      input = input.replace(/ /g, "+");
      return LZ._decompress(input.length, 32, (index) => getBaseValue(keyStrUriSafe, input.charAt(index)));
    },
    _compress(uncompressed, bitsPerChar, getCharFromInt) {
      if (uncompressed == null) return "";
      let i, value;
      const dict = {};
      const dictToCreate = {};
      let c = "", wc = "", w = "";
      let enlargeIn = 2, dictSize = 3, numBits = 2;
      const data = []; let data_val = 0, data_pos = 0;

      for (let ii = 0; ii < uncompressed.length; ii++) {
        c = uncompressed.charAt(ii);
        if (!Object.prototype.hasOwnProperty.call(dict, c)) { dict[c] = dictSize++; dictToCreate[c] = true; }
        wc = w + c;
        if (Object.prototype.hasOwnProperty.call(dict, wc)) {
          w = wc;
        } else {
          if (Object.prototype.hasOwnProperty.call(dictToCreate, w)) {
            if (w.charCodeAt(0) < 256) {
              for (i = 0; i < numBits; i++) { data_val <<= 1; if (data_pos === bitsPerChar - 1) { data_pos = 0; data.push(getCharFromInt(data_val)); data_val = 0; } else data_pos++; }
              value = w.charCodeAt(0);
              for (i = 0; i < 8; i++) { data_val = (data_val << 1) | (value & 1); if (data_pos === bitsPerChar - 1) { data_pos = 0; data.push(getCharFromInt(data_val)); data_val = 0; } else data_pos++; value >>= 1; }
            } else {
              value = 1;
              for (i = 0; i < numBits; i++) { data_val = (data_val << 1) | value; if (data_pos === bitsPerChar - 1) { data_pos = 0; data.push(getCharFromInt(data_val)); data_val = 0; } else data_pos++; value = 0; }
              value = w.charCodeAt(0);
              for (i = 0; i < 16; i++) { data_val = (data_val << 1) | (value & 1); if (data_pos === bitsPerChar - 1) { data_pos = 0; data.push(getCharFromInt(data_val)); data_val = 0; } else data_pos++; value >>= 1; }
            }
            enlargeIn--; if (enlargeIn === 0) { enlargeIn = Math.pow(2, numBits); numBits++; }
            delete dictToCreate[w];
          } else {
            value = dict[w];
            for (i = 0; i < numBits; i++) { data_val = (data_val << 1) | (value & 1); if (data_pos === bitsPerChar - 1) { data_pos = 0; data.push(getCharFromInt(data_val)); data_val = 0; } else data_pos++; value >>= 1; }
          }
          enlargeIn--; if (enlargeIn === 0) { enlargeIn = Math.pow(2, numBits); numBits++; }
          dict[wc] = dictSize++; w = String(c);
        }
      }

      if (w !== "") {
        if (Object.prototype.hasOwnProperty.call(dictToCreate, w)) {
          if (w.charCodeAt(0) < 256) {
            for (i = 0; i < numBits; i++) { data_val <<= 1; if (data_pos === bitsPerChar - 1) { data_pos = 0; data.push(getCharFromInt(data_val)); data_val = 0; } else data_pos++; }
            value = w.charCodeAt(0);
            for (i = 0; i < 8; i++) { data_val = (data_val << 1) | (value & 1); if (data_pos === bitsPerChar - 1) { data_pos = 0; data.push(getCharFromInt(data_val)); data_val = 0; } else data_pos++; value >>= 1; }
          } else {
            value = 1; for (i = 0; i < numBits; i++) { data_val = (data_val << 1) | value; if (data_pos === bitsPerChar - 1) { data_pos = 0; data.push(getCharFromInt(data_val)); data_val = 0; } else data_pos++; value = 0; }
            value = w.charCodeAt(0);
            for (i = 0; i < 16; i++) { data_val = (data_val << 1) | (value & 1); if (data_pos === bitsPerChar - 1) { data_pos = 0; data.push(getCharFromInt(data_val)); data_val = 0; } else data_pos++; value >>= 1; }
          }
          enlargeIn--; if (enlargeIn === 0) { enlargeIn = Math.pow(2, numBits); numBits++; }
          delete dictToCreate[w];
        } else {
          value = dict[w];
          for (i = 0; i < numBits; i++) { data_val = (data_val << 1) | (value & 1);
            if (data_pos === bitsPerChar - 1) { data_pos = 0; data.push(getCharFromInt(data_val)); data_val = 0; } else data_pos++; value >>= 1; }
        }
        enlargeIn--; if (enlargeIn === 0) { enlargeIn = Math.pow(2, numBits); numBits++; }
      }

      let value2 = 2;
      for (i = 0; i < numBits; i++) { data_val = (data_val << 1) | (value2 & 1);
        if (data_pos === bitsPerChar - 1) { data_pos = 0; data.push(getCharFromInt(data_val)); data_val = 0; } else data_pos++; value2 >>= 1; }
      while (true) { data_val <<= 1; if (data_pos === bitsPerChar - 1) { data.push(getCharFromInt(data_val)); break; } else data_pos++; }
      return data.join("");
    },
    _decompress(length, resetValue, getNextValue) {
      const dictionary = []; let next; let enlargeIn = 4; let dictSize = 4; let numBits = 3;
      let entry = ""; const result = []; let i; let w; let bits, resb, maxpower, power; let c;
      const data = { val: getNextValue(0), position: resetValue, index: 1 };
      for (i = 0; i < 3; i++) dictionary[i] = i;

      bits = 0; maxpower = Math.pow(2, 2); power = 1;
      while (power !== maxpower) { resb = data.val & data.position; data.position >>= 1; if (data.position === 0) { data.position = resetValue; data.val = getNextValue(data.index++); } bits |= (resb > 0 ? 1 : 0) * power; power <<= 1; }
      switch (next = bits) {
        case 0:
          bits = 0; maxpower = Math.pow(2, 8); power = 1;
          while (power !== maxpower) { resb = data.val & data.position; data.position >>= 1; if (data.position === 0) { data.position = resetValue; data.val = getNextValue(data.index++); } bits |= (resb > 0 ? 1 : 0) * power; power <<= 1; }
          c = String.fromCharCode(bits); break;
        case 1:
          bits = 0; maxpower = Math.pow(2, 16); power = 1;
          while (power !== maxpower) { resb = data.val & data.position; data.position >>= 1; if (data.position === 0) { data.position = resetValue; data.val = getNextValue(data.index++); } bits |= (resb > 0 ? 1 : 0) * power; power <<= 1; }
          c = String.fromCharCode(bits); break;
        case 2: return "";
      }
      dictionary[3] = c; w = c; result.push(c);

      while (true) {
        if (data.index > length) return "";
        bits = 0; maxpower = Math.pow(2, numBits); power = 1;
        while (power !== maxpower) { resb = data.val & data.position; data.position >>= 1;
          if (data.position === 0) { data.position = resetValue; data.val = getNextValue(data.index++); }
          bits |= (resb > 0 ? 1 : 0) * power; power <<= 1; }
        switch (c = next = bits) {
          case 0:
            bits = 0; maxpower = Math.pow(2, 8); power = 1;
            while (power !== maxpower) { resb = data.val & data.position; data.position >>= 1; if (data.position === 0) { data.position = resetValue; data.val = getNextValue(data.index++); } bits |= (resb > 0 ? 1 : 0) * power; power <<= 1; }
            dictionary[dictSize++] = String.fromCharCode(bits); c = dictSize - 1;
            enlargeIn--; if (enlargeIn === 0) { enlargeIn = Math.pow(2, numBits); numBits++; }
            break;
          case 1:
            bits = 0; maxpower = Math.pow(2, 16); power = 1;
            while (power !== maxpower) { resb = data.val & data.position; data.position >>= 1; if (data.position === 0) { data.position = resetValue; data.val = getNextValue(data.index++); } bits |= (resb > 0 ? 1 : 0) * power; power <<= 1; }
            dictionary[dictSize++] = String.fromCharCode(bits); c = dictSize - 1;
            enlargeIn--; if (enlargeIn === 0) { enlargeIn = Math.pow(2, numBits); numBits++; }
            break;
          case 2: return result.join("");
        }
        const entry2 = dictionary[c] || (c === dictSize ? w + w.charAt(0) : "");
        result.push(entry2); dictionary[dictSize++] = w + entry2.charAt(0);
        enlargeIn--; if (enlargeIn === 0) { enlargeIn = Math.pow(2, numBits); numBits++; }
        w = entry2;
      }
    },
  };
  return LZ;
})();

/* ===== SCORM wrapper (2004 d’abord, puis 1.2) ===== */
const SCORM = {
  api: null,
  version: null, // "2004" | "1.2" | null
  _findAPI2004(winObj) {
    let cur = winObj, hops = 0;
    while (cur && !cur.API_1484_11 && cur.parent && cur.parent !== cur && hops < 50) { hops++; cur = cur.parent; }
    return cur && cur.API_1484_11 ? cur.API_1484_11 : null;
  },
  _findAPI12(winObj) {
    let cur = winObj, hops = 0;
    while (cur && !cur.API && cur.parent && cur.parent !== cur && hops < 50) { hops++; cur = cur.parent; }
    return cur && cur.API ? cur.API : null;
  },
  _findInOpener2004(winObj) {
    let cur = winObj.opener, hops = 0;
    while (cur && !cur.API_1484_11 && cur.parent && cur.parent !== cur && hops < 50) { hops++; cur = cur.parent; }
    return cur && cur.API_1484_11 ? cur.API_1484_11 : null;
  },
  _findInOpener12(winObj) {
    let cur = winObj.opener, hops = 0;
    while (cur && !cur.API && cur.parent && cur.parent !== cur && hops < 50) { hops++; cur = cur.parent; }
    return cur && cur.API ? cur.API : null;
  },
  init() {
    try {
      this.api = this._findAPI2004(window) || this._findInOpener2004(window);
      if (this.api && this.api.Initialize && this.api.Initialize("") === "true") { this.version = "2004"; return true; }
      // fallback 1.2
      this.api = this._findAPI12(window) || this._findInOpener12(window);
      if (this.api && this.api.LMSInitialize && this.api.LMSInitialize("") === "true") { this.version = "1.2"; return true; }
    } catch {}
    this.api = null; this.version = null; return false;
  },
  getValue(elm) {
    try {
      if (this.version === "2004") return this.api.GetValue(elm) || "";
      if (this.version === "1.2") return this.api.LMSGetValue(elm) || "";
      return "";
    } catch { return ""; }
  },
  setValue(elm, val) {
    try {
      if (this.version === "2004") return this.api.SetValue(elm, val) === "true";
      if (this.version === "1.2") return this.api.LMSSetValue(elm, val) === "true";
      return false;
    } catch { return false; }
  },
  commit() {
    try {
      if (this.version === "2004") return this.api.Commit("") === "true";
      if (this.version === "1.2") return this.api.LMSCommit("") === "true";
      return false;
    } catch { return false; }
  },
  finish() {
    try {
      if (this.version === "2004") return this.api.Terminate("") === "true";
      if (this.version === "1.2") return this.api.LMSFinish("") === "true";
      return false;
    } catch { return false; }
  },
  getSuspendData() { return this.getValue("cmi.suspend_data"); },
  setSuspendData(data) { return this.setValue("cmi.suspend_data", data); },
  setIncomplete() {
    if (this.version === "2004") this.setValue("cmi.completion_status", "incomplete");
    else if (this.version === "1.2") this.setValue("cmi.core.lesson_status", "incomplete");
  },
  setExitSuspend() {
    if (this.version === "2004") this.setValue("cmi.exit", "suspend");
    else if (this.version === "1.2") this.setValue("cmi.core.exit", "suspend");
  },
};

/* ===== Codec (URI-safe) ===== */
const PREFIX_URI = "LZURI:";
const Codec = {
  encode(obj) {
    const raw = JSON.stringify({ v: 3, c: "lz-uri", data: obj });
    const uri = LZString.compressToEncodedURIComponent(raw) || "";
    return PREFIX_URI + uri;
  },
  decode(str) {
    if (!str) return null;
    try {
      if (str.startsWith(PREFIX_URI)) {
        const json = LZString.decompressFromEncodedURIComponent(str.slice(PREFIX_URI.length));
        if (!json) return null; const parsed = JSON.parse(json); return parsed?.data ?? null;
      }
      const t = str.trim();
      if (t.startsWith("{") || t.startsWith("[")) { const p = JSON.parse(t); return Array.isArray(p) ? p : p?.data ?? null; }
      const maybeURI = LZString.decompressFromEncodedURIComponent(t);
      if (maybeURI) { const p = JSON.parse(maybeURI); return p?.data ?? (Array.isArray(p) ? p : null); }
    } catch {}
    return null;
  },
};

/* ===== Util ===== */
function uid() { return `${Date.now()}_${Math.random().toString(36).slice(2, 8)}`; }

const emptyExperience = () => ({
  id: uid(),
  numero: "", titre: "", periode: "", typeOrganisation: "", produitsMarcheActivite: "",
  secteur: "", effectif: "", climatSocial: "", cultureEntreprise: "",
  mission: "", responsabilites: "", environnement: "",
  competencesMobilisees: { connaissances: "", savoirFaire: "", savoirEtre: "" },
  competencesDeveloppees: { connaissances: "", savoirFaire: "", savoirEtre: "" },
  pointsPositifs: { resultats: "", satisfactions: "" },
  pointsNegatifs: { insatisfactions: "", regulation: "" },
  bilan: "", notes: "", tags: "",
  createdAt: new Date().toISOString(), updatedAt: new Date().toISOString(),
});

/* ===== Fiche exemple (injectée si liste vide) ===== */
const exampleExperience = {
  id: uid(),
  numero: "EX-1",
  titre: "Participation à la mise en place et à l'organisation d'un mini-festival de musique post-rock Association we-own-the-skies",
  periode: "Printemps 2024",
  typeOrganisation: "Association culturelle à but non lucratif, dédiée à la promotion de la musique post-rock.",
  produitsMarcheActivite: "Organisation d'événements culturels et musicaux, avec un accent particulier sur la scène locale émergente de musique post-rock. Promotion d'artistes et de groupes de musique alternatifs.",
  secteur: "Secteur événementiel et culturel, avec une spécificité pour les concerts et festivals de musique indépendante.",
  effectif: "23 bénévoles",
  climatSocial: "L'ambiance était conviviale et collaborative. Le groupe était motivé et solidaire, chacun apportant ses compétences pour la réussite du festival.",
  cultureEntreprise: "Une culture axée sur le partage, la passion pour la musique, et l'engagement associatif. L'équipe valorisait et encourageait à l'autonomie, la créativité et l'esprit d'initiative.",
  mission: "Coordination logistique, relation fournisseurs, planningJ'ai participé activement à la logistique du festival, m'occupant notamment de la coordination des bénévoles et de l'accueil des groupes de musique.",
  responsabilites: "Gestion de la logistique sur le site (montage des scènes, mise en place des équipements sonores). Accueil et gestion des besoins des artistes (logistique d'accueil, catering). Coordination des équipes de bénévoles sur le terrain le jour du festival.",
  environnement: "Outils collaboratifs, réunions hebdo, contraintes de calendrier",
  competencesMobilisees: {
    connaissances: "Connaissances de base en gestion de projet événementiel et logistique d'événements musicaux, incluant la planification, l'organisation et la coordination d'un événement culturel local. ",
    savoirFaire: "Coordination des équipes: S'assurer que chaque membre de l'équipe comprenne bien ses tâches, établir une répartition claire des rôles, organiser des briefings réguliers pour aligner tout le monde sur les objectifs de l'événement. Utilisation d'outils de communication (messagerie, tableaux de suivi) pour assurer la fluidité des échanges. Relation/Négociation avec les fournisseurs : Prendre contact avec les fournisseurs, comparer les devis, négocier les meilleures conditions tarifaires pour l'équipement tout en garantissant la qualité. Maintenir une relation de confiance avec les prestataires pour assurer leur engagement et leur flexibilité face aux imprévus.",
    savoirEtre: "Rigueur, adaptabilité, assertivité, sens du travail en équipe."
  },
  competencesDeveloppees: {
    connaissances: "Apprentissage des aspects juridiques et administratifs liés à l'organisation d'événements culturels (autorisations, sécurité) notamment la gestion des autorisations nécessaires auprès des autorités locales, le respect des normes de sécurité pour protéger les participants et les artistes, ainsi que la coordination avec les services publics ",
    savoirFaire: "Développement de compétences en gestion des priorités et résolution de problèmes urgents, notamment la capacité à identifier les tâches les plus critiques sous pression et à mobiliser rapidement les ressources nécessaires.",
    savoirEtre: "Résilience :) , écoute active, diplomatie"
  },
  pointsPositifs: {
    resultats: "plus de 800 participants, budget respecté, assise de la notoriété de ce micro-festival",
    satisfactions: "Bonne visibilité pour l’asso, retours positifs. J'ai particulièrement apprécié le sentiment d'accomplissement ressenti à la fin du festival, ainsi que la qualité des relations établies avec les artistes et les autres bénévoles."
  },
  pointsNegatifs: {
    insatisfactions: "StresQuelques problèmes de dernière minute avec des fournisseurs ont causé du stress, et certains aspects logistiques (comme la gestion du timing des répétitions) étaient difficiles à gérer. Météo 'fresh surprise' :)",
    regulation: "Checklists techniques + renfort bénévole à l’avenir. Pour surmonter ces difficultés, j'ai travaillé en étroite collaboration avec les autres bénévoles, en répartissant les tâches urgentes et en maintenant une bonne communication pour assurer la résolution des problèmes. J'ai proposé d'organiser un debriefing après le festival pour identifier les axes d'amélioration pour les futures éditions."
  },
  bilan: "ExCette expérience m'a permis de me familiariser avec la gestion d'événements culturels et de développer des compétences pratiques en logistique, coordination et gestion d'équipe. Je m'y suis découverte, et y ai développer des aptitudes et capacités nouvelles : le travail en équipe, la capacité à m'adapter à des imprévus. La capacité a gérer mon stress même si je n'aime pas ça ! J'ai pris gôut à l'encadrement d'un groupe sur des missions précises. J'ai amplement confirmé mon envie d'orienter ma formation et mon parcours dans le domaine de la gestion et le développement de projet culturel.  périence structurante et transférable en pro",
  notes: "Exemple de saisie minimaliste, lien vers site de l'asso, lien vers article de presse etc...",
  tags: "événementiel; associatif; organisation",
  createdAt: new Date().toISOString(),
  updatedAt: new Date().toISOString(),
};

/* ===== UI helpers ===== */
function useOnClickOutside(ref, handler) {
  useEffect(() => {
    function listener(e) {
      if (!ref.current || ref.current.contains(e.target)) return;
      handler(e);
    }
    document.addEventListener("mousedown", listener);
    document.addEventListener("touchstart", listener);
    return () => {
      document.removeEventListener("mousedown", listener);
      document.removeEventListener("touchstart", listener);
    };
  }, [ref, handler]);
}

function HelpTip({ text }) {
  const [open, setOpen] = useState(false);
  const boxRef = useRef(null);
  useOnClickOutside(boxRef, () => setOpen(false));

  useEffect(() => {
    const onEsc = (e) => e.key === "Escape" && setOpen(false);
    document.addEventListener("keydown", onEsc);
    return () => document.removeEventListener("keydown", onEsc);
  }, []);

  if (!text) return null;
  return (
    <span className="relative inline-block align-middle">
      <button
        type="button"
        onClick={() => setOpen((o) => !o)}
        aria-label="Aide"
        className="ml-4 inline-flex items-center justify-center w-4 h-4 rounded-full text-[9 px] leading-none print:hidden
           text-white bg-[#9d95b9] hover:bg-[#a19ab9]
           ring-1 ring-white/40 focus:outline-none focus:ring-2 focus:ring-violet-300/60"
        title="Aide"
      >
        ?
      </button>
      {open && (
        <div
          ref={boxRef}
          className="absolute z-20 mt-2 w-72 max-w-[80vw] right-0 print:hidden
             bg-[#F3EEFF] border border-[#E4DBFF] text-slate-700
             shadow-xl rounded-xl p-3 text-sm"
        >
          {text}
        </div>
      )}
    </span>
  );
}

function Label({ children, required, help }) {
  return (
    <span className="block text-sm font-medium mb-1 text-slate-700">
      {children}
      {required && <span className="text-rose-600"> *</span>}
      {help && <HelpTip text={help} />}
    </span>
  );
}

function Input({ label, value, onChange, type = "text", placeholder = "", required = false, help }) {
  return (
    <label className="block mb-3">
      <Label required={required} help={help}>{label}</Label>
      <input
        type={type}
        className="w-full bg-white border border-slate-200 rounded-2xl px-3 py-2 shadow-sm
                   focus:outline-none focus:ring-2 focus:ring-[#4E2A84] focus:border-[#4E2A84]
                   placeholder:text-slate-400"
        value={value}
        onChange={(e) => onChange(e.target.value)}
        placeholder={placeholder}
        required={required}
      />
    </label>
  );
}

function TextArea({ label, value, onChange, rows = 3, placeholder = "", help }) {
  return (
    <label className="block mb-3">
      <Label help={help}>{label}</Label>
      <textarea
        className="w-full bg-white border border-slate-200 rounded-2xl px-3 py-2 shadow-sm focus:outline-none focus:ring-2 focus:ring-[#4E2A84] focus:border-[#4E2A84] placeholder:text-slate-400"
        value={value}
        onChange={(e) => onChange(e.target.value)}
        rows={rows}
        placeholder={placeholder}
      />
    </label>
  );
}

function Section({ title, children, subtitle }) {
  return (
    <div className="bg-[#F5F0FA] rounded-2xl p-5 shadow-sm border border-[#E2D9F3]">
      <div className="mb-4">
        <h3 className="text-xl font-semibold text-slate-800">{title}</h3>
        {subtitle && <p className="text-base text-slate-500 mt-1">{subtitle}</p>}
      </div>
      <div className="grid md:grid-cols-2 gap-4">{children}</div>
    </div>
  );
}

/* ===== Composant principal ===== */
export default function ExperienceApp() {
  const [list, setList] = useState([]);
  const [editing, setEditing] = useState(emptyExperience());
  const [isEditing, setIsEditing] = useState(false);
  const [query, setQuery] = useState("");
  const [filterSecteur, setFilterSecteur] = useState("");
  const [sortKey, setSortKey] = useState("createdAt");
  const [sortDir, setSortDir] = useState("desc");

  // Impression d'une fiche unique
  const [printItem, setPrintItem] = useState(null);
  function printOne(it) {
    setPrintItem(it);
    setTimeout(() => { window.print(); }, 50);
  }
  useEffect(() => {
    const after = () => setPrintItem(null);
    window.addEventListener('afterprint', after);
    return () => window.removeEventListener('afterprint', after);
  }, []);

  // Chargement initial (SCORM → list) + injection exemple si vide
  useEffect(() => {
    const ok = SCORM.init();
    if (ok) {
      SCORM.setIncomplete();
      SCORM.commit();
      const raw = SCORM.getSuspendData() || "";
      const items = raw ? Codec.decode(raw) : null;
      const initial = items && Array.isArray(items) ? items : [];
      if (initial.length === 0) {
        const seeded = [exampleExperience];
        setList(seeded);
        try {
          const payload = Codec.encode(seeded);
          SCORM.setSuspendData(payload);
          SCORM.setExitSuspend();
          SCORM.setIncomplete();
          SCORM.commit();
        } catch {}
      } else {
        setList(initial);
      }
    } else {
      setList([exampleExperience]);
    }
  }, []);

  // Persistance (vers SCORM uniquement si dispo)
  function persist(listToSave) {
    try {
      if (SCORM.api) {
        const payload = Codec.encode(listToSave || []);
        SCORM.setSuspendData(payload);
        SCORM.setExitSuspend();
        SCORM.setIncomplete();
        SCORM.commit();
      }
    } catch {}
  }

  // Handlers
  function resetForm() { setEditing(emptyExperience()); setIsEditing(false); }
  function handleSubmit(e) {
    e.preventDefault();
    if (!editing.titre?.trim()) { alert("L'intitulé est requis."); return; }
    const now = new Date().toISOString();
    if (isEditing) {
      setList(prev => { const updated = prev.map(x => (x.id === editing.id ? { ...editing, updatedAt: now } : x)); persist(updated); return updated; });
    } else {
      setList(prev => { const updated = [{ ...editing, updatedAt: now }, ...prev]; persist(updated); return updated; });
    }
    resetForm();
  }
  function editItem(it) { setEditing({ ...it }); setIsEditing(true); window.scrollTo({ top: 0, behavior: "smooth" }); }
  function duplicateItem(it) {
    const copy = { ...it, id: uid(), createdAt: new Date().toISOString(), updatedAt: new Date().toISOString(), numero: it.numero ? `${it.numero}-bis` : "" };
    setList(prev => { const updated = [copy, ...prev]; persist(updated); return updated; });
  }
  function deleteItem(id) {
    if (confirm("Supprimer cette fiche ?")) {
      setList(prev => { const updated = prev.filter(x => x.id !== id); persist(updated); return updated; });
      if (isEditing && editing.id === id) resetForm();
    }
  }

  // Tri/filtre
  const secteurs = useMemo(() => { const s = new Set(); list.forEach(x => x.secteur && s.add(x.secteur)); return Array.from(s).sort(); }, [list]);
  const filtered = useMemo(() => {
    let arr = [...list]; const q = query.toLowerCase();
    if (q) arr = arr.filter(x => JSON.stringify(x).toLowerCase().includes(q));
    if (filterSecteur) arr = arr.filter(x => x.secteur === filterSecteur);
    arr.sort((a, b) => {
      const av = (a[sortKey] || "").toString().toLowerCase(); const bv = (b[sortKey] || "").toString().toLowerCase();
      if (av < bv) return sortDir === "asc" ? -1 : 1; if (av > bv) return sortDir === "asc" ? 1 : -1; return 0;
    });
    return arr;
  }, [list, query, filterSecteur, sortKey, sortDir]);
  function toggleSort(key) { if (sortKey === key) setSortDir(d => (d === "asc" ? "desc" : "asc")); else { setSortKey(key); setSortDir("asc"); } }

  // Export XLSX (entête violet, gras, centré + auto-fit approximatif)
  function exportXLSX() {
    const header = [
      "N°","Intitulé","Période","Secteur d’activité","Type d’organisation",
      "Produits / marché / activité","Effectif","Climat social","Culture d’entreprise",
      "Mission","Responsabilités","Environnement",
      "Compétences mobilisées — connaissances","Compétences mobilisées — savoir-faire","Compétences mobilisées — savoir-être",
      "Compétences développées — connaissances","Compétences développées — savoir-faire","Compétences développées — savoir-être",
      "Points positifs — résultats","Points positifs — satisfactions",
      "Points négatifs — insatisfactions","Points négatifs — régulation",
      "Bilan","Notes","Tags","Créée le","Mise à jour le"
    ];

    const data = filtered.map(x => ([
      x.numero, x.titre, x.periode, x.secteur, x.typeOrganisation,
      x.produitsMarcheActivite, x.effectif, x.climatSocial, x.cultureEntreprise,
      x.mission, x.responsabilites, x.environnement,
      x.competencesMobilisees.connaissances, x.competencesMobilisees.savoirFaire, x.competencesMobilisees.savoirEtre,
      x.competencesDeveloppees.connaissances, x.competencesDeveloppees.savoirFaire, x.competencesDeveloppees.savoirEtre,
      x.pointsPositifs.resultats, x.pointsPositifs.satisfactions,
      x.pointsNegatifs.insatisfactions, x.pointsNegatifs.regulation,
      x.bilan, x.notes, x.tags,
      new Date(x.createdAt).toLocaleDateString(),
      new Date(x.updatedAt).toLocaleDateString(),
    ]));

    const wsData = [header, ...data];
    const ws = XLSX.utils.aoa_to_sheet(wsData);

    // Style header
    const headerStyle = {
      font: { bold: true, color: { rgb: "FFFFFF" } },
      alignment: { horizontal: "center", vertical: "center", wrapText: true },
      fill: { type: "pattern", patternType: "solid", fgColor: { rgb: "4E2A84" } },
      border: {
        top: { style: "thin", color: { rgb: "EEEEEE" } },
        bottom: { style: "thin", color: { rgb: "EEEEEE" } },
        left: { style: "thin", color: { rgb: "EEEEEE" } },
        right: { style: "thin", color: { rgb: "EEEEEE" } },
      },
    };

    // Appliquer style d’entête et ajuster largeur colonnes d’après l’entête
    const range = XLSX.utils.decode_range(ws["!ref"]);
    const colWidths = [];
    for (let C = range.s.c; C <= range.e.c; ++C) {
      const cellRef = XLSX.utils.encode_cell({ r: 0, c: C });
      const cell = ws[cellRef] || {};
      cell.s = headerStyle;
      ws[cellRef] = cell;
      const headerText = String(header[C] ?? "");
      colWidths.push({ wch: Math.min(40, Math.max(12, Math.ceil(headerText.length * 1.1))) });
    }
    ws["!rows"] = [{ hpt: 28 }]; // hauteur de la ligne d’entête
    ws["!cols"] = colWidths;

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Fiches");
    XLSX.writeFile(wb, `fiches-experience_${new Date().toISOString().slice(0,10)}.xlsx`);
  }

  return (
    <div className="min-h-screen bg-slate-50 print:bg-white">
      {/* Styles print globaux pour préserver les couleurs */}
      <style>{`
        @media print {
          html, body { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
        }
      `}</style>

      {/* Bandeau */}
      <div className="bg-[#4E2A84] text-white
                      print:bg-[#4E2A84] print:text-white
                      print:[-webkit-print-color-adjust:exact]
                      print:[print-color-adjust:exact]">
        <div className="max-w-6xl mx-auto px-4 py-6 flex flex-col gap-2 md:flex-row md:items-center md:justify-between">
          <div className="flex items-center gap-3">
            {/* Place logo.png dans /public et ajuste la taille avec w-XX h-XX */}
            <img src="logo.png" alt="Logo" className="w-20 h-20 print:w-16 print:h-16" />
            <div>
              <h1 className="text-2xl md:text-3xl font-bold tracking-tight">Fiches Expérience</h1>
              <p className="text-white/80 text-sm md:text-base print:text-white">
                Analysez, saisissez et retrouvez vos expériences
              </p>
            </div>
          </div>
          <div className="flex flex-wrap gap-2 items-center print:hidden">
            <button onClick={exportXLSX} className="px-3 py-2 rounded-xl bg-white/10 hover:bg-white/20 border border-white/20 shadow-sm transition">Exporter en XLSX</button>
            <button onClick={resetForm} className="px-3 py-2 rounded-xl bg-white text-[#4E2A84] font-semibold shadow-sm hover:opacity-95 transition">Nouvelle fiche</button>
            <button onClick={() => window.print()} className="px-3 py-2 rounded-xl bg-white/10 hover:bg-white/20 border border-white/20 shadow-sm transition">Imprimer en PDF</button>
          </div>
        </div>
      </div>

      {/* Formulaire */}
      <div className="max-w-6xl mx-auto p-4 space-y-6">
        <form onSubmit={handleSubmit} className="bg-white rounded-2xl p-5 shadow-md border border-slate-200 space-y-4">
          <div className="grid md:grid-cols-3 gap-4">
            <Input label="N°"
              value={editing.numero} onChange={(v) => setEditing(s => ({ ...s, numero: v }))} />
            <Input label="Période (dates)"
              value={editing.periode} onChange={(v) => setEditing(s => ({ ...s, periode: v }))} placeholder="ex: Automne 2023" />
            <Input label="Intitulé de l’expérience" required
              value={editing.titre} onChange={(v) => setEditing(s => ({ ...s, titre: v }))} />
          </div>

          <Section title="Contexte / Organisation" subtitle="💡 Cette section doit permettre de décrire l’environnement de l’expérience">
            <Input label="Type d’entreprise ou organisation"
              help="ℹ️ Indiquer dans quel type de structure l'expérience s'est déroulée : Association, TPE, PME, administration, laboratoire, etc."
              value={editing.typeOrganisation} onChange={(v) => setEditing(s => ({ ...s, typeOrganisation: v }))} />
            <Input label="Produits / marché / activité"
              help="ℹ️ Que fait la structure ? Quels type de produits, ou services propose-t-elle ? Vers quel public se tourne-t-elle ? (En quelques mots)"
              value={editing.produitsMarcheActivite} onChange={(v) => setEditing(s => ({ ...s, produitsMarcheActivite: v }))} />
            <Input label="Secteur d’activité"
              help="ℹ️ Secteur économique ou domaine (ex. Culture, Santé, Numérique…)."
              value={editing.secteur} onChange={(v) => setEditing(s => ({ ...s, secteur: v }))} />
            <Input label="Effectif (si connu)"
              help="ℹ️ Nombre approximatif de personnes (ex. 10, 50–100…)."
              value={editing.effectif} onChange={(v) => setEditing(s => ({ ...s, effectif: v }))} />
            <TextArea label="Climat social"
              help="ℹ️ L’ambiance au travail et la qualité des relations entre les salariés, leurs collègues, les managers et la direction."
              value={editing.climatSocial} onChange={(v) => setEditing(s => ({ ...s, climatSocial: v }))} />
            <TextArea label="Culture de l’entreprise (facultatif)"
              help="ℹ️ L’ensemble des valeurs, habitudes, règles implicites et manières de faire qui structurent la vie de l’organisation. Ce qui définit son style ou sa façon de travailler, ce qui est encouragé ou découragé, et la manière dont on y prend (ou non) des décisions"
              value={editing.cultureEntreprise} onChange={(v) => setEditing(s => ({ ...s, cultureEntreprise: v }))} />
          </Section>

          <Section title="Rôle et activités" subtitle="💡 Cette section doit permettre de décrire ce qui a été réalisé dans la situation, l'expérience">
            <TextArea label="Mission (rôle, activités principales)"
              help="⚙️ Ce qui a été fait concrètement (verbes d’action, livrables). Ce qui était attendu, ce qu'il vous incombait de réaliser"
              value={editing.mission} onChange={(v) => setEditing(s => ({ ...s, mission: v }))} />
            <TextArea label="Responsabilités assurées"
              help="⚙️ Ce qui a été pris en charge (budget, délais, coordination…). Les actions, les activités, dont vous aviez la responsabilité"
              value={editing.responsabilites} onChange={(v) => setEditing(s => ({ ...s, responsabilites: v }))} />
            <TextArea label="Environnement"
              help="⚙️ Outils, cadre, contraintes (techniques, calendrier, sécurité, moyens etc…) qui contextualise l'expérience en question."
              value={editing.environnement} onChange={(v) => setEditing(s => ({ ...s, environnement: v }))} />
            <Input label="Tags (mots-clés)"
              help="🏷️ Mots-clés séparés par virgule ou point-virgule (ex. logistique; communication)."
              value={editing.tags} onChange={(v) => setEditing(s => ({ ...s, tags: v }))} placeholder="ex: bénévolat; culturel; logistique" />
          </Section>

          <Section title="Compétences mobilisées" subtitle="💡 Dans cette section, vous devez décrire les compétences qui étaient attendues dès le départ pour remplir votre mission et sur lesquelles vous vous êtes appuyé pour agir.">
            <TextArea label="Connaissances"
              help="👉  Ce que l’on sait : théories, faits, notions, concepts, règles... Savoirs théoriques ou procéduraux qui étaient nécéssaires pour aborder la situation qu'engendre l'expérience."
              value={editing.competencesMobilisees.connaissances}
              onChange={(v) => setEditing(s => ({ ...s, competencesMobilisees: { ...s.competencesMobilisees, connaissances: v } }))} />
            <TextArea label="Savoir-faire"
              help="👉  Ce que l’on sait faire : capacité à appliquer ses connaissances dans l’action, en action . Gestes, méthodes, techniques mises en œuvre..."
              value={editing.competencesMobilisees.savoirFaire}
              onChange={(v) => setEditing(s => ({ ...s, competencesMobilisees: { ...s.competencesMobilisees, savoirFaire: v } }))} />
            <TextArea label="Savoir-être"
              help="👉  La manière d’être : attitudes, comportements et qualités relationnelles qui sont nécésaires et doivent être mobilisés en situation(ex. rigueur, autonomie)."
              value={editing.competencesMobilisees.savoirEtre}
              onChange={(v) => setEditing(s => ({ ...s, competencesMobilisees: { ...s.competencesMobilisees, savoirEtre: v } }))} />
          </Section>

          <Section title="Compétences approchées ou acquises (développées)" subtitle="💡 Dans cette partie, vous devez réfléchir aux compétences que cette expérience vous a permis de révéler, développer ou renforcer. Ce sont les apprentissages concrets et les progrès réalisés grâce à cette expérience">
            <TextArea label="Connaissances"
              help="👉  Savoirs théoriques ou procéduraux nouvellement découverts ou approfondis, acquis en toute ou partie."
              value={editing.competencesDeveloppees.connaissances}
              onChange={(v) => setEditing(s => ({ ...s, competencesDeveloppees: { ...s.competencesDeveloppees, connaissances: v } }))} />
            <TextArea label="Savoir-faire"
              help="👉  Nouvelles méthodes/techniques de mises en oeuvre acquises ou partiellement acquises durant l'expérience."
              value={editing.competencesDeveloppees.savoirFaire}
              onChange={(v) => setEditing(s => ({ ...s, competencesDeveloppees: { ...s.competencesDeveloppees, savoirFaire: v } }))} />
            <TextArea label="Savoir-être"
              help="👉  Évolutions d’attitudes ou de postures engendrées par le vécu de l'expérience, la situation."
              value={editing.competencesDeveloppees.savoirEtre}
              onChange={(v) => setEditing(s => ({ ...s, competencesDeveloppees: { ...s.competencesDeveloppees, savoirEtre: v } }))} />
          </Section>

          <Section title="Points positifs / négatifs & bilan" subtitle="💡 Cette section vous permet de mettre en avant les réussites de votre expérience mais aussi d'analyser les aspects négatifs de votre expérience et expliquer comment vous les avez gérés" >
            <TextArea label="Résultats"
              help="✔️ Il s'agit ici d'identifier et/ou lister des résultats concrets, livrables, effets mesurables... issus de votre activité dans la situation."
              value={editing.pointsPositifs.resultats}
              onChange={(v) => setEditing(s => ({ ...s, pointsPositifs: { ...s.pointsPositifs, resultats: v } }))} />
            <TextArea label="Éléments de satisfaction"
              help="👍 Ce qui a bien fonctionné et fait plaisir/valeur."
              value={editing.pointsPositifs.satisfactions}
              onChange={(v) => setEditing(s => ({ ...s, pointsPositifs: { ...s.pointsPositifs, satisfactions: v } }))} />
            <TextArea label="Éléments d’insatisfaction"
              help="👎 Ce qui a posé problème ou a manqué, ce qui a pu être mal vécu dans la situation."
              value={editing.pointsNegatifs.insatisfactions}
              onChange={(v) => setEditing(s => ({ ...s, pointsNegatifs: { ...s.pointsNegatifs, insatisfactions: v } }))} />
            <TextArea label="Régulation (solutions, améliorations)"
              help="💪 Ce qui a pu ou pourrait être ajusté une prochaine fois dans ce type de situation. La façon dont vous avez gérées des dificultés"
              value={editing.pointsNegatifs.regulation}
              onChange={(v) => setEditing(s => ({ ...s, pointsNegatifs: { ...s.pointsNegatifs, regulation: v } }))} />
            <TextArea label="Bilan global"
              help="📝 C’est une réflexion générale sur ce que cette expérience vous a apporté. On peut mettre en avant les bénéfices de l’expérience, tout en identifiant ce que l'on pourrait perfectionner.  "
              value={editing.bilan} onChange={(v) => setEditing(s => ({ ...s, bilan: v }))} />
            <TextArea label="Notes libres"
              help="🌟 Idées diverses, liens, rappels."
              value={editing.notes} onChange={(v) => setEditing(s => ({ ...s, notes: v }))} />
          </Section>

          <div className="flex gap-2 justify-end print:hidden">
            {isEditing && <button type="button" onClick={resetForm} className="px-4 py-2 rounded-xl border border-slate-300 shadow-sm hover:bg-slate-50 transition">Annuler</button>}
            <button type="submit" className="px-4 py-2 rounded-xl bg-[#4E2A84] text-white shadow-sm hover:opacity-90 transition">
              {isEditing ? "Enregistrer les modifications" : "Enregistrer la fiche"}
            </button>
          </div>
        </form>

        {/* Recherche / Filtres */}
        <div className="bg-white rounded-2xl p-4 shadow-sm border border-slate-200 print:hidden">
          <div className="grid md:grid-cols-3 gap-3">
            <label className="block">
              <span className="block text-sm font-medium mb-1 text-slate-700">Recherche plein texte</span>
              <input className="w-full border border-slate-200 rounded-2xl px-3 py-2 focus:outline-none focus:ring-2 focus:ring-[#4E2A84]" placeholder="titre, mission, secteur, compétences..."
                value={query} onChange={(e) => setQuery(e.target.value)} />
            </label>
            <label className="block">
              <span className="block text-sm font-medium mb-1 text-slate-700">Filtrer par secteur</span>
              <select className="w-full border border-slate-200 rounded-2xl px-3 py-2 focus:outline-none focus:ring-2 focus:ring-[#4E2A84]" value={filterSecteur} onChange={(e) => setFilterSecteur(e.target.value)}>
                <option value="">(Tous secteurs)</option>
                {secteurs.map((s) => (<option key={s} value={s}>{s}</option>))}
              </select>
            </label>
            <div className="flex items-end">
              <button onClick={() => { setQuery(""); setFilterSecteur(""); }} className="px-3 py-2 border border-slate-300 rounded-2xl shadow-sm hover:bg-slate-50 transition">Réinitialiser</button>
            </div>
          </div>
        </div>

        {/* Tableau */}
        <div className="overflow-x-auto bg-white rounded-2xl shadow-sm border border-slate-200">
          <table className="min-w-full table-fixed text-sm">
            <colgroup>
              <col className="w-20" />            {/* N° */}
              <col className="w-[22rem]" />       {/* Intitulé */}
              <col className="w-36" />            {/* Période */}
              <col className="w-56" />            {/* Secteur */}
              <col className="w-56" />            {/* Organisation */}
              <col className="w-28" />            {/* Créée le */}
              <col />                             {/* Actions */}
            </colgroup>

            <thead className="bg-[#4E2A84]">
              <tr>
                {[
                  ["numero", "N°"],
                  ["titre", "Intitulé"],
                  ["periode", "Période"],
                  ["secteur", "Secteur"],
                  ["typeOrganisation", "Organisation"],
                  ["createdAt", "Créée le"],
                ].map(([key, label]) => (
                  <th
                    key={key}
                    onClick={() => toggleSort(key)}
                    className="px-3 py-3 font-bold text-white text-center cursor-pointer select-none group"
                  >
                    <span className="inline-flex items-center gap-1">
                      {label}
                      {sortKey === key ? (
                        <span className="text-white/70 text-xs">
                          {sortDir === "asc" ? "▲" : "▼"}
                        </span>
                      ) : (
                        <span className="opacity-0 group-hover:opacity-70 transition text-white/70 text-xs">
                          ↕
                        </span>
                      )}
                    </span>
                  </th>
                ))}
                <th className="px-3 py-3 font-bold text-white text-center print:hidden">Actions</th>
              </tr>
            </thead>
            <tbody>
              {filtered.length === 0 && (<tr><td colSpan={7} className="text-center text-slate-500 px-3 py-8">Aucune fiche pour l’instant.</td></tr>)}
              {filtered.map((x, i) => (
                <tr key={x.id} className={"border-t border-slate-100 " + (i % 2 ? "bg-slate-50/40" : "bg-white") }>
                  <td className="px-3 py-2 whitespace-nowrap">{x.numero}</td>
                  <td className="px-3 py-2 min-w-[16rem]">
                    <div className="font-medium text-slate-800">{x.titre}</div>
                    <div className="mt-1 flex flex-wrap gap-1">
                      {x.tags?.split(/[,;]/).map(t => t.trim()).filter(Boolean).slice(0,4).map((t, idx) => (
                        <span key={idx} className="text-xs px-2 py-0.5 rounded-full bg-[#4E2A84]/10 text-[#4E2A84] border border-[#4E2A84]/20">{t}</span>
                      ))}
                    </div>
                  </td>
                  <td className="px-3 py-2 whitespace-nowrap">{x.periode}</td>
                  <td className="px-3 py-2 whitespace-normal break-words align-top">{x.secteur}</td>
                  <td className="px-3 py-2">{x.typeOrganisation}</td>
                  <td className="px-3 py-2 whitespace-nowrap">{new Date(x.createdAt).toLocaleDateString()}</td>
                  <td className="px-3 py-2 print:hidden">
                    <div className="flex gap-2">
                      <button
                        className="px-2 py-1 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 transition"
                        onClick={() => printOne(x)}
                      >
                        PDF
                      </button>
                      <button className="px-2 py-1 rounded-xl border border-slate-300 hover:bg-slate-50 transition" onClick={() => editItem(x)}>Éditer</button>
                      <button className="px-2 py-1 rounded-xl border border-slate-300 hover:bg-slate-50 transition" onClick={() => duplicateItem(x)}>Dupliquer</button>
                      <button className="px-2 py-1 rounded-xl border border-rose-200 text-rose-600 hover:bg-rose-50 transition" onClick={() => deleteItem(x.id)}>Supprimer</button>
                    </div>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        {/* Vue d’impression dédiée pour une fiche (affichée uniquement en impression) */}
        {printItem && (
          <div className="hidden print:block">
            <div className="max-w-3xl mx-auto p-8">
              <h1 className="text-2xl font-bold text-center mb-6">{printItem.titre || "Fiche expérience"}</h1>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-2 text-sm mb-4">
                <div><strong>N°</strong> : {printItem.numero || "-"}</div>
                <div><strong>Période</strong> : {printItem.periode || "-"}</div>
                <div><strong>Secteur</strong> : {printItem.secteur || "-"}</div>
                <div><strong>Type d’organisation</strong> : {printItem.typeOrganisation || "-"}</div>
              </div>

              <hr className="my-4" />

              <section className="mb-3">
                <h2 className="font-semibold">Produits / marché / activité</h2>
                <p className="whitespace-pre-wrap">{printItem.produitsMarcheActivite || "-"}</p>
              </section>

              <section className="mb-3">
                <h2 className="font-semibold">Mission</h2>
                <p className="whitespace-pre-wrap">{printItem.mission || "-"}</p>
              </section>

              <section className="mb-3">
                <h2 className="font-semibold">Responsabilités</h2>
                <p className="whitespace-pre-wrap">{printItem.responsabilites || "-"}</p>
              </section>

              <section className="mb-3">
                <h2 className="font-semibold">Environnement</h2>
                <p className="whitespace-pre-wrap">{printItem.environnement || "-"}</p>
              </section>

              <section className="mb-3">
                <h2 className="font-semibold">Compétences mobilisées</h2>
                <p className="whitespace-pre-wrap"><strong>Connaissances : </strong>{printItem?.competencesMobilisees?.connaissances || "-"}</p>
                <p className="whitespace-pre-wrap"><strong>Savoir-faire : </strong>{printItem?.competencesMobilisees?.savoirFaire || "-"}</p>
                <p className="whitespace-pre-wrap"><strong>Savoir-être : </strong>{printItem?.competencesMobilisees?.savoirEtre || "-"}</p>
              </section>

              <section className="mb-3">
                <h2 className="font-semibold">Compétences développées</h2>
                <p className="whitespace-pre-wrap"><strong>Connaissances : </strong>{printItem?.competencesDeveloppees?.connaissances || "-"}</p>
                <p className="whitespace-pre-wrap"><strong>Savoir-faire : </strong>{printItem?.competencesDeveloppees?.savoirFaire || "-"}</p>
                <p className="whitespace-pre-wrap"><strong>Savoir-être : </strong>{printItem?.competencesDeveloppees?.savoirEtre || "-"}</p>
              </section>

              <section className="mb-3">
                <h2 className="font-semibold">Points positifs</h2>
                <p className="whitespace-pre-wrap"><strong>Résultats : </strong>{printItem?.pointsPositifs?.resultats || "-"}</p>
                <p className="whitespace-pre-wrap"><strong>Satisfactions : </strong>{printItem?.pointsPositifs?.satisfactions || "-"}</p>
              </section>

              <section className="mb-3">
                <h2 className="font-semibold">Points négatifs</h2>
                <p className="whitespace-pre-wrap"><strong>Insatisfactions : </strong>{printItem?.pointsNegatifs?.insatisfactions || "-"}</p>
                <p className="whitespace-pre-wrap"><strong>Régulation : </strong>{printItem?.pointsNegatifs?.regulation || "-"}</p>
              </section>

              <section className="mb-3">
                <h2 className="font-semibold">Bilan</h2>
                <p className="whitespace-pre-wrap">{printItem.bilan || "-"}</p>
              </section>

              <section className="mb-3">
                <h2 className="font-semibold">Notes</h2>
                <p className="whitespace-pre-wrap">{printItem.notes || "-"}</p>
              </section>

              <section className="mb-3">
                <h2 className="font-semibold">Tags</h2>
                <p className="whitespace-pre-wrap">{printItem.tags || "-"}</p>
              </section>

              <div className="text-xs text-right mt-6">
                <span>Créée le {printItem.createdAt ? new Date(printItem.createdAt).toLocaleDateString() : "-"}</span>
                {printItem.updatedAt && <span> • Modifiée le {new Date(printItem.updatedAt).toLocaleDateString()}</span>}
              </div>
            </div>
          </div>
        )}

        <footer className="text-xs text-slate-500 print:hidden">
          <p>Données sauvegardées automatiquement dans Moodle (SCORM). Export XLSX et impression disponibles.</p>
        </footer>
      </div>
    </div>
  );
}
