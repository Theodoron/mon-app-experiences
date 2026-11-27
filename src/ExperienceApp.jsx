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
    if (this.api && this.version) return true;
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
  getCompletionStatus() {
    if (this.version === "2004") return this.getValue("cmi.completion_status");
    if (this.version === "1.2") return this.getValue("cmi.core.lesson_status");
    return "";
  },
  isCompleted() {
    return ["completed", "passed"].includes(this.getCompletionStatus());
  },
  setIncomplete() {
    if (this.isCompleted()) return;
    if (this.version === "2004") this.setValue("cmi.completion_status", "incomplete");
    else if (this.version === "1.2") this.setValue("cmi.core.lesson_status", "incomplete");
  },
  setCompleted() {
    if (this.version === "2004") this.setValue("cmi.completion_status", "completed");
    else if (this.version === "1.2") this.setValue("cmi.core.lesson_status", "completed");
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
    // Keep the unchanged teaching example by reference, rather than storing its full text.
    const exampleContent = ({ id: _id, createdAt: _createdAt, updatedAt: _updatedAt, ...content }) => {
      void _id; void _createdAt; void _updatedAt;
      return JSON.stringify(content);
    };
    const data = obj.map(item => exampleContent(item) === exampleContent(exampleExperience)
      ? { exampleRef: true, id: item.id, createdAt: item.createdAt, updatedAt: item.updatedAt }
      : item);
    const raw = JSON.stringify({ v: 4, c: "lz-uri", data });
    const uri = LZString.compressToEncodedURIComponent(raw) || "";
    return PREFIX_URI + uri;
  },
  decode(str) {
    if (!str) return null;
    try {
      if (str.startsWith(PREFIX_URI)) {
        const json = LZString.decompressFromEncodedURIComponent(str.slice(PREFIX_URI.length));
        if (!json) return null; const parsed = JSON.parse(json);
        if (parsed?.v === 4 && Array.isArray(parsed.data)) {
          return parsed.data.map(item => item.exampleRef === true
            ? { ...exampleExperience, id: item.id, createdAt: item.createdAt, updatedAt: item.updatedAt }
            : item);
        }
        return parsed?.data ?? null;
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

const LOGO_SRC = "logo.png?v=20260626";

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

function hasText(value) {
  return typeof value === "string" && value.trim().length > 0;
}

function isExampleExperience(item) {
  return item?.numero === "EX-1";
}

function hasAnyCompetence(item) {
  return [
    item?.competencesMobilisees?.connaissances,
    item?.competencesMobilisees?.savoirFaire,
    item?.competencesMobilisees?.savoirEtre,
    item?.competencesDeveloppees?.connaissances,
    item?.competencesDeveloppees?.savoirFaire,
    item?.competencesDeveloppees?.savoirEtre,
  ].some(hasText);
}

function isCompletionReadyExperience(item) {
  return (
    !isExampleExperience(item) &&
    hasText(item?.titre) &&
    hasText(item?.mission) &&
    hasAnyCompetence(item) &&
    hasText(item?.bilan)
  );
}

function hasCompletionReadyExperience(items) {
  return Array.isArray(items) && items.some(isCompletionReadyExperience);
}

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
  const [visible, setVisible] = useState(false);
  const boxRef = useRef(null);
  useOnClickOutside(boxRef, () => setOpen(false));

  useEffect(() => {
    if (open) {
      setVisible(true);
      return undefined;
    }
    const timeout = setTimeout(() => setVisible(false), 180);
    return () => clearTimeout(timeout);
  }, [open]);

  useEffect(() => {
    const onEsc = (e) => e.key === "Escape" && setOpen(false);
    document.addEventListener("keydown", onEsc);
    return () => document.removeEventListener("keydown", onEsc);
  }, []);

  if (!text) return null;
  const helpIcons = {
    "ℹ": "M12 11v6M12 7h.01M21 12a9 9 0 1 1-18 0 9 9 0 0 1 18 0Z",
    "⚙": "m10 3-.5 3-2 1-3-.5-2 3 2 2v2l-2 2 2 3 3-.5 2 1 .5 3h4l.5-3 2-1 3 .5 2-3-2-2v-2l2-2-2-3-3 .5-2-1L14 3h-4ZM15 12a3 3 0 1 1-6 0 3 3 0 0 1 6 0Z",
    "🏷": "M3 3h8l10 10-8 8L3 11V3ZM7 7h.01",
    "👉": "M4 12h15m-6-6 6 6-6 6",
    "✔": "m5 12 4 4L19 6",
    "👍": "M7 10v11H3V10h4Zm0 0 5-8a2 2 0 0 1 2 2l-1 6h6a2 2 0 0 1 2 2l-2 7a2 2 0 0 1-2 2H7",
    "👎": "M7 14V3H3v11h4Zm0 0 5 8a2 2 0 0 0 2-2l-1-6h6a2 2 0 0 0 2-2l-2-7a2 2 0 0 0-2-2H7",
    "💪": "M20 7v5h-5M4 17v-5h5M6 7a7 7 0 0 1 12-2l2 2M4 17l2 2a7 7 0 0 0 12-2",
    "📝": "M14 3H5v18h14v-9M9 15l1-4L18 3l3 3-8 8-4 1ZM16 5l3 3",
    "🌟": "m12 3 2.8 5.7 6.2.9-4.5 4.4 1.1 6.2-5.6-3-5.6 3 1.1-6.2L3 9.6l6.2-.9L12 3Z",
  };
  const helpSymbol = Array.from(text)[0];
  const helpIcon = helpIcons[helpSymbol];
  const helpContent = helpIcon ? text.slice(helpSymbol.length).replace(/^\uFE0F?\s*/, "") : text;
  return (
    <span className="relative inline-block align-middle">
      <button
        type="button"
        onClick={() => setOpen((o) => !o)}
        aria-label="Aide"
        className="ml-4 inline-flex items-center justify-center w-4 h-4 rounded-full text-[9 px] leading-none print:hidden
           pop-help text-white bg-[#F4A261] hover:bg-[#E98F45]
           ring-1 ring-white/40 focus:outline-none focus:ring-2 focus:ring-orange-300/60"
        title="Aide"
      >
        ?
      </button>
      {visible && (
        <div
          ref={boxRef}
          className={`pop-tooltip absolute z-20 mt-2 w-72 max-w-[80vw] right-0 print:hidden
             bg-[#FFFBF6] border border-[#FFF0E0] text-slate-700
             shadow-xl rounded-xl p-3 text-sm
             origin-top-right
             ${open ? "animate-[help-pop-in_220ms_cubic-bezier(.2,1.4,.35,1)_both]" : "animate-[help-pop-out_160ms_ease-in_both] pointer-events-none"}`}
        >
          {helpIcon && (
            <svg className="pop-tooltip-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
              <path d={helpIcon} />
            </svg>
          )}
          {helpContent}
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
                  focus:outline-none focus:ring-2 focus:ring-[#20234A] focus:border-[#20234A]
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
  const textareaRef = useRef(null);
  const minHeightRef = useRef(0);

  useEffect(() => {
    const el = textareaRef.current;
    if (!el) return;
    if (!minHeightRef.current) minHeightRef.current = el.offsetHeight;

    el.style.height = "auto";
    el.style.height = `${Math.max(el.scrollHeight, minHeightRef.current)}px`;
  }, [value, rows]);

  return (
    <label className="block mb-3">
      <Label help={help}>{label}</Label>
      <textarea
        ref={textareaRef}
        className="w-full bg-white border border-slate-200 rounded-2xl px-3 py-2 shadow-sm resize-none overflow-hidden focus:outline-none focus:ring-2 focus:ring-[#20234A] focus:border-[#20234A] placeholder:text-slate-400"
        value={value}
        onChange={(e) => onChange(e.target.value)}
        rows={rows}
        placeholder={placeholder}
      />
    </label>
  );
}

function Section({ title, children, subtitle, icon }) {
  return (
    <div className="pop-section bg-[#FFFBF6] rounded-2xl p-5 shadow-sm border border-[#FFF0E0]">
      <div className="mb-4">
        <h3 className="pop-section-title text-xl font-semibold text-[#20234A]">
          <svg className="pop-section-icon print:hidden" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
            <path d={icon} />
          </svg>
          {title}
        </h3>
        {subtitle && <p className="text-base text-slate-500 mt-1">{subtitle}</p>}
      </div>
      <div className="grid md:grid-cols-2 gap-4">{children}</div>
    </div>
  );
}

function IntroIcon({ type }) {
  const paths = {
    start: (
      <>
        <path d="M5 4h14a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2H9l-6 4V6a2 2 0 0 1 2-2Z" />
        <path d="M7 9h10M7 13h6" />
      </>
    ),
    write: (
      <>
        <path d="M12 20h9" />
        <path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4Z" />
      </>
    ),
    search: (
      <>
        <circle cx="11" cy="11" r="7" />
        <path d="m16 16 4 4" />
      </>
    ),
    example: (
      <>
        <path d="M6 3h9l5 5v13H6Z" />
        <path d="M14 3v6h6" />
        <path d="M9 14h6" />
        <path d="M9 18h4" />
      </>
    ),
  };

  return (
    <span className="inline-flex h-6 w-6 shrink-0 items-center justify-center rounded-full bg-[#FFF0E0] text-[#C9772F]">
      <svg viewBox="0 0 24 24" aria-hidden="true" className="h-3.5 w-3.5 fill-none stroke-current stroke-2 stroke-linecap-round stroke-linejoin-round">
        {paths[type]}
      </svg>
    </span>
  );
}

function PrintField({ label, value }) {
  return (
    <div className="break-inside-avoid">
      <dt className="text-[10px] font-bold uppercase tracking-wide text-slate-500">{label}</dt>
      <dd className="mt-1 text-sm font-semibold text-[#20234A]">{value || "-"}</dd>
    </div>
  );
}

function PrintSection({ title, children, icon }) {
  return (
    <section className="break-inside-avoid rounded-xl border border-slate-200 bg-white p-4 shadow-sm">
      <h2 className="mb-2 border-b border-[#FFF0E0] pb-2 text-sm font-bold uppercase tracking-wide text-[#20234A]">
        <svg className="pop-print-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d={icon} /></svg>
        {title}
      </h2>
      <div className="space-y-2 text-[13px] leading-relaxed text-slate-700">{children}</div>
    </section>
  );
}

function PrintText({ label, value }) {
  return (
    <p className="whitespace-pre-wrap">
      {label && <strong className="text-slate-800">{label} : </strong>}
      {value || "-"}
    </p>
  );
}

function GlobalStyles() {
  return (
    <style>{`
      @media print {
        @page { size: A4; margin: 12mm; }
        html, body { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
        body { background: #FFFEFB; }
      }
      @keyframes help-pop-in {
        0% { opacity: 0; transform: translateY(-6px) scale(0.9); }
        70% { opacity: 1; transform: translateY(1px) scale(1.04); }
        100% { opacity: 1; transform: translateY(0) scale(1); }
      }
      @keyframes help-pop-out {
        0% { opacity: 1; transform: translateY(0) scale(1); }
        100% { opacity: 0; transform: translateY(-5px) scale(0.92); }
      }
      @keyframes page-enter {
        0% { opacity: 0; transform: translateY(14px) scale(0.985); filter: blur(3px); }
        100% { opacity: 1; transform: translateY(0) scale(1); filter: blur(0); }
      }
    `}</style>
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
  const [hasStarted, setHasStarted] = useState(false);
  const [isPageEntering, setIsPageEntering] = useState(true);

  function goToPage(started) {
    setHasStarted(started);
    setIsPageEntering(false);
    requestAnimationFrame(() => setIsPageEntering(true));
  }

  // Impression d'une fiche unique
  const [printItem, setPrintItem] = useState(null);
  function printOne(it) {
    setPrintItem(it);
  }
  function printCurrent() {
    setPrintItem({ ...editing });
  }
  useEffect(() => {
    if (!printItem) return;
    const frame = requestAnimationFrame(() => window.print());
    return () => cancelAnimationFrame(frame);
  }, [printItem]);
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
  function persist(listToSave, options = {}) {
    try {
      if (SCORM.api) {
        const payload = Codec.encode(listToSave || []);
        if (!SCORM.setSuspendData(payload)) {
          throw new Error("Moodle a refusé les données de la fiche (capacité de sauvegarde possiblement dépassée).");
        }
        SCORM.setExitSuspend();
        if (options.markCompleted || hasCompletionReadyExperience(listToSave)) SCORM.setCompleted();
        else SCORM.setIncomplete();
        if (!SCORM.commit()) throw new Error("Moodle n’a pas confirmé la sauvegarde.");
      }
      return true;
    } catch (error) {
      alert(`${error.message}\nVotre saisie est conservée. Ne fermez pas la page avant d’avoir sauvegardé vos données.`);
      return false;
    }
  }

  // Handlers
  function resetForm() { setEditing(emptyExperience()); setIsEditing(false); }
  function handleSubmit(e) {
    e.preventDefault();
    if (!editing.titre?.trim()) { alert("L'intitulé est requis."); return; }
    const now = new Date().toISOString();
    const updated = isEditing
      ? list.map(x => (x.id === editing.id ? { ...editing, updatedAt: now } : x))
      : [{ ...editing, updatedAt: now }, ...list];
    if (!persist(updated)) return;
    setList(updated);
    resetForm();
  }
  function editItem(it) { setEditing({ ...it }); setIsEditing(true); window.scrollTo({ top: 0, behavior: "smooth" }); }
  function duplicateItem(it) {
    const copy = { ...it, id: uid(), createdAt: new Date().toISOString(), updatedAt: new Date().toISOString(), numero: it.numero ? `${it.numero}-bis` : "" };
    const updated = [copy, ...list];
    if (persist(updated)) setList(updated);
  }
  function deleteItem(id) {
    if (confirm("Supprimer cette fiche ?")) {
      const updated = list.filter(x => x.id !== id);
      if (!persist(updated)) return;
      setList(updated);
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
      fill: { type: "pattern", patternType: "solid", fgColor: { rgb: "20234A" } },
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

  if (!hasStarted) {
    return (
      <div className={`pop-interface pop-home min-h-screen bg-[#FFFBF6] text-slate-800 print:bg-white ${isPageEntering ? "animate-[page-enter_360ms_cubic-bezier(.22,1,.36,1)_both]" : "opacity-0"}`}>
        <GlobalStyles />
        <div className="pop-header bg-[#1F234B] text-white shadow-md shadow-slate-900/20
                        print:bg-[#1F234B] print:text-white
                        print:[-webkit-print-color-adjust:exact]
                        print:[print-color-adjust:exact]">
          <div className="max-w-6xl mx-auto px-4 py-6 flex flex-col gap-2 md:flex-row md:items-center md:justify-between">
            <div className="flex items-center gap-3">
              <button
                type="button"
                onClick={() => goToPage(false)}
                className="rounded-full focus:outline-none focus:ring-2 focus:ring-[#F3B455] focus:ring-offset-2 focus:ring-offset-[#1F234B]"
                aria-label="Retourner à la page d'accueil"
              >
                <svg className="pop-brand-icon print:hidden" viewBox="0 0 40 40" fill="none" aria-hidden="true">
                  <rect width="40" height="40" rx="11" fill="currentColor" />
                  <circle cx="20" cy="20" r="12" stroke="white" strokeWidth="1.25" opacity=".9" />
                  <path d="M20 8v2m12 10h-2M20 32v-2M8 20h2" stroke="white" strokeWidth="1.25" strokeLinecap="round" opacity=".65" />
                  <path d="m26 14-3.5 8.5L14 26l3.5-8.5L26 14Z" stroke="white" strokeWidth="1.25" strokeLinejoin="round" />
                  <path d="m26 14-8.5 3.5 5 5L26 14Z" fill="#C27832" stroke="#C27832" strokeWidth=".5" strokeLinejoin="round" />
                  <circle cx="20" cy="20" r="1.25" fill="white" />
                </svg>
                <img src={LOGO_SRC} alt="Logo" className="hidden print:block print:w-16 print:h-16" />
              </button>
              <div>
                <h1 className="text-2xl md:text-3xl font-bold tracking-tight">Expériences & <span className="pop-title-accent">Compétences</span></h1>
                <p className="text-white/80 text-sm md:text-base print:text-white">
                  Analyser son parcours et formaliser ses acquis
                </p>
              </div>
            </div>
          </div>
        </div>

        <main className="max-w-6xl mx-auto px-4 py-8 md:py-12">
          <section className="grid lg:grid-cols-[1.25fr_0.75fr] gap-x-6 gap-y-12 lg:gap-x-10 lg:gap-y-0 items-start">
            <div className="flex flex-col justify-center">
              <p className="text-sm font-semibold uppercase tracking-wide text-[#C9772F] mb-3">
                <svg className="pop-start-icon" viewBox="0 0 24 24" fill="none" aria-hidden="true">
                  <circle cx="12" cy="12" r="9" stroke="currentColor" strokeWidth="1.5" />
                  <path d="m16 8-2.5 5.5L8 16l2.5-5.5L16 8Z" stroke="currentColor" strokeWidth="1.5" strokeLinejoin="round" />
                </svg>
                Avant de commencer
              </p>
              <h2 className="text-3xl md:text-5xl font-bold leading-tight text-[#20234A]">
                Expériences & <span className="pop-title-accent">Compétences</span>
              </h2>
              <p className="mt-5 text-lg text-slate-700 max-w-3xl">
                Cette application vous mène à une « relecture » de vos expériences afin de mieux comprendre ce qu'elles révèlent de vous : vos compétences, vos intérêts, vos façons d'agir. Ces réflexions offrent des pistes utiles dans une démarche d'orientation.
              </p>

              <div className="mt-7 flex flex-wrap gap-3">
                <button
                  type="button"
                  onClick={() => goToPage(true)}
                  className="pop-primary px-5 py-3 rounded-xl bg-[#1F234B] text-white font-semibold shadow-sm hover:bg-[#2A2F64] transition"
                >
                  <svg className="pop-access-icon" viewBox="0 0 24 24" fill="none" aria-hidden="true">
                    <rect x="7" y="5" width="13" height="16" rx="2" stroke="currentColor" strokeWidth="1.6" />
                    <path d="M16 5V3H4v14h3m4-7h5m-5 4h5m-5 4h3" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" />
                  </svg>
                  Accéder aux fiches
                </button>
              </div>
            </div>

            <div className="bg-white border border-[#FFF0E0] rounded-2xl p-4 md:p-5 shadow-sm">
              <h3 className="text-lg font-semibold text-[#20234A] mb-3">
                <svg className="pop-purpose-icon" viewBox="0 0 24 24" fill="none" aria-hidden="true">
                  <path d="M9 17v-1.2c0-1-.5-1.8-1.2-2.5a6 6 0 1 1 8.4 0c-.7.7-1.2 1.5-1.2 2.5V17H9Z" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" />
                  <path d="M9 20h6m-5 3h4" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" />
                </svg>
                À quoi sert cet outil ?
              </h3>
              <div className="space-y-3 text-[13px] leading-relaxed">
                <div className="border-l-4 border-[#F3B455] pl-4">
                  <p className="text-sm font-semibold text-slate-700 text-left">
                    Cette petite application doit permettre de garder une trace des expériences vécues, qu'elles soient personnelles, professionnelles, associatives ou autres. Elles peuvent être saisies, conservées et retrouvées facilement.
                  </p>
                </div>
                <div className="grid grid-cols-[1.5rem_1fr] gap-3 items-start">
                  <IntroIcon type="start" />
                  <p className="text-slate-600">
                    Dans un premier temps, elles s'écrivent simplement comme elles sont comprises, sans chercher à tout détailler.
                  </p>
                </div>
                <div className="grid grid-cols-[1.5rem_1fr] gap-3 items-start">
                  <IntroIcon type="write" />
                  <p className="text-slate-600">
                    Chaque fiche aide à décrire les activités réalisées, les contextes rencontrés et les compétences mobilisées ou développées.
                  </p>
                </div>
                <div className="grid grid-cols-[1.5rem_1fr] gap-3 items-start">
                  <IntroIcon type="search" />
                  <p className="text-slate-600">
                    Les expériences restent sauvegardées et se retrouvent dans le tableau en bas de page pour nourrir une réflexion, un projet ou un dossier.
                  </p>
                </div>
                <div className="grid grid-cols-[1.5rem_1fr] gap-3 items-start">
                  <IntroIcon type="example" />
                  <p className="text-slate-600">
                    Une fiche "Exemple" (EX-1) vous est proposée lors de votre première connexion. Consultez-la si vous souhaitez mieux comprendre les attendus pour ce type de document.
                  </p>
                </div>
              </div>
            </div>
          </section>
        </main>
      </div>
    );
  }

  return (
    <div className={`pop-interface min-h-screen bg-[#FFFEFB] print:bg-white ${isPageEntering ? "animate-[page-enter_360ms_cubic-bezier(.22,1,.36,1)_both]" : "opacity-0"}`}>
      <GlobalStyles />
      {/* Styles print globaux pour préserver les couleurs */}
      <style>{`
        @media print {
          @page { size: A4; margin: 12mm; }
          html, body { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
          body { background: #FFFEFB; }
        }
        @keyframes help-pop-in {
          0% { opacity: 0; transform: translateY(-6px) scale(0.9); }
          70% { opacity: 1; transform: translateY(1px) scale(1.04); }
          100% { opacity: 1; transform: translateY(0) scale(1); }
        }
        @keyframes help-pop-out {
          0% { opacity: 1; transform: translateY(0) scale(1); }
          100% { opacity: 0; transform: translateY(-5px) scale(0.92); }
        }
      `}</style>

      {/* Bandeau */}
      <div className={`${printItem ? "print:hidden " : ""}pop-header bg-[#1F234B] text-white shadow-md shadow-slate-900/20
                      print:bg-[#1F234B] print:text-white
                      print:[-webkit-print-color-adjust:exact]
                      print:[print-color-adjust:exact]`}>
        <div className="max-w-6xl mx-auto px-4 py-6 flex flex-col gap-2 md:flex-row md:items-center md:justify-between">
          <div className="flex items-center gap-3">
            {/* Place logo.png dans /public et ajuste la taille avec w-XX h-XX */}
            <button
              type="button"
              onClick={() => goToPage(false)}
              className="rounded-full focus:outline-none focus:ring-2 focus:ring-[#F3B455] focus:ring-offset-2 focus:ring-offset-[#1F234B]"
              aria-label="Retourner à la page d'accueil"
            >
              <svg className="pop-brand-icon print:hidden" viewBox="0 0 40 40" fill="none" aria-hidden="true">
                  <rect width="40" height="40" rx="11" fill="currentColor" />
                  <circle cx="20" cy="20" r="12" stroke="white" strokeWidth="1.25" opacity=".9" />
                  <path d="M20 8v2m12 10h-2M20 32v-2M8 20h2" stroke="white" strokeWidth="1.25" strokeLinecap="round" opacity=".65" />
                  <path d="m26 14-3.5 8.5L14 26l3.5-8.5L26 14Z" stroke="white" strokeWidth="1.25" strokeLinejoin="round" />
                  <path d="m26 14-8.5 3.5 5 5L26 14Z" fill="#C27832" stroke="#C27832" strokeWidth=".5" strokeLinejoin="round" />
                  <circle cx="20" cy="20" r="1.25" fill="white" />
                </svg>
                <img src={LOGO_SRC} alt="Logo" className="hidden print:block print:w-16 print:h-16" />
            </button>
            <div>
              <h1 className="text-2xl md:text-3xl font-bold tracking-tight">Expériences & <span className="pop-title-accent">Compétences</span></h1>
              <p className="text-white/80 text-sm md:text-base print:text-white">
                Analyser son parcours et formaliser ses acquis
              </p>
            </div>
          </div>
          <div className="flex flex-wrap gap-2 items-center print:hidden">
            <button onClick={exportXLSX} className="px-3 py-2 rounded-xl bg-white/10 hover:bg-white/20 border border-white/20 shadow-sm transition"><svg className="pop-toolbar-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d="M12 3v12m-4-4 4 4 4-4M4 16v5h16v-5" /></svg>Exporter en XLSX</button>
            <button onClick={resetForm} className="pop-primary px-3 py-2 rounded-xl bg-[#F3B455] text-[#20234A] font-semibold border-[0.5px] border-white shadow-sm hover:opacity-95 transition"><svg className="pop-toolbar-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d="M14 3H5v18h14V8l-5-5Zm0 0v5h5M8 14h8m-4-4v8" /></svg>Nouvelle fiche</button>
            <button onClick={printCurrent} className="px-3 py-2 rounded-xl bg-white/10 hover:bg-white/20 border border-white/20 shadow-sm transition"><svg className="pop-toolbar-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d="M7 8V3h10v5M7 17H4V9h16v8h-3M7 14h10v7H7v-7ZM17 11h.01" /></svg>Imprimer en PDF</button>
          </div>
        </div>
      </div>

      {/* Formulaire */}
      <div className="max-w-6xl mx-auto p-4 space-y-6">
        <h2 className="pop-form-heading print:hidden">Une fiche, une <span>Expérience</span></h2>
        <form onSubmit={handleSubmit} className={`${printItem ? "print:hidden " : ""}bg-white rounded-2xl p-5 shadow-md border border-slate-200 space-y-4`}>
          <div className="grid md:grid-cols-3 gap-4">
            <Input label="N°"
              value={editing.numero} onChange={(v) => setEditing(s => ({ ...s, numero: v }))} />
            <Input label={<><svg className="pop-field-icon print:hidden" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><rect x="3" y="5" width="18" height="16" rx="2" /><path d="M7 3v4m10-4v4M3 11h18M7 15h3m4 0h3" /></svg>Période (dates)</>}
              value={editing.periode} onChange={(v) => setEditing(s => ({ ...s, periode: v }))} placeholder="ex: Automne 2023" />
            <Input label={<><svg className="pop-field-icon print:hidden" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d="M3 3h8l10 10-8 8L3 11V3Z" /><circle cx="7.5" cy="7.5" r="1" /></svg>Intitulé de l’expérience</>} required
              value={editing.titre} onChange={(v) => setEditing(s => ({ ...s, titre: v }))} />
          </div>

          <Section icon="M4 21V5a2 2 0 0 1 2-2h8a2 2 0 0 1 2 2v16M16 9h4v12M2 21h20M8 7h4M8 11h4M8 15h4M8 21v-3h4v3" title="Contexte / Organisation" subtitle="💡 Cette section doit permettre de décrire l’environnement de l’expérience">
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

          <Section icon="M8 7V5a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2M5 7h14a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V9a2 2 0 0 1 2-2ZM3 12a22 22 0 0 0 18 0M12 12v3" title="Rôle et activités" subtitle="💡 Cette section doit permettre de décrire ce qui a été réalisé dans la situation, l'expérience">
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

          <Section icon="M12 3 20 6v6c0 5-8 9-8 9s-8-4-8-9V6l8-3ZM8 12l3 3 5-6" title="Compétences mobilisées" subtitle="💡 Dans cette section, vous devez décrire les compétences qui étaient attendues dès le départ pour remplir votre mission et sur lesquelles vous vous êtes appuyé pour agir.">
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

          <Section icon="m6 10 6-6 6 6M12 4v12M5 20h14" title="Compétences approchées ou acquises (développées)" subtitle="💡 Dans cette partie, vous devez réfléchir aux compétences que cette expérience vous a permis de révéler, développer ou renforcer. Ce sont les apprentissages concrets et les progrès réalisés grâce à cette expérience">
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

          <Section icon="M9 4h6M9 3v4h6V3M9 5H6a2 2 0 0 0-2 2v13a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7a2 2 0 0 0-2-2h-3M8 12l2 2 5-5M8 18h8" title="Points positifs / négatifs & bilan" subtitle="💡 Cette section vous permet de mettre en avant les réussites de votre expérience mais aussi d'analyser les aspects négatifs de votre expérience et expliquer comment vous les avez gérés" >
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
            <button type="submit" className="pop-primary px-4 py-2 rounded-xl bg-[#20234A] text-white shadow-sm hover:opacity-90 transition">
              <svg className="pop-save-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
                <path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h12l4 4v12a2 2 0 0 1-2 2ZM7 3v6h10V3M7 21v-8h10v8" />
              </svg>
              {isEditing ? "Enregistrer les modifications" : "Enregistrer la fiche"}
            </button>
          </div>
        </form>

        <h2 className="pop-form-heading print:hidden">Mes Fiches, mes <span>Expériences</span></h2>
        <div className="pop-library">
        {/* Recherche / Filtres */}
        <div className="pop-library-filters print:hidden">
          <div className="grid md:grid-cols-3 gap-3">
            <label className="block">
              <span className="block text-sm font-medium mb-1 text-slate-700">Recherche plein texte</span>
              <input className="w-full border border-slate-200 rounded-2xl px-3 py-2 focus:outline-none focus:ring-2 focus:ring-[#20234A]" placeholder="titre, mission, secteur, compétences..."
                value={query} onChange={(e) => setQuery(e.target.value)} />
            </label>
            <label className="block">
              <span className="block text-sm font-medium mb-1 text-slate-700">Filtrer par secteur</span>
              <select className="w-full border border-slate-200 rounded-2xl px-3 py-2 focus:outline-none focus:ring-2 focus:ring-[#20234A]" value={filterSecteur} onChange={(e) => setFilterSecteur(e.target.value)}>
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
        <div className={`${printItem ? "print:hidden " : ""}overflow-x-auto bg-white rounded-2xl shadow-sm border border-slate-200`}>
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

            <thead className="bg-[#20234A]">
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
                  <td data-label="N°" className="px-3 py-2 whitespace-nowrap">{x.numero}</td>
                  <td data-label="Intitulé" className="px-3 py-2 min-w-[16rem]">
                    <div className="font-medium text-slate-800">{x.titre}</div>
                    <div className="mt-1 flex flex-wrap gap-1">
                      {x.tags?.split(/[,;]/).map(t => t.trim()).filter(Boolean).slice(0,4).map((t, idx) => (
                        <span key={idx} className="text-xs px-2 py-0.5 rounded-full bg-[#20234A]/10 text-[#20234A] border border-[#20234A]/20">{t}</span>
                      ))}
                    </div>
                  </td>
                  <td data-label="Période" className="px-3 py-2 whitespace-nowrap">{x.periode}</td>
                  <td data-label="Secteur" className="px-3 py-2 whitespace-normal break-words align-top">{x.secteur}</td>
                  <td data-label="Organisation" className="px-3 py-2">{x.typeOrganisation}</td>
                  <td data-label="Créée le" className="px-3 py-2 whitespace-nowrap">{new Date(x.createdAt).toLocaleDateString()}</td>
                  <td data-label="Actions" className="px-3 py-2 print:hidden">
                    <div className="flex gap-2">
                      <button
                        className="px-2 py-1 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 transition"
                        onClick={() => printOne(x)}
                      >
                        <svg className="pop-action-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d="M7 8V3h10v5M7 17H4V9h16v8h-3M7 14h10v7H7v-7ZM17 11h.01" /></svg>PDF
                      </button>
                      <button className="px-2 py-1 rounded-xl border border-slate-300 hover:bg-slate-50 transition" onClick={() => editItem(x)}><svg className="pop-action-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d="m15 5 4 4M4 20l4-1L20 7a2.8 2.8 0 0 0-4-4L4 15v5Z" /></svg>Éditer</button>
                      <button className="px-2 py-1 rounded-xl border border-slate-300 hover:bg-slate-50 transition" onClick={() => duplicateItem(x)}><svg className="pop-action-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d="M8 8h13v13H8V8ZM16 8V3H3v13h5" /></svg>Dupliquer</button>
                      <button className="px-2 py-1 rounded-xl border border-rose-200 text-rose-600 hover:bg-rose-50 transition" onClick={() => deleteItem(x.id)}><svg className="pop-action-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d="M3 6h18M9 6V3h6v3M5 6l1 15h12l1-15M10 10v7m4-7v7" /></svg>Supprimer</button>
                    </div>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        </div>

        {printItem && (
          <article className="pop-print-sheet hidden print:block">
            <div className="mx-auto max-w-4xl bg-[#FFFEFB] p-8 text-slate-800">
              <header className="mb-6 overflow-hidden rounded-2xl border border-[#20234A] bg-[#20234A] text-white shadow-sm">
                <div className="flex items-start justify-between gap-6 p-6">
                  <div>
                    <p className="pop-print-eyebrow mb-2 text-xs font-bold uppercase tracking-[0.18em] text-[#F3B455]"><svg className="pop-print-brand" viewBox="0 0 40 40" fill="none" aria-hidden="true">
                  <rect width="40" height="40" rx="11" fill="currentColor" />
                  <circle cx="20" cy="20" r="12" stroke="white" strokeWidth="1.25" opacity=".9" />
                  <path d="M20 8v2m12 10h-2M20 32v-2M8 20h2" stroke="white" strokeWidth="1.25" strokeLinecap="round" opacity=".65" />
                  <path d="m26 14-3.5 8.5L14 26l3.5-8.5L26 14Z" stroke="white" strokeWidth="1.25" strokeLinejoin="round" />
                  <path d="m26 14-8.5 3.5 5 5L26 14Z" fill="#C27832" stroke="#C27832" strokeWidth=".5" strokeLinejoin="round" />
                  <circle cx="20" cy="20" r="1.25" fill="white" />
                </svg>Fiche expérience</p>
                    <h1 className="text-3xl font-bold leading-tight">{printItem.titre || "Fiche expérience"}</h1>
                    <p className="mt-2 text-sm text-white/75">Synthèse imprimable de l'expérience enregistrée.</p>
                  </div>
                  <div className="rounded-xl border border-white/20 bg-white/10 px-4 py-3 text-right">
                    <p className="text-[10px] font-bold uppercase tracking-wide text-white/70">N°</p>
                    <p className="text-2xl font-bold">{printItem.numero || "-"}</p>
                  </div>
                </div>
              </header>

              <dl className="mb-5 grid grid-cols-2 gap-4 rounded-2xl border border-[#FFF0E0] bg-white p-4 shadow-sm">
                <PrintField label="Période" value={printItem.periode} />
                <PrintField label="Secteur" value={printItem.secteur} />
                <PrintField label="Organisation" value={printItem.typeOrganisation} />
                <PrintField label="Effectif" value={printItem.effectif} />
              </dl>

              <div className="space-y-4">
                <PrintSection icon="M4 21V5a2 2 0 0 1 2-2h8a2 2 0 0 1 2 2v16M16 9h4v12M2 21h20M8 7h4M8 11h4M8 15h4M8 21v-3h4v3" title="Contexte / Organisation">
                  <PrintText label="Produits / marché / activité" value={printItem.produitsMarcheActivite} />
                  <PrintText label="Climat social" value={printItem.climatSocial} />
                  <PrintText label="Culture de l'entreprise" value={printItem.cultureEntreprise} />
                </PrintSection>

                <PrintSection icon="M8 7V5a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2M5 7h14a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V9a2 2 0 0 1 2-2ZM3 12a22 22 0 0 0 18 0M12 12v3" title="Rôle et activités">
                  <PrintText label="Mission" value={printItem.mission} />
                  <PrintText label="Responsabilités" value={printItem.responsabilites} />
                  <PrintText label="Environnement" value={printItem.environnement} />
                </PrintSection>

                <PrintSection icon="M12 3 20 6v6c0 5-8 9-8 9s-8-4-8-9V6l8-3ZM8 12l3 3 5-6" title="Compétences mobilisées">
                  <PrintText label="Connaissances" value={printItem?.competencesMobilisees?.connaissances} />
                  <PrintText label="Savoir-faire" value={printItem?.competencesMobilisees?.savoirFaire} />
                  <PrintText label="Savoir-être" value={printItem?.competencesMobilisees?.savoirEtre} />
                </PrintSection>

                <PrintSection icon="m6 10 6-6 6 6M12 4v12M5 20h14" title="Compétences développées">
                  <PrintText label="Connaissances" value={printItem?.competencesDeveloppees?.connaissances} />
                  <PrintText label="Savoir-faire" value={printItem?.competencesDeveloppees?.savoirFaire} />
                  <PrintText label="Savoir-être" value={printItem?.competencesDeveloppees?.savoirEtre} />
                </PrintSection>

                <PrintSection icon="M9 4h6M9 3v4h6V3M9 5H6a2 2 0 0 0-2 2v13a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7a2 2 0 0 0-2-2h-3M8 12l2 2 5-5M8 18h8" title="Points positifs">
                  <PrintText label="Résultats" value={printItem?.pointsPositifs?.resultats} />
                  <PrintText label="Satisfactions" value={printItem?.pointsPositifs?.satisfactions} />
                </PrintSection>

                <PrintSection icon="M12 3 2 21h20L12 3ZM12 9v5m0 3h.01" title="Points négatifs">
                  <PrintText label="Insatisfactions" value={printItem?.pointsNegatifs?.insatisfactions} />
                  <PrintText label="Régulation" value={printItem?.pointsNegatifs?.regulation} />
                </PrintSection>

                <PrintSection icon="M9 4h6M9 3v4h6V3M9 5H6a2 2 0 0 0-2 2v13a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7a2 2 0 0 0-2-2h-3M8 12l2 2 5-5M8 18h8" title="Bilan et notes">
                  <PrintText label="Bilan" value={printItem.bilan} />
                  <PrintText label="Notes" value={printItem.notes} />
                </PrintSection>

                {printItem.tags && (
                  <div className="break-inside-avoid rounded-2xl border border-[#FFF0E0] bg-white p-4 shadow-sm">
                    <h2 className="mb-3 text-sm font-bold uppercase tracking-wide text-[#20234A]"><svg className="pop-print-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d="M3 3h8l10 10-8 8L3 11V3ZM7 7h.01" /></svg>Mots-clés</h2>
                    <div className="flex flex-wrap gap-2">
                      {printItem.tags.split(/[,;]/).map(t => t.trim()).filter(Boolean).map((tag, idx) => (
                        <span key={idx} className="rounded-full border border-[#F3B455] bg-[#FFF7EA] px-3 py-1 text-xs font-semibold text-[#8A4B12]">
                          {tag}
                        </span>
                      ))}
                    </div>
                  </div>
                )}
              </div>

              <footer className="mt-6 flex items-center justify-between border-t border-slate-200 pt-3 text-[11px] text-slate-500">
                <span>Fiches Expérience</span>
                <span>
                  Créée le {printItem.createdAt ? new Date(printItem.createdAt).toLocaleDateString() : "-"}
                  {printItem.updatedAt && <> · Modifiée le {new Date(printItem.updatedAt).toLocaleDateString()}</>}
                </span>
              </footer>
            </div>
          </article>
        )}

        {/* Vue d’impression dédiée pour une fiche (affichée uniquement en impression) */}
        {false && printItem && (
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
