/**
 * Normalisation texte / grades / prix — fidèle à etiquettes.py (Bravad Gatineau).
 */
(function (global) {
  "use strict";

  function sansAccents(s) {
    return String(s || "")
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "");
  }

  function normaliser(s) {
    let t = sansAccents(String(s || "")).toUpperCase();
    t = t.replace(/(\d)\s*(GO|GB)\b/g, "$1GB");
    t = t.replace(/(\d)\s*(TO|TB)\b/g, "$1TB");
    t = t.replace(/\+/g, " PLUS ");
    t = t.replace(/[^A-Z0-9]/g, " ");
    return t.split(/\s+/).filter(Boolean).join(" ");
  }

  function contient(texte, motif) {
    if (!motif) return false;
    const re = new RegExp(
      "(?<![A-Z0-9])" + motif.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") + "(?![A-Z0-9])"
    );
    return re.test(texte);
  }

  function normGrade(g) {
    const n = normaliser(g || "");
    if (!n) return "";
    if (/\bAVEC\b/.test(n) && /DEFECT/.test(n)) return "DEFECTUEUX";
    if (/\bBRISE\b/.test(n)) return "BRISE";
    if (/\bDEFECTUEUX\b/.test(n) || /\bDEFECTUOSITE\b/.test(n)) return "DEFECTUEUX";
    const m = n.match(/\bGRADE\s+([ABCD])\b/);
    if (m) return m[1];
    if (/^[ABCD]$/.test(n)) return n;
    return n;
  }

  function estSansPrix(grade, description) {
    const g = normGrade(grade);
    if (g === "BRISE" || g === "DEFECTUEUX") return true;
    const d = normaliser(description || "");
    if (/\bAVEC\b/.test(d) && /DEFECTUOSITE/.test(d)) return true;
    if (/\bAVEC\b/.test(normaliser(grade || "")) && /DEFECTUOSITE/.test(normaliser(grade || ""))) {
      return true;
    }
    return false;
  }

  /** « 1 055,00 $ » (espace insécable comme séparateur de milliers). */
  function formatPrix(p) {
    const n = Number(p);
    if (!Number.isFinite(n)) return "";
    const fixed = n.toFixed(2);
    const [entier, dec] = fixed.split(".");
    const avecEsp = entier.replace(/\B(?=(\d{3})+(?!\d))/g, "\u00a0");
    return avecEsp + "," + dec + "\u00a0$";
  }

  function lirePrix(txt) {
    if (txt == null || txt === "") return null;
    let t = String(txt).replace(/\u00a0/g, " ").replace(/\$/g, "").replace(/\s/g, "").trim();
    if (!t) return null;
    if (t.includes(",") && t.includes(".")) {
      t = t.lastIndexOf(".") > t.lastIndexOf(",") ? t.replace(/,/g, "") : t.replace(/\./g, "").replace(",", ".");
    } else {
      t = t.replace(",", ".");
    }
    const n = Number(t);
    if (!Number.isFinite(n)) throw new Error("Prix illisible : « " + txt + " »");
    return n;
  }

  function imeiValide(imei) {
    return /^\d{15}$/.test(String(imei || "").replace(/\s/g, ""));
  }

  global.EtiquettesNorm = {
    sansAccents,
    normaliser,
    contient,
    normGrade,
    estSansPrix,
    formatPrix,
    lirePrix,
    imeiValide,
  };
})(typeof window !== "undefined" ? window : globalThis);
