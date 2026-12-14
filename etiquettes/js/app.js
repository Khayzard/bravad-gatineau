/**
 * Orchestration UI — étiquettes Avery 5160 (Bravad Gatineau).
 * Tout le traitement reste dans le navigateur.
 */
(function () {
  "use strict";

  const Norm = window.EtiquettesNorm;
  const Excel = window.EtiquettesExcel;
  const Grille = window.EtiquettesGrille;
  const LabelsPdf = window.EtiquettesPdf;

  const LS_KEY = "bravad-etiquettes-print-v1";

  /** @type {{rows: Array}|null} */
  let grille = null;
  /** @type {Array} */
  let lignes = [];

  const el = {
    excel: document.getElementById("fichier-excel"),
    pdfGrille: document.getElementById("fichier-grille"),
    stExcel: document.getElementById("statut-excel"),
    stGrille: document.getElementById("statut-grille"),
    debut: document.getElementById("debut"),
    schema: document.getElementById("schema-feuille"),
    contour: document.getElementById("contour"),
    scaleX: document.getElementById("scale-x"),
    scaleY: document.getElementById("scale-y"),
    offX: document.getElementById("offset-x"),
    offY: document.getElementById("offset-y"),
    btnResetPrint: document.getElementById("btn-reset-print"),
    btnGenerer: document.getElementById("btn-generer"),
    btnCalibration: document.getElementById("btn-calibration"),
    tbody: document.getElementById("tbody-apercu"),
    resume: document.getElementById("resume"),
    msg: document.getElementById("message"),
  };

  function loadPrintSettings() {
    const d = LabelsPdf.DEFAULT_PRINT;
    let saved = null;
    try {
      saved = JSON.parse(localStorage.getItem(LS_KEY) || "null");
    } catch (_) {}
    const conf = Object.assign({}, d, saved || {});
    el.scaleX.value = conf.scaleX;
    el.scaleY.value = conf.scaleY;
    el.offX.value = conf.offsetXcm;
    el.offY.value = conf.offsetYcm;
  }

  function savePrintSettings() {
    const conf = readPrintSettings();
    localStorage.setItem(LS_KEY, JSON.stringify(conf));
  }

  function readPrintSettings() {
    return {
      scaleX: Number(el.scaleX.value) || LabelsPdf.DEFAULT_PRINT.scaleX,
      scaleY: Number(el.scaleY.value) || LabelsPdf.DEFAULT_PRINT.scaleY,
      offsetXcm: Number(el.offX.value) || 0,
      offsetYcm: Number(el.offY.value) || 0,
    };
  }

  function setMsg(text, kind) {
    el.msg.textContent = text || "";
    el.msg.className = kind ? "alerte-impression " + kind : "alerte-impression";
    el.msg.hidden = !text;
  }

  /** Construit la grille 3×10 cliquable (1 en haut à gauche … 30 en bas à droite). */
  function buildSchema() {
    el.schema.innerHTML = "";
    for (let n = 1; n <= 30; n++) {
      const b = document.createElement("button");
      b.type = "button";
      b.textContent = String(n);
      b.dataset.n = String(n);
      b.setAttribute("aria-label", "Commencer à l'étiquette " + n);
      b.addEventListener("click", () => setDebut(n));
      el.schema.appendChild(b);
    }
    syncSchema();
  }

  function getDebut() {
    let n = parseInt(el.debut.value, 10);
    if (!Number.isFinite(n) || n < 1) n = 1;
    if (n > 30) n = 30;
    return n;
  }

  function setDebut(n) {
    n = Math.min(30, Math.max(1, n | 0));
    el.debut.value = String(n);
    syncSchema();
    updateResume();
  }

  function syncSchema() {
    const debut = getDebut();
    el.schema.querySelectorAll("button").forEach((b) => {
      const n = Number(b.dataset.n);
      b.classList.toggle("actif", n === debut);
      b.classList.toggle("avant", n < debut);
    });
  }

  function lireFichier(file) {
    return new Promise((resolve, reject) => {
      const r = new FileReader();
      r.onload = () => resolve(r.result);
      r.onerror = () => reject(r.error || new Error("Lecture impossible"));
      r.readAsArrayBuffer(file);
    });
  }

  async function onExcelChange() {
    const f = el.excel.files && el.excel.files[0];
    if (!f) return;
    el.stExcel.textContent = "Lecture…";
    el.stExcel.className = "statut-fichier";
    try {
      const buf = await lireFichier(f);
      const { appareils, avertissements } = Excel.lireExportComplus(buf, XLSX);
      lignes = appareils.map((a) => ({
        description: a.description,
        imei: a.imei,
        grade: a.grade,
        code: a.code,
        retire: false,
        prix: null,
        statut: "pending",
        modePrix: "auto", // auto | manuel | sans
        prixManuel: "",
        raison: "",
      }));
      rattacherPrix();
      el.stExcel.textContent =
        appareils.length +
        " appareil(s) importé(s)" +
        (avertissements.length ? " · " + avertissements.length + " avertissement(s)" : "");
      el.stExcel.className = "statut-fichier ok";
      if (avertissements.length) console.warn(avertissements);
      renderTable();
      updateResume();
      setMsg("");
    } catch (e) {
      el.stExcel.textContent = String(e.message || e);
      el.stExcel.className = "statut-fichier err";
      lignes = [];
      renderTable();
    }
  }

  async function onGrilleChange() {
    const f = el.pdfGrille.files && el.pdfGrille.files[0];
    if (!f) return;
    el.stGrille.textContent = "Analyse de la grille…";
    el.stGrille.className = "statut-fichier";
    try {
      const buf = await lireFichier(f);
      const result = await Grille.chargerGrilleDepuisPdf(buf, window.pdfjsLib);
      grille = result;
      el.stGrille.textContent =
        result.rows.length + " lignes de prix lues (« " + f.name + " »)";
      el.stGrille.className = "statut-fichier ok";
      rattacherPrix();
      renderTable();
      updateResume();
    } catch (e) {
      console.error(e);
      el.stGrille.textContent = String(e.message || e);
      el.stGrille.className = "statut-fichier err";
      grille = null;
    }
  }

  function rattacherPrix() {
    if (!grille || !grille.rows) {
      lignes.forEach((l) => {
        if (l.modePrix === "manuel" || l.modePrix === "sans") return;
        if (Norm.estSansPrix(l.grade, l.description)) {
          l.prix = null;
          l.statut = "sans_prix";
          l.raison = "";
        } else {
          l.prix = null;
          l.statut = "introuvable";
          l.raison = "importez d'abord la grille de prix";
        }
      });
      return;
    }
    lignes.forEach((l) => {
      if (l.modePrix === "sans") {
        l.prix = null;
        l.statut = "sans_prix";
        l.raison = "";
        return;
      }
      if (l.modePrix === "manuel") {
        try {
          l.prix = Norm.lirePrix(l.prixManuel);
          l.statut = l.prix == null ? "introuvable" : "ok";
          l.raison = l.prix == null ? "prix manuel vide" : "";
        } catch (e) {
          l.prix = null;
          l.statut = "introuvable";
          l.raison = e.message;
        }
        return;
      }
      const r = Grille.chercherPrix(grille.rows, l.description, l.grade);
      l.prix = r.prix;
      l.statut = r.statut;
      l.raison = r.raison || "";
    });
  }

  function renderTable() {
    el.tbody.innerHTML = "";
    lignes.forEach((l, idx) => {
      const tr = document.createElement("tr");
      if (l.retire) tr.classList.add("retire");
      if (!l.retire && (l.statut === "introuvable" || l.statut === "ambigu")) {
        tr.classList.add("manquant");
      }
      if (!l.retire && l.statut === "sans_prix") tr.classList.add("sans-prix");

      let badge = "";
      if (l.statut === "ok") badge = '<span class="badge badge-ok">prix trouvé</span>';
      else if (l.statut === "sans_prix") badge = '<span class="badge badge-sans">sans prix</span>';
      else badge = '<span class="badge badge-manque">à compléter</span>';

      const prixAff =
        l.statut === "sans_prix" || l.modePrix === "sans"
          ? "—"
          : l.prix != null
            ? Norm.formatPrix(l.prix)
            : "";

      tr.innerHTML =
        '<td><input type="checkbox" data-act="keep" ' +
        (!l.retire ? "checked" : "") +
        ' title="Inclure cet IMEI"></td>' +
        '<td class="desc">' +
        escapeHtml(l.description) +
        "</td>" +
        '<td class="imei">' +
        escapeHtml(l.imei) +
        "</td>" +
        "<td>" +
        escapeHtml(l.grade || "—") +
        "</td>" +
        "<td>" +
        badge +
        (l.raison ? '<div style="font-size:0.78rem;color:var(--erreur)">' + escapeHtml(l.raison) + "</div>" : "") +
        "</td>" +
        "<td><strong>" +
        escapeHtml(prixAff) +
        "</strong></td>" +
        "<td>" +
        '<select data-act="mode">' +
        '<option value="auto"' +
        (l.modePrix === "auto" ? " selected" : "") +
        ">Auto (grille)</option>" +
        '<option value="manuel"' +
        (l.modePrix === "manuel" ? " selected" : "") +
        ">Saisie manuelle</option>" +
        '<option value="sans"' +
        (l.modePrix === "sans" ? " selected" : "") +
        ">Sans prix</option>" +
        "</select>" +
        '<input type="text" data-act="prix" placeholder="ex. 420,00" ' +
        (l.modePrix === "manuel" ? "" : "hidden ") +
        'value="' +
        escapeAttr(l.prixManuel || "") +
        '">' +
        "</td>";

      tr.querySelector('[data-act="keep"]').addEventListener("change", (ev) => {
        l.retire = !ev.target.checked;
        tr.classList.toggle("retire", l.retire);
        updateResume();
      });
      tr.querySelector('[data-act="mode"]').addEventListener("change", (ev) => {
        l.modePrix = ev.target.value;
        const inp = tr.querySelector('[data-act="prix"]');
        if (l.modePrix === "manuel") inp.hidden = false;
        else inp.hidden = true;
        rattacherPrix();
        renderTable();
        updateResume();
      });
      const prixInp = tr.querySelector('[data-act="prix"]');
      prixInp.addEventListener("change", () => {
        l.prixManuel = prixInp.value;
        rattacherPrix();
        renderTable();
        updateResume();
      });

      el.tbody.appendChild(tr);
    });
  }

  function escapeHtml(s) {
    return String(s)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }
  function escapeAttr(s) {
    return escapeHtml(s).replace(/'/g, "&#39;");
  }

  function etiquettesActives() {
    return lignes.filter((l) => !l.retire);
  }

  function updateResume() {
    const actives = etiquettesActives();
    const ok = actives.filter((l) => l.statut === "ok" || l.statut === "sans_prix").length;
    const manque = actives.filter((l) => l.statut !== "ok" && l.statut !== "sans_prix").length;
    const sans = actives.filter((l) => l.statut === "sans_prix").length;
    const debut = getDebut();
    const totalSlots = debut - 1 + actives.length;
    const feuilles = actives.length ? Math.ceil(totalSlots / 30) : 0;
    el.resume.innerHTML =
      "<span><strong>" +
      actives.length +
      "</strong> étiquette(s)</span>" +
      "<span><strong>" +
      ok +
      "</strong> prête(s)</span>" +
      "<span><strong>" +
      sans +
      "</strong> sans prix</span>" +
      "<span style='color:" +
      (manque ? "var(--erreur)" : "inherit") +
      "'><strong>" +
      manque +
      "</strong> à compléter</span>" +
      "<span>Départ n° <strong>" +
      debut +
      "</strong> → <strong>" +
      feuilles +
      "</strong> feuille(s)</span>";
    el.btnGenerer.disabled = !actives.length || manque > 0 || !grille;
  }

  function generer() {
    savePrintSettings();
    const actives = etiquettesActives();
    const manque = actives.filter((l) => l.statut !== "ok" && l.statut !== "sans_prix");
    if (manque.length) {
      setMsg(
        "Complétez les prix en rouge (saisie manuelle ou « sans prix ») avant de générer.",
        "err"
      );
      return;
    }
    const debut = getDebut();
    if (debut < 1 || debut > 30) {
      setMsg("L'étiquette de départ doit être entre 1 et 30.", "err");
      return;
    }
    try {
      const payload = actives.map((l) => ({
        description: l.description,
        imei: l.imei,
        prix: l.statut === "sans_prix" ? null : l.prix,
        modePrix: l.statut === "sans_prix" ? "sans" : "ok",
      }));
      const doc = LabelsPdf.genererPdfEtiquettes(payload, {
        debut,
        contour: el.contour.checked,
        print: readPrintSettings(),
      });
      doc.save("etiquettes-avery-5160.pdf");
      setMsg(
        "PDF téléchargé. Imprimez à « Taille réelle / 100 % » — ne jamais choisir « Ajuster à la page ».",
        "ok"
      );
    } catch (e) {
      console.error(e);
      setMsg("Erreur lors de la génération du PDF : " + (e.message || e), "err");
    }
  }

  function calibration() {
    savePrintSettings();
    const doc = LabelsPdf.genererPdfCalibration({ print: readPrintSettings() });
    doc.save("calibration-impression.pdf");
    setMsg(
      "Page de calibration téléchargée. Imprimez à 100 % / Taille réelle, mesurez le cadre 18×24 cm.",
      "ok"
    );
  }

  // Events
  el.excel.addEventListener("change", onExcelChange);
  el.pdfGrille.addEventListener("change", onGrilleChange);
  el.debut.addEventListener("input", () => {
    let n = parseInt(el.debut.value, 10);
    if (el.debut.value === "") return;
    if (!Number.isFinite(n)) n = 1;
    if (n < 1) n = 1;
    if (n > 30) n = 30;
    if (String(n) !== el.debut.value) el.debut.value = String(n);
    syncSchema();
    updateResume();
  });
  el.debut.addEventListener("change", () => setDebut(getDebut()));
  [el.scaleX, el.scaleY, el.offX, el.offY].forEach((i) =>
    i.addEventListener("change", savePrintSettings)
  );
  el.btnResetPrint.addEventListener("click", () => {
    localStorage.removeItem(LS_KEY);
    loadPrintSettings();
  });
  el.btnGenerer.addEventListener("click", generer);
  el.btnCalibration.addEventListener("click", calibration);

  buildSchema();
  loadPrintSettings();
  setDebut(1);
  updateResume();
})();
