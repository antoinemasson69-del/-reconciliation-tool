document.getElementById("runButton").addEventListener("click", handleFile);
document.getElementById("fileInput").addEventListener("change", function(e) {
    let file = e.target.files[0];
    if (file) {
        document.getElementById("fileName").innerText =
            "Fichier chargé : " + file.name;
    }
});


// ============================================================
// OUTILS
// ============================================================

function cleanNumber(value) {
    if (value === null || value === undefined || value === "") return 0;

    if (typeof value === "number") return Math.round(value * 100) / 100;

    let text = String(value)
        .replace(/\s/g, "")
        .replace(",", ".");

    let num = parseFloat(text);

    if (isNaN(num)) return 0;

    return Math.round(num * 100) / 100;
}


function toCents(value) {
    return Math.round(cleanNumber(value) * 100);
}


function pieceToString(value) {
    if (value === null || value === undefined || value === "") return "";

    let text = String(value);

    if (text.endsWith(".0")) {
        text = text.slice(0, -2);
    }

    return text;
}


function parseDate(value) {
    if (!value) return null;

    if (value instanceof Date) {
        return value;
    }

    let text = String(value).trim();

    // Format type 06/10/2026
    let parts = text.split(/[\/\-]/);

    if (parts.length === 3) {
        let p1 = parseInt(parts[0], 10);
        let p2 = parseInt(parts[1], 10);
        let p3 = parseInt(parts[2], 10);

        // Cas US MM/DD/YYYY
        if (p3 > 1900) {
            return new Date(p3, p1 - 1, p2);
        }
    }

    let d = new Date(text);

    if (!isNaN(d)) return d;

    return null;
}


function formatDate(date) {
    if (!date) return "";

    let d = String(date.getDate()).padStart(2, "0");
    let m = String(date.getMonth() + 1).padStart(2, "0");
    let y = date.getFullYear();

    return `${d}/${m}/${y}`;
}


function daysBetween(date1, date2) {
    if (!date1 || !date2) return "";

    let diff = date1.getTime() - date2.getTime();
    return Math.round(diff / (1000 * 60 * 60 * 24));
}


function extractSite(reference) {
    let text = String(reference || "");
    let match = text.match(/CB\s+([A-Z]+)/);

    return match ? match[1] : "";
}


function sumAmounts(rows) {
    return Math.round(rows.reduce((acc, r) => acc + r.Montant, 0) * 100) / 100;
}


// ============================================================
// LECTURE DU FICHIER
// ============================================================

function handleFile() {
    const fileInput = document.getElementById("fileInput");
    const status = document.getElementById("status");
    const summaryDiv = document.getElementById("summary");

    status.innerHTML = "";
    summaryDiv.innerHTML = "";

    if (!fileInput.files.length) {
        status.innerHTML = "<span class='error'>Please upload an Excel file.</span>";
        return;
    }

    const file = fileInput.files[0];
    const reader = new FileReader();

    reader.onload = function (e) {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: "array", cellDates: true });

            const firstSheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[firstSheetName];

            let rows = XLSX.utils.sheet_to_json(worksheet, {
                defval: "",
                raw: false
            });

            if (!rows.length) {
                throw new Error("The file does not contain any usable lines.");
            }

            const result = runReconciliation(rows);
            exportExcel(result, file.name);

            status.innerHTML = "<span class='success'>Processing completed successfully.</span>";

            summaryDiv.innerHTML = `
                <strong>Summary</strong>

                <div class="kpi-container">

                <div class="kpi-card">
                    <div class="kpi-value">${result.tickets.length}</div>
                    <div class="kpi-label">CB Tickets</div>
                </div>

                <div class="kpi-card">
                    <div class="kpi-value">${result.banks.length}</div>
                    <div class="kpi-label">Bank Transfers</div>
                </div>

                <div class="kpi-card success">
                    <div class="kpi-value">${result.matches.length}</div>
                    <div class="kpi-label">Exact Matches</div>
                </div>

                <div class="kpi-card warning">
                    <div class="kpi-value">${result.unmatchedTickets.length}</div>
                    <div class="kpi-label">Unmatched Tickets</div>
                </div>

                <div class="kpi-card danger">
                    <div class="kpi-value">${result.unmatchedBanks.length}</div>
                    <div class="kpi-label">Unmatched Transfers</div>
                </div>

                </div>
            `;

``

        } catch (error) {
            status.innerHTML = `<span class='error'>Error : ${error.message}</span>`;
            console.error(error);
        }
    };

    reader.readAsArrayBuffer(file);
}


// ============================================================
// MOTEUR DE RAPPROCHEMENT
// ============================================================

function runReconciliation(rawRows) {

    const requiredColumns = [
        "Référence",
        "Nº pièce",
        "Type de pièce",
        "Date pièce",
        "Clé comptabilisation",
        "Montant en devise interne",
        "Devise interne",
        "Texte"
    ];

    for (let col of requiredColumns) {
        if (!(col in rawRows[0])) {
            throw new Error(`Colonne manquante : ${col}`);
        }
    }

    let data = rawRows
        .filter(r => r["Date pièce"] !== "")
        .map((r, index) => {
            let amount = cleanNumber(r["Montant en devise interne"]);
            let amountCents = toCents(r["Montant en devise interne"]);
            let date = parseDate(r["Date pièce"]);

            return {
                ...r,
                Date_piece_clean: date,
                Montant: amount,
                Montant_cents: amountCents,
                Piece_str: pieceToString(r["Nº pièce"]),
                Nature: amount > 0 ? "Ticket CB" : "Virement bancaire",
                Site: extractSite(r["Référence"]),
                ID_source: index + 1
            };
        })
        .filter(r => r.Date_piece_clean !== null);

    let tickets = data
        .filter(r => r.Montant > 0)
        .map((r, i) => ({ ...r, tid: i }));

    let banks = data
        .filter(r => r.Montant < 0)
        .map((r, i) => ({ ...r, bid: i }));

    let usedTickets = new Set();
    let usedBanks = new Set();
    let matches = [];

    function addMatch(bank, selectedTickets, method) {
        let id = `R${String(matches.length + 1).padStart(3, "0")}`;
        let sum = sumAmounts(selectedTickets);
        let gap = Math.round((sum + bank.Montant) * 100) / 100;

        matches.push({
            id,
            status: "Rapproché exact",
            bank,
            tickets: selectedTickets,
            sum,
            gap,
            method
        });

        usedBanks.add(bank.bid);

        selectedTickets.forEach(t => {
            usedTickets.add(t.tid);
        });
    }

    // ============================================================
    // MATCH SIMPLE : 1 TICKET = 1 VIREMENT
    // ============================================================

    for (let bank of banks) {
        if (usedBanks.has(bank.bid)) continue;

        for (let ticket of tickets) {
            if (usedTickets.has(ticket.tid)) continue;

            if (
                Math.abs(bank.Montant_cents) === ticket.Montant_cents &&
                ticket.Date_piece_clean <= bank.Date_piece_clean
            ) {
                addMatch(bank, [ticket], "Montant identique 1 ticket");
                break;
            }
        }
    }

    // ============================================================
    // MATCH MULTI : SOMME DE PLUSIEURS TICKETS
    // ============================================================

for (let bank of banks) {
        
    if (usedBanks.has(bank.bid)) continue;

    let target = Math.abs(bank.Montant_cents);

    const windows = [0, 1, 3, 14];
    let found = false;

    for (let maxDays of windows) {

        
        let candidates = tickets.filter(t => {
        const diffDays = (bank.Date_piece_clean - t.Date_piece_clean) / (1000 * 60 * 60 * 24);

            return (
                diffDays >= 0 &&
            diffDays <= maxDays &&
            t.Montant_cents <= target &&
            !usedTickets.has(t.tid) // ✅ AJOUT CRUCIAL
        );
    });


        let combo = subsetSum(candidates, target);

        if (combo) {
            let selectedTickets = tickets.filter(t => combo.includes(t.tid));
            addMatch(bank, selectedTickets, `Somme ≤ J-${maxDays}`);
            found = true;
            break;
        }

    }
}

    let matchedBankIds = new Set(matches.map(m => m.bank.bid));
    let matchedTicketIds = new Set();

    matches.forEach(m => {
        m.tickets.forEach(t => matchedTicketIds.add(t.tid));
    });

    let unmatchedBanks = banks.filter(b => !matchedBankIds.has(b.bid));
    let unmatchedTickets = tickets.filter(t => !matchedTicketIds.has(t.tid));

    return {
        data,
        tickets,
        banks,
        matches,
        unmatchedBanks,
        unmatchedTickets
    };
}


// ============================================================
// SUBSET SUM
// ============================================================

function subsetSum(candidates, target) {
    let dp = new Map();
    dp.set(0, []);

    for (let ticket of candidates) {
        let value = ticket.Montant_cents;

        let entries = Array.from(dp.entries());

        for (let [sum, combo] of entries) {
            let newSum = sum + value;

            if (newSum > target) continue;

            if (!dp.has(newSum)) {
                dp.set(newSum, [...combo, ticket.tid]);
            }
        }
    }

    return dp.get(target);
}


// ============================================================
// CONSTRUCTION ET EXPORT EXCEL
// ============================================================

async function exportExcel(result, originalFileName) {

    const wb = new ExcelJS.Workbook();

    // =====================================
    // STYLES PROFESSIONNELS
    // =====================================
    const STYLE_HEADER = {
        font: { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 },
        fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF2F5597' } },
        alignment: { horizontal: 'center', vertical: 'middle' }
    };

    const COLOR_SIMPLE = 'FFC6EFCE';  // vert
    const COLOR_MULTI = 'FFBDD7EE';   // bleu
    const COLOR_ERROR = 'FFFFC7CE';   // rouge

// =====================================
// SHEET DETAIL VERSION PYTHON STYLE
// =====================================

const detail = wb.addWorksheet("Rapprochement détaillé");

const columnsDetail = [
    "ID rapprochement",
    "Statut",
    "Date virement",
    "N° pièce virement",
    "Montant virement",
    "Date ticket",
    "N° ticket",
    "Référence ticket",
    "Site",
    "Montant ticket",
    "Nb tickets du virement",
    "Somme tickets du virement",
    "Écart",
    "Délai ticket/virement (jours)",
    "Méthode",
    "Commentaire"
];

// HEADER
detail.addRow(columnsDetail);

// Style header EXACT Python
detail.getRow(1).eachCell(cell => {
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF2F5597' }
    };
    cell.alignment = { horizontal: 'center' };
});

// DATA
const data = buildDetail(result);

data.forEach(r => {

    const rowData = columnsDetail.map(col => {

        // ✅ CORRECTION DATE VIREMENT
        if (col === "Date virement" && r[col]) {
            const parts = r[col].split('/');
            return new Date(parts[2], parts[1] - 1, parts[0]);
        }

        // ✅ CORRECTION DATE TICKET
        if (col === "Date ticket" && r[col]) {
            const parts = r[col].split('/');
            return new Date(parts[2], parts[1] - 1, parts[0]);
        }

        if (col === "ID rapprochement" && !r[col]) {
            return "~~~"; // ✅ clé tri + style conservé
        }

        return r[col];
    });

const row = detail.addRow(rowData);

// ✅ FORMAT EXCEL DATE
row.getCell(3).numFmt = "dd/mm/yyyy"; // Date virement
row.getCell(6).numFmt = "dd/mm/yyyy"; // Date ticket

// ✅ Restaurer affichage vide
    if (row.getCell(1).value === "~~~") {
        row.getCell(1).value = "";
    }


    const statut = r["Statut"];
    const nb = r["Nb tickets du virement"];

    let color = "FFFFC7CE"; // rouge

    if (statut === "Rapproché exact") {
        color = (nb > 1) ? "FFBDD7EE" : "FFC6EFCE";
    }

    // COULEUR LIGNE (plein = comme Python)
    row.eachCell(cell => {
        cell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: color }
        };
    });

    // ✅ GRAS EXACT
    row.getCell(1).font = { bold: true }; // ID
    row.getCell(4).font = { bold: true }; // virement
    row.getCell(7).font = { bold: true }; // ticket
});

// LARGEURS
detail.columns.forEach(col => col.width = 18);

// ✅ FILTRES EXCEL (comme Python, PAS table)
detail.autoFilter = {
    from: "A1",
    to: "P1"
};

// ✅ FREEZE (comme Python)
detail.views = [{ state: 'frozen', ySplit: 1 }];

    // =====================================
    // SHEET 2 : SYNTHESE
    // =====================================
    const synth = wb.addWorksheet("Synthèse");

    synth.addRow(["Indicateur", "Valeur"]);
    synth.getRow(1).eachCell(c => c.style = STYLE_HEADER);

    buildSummary(result).forEach(r => {
        synth.addRow([r.Indicateur, r.Valeur]);
    });

    synth.columns = [
        { width: 40 },
        { width: 20 }
    ];

    // =====================================
    // SHEET 3 : SOURCE ANNOTÉE (TRÈS IMPORTANT)
    // =====================================
    const source = wb.addWorksheet("Source annotée");

    const colsSource = [
        "Référence",
        "Nº pièce",
        "Type de pièce",
        "Date pièce",
        "Clé comptabilisation",
        "Montant en devise interne",
        "Devise interne",
        "Texte",
        "Montant",
        "Montant_cents",
        "Nº pièce_str",
        "Nature",
        "Site",
        "ID_source",
        "ID rapprochement",
        "Statut rapprochement",
        "Contrepartie associée",
        "Écart rapprochement"
    ];

    source.addRow(colsSource);
    source.getRow(1).eachCell(c => c.style = STYLE_HEADER);

    buildAnnotatedSource(result).forEach(r => {
        source.addRow(colsSource.map(c => r[c]));
    });

    source.columns.forEach(c => c.width = 20);

    // =====================================
    // SHEET 4 : VIREMENTS NON RAPPROCHÉS
    // =====================================
    const banks = wb.addWorksheet("Virements non rapprochés");

    const colsBanks = Object.keys(buildUnmatchedBanks(result)[0] || {});
    banks.addRow(colsBanks);
    banks.getRow(1).eachCell(c => c.style = STYLE_HEADER);

    buildUnmatchedBanks(result).forEach(r => {
        banks.addRow(colsBanks.map(c => r[c]));
    });

    banks.columns.forEach(c => c.width = 20);

    // =====================================
    // SHEET 5 : TICKETS NON RAPPROCHÉS
    // =====================================
    const tickets = wb.addWorksheet("Tickets non rapprochés");

    const colsTickets = Object.keys(buildUnmatchedTickets(result)[0] || {});
    tickets.addRow(colsTickets);
    tickets.getRow(1).eachCell(c => c.style = STYLE_HEADER);

    buildUnmatchedTickets(result).forEach(r => {
        tickets.addRow(colsTickets.map(c => r[c]));
    });

    tickets.columns.forEach(c => c.width = 20);

    // =====================================
    // EXPORT FINAL
    // =====================================
    const buffer = await wb.xlsx.writeBuffer();

    const blob = new Blob([buffer], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    });

    const link = document.createElement("a");
    link.href = URL.createObjectURL(blob);

    const clean = originalFileName.replace(/\.[^/.]+$/, "");
    link.download = `Rapprochement_${clean}.xlsx`;

    link.click();
}


// ============================================================
// ONGLET SYNTHÈSE
// ============================================================

function buildSummary(result) {
    let matchedTicketIds = new Set();

    result.matches.forEach(m => {
        m.tickets.forEach(t => matchedTicketIds.add(t.tid));
    });

    let matchedTickets = result.tickets.filter(t => matchedTicketIds.has(t.tid));

    return [
        { Indicateur: "Nb tickets CB (+)", Valeur: result.tickets.length },
        { Indicateur: "Total tickets CB (+)", Valeur: sumAmounts(result.tickets) },
        { Indicateur: "Nb virements/remises (-)", Valeur: result.banks.length },
        { Indicateur: "Total virements/remises (-)", Valeur: sumAmounts(result.banks) },
        { Indicateur: "Nb virements rapprochés exact", Valeur: result.matches.length },
        { Indicateur: "Montant tickets rapprochés", Valeur: sumAmounts(matchedTickets) },
        { Indicateur: "Nb virements non rapprochés", Valeur: result.unmatchedBanks.length },
        { Indicateur: "Nb tickets non rapprochés", Valeur: result.unmatchedTickets.length }
    ];
}


// ============================================================
// ONGLET DETAIL
// ============================================================

function buildDetail(result) {
    let rows = [];

    result.matches.forEach(m => {
        m.tickets.forEach(t => {
            rows.push({
                "ID rapprochement": m.id,
                "Statut": m.status,
                "Date virement": formatDate(m.bank.Date_piece_clean),
                "N° pièce virement": m.bank.Piece_str,
                "Montant virement": m.bank.Montant,
                "Date ticket": formatDate(t.Date_piece_clean),
                "N° ticket": t.Piece_str,
                "Référence ticket": t["Référence"],
                "Site": t.Site,
                "Montant ticket": t.Montant,
                "Nb tickets du virement": m.tickets.length,
                "Somme tickets du virement": m.sum,
                "Écart": m.gap,
                "Délai ticket/virement (jours)": daysBetween(m.bank.Date_piece_clean, t.Date_piece_clean),
                "Méthode": m.method,
                "Commentaire": ""
            });
        });
    });

    result.unmatchedBanks.forEach(b => {
        rows.push({
            "ID rapprochement": "",
            "Statut": "Virement non rapproché",
            "Date virement": formatDate(b.Date_piece_clean),
            "N° pièce virement": b.Piece_str,
            "Montant virement": b.Montant,
            "Date ticket": "",
            "N° ticket": "",
            "Référence ticket": "",
            "Site": "",
            "Montant ticket": "",
            "Nb tickets du virement": "",
            "Somme tickets du virement": "",
            "Écart": b.Montant,
            "Délai ticket/virement (jours)": "",
            "Méthode": "",
            "Commentaire": "Aucun ensemble exact de tickets antérieurs trouvé"
        });
    });

    result.unmatchedTickets.forEach(t => {
        rows.push({
            "ID rapprochement": "",
            "Statut": "Ticket non rapproché",
            "Date virement": "",
            "N° pièce virement": "",
            "Montant virement": "",
            "Date ticket": formatDate(t.Date_piece_clean),
            "N° ticket": t.Piece_str,
            "Référence ticket": t["Référence"],
            "Site": t.Site,
            "Montant ticket": t.Montant,
            "Nb tickets du virement": "",
            "Somme tickets du virement": "",
            "Écart": "",
            "Délai ticket/virement (jours)": "",
            "Méthode": "",
            "Commentaire": "Ticket disponible sans virement exact associé"
        });
    });

    return rows;
}


// ============================================================
// SOURCE ANNOTÉE
// ============================================================

function buildAnnotatedSource(result) {
    return result.data.map(r => {
        let match = result.matches.find(m =>
            m.bank.ID_source === r.ID_source ||
            m.tickets.some(t => t.ID_source === r.ID_source)
        );

        let statut = r.Nature === "Ticket CB" ? "Ticket non rapproché" : "Virement non rapproché";
        let id = "";
        let contrepartie = "";
        let ecart = "";

        if (match) {
            statut = "Rapproché exact";
            id = match.id;
            ecart = match.gap;

            if (r.Nature === "Virement bancaire") {
                contrepartie = match.tickets.map(t => t.Piece_str).join("; ");
            } else {
                contrepartie = match.bank.Piece_str;
            }
        }

        return {
            "Référence": r["Référence"],
            "Nº pièce": r["Nº pièce"],
            "Type de pièce": r["Type de pièce"],
            "Date pièce": formatDate(r.Date_piece_clean),
            "Clé comptabilisation": r["Clé comptabilisation"],
            "Montant en devise interne": r.Montant,
            "Devise interne": r["Devise interne"],
            "Texte": r["Texte"],
            "Montant": r.Montant,
            "Montant_cents": r.Montant_cents,
            "Nº pièce_str": r.Piece_str,
            "Nature": r.Nature,
            "Site": r.Site,
            "ID_source": r.ID_source,
            "ID rapprochement": id,
            "Statut rapprochement": statut,
            "Contrepartie associée": contrepartie,
            "Écart rapprochement": ecart
        };
    });
}


// ============================================================
// NON RAPPROCHÉS
// ============================================================

function buildUnmatchedBanks(result) {
    return result.unmatchedBanks.map(b => ({
        "Référence": b["Référence"],
        "Nº pièce": b["Nº pièce"],
        "Type de pièce": b["Type de pièce"],
        "Date pièce": formatDate(b.Date_piece_clean),
        "Clé comptabilisation": b["Clé comptabilisation"],
        "Montant en devise interne": b.Montant,
        "Devise interne": b["Devise interne"],
        "Texte": b["Texte"],
        "Montant": b.Montant,
        "Montant_cents": b.Montant_cents,
        "Nº pièce_str": b.Piece_str,
        "Nature": b.Nature,
        "Site": b.Site,
        "ID_source": b.ID_source
    }));
}


function buildUnmatchedTickets(result) {
    return result.unmatchedTickets.map(t => ({
        "Référence": t["Référence"],
        "Nº pièce": t["Nº pièce"],
        "Type de pièce": t["Type de pièce"],
        "Date pièce": formatDate(t.Date_piece_clean),
        "Clé comptabilisation": t["Clé comptabilisation"],
        "Montant en devise interne": t.Montant,
        "Devise interne": t["Devise interne"],
        "Texte": t["Texte"],
        "Montant": t.Montant,
        "Montant_cents": t.Montant_cents,
        "Nº pièce_str": t.Piece_str,
        "Nature": t.Nature,
        "Site": t.Site,
        "ID_source": t.ID_source
    }));
}