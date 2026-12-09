function parseCsv(text) {
    const lines = text.trim().split(/\r?\n/);
    if (lines.length < 2) return [];
    const rows = [];
    for (let i = 1; i < lines.length; i++) {
        const cols = lines[i].split(";");
        if (!cols[0]) continue;
        rows.push({
            realisation: cols[0] || "",
            periode: cols[1] || "",
            marks: cols.slice(2, 8).map((v) => (v || "").trim()),
        });
    }
    return rows;
}

async function loadTableauCompetences() {
    const mount = document.getElementById("tableau_competences");
    const meta = document.getElementById("tableau_meta");
    if (!mount) return;

    const headers = [
        "Réalisation",
        "Période",
        "Gérer le patrimoine informatique",
        "Répondre aux incidents et demandes",
        "Présence en ligne",
        "Mode projet",
        "Mettre un service à disposition",
        "Développement professionnel",
    ];

    try {
        const res = await fetch("data/tableau_synthese.csv", { cache: "no-store" });
        if (!res.ok) throw new Error("HTTP " + res.status);
        const text = await res.text();
        const rows = parseCsv(text);

        const table = document.createElement("table");
        table.className = "synth-table";
        const thead = document.createElement("thead");
        thead.innerHTML = `<tr>${headers.map((h) => `<th>${h}</th>`).join("")}</tr>`;
        table.appendChild(thead);

        const tbody = document.createElement("tbody");
        rows.forEach((row) => {
            const tr = document.createElement("tr");
            const cells = [row.realisation, row.periode, ...row.marks];
            tr.innerHTML = cells
                .map((c, idx) => {
                    if (idx < 2) return `<td>${c}</td>`;
                    const ok = c.toUpperCase() === "X";
                    return `<td class="${ok ? "mark-yes" : "mark-no"}">${ok ? "X" : ""}</td>`;
                })
                .join("");
            tbody.appendChild(tr);
        });
        table.appendChild(tbody);

        mount.innerHTML = "";
        mount.appendChild(table);

        if (meta) {
            meta.innerHTML =
                `Source : export du fichier Excel E5 (<code>tableau_synthese.csv</code>). ` +
                `Pour mettre à jour après une modification Excel : ` +
                `<code>python _outils/export_csv_depuis_excel.py</code> puis republier le portfolio.`;
        }
    } catch (err) {
        console.error(err);
        mount.innerHTML =
            "<p class=\"tableau-error\">Impossible de charger le tableau de compétences.</p>";
    }
}

loadTableauCompetences();
