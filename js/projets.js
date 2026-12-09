async function loadProjets() {
    const container = document.getElementById("projets_container");
    const empty = document.querySelector(".projets-empty");
    if (!container) return;

    try {
        const res = await fetch("data/projets.json", { cache: "no-store" });
        if (!res.ok) throw new Error("HTTP " + res.status);
        const data = await res.json();
        const labels = data.competences_labels || {};

        container.innerHTML = "";
        if (empty) empty.hidden = true;

        data.projects.forEach((projet, index) => {
            const article = document.createElement("article");
            article.className = "projet-card";
            article.id = projet.id;

            const num = String(index + 1).padStart(2, "0");
            const comps = (projet.competences || [])
                .map((key) => `<li>${labels[key] || key}</li>`)
                .join("");

            const techs = (projet.technologies || [])
                .map((t) => `<span class="tech-pill">${t}</span>`)
                .join("");

            const shortTitle = (projet.titre || "")
                .replace(/^Projet\s*\d+\s*:\s*/i, "")
                .replace(/^Suite Projet\s*\d+\s*:\s*/i, "")
                .replace(/^Stage\s*\d+\s*:\s*/i, "");

            article.innerHTML = `
                <div class="projet-card__index" aria-hidden="true">${num}</div>
                <div class="projet-card__body">
                    <p class="projet-card__meta">LH · ${num}</p>
                    <h3>${shortTitle || projet.titre}</h3>
                    <p class="projet-periode">${projet.periode || ""}</p>
                    <p class="projet-resume">${projet.resume || ""}</p>
                    <div class="projet-tech">${techs}</div>
                    <h4>Compétences E5</h4>
                    <ul class="projet-comps">${comps}</ul>
                    <a class="projet-link" href="${projet.drive}" target="_blank" rel="noopener noreferrer">
                        Ouvrir le dossier Drive →
                    </a>
                </div>
                <aside class="projet-side">
                    <p><strong style="color:#f0f0ed">${projet.titre}</strong></p>
                    <p style="margin-top:12px">${(projet.technologies || []).join(" · ") || "Technologies documentées dans le compte rendu."}</p>
                </aside>
            `;
            container.appendChild(article);
        });
    } catch (err) {
        console.error(err);
        if (empty) {
            empty.hidden = false;
            empty.textContent =
                "Impossible de charger les projets (data/projets.json). Vérifiez le déploiement.";
        }
    }
}

loadProjets();
