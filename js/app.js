import { CONFIG } from "./config.js";
const content = document.getElementById("pageContent");
const toast = document.getElementById("toast");
let toastTimer;
let articles = [];
let articlesLoading = false;
let articlesLoadError = "";
let featuredArticles = [];
let featuredIndex = 0;
let featuredCarouselTimer = null;
let listingSort = "collecte"; // tri des pages Actualités et Actualités prioritaires
/* =====================================================================
   VOTES DE PERTINENCE — à coller dans js/app.js
   EMPLACEMENT : en haut du fichier, JUSTE APRÈS la ligne
                 let featuredCarouselTimer = null;
   ===================================================================== */

const articleVotes = new Map();   // id article → { positif, negatif, mine, myItemId }
const votesPending = new Set();   // articles dont le vote est en cours d'enregistrement
let votesLoaded = false;

function getVoteEntry(articleId) {
    const key = String(articleId);
    if (!articleVotes.has(key)) {
        articleVotes.set(key, { positif: 0, negatif: 0, mine: null, myItemId: null });
    }
    return articleVotes.get(key);
}

// Construit les compteurs à partir des lignes SharePoint
// (un seul vote retenu par collaborateur et par article : le plus récent)
function buildArticleVotes(items) {
    const email = (window.getCurrentUserEmail?.() || "").toLowerCase();
    const latest = new Map();

    items.forEach(item => {
        const { articleId, email: voter, vote } = item;
        if (!articleId || !voter || !vote) return;

        const key = articleId + "|" + voter;
        const previous = latest.get(key);
        if (!previous || String(item.lastModifiedDateTime) > String(previous.item.lastModifiedDateTime)) {
            latest.set(key, { item, articleId, voter, vote });
        }
    });

    articleVotes.clear();
    latest.forEach(({ item, articleId, voter, vote }) => {
        const entry = getVoteEntry(articleId);
        entry[vote]++;
        if (voter === email) {
            entry.mine = vote;
            entry.myItemId = item.id;
        }
    });
}

async function refreshArticleVotes() {
    if (typeof window.fetchArticleVotes !== "function") return;
    if (votesPending.size) return; // ne pas écraser un vote en cours d'envoi

    try {
        const items = await window.fetchArticleVotes();
        if (votesPending.size) return;
        buildArticleVotes(items);
        votesLoaded = true;
        updateVoteButtons();
    } catch (error) {
        console.error("Chargement des votes impossible :", error);
    }
}

// HTML des boutons, utilisé dans articleCard()
function voteButtons(articleId) {
    const id = escapeHtml(String(articleId));
    const e = getVoteEntry(articleId);
    const button = (vote, icon, label) => `
        <button type="button"
            class="vote-button vote-${vote} ${e.mine === vote ? "is-active" : ""}"
            data-vote="${vote}"
            aria-pressed="${e.mine === vote}"
            title="${e.mine === vote ? "Retirer mon avis" : label}">
            ${icon} <span>${label}</span> <strong>${votesLoaded ? e[vote] : "–"}</strong>
        </button>`;

    return `
        <div class="article-voting" data-vote-article="${id}">
            <span>Cet article vous semble-t-il pertinent ?</span>
            ${button("positif", "👍", "Pertinent")}
            ${button("negatif", "👎", "Peu pertinent")}
        </div>`;
}

// Met à jour les boutons déjà affichés sans recharger la page
function updateVoteButtons(articleId) {
    const selector = articleId === undefined
        ? "[data-vote-article]"
        : `[data-vote-article="${CSS.escape(String(articleId))}"]`;

    document.querySelectorAll(selector).forEach(box => {
        const id = box.dataset.voteArticle;
        const e = getVoteEntry(id);
        const pending = votesPending.has(String(id));
        box.classList.toggle("is-saving", pending);

        box.querySelectorAll("[data-vote]").forEach(btn => {
            const vote = btn.dataset.vote;
            const active = e.mine === vote;
            btn.classList.toggle("is-active", active);
            btn.setAttribute("aria-pressed", String(active));
            btn.setAttribute("aria-busy", String(pending));
            btn.title = active ? "Retirer mon avis" : (vote === "positif" ? "Pertinent" : "Peu pertinent");
            btn.querySelector("strong").textContent = votesLoaded ? e[vote] : "–";
        });
    });
}

async function handleVote(articleId, vote) {
    const key = String(articleId);
    if (votesPending.has(key)) return;

    if (typeof window.saveArticleVote !== "function") {
        showToast("Le vote n'est pas encore disponible.");
        return;
    }

    const entry = getVoteEntry(key);
    const before = { ...entry };
    const newVote = entry.mine === vote ? null : vote; // recliquer = retirer son avis

    // Affichage immédiat
    if (entry.mine) entry[entry.mine] = Math.max(0, entry[entry.mine] - 1);
    if (newVote) entry[newVote]++;
    entry.mine = newVote;
    votesLoaded = true;
    votesPending.add(key);
    updateVoteButtons(key);

    try {
        const title = articles.find(a => String(a.id) === key)?.title || "";
        const result = await window.saveArticleVote(key, newVote, before.myItemId, title);
        entry.myItemId = result?.itemId ?? null;
        showToast(newVote ? "Merci, votre avis a été enregistré." : "Votre avis a été retiré.");
    } catch (error) {
        console.error("Enregistrement du vote impossible :", error);
        Object.assign(entry, before);
        showToast("Votre avis n'a pas pu être enregistré. Réessayez.");
    } finally {
        votesPending.delete(key);
        updateVoteButtons(key);
    }
}

// Un seul écouteur pour tous les boutons de vote, sur toutes les pages
content.addEventListener("click", event => {
    const button = event.target.closest(".vote-button[data-vote]");
    const box = button?.closest("[data-vote-article]");
    if (!button || !box) return;
    event.stopPropagation();
    handleVote(box.dataset.voteArticle, button.dataset.vote);
});
/* ===================== FIN DU BLOC VOTES (app.js) ===================== */


const INTELLIGENXIA_URL = CONFIG.copilot.chatUrl;

/* =====================================================================
   IMAGE « À LA UNE » — à coller dans js/app.js
   EMPLACEMENT : juste AVANT la ligne   function getLatestFeaturedArticles() {
   ===================================================================== */

// Transforme la valeur de la colonne SharePoint « URL_Image » en adresse d'image
function parseImageField(value) {
    if (!value) return "";
    let data = value;

    if (typeof data === "string") {
        const text = data.trim();
        if (!text.startsWith("{")) return text; // déjà une adresse
        try { data = JSON.parse(text); } catch { return ""; }
    }

    if (data && typeof data === "object") {
        if (data.serverUrl && data.serverRelativeUrl) return data.serverUrl + data.serverRelativeUrl;
        return data.Url || data.url || "";
    }
    return "";
}

// Les images stockées dans SharePoint passent par Microsoft Graph ;
// les images d'autres sites s'affichent directement.
async function resolveArticleImage(url) {
    if (!url) return "";
    let host = "";
    try { host = new URL(url).hostname; } catch { return ""; }

    if (host.endsWith(".sharepoint.com") && typeof window.fetchSharePointImage === "function") {
        return window.fetchSharePointImage(url);
    }
    return url;
}

let featuredImageRequest = 0;

async function setFeaturedImage(article) {
    const img = document.getElementById("featuredImage");
    const fallback = document.getElementById("featuredFallback");
    const fallbackLabel = document.getElementById("featuredFallbackLabel");
    if (!img) return;

    const request = ++featuredImageRequest;
    const showFallback = () => {
        if (request !== featuredImageRequest) return;
        img.hidden = true;
        if (fallback) fallback.hidden = false;
    };

    if (fallbackLabel) fallbackLabel.textContent = article?.category || article?.family || "Actualité";

    if (!article?.image) {
        img.removeAttribute("src");
        showFallback();
        return;
    }

    try {
        const src = await resolveArticleImage(article.image);
        if (request !== featuredImageRequest) return;
        if (!src) { showFallback(); return; }

        img.onload = () => {
            if (request !== featuredImageRequest) return;
            img.hidden = false;
            if (fallback) fallback.hidden = true;
        };
        img.onerror = showFallback;
        img.src = src;
    } catch (error) {
        console.warn("Image de l'article indisponible :", error);
        showFallback();
    }
}
/* ================ FIN DU BLOC IMAGE « À LA UNE » (app.js) ================ */
/* ---------- Ordre d'affichage : date de COLLECTE ----------
   Un article publié le 27 mais collecté le 30 apparaît en tête le 30.
   Priorité : Date_Collecte, puis date d'ajout SharePoint, puis Date_Publication.
   Une date vide ou invalide passe à la suivante. */
function validTime(value) {
    if (!value) return 0;
    const time = new Date(value).getTime();
    return Number.isFinite(time) ? time : 0;
}

// Date de collecte : Date_Collecte, sinon date d'ajout SharePoint.
// Jamais la date de publication. Sert au tri « collecte », au badge NOUVEAU
// et à l'affichage « Collecté le … ».
function collectTime(a) {
    return validTime(a?.collectDate) || validTime(a?.createdAt);
}

// Clé de tri « collecte » : la date de publication ne sert qu'à ordonner
// les rares articles sans aucune date de collecte (jamais affichée à sa place).
function articleTime(a) {
    return collectTime(a) || validTime(a?.rawDate);
}

// Date_Collecte ne contient que le jour : on compare au jour près.
function articleDay(a) {
    const time = articleTime(a);
    return time ? new Date(time).setHours(0, 0, 0, 0) : 0;
}

// Tri commun, du plus récent au plus ancien.
// À jour égal : date d'ajout SharePoint (createdAt) décroissante, puis id décroissant.
function compareByCollectDesc(a, b) {
    return articleDay(b) - articleDay(a) ||
        validTime(b?.createdAt) - validTime(a?.createdAt) ||
        (Number(b?.id) || 0) - (Number(a?.id) || 0) ||
        String(b?.id ?? "").localeCompare(String(a?.id ?? ""));
}

// Tri « Plus récemment publiés » (inchangé : Date_Publication, sinon Date_Collecte).
function publicationTime(a) {
    return new Date(a?.rawDate || a?.collectDate || 0).getTime() || 0;
}

function compareByPublicationDesc(a, b) {
    return publicationTime(b) - publicationTime(a);
}

// Affichage unique de la date de collecte : « Collecté le 30 déc. 2026 ».
const COLLECT_DATE_FORMAT = new Intl.DateTimeFormat("fr-FR", {
    day: "numeric",
    month: "short",
    year: "numeric",
    timeZone: "Africa/Abidjan"
});

function collectedText(a) {
    const time = collectTime(a);
    return time ? `Collecté le ${COLLECT_DATE_FORMAT.format(time)}` : "Date de collecte indisponible";
}

function getLatestFeaturedArticles() {
    return [...articles].sort(compareByCollectDesc).slice(0, 3);
}

function showFeaturedSlide(index) {
    if (!featuredArticles.length) return;

    featuredIndex = (index + featuredArticles.length) % featuredArticles.length;

    const article = featuredArticles[featuredIndex];

    const category = document.getElementById("featuredCategory");
    const date = document.getElementById("featuredDate");
    const title = document.getElementById("featuredTitle");
    const summary = document.getElementById("featuredSummary");
    const button = document.getElementById("featuredButton");
    const image = document.getElementById("featuredImage");

    if (category) category.textContent = article.category || "Actualité";
    if (date) date.textContent = collectedText(article);
    if (title) title.textContent = article.title;
    if (summary) summary.textContent = article.summary || "Résumé non renseigné.";

    if (button) button.dataset.openArticle = article.id;

        setFeaturedImage(article);

    document.querySelectorAll(".featured-dot").forEach((dot, i) => {
        dot.classList.toggle("active", i === featuredIndex);
    });
}

const types = [
 ["Veille concurrentielle","Actualités des concurrents, produits et offres d’assurance, expérience client, distribution et partenariats.","À alimenter","♧"],
 ["Veille réglementaire et fiscalité","Actualités juridiques, réglementation du secteur, fiscalité, normes et obligations de conformité.","À alimenter","§"],
 ["Veille stratégique","Risques et évolutions du secteur de l’assurance, fusions-acquisitions, expansion géographique et environnement économique.","À alimenter","◎"],
 ["Veille technologique","Innovation, digitalisation, assurtech, fintech et nouvelles technologies appliquées à l’assurance.","À alimenter","✧"]
];
const competitors = [
 ["SUNU Assurances","Groupe panafricain d’assurance","Vie · Non Vie"],
 ["AXA","Groupe international d’assurance","Vie · Non Vie"],
 ["Allianz","Groupe international de services financiers","Vie · Non Vie"],
 ["SanlamAllianz","Acteur panafricain de l’assurance","Vie · Non Vie"],
 ["Groupe Atlantique","Banque et assurance en Afrique de l’Ouest","Assurance"],
 ["Génération Nouvelle","Acteur du marché local","Assurance"]
];
function showToast(message){toast.textContent=message;toast.classList.add("show");clearTimeout(toastTimer);toastTimer=setTimeout(()=>toast.classList.remove("show"),2600)}
function priorityScore(a){if(!a.priorityFactors)return null;const weights=[.25,.25,.20,.20,.10];return a.priorityFactors.reduce((sum,value,i)=>sum+value*weights[i],0)}
function priorityLabel(score){return score>=4.5?"Critique":score>=4?"Élevé":score>=3?"Modéré":score>=2?"Faible":"Très faible"}
function scoreTag(a){const score=priorityScore(a);return score===null?"":`<span class="tag priority-score-tag">${score.toFixed(1).replace(".",",")}/5 · ${priorityLabel(score).toUpperCase()}</span>`}
function pageHeader(kicker,title,subtitle){return `<div class="eyebrow">${kicker}</div><h1 class="page-title">${title}</h1><p class="page-subtitle">${subtitle}</p><div class="title-underline"></div>`}
// Article collecté depuis moins de 48 heures ?
function isNewArticle(a) {
    const time = collectTime(a);
    return time > 0 && Date.now() - time < 48 * 60 * 60 * 1000;
}
function articleCard(a) {
    return `
    <article class="article-row">
        <div class="article-placeholder" aria-hidden="true">▤</div>

        <div>
            <div class="article-meta">
                <span class="tag tag-blue">${escapeHtml(a.category || "Catégorie non renseignée")}</span>
                <span>${escapeHtml(collectedText(a))}</span>
                ${isNewArticle(a) ? '<span class="tag tag-new">NOUVEAU</span>' : ''}
                ${a.priority ? '<span class="tag tag-green">PRIORITAIRE</span>' : ''}
            </div>

            <h3>${escapeHtml(a.title)}</h3>
            <p>${escapeHtml(a.summary || "Aucun résumé renseigné.")}</p>

            <small>${escapeHtml(a.source || "")}${a.country ? " · " + escapeHtml(a.country) : ""}</small>

                        ${voteButtons(a.id)}
        </div>

        <button class="outline-button" data-open-article="${a.id}">
            Voir l'analyse →
        </button>
    </article>`;
}
function home(){
    featuredArticles = getLatestFeaturedArticles();
    featuredIndex = 0;

    return `<section class="welcome-row"><div>${pageHeader("INTELLIGENCE & ANTICIPATION",'Bienvenue sur <span>INTELLIGENXIA</span>',"Votre intelligence stratégique au service de la performance du Groupe NSIA.")}</div><div class="welcome-tools"><div class="date-chip">▦ <strong id="currentDate"></strong></div><label class="search-box">⌕ <input id="homeSearch" placeholder="Rechercher un article ou un thème..."></label></div></section>
<section class="kpi-grid"><article class="kpi-card kpi-blue"><div class="kpi-icon">▤</div><div class="kpi-data"><strong>${articles.length}</strong><span>Articles SharePoint</span></div></article><article class="kpi-card kpi-gold"><div class="kpi-icon">☆</div><div class="kpi-data"><strong>${articles.filter(a=>a.priority).length}</strong><span>Articles prioritaires</span></div></article><article class="kpi-card kpi-purple"><div class="kpi-icon">♧</div><div class="kpi-data"><strong>${new Set(articles.map(a=>a.competitor).filter(Boolean)).size}</strong><span>Acteurs identifiés</span></div></article>
<article class="kpi-card kpi-green">
    <div class="kpi-icon">◎</div>
    <div class="kpi-data">
        <strong id="visiteurs-uniques">—</strong>
        <span>Visiteurs uniques</span>
        <small>
            <strong id="total-visites">—</strong>
            visites au total
        </small>
    </div>
</article>
</section>
<section class="feature-layout">

    <article class="featured-card">

        <div class="featured-image">
                        <img id="featuredImage" alt="Illustration de l’actualité à la une" hidden>
            <div class="featured-fallback" id="featuredFallback">
                <strong id="featuredFallbackLabel">${escapeHtml(featuredArticles[0]?.category || "Actualité")}</strong>
                <span>Veille stratégique du Groupe NSIA</span>
            </div>

            <span class="featured-label">À LA UNE</span>
        </div>

        <div class="featured-copy">

            <div class="article-meta">
                <span class="tag tag-gold" id="featuredCategory">
                    ${escapeHtml(featuredArticles[0]?.category || "Actualité")}
                </span>

                <span id="featuredDate">
                    ${featuredArticles[0] ? escapeHtml(collectedText(featuredArticles[0])) : ""}
                </span>
            </div>

            <h2 id="featuredTitle">
                ${escapeHtml(featuredArticles[0]?.title || "Aucune actualité disponible")}
            </h2>

            <div class="small-underline"></div>

            <p id="featuredSummary">
                ${escapeHtml(featuredArticles[0]?.summary || "Les actualités SharePoint apparaîtront ici après chargement.")}
            </p>

            <button
                class="primary-button"
                id="featuredButton"
                data-open-article="${featuredArticles[0]?.id || ""}"
                ${featuredArticles.length ? "" : "disabled"}
            >
                Découvrir l’analyse →
            </button>

            <div class="featured-controls">
                <button type="button" id="featuredPrev" aria-label="Actualité précédente">←</button>

                <div class="featured-dots">
                    ${featuredArticles.map((a, i) => `
                        <button
                            type="button"
                            class="featured-dot ${i === 0 ? "active" : ""}"
                            data-slide="${i}"
                            aria-label="Afficher l'actualité ${i + 1}"
                        ></button>
                    `).join("")}
                </div>

                <button type="button" id="featuredNext" aria-label="Actualité suivante">→</button>
            </div>

        </div>
    </article>

    <aside class="synthesis-card">
        <div class="synthesis-heading">
            <span>▥</span>
            <h2>Synthèse stratégique</h2>
        </div>

        <div class="synthesis-content">
            <div class="synthesis-item">
                <span class="synthesis-icon">◎</span>
                <p><strong>Synthèse</strong> : les éléments de synthèse seront alimentés à partir des analyses SharePoint.</p>
            </div>

            <div class="synthesis-item">
                <span class="synthesis-icon">⚠</span>
                <p><strong>Source</strong> : liste SharePoint NSIA_Veille_Concurrentielle_CI.</p>
            </div>

            <div class="synthesis-item">
                <span class="synthesis-icon">✧</span>
                <p><strong>Actualisation</strong> : données récupérées en direct à chaque connexion.</p>
            </div>
        </div>

        <div class="ai-signature">● Synthèse préparée par INTELLIGENXIA</div>
    </aside>

</section>
<div class="section-heading"><div><span class="section-symbol">ϟ</span><h2>Actualités prioritaires</h2><div class="small-underline"></div></div><button class="text-link" data-go="Actualités prioritaires">Voir toutes les actualités →</button></div><section class="news-grid">
    ${articles
        .filter(a => a.priority)
        .sort(compareByCollectDesc)
        .slice(0, 3)
        .map(a => `
            <article class="news-card">
                <div class="news-copy">
                    <span class="tag tag-blue">
                        ${escapeHtml(a.category || "Actualité")}
                    </span>

                    <h3>${escapeHtml(a.title)}</h3>

                    <small>${escapeHtml(collectedText(a))}</small>

                    <button
                        class="priority-view-button"
                        data-open-article="${a.id}">
                        Voir l'analyse →
                    </button>
                </div>
            </article>
        `).join("")
        || '<p class="empty-state">Aucun article prioritaire renseigné dans SharePoint.</p>'
    }
</section></section>`}

function listing(priorityOnly = false) {
  let list = priorityOnly
    ? articles.filter(a => a.priority)
    : [...articles];

  list.sort(listingSort === "publication" ? compareByPublicationDesc : compareByCollectDesc);

  const categories = [...new Set(
    articles.map(a => a.subcategory || a.category).filter(Boolean)
  )];

  const status = articlesLoading
    ? "Chargement des articles SharePoint…"
    : articlesLoadError
      ? `Erreur de chargement : ${escapeHtml(articlesLoadError)}`
      : `${list.length} article(s) provenant de SharePoint`;

  return `${pageHeader(
    priorityOnly ? "SURVEILLANCE RENFORCÉE" : "FLUX DE VEILLE",
    priorityOnly ? "Actualités prioritaires" : "Toutes les actualités",
    priorityOnly
      ? "Les informations identifiées comme prioritaires pour le Groupe et ses filiales."
      : "Retrouvez les informations collectées et analysées par INTELLIGENXIA."
  )}
    <div class="toolbar">
    <span class="page-subtitle">${status}</span>
    <div class="toolbar-filters">
      <select class="filter-select" id="listingSort" aria-label="Trier les articles">
        <option value="collecte" ${listingSort !== "publication" ? "selected" : ""}>Plus récemment collectés</option>
        <option value="publication" ${listingSort === "publication" ? "selected" : ""}>Plus récemment publiés</option>
      </select>
      <select class="filter-select" id="categoryFilter">
        <option value="">Toutes les sous-catégories</option>
        ${categories.map(c => `<option>${escapeHtml(c)}</option>`).join("")}
      </select>
    </div>
  </div>
  <div class="article-list" id="articleList">
    ${list.length
      ? list.map(articleCard).join("")
      : articlesLoading
        ? '<div class="empty-state">Récupération des articles en cours…</div>'
        : '<div class="empty-state">Aucun article SharePoint à afficher.</div>'}
  </div>`;
}


/* =====================================================================
   TYPES DE VEILLE — cartes cliquables, actualités et synthèse
   ---------------------------------------------------------------------
   À COLLER DANS js/app.js À LA PLACE de toute la fonction :
       function typePage() { ... }
   (de « function typePage() { » jusqu'à son « } » final,
    juste avant « function assistant() {»)
   ===================================================================== */

// Mots-clés tolérés dans le champ SharePoint « Famille_Veille »
const TYPE_KEYWORDS = {
    "Veille concurrentielle": ["concurren"],
    "Veille réglementaire et fiscalité": ["reglement", "fiscal", "juridi", "conformit"],
    "Veille stratégique": ["strateg"],
    "Veille technologique": ["techno", "innov", "digital"]
};

const TYPE_IGNORED_ACTORS = new Set([
    "À vérifier",
    "Non applicable",
    "Test interne NSIA",
    "AssurTest CI (acteur fictif — test interne)",
    "Ivoire Assurance Démo — acteur entièrement fictif"
].map(v => normalizeText(v)));

let typeState = { name: "", tab: "articles", q: "", category: "", priority: "", sort: "recent" };
const typeSyntheses = {}; // synthèses ZURI déjà générées, par type

function normalizeText(value) {
    return String(value || "")
        .normalize("NFD")
        .replace(/[\u0300-\u036f]/g, "")
        .toLowerCase()
        .trim();
}

function articleMatchesType(article, typeName) {
    const family = normalizeText(article.family);
    if (!family) return false;
    if (family === normalizeText(typeName)) return true;
    return (TYPE_KEYWORDS[typeName] || []).some(keyword => family.includes(keyword));
}

function typeArticles(typeName) {
    return articles.filter(a => articleMatchesType(a, typeName));
}

function firstSentence(text, max = 220) {
    const clean = String(text || "").replace(/\*\*/g, "").replace(/\s+/g, " ").trim();
    if (!clean) return "";
    const match = clean.match(/^.{30,}?[.!?](?=\s|$)/);
    const sentence = match ? match[0] : clean;
    return sentence.length > max
        ? sentence.slice(0, max).replace(/\s+\S*$/, "") + "…"
        : sentence;
}

function formatRichText(value) {
    return escapeHtml(value)
        .replace(/\*\*(.+?)\*\*/g, "<strong>$1</strong>")
        .replace(/\n/g, "<br>");
}

function countBy(list, getValues) {
    const map = new Map();
    list.forEach(a => {
        const values = new Set(getValues(a).map(v => String(v || "").trim()).filter(Boolean));
        values.forEach(v => {
            const key = normalizeText(v);
            if (!map.has(key)) map.set(key, { label: v, count: 0 });
            map.get(key).count++;
        });
    });
    return [...map.values()].sort((a, b) => b.count - a.count);
}

function typeMiniBars(items, limit = 5) {
    const top = items.slice(0, limit);
    if (!top.length) return '<p class="type-muted">Aucune donnée renseignée dans SharePoint.</p>';
    const max = Math.max(1, ...top.map(x => x.count));
    return top.map(x => `
        <div class="mini-bar-row">
            <span title="${escapeHtml(x.label)}">${escapeHtml(x.label)}</span>
            <div class="mini-track"><i style="width:${Math.round(x.count / max * 100)}%"></i></div>
            <b>${x.count}</b>
        </div>`).join("");
}

/* ---------- Page « Types de veille » (cartes cliquables) ---------- */
function typePage() {
    return `
        ${pageHeader(
            "CLASSIFICATION DE L’INFORMATION",
            "Types de veille",
            "Explorez les grands domaines couverts par le dispositif de veille du Groupe NSIA."
        )}

        <div class="type-grid">
            ${types.map(t => {
                const count = typeArticles(t[0]).length;
                return `
                    <article
                        class="type-card type-clickable"
                        role="button"
                        tabindex="0"
                        data-veille-type="${escapeHtml(t[0])}"
                        aria-label="Consulter la ${escapeHtml(t[0].toLowerCase())}"
                    >
                        <div class="type-icon">${t[3]}</div>
                        <h3>${t[0]}</h3>
                        <p>${t[1]}</p>
                        <span class="count">${count} actualité(s)</span>
                        <span class="type-open">Consulter les actualités et la synthèse →</span>
                    </article>
                `;
            }).join("")}
        </div>
    `;
}

function wireTypeCards() {
    document.querySelectorAll("[data-veille-type]").forEach(card => {
        const go = () => openType(card.dataset.veilleType);
        card.addEventListener("click", go);
        card.addEventListener("keydown", e => {
            if (e.key === "Enter" || e.key === " ") {
                e.preventDefault();
                go();
            }
        });
    });
}

/* ---------- Page détaillée d'un type de veille ---------- */
function typeDetail(name) {
    const type = types.find(t => t[0] === name);
    if (!type) return typePage();

    const list = typeArticles(name);
    const countries = countBy(list, a => [a.country]);
    const latest = [...list].sort(compareByCollectDesc)[0];
    const categories = [...new Set(list.map(a => a.category).filter(Boolean))]
        .sort((a, b) => a.localeCompare(b, "fr"));
    const tab = typeState.tab;

    return `
        <button class="back-link" id="backToTypes">← Retour aux types de veille</button>

        ${pageHeader("CLASSIFICATION DE L’INFORMATION", escapeHtml(name), escapeHtml(type[1]))}

        <section class="competitor-profile panel">
            <div><small>ACTUALITÉS</small><strong>${list.length}</strong></div>
            <div><small>PRIORITAIRES</small><strong>${list.filter(a => a.priority).length}</strong></div>
            <div><small>PAYS COUVERTS</small><strong>${countries.length}</strong></div>
            <div><small>DERNIÈRE PUBLICATION</small><strong>${escapeHtml(latest?.date || "—")}</strong></div>
        </section>

        <div class="type-tabs" role="tablist" aria-label="Contenu de la veille">
            <button type="button" role="tab" class="type-tab" data-type-tab="articles"
                aria-selected="${tab === "articles"}">Actualités <span>${list.length}</span></button>
            <button type="button" role="tab" class="type-tab" data-type-tab="synthese"
                aria-selected="${tab === "synthese"}">Synthèse de la veille</button>
        </div>

        <section id="typePanelArticles" role="tabpanel" ${tab !== "articles" ? "hidden" : ""}>
            ${list.length ? `
                <div class="toolbar competitor-filters">
                    <input class="filter-select" id="typeSearch" type="search"
                        placeholder="Rechercher un titre, une source, un pays...">
                    <select class="filter-select" id="typeCategory">
                        <option value="">Toutes les sous-catégories</option>
                        ${categories.map(c => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("")}
                    </select>
                    <select class="filter-select" id="typePriority">
                        <option value="">Toutes les priorités</option>
                        <option value="yes">Prioritaires</option>
                        <option value="no">Non prioritaires</option>
                    </select>
                    <select class="filter-select" id="typeSort">
                        <option value="recent">Plus récentes d’abord</option>
                        <option value="ancien">Plus anciennes d’abord</option>
                        <option value="score">Score d’importance</option>
                    </select>
                </div>
                <p class="page-subtitle" id="typeResultCount"></p>
                <div class="article-list" id="typeArticleList"></div>
            ` : `
                <div class="empty-state">
                    Aucune actualité n’est encore classée dans la ${escapeHtml(name.toLowerCase())}.
                    Elles apparaîtront ici dès leur ajout dans SharePoint.
                </div>
            `}
        </section>

        <section id="typePanelSynthese" role="tabpanel" ${tab !== "synthese" ? "hidden" : ""}>
            ${typeSynthesis(name, list)}
        </section>
    `;
}

function typeSynthesis(name, list) {
    if (!list.length) {
        return `<div class="empty-state">La synthèse sera disponible dès que des actualités seront classées dans ce type de veille.</div>`;
    }

    const sorted = [...list].sort(compareByCollectDesc);
    const keyPoints = sorted.filter(a => a.analysis || a.summary).slice(0, 5);
    const opportunities = sorted.filter(a => String(a.opportunities || "").trim()).slice(0, 3);
    const threats = sorted.filter(a => String(a.threats || "").trim()).slice(0, 3);

    const actors = countBy(list, a =>
        String(a.competitor || "").split(/[;,]/).map(n => getCanonicalActor(n))
    ).filter(x => !TYPE_IGNORED_ACTORS.has(normalizeText(x.label)));
    const countries = countBy(list, a => [a.country]);

    const points = (items, field) => `
        <ul class="type-points">
            ${items.map(a => `
                <li>
                    <button type="button" class="type-point" data-type-article="${escapeHtml(a.id)}">
                        ${escapeHtml(a.title)}
                    </button>
                    <span>${escapeHtml(firstSentence(a[field] || a.summary))}</span>
                </li>`).join("")}
        </ul>`;

    const zuriText = typeSyntheses[name];
    const zuriAvailable = typeof window.askIntelligenxia === "function";

    return `
        <section class="panel type-zuri">
            <div class="type-zuri-head">
                <div>
                    <h2>Synthèse ZURI</h2>
                    <p>Lecture d’ensemble des ${Math.min(list.length, 20)} actualités les plus récentes de ce type de veille.</p>
                </div>
                ${zuriAvailable ? `
                    <button class="primary-button" id="generateTypeSynthesis" type="button">
                        ${zuriText ? "Régénérer la synthèse" : "Générer la synthèse"}
                    </button>` : ""}
            </div>
            <div class="type-zuri-body" id="typeZuriBody" aria-live="polite">
                ${zuriText
                    ? formatRichText(zuriText)
                    : zuriAvailable
                        ? '<p class="type-muted">Cliquez sur « Générer la synthèse » pour que ZURI dégage les tendances, les enjeux pour le Groupe et les recommandations.</p>'
                        : '<p class="type-muted">ZURI n’est pas disponible pour le moment. Les points clés ci-dessous sont tirés des analyses SharePoint.</p>'}
            </div>
        </section>

        <section class="analysis-grid type-synthesis-grid">
            <article class="analysis-card type-wide">
                <div class="analysis-card-head"><span class="analysis-number">01</span><h3>Ce qu’il faut retenir</h3></div>
                ${keyPoints.length ? points(keyPoints, "analysis") : '<p class="type-muted">Aucune analyse renseignée.</p>'}
            </article>

            <article class="analysis-card">
                <div class="analysis-card-head"><span class="analysis-number">02</span><h3>Opportunités relevées</h3></div>
                ${opportunities.length ? points(opportunities, "opportunities") : '<p class="type-muted">Aucune opportunité renseignée.</p>'}
            </article>

            <article class="analysis-card">
                <div class="analysis-card-head"><span class="analysis-number">03</span><h3>Menaces relevées</h3></div>
                ${threats.length ? points(threats, "threats") : '<p class="type-muted">Aucune menace renseignée.</p>'}
            </article>

            <article class="analysis-card">
                <div class="analysis-card-head"><span class="analysis-number">04</span><h3>Acteurs les plus cités</h3></div>
                ${typeMiniBars(actors)}
            </article>

            <article class="analysis-card">
                <div class="analysis-card-head"><span class="analysis-number">05</span><h3>Pays concernés</h3></div>
                ${typeMiniBars(countries)}
            </article>
        </section>
    `;
}

function renderTypeArticleList() {
    const box = document.getElementById("typeArticleList");
    if (!box) return;

    const q = normalizeText(typeState.q);
    const list = typeArticles(typeState.name).filter(a =>
        (!typeState.category || a.category === typeState.category) &&
        (typeState.priority !== "yes" || a.priority) &&
        (typeState.priority !== "no" || !a.priority) &&
        (!q || normalizeText(`${a.title} ${a.summary} ${a.source} ${a.country} ${a.competitor}`).includes(q))
    );

    if (typeState.sort === "ancien") list.sort((a, b) => compareByCollectDesc(b, a));
    else if (typeState.sort === "score") list.sort((a, b) => (Number(b.score) || 0) - (Number(a.score) || 0) || compareByCollectDesc(a, b));
    else list.sort(compareByCollectDesc);

    const counter = document.getElementById("typeResultCount");
    if (counter) counter.textContent = `${list.length} actualité(s)`;

    box.innerHTML = list.length
        ? list.map(articleCard).join("")
        : '<div class="empty-state">Aucune actualité ne correspond à ces filtres. Modifiez la recherche ou les filtres.</div>';
}

function buildTypeSynthesisPrompt(name, list) {
    const items = [...list]
        .sort(compareByCollectDesc)
        .slice(0, 20)
        .map((a, i) =>
            `${i + 1}. ${a.title} (${a.date || "date inconnue"}${a.country ? ", " + a.country : ""}) : ${firstSentence(a.analysis || a.summary, 300)}`
        )
        .join("\n");

    return `Tu es ZURI, l’assistant de veille du Groupe NSIA. À partir uniquement des actualités ci-dessous, classées en « ${name} », rédige en français une synthèse stratégique d’environ 250 mots, en trois parties titrées en gras : **Tendances principales**, **Enjeux pour le Groupe NSIA et ses filiales**, **Recommandations prioritaires**.\n\n${items}`;
}

async function generateTypeSynthesis(name) {
    const button = document.getElementById("generateTypeSynthesis");
    const body = document.getElementById("typeZuriBody");
    if (!button || !body || typeof window.askIntelligenxia !== "function") return;

    button.disabled = true;
    button.textContent = "Rédaction en cours…";
    body.innerHTML = '<p class="type-muted">ZURI rédige la synthèse à partir des actualités de ce type de veille…</p>';

    try {
        const answers = await window.askIntelligenxia(buildTypeSynthesisPrompt(name, typeArticles(name)));
        const text = (answers || []).join("\n\n").trim();
        if (!text) throw new Error("Réponse vide de ZURI.");
        typeSyntheses[name] = text;
        if (typeState.name === name) body.innerHTML = formatRichText(text);
        button.textContent = "Régénérer la synthèse";
    } catch (error) {
        console.error("Synthèse ZURI impossible :", error);
        if (typeState.name === name) {
            body.innerHTML = `<p class="type-muted">ZURI n’a pas pu générer la synthèse (${escapeHtml(error.message || "erreur inconnue")}). Réessayez dans quelques instants.</p>`;
        }
        button.textContent = "Réessayer";
    } finally {
        button.disabled = false;
    }
}

function openType(name, keepState = false) {
    if (!keepState || typeState.name !== name) {
        typeState = { name, tab: "articles", q: "", category: "", priority: "", sort: "recent" };
    }

    content.innerHTML = typeDetail(name);

    document.querySelectorAll(".nav-link").forEach(b =>
        b.classList.toggle("active", b.dataset.page === "Types de veille")
    );

    wireTypeDetail(name);
    window.scrollTo({ top: 0, behavior: "smooth" });
}

function openArticleFromType(id) {
    window.articleOrigin = { type: typeState.name };
    openArticle(id);
}

function wireTypeDetail(name) {
    document.getElementById("backToTypes")?.addEventListener("click", () => render("Types de veille"));

    document.querySelectorAll("[data-type-tab]").forEach(tab => {
        tab.addEventListener("click", () => {
            typeState.tab = tab.dataset.typeTab;
            document.querySelectorAll("[data-type-tab]").forEach(t =>
                t.setAttribute("aria-selected", String(t === tab))
            );
            document.getElementById("typePanelArticles").hidden = typeState.tab !== "articles";
            document.getElementById("typePanelSynthese").hidden = typeState.tab !== "synthese";
        });
    });

    const bind = (id, key, eventName) => {
        const el = document.getElementById(id);
        if (!el) return;
        el.value = typeState[key];
        el.addEventListener(eventName, () => {
            typeState[key] = el.value;
            renderTypeArticleList();
        });
    };
    bind("typeSearch", "q", "input");
    bind("typeCategory", "category", "change");
    bind("typePriority", "priority", "change");
    bind("typeSort", "sort", "change");

    document.getElementById("typeArticleList")?.addEventListener("click", e => {
        const button = e.target.closest("[data-open-article]");
        if (button) openArticleFromType(button.dataset.openArticle);
    });

    document.getElementById("typePanelSynthese")?.addEventListener("click", e => {
        const point = e.target.closest("[data-type-article]");
        if (point) openArticleFromType(point.dataset.typeArticle);
        if (e.target.closest("#generateTypeSynthesis")) generateTypeSynthesis(name);
    });

    renderTypeArticleList();
}
/* ===================== FIN DU BLOC TYPES DE VEILLE ===================== */

function assistant() {
    return `
        ${pageHeader(
            "VOTRE ASSISTANT STRATÉGIQUE",
            "INTELLIGENXIA",
            "Interrogez votre assistant pour mieux comprendre les actualités et leurs enjeux pour vos filiales."
        )}

        <section class="chat-panel">
            <div class="chat-head">
                <div class="bot-avatar">✧</div>
                <div>
                    <strong>INTELLIGENXIA</strong>
                    <small>Assistant de veille stratégique</small>
                </div>
            </div>

            <div style="
                width: 100%;
                height: 650px;
                background: #ffffff;
                border-radius: 0 0 16px 16px;
                overflow: hidden;
            ">
                <iframe
                    src="https://copilotstudio.microsoft.com/environments/${encodeURIComponent(CONFIG.copilot.environmentId)}/bots/${encodeURIComponent(CONFIG.copilot.schemaName)}/webchat?__version__=2&enableFileAttachment=false&cliAgent=true"
                    title="Assistant INTELLIGENXIA"
                    style="width: 100%; height: 100%; border: 0;"
                    frameborder="0"
                    allow="microphone"
                ></iframe>
            </div>
        </section>
    `;
}



const ACTOR_CATEGORIES = {
    insurance: {
        label: "Compagnies d'assurance",
        icon: "♧"
    },
    finance: {
        label: "Acteurs financiers et partenaires",
        icon: "◇"
    },
    institution: {
        label: "Institutions et régulateurs",
        icon: "⚖"
    }
};


const ACTOR_ALIASES = {
    "Belife Insurance Côte d'Ivoire": [
        "Belife",
        "Belife Insurance",
        "Belife Insurance CI",
        "Belife CI",
        "Belife Côte d'Ivoire",
        "Belife Côte d’Ivoire",
        "Belife Insurance Côte d'Ivoire"
    ],

    "Leadway Assurance Côte d'Ivoire": [
        "Leadway",
        "Leadway Assurance",
        "Leadway Assurance CI",
        "Leadway CI",
        "Leadway Côte d'Ivoire",
        "Leadway Côte d’Ivoire",
        "Leadway Assurance Côte d'Ivoire"
    ],

    "Atlanta Assurance Côte d'Ivoire": [
        "Atlanta Assurance",
        "Atlanta Assurance CI",
        "Atlanta Assurance Côte d'Ivoire",
        "Atlanta Assurance Côte d’Ivoire",
        "Atlanta Assurances",
        "Atlanta Group"
    ],

    "GNA Assurances Côte d'Ivoire": [
        "GNA",
        "GNA-CI",
        "GNA CI",
        "GNA-CI Côte d'Ivoire",
        "GNA Assurances",
        "GNA Assurances CI",
        "GNA Assurances Côte d'Ivoire",
        "GNA Assurances Côte d’Ivoire"
    ],

    "SAAR Assurances Côte d'Ivoire": [
        "SAAR",
        "SAAR Assurances",
        "SAAR Assurance CI",
        "SAAR Assurances CI",
        "SAAR CI",
        "SAAR Côte d'Ivoire",
        "SAAR Assurances Côte d'Ivoire"
    ],

    "SanlamAllianz": [
        "Sanlam Allianz",
        "SanlamAllianz",
        "SanlamAllianz CI",
        "SanlamAllianz Assurances CI",
        "Sanlam Allianz Côte d'Ivoire"
    ],

    "Orange Money": [
        "Orange Money",
        "Orange Money CI",
        "Orange Money Côte d'Ivoire",
        "Orange Money Côte d’Ivoire"
    ],

    "FANAF": [
        "FANAF",
        "Fédération des sociétés d'assurances de droit national africaines",
        "Fédération des sociétés d'assurances de droit national africaines (FANAF)"
    ]
};

const ACTOR_TYPES = {
    insurance: [
        "Belife Insurance Côte d'Ivoire",
        "Leadway Assurance Côte d'Ivoire",
        "Atlanta Assurance Côte d'Ivoire",
        "GNA Assurances Côte d'Ivoire",
        "SAAR Assurances Côte d'Ivoire",
        "SanlamAllianz",
        "SUNU Assurances",
        "AFG Assurances",
        "Activa Assurances Côte d'Ivoire",
        "Wafa Assurance Côte d'Ivoire",
        "COMAR Assurances Côte d'Ivoire",
        "Schiba Assurances",
        "Kenya Re",
        "L'Africaine des Assurances"
    ],
    finance: [
        "Orange Money",
        "AFG Bank",
        "BGFI Bank Côte d'Ivoire",
        "Bridge Bank",
        "BCP",
        "BHCI",
        "Attijariwafa",
        "Witti Finances",
        "Yango Group",
        "Moov Africa",
        "Orange"
    ],
    institution: [
        "CIMA",
        "FANAF",
        "ASA-CI",
        "CNPS",
        "Direction des assurances du Trésor",
        "Le Trésor Public"
    ]
};

function normalizeActorKey(value) {
    return String(value || "")
        .normalize("NFD")
        .replace(/[\u0300-\u036f]/g, "")
        .replace(/[’‘]/g, "'")
        .replace(/\s+/g, " ")
        .trim()
        .toLowerCase();
}


function getCanonicalActor(name) {
    const originalName = String(name || "").trim();
    if (!originalName) return "";

    const key = normalizeActorKey(originalName);

    for (const [canonical, aliases] of Object.entries(ACTOR_ALIASES)) {
        if (
            normalizeActorKey(canonical) === key ||
            aliases.some(alias => normalizeActorKey(alias) === key)
        ) {
            return canonical;
        }
    }

    return originalName;
}

function getActorCategory(name) {
    const canonical = getCanonicalActor(name);
    const key = normalizeActorKey(canonical);

    for (const [category, names] of Object.entries(ACTOR_TYPES)) {
        if (names.some(item => normalizeActorKey(item) === key)) {
            return category;
        }
    }

    return "unclassified";
}



function competitorPage() {
    const competitorMap = new Map();

    // Valeurs à ignorer
    const ignored = new Set([
        "À vérifier",
        "Non applicable",
        "Test interne NSIA",
        "AssurTest CI (acteur fictif — test interne)",
        "Ivoire Assurance Démo — acteur entièrement fictif"
    ].map(normalizeActorKey));

    // Parcourir les articles disponibles
    articles.forEach(article => {
        const names = Array.isArray(article.competitor)
            ? article.competitor
            : String(article.competitor || "").split(/[;,]/);

        // Éviter de compter deux fois le même acteur dans un article
        const actorsInArticle = new Set();

        names.forEach(name => {
            const originalName = String(name || "").trim();
            if (!originalName) return;

            if (ignored.has(normalizeActorKey(originalName))) return;

            const canonical = getCanonicalActor(originalName);
            const category = getActorCategory(canonical);

            // Garder uniquement les acteurs des trois catégories
            if (!Object.keys(ACTOR_CATEGORIES).includes(category)) return;

            const key = normalizeActorKey(canonical);

            // Éviter les doublons dans le même article
            if (actorsInArticle.has(key)) return;
            actorsInArticle.add(key);

            if (!competitorMap.has(key)) {
                competitorMap.set(key, {
                    name: canonical,
                    category,
                    count: 0
                });
            }

            competitorMap.get(key).count++;
        });
    });

    const dynamicCompetitors = Array.from(competitorMap.values());

    const recognizedActors = dynamicCompetitors.filter(actor =>
        Object.keys(ACTOR_CATEGORIES).includes(actor.category)
    );

    // Afficher chaque catégorie
    const sections = Object.entries(ACTOR_CATEGORIES).map(([key, config]) => {
        const actors = recognizedActors
            .filter(actor => actor.category === key)
            .sort((a, b) => a.name.localeCompare(b.name, "fr"));

        return `
            <section class="competitor-category-section">
                <div class="section-heading">
                    <div>
                        <span class="section-symbol">${config.icon}</span>
                        <h2>${config.label}</h2>
                    </div>
                    <span class="page-subtitle">
                        ${actors.length} acteur(s)
                    </span>
                </div>

                <div class="competitor-grid">
                    ${
                        actors.length
                            ? actors.map(actor => `
                                <article
                                    class="competitor-card competitor-clickable"
                                    role="button"
                                    tabindex="0"
                                    data-competitor-name="${actor.name.replace(/&/g, "&amp;").replace(/"/g, "&quot;")}"
                                >
                                    <div class="type-icon">${config.icon}</div>
                                    <h3>${actor.name}</h3>
                                    <p>${config.label}</p>
                                    <span class="count">
                                        ${actor.count} article(s)
                                    </span>
                                    <span class="competitor-open">
                                        Consulter les actualités →
                                    </span>
                                </article>
                            `).join("")
                            : `<div class="empty-state">
                                Aucun acteur identifié dans cette catégorie.
                            </div>`
                    }
                </div>
            </section>
        `;
    }).join("");

    return `
        ${pageHeader(
            "ENVIRONNEMENT CONCURRENTIEL",
            "Concurrents",
            "Explorez les compagnies d'assurance, les partenaires et les institutions suivis par INTELLIGENXIA."
        )}

        <div class="toolbar">
            <span class="page-subtitle">
                ${recognizedActors.length} acteurs classés
            </span>
        </div>

        ${sections}

        <p class="demo-note"></p>
    `;
}


function competitorDetail(name, filters = {}) {
    const competitorName = String(name || "").trim();

    if (!competitorName) return competitorPage();

    const isRelated = a => (
        Array.isArray(a.competitor)
            ? a.competitor
            : String(a.competitor || "").split(/[;,]/)
    ).some(company =>
    normalizeActorKey(getCanonicalActor(company)) ===
    normalizeActorKey(getCanonicalActor(competitorName))
);

    let related = articles.filter(isRelated).sort(compareByCollectDesc);

    if (filters.category) {
        related = related.filter(a => a.category === filters.category);
    }

    if (filters.priority === "yes") {
        related = related.filter(a => a.priority);
    }

    if (filters.priority === "no") {
        related = related.filter(a => !a.priority);
    }

    if (filters.q) {
        related = related.filter(a =>
            (a.title + " " + a.summary + " " + a.category)
                .toLowerCase()
                .includes(filters.q.toLowerCase())
        );
    }

    const allRelated = articles.filter(isRelated);

    const categories = [
        ...new Set(allRelated.map(a => a.category).filter(Boolean))
    ];

    return `
        <button class="back-link" id="backToCompetitors">
            ← Retour aux concurrents
        </button>

        ${pageHeader(
            "ENVIRONNEMENT CONCURRENTIEL",
            competitorName,
            "Suivi des actualités associées à cet acteur."
        )}

        <section class="competitor-profile panel">
            <div>
                <small>DOMAINES D'ACTIVITÉ</small>
                <strong>Assurance</strong>
            </div>

            <div>
                <small>ARTICLES ASSOCIÉS</small>
                <strong>${allRelated.length}</strong>
            </div>

            <div>
                <small>ARTICLES PRIORITAIRES</small>
                <strong>${allRelated.filter(a => a.priority).length}</strong>
            </div>

            <div>
                <small>STATUT</small>
                <strong>Suivi actif</strong>
            </div>
        </section>

        <div class="section-heading">
            <div>
                <span class="section-symbol">▤</span>
                <h2>Actualités concernant ${competitorName}</h2>
            </div>
        </div>

        <div class="toolbar competitor-filters">

            <input
                class="filter-select"
                id="competitorSearch"
                placeholder="Rechercher dans les actualités..."
                value="${filters.q || ""}"
            >

            <select class="filter-select" id="competitorCategory">
                <option value="">Tous les types</option>
                ${categories.map(v => `
                    <option value="${v}" ${filters.category === v ? "selected" : ""}>
                        ${v}
                    </option>
                `).join("")}
            </select>

            <select class="filter-select" id="competitorPriority">
                <option value="">Toutes les priorités</option>
                <option value="yes" ${filters.priority === "yes" ? "selected" : ""}>
                    Prioritaires
                </option>
                <option value="no" ${filters.priority === "no" ? "selected" : ""}>
                    Non prioritaires
                </option>
            </select>

        </div>

        <p class="page-subtitle">
            ${related.length} article(s) associé(s)
        </p>

        <div class="article-list" id="competitorArticleList">
            ${
                related.length
                    ? related.map(articleCard).join("")
                    : `<div class="empty-state">
                        Aucune actualité ne correspond à ces filtres pour ce concurrent.
                    </div>`
            }
        </div>

        <p class="demo-note">
            Les associations concurrent–article sont issues des informations
            actuellement renseignées dans SharePoint.
        </p>
    `;
}
/* =====================================================================
   REMONTÉE DOCUMENTAIRE — nouvelle page
   À COLLER DANS js/app.js À LA PLACE de toute la fonction :
       function documentAnalysisPage(){ ... }
   ===================================================================== */

const DOC_EXTENSIONS = {
    pdf:  { label: "PDF",   kind: "pdf" },
    doc:  { label: "Word",  kind: "word" },
    docx: { label: "Word",  kind: "word" },
    png:  { label: "Image", kind: "image" },
    jpg:  { label: "Image", kind: "image" },
    jpeg: { label: "Image", kind: "image" },
    webp: { label: "Image", kind: "image" }
};
const DOC_ACCEPT = Object.keys(DOC_EXTENSIONS).map(ext => "." + ext).join(",");
const DOC_MAX_SIZE = 25 * 1024 * 1024; // 25 Mo

let selectedDocument = null; // fichier choisi
let savedDocument = null;    // réponse SharePoint après enregistrement

function documentAnalysisPage() {
    return `
        ${pageHeader(
            "REMONTÉE DOCUMENTAIRE",
            "Analyse documentaire",
            "Déposez un document Word, un PDF ou la photo d’un texte : il est enregistré dans SharePoint, puis ZURI en extrait les informations utiles au Groupe."
        )}

        <div class="doc-layout">
            <section class="doc-main" aria-labelledby="docUploadTitle">
                <h2 id="docUploadTitle" class="doc-title">Importer un document</h2>

                <label class="doc-dropzone" id="docDropzone" for="documentFile">
                    <input type="file" id="documentFile" accept="${DOC_ACCEPT}" class="doc-file-input">
                    <svg class="doc-illustration" viewBox="0 0 120 140" aria-hidden="true">
                        <path class="doc-sheet-back" d="M28 16h52l24 24v84a8 8 0 0 1-8 8H28a8 8 0 0 1-8-8V24a8 8 0 0 1 8-8Z"/>
                        <path class="doc-sheet" d="M18 8h52l24 24v84a8 8 0 0 1-8 8H18a8 8 0 0 1-8-8V16a8 8 0 0 1 8-8Z"/>
                        <path class="doc-fold" d="M70 8v18a6 6 0 0 0 6 6h18"/>
                        <rect class="doc-line doc-line-gold" x="24" y="48" width="40" height="5" rx="2.5"/>
                        <rect class="doc-line" x="24" y="62" width="56" height="4" rx="2"/>
                        <rect class="doc-line" x="24" y="73" width="50" height="4" rx="2"/>
                        <rect class="doc-line" x="24" y="84" width="56" height="4" rx="2"/>
                        <rect class="doc-line" x="24" y="95" width="34" height="4" rx="2"/>
                    </svg>
                    <span class="doc-drop-text">
                        <strong>Glissez votre document ici</strong>
                        <span>ou <u>choisissez un fichier</u> sur votre ordinateur</span>
                    </span>
                    <span class="doc-formats">PDF, Word (.doc, .docx), images JPG ou PNG · 25 Mo maximum</span>
                </label>

                <div class="doc-file" id="docFile" hidden></div>

                <p class="doc-status" id="docStatus" role="status" aria-live="polite"></p>

                <div class="doc-actions">
                    <button type="button" class="outline-button doc-btn" id="saveDocumentBtn" disabled>
                        Enregistrer dans SharePoint
                    </button>
                    <button type="button" class="primary-button doc-btn" id="analyzeDocumentBtn" disabled>
                        Analyser avec ZURI
                    </button>
                </div>
            </section>

            <aside class="doc-side">
                <section class="doc-panel">
                    <h2 class="doc-title">Comment ça marche</h2>
                    <ol class="doc-steps">
                        <li><span><strong>Déposez</strong> votre document dans la zone prévue.</span></li>
                        <li><span><strong>Enregistrez-le</strong> : il rejoint la bibliothèque SharePoint du Groupe.</span></li>
                        <li><span><strong>Lancez l’analyse</strong> : ZURI résume le contenu et en dégage les enjeux.</span></li>
                    </ol>
                </section>

                <section class="doc-panel doc-result" aria-labelledby="docResultTitle">
                    <h2 id="docResultTitle" class="doc-title">Résultat de l’analyse</h2>
                    <div class="doc-result-body" id="docResultBody" aria-live="polite">
                        <p class="doc-muted">Le résumé et les enjeux de votre document s’afficheront ici après l’analyse.</p>
                    </div>
                </section>
            </aside>
        </div>
    `;
}

function docExtension(file) {
    return (file?.name.split(".").pop() || "").toLowerCase();
}

function docFormatSize(bytes) {
    if (bytes < 1024 * 1024) return Math.max(1, Math.round(bytes / 1024)) + " Ko";
    return (bytes / (1024 * 1024)).toFixed(1).replace(".", ",") + " Mo";
}

function docSetStatus(message, tone = "") {
    const status = document.getElementById("docStatus");
    if (!status) return;
    status.className = "doc-status" + (tone ? " is-" + tone : "");
    status.innerHTML = message;
}

function docRenderFile() {
    const box = document.getElementById("docFile");
    const dropzone = document.getElementById("docDropzone");
    const saveButton = document.getElementById("saveDocumentBtn");
    const analyzeButton = document.getElementById("analyzeDocumentBtn");
    if (!box) return;

    if (!selectedDocument) {
        box.hidden = true;
        box.innerHTML = "";
        dropzone?.classList.remove("has-file");
        if (saveButton) { saveButton.disabled = true; saveButton.textContent = "Enregistrer dans SharePoint"; }
        if (analyzeButton) analyzeButton.disabled = true;
        return;
    }

    const type = DOC_EXTENSIONS[docExtension(selectedDocument)];
    box.hidden = false;
    box.innerHTML = `
        <span class="doc-type doc-type-${type.kind}">${docExtension(selectedDocument).toUpperCase()}</span>
        <span class="doc-file-info">
            <strong title="${escapeHtml(selectedDocument.name)}">${escapeHtml(selectedDocument.name)}</strong>
            <small>${type.label} · ${docFormatSize(selectedDocument.size)}${savedDocument ? " · enregistré dans SharePoint" : ""}</small>
        </span>
        <button type="button" class="doc-remove" id="docRemove" aria-label="Retirer ce document">
            <svg viewBox="0 0 20 20" width="16" height="16" aria-hidden="true"><path d="M5 5l10 10M15 5 5 15" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/></svg>
        </button>`;
    dropzone?.classList.add("has-file");

    if (saveButton) {
        saveButton.disabled = !!savedDocument;
        saveButton.textContent = savedDocument ? "Enregistré dans SharePoint" : "Enregistrer dans SharePoint";
    }
    if (analyzeButton) analyzeButton.disabled = false;

    document.getElementById("docRemove")?.addEventListener("click", () => {
        selectedDocument = null;
        savedDocument = null;
        const input = document.getElementById("documentFile");
        if (input) input.value = "";
        docSetStatus("");
        docRenderFile();
    });
}

function docSelectFile(file) {
    if (!file) return;

    if (!DOC_EXTENSIONS[docExtension(file)]) {
        docSetStatus("Ce format n’est pas pris en charge. Choisissez un PDF, un document Word (.doc, .docx) ou une image JPG ou PNG.", "error");
        return;
    }
    if (file.size > DOC_MAX_SIZE) {
        docSetStatus(`Ce fichier fait ${docFormatSize(file.size)}. La taille maximale est de 25 Mo : compressez-le ou divisez-le avant de le déposer.`, "error");
        return;
    }

    selectedDocument = file;
    savedDocument = null;
    docSetStatus("");
    docRenderFile();
}

async function docSave() {
    const button = document.getElementById("saveDocumentBtn");
    if (!selectedDocument || !button) return;

    if (typeof window.uploadDocumentToSharePoint !== "function") {
        docSetStatus("L’enregistrement n’est pas disponible. Actualisez la page puis reconnectez-vous.", "error");
        return;
    }

    button.disabled = true;
    button.textContent = "Enregistrement en cours…";
    docSetStatus("Envoi du document vers SharePoint…");

    try {
        savedDocument = await window.uploadDocumentToSharePoint(selectedDocument);
        const link = savedDocument?.webUrl
            ? ` <a href="${escapeHtml(savedDocument.webUrl)}" target="_blank" rel="noopener">Ouvrir dans SharePoint</a>`
            : "";
        docSetStatus("Document enregistré dans SharePoint." + link, "success");
        showToast("Document enregistré dans SharePoint.");
    } catch (error) {
        console.error("Erreur d'enregistrement :", error);
        const message = String(error?.message || error);
        docSetStatus(
            /AADSTS65001|consent/i.test(message)
                ? "L’enregistrement est bloqué : l’autorisation d’écriture dans SharePoint n’a pas encore été accordée par l’administrateur."
                : "Le document n’a pas pu être enregistré. Vérifiez votre connexion puis réessayez.",
            "error"
        );
    } finally {
        docRenderFile();
    }
}

async function docAnalyze() {
    const button = document.getElementById("analyzeDocumentBtn");
    const result = document.getElementById("docResultBody");
    if (!selectedDocument || !button || !result) return;

    // Point d'entrée pour brancher l'agent IA :
    // window.analyzeDocumentWithAgent(fichier, documentSharePoint) doit renvoyer un texte.
    if (typeof window.analyzeDocumentWithAgent !== "function") {
        result.innerHTML = `<p class="doc-muted">L’analyse automatique par ZURI sera disponible prochainement. En attendant, enregistrez votre document dans SharePoint pour le conserver.</p>`;
        return;
    }

    button.disabled = true;
    button.textContent = "Analyse en cours…";
    result.innerHTML = `<p class="doc-muted doc-loading">ZURI lit votre document…</p>`;

    try {
        const text = await window.analyzeDocumentWithAgent(selectedDocument, savedDocument);
        result.innerHTML = `<div class="doc-analysis">${escapeHtml(text || "Aucun résultat renvoyé.")
            .replace(/\*\*(.+?)\*\*/g, "<strong>$1</strong>")
            .replace(/\n/g, "<br>")}</div>`;
    } catch (error) {
        console.error("Erreur d'analyse :", error);
        result.innerHTML = `<p class="doc-muted">${escapeHtml(error.userMessage || "L’analyse n’a pas pu aboutir. Réessayez dans quelques instants.")}</p>`;
    } finally {
        button.disabled = !selectedDocument;
        button.textContent = "Analyser avec ZURI";
    }
}

function wireDocumentPage() {
    selectedDocument = null;
    savedDocument = null;

    const input = document.getElementById("documentFile");
    const dropzone = document.getElementById("docDropzone");

    input?.addEventListener("change", () => docSelectFile(input.files[0]));

    if (dropzone) {
        ["dragenter", "dragover"].forEach(type => dropzone.addEventListener(type, e => {
            e.preventDefault();
            dropzone.classList.add("is-dragging");
        }));
        ["dragleave", "dragend"].forEach(type => dropzone.addEventListener(type, e => {
            if (!dropzone.contains(e.relatedTarget)) dropzone.classList.remove("is-dragging");
        }));
        dropzone.addEventListener("drop", e => {
            e.preventDefault();
            dropzone.classList.remove("is-dragging");
            docSelectFile(e.dataTransfer?.files?.[0]);
        });
    }

    document.getElementById("saveDocumentBtn")?.addEventListener("click", docSave);
    document.getElementById("analyzeDocumentBtn")?.addEventListener("click", docAnalyze);
}
/* ================= FIN DU BLOC REMONTÉE DOCUMENTAIRE ================= */
function stats(){
 const bars=(items)=>items.map(x=>`<div class="bar-line"><span>${x[0]}</span><div class="bar-track"><div class="bar-fill" style="width:${x[1]}%"></div></div><b>${x[1]}%</b></div>`).join("");
 const mini=(items)=>items.map(x=>`<div class="mini-bar-row"><span>${x[0]}</span><div class="mini-track"><i style="width:${x[1]}%"></i></div><b>${x[2]}</b></div>`).join("");
 // Répartition réelle des articles par famille de veille
const familles = [
    "Concurrentielle",
    "Stratégique",
    "Technologique",
    "Réglementaire"
];

const articlesClasses = articles.filter(a => a.family);

const repartitionFamilles = familles.map(famille => {
    const nombre = articlesClasses.filter(a =>
        (a.family || "").toLowerCase().includes(famille.toLowerCase())
    ).length;

    const pourcentage = articlesClasses.length
        ? Math.round(nombre / articlesClasses.length * 100)
        : 0;

    return [famille, pourcentage];
});
// Répartition réelle des articles par pays
// Répartition réelle des articles par pays
const paysMap = {};

articles.forEach(a => {
    const paysOriginal = (a.country || "").trim();

    if (paysOriginal) {
        const paysNormalise = paysOriginal
            .toLowerCase()
            .normalize("NFC")
            .replace(/[’‘`]/g, "'")
            .replace(/\s+/g, " ");

        if (!paysMap[paysNormalise]) {
            paysMap[paysNormalise] = {
                label: paysOriginal,
                count: 0
            };
        }

        paysMap[paysNormalise].count++;
    }
});

const paysTries = Object.values(paysMap)
    .sort((a, b) => b.count - a.count);

const maxArticlesPays = Math.max(
    1,
    ...paysTries.map(p => p.count)
);

const articlesParPays = paysTries.map(p => [
    p.label,
    Math.round(p.count / maxArticlesPays * 100),
    String(p.count)
]);
// Répartition réelle des articles par concurrent
const concurrentsMap = {};

articles.forEach(a => {
    const acteurs = (a.competitor || "")
        .split(/[;,]/)
        .map(nom => nom.trim())
        .filter(Boolean);

    const acteursArticle = new Set();
    const acteursExclus = [
    "À vérifier",
    "Non applicable",
    "Test interne NSIA",
    "AssurTest CI",
    "Ivoire Assurance Démo"
];

    acteurs.forEach(nom => {
        const acteur = typeof getCanonicalActor === "function"
            ? getCanonicalActor(nom)
            : nom;

        if (
    acteur &&
    !acteursExclus.some(nom =>
        nom.toLowerCase() === acteur.toLowerCase()
    ) &&
    (typeof getActorCategory !== "function" ||
     getActorCategory(acteur) === "insurance")
) {
    acteursArticle.add(acteur);
}
    });

    acteursArticle.forEach(acteur => {
        concurrentsMap[acteur] = (concurrentsMap[acteur] || 0) + 1;
    });
});

const concurrentsTries = Object.entries(concurrentsMap)
    .sort((a, b) => b[1] - a[1]);

const concurrentsTop = concurrentsTries.slice(0, 5);
const autresConcurrents = concurrentsTries
    .slice(5)
    .reduce((total, item) => total + item[1], 0);

if (autresConcurrents > 0) {
    concurrentsTop.push(["Autres acteurs", autresConcurrents]);
}

const maxArticlesConcurrent = Math.max(
    1,
    ...concurrentsTop.map(c => c[1])
);

const articlesParConcurrent = concurrentsTop.map(([nom, nombre]) => [
    nom,
    Math.round(nombre / maxArticlesConcurrent * 100),
    String(nombre)
]);
// Répartition réelle des niveaux de priorité
const niveauxPriorite = [
    { label: "Critique", min: 5, max: 5 },
    { label: "Élevé", min: 4, max: 4 },
    { label: "Modéré", min: 3, max: 3 },
    { label: "Faible", min: 1, max: 2 }
];

const totalScores = articles.filter(a =>
    a.score !== "" && a.score !== null && a.score !== undefined
).length;

const repartitionPriorites = niveauxPriorite.map(niveau => {
    const nombre = articles.filter(a => {
        const score = Number(a.score);
        return Number.isFinite(score) &&
            score >= niveau.min &&
            score <= niveau.max;
    }).length;

    const pourcentage = totalScores
        ? Math.round(nombre / totalScores * 100)
        : 0;

    return [niveau.label, pourcentage];
});
// Comptage réel des opportunités et menaces
const nombreOpportunites = articles.filter(a =>
    String(a.opportunities || "").trim() !== ""
).length;

const nombreMenaces = articles.filter(a =>
    String(a.threats || "").trim() !== ""
).length;

const repartitionEnseignements = [
    ["Opportunités", 0, String(nombreOpportunites)],
    ["Menaces", 0, String(nombreMenaces)],
    ["Risques", 0, "À classifier"],
    ["Signaux à surveiller", 0, "À classifier"]
];


console.table(
    articles.map(a => ({
        Article: a.title,
        Score: a.score
    }))
);
 // Préparation des données du graphique mensuel
const today = new Date();

const monthlyData = Array.from({ length: 6 }, (_, i) => {
    const date = new Date(today.getFullYear(), today.getMonth() - 5 + i, 1);

    const count = articles.filter(a => {
        const time = articleTime(a);
        const articleDate = new Date(time);
        return time > 0 &&
            articleDate.getMonth() === date.getMonth() &&
            articleDate.getFullYear() === date.getFullYear();
    }).length;

    return {
        label: date.toLocaleDateString("fr-FR", { month: "short" }),
        count
    };
});

const monthlyMax = Math.max(4, ...monthlyData.map(m => m.count));
const monthlyScale = Math.ceil(monthlyMax / 3) * 3;
 return `${pageHeader("PILOTAGE DE LA VEILLE","Statistiques","Une vision consolidée de l’activité de veille et de ses enseignements stratégiques.")}
 <div class="stats-toolbar"><div><strong>Vue d’ensemble</strong><small>Données de démonstration · Novembre 2026</small></div><div class="stats-filters"><select id="statsPeriod"><option value="">Toute la période</option><option>30 derniers jours</option><option>90 derniers jours</option><option>Année 2026</option></select><select id="statsCountry"><option value="">Tous les pays</option><option>Côte d’Ivoire</option><option>Cameroun</option><option>Gabon</option><option>Bénin</option><option>Togo</option></select><select id="statsSubsidiary"><option value="">Toutes les filiales</option><option>NSIA Vie</option><option>NSIA Non Vie</option><option>NSIA Participations</option></select></div></div>
 <section class="kpi-grid stats-kpis"><article class="kpi-card kpi-blue"><div class="kpi-icon">▤</div><div class="kpi-data"><strong>${articles.length}</strong><span>Articles SharePoint</span><small>+18 % sur la période</small></div></article><article class="kpi-card kpi-gold"><div class="kpi-icon">☆</div><div class="kpi-data"><strong>${articles.filter(a=>a.priority).length}</strong><span>Articles prioritaires</span><small>24 % des articles</small></div></article><article class="kpi-card kpi-purple"><div class="kpi-icon">✧</div><div class="kpi-data"><strong>18</strong><span>Recommandations générées</span><small>À suivre par les filiales</small></div></article><article class="kpi-card kpi-green"><div class="kpi-icon">◎</div><div class="kpi-data"><strong>09</strong><span>Filiales / marchés couverts</span><small>Couverture de démonstration</small></div></article></section>
 <div class="stats-section-title"><div><h2>Activité de veille</h2><p>Suivi de la collecte et de la répartition des informations</p></div></div>
 <div class="stat-grid stats-grid-wide"><section class="stat-panel"><div class="panel-heading"><h3>Évolution mensuelle des articles collectés</h3><span class="panel-unit">Nombre d’articles</span></div><div class="monthly-chart">
    <div class="chart-y-labels">
        <span>${monthlyScale}</span>
        <span>${Math.round(monthlyScale * 2 / 3)}</span>
        <span>${Math.round(monthlyScale / 3)}</span>
        <span>0</span>
    </div>

    <div class="monthly-bars">
        ${monthlyData.map(m => `
            <div class="month-column">
                <div class="month-bar-wrap">
                    <i style="height:${m.count / monthlyScale * 100}%"
                       title="${m.count} articles"></i>
                </div>
                <span>${m.label}</span>
                <b>${m.count}</b>
            </div>
        `).join("")}
    </div>
</div></div>
</section>

<section class="stat-panel">
    <h3>Répartition des articles par type de veille</h3>
    <div class="bar-list">
        ${bars(repartitionFamilles)}
    </div>
    <p class="chart-footnote">
        Pourcentage indicatif de répartition des articles classifiés.
    </p>
</section>
</div><div class="stat-grid stats-grid-wide stats-gap"><section class="stat-panel"><h3>Articles par pays surveillé</h3>${mini(articlesParPays)}</section><section class="stat-panel"><h3>Articles par concurrent</h3>${mini(articlesParConcurrent)}</section></div>
 <div class="stats-section-title stats-section-spaced"><div><h2>Analyse stratégique</h2><p>Lecture des risques, opportunités et actions à engager</p></div></div>
 <div class="stat-grid stats-grid-wide"><section class="stat-panel"><h3>Répartition des niveaux de priorité</h3><div class="bar-list">${bars(repartitionPriorites)}</div><p class="chart-footnote">Répartition calculée à partir des scores réels des articles SharePoint.</p></section><section class="stat-panel"><h3>Nature des enseignements détectés</h3>${mini(repartitionEnseignements)}</section></div>
 <section class="stat-panel recommendations-panel"><div class="panel-heading"><div><h3>Recommandations stratégiques générées</h3><p>Suivi des actions proposées à partir des analyses d’articles</p></div><span class="recommendation-total">18 recommandations</span></div><div class="recommendation-status-grid"><div><strong>07</strong><span>À examiner</span></div><div><strong>08</strong><span>À mettre en œuvre</span></div><div><strong>03</strong><span>En cours de suivi</span></div></div><div class="recommendation-progress"><span style="width:17%"></span><span style="width:44%"></span><span style="width:39%"></span></div><div class="recommendation-legend"><span><i class="legend-grey"></i>À examiner</span><span><i class="legend-gold"></i>À mettre en œuvre</span><span><i class="legend-green"></i>En cours</span></div></section>
 <p class="demo-disclaimer">Les chiffres et répartitions présentés sont fictifs et servent uniquement à illustrer le futur tableau de bord. Ils seront remplacés par les données réelles issues de SharePoint et de l’agent INTELLIGENXIA.</p>`
}
function articleDetail(id){
 const a=articles.find(x=>String(x.id)===String(id));
 if(!a)return `<button class="back-link" id="backToNews">← Retour aux actualités</button><div class="empty-state">Article introuvable.</div>`;

const blocks = [
  ["Résumé de l’article", a.summary],
  ["Enseignements clés", a.analysis],
  ["Impacts sur la filiale", a.impacts],
  ["Opportunités pour la filiale", a.opportunities],
  ["Menaces pour la filiale", a.threats],
  ["Recommandations pour la filiale", a.recommendation]
];

 return `<button class="back-link" id="backToNews">← Retour aux actualités</button><div class="detail-top">${pageHeader("FICHE D’ANALYSE STRATÉGIQUE", "Analyse de l’article", "Informations et analyse enregistrées dans SharePoint.")}</div><section class="detail-article panel"><div class="article-meta"><span class="tag tag-blue">${escapeHtml(a.category||"Catégorie non renseignée")}</span>${a.subcategory?`<span class="tag tag-blue">${escapeHtml(a.subcategory)}</span>`:""}<span>${escapeHtml(collectedText(a))}</span>${a.priority?'<span class="tag tag-green">PRIORITAIRE</span>':''}</div><h2>${escapeHtml(a.title)}</h2><p>${escapeHtml(a.summary||"Résumé non renseigné.")}</p><div class="detail-meta-grid"><div><small>SOURCE</small><strong>${escapeHtml(a.source||"Non renseignée")}</strong></div><div><small>PAYS CONCERNÉ</small><strong>${escapeHtml(a.country||"Non renseigné")}</strong></div><div><small>CONCURRENT / ACTEUR</small><strong>${escapeHtml(a.competitor||"Non renseigné")}</strong></div><div><small>SCORE D’IMPORTANCE</small><strong>${escapeHtml(a.score||"Non renseigné")}</strong></div>${a.url?`<div><small>ARTICLE ORIGINAL</small><strong><a href="${escapeHtml(a.url)}" target="_blank" rel="noopener">Consulter la source ↗</a></strong></div>`:""}</div></section><div class="analysis-heading"><div><span class="section-symbol">✧</span><h2>Analyse INTELLIGENXIA</h2><p>Contenu enregistré dans la liste SharePoint</p></div></div><section class="analysis-grid">${blocks.map((x,i)=>`<article class="analysis-card"><div class="analysis-card-head"><span class="analysis-number">0${i+1}</span><h3>${x[0]}</h3></div><p>${formatAnalysisText(x[1])}</p></article>`).join("")}</section><div class="detail-actions"><button class="outline-button" id="backToNewsBottom">← Retour à la liste</button><button class="primary-button" id="printAnalysis">Imprimer l’analyse ↗</button></div>`;
 
function formatAnalysisText(value) {
  const text = escapeHtml(value || "Non renseigné dans la fiche SharePoint.");

  return text
    .replace(/\*\*(.+?)\*\*/g, "<strong>$1</strong>")
    .replace(/\n/g, "<br>");
}

}

async function loadArticlesFromSharePoint(silent = false) {
    if (articlesLoading || typeof window.fetchSharePointArticles !== "function" || !window.getCurrentUser?.()) return;

    articlesLoading = true;

    const previousFeaturedIndex = featuredIndex;

    if (!silent) articlesLoadError = "";

    try {
        
        const rows = await window.fetchSharePointArticles();

        articles = rows.map(item => {
            const f = item.fields || {};

            const date = f.Date_Publication
                ? new Date(f.Date_Publication).toLocaleDateString("fr-FR", {
                    day: "2-digit",
                    month: "short",
                    year: "numeric"
                })
                : "";

            return {
                id: String(item.id),
                title: f.Title || "(Sans titre)",
                summary: f.R_x00e9_sum_x00e9_ || "",
                source: f.Nom_Source || "",
                date,
                rawDate: f.Date_Publication || "",
                collectDate: f.Date_Collecte || "",
                createdAt: item.createdDateTime || "",
                family: f.Famille_Veille || "",
subcategory: f.AjouterCategorie || "",
category: f.AjouterCategorie || "",
                country: f.AjouterPays || "",
                competitor: f.Concurrent_Acteur || "",
                score: f.Score_Importance ?? "",
                priority: f.AjouterPrioritaire === true ||
                    String(f.AjouterPrioritaire).toLowerCase() === "true",
                analysis: f.Analyse_NSIA || "",
                impacts: f.Impacts_Filiale || "",
                opportunities: f.Opportunites_Filiale || "",
                threats: f.Menaces_Filiale || "",
                recommendation: f.Recommandation || "",
                url: safeExternalUrl(f.URL_Source_Texte || f.URL_Source),
                image: parseImageField(f.URL_Image)
            };
        });
                refreshArticleVotes();

    } catch (error) {
        articlesLoadError = error.message || String(error);
        console.error("Chargement SharePoint impossible", error);

    } finally {
        articlesLoading = false;

        const currentPage = window.currentPage || "Accueil";

        if (!silent || currentPage === "Accueil") {
            render(currentPage);

            if (silent && currentPage === "Accueil") {
                showFeaturedSlide(previousFeaturedIndex);
            }
        }
    }
}

window.loadArticlesFromSharePoint=loadArticlesFromSharePoint;

const renderers={"Accueil":home,"Actualités":()=>listing(false),"Actualités prioritaires":()=>listing(true),"Types de veille":typePage,"INTELLIGENXIA":assistant,"Concurrents":competitorPage,"Statistiques":stats,"Analyse documentaire":documentAnalysisPage};

function openCompetitor(name) {
    window.currentCompetitorName = name;

    content.innerHTML = competitorDetail(name);

    document.querySelectorAll(".nav-link").forEach(b =>
        b.classList.toggle("active", b.dataset.page === "Concurrents")
    );

    wireCompetitorDetail();

    window.scrollTo({
        top: 0,
        behavior: "smooth"
    });
}

function wireCompetitorDetail(){document.getElementById("backToCompetitors")?.addEventListener("click",()=>render("Concurrents"));document.querySelectorAll("[data-open-article]").forEach(b=>b.addEventListener("click",()=>openArticle(b.dataset.openArticle)));}
function openArticle(id){
    content.innerHTML = articleDetail(id);
    const fromType = window.articleOrigin?.type;
    document.querySelectorAll(".nav-link").forEach(b => b.classList.toggle("active", b.dataset.page === (fromType ? "Types de veille" : "Actualités")));
    if (fromType) document.querySelectorAll("#backToNews,#backToNewsBottom").forEach(b => b.textContent = "← Retour à la " + fromType.toLowerCase());
    wireDetail();
    window.scrollTo({ top: 0, behavior: "smooth" });
}
function wireDetail(){
    const origin = window.articleOrigin;
    const back = () => { window.articleOrigin = null; origin?.type ? openType(origin.type, true) : render("Actualités"); };
    document.getElementById("backToNews")?.addEventListener("click", back);
    document.getElementById("backToNewsBottom")?.addEventListener("click", back);
    document.getElementById("printAnalysis")?.addEventListener("click", () => window.print());
}
function wirePage(page){
    if (page === "Accueil") setFeaturedImage(featuredArticles[featuredIndex]);
    if (page === "Types de veille") wireTypeCards();
    if (page === "Accueil") updateVisitCounters();
    // Carrousel des actualités prioritaires
if (page === "Accueil") {

    const track = document.getElementById("priorityCarouselTrack");

    if (track) {
        const cards = [...track.querySelectorAll(".news-card")];
        const dotsContainer = document.getElementById("priorityDots");

        let currentIndex = 0;
        let carouselTimer = null;

        if (cards.length > 1) {

            dotsContainer.innerHTML = cards.map((_, i) => `
                <button class="news-carousel-dot ${i === 0 ? "active" : ""}"
                    data-index="${i}"
                    aria-label="Afficher l'actualité ${i + 1}">
                </button>
            `).join("");

            const dots = [...dotsContainer.querySelectorAll(".news-carousel-dot")];

            function showCard(index) {
                currentIndex = (index + cards.length) % cards.length;

                cards.forEach((card, i) => {
                    card.classList.toggle("active", i === currentIndex);
                });

                dots.forEach((dot, i) => {
                    dot.classList.toggle("active", i === currentIndex);
                });
            }

            document.getElementById("priorityNext")
                ?.addEventListener("click", () => showCard(currentIndex + 1));

            document.getElementById("priorityPrev")
                ?.addEventListener("click", () => showCard(currentIndex - 1));

            dots.forEach(dot => {
                dot.addEventListener("click", () => {
                    showCard(Number(dot.dataset.index));
                });
            });

            carouselTimer = setInterval(() => {
                showCard(currentIndex + 1);
            }, 5000);

            window.priorityCarouselTimer = carouselTimer;
        }
    }
}
        if (page === "Accueil" && featuredArticles.length > 1) {

        const next = () => showFeaturedSlide(featuredIndex + 1);
        const prev = () => showFeaturedSlide(featuredIndex - 1);

        document.getElementById("featuredNext")
            ?.addEventListener("click", next);

        document.getElementById("featuredPrev")
            ?.addEventListener("click", prev);

        document.querySelectorAll(".featured-dot").forEach(dot => {
            dot.addEventListener("click", () => {
                showFeaturedSlide(Number(dot.dataset.slide));
            });
        });

        featuredCarouselTimer = setInterval(next, 5000);
    }
 document.querySelectorAll("[data-go]").forEach(b => {
    b.addEventListener("click", () => {
        const page = b.dataset.go;
        console.log("Rubrique cliquée :", page);

        if (page === "INTELLIGENXIA") {
            window.open(INTELLIGENXIA_URL, "_blank", "noopener,noreferrer");
            return;
        }

        render(page);
    });
});
 document.querySelectorAll("[data-open-article]").forEach(b=>b.addEventListener("click",()=>{const a=articles.find(x=>x.id===b.dataset.openArticle);if(a)openArticle(a.id)}));
 const search=document.getElementById("homeSearch");if(search)search.addEventListener("input",()=>{const q=search.value.toLowerCase();document.querySelectorAll(".news-card").forEach(c=>c.hidden=!c.innerText.toLowerCase().includes(q))});
 const filter=document.getElementById("categoryFilter");if(filter)filter.addEventListener("change",()=>{document.querySelectorAll(".article-row").forEach(row=>row.hidden=!!filter.value&&!row.innerText.includes(filter.value))});
 const sortSelect = document.getElementById("listingSort");
 if (sortSelect) {
     sortSelect.value = listingSort; // le menu affiche toujours le tri appliqué
     sortSelect.addEventListener("change", () => {
         listingSort = sortSelect.value;
         const category = document.getElementById("categoryFilter")?.value || "";
         render(window.currentPage);
         const f = document.getElementById("categoryFilter");
         if (f && category) { f.value = category; f.dispatchEvent(new Event("change")); }
     });
 }
 document.querySelectorAll(".prompt-chip").forEach(b=>b.addEventListener("click",()=>{document.getElementById("chatInput").value=b.textContent}));
 const form=document.getElementById("chatForm");if(form)form.addEventListener("submit",e=>{e.preventDefault();const input=document.getElementById("chatInput");if(!input.value.trim())return;document.getElementById("chatMessages").innerHTML+=`<div class="bubble user-bubble" style="margin:14px 0 0 auto;background:#fff8e8;border-color:#f1dfb5">${escapeHtml(input.value)}</div><p class="chat-hint">Cette démonstration n'est pas encore reliée à l'agent IA. Son intégration sera faite dans une prochaine étape.</p>`;input.value=""});
 
document.querySelectorAll("[data-competitor-name]").forEach(card => {
    const go = () => openCompetitor(card.dataset.competitorName);

    card.addEventListener("click", go);

    card.addEventListener("keydown", e => {
        if (e.key === "Enter" || e.key === " ") {
            e.preventDefault();
            go();
        }
    });
});

 const add=document.getElementById("addCompetitor");if(add)add.addEventListener("click",()=>showToast("Le formulaire d'ajout de concurrent sera ajouté ensuite."));
 const back=document.getElementById("backToCompetitors");if(back)back.addEventListener("click",()=>render("Concurrents"));
 const refreshCompetitor=()=>{if(window.currentCompetitorIndex!==undefined){const f={q:document.getElementById("competitorSearch")?.value||"",category:document.getElementById("competitorCategory")?.value||"",priority:document.getElementById("competitorPriority")?.value||""};content.innerHTML=competitorDetail(window.currentCompetitorIndex,f);wireCompetitorDetail()}};
 ["competitorSearch","competitorCategory","competitorPriority"].forEach(id=>{const el=document.getElementById(id);if(el)el.addEventListener(id==="competitorSearch"?"input":"change",refreshCompetitor)});

 if (page === "Analyse documentaire") wireDocumentPage();
}
function escapeHtml(s){return String(s ?? "").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]))}
document.querySelectorAll(".nav-link").forEach(b => {
    b.addEventListener("click", () => {
        const page = b.dataset.page;

        if (page === "INTELLIGENXIA") {
            window.open(INTELLIGENXIA_URL, "_blank", "noopener,noreferrer");
            return;
        }

        render(page);
    });
});
document.getElementById("mobileMenu").addEventListener("click",()=>document.getElementById("sidebar").classList.toggle("open"));
function render(page = "Accueil") {

    if (featuredCarouselTimer) {
        clearInterval(featuredCarouselTimer);
        featuredCarouselTimer = null;
    }

    window.currentPage = page;

    content.innerHTML = renderers[page]();

    document.querySelectorAll(".nav-link").forEach(b =>
        b.classList.toggle(
            "active",
            b.dataset.page === page ||
            (page === "Détail de l’article" && b.dataset.page === "Actualités")
        )
    );

    document.getElementById("sidebar").classList.remove("open");

    wirePage(page);

    const date = document.getElementById("currentDate");

    if (date) {
        date.textContent = new Intl.DateTimeFormat("fr-FR", {
            weekday: "short",
            day: "2-digit",
            month: "short",
            year: "numeric"
        }).format(new Date());
    }
}
// Actualisation automatique SharePoint toutes les 30 secondes
setInterval(() => {
    if (document.visibilityState === "visible") {
        loadArticlesFromSharePoint(true);
    }
}, 300000);
// Actualisation automatique des articles SharePoint toutes les 5 minutes

/* ---------- Liens directs : /#actualites, /#actualites-prioritaires ----------
   Ouvrent la page demandée, triée par date de collecte. Seules ces valeurs
   exactes sont reconnues : un fragment d'authentification (#code=…, #state=…,
   #error=…) est ignoré et l'URL n'est jamais modifiée ici. Après la connexion
   Microsoft, MSAL revient sur l'adresse d'origine, fragment compris. */
const HASH_ROUTES = {
    "actualites": "Actualités",
    "actualites-prioritaires": "Actualités prioritaires"
};

function pageFromHash() {
    const hash = String(window.location?.hash || "").replace(/^#\/?/, "").toLowerCase();
    return Object.hasOwn(HASH_ROUTES, hash) ? HASH_ROUTES[hash] : null;
}

function openPageFromHash() {
    const page = pageFromHash();
    if (!page) return false;
    listingSort = "collecte";
    render(page);
    return true;
}

window.addEventListener?.("hashchange", openPageFromHash);

// Affichage initial du portail
if (!openPageFromHash()) render("Accueil");

/* =====================================================================
   AFFICHAGE DES VISITES — js/app.js (tout en bas du fichier)
   REMPLACE l'ancien bloc, depuis
       async function updateVisitCounters() {
   jusqu'aux lignes
       // Chargement des statistiques de fréquentation
       updateVisitCounters();      (incluses)
   ===================================================================== */

let visitStatsCache = null;
let visitStatsLoadedAt = 0;

async function updateVisitCounters() {
    const show = stats => {
        const visitors = document.getElementById("visiteurs-uniques");
        const visits = document.getElementById("total-visites");
        if (visitors) visitors.textContent = stats.visiteursUniques;
        if (visits) visits.textContent = stats.totalVisites;
    };

    // Affichage immédiat des derniers chiffres connus (évite le retour à « — »)
    if (visitStatsCache) show(visitStatsCache);

    if (typeof window.getVisitStats !== "function" || !window.getCurrentUser?.()) return;

    // Relecture dans SharePoint au plus une fois par minute
    if (Date.now() - visitStatsLoadedAt < 60 * 1000) return;
    visitStatsLoadedAt = Date.now();

    try {
        visitStatsCache = await window.getVisitStats();
        show(visitStatsCache);
    } catch (error) {
        visitStatsLoadedAt = 0;
        console.error("Chargement des statistiques de visites impossible :", error);
    }
}

window.updateVisitCounters = updateVisitCounters;
/* ================= FIN DU BLOC VISITES (app.js) ================= */
// Chargement des statistiques de fréquentation

function safeExternalUrl(value) {
    try { const url = new URL(value); return ['https:', 'http:'].includes(url.protocol) ? url.href : ''; } catch { return ''; }
}
