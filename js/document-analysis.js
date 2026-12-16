/* =====================================================================
   ANALYSE DOCUMENTAIRE PAR ZURI — js/document-analysis.js
   ---------------------------------------------------------------------
   1. Lit le texte du document dans le navigateur :
        - PDF        → pdfjs-dist (et reconnaissance de caractères si le PDF est scanné)
        - Word .docx → mammoth
        - Images     → tesseract.js (reconnaissance de caractères en français)
   2. Envoie ce texte à ZURI (window.askIntelligenxia, défini dans copilot.js)
      avec une consigne d'analyse.
   Les bibliothèques ne sont chargées qu'au moment de l'analyse.
   ===================================================================== */

const MAX_CHARACTERS = 15000; // longueur maximale du texte envoyé à ZURI
const MAX_SCANNED_PAGES = 5;  // pages lues par reconnaissance de caractères dans un PDF scanné

function userError(message) {
    return Object.assign(new Error(message), { userMessage: message });
}

function report(message) {
    const el = document.querySelector("#docResultBody .doc-loading");
    if (el) el.textContent = message;
}

function cleanText(text) {
    return String(text || "")
        .replace(/[ \t]+/g, " ")
        .replace(/\n{3,}/g, "\n\n")
        .trim();
}

/* ---------- Reconnaissance de caractères (images, PDF scannés) ---------- */
async function recognizeImages(images) {
    const { createWorker } = await import("tesseract.js");
    const worker = await createWorker("fra");
    try {
        const parts = [];
        for (let i = 0; i < images.length; i++) {
            report(images.length > 1
                ? `Lecture du texte de la page ${i + 1} sur ${images.length}…`
                : "Lecture du texte de l’image…");
            const { data } = await worker.recognize(images[i]);
            parts.push(data.text);
        }
        return parts.join("\n\n");
    } finally {
        await worker.terminate();
    }
}

/* ---------- PDF ---------- */
async function readPdf(file) {
    report("Lecture du PDF…");
    const pdfjs = await import("pdfjs-dist");
    const workerUrl = (await import("pdfjs-dist/build/pdf.worker.min.mjs?url")).default;
    pdfjs.GlobalWorkerOptions.workerSrc = workerUrl;

    const pdf = await pdfjs.getDocument({ data: await file.arrayBuffer() }).promise;
    const pages = [];
    for (let n = 1; n <= pdf.numPages; n++) {
        const page = await pdf.getPage(n);
        const content = await page.getTextContent();
        pages.push(content.items.map(item => item.str + (item.hasEOL ? "\n" : " ")).join(""));
        if (pages.join("").length > MAX_CHARACTERS * 1.5) break;
    }

    let text = cleanText(pages.join("\n\n"));
    if (text.length >= 100) return text;

    // PDF scanné : on photographie les premières pages puis on lit leur texte
    const count = Math.min(pdf.numPages, MAX_SCANNED_PAGES);
    const images = [];
    for (let n = 1; n <= count; n++) {
        const page = await pdf.getPage(n);
        const viewport = page.getViewport({ scale: 2 });
        const canvas = document.createElement("canvas");
        canvas.width = viewport.width;
        canvas.height = viewport.height;
        await page.render({ canvas, canvasContext: canvas.getContext("2d"), viewport }).promise;
        images.push(canvas);
    }
    return cleanText(await recognizeImages(images));
}

/* ---------- Word ---------- */
async function readDocx(file) {
    report("Lecture du document Word…");
    const module = await import("mammoth");
    const mammoth = module.default || module;
    const result = await mammoth.extractRawText({ arrayBuffer: await file.arrayBuffer() });
    return cleanText(result.value);
}

/* ---------- Lecture selon le format ---------- */
async function extractText(file) {
    const ext = (file.name.split(".").pop() || "").toLowerCase();
    if (ext === "pdf") return readPdf(file);
    if (ext === "docx") return readDocx(file);
    if (ext === "doc") {
        throw userError("Les anciens fichiers Word (.doc) ne peuvent pas être lus. Ouvrez-le dans Word, enregistrez-le au format .docx ou PDF, puis déposez-le à nouveau.");
    }
    if (["png", "jpg", "jpeg", "webp"].includes(ext)) return cleanText(await recognizeImages([file]));
    throw userError("Ce format ne peut pas être analysé.");
}

function buildPrompt(fileName, text) {
    const truncated = text.length > MAX_CHARACTERS;
    const body = truncated ? text.slice(0, MAX_CHARACTERS) : text;
    return [
        "Tu es ZURI, l’assistant de veille stratégique du Groupe NSIA (assurance).",
        `Analyse le document « ${fileName} » dont le texte figure ci-dessous${truncated ? " (seul le début du document est fourni)" : ""}.`,
        "Réponds en français, en t’appuyant uniquement sur ce texte, avec ces quatre parties titrées en gras :",
        "**Résumé** (5 lignes maximum), **Points clés**, **Enjeux pour le Groupe NSIA et ses filiales**, **Recommandations**.",
        "",
        "--- DÉBUT DU DOCUMENT ---",
        body,
        "--- FIN DU DOCUMENT ---"
    ].join("\n");
}

/* ---------- Point d'entrée utilisé par la page « Remontée documentaire » ---------- */
window.analyzeDocumentWithAgent = async function (file) {
    if (typeof window.askIntelligenxia !== "function") {
        throw userError("ZURI n’est pas chargé sur la plateforme. Vérifiez que js/main.js contient la ligne import \"./copilot.js\";");
    }

    let text;
    try {
        text = await extractText(file);
    } catch (error) {
        if (error.userMessage) throw error;
        console.error("Lecture du document impossible :", error);
        throw userError("Le texte de ce document n’a pas pu être lu. Vérifiez qu’il n’est pas protégé par un mot de passe, puis réessayez.");
    }

    if (!text || text.length < 30) {
        throw userError("Aucun texte lisible n’a été trouvé dans ce document. Pour une photo, vérifiez qu’elle est nette et bien éclairée.");
    }

    report("ZURI analyse le document…");
    try {
        const answers = await window.askIntelligenxia(buildPrompt(file.name, text));
        const result = (answers || []).join("\n\n").trim();
        if (!result) throw new Error("Réponse vide");
        return result;
    } catch (error) {
        console.error("Analyse ZURI impossible :", error);
        throw userError("ZURI n’a pas pu répondre. Réessayez dans quelques instants ; si le problème persiste, consultez la console (F12).");
    }
};