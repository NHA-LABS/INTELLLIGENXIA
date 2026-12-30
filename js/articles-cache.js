// Chargement des articles SharePoint avec cache local (IndexedDB) et
// synchronisation incrémentale (Microsoft Graph delta).
//
// - Visite suivante : les articles en cache sont renvoyés immédiatement,
//   puis seules les modifications sont demandées à SharePoint.
// - Première visite : les 100 articles les plus récemment collectés d'abord
//   (tri SharePoint sur Date_Collecte), puis la liste complète en arrière-plan.
//   Si ce tri est refusé, la liste complète est chargée directement.

const FIELDS = [
  'Title', 'R_x00e9_sum_x00e9_', 'Nom_Source', 'Date_Publication', 'Date_Collecte',
  'Famille_Veille', 'AjouterCategorie', 'AjouterPays', 'Concurrent_Acteur',
  'Score_Importance', 'AjouterPrioritaire', 'Analyse_NSIA', 'Impacts_Filiale',
  'Opportunites_Filiale', 'Menaces_Filiale', 'Recommandation',
  'URL_Source_Texte', 'URL_Source', 'URL_Image',
].join(',');

const DB_NAME = 'intelligenxia';
const STORE = 'articles';

function withStore(mode, action) {
  return new Promise((resolve, reject) => {
    const open = indexedDB.open(DB_NAME, 1);
    open.onupgradeneeded = () => open.result.createObjectStore(STORE);
    open.onerror = () => reject(open.error);
    open.onsuccess = () => {
      const db = open.result;
      const tx = db.transaction(STORE, mode);
      const request = action(tx.objectStore(STORE));
      tx.oncomplete = () => { db.close(); resolve(request.result); };
      tx.onerror = tx.onabort = () => { db.close(); reject(tx.error); };
    };
  });
}

// À appeler à la déconnexion, pour ne rien laisser sur un poste partagé.
export async function clearArticlesCache() {
  await withStore('readwrite', (store) => store.clear());
}

export function createArticlesLoader({
  siteId,
  listId,
  getAccountId, // () => identifiant du compte connecté, ou null
  getToken,     // async () => jeton d'accès Graph
  onUpdate,     // appelé quand de nouvelles données sont prêtes
  syncEveryMs = 5 * 60 * 1000,
}) {
  const base = `https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${listId}/items`;
  const expand = `$expand=fields($select=${FIELDS})`;

  let accountId = null;
  let items = null;      // Map id -> article (liste complète)
  let preview = null;    // articles récents, première visite seulement
  let deltaLink = null;
  let lastSync = 0;
  let running = null;

  async function get(url) {
    const response = await fetch(url, {
      headers: { Authorization: `Bearer ${await getToken()}`, Accept: 'application/json' },
    });
    if (!response.ok) {
      const error = new Error(
        `Lecture SharePoint impossible (${response.status}). ${(await response.text()).slice(0, 500)}`,
      );
      error.status = response.status;
      throw error;
    }
    return response.json();
  }

  async function readAll(url, target) {
    let link = null;
    while (url) {
      const page = await get(url);
      for (const item of page.value || []) {
        if (item.deleted) target.delete(String(item.id));
        else if (!item.fields) throw new Error('Réponse SharePoint sans le contenu des articles.');
        else target.set(String(item.id), item);
      }
      link = page['@odata.deltaLink'] || link;
      url = page['@odata.nextLink'] || null;
    }
    return link;
  }

  async function fullRead() {
    let next = new Map();
    try {
      return { next, link: await readAll(`${base}/delta?${expand}&$top=200`, next) };
    } catch (error) {
      if (error.status === 401 || error.status === 403) throw error;
      // Repli : lecture classique, sans synchronisation incrémentale.
      console.warn('Lecture delta impossible, lecture classique', error);
      next = new Map();
      await readAll(`${base}?${expand}&$top=200`, next);
      return { next, link: null };
    }
  }

  async function sync(id) {
    let next;
    let link;
    if (items && deltaLink) {
      next = new Map(items);
      try {
        link = await readAll(deltaLink, next);
      } catch (error) {
        if (error.status !== 410) throw error;
        ({ next, link } = await fullRead()); // lien expiré : on repart de zéro
      }
    } else {
      ({ next, link } = await fullRead());
    }
    if (getAccountId() !== id) return; // compte changé ou déconnecté entre-temps
    items = next;
    deltaLink = link;
    preview = null;
    lastSync = Date.now();
    try {
      await withStore('readwrite', (store) =>
        store.put({ items: [...next.values()], deltaLink: link, lastSync }, id));
    } catch (error) {
      console.warn('Cache des articles non enregistré', error);
    }
  }

  function startSync(id) {
    if (!running) running = sync(id).finally(() => { running = null; });
    return running;
  }

  function syncInBackground(id) {
    if (running) return;
    startSync(id).then(
      () => onUpdate?.(),
      (error) => {
        lastSync = Date.now(); // nouvel essai au prochain intervalle
        console.warn('Synchronisation SharePoint échouée', error);
      },
    );
  }

  return async function fetchArticles() {
    const id = getAccountId();
    if (!id) throw new Error('Connectez-vous avec votre compte Microsoft NSIA.');
    if (id !== accountId) {
      accountId = id;
      items = preview = deltaLink = running = null;
      lastSync = 0;
    }

    if (!items) {
      try {
        const saved = await withStore('readonly', (store) => store.get(id));
        if (saved) {
          items = new Map(saved.items.map((item) => [String(item.id), item]));
          deltaLink = saved.deltaLink;
          lastSync = saved.lastSync;
        }
      } catch (error) {
        console.warn('Cache des articles illisible', error);
      }
    }

    if (items) {
      if (Date.now() - lastSync > syncEveryMs) syncInBackground(id);
      return [...items.values()];
    }

    // Aperçu : les 100 derniers articles COLLECTÉS, triés par SharePoint.
    // La liste complète (toutes les pages) est ensuite lue en arrière-plan.
    // Repli : si SharePoint refuse ce tri (liste au-delà de 5 000 éléments
    // sans index sur Date_Collecte), chargement complet puis tri dans le
    // navigateur (compareByCollectDesc dans app.js).
    if (!preview) {
      try {
        const page = await get(`${base}?${expand}&$orderby=fields/Date_Collecte desc&$top=100`);
        if (page.value?.length) preview = page.value;
      } catch (error) {
        if (error.status === 401 || error.status === 403) throw error;
        console.warn('Tri SharePoint par Date_Collecte refusé : chargement complet de la liste.', error);
      }
    }
    if (preview) {
      if (Date.now() - lastSync > syncEveryMs) syncInBackground(id);
      return preview;
    }

    await startSync(id);
    return [...items.values()];
  };
}