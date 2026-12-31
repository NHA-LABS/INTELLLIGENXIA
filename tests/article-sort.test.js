import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

// Charge les fonctions de tri de js/app.js sans démarrer l'interface.
function loadSortHelpers() {
    const source = readFileSync(new URL('../js/app.js', import.meta.url), 'utf8');
    const start = source.indexOf('function validTime(');
    const end = source.indexOf('function getLatestFeaturedArticles', start);
    assert.ok(start > 0 && end > start, 'fonctions de tri introuvables dans app.js');
    const context = vm.createContext({ Date, Number, String });
    vm.runInContext(source.slice(start, end), context);
    return context;
}

const { compareByCollectDesc, compareByPublicationDesc, collectedText, articleTime } = loadSortHelpers();
const order = list => [...list].sort(compareByCollectDesc).map(a => a.id);

test('un article publié le 27 mais collecté le 30 passe en tête', () => {
    const list = [
        { id: '1', rawDate: '2026-12-29', collectDate: '2026-12-29T08:00:00Z' },
        { id: '2', rawDate: '2026-12-27', collectDate: '2026-12-30T08:00:00Z' },
    ];
    assert.deepEqual(order(list), ['2', '1']);
});

test('priorité : collecte, puis ajout SharePoint, puis publication', () => {
    const list = [
        { id: '1', rawDate: '2026-12-31' },                                   // publication seule
        { id: '2', createdAt: '2026-12-30T10:00:00Z', rawDate: '2020-01-01' }, // ajout SharePoint
        { id: '3', collectDate: '2026-12-29', createdAt: '2027-01-05' },       // collecte prioritaire
    ];
    assert.deepEqual(order(list), ['1', '2', '3']);
    assert.equal(articleTime(list[2]), new Date('2026-12-29').getTime());
});

test('dates vides ou invalides : on passe à la suivante, sans date en dernier', () => {
    const list = [
        { id: '1', collectDate: '', createdAt: 'pas une date', rawDate: '' },
        { id: '2', collectDate: 'invalide', createdAt: '2026-12-01' },
        { id: '3', collectDate: '2026-12-15' },
    ];
    assert.deepEqual(order(list), ['3', '2', '1']);
});

test('à égalité, id décroissant (numérique)', () => {
    const list = [
        { id: '9', collectDate: '2026-12-30' },
        { id: '5700', collectDate: '2026-12-30' },
        { id: '10', collectDate: '2026-12-30' },
    ];
    assert.deepEqual(order(list), ['5700', '10', '9']);
});

test('même jour de collecte : createdAt décroissant, puis id décroissant', () => {
    const list = [
        { id: '50', collectDate: '2026-12-30T00:00:00Z', createdAt: '2026-12-30T08:00:00Z' },
        { id: '40', collectDate: '2026-12-30T00:00:00Z', createdAt: '2026-12-30T17:30:00Z' },
        { id: '60', collectDate: '2026-12-30T00:00:00Z', createdAt: '2026-12-30T08:00:00Z' },
        { id: '99', collectDate: '2026-12-29T00:00:00Z', createdAt: '2026-12-31T09:00:00Z' },
    ];
    assert.deepEqual(order(list), ['40', '60', '50', '99']);
});

test('Date_Collecte comparée au jour près, même si une heure est présente', () => {
    const list = [
        { id: '1', collectDate: '2026-12-30T12:00:00', createdAt: '2026-12-30T07:00:00Z' },
        { id: '2', collectDate: '2026-12-30T00:00:00', createdAt: '2026-12-30T09:00:00Z' },
    ];
    assert.deepEqual(order(list), ['2', '1']);
});

test('libellé « Collecté le 30 déc. 2026 » (fuseau Africa/Abidjan)', () => {
    assert.equal(collectedText({ collectDate: '2026-12-30T10:00:00Z' }), 'Collecté le 30 déc. 2026');
    assert.equal(collectedText({ collectDate: '2026-12-30T23:30:00Z' }), 'Collecté le 30 déc. 2026');
    assert.equal(collectedText({ collectDate: '2027-01-01' }), 'Collecté le 1 janv. 2027');
    // Sans Date_Collecte : date d'ajout SharePoint (même date que le tri)
    assert.equal(collectedText({ createdAt: '2026-12-29T08:00:00Z' }), 'Collecté le 29 déc. 2026');
});

test('date de collecte absente ou invalide : jamais la date de publication', () => {
    const missing = 'Date de collecte indisponible';
    assert.equal(collectedText({ collectDate: '', createdAt: '', rawDate: '2026-12-27' }), missing);
    assert.equal(collectedText({ collectDate: 'invalide', rawDate: '2026-12-27' }), missing);
    assert.equal(collectedText(undefined), missing);
});

test('tri « Plus récemment publiés » : Date_Publication, sinon Date_Collecte', () => {
    const list = [
        { id: '1', rawDate: '2026-12-27', collectDate: '2026-12-30' },
        { id: '2', rawDate: '2026-12-29', collectDate: '2026-12-29' },
        { id: '3', collectDate: '2026-12-28' },
    ];
    assert.deepEqual([...list].sort(compareByPublicationDesc).map(a => a.id), ['2', '3', '1']);
});
