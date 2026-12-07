/**
 * Einmal-Helfer: Neuigkeiten-Beitrag 2026-12-07 an public/release-notes.json voranstellen.
 */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const filePath = path.join(root, 'public', 'release-notes.json');
const notes = JSON.parse(fs.readFileSync(filePath, 'utf8'));

const entry = {
  id: 'rn_release_2026-12-07',
  at: '2026-12-07T20:00:00.000Z',
  title: 'Neue Stammdaten-Tabellen, Dual-Ansicht und klareres IT-Setup',
  kind: 'feature',
  source: 'manual',
  audience: 'all',
  bodyHtml: [
    '<p>Dieses Release dreht sich um die <strong>Schul-IT</strong>: Stammdaten lassen sich endlich wie echte Listen bedienen, Setup und Navigation sind ruhiger, und die Schule kommt schneller von „Daten vorbereiten“ zu „Tools nutzen“.</p>',
    '<p><strong>Was sich für die Schul-IT geändert hat</strong></p>',
    '<ul>',
    '<li><strong>Einheitliche Daten-Tabellen:</strong> In Stammdaten und vielen IT-Werkzeugen lassen sich Spalten ziehen (Doppelklick = Auto-Fit), per Spaltenkopf sortieren und Zeilen per Doppelklick öffnen. Hover und Lesbarkeit sind ruhiger – ohne dass jedes Tool eine eigene Tabellenlogik braucht.</li>',
    '<li><strong>Lehrer- und Schülerlisten neu:</strong> Die zentralen Personenregister wirken wie Arbeitslisten: filtern, sortieren, Details öffnen. Entra-Zuordnung und Pflege bleiben dort, wo die IT sie erwartet.</li>',
    '<li><strong>Dual-Ansicht (Tabelle | Struktur):</strong> Bereiche wie Verwaltung, Schulleitung, Klassen und Vertretung können zwischen Liste und Struktur wechseln – inklusive Drawer für Details, ohne die Seite zu verlassen.</li>',
    '<li><strong>Eltern im Stammdaten-Register:</strong> Erziehungsberechtigte sind als eigener Bereich angebunden und passen zum restlichen Personenpfad.</li>',
    '<li><strong>Unterrichtsteams im Register:</strong> Belegung und Unterrichtsteams rücken näher an Klassen und Lehrer – weniger Hin- und Herspringen zwischen Katalogen.</li>',
    '<li><strong>Klareres Stammdaten-Menü:</strong> Register zuerst (Schulprofil, Personen, Unterricht, Vertretung), Import und Blaupause nachrangig unter „Mehr…“. Die IT sieht schneller, was Alltagspflege ist und was Einrichtungsarbeit.</li>',
    '<li><strong>SharePoint-Sync und Import robuster:</strong> Stammdaten-Abgleich, Pull/Apply und Auto-Sync sind gehärtet – damit Intranet-Listen und lokale Register besser zusammenbleiben.</li>',
    '<li><strong>Setup und Consent verständlicher:</strong> Org-Consent, Blaupause und Tool-Setup erklären klarer, was noch fehlt. Global Admins kommen mit weniger Entra-Klickerei durch die Freigabe.</li>',
    '<li><strong>Personen-Detail-Drawer:</strong> Aus Tabellen heraus öffnet sich ein ruhiger Detailbereich – statt dauernd die ganze Seite zu wechseln.</li>',
    '<li><strong>Geführte Touren:</strong> Erste Schritte für IT und Lehrkräfte sind klarer getrennt und lassen sich überspringen, ohne den Arbeitsfluss zu blockieren.</li>',
    '</ul>',
    '<p><strong>Was das für den Schulalltag bedeutet</strong></p>',
    '<ul>',
    '<li>Lehrkräfte merken vor allem: Stammdaten und Gruppen stimmen zuverlässiger, weil die IT sie schneller pflegen kann.</li>',
    '<li>Direktion und Verwaltung finden Struktur und Personen ohne Experten-Umwege.</li>',
    '<li>Neue Schulen starten mit einem schlankeren Setup-Pfad: Profil → Personen/Klassen → Sync → Tool-Freigabe.</li>',
    '</ul>',
    '<p><strong>Bilder in diesem Beitrag</strong></p>',
    '<p>Die Screenshots zeigen die IT-Werkstatt, Schulprofil, Lehrer- und Schüler-Tabelle, Klassen sowie Verwaltung/Organigramm. Eigene Screenshots mit Schuldaten können Sie jederzeit ergänzen.</p>',
    '<p>Neuigkeiten lesen Sie in der App unter <a href="https://app.ms365.schule/neuigkeiten.html">Neuigkeiten</a> und öffentlich unter <a href="https://ms365.schule/neuigkeiten.html">ms365.schule/neuigkeiten</a>.</p>'
  ].join(''),
  images: [
    { src: 'release-notes/it-werkstatt.png', alt: 'IT-Werkstatt und Navigation' },
    { src: 'release-notes/it-schulprofil.png', alt: 'Stammdaten Schulprofil' },
    { src: 'release-notes/it-lehrer-tabelle.png', alt: 'Lehrer-Tabelle mit sortierbaren Spalten' },
    { src: 'release-notes/it-schueler-tabelle.png', alt: 'Schüler-Tabelle' },
    { src: 'release-notes/it-klassen.png', alt: 'Klassen-Register' },
    { src: 'release-notes/it-verwaltung.png', alt: 'Verwaltung Dual-Ansicht' },
    { src: 'release-notes/it-organigramm.png', alt: 'Schul-Organigramm' }
  ]
};

const withoutDup = notes.filter((n) => n && n.id !== entry.id);
withoutDup.unshift(entry);
fs.writeFileSync(filePath, JSON.stringify(withoutDup, null, 2) + '\n');
console.log('wrote', entry.id, '→', path.relative(root, filePath));
