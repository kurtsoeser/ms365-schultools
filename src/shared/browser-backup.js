/**
 * Vollständiges lokales Browser-Backup (localStorage + wiederherstellbare
 * sessionStorage-Daten der App).
 * Zum Übertragen zwischen Browsern/PCs. Microsoft-Anmeldung (MSAL) bleibt
 * bewusst außen vor – im Zielbrowser erneut anmelden.
 *
 * Key-Inventar: src/shared/storage-register.js (window.ms365StorageRegister).
 * Dieses Script muss nach storage-register.js geladen werden.
 */
(function () {
    'use strict';

    const KIND = 'ms365-browser-backup-v1';
    const VERSION = 7;

    const reg = typeof window !== 'undefined' ? window.ms365StorageRegister : null;
    if (!reg) {
        console.error(
            '[ms365] storage-register.js fehlt – bitte vor browser-backup.js laden. ' +
                'Inventar/Backup-Kategorien sind sonst leer.'
        );
    }

    const SESSION_SKIP_KEYS = (reg && reg.SESSION_SKIP_KEYS) || {};
    const INDEXED_DB_CATALOG = (reg && reg.INDEXED_DB_CATALOG) || [];
    const FINGERPRINT_SKIP_KEYS = (reg && reg.FINGERPRINT_SKIP_KEYS) || {};
    /** Bekannte Schlüssel – Inventar. Export sweep’t weiter alle ms365-/webuntis-Keys. */
    const STORAGE_CATALOG = (reg && reg.STORAGE_CATALOG) || [];

    function getStore(storage) {
        if (storage) return storage;
        try {
            if (typeof localStorage !== 'undefined') return localStorage;
        } catch {
            /* ignore */
        }
        return null;
    }

    function getSessionStore(storage) {
        if (storage) return storage;
        try {
            if (typeof sessionStorage !== 'undefined') return sessionStorage;
        } catch {
            /* ignore */
        }
        return null;
    }

    function openIndexedDb(name, storeNames) {
        return new Promise(function (resolve, reject) {
            if (typeof indexedDB === 'undefined') {
                resolve(null);
                return;
            }
            const req = indexedDB.open(String(name || ''), 1);
            req.onupgradeneeded = function () {
                const db = req.result;
                (storeNames || []).forEach(function (storeName) {
                    if (storeName && !db.objectStoreNames.contains(storeName)) {
                        db.createObjectStore(storeName);
                    }
                });
            };
            req.onsuccess = function () {
                resolve(req.result);
            };
            req.onerror = function () {
                reject(req.error || new Error('IndexedDB konnte nicht geöffnet werden.'));
            };
        });
    }

    function readObjectStoreRecords(db, storeName) {
        return new Promise(function (resolve, reject) {
            if (!db || !storeName || !db.objectStoreNames.contains(storeName)) {
                resolve([]);
                return;
            }
            const tx = db.transaction(storeName, 'readonly');
            const store = tx.objectStore(storeName);
            const rows = [];
            const req = store.openCursor();
            req.onsuccess = function () {
                const cursor = req.result;
                if (!cursor) {
                    resolve(rows);
                    return;
                }
                rows.push({ key: cursor.key, value: cursor.value });
                cursor.continue();
            };
            req.onerror = function () {
                reject(req.error || new Error('IndexedDB lesen fehlgeschlagen.'));
            };
        });
    }

    function writeObjectStoreRecords(db, storeName, rows) {
        return new Promise(function (resolve, reject) {
            if (!db || !storeName) {
                resolve(0);
                return;
            }
            if (!db.objectStoreNames.contains(storeName)) {
                resolve(0);
                return;
            }
            const list = Array.isArray(rows) ? rows : [];
            const tx = db.transaction(storeName, 'readwrite');
            const store = tx.objectStore(storeName);
            store.clear();
            let written = 0;
            list.forEach(function (row) {
                if (!row || row.key == null) return;
                store.put(row.value, row.key);
                written += 1;
            });
            tx.oncomplete = function () {
                resolve(written);
            };
            tx.onerror = function () {
                reject(tx.error || new Error('IndexedDB schreiben fehlgeschlagen.'));
            };
        });
    }

    function deleteIndexedDb(name) {
        return new Promise(function (resolve) {
            if (typeof indexedDB === 'undefined' || !name) {
                resolve(false);
                return;
            }
            const req = indexedDB.deleteDatabase(String(name));
            req.onsuccess = function () {
                resolve(true);
            };
            req.onerror = function () {
                resolve(false);
            };
            req.onblocked = function () {
                resolve(false);
            };
        });
    }

    /**
     * Liest alle bekannten App-IndexedDBs (Anhänge).
     * @returns {Promise<Record<string, { stores: Record<string, Array<{key:*, value:*}>>, recordCount: number }>>}
     */
    async function collectIndexedDb() {
        const out = {};
        for (let i = 0; i < INDEXED_DB_CATALOG.length; i++) {
            const entry = INDEXED_DB_CATALOG[i];
            try {
                const db = await openIndexedDb(entry.name, entry.stores);
                if (!db) continue;
                const stores = {};
                let recordCount = 0;
                for (let s = 0; s < entry.stores.length; s++) {
                    const storeName = entry.stores[s];
                    const rows = await readObjectStoreRecords(db, storeName);
                    stores[storeName] = rows;
                    recordCount += rows.length;
                }
                try {
                    db.close();
                } catch {
                    /* ignore */
                }
                if (recordCount > 0) {
                    out[entry.name] = {
                        label: entry.label,
                        stores: stores,
                        recordCount: recordCount
                    };
                }
            } catch {
                /* einzelne DB-Fehler sollen Export nicht stoppen */
            }
        }
        return out;
    }

    /**
     * Stellt IndexedDB-Anhänge aus einem Backup wieder her.
     * @param {object} indexed
     * @param {{ replace?: boolean }} [opts]
     */
    async function applyIndexedDb(indexed, opts) {
        const replace = !opts || opts.replace !== false;
        const incoming = indexed && typeof indexed === 'object' && !Array.isArray(indexed) ? indexed : {};
        const written = [];
        const cleared = [];
        const errors = [];
        const knownNames = INDEXED_DB_CATALOG.map(function (e) {
            return e.name;
        });

        for (let i = 0; i < INDEXED_DB_CATALOG.length; i++) {
            const entry = INDEXED_DB_CATALOG[i];
            const dump = Object.prototype.hasOwnProperty.call(incoming, entry.name) ? incoming[entry.name] : null;
            if (!dump) {
                if (replace) {
                    const ok = await deleteIndexedDb(entry.name);
                    if (ok) cleared.push(entry.name);
                }
                continue;
            }
            try {
                const db = await openIndexedDb(entry.name, entry.stores);
                if (!db) continue;
                const stores = dump.stores && typeof dump.stores === 'object' ? dump.stores : {};
                let n = 0;
                for (let s = 0; s < entry.stores.length; s++) {
                    const storeName = entry.stores[s];
                    n += await writeObjectStoreRecords(db, storeName, stores[storeName] || []);
                }
                try {
                    db.close();
                } catch {
                    /* ignore */
                }
                written.push(entry.name + ':' + n);
            } catch (e) {
                errors.push(entry.name + ': ' + (e && e.message ? e.message : String(e)));
            }
        }

        if (replace) {
            Object.keys(incoming).forEach(function (name) {
                if (knownNames.indexOf(name) >= 0) return;
                /* Unbekannte IDBs aus älteren/neuen Backups: best-effort anlegen */
            });
        }

        return { written: written, cleared: cleared, errors: errors };
    }

    function stableIndexedValue(value) {
        if (value == null) return value;
        try {
            return JSON.stringify(value);
        } catch {
            return String(value);
        }
    }

    async function verifyIndexedDb(indexed) {
        const incoming = indexed && typeof indexed === 'object' && !Array.isArray(indexed) ? indexed : {};
        const missing = [];
        const changed = [];
        const verified = [];
        const names = Object.keys(incoming);

        for (let i = 0; i < names.length; i++) {
            const name = names[i];
            const entry = INDEXED_DB_CATALOG.find(function (row) {
                return row.name === name;
            });
            if (!entry) {
                missing.push(name + ': Datenbank nicht im bekannten Katalog');
                continue;
            }
            const dump = incoming[name];
            const expectedStores = dump && dump.stores && typeof dump.stores === 'object'
                ? dump.stores
                : {};
            try {
                const db = await openIndexedDb(entry.name, entry.stores);
                if (!db) {
                    missing.push(name);
                    continue;
                }
                let dbChanged = false;
                for (let s = 0; s < entry.stores.length; s++) {
                    const storeName = entry.stores[s];
                    const actualRows = await readObjectStoreRecords(db, storeName);
                    const expectedRows = Array.isArray(expectedStores[storeName])
                        ? expectedStores[storeName]
                        : [];
                    const actualByKey = new Map();
                    actualRows.forEach(function (row) {
                        actualByKey.set(stableIndexedValue(row.key), row.value);
                    });
                    if (actualRows.length !== expectedRows.length) {
                        dbChanged = true;
                        continue;
                    }
                    for (let r = 0; r < expectedRows.length; r++) {
                        const expected = expectedRows[r];
                        const key = stableIndexedValue(expected && expected.key);
                        if (!actualByKey.has(key)) {
                            dbChanged = true;
                            continue;
                        }
                        if (stableIndexedValue(actualByKey.get(key)) !== stableIndexedValue(expected.value)) {
                            dbChanged = true;
                        }
                    }
                }
                try {
                    db.close();
                } catch {
                    /* ignore */
                }
                if (dbChanged) changed.push(name);
                else verified.push(name);
            } catch (e) {
                missing.push(name + ': ' + (e && e.message ? e.message : String(e)));
            }
        }
        return {
            ok: missing.length === 0 && changed.length === 0,
            verified: verified,
            changed: changed,
            missing: missing
        };
    }

    async function clearIndexedDbCatalog() {
        const cleared = [];
        for (let i = 0; i < INDEXED_DB_CATALOG.length; i++) {
            const ok = await deleteIndexedDb(INDEXED_DB_CATALOG[i].name);
            if (ok) cleared.push(INDEXED_DB_CATALOG[i].name);
        }
        return cleared;
    }

    function indexedDbSummary(indexed) {
        const obj = indexed && typeof indexed === 'object' ? indexed : {};
        const names = Object.keys(obj);
        if (!names.length) return '';
        const bits = names.map(function (name) {
            const row = obj[name] || {};
            const label = row.label || name;
            const n = Number(row.recordCount) || 0;
            return label + (n ? ' (' + n + ')' : '');
        });
        return 'IndexedDB: ' + bits.join(', ');
    }

    function isAuthKey(key) {
        const k = String(key || '');
        if (/^msal[.\-]/i.test(k)) return true;
        if (/login\.microsoftonline\.com/i.test(k)) return true;
        if (/login\.windows\.net/i.test(k)) return true;
        if (/login\.microsoft\.com/i.test(k)) return true;
        return false;
    }

    function isAppStorageKey(key) {
        if (isAuthKey(key)) return false;
        const k = String(key || '');
        return k.indexOf('ms365-') === 0 || k.indexOf('webuntis-') === 0;
    }

    function isRestorableSessionKey(key) {
        const k = String(key || '');
        if (!isAppStorageKey(k)) return false;
        if (SESSION_SKIP_KEYS[k]) return false;
        if (k.indexOf('ms365-spo-auto-pull-done-v1') === 0) return false;
        return true;
    }

    function listAppKeys(storage) {
        const store = getStore(storage);
        if (!store || typeof store.key !== 'function') return [];
        const keys = [];
        const n = store.length || 0;
        for (let i = 0; i < n; i++) {
            const k = store.key(i);
            if (k && isAppStorageKey(k)) keys.push(k);
        }
        keys.sort();
        return keys;
    }

    function encodeValue(raw) {
        if (raw == null) return '';
        const s = String(raw);
        try {
            const parsed = JSON.parse(s);
            if (parsed && typeof parsed === 'object') return parsed;
        } catch {
            /* keep raw string */
        }
        return s;
    }

    function decodeValue(value) {
        if (value == null) return '';
        if (typeof value === 'string') return value;
        try {
            return JSON.stringify(value);
        } catch {
            return String(value);
        }
    }

    function collectLocalStorage(storage) {
        const store = getStore(storage);
        const out = {};
        if (!store) return out;
        listAppKeys(store).forEach(function (k) {
            try {
                if (k === 'ms365-tenant-settings-v1') return;
                const raw = store.getItem(k);
                if (raw == null) return;
                out[k] = encodeValue(raw);
            } catch {
                /* ignore unreadable keys */
            }
        });
        return out;
    }

    function collectSessionStorage(storage) {
        const store = getSessionStore(storage);
        const out = {};
        if (!store || typeof store.key !== 'function') return out;
        const n = store.length || 0;
        for (let i = 0; i < n; i++) {
            const k = store.key(i);
            if (!k || !isRestorableSessionKey(k)) continue;
            try {
                const raw = store.getItem(k);
                if (raw == null) continue;
                out[k] = encodeValue(raw);
            } catch {
                /* ignore unreadable keys */
            }
        }
        return out;
    }

    function asDate(d) {
        if (d && typeof d.getFullYear === 'function' && typeof d.toISOString === 'function') return d;
        return new Date();
    }

    function localDateStamp(d) {
        const x = asDate(d);
        const y = x.getFullYear();
        const m = String(x.getMonth() + 1).padStart(2, '0');
        const day = String(x.getDate()).padStart(2, '0');
        return y + '-' + m + '-' + day;
    }

    function localDateTimeStamp(d) {
        const x = asDate(d);
        const hh = String(x.getHours()).padStart(2, '0');
        const mm = String(x.getMinutes()).padStart(2, '0');
        return localDateStamp(x) + '_' + hh + mm;
    }

    function sanitizeForFilename(raw) {
        return String(raw || '')
            .trim()
            .replace(/[^a-zA-Z0-9äöüÄÖÜß._-]/g, '_')
            .replace(/_+/g, '_')
            .replace(/^_|_$/g, '')
            .slice(0, 48);
    }

    function readSchoolMeta(storage) {
        try {
            const store = getStore(storage);
            if (!store) return { schoolName: '', domain: '' };
            const raw = store.getItem('ms365-schooltool-data-v2');
            if (!raw) return { schoolName: '', domain: '' };
            const parsed = JSON.parse(raw);
            const core = parsed && parsed.core ? parsed.core : {};
            return {
                schoolName: String(core.schoolName || '').trim(),
                domain: String(core.domain || '').trim()
            };
        } catch {
            return { schoolName: '', domain: '' };
        }
    }

    /**
     * Kurzstatistik aus ms365-schooltool-data-v2 für Inventory/Toast.
     * @param {object} local collectLocalStorage-Ergebnis
     */
    function summarizeSchooltoolForBackup(local) {
        const raw = local && local['ms365-schooltool-data-v2'];
        if (raw == null || raw === '') return null;
        try {
            const v2 = typeof raw === 'object' ? raw : JSON.parse(String(raw));
            const core = v2 && v2.core && typeof v2.core === 'object' ? v2.core : {};
            const org = core.schulOrganigramm && typeof core.schulOrganigramm === 'object' ? core.schulOrganigramm : null;
            const nodes = org && Array.isArray(org.nodes) ? org.nodes : [];
            const cur = v2 && v2.years ? String(v2.years.current || '').trim() : '';
            const bucket =
                cur && v2.years && v2.years.byLabel && v2.years.byLabel[cur] ? v2.years.byLabel[cur] : null;
            const setup = v2 && v2.setup && typeof v2.setup === 'object' ? v2.setup : {};
            const profile =
                setup.schoolProfile && typeof setup.schoolProfile === 'object' ? setup.schoolProfile : {};
            const listTitles =
                setup.intranetListTitles && typeof setup.intranetListTitles === 'object'
                    ? setup.intranetListTitles
                    : {};
            const logoDataUrl = String(profile.logoDataUrl || '').trim();
            const logoUrl = String(profile.logoUrl || '').trim();
            return {
                schoolName: String(core.schoolName || '').trim(),
                domain: String(core.domain || '').trim(),
                schoolCode: String(profile.schoolCode || '').trim(),
                hasSchoolProfileLogo: !!(logoUrl || logoDataUrl),
                schoolProfileStreet: String(profile.street || '').trim(),
                schoolProfileCity: String(profile.city || '').trim(),
                schoolProfileEmail: String(profile.email || '').trim(),
                schoolProfileWebsite: String(profile.website || '').trim(),
                teacherCount: Array.isArray(core.teachers) ? core.teachers.length : 0,
                studentCount: bucket && Array.isArray(bucket.students) ? bucket.students.length : 0,
                classCount: bucket && Array.isArray(bucket.classes) ? bucket.classes.length : 0,
                subjectCount: Array.isArray(core.subjects) ? core.subjects.length : 0,
                argeCount: Array.isArray(core.arges) ? core.arges.length : 0,
                intranetSiteUrl: String(setup.intranetSiteUrl || '').trim(),
                intranetListTitleCount: Object.keys(listTitles).filter(function (k) {
                    return String(listTitles[k] || '').trim();
                }).length,
                schulOrganigrammNodeCount: nodes.length,
                schulOrganigrammContentCount: nodes.filter(function (n) {
                    return n && String(n.type || '').toLowerCase() !== 'section';
                }).length
            };
        } catch {
            return null;
        }
    }

    /**
     * Vor dem Export: offene Änderungen aus app-data-v2 / Stammdaten in localStorage spiegeln,
     * damit das Backup möglichst vollständig und konsistent ist.
     */
    /**
     * Stichprobe: welche Demo-kritischen Blöcke sind im Export wirklich enthalten?
     * @param {object} local
     */
    function buildCriticalCoverage(local, indexed) {
        const has = function (k) {
            return !!(local && Object.prototype.hasOwnProperty.call(local, k) && local[k] != null && local[k] !== '');
        };
        const schoolApps = [
            { id: 'schularbeiten', label: 'Schularbeiten', keys: ['ms365-sa-site-url', 'ms365-sa-settings-v1'] },
            { id: 'projektwochen', label: 'Projektwochen', keys: ['ms365-pw-site-url', 'ms365-projektwochen-demo-v1'] },
            {
                id: 'schulaktivitaeten',
                label: 'Schulaktivitäten',
                keys: [
                    'ms365-akt-planer-site-v1',
                    'ms365-akt-setup-v1',
                    'ms365-schulaktivitaeten-perms-v1'
                ]
            },
            { id: 'freistellung', label: 'Freistellung', keys: ['ms365-freistellung-setup-v1', 'ms365-freistellung-planer-site-v1'] },
            { id: 'lehrer-freistellung', label: 'Lehrer-Freistellung', keys: ['ms365-lfr-setup-v1', 'ms365-lfr-planer-site-v1'] },
            { id: 'foerderkurse', label: 'Förderkurse', keys: ['ms365-fk-setup-v1', 'ms365-fk-planer-site-v1'] },
            { id: 'einsammler', label: 'Einsammler', keys: ['ms365-einsammler-v1', 'ms365-einsammler-settings-v1', 'ms365-einsammler-sp-settings-v1'] },
            { id: 'elternbrief', label: 'Elternbrief', keys: ['ms365-elternbrief-v1', 'ms365-elternbrief-settings-v1', 'ms365-elternbrief-sp-settings-v1'] },
            { id: 'krankmeldung', label: 'Krankmeldung', keys: ['ms365-krankmeldung-v1', 'ms365-krankmeldung-settings-v1', 'ms365-krankmeldung-sp-settings-v1'] },
            { id: 'kollegium-umfragen', label: 'Kollegium-Umfragen', keys: ['ms365-kollegium-umfragen-v1', 'ms365-kollegium-umfragen-settings-v1'] },
            { id: 'ausgaben', label: 'Ausgaben', keys: ['ms365-ausgaben-v1', 'ms365-ausgaben-settings-v1', 'ms365-ausgaben-sp-settings-v1'] },
            { id: 'wahlfach', label: 'Wahlfach-Zuteilung', keys: ['ms365-wahlfach-zuteilung-v1', 'ms365-wahlfach-zuteilung-settings-v1'] },
            { id: 'schulsprecherwahl', label: 'Schulsprecherwahl', keys: ['ms365-schulsprecherwahl-v1'] },
            { id: 'teams-antrag', label: 'Teams-Antrag', keys: ['ms365-teams-antrag-v1', 'ms365-teams-antrag-settings-v1'] },
            { id: 'diplomarbeiten', label: 'Diplomarbeiten', keys: ['ms365-diplomarbeiten-state-v1', 'ms365-diplomarbeiten-settings-v1'] },
            { id: 'raumplan', label: 'Raumplan', keys: ['ms365-raumplan-v1', 'ms365-raumplan-sp-settings-v1'] },
            { id: 'aufgaben', label: 'Aufgaben', keys: ['ms365-aufgaben-v1', 'ms365-aufgaben-sp-settings-v1'] },
            { id: 'technik-meldungen', label: 'Technik-Meldungen', keys: ['ms365-technik-meldungen-v1', 'ms365-technik-meldungen-sp-settings-v1'] },
            { id: 'termine-hub', label: 'Termine-Hub', keys: ['ms365-termine-hub-v1', 'ms365-termine-hub-settings-v1', 'ms365-kalender-postfaecher-v1'] },
            { id: 'stammdaten-portal', label: 'Schüler-Stammdaten-Portal', keys: ['ms365-schueler-stammdaten-portal-v1'] }
        ].map(function (app) {
            const presentKeys = app.keys.filter(has);
            return {
                id: app.id,
                label: app.label,
                present: presentKeys.length > 0,
                keys: presentKeys
            };
        });
        const indexedObj = indexed && typeof indexed === 'object' ? indexed : {};
        const indexedPresent = Object.keys(indexedObj).filter(function (name) {
            const row = indexedObj[name];
            return row && (Number(row.recordCount) > 0 || (row.stores && Object.keys(row.stores).length));
        });
        const checks = [
            { id: 'stammdaten', label: 'Stammdaten (v2)', ok: has('ms365-schooltool-data-v2') },
            { id: 'emailPattern', label: 'E-Mail-Muster', ok: has('ms365-tenant-school-email-pattern-v1') || has('ms365-tenant-teachers-email-pattern-v1') },
            { id: 'intranetLinks', label: 'Intranet-Listen-Links', ok: has('ms365-intranet-list-links-v1') },
            { id: 'dashboardAccess', label: 'Dashboard-Zugriff', ok: has('ms365-dashboard-tool-access-v1') },
            {
                id: 'schoolApps',
                label: 'Schul-Apps (mind. eine Site/Einstellung)',
                ok: schoolApps.some(function (a) {
                    return a.present;
                })
            },
            {
                id: 'attachments',
                label: 'Anhänge (IndexedDB)',
                ok: indexedPresent.length > 0,
                optional: true
            }
        ];
        const missing = checks.filter(function (c) {
            return !c.ok && !c.optional;
        });
        return {
            checks: checks,
            schoolApps: schoolApps,
            indexedDbNames: indexedPresent,
            missingIds: missing.map(function (c) {
                return c.id;
            }),
            readyForDemoTransfer: checks[0].ok
        };
    }

    function criticalCoverageSummaryText(coverage) {
        if (!coverage || !coverage.checks) return '';
        const bits = coverage.checks
            .filter(function (c) {
                return !c.optional || c.ok;
            })
            .map(function (c) {
                return c.label + (c.ok ? ' ✓' : ' –');
            });
        const apps = (coverage.schoolApps || [])
            .filter(function (a) {
                return a.present;
            })
            .map(function (a) {
                return a.label;
            });
        if (apps.length) bits.push('Schul-Apps: ' + apps.join(', '));
        return bits.join(' · ');
    }

    function syncStorageBeforeBackup() {
        try {
            try {
                window.dispatchEvent(new CustomEvent('ms365-before-browser-backup', { detail: { at: new Date().toISOString() } }));
            } catch {
                /* ignore */
            }
            if (typeof window.ms365FlushSchulOrganigrammBeforeBackup === 'function') {
                window.ms365FlushSchulOrganigrammBeforeBackup();
            }
            if (typeof window.ms365TenantSettingsFlushPendingSave === 'function') {
                window.ms365TenantSettingsFlushPendingSave();
            }
            if (!window.ms365AppDataV2 || typeof window.ms365AppDataV2.getContainer !== 'function') return;
            const c = window.ms365AppDataV2.getContainer();
            if (typeof window.ms365AppDataV2.setContainer === 'function') {
                window.ms365AppDataV2.setContainer(c);
            }
            const core = c && c.core ? c.core : {};
            if (typeof window.ms365SetSchoolDomainNoAt === 'function' && core.domain) {
                window.ms365SetSchoolDomainNoAt(core.domain);
            }
        } catch {
            /* Backup soll trotzdem laufen */
        }
    }

    function buildInventory(local, session, indexed) {
        const localKeys = Object.keys(local || {});
        const sessionKeys = Object.keys(session || {});
        const indexedObj = indexed && typeof indexed === 'object' ? indexed : {};
        const indexedNames = Object.keys(indexedObj);
        const known = new Set();
        STORAGE_CATALOG.forEach(function (cat) {
            cat.keys.forEach(function (k) {
                known.add(k);
            });
        });

        const categories = STORAGE_CATALOG.map(function (cat) {
            const present = cat.keys.filter(function (k) {
                return Object.prototype.hasOwnProperty.call(local, k);
            });
            return {
                label: cat.label,
                keys: present,
                count: present.length
            };
        }).filter(function (c) {
            return c.count > 0;
        });

        const otherLocal = localKeys.filter(function (k) {
            return !known.has(k);
        });
        const otherSession = sessionKeys.filter(function () {
            return true;
        });

        if (otherLocal.length) {
            categories.push({ label: 'Weitere lokale Einträge', keys: otherLocal.sort(), count: otherLocal.length });
        }
        if (otherSession.length) {
            categories.push({
                label: 'Werkzeug-Sitzung (sessionStorage)',
                keys: otherSession.sort(),
                count: otherSession.length
            });
        }
        if (indexedNames.length) {
            categories.push({
                label: 'Anhänge (IndexedDB)',
                keys: indexedNames.sort(),
                count: indexedNames.length
            });
        }

        return {
            categories: categories,
            localKeyCount: localKeys.length,
            sessionKeyCount: sessionKeys.length,
            indexedDbCount: indexedNames.length
        };
    }

    function inventorySummaryText(inventory) {
        if (!inventory || !inventory.categories || !inventory.categories.length) return '';
        return inventory.categories
            .map(function (c) {
                return c.label + ': ' + c.count;
            })
            .join(' · ');
    }

    function postImportNormalize(_storage) {
        try {
            if (window.ms365AppDataV2 && typeof window.ms365AppDataV2.invalidateCache === 'function') {
                window.ms365AppDataV2.invalidateCache();
            }
            if (window.ms365AppDataV2 && typeof window.ms365AppDataV2.getContainer === 'function') {
                window.ms365AppDataV2.getContainer();
            }
            if (typeof window.ms365SetSchoolDomainNoAt === 'function' && typeof window.ms365TenantSettingsLoad === 'function') {
                const t = window.ms365TenantSettingsLoad();
                if (t && t.domain) window.ms365SetSchoolDomainNoAt(t.domain);
            }
            window.dispatchEvent(
                new CustomEvent('ms365-tenant-settings-changed', { detail: { source: 'browser-backup-import' } })
            );
        } catch {
            /* ignore */
        }
    }

    function backupFilename(d, storage) {
        const { schoolName, domain } = readSchoolMeta(storage);
        const school = sanitizeForFilename(schoolName || domain);
        const suffix = school ? '-' + school : '';
        return 'ms365-browser-backup-' + localDateTimeStamp(d) + suffix + '.json';
    }

    /**
     * Kurzer Fingerprint aller App-localStorage-Werte (ohne Sync-Meta).
     * Dient dem Auto-Sync: Push nur wenn sich Schul-/Werkzeugdaten geändert haben.
     */
    function contentFingerprint(storage) {
        const local = collectLocalStorage(storage);
        const parts = [];
        Object.keys(local)
            .sort()
            .forEach(function (k) {
                if (FINGERPRINT_SKIP_KEYS[k]) return;
                parts.push(k + '\0' + decodeValue(local[k]));
            });
        const s = parts.join('\n');
        let h = 5381;
        for (let i = 0; i < s.length; i++) {
            h = (Math.imul(h, 33) ^ s.charCodeAt(i)) | 0;
        }
        return (h >>> 0).toString(16) + ':' + parts.length;
    }

    /**
     * Signalisiert, dass sich lokale App-Daten geändert haben (z. B. Power-Automate-Felder).
     * Auto-Sync und UI können darauf reagieren.
     * @param {string} [source]
     * @param {object} [detail]
     */
    function notifyLocalDataChanged(source, detail) {
        try {
            const payload = Object.assign({}, detail || {}, {
                source: String(source || 'local-data'),
                at: new Date().toISOString()
            });
            window.dispatchEvent(new CustomEvent('ms365-local-data-changed', { detail: payload }));
        } catch {
            /* ignore */
        }
    }

    function finalizeBackupPayload(local, session, indexed, storage, when) {
        const { schoolName, domain } = readSchoolMeta(storage);
        const inventory = buildInventory(local, session, indexed);
        const schooltoolSummary = summarizeSchooltoolForBackup(local);
        const criticalCoverage = buildCriticalCoverage(local, indexed);
        const indexedKeyCount = Object.keys(indexed || {}).length;
        const payload = {
            kind: KIND,
            version: VERSION,
            exportedAt: when.toISOString(),
            schoolName: schoolName,
            domain: domain,
            keyCount: Object.keys(local).length + Object.keys(session).length + indexedKeyCount,
            localKeyCount: Object.keys(local).length,
            sessionKeyCount: Object.keys(session).length,
            indexedDbCount: indexedKeyCount,
            inventory: inventory,
            schooltoolSummary: schooltoolSummary,
            criticalCoverage: criticalCoverage,
            contentFingerprint: contentFingerprint(storage),
            includesPrefixes: ['ms365-', 'webuntis-'],
            includesIndexedDb: INDEXED_DB_CATALOG.map(function (e) {
                return e.name;
            }),
            includesNote:
                'Vollständiges aktuelles App-Backup: Stammdaten (v2 inkl. Schul-Organigramm, Schulprofil/Schulkennzahl, Verwaltungs-Zielgruppen, Intranet-Listen-Titel, Einrichtungsstand), E-Mail-Muster, Dashboard-Zugriff, alle Schul-Apps-Einstellungen, Werkzeugstände, Planer, Power-Automate-/Freistellungs-Konfiguration, Anhänge und alle aktiven ms365-/webuntis-Daten.',
            excludesNote:
                'Nicht enthalten: Microsoft-Anmeldung (MSAL), PIN-/Admin-Freischaltung in dieser Sitzung, kurzlebige Login-Weiterleitungen sowie die eigentlichen Einträge in SharePoint-Listen (die liegen im Tenant, nicht im Browser).',
            localStorage: local,
            sessionStorage: session,
            indexedDB: indexed || {}
        };
        let summary = inventorySummaryText(inventory);
        if (schooltoolSummary) {
            const stammdatenBits = [];
            if (schooltoolSummary.schoolCode) stammdatenBits.push('Kennzahl ' + schooltoolSummary.schoolCode);
            if (schooltoolSummary.hasSchoolProfileLogo) stammdatenBits.push('Schullogo');
            if (schooltoolSummary.teacherCount) stammdatenBits.push(schooltoolSummary.teacherCount + ' Lehrkräfte');
            if (schooltoolSummary.classCount) stammdatenBits.push(schooltoolSummary.classCount + ' Klassen');
            if (schooltoolSummary.studentCount) stammdatenBits.push(schooltoolSummary.studentCount + ' Schüler');
            if (schooltoolSummary.subjectCount) stammdatenBits.push(schooltoolSummary.subjectCount + ' Fächer');
            if (stammdatenBits.length) {
                summary = summary
                    ? summary + ' · Stammdaten: ' + stammdatenBits.join(', ')
                    : 'Stammdaten: ' + stammdatenBits.join(', ');
            }
            if (schooltoolSummary.schulOrganigrammNodeCount > 0) {
                const orgBit =
                    'Schul-Organigramm: ' + schooltoolSummary.schulOrganigrammNodeCount + ' Knoten';
                summary = summary ? summary + ' · ' + orgBit : orgBit;
            }
        }
        const idbText = indexedDbSummary(indexed);
        if (idbText) summary = summary ? summary + ' · ' + idbText : idbText;
        const covText = criticalCoverageSummaryText(criticalCoverage);
        if (covText) summary = summary ? summary + ' · ' + covText : covText;
        payload.inventorySummary = summary;
        return payload;
    }

    /**
     * Synchrones Backup (localStorage + sessionStorage). IndexedDB bleibt leer –
     * für den vollständigen Export bitte buildBackupAsync / downloadBackup nutzen.
     */
    function buildBackup(storage, now, sessionStorageArg) {
        syncStorageBeforeBackup();
        const local = collectLocalStorage(storage);
        const session = collectSessionStorage(sessionStorageArg);
        return finalizeBackupPayload(local, session, {}, storage, asDate(now));
    }

    /**
     * Vollständiges Backup inkl. bekannter IndexedDB-Anhänge der Schul-Apps.
     */
    async function buildBackupAsync(storage, now, sessionStorageArg) {
        syncStorageBeforeBackup();
        const local = collectLocalStorage(storage);
        const session = collectSessionStorage(sessionStorageArg);
        let indexed = {};
        try {
            indexed = await collectIndexedDb();
        } catch {
            indexed = {};
        }
        return finalizeBackupPayload(local, session, indexed, storage, asDate(now));
    }

    function isBackupPayload(obj) {
        return !!(
            obj &&
            typeof obj === 'object' &&
            obj.kind === KIND &&
            (obj.version === undefined || obj.version >= 2) &&
            obj.localStorage &&
            typeof obj.localStorage === 'object' &&
            !Array.isArray(obj.localStorage)
        );
    }

    function isLegacyAppDataPayload(obj) {
        return !!(
            obj &&
            typeof obj === 'object' &&
            obj.version >= 2 &&
            (
                (obj.core && typeof obj.core === 'object') ||
                (obj.structure && typeof obj.structure === 'object') ||
                (obj.match && typeof obj.match === 'object')
            )
        );
    }

    function notifyBackupApplying() {
        try {
            window.dispatchEvent(new CustomEvent('ms365-browser-backup-applying'));
        } catch {
            /* ignore */
        }
    }

    /**
     * Organigramm aus einem Config-Teil in den bestehenden v2-Container legen,
     * ohne Lehrer- oder Klassenlisten zu ersetzen.
     */
    function mergeSchulOrganigrammPatch(org, storage) {
        const store = getStore(storage);
        if (!store || !org || typeof org !== 'object') return;
        const key = 'ms365-schooltool-data-v2';
        let container = null;
        try {
            const raw = store.getItem(key);
            container = raw ? JSON.parse(raw) : null;
        } catch {
            container = null;
        }
        if (!container || typeof container !== 'object') {
            container = { version: 4, core: {}, years: { current: '', byLabel: {} } };
        }
        if (!container.core || typeof container.core !== 'object') container.core = {};
        container.core.schulOrganigramm = org;
        store.setItem(key, JSON.stringify(container));
    }

    function applyBackup(payload, storage, opts) {
        if (!isBackupPayload(payload)) throw new Error('Kein gültiges Browser-Backup.');
        const store = getStore(storage);
        if (!store) throw new Error('localStorage ist nicht verfügbar.');
        notifyBackupApplying();
        const sessionStore =
            opts && Object.prototype.hasOwnProperty.call(opts, 'sessionStorage')
                ? getSessionStore(opts.sessionStorage)
                : getSessionStore();
        const replace = !opts || opts.replace !== false;
        const incoming = payload.localStorage;
        const incomingSession =
            payload.sessionStorage && typeof payload.sessionStorage === 'object' && !Array.isArray(payload.sessionStorage)
                ? payload.sessionStorage
                : {};
        const written = [];
        const removed = [];
        const sessionWritten = [];
        const sessionRemoved = [];
        const skipped = [];
        const errors = [];

        // Zuerst schreiben, dann verwaiste Keys löschen – bei Teilfehler bleiben lokale Daten erhalten.
        Object.keys(incoming).forEach(function (k) {
            if (!isAppStorageKey(k)) {
                skipped.push(k);
                return;
            }
            try {
                store.setItem(k, decodeValue(incoming[k]));
                written.push(k);
            } catch (e) {
                const msg = e && e.message ? e.message : String(e);
                const quota =
                    (e && e.name === 'QuotaExceededError') || /quota|speicher|exceeded/i.test(msg);
                errors.push(k + ': ' + (quota ? 'Speicherplatz im Browser voll (QuotaExceeded)' : msg));
            }
        });

        if (sessionStore) {
            Object.keys(incomingSession).forEach(function (k) {
                if (!isRestorableSessionKey(k)) {
                    skipped.push(k);
                    return;
                }
                try {
                    sessionStore.setItem(k, decodeValue(incomingSession[k]));
                    sessionWritten.push(k);
                } catch (e) {
                    const msg = e && e.message ? e.message : String(e);
                    const quota =
                        (e && e.name === 'QuotaExceededError') || /quota|speicher|exceeded/i.test(msg);
                    errors.push(k + ': ' + (quota ? 'Speicherplatz im Browser voll (QuotaExceeded)' : msg));
                }
            });
        }

        if (errors.length) {
            const err = new Error(
                'Backup nur teilweise geschrieben: ' +
                    errors.slice(0, 3).join('; ') +
                    '. Tipp: Schul-Logo verkleinern oder in einem leeren Browser-Profil importieren.'
            );
            err.details = {
                written: written,
                removed: removed,
                sessionWritten: sessionWritten,
                sessionRemoved: sessionRemoved,
                skipped: skipped,
                errors: errors
            };
            throw err;
        }

        if (replace) {
            listAppKeys(store).forEach(function (k) {
                if (!Object.prototype.hasOwnProperty.call(incoming, k)) {
                    try {
                        store.removeItem(k);
                        removed.push(k);
                    } catch (e) {
                        errors.push(k + ': ' + (e && e.message ? e.message : String(e)));
                    }
                }
            });
        }

        if (sessionStore && replace) {
            const n = sessionStore.length || 0;
            const sessionKeys = [];
            for (let i = 0; i < n; i++) {
                const k = sessionStore.key(i);
                if (k && isRestorableSessionKey(k)) sessionKeys.push(k);
            }
            sessionKeys.forEach(function (k) {
                if (!Object.prototype.hasOwnProperty.call(incomingSession, k)) {
                    try {
                        sessionStore.removeItem(k);
                        sessionRemoved.push(k);
                    } catch (e) {
                        errors.push(k + ': ' + (e && e.message ? e.message : String(e)));
                    }
                }
            });
        }

        if (errors.length) {
            const err = new Error(
                'Backup nur teilweise geschrieben: ' +
                    errors.slice(0, 3).join('; ') +
                    '. Tipp: Schul-Logo verkleinern oder in einem leeren Browser-Profil importieren.'
            );
            err.details = {
                written: written,
                removed: removed,
                sessionWritten: sessionWritten,
                sessionRemoved: sessionRemoved,
                skipped: skipped,
                errors: errors
            };
            throw err;
        }
        // Bei applyBackupAsync: Normalize erst nach Verify (skipNormalize), sonst scheitert
        // die Byte-Verifikation an getContainer()/ID-Heilung.
        if (!opts || opts.skipNormalize !== true) {
            postImportNormalize(storage);
        }
        return {
            written: written,
            removed: removed,
            sessionWritten: sessionWritten,
            sessionRemoved: sessionRemoved,
            skipped: skipped,
            errors: errors,
            indexedDbWritten: [],
            indexedDbCleared: []
        };
    }

    function storageValuesEffectivelyEqual(key, expectedRaw, actualRaw) {
        if (actualRaw === expectedRaw) return true;
        if (actualRaw == null || expectedRaw == null) return false;
        if (String(key) !== 'ms365-schooltool-data-v2') return false;
        // Nach Import normalisiert app-data-v2 oft Version/IDs – Inhalt zählt, nicht Bytegleichheit.
        try {
            const exp =
                typeof expectedRaw === 'string' ? JSON.parse(expectedRaw) : expectedRaw;
            const act = typeof actualRaw === 'string' ? JSON.parse(actualRaw) : actualRaw;
            if (!exp || !act || typeof exp !== 'object' || typeof act !== 'object') return false;
            const expCore = exp.core && typeof exp.core === 'object' ? exp.core : {};
            const actCore = act.core && typeof act.core === 'object' ? act.core : {};
            if (String(expCore.schoolName || '').trim() !== String(actCore.schoolName || '').trim()) {
                return false;
            }
            if (String(expCore.domain || '').trim() !== String(actCore.domain || '').trim()) {
                return false;
            }
            const expTeachers = Array.isArray(expCore.teachers) ? expCore.teachers.length : 0;
            const actTeachers = Array.isArray(actCore.teachers) ? actCore.teachers.length : 0;
            if (expTeachers !== actTeachers) return false;
            const expSubjects = Array.isArray(expCore.subjects) ? expCore.subjects.length : 0;
            const actSubjects = Array.isArray(actCore.subjects) ? actCore.subjects.length : 0;
            if (expSubjects !== actSubjects) return false;
            return true;
        } catch {
            return false;
        }
    }

    /**
     * Wie applyBackup, zusätzlich IndexedDB-Anhänge (Version ≥ 7).
     */
    function verifyAppliedBackup(payload, storage, opts) {
        const store = getStore(storage);
        if (!store) {
            return { ok: false, errors: ['localStorage ist nicht verfügbar.'], verifiedKeys: 0, missingKeys: [] };
        }
        const incoming =
            payload && payload.localStorage && typeof payload.localStorage === 'object'
                ? payload.localStorage
                : {};
        const incomingSession =
            payload && payload.sessionStorage && typeof payload.sessionStorage === 'object'
                ? payload.sessionStorage
                : {};
        const missingKeys = [];
        let verifiedKeys = 0;
        Object.keys(incoming).forEach(function (k) {
            if (!isAppStorageKey(k)) return;
            let actual = null;
            try {
                actual = store.getItem(k);
            } catch {
                actual = null;
            }
            const expected = decodeValue(incoming[k]);
            if (actual !== expected && !storageValuesEffectivelyEqual(k, expected, actual)) {
                missingKeys.push(k);
            } else verifiedKeys += 1;
        });

        const sessionStore =
            opts && Object.prototype.hasOwnProperty.call(opts, 'sessionStorage')
                ? getSessionStore(opts.sessionStorage)
                : getSessionStore();
        const missingSessionKeys = [];
        if (sessionStore) {
            Object.keys(incomingSession).forEach(function (k) {
                if (!isRestorableSessionKey(k)) return;
                let actual = null;
                try {
                    actual = sessionStore.getItem(k);
                } catch {
                    actual = null;
                }
                const expected = decodeValue(incomingSession[k]);
                if (actual !== expected) missingSessionKeys.push(k);
                else verifiedKeys += 1;
            });
        }

        const replace = !opts || opts.replace !== false;
        const removedKeys = [];
        if (replace) {
            listAppKeys(store).forEach(function (k) {
                if (!Object.prototype.hasOwnProperty.call(incoming, k)) removedKeys.push(k);
            });
        }

        const errors = [];
        const warnings = [];
        if (missingKeys.length) {
            errors.push('Lokale Schlüssel fehlen oder weichen ab: ' + missingKeys.slice(0, 8).join(', '));
        }
        // Sitzungs-Keys sind flüchtig (Persona, Live-Caches). Abweichungen dürfen die
        // Stammdaten-Wiederherstellung nicht abbrechen – localStorage ist die Wahrheit.
        if (missingSessionKeys.length) {
            warnings.push(
                'Sitzungs-Schlüssel fehlen oder weichen ab: ' + missingSessionKeys.slice(0, 8).join(', ')
            );
        }
        // Verwaiste Keys sind nach replace meist nur Timing-/Nebenkeys – Warnung reicht.
        if (replace && removedKeys.length) {
            warnings.push(
                'Verwaiste lokale Schlüssel wurden nicht entfernt: ' + removedKeys.slice(0, 8).join(', ')
            );
        }
        return {
            ok: errors.length === 0,
            errors: errors,
            warnings: warnings,
            verifiedKeys: verifiedKeys,
            missingKeys: missingKeys,
            missingSessionKeys: missingSessionKeys,
            removedKeys: removedKeys
        };
    }

    async function applyBackupAsync(payload, storage, opts) {
        const options = Object.assign({}, opts || {}, { skipNormalize: true });
        const result = applyBackup(payload, storage, options);
        result.warnings = Array.isArray(result.warnings) ? result.warnings : [];
        const replace = !opts || opts.replace !== false;
        try {
            const idbResult = await applyIndexedDb(payload && payload.indexedDB, { replace: replace });
            result.indexedDbWritten = idbResult.written || [];
            result.indexedDbCleared = idbResult.cleared || [];
            if (idbResult.errors && idbResult.errors.length) {
                result.errors = (result.errors || []).concat(idbResult.errors);
                result.warnings = result.warnings.concat(
                    idbResult.errors.map(function (error) {
                        return 'IndexedDB-Anhänge teilweise nicht wiederhergestellt: ' + error;
                    })
                );
            }
        } catch (e) {
            const message = 'indexedDB: ' + (e && e.message ? e.message : String(e));
            result.errors = (result.errors || []).concat([message]);
            result.warnings.push('IndexedDB-Anhänge nicht wiederhergestellt: ' + (e && e.message ? e.message : String(e)));
        }
        try {
            const idbVerification = await verifyIndexedDb(payload && payload.indexedDB);
            result.indexedDbVerification = idbVerification;
            if (!idbVerification.ok) {
                result.warnings = result.warnings.concat(
                    idbVerification.missing.map(function (error) {
                        return 'IndexedDB-Verifikation fehlt: ' + error;
                    }),
                    idbVerification.changed.map(function (name) {
                        return 'IndexedDB-Verifikation geändert: ' + name;
                    })
                );
            }
        } catch (e) {
            result.indexedDbVerification = {
                ok: false,
                verified: [],
                changed: [],
                missing: [e && e.message ? e.message : String(e)]
            };
        }
        const verification = await verifyAppliedBackup(payload, storage, opts);
        result.verification = verification;
        if (verification.warnings && verification.warnings.length) {
            result.warnings = result.warnings.concat(verification.warnings);
        }
        if (!verification.ok) {
            result.errors = (result.errors || []).concat(verification.errors || []);
        }
        if (
            result.errors &&
            result.errors.length &&
            (!result.verification || result.verification.ok !== true)
        ) {
            // Stammdaten trotzdem nachziehen – oft ist nur ein Neben-Key „anders“,
            // die Schuldaten liegen bereits im localStorage.
            try {
                postImportNormalize(storage);
            } catch {
                /* ignore */
            }
            const err = new Error(
                'Wiederherstellung nicht vollständig verifiziert: ' +
                    result.errors.slice(0, 3).join('; ')
            );
            err.details = result;
            throw err;
        }
        postImportNormalize(storage);
        return result;
    }

    async function importPayload(obj, storage) {
        if (!obj || typeof obj !== 'object') throw new Error('Keine gültige JSON-Datei.');
        if (isBackupPayload(obj)) {
            return { mode: 'backup', result: await applyBackupAsync(obj, storage) };
        }
        if (isLegacyAppDataPayload(obj) && window.ms365AppDataV2 && typeof window.ms365AppDataV2.importJson === 'function') {
            window.ms365AppDataV2.importJson(obj);
            postImportNormalize(storage);
            return { mode: 'app-data-v2' };
        }
        if (obj.bundleKind === 'ms365-spo-config-bundle-v1') {
            const slice =
                obj.localStorage && typeof obj.localStorage === 'object' && !Array.isArray(obj.localStorage)
                    ? obj.localStorage
                    : null;
            const hasSlice = !!(slice && Object.keys(slice).length);
            const hasOrg = !!(obj.schulOrganigramm && typeof obj.schulOrganigramm === 'object');
            if (!hasSlice && !hasOrg) {
                throw new Error(
                    'Das ist nur die Inhaltsliste des Config-Ordners. Bitte die Datei ms365-browser-backup-….json importieren – dort stecken Lehrkräfte, Klassen und das Organigramm.'
                );
            }
            let result = null;
            if (hasSlice) result = mergeLocalStoragePatch(slice, storage);
            if (hasOrg) mergeSchulOrganigrammPatch(obj.schulOrganigramm, storage);
            if (!hasSlice) postImportNormalize(storage);
            return { mode: 'config-bundle', result: result };
        }
        if (obj.localStorage && typeof obj.localStorage === 'object' && !Array.isArray(obj.localStorage)) {
            const result = mergeLocalStoragePatch(obj.localStorage, storage);
            return { mode: 'storage-patch', result: result };
        }
        const looksLikeTenant =
            Object.prototype.hasOwnProperty.call(obj, 'domain') ||
            Array.isArray(obj.subjects) ||
            Array.isArray(obj.teachers);
        if (looksLikeTenant) {
            if (window.ms365AppDataV2 && typeof window.ms365AppDataV2.importJson === 'function') {
                window.ms365AppDataV2.importJson(obj);
            }
            if (typeof window.ms365TenantSettingsSave === 'function') {
                window.ms365TenantSettingsSave(obj);
            }
            return { mode: 'tenant-v1' };
        }
        throw new Error('Unbekanntes JSON-Format. Erwartet wird ein Browser-Backup oder ein Schuldaten-Export.');
    }

    function downloadJson(filename, obj) {
        const blob = new Blob([JSON.stringify(obj, null, 2)], { type: 'application/json;charset=utf-8' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = filename;
        // Programmatischer a.click() bubbelt bis document – sonst schließt der
        // Datensicherungs-Dismiss-Handler das Panel und der Export wirkt „tot“.
        a.addEventListener('click', function (ev) {
            ev.stopPropagation();
        });
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(function () {
            URL.revokeObjectURL(url);
        }, 250);
    }

    async function downloadBackup(storage, now) {
        const payload = await buildBackupAsync(storage, now);
        downloadJson(backupFilename(now, storage), payload);
        return payload;
    }

    function dlgConfirm(msg, opts) {
        if (typeof window.ms365AppDialogConfirm === 'function') {
            return window.ms365AppDialogConfirm(msg, opts);
        }
        return Promise.resolve(window.confirm(msg));
    }

    function dlgAlert(msg, opts) {
        if (typeof window.ms365AppDialogAlert === 'function') {
            return window.ms365AppDialogAlert(msg, opts);
        }
        window.alert(msg);
        return Promise.resolve();
    }

    let statusClearTimer = null;

    function setStatus(text, kind, opts) {
        const els = [
            document.getElementById('browserBackupStatus'),
            document.getElementById('ms365BackupPanelStatus')
        ].filter(Boolean);
        const msg = text || '';
        els.forEach(function (el) {
            el.textContent = msg;
            if (msg) el.setAttribute('title', msg);
            else el.removeAttribute('title');
            if (el.id === 'browserBackupStatus') {
                el.style.display = msg ? '' : 'none';
                el.hidden = !msg;
            }
            el.classList.toggle('ok', kind === 'ok');
            el.classList.toggle('warn', kind === 'warn');
            if (el.id === 'ms365BackupPanelStatus') {
                el.classList.toggle('ms365-backup-panel__status--ok', kind === 'ok');
                el.classList.toggle('ms365-backup-panel__status--warn', kind === 'warn');
            }
            if (kind) el.setAttribute('data-kind', kind);
            else el.removeAttribute('data-kind');
        });
        if (statusClearTimer) {
            clearTimeout(statusClearTimer);
            statusClearTimer = null;
        }
        const persist = !!(opts && opts.persist);
        if (msg && !persist) {
            const ms = kind === 'warn' ? 16000 : 7000;
            statusClearTimer = setTimeout(function () {
                statusClearTimer = null;
                setStatus('', '', { persist: true });
            }, ms);
        }
        try {
            window.dispatchEvent(
                new CustomEvent('ms365-browser-backup-status', {
                    detail: { text: msg, kind: kind || '' }
                })
            );
        } catch {
            /* ignore */
        }
        try {
            if (typeof window.ms365AuthRefreshWidget === 'function') {
                window.ms365AuthRefreshWidget({ silent: true });
            }
        } catch {
            /* ignore */
        }
    }

    function confirmImportMessage(obj) {
        if (isBackupPayload(obj)) {
            const n = Object.keys(obj.localStorage || {}).length;
            const s = Object.keys(obj.sessionStorage || {}).length;
            const when = obj.exportedAt ? String(obj.exportedAt).replace('T', ' ').replace(/\.\d+Z$/, ' UTC') : '';
            const school = String(obj.schoolName || obj.domain || '').trim();
            const summary =
                obj.inventorySummary ||
                inventorySummaryText(
                    obj.inventory ||
                        buildInventory(obj.localStorage || {}, obj.sessionStorage || {})
                );
            const idb = Object.keys(obj.indexedDB || {}).length;
            let msg =
                'Dieses Browser-Backup enthält ' +
                n +
                ' lokale und ' +
                s +
                ' Sitzungs-Einträge' +
                (idb ? ' sowie ' + idb + ' Anhang-Datenbanken' : '') +
                (when ? ' (Stand: ' + when + ')' : '') +
                (school ? ' für „' + school + '“' : '') +
                '.\n\n';
            if (summary) {
                msg += 'Enthalten u. a.: ' + summary + '.\n\n';
            }
            msg +=
                'Alle lokalen Schuldaten, Werkzeug-Zwischenstände und Anhänge in diesem Browser werden ersetzt. ' +
                'Gruppen und Benutzer in Microsoft 365 bleiben unverändert. ' +
                'Microsoft-Anmeldung und PIN-Freischaltung bleiben unberührt. Fortfahren?';
            return subjectCatalogShrinkAppend(obj, msg);
        }
        return subjectCatalogShrinkAppend(
            obj,
            'Diese JSON-Datei enthält nur Schul-/Stammdaten – kein vollständiges Browser-Backup.\n\n' +
                'Nicht übernommen werden dabei u. a.: E-Mail-Muster, Schul-Apps-Einstellungen (Schularbeiten, Projektwochen, Freistellung, Einsammler, Elternbrief, …), Dashboard-Zugriff, Power-Automate-Konfiguration, Anhänge und Werkzeug-Zwischenstände.\n\n' +
                'Für die Übergabe an einen anderen PC bitte oben „Browser-Backup“ / Datensicherung exportieren (kind: ms365-browser-backup-v1).\n\n' +
                'Vorhandene Stammdaten in diesem Browser werden überschrieben. Fortfahren?'
        );
    }

    function subjectCatalogShrinkAppend(obj, baseMsg) {
        try {
            if (
                typeof window.ms365SubjectCatalogShrinkReport !== 'function' ||
                typeof window.ms365SubjectsFromImportPayload !== 'function' ||
                typeof window.ms365FormatSubjectCatalogShrinkConfirm !== 'function' ||
                typeof window.ms365TenantSettingsLoad !== 'function'
            ) {
                return baseMsg;
            }
            const next = window.ms365SubjectsFromImportPayload(obj);
            if (!next.length) return baseMsg;
            const cur = window.ms365TenantSettingsLoad().subjects || [];
            const rep = window.ms365SubjectCatalogShrinkReport(cur, next);
            if (!rep.wouldShrink) return baseMsg;
            const extra = window.ms365FormatSubjectCatalogShrinkConfirm(rep, '');
            return extra ? baseMsg + '\n\n' + extra : baseMsg;
        } catch {
            return baseMsg;
        }
    }

    async function importFile(file, opts) {
        const reload = !opts || opts.reload !== false;
        const text = await file.text();
        let obj;
        try {
            obj = JSON.parse(text);
        } catch {
            throw new Error('Keine gültige JSON-Datei.');
        }
        const ok = await dlgConfirm(confirmImportMessage(obj), {
            title: 'Backup importieren',
            okText: 'Importieren',
            cancelText: 'Abbrechen',
            danger: true
        });
        if (!ok) return { cancelled: true };
        let imported;
        try {
            imported = await importPayload(obj);
        } catch (e) {
            const written = e && e.details && e.details.written;
            if (reload && Array.isArray(written) && written.indexOf('ms365-schooltool-data-v2') >= 0) {
                location.reload();
                return { mode: 'backup', partial: true };
            }
            throw e;
        }
        if (reload) {
            location.reload();
        }
        return imported;
    }

    function clearRestorableSessionKeys(sessionStorageArg) {
        const sessionStore = getSessionStore(sessionStorageArg);
        const removed = [];
        if (!sessionStore || typeof sessionStore.key !== 'function') return removed;
        const n = sessionStore.length || 0;
        const sessionKeys = [];
        for (let i = 0; i < n; i++) {
            const k = sessionStore.key(i);
            if (k && isRestorableSessionKey(k)) sessionKeys.push(k);
        }
        sessionKeys.forEach(function (k) {
            try {
                sessionStore.removeItem(k);
                removed.push(k);
            } catch {
                /* ignore */
            }
        });
        return removed;
    }

    /**
     * Löscht alle lokalen App-Daten (ms365-* / webuntis-* + bekannte IndexedDBs), nicht MSAL.
     */
    async function clearAllAppData(opts) {
        const store = getStore(opts && opts.storage);
        if (!store) throw new Error('localStorage ist nicht verfügbar.');
        const removed = [];
        const errors = [];
        listAppKeys(store).forEach(function (k) {
            try {
                store.removeItem(k);
                removed.push(k);
            } catch (e) {
                errors.push(k + ': ' + (e && e.message ? e.message : String(e)));
            }
        });
        const sessionRemoved = clearRestorableSessionKeys(opts && opts.sessionStorage);
        let indexedDbCleared = [];
        try {
            indexedDbCleared = await clearIndexedDbCatalog();
        } catch (e) {
            errors.push('indexedDB: ' + (e && e.message ? e.message : String(e)));
        }
        if (errors.length) {
            throw new Error(errors.slice(0, 3).join('; '));
        }
        return {
            removed: removed.length,
            keys: removed,
            sessionRemoved: sessionRemoved.length,
            indexedDbCleared: indexedDbCleared
        };
    }

    async function resetAllAppData(reload) {
        const ok = await dlgConfirm(
            'Alle lokalen App-Daten in diesem Browser löschen?\n\n' +
                'Entfernt werden: Stammdaten, Einrichtungsstand, Werkzeug-Zwischenstände, Anhänge und Favoriten. ' +
                'Nicht gelöscht: Ihre Microsoft-Anmeldung (oben rechts) und der PIN-Zugang dieser Seite.\n\n' +
                'Tipp: Vorher „Browser-Backup“ exportieren, falls Sie Daten behalten möchten.',
            {
                title: 'Alles zurücksetzen',
                okText: 'Alles löschen',
                cancelText: 'Abbrechen',
                danger: true
            }
        );
        if (!ok) return { cancelled: true };
        const result = await clearAllAppData();
        if (reload !== false) {
            location.reload();
        }
        return result;
    }

    function onResetClick() {
        resetAllAppData(true).catch(function (e) {
            setStatus('Zurücksetzen fehlgeschlagen: ' + (e && e.message ? e.message : String(e)), 'warn');
            return dlgAlert('Zurücksetzen fehlgeschlagen: ' + (e && e.message ? e.message : String(e)), {
                title: 'Alles zurücksetzen'
            });
        });
    }

    function onExportClick(ev) {
        if (ev && typeof ev.preventDefault === 'function') ev.preventDefault();
        if (ev && typeof ev.stopPropagation === 'function') ev.stopPropagation();
        Promise.resolve()
            .then(function () {
                if (typeof syncStorageBeforeBackup === 'function') {
                    try {
                        syncStorageBeforeBackup();
                    } catch {
                        /* weiter mit aktuellem Storage */
                    }
                }
                return downloadBackup();
            })
            .then(function (payload) {
                let meaningful = false;
                try {
                    if (
                        window.ms365EmptyStateUi &&
                        typeof window.ms365EmptyStateUi.hasMeaningfulTenantData === 'function' &&
                        typeof window.ms365TenantSettingsLoad === 'function'
                    ) {
                        meaningful = window.ms365EmptyStateUi.hasMeaningfulTenantData(
                            window.ms365TenantSettingsLoad()
                        );
                    } else if (payload.schoolName || payload.domain) {
                        meaningful = true;
                    } else if (payload.inventorySummary) {
                        meaningful = /Stammdaten|Lehrer|Schüler|Klassen/i.test(String(payload.inventorySummary));
                    }
                } catch {
                    meaningful = !!(payload.schoolName || payload.domain);
                }
                const parts = [payload.keyCount + ' Einträge'];
                if (payload.localKeyCount != null) {
                    parts[0] = payload.localKeyCount + ' lokal';
                    if (payload.sessionKeyCount) parts.push(payload.sessionKeyCount + ' Sitzung');
                    if (payload.indexedDbCount) parts.push(payload.indexedDbCount + ' IndexedDB');
                }
                try {
                    localStorage.setItem('ms365-last-backup-export-at', new Date().toISOString());
                    localStorage.setItem('ms365-onboarding-backup-verified-v1', '1');
                } catch {
                    /* ignore */
                }
                let status = 'Vollständiges Browser-Backup gespeichert: ' + parts.join(', ') + '.';
                if (payload.criticalCoverage && !payload.criticalCoverage.readyForDemoTransfer) {
                    status +=
                        ' Achtung: Stammdaten fehlen – Demo-Übergabe wäre unvollständig.';
                    setStatus(status, 'warn');
                } else if (!meaningful) {
                    status +=
                        ' Kaum Stammdaten enthalten – zuerst Einrichtung oder Import.';
                    setStatus(status, 'warn');
                } else {
                    status += ' Datei sicher ablegen; zum Wiederherstellen importieren.';
                    setStatus(status, 'ok');
                }
                try {
                    window.dispatchEvent(
                        new CustomEvent('ms365-browser-backup-status', {
                            detail: { text: status, kind: meaningful ? 'ok' : 'warn' }
                        })
                    );
                } catch {
                    /* ignore */
                }
            })
            .catch(function (e) {
                setStatus('Export fehlgeschlagen: ' + (e && e.message ? e.message : String(e)), 'warn');
            });
    }

    function refreshBackupReminder() {
        const el = document.getElementById('browserBackupStatus');
        if (!el || el.textContent) return;
        let hasData = false;
        try {
            if (window.ms365EmptyStateUi && typeof window.ms365EmptyStateUi.hasMeaningfulTenantData === 'function') {
                const load =
                    typeof window.ms365TenantSettingsLoad === 'function'
                        ? window.ms365TenantSettingsLoad()
                        : null;
                hasData = window.ms365EmptyStateUi.hasMeaningfulTenantData(load);
            }
        } catch {
            /* ignore */
        }
        if (!hasData) return;
        let last = '';
        try {
            last = localStorage.getItem('ms365-last-backup-export-at') || '';
        } catch {
            /* ignore */
        }
        if (!last) {
            setStatus(
                'Erinnerung: Stammdaten liegen nur in diesem Browser. Nach der Einrichtung ein Browser-Backup exportieren und sicher ablegen.',
                'warn'
            );
            return;
        }
        const ts = Date.parse(last);
        if (!isNaN(ts) && Date.now() - ts > 14 * 24 * 60 * 60 * 1000) {
            setStatus(
                'Letztes Browser-Backup ist älter als 14 Tage. Vor größeren Änderungen erneut exportieren.',
                'warn'
            );
        }
    }

    function bindImportInput(fileImport) {
        if (!fileImport || fileImport.dataset.ms365BackupBound === '1') return;
        fileImport.dataset.ms365BackupBound = '1';
        fileImport.addEventListener('change', function (e) {
            const f = e.target.files && e.target.files[0];
            if (!f) return;
            importFile(f)
                .then(function (res) {
                    if (res && res.cancelled) setStatus('Import abgebrochen.', 'warn');
                })
                .catch(function (err) {
                    setStatus('Import fehlgeschlagen: ' + (err && err.message ? err.message : String(err)), 'warn');
                    return dlgAlert('Import fehlgeschlagen: ' + (err && err.message ? err.message : String(err)), {
                        title: 'Backup importieren'
                    });
                })
                .finally(function () {
                    fileImport.value = '';
                });
        });
    }

    function resolveImportFileInput(fromEl) {
        if (!fromEl) return document.getElementById('browserBackupImportFile');
        const panel = fromEl.closest('#ms365BackupPanel, #ms365BackupHeader');
        if (panel) {
            const panelInput = panel.querySelector('[data-ms365-backup="import-file"], #ms365BackupPanelImportFile');
            if (panelInput) return panelInput;
        }
        return (
            document.getElementById('ms365BackupPanelImportFile') ||
            document.getElementById('browserBackupImportFile')
        );
    }

    function onImportClick(ev) {
        if (ev) {
            ev.preventDefault();
            ev.stopPropagation();
        }
        const input = resolveImportFileInput(ev && ev.currentTarget);
        if (!input) {
            setStatus('Import nicht verfügbar (Dateiauswahl fehlt).', 'warn');
            return;
        }
        bindImportInput(input);
        try {
            input.click();
        } catch (e) {
            setStatus('Import fehlgeschlagen: ' + (e && e.message ? e.message : String(e)), 'warn');
        }
    }

    function bindUi() {
        // Direkte Buttons (Stammdaten-Seite u. a.)
        const exportBtns = document.querySelectorAll('#browserBackupExport, [data-ms365-backup="export"]');
        exportBtns.forEach(function (btn) {
            if (!btn || btn.dataset.ms365BackupBound === '1') return;
            btn.dataset.ms365BackupBound = '1';
            btn.addEventListener('click', onExportClick);
        });
        document.querySelectorAll('[data-ms365-backup="import"]').forEach(function (btn) {
            if (!btn || btn.dataset.ms365BackupBound === '1') return;
            btn.dataset.ms365BackupBound = '1';
            btn.addEventListener('click', onImportClick);
        });
        document.querySelectorAll('#browserBackupImportFile, [data-ms365-backup="import-file"]').forEach(bindImportInput);
        document.querySelectorAll('[data-ms365-backup="reset"]').forEach(function (btn) {
            if (!btn || btn.dataset.ms365BackupBound === '1') return;
            btn.dataset.ms365BackupBound = '1';
            btn.addEventListener('click', onResetClick);
        });
        // Event-Delegation: dynamisch erzeugte Kopfzeilen-Buttons (nach MSAL) immer erreichbar
        if (!bindUi._delegated) {
            bindUi._delegated = true;
            document.addEventListener(
                'click',
                function (ev) {
                    const t = ev.target;
                    if (!t || typeof t.closest !== 'function') return;
                    const exportBtn = t.closest('[data-ms365-backup="export"], #browserBackupExport');
                    if (exportBtn) {
                        // Schon direkt gebunden → nicht doppelt
                        if (exportBtn.dataset.ms365BackupBound === '1') return;
                        ev.preventDefault();
                        ev.stopPropagation();
                        onExportClick(ev);
                        return;
                    }
                    const importBtn = t.closest('[data-ms365-backup="import"]');
                    if (importBtn) {
                        if (importBtn.dataset.ms365BackupBound === '1') return;
                        onImportClick(ev);
                        return;
                    }
                    const resetBtn = t.closest('[data-ms365-backup="reset"]');
                    if (resetBtn) {
                        if (resetBtn.dataset.ms365BackupBound === '1') return;
                        onResetClick(ev);
                    }
                },
                true
            );
        }
        refreshBackupReminder();
    }

    function mergeLocalStoragePatch(keysObj, storage) {
        const patch = keysObj && typeof keysObj === 'object' ? keysObj : {};
        return applyBackup(
            {
                kind: KIND,
                version: VERSION,
                localStorage: patch,
                sessionStorage: {}
            },
            storage,
            { replace: false }
        );
    }

    window.ms365BrowserBackup = {
        KIND: KIND,
        VERSION: VERSION,
        /** Alias auf window.ms365StorageRegister (c7). */
        STORAGE_REGISTER: reg,
        STORAGE_CATALOG: STORAGE_CATALOG,
        INDEXED_DB_CATALOG: INDEXED_DB_CATALOG,
        isAuthKey: isAuthKey,
        isAppStorageKey: isAppStorageKey,
        isBackupPayload: isBackupPayload,
        isLegacyAppDataPayload: isLegacyAppDataPayload,
        listAppKeys: listAppKeys,
        collectLocalStorage: collectLocalStorage,
        collectSessionStorage: collectSessionStorage,
        collectIndexedDb: collectIndexedDb,
        verifyAppliedBackup: verifyAppliedBackup,
        verifyIndexedDb: verifyIndexedDb,
        contentFingerprint: contentFingerprint,
        notifyLocalDataChanged: notifyLocalDataChanged,
        buildBackup: buildBackup,
        buildBackupAsync: buildBackupAsync,
        syncStorageBeforeBackup: syncStorageBeforeBackup,
        buildInventory: buildInventory,
        buildCriticalCoverage: buildCriticalCoverage,
        postImportNormalize: postImportNormalize,
        applyBackup: applyBackup,
        applyBackupAsync: applyBackupAsync,
        applyIndexedDb: applyIndexedDb,
        importPayload: importPayload,
        mergeLocalStoragePatch: mergeLocalStoragePatch,
        backupFilename: backupFilename,
        downloadBackup: downloadBackup,
        importFile: importFile,
        clearAllAppData: clearAllAppData,
        resetAllAppData: resetAllAppData,
        bindUi: bindUi
    };

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', bindUi);
    } else {
        bindUi();
    }
})();
