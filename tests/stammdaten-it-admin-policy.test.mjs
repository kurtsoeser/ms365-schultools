import { describe, expect, it } from 'vitest';
import {
    isItStorageAdminPersona
} from '../src/shared/stammdaten-it-admin-policy.js';

describe('IT-Sicherung nur für IT-Admins', () => {
    it('erkennt IT-Rollen', () => {
        expect(isItStorageAdminPersona({ loggedIn: true, isIt: true })).toBe(true);
        expect(isItStorageAdminPersona({ loggedIn: true, designatedSchoolIt: true })).toBe(true);
        expect(isItStorageAdminPersona({ loggedIn: true, globalAdmin: true })).toBe(true);
        expect(isItStorageAdminPersona({ loggedIn: true, operator: true })).toBe(true);
    });

    it('sperrt Lehrkräfte, Schüler und unbekannte Konten', () => {
        expect(isItStorageAdminPersona({ loggedIn: true, isLehrer: true })).toBe(false);
        expect(isItStorageAdminPersona({ loggedIn: true, isSchueler: true })).toBe(false);
        expect(isItStorageAdminPersona({ loggedIn: true, unknownUser: true })).toBe(false);
        expect(isItStorageAdminPersona({ loggedIn: false, isIt: true })).toBe(false);
        expect(isItStorageAdminPersona(null)).toBe(false);
    });
});
