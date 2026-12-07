/**
 * Demo-Stammdaten für Landing-/Release-Screenshots (IT-Admin-Tabellen).
 * Wird von capture-landing-screens.mjs in localStorage geschrieben.
 */

const YEAR = '2026/27';

export function landingShotAppDataV2() {
  return {
    version: 4,
    core: {
      schoolName: 'MS Musterstadt',
      domain: 'schule.demo',
      verifiedEmailDomains: ['schule.demo'],
      subjects: [
        { code: 'D', name: 'Deutsch' },
        { code: 'M', name: 'Mathematik' },
        { code: 'E', name: 'Englisch' },
        { code: 'GW', name: 'Geografie und Wirtschaftskunde' },
        { code: 'INF', name: 'Informatik' }
      ],
      arges: [
        { code: 'ARGE-D', name: 'ARGE Deutsch', subjectCodes: ['D'] },
        { code: 'ARGE-M', name: 'ARGE Mathematik', subjectCodes: ['M'] }
      ],
      teachers: [
        { code: 'MU', name: 'Maria Müller', email: 'mueller@schule.demo' },
        { code: 'GR', name: 'Thomas Gruber', email: 'gruber@schule.demo' },
        { code: 'HO', name: 'Anna Hofmann', email: 'hofmann@schule.demo' },
        { code: 'WA', name: 'Peter Wagner', email: 'wagner@schule.demo' },
        { code: 'LE', name: 'Sophie Leitner', email: 'leitner@schule.demo' },
        { code: 'BI', name: 'Klaus Binder', email: 'binder@schule.demo' },
        { code: 'ST', name: 'Eva Steiner', email: 'steiner@schule.demo' },
        { code: 'KO', name: 'Lukas Moser', email: 'moser@schule.demo' }
      ],
      administration: [
        { name: 'Sabine Verwaltung', email: 'verwaltung@schule.demo' }
      ],
      admin: [{ name: 'IT Admin', email: 'it@schule.demo' }],
      adminRoles: [],
      verwaltungAudienceGroups: [],
      adminAudienceMemberships: [],
      sgaMode: 'group',
      sga: [
        { role: 'Lehrer', name: 'Maria Müller', email: 'mueller@schule.demo' },
        { role: 'Schueler', name: 'Ali Demo', email: 'ali.demo@schule.demo' }
      ],
      classTeams: []
    },
    years: {
      current: YEAR,
      byLabel: {
        [YEAR]: {
          classes: [
            { code: '1A', name: '1A', headEmail: 'mueller@schule.demo', headName: 'Maria Müller' },
            { code: '1B', name: '1B', headEmail: 'gruber@schule.demo', headName: 'Thomas Gruber' },
            { code: '2A', name: '2A', headEmail: 'hofmann@schule.demo', headName: 'Anna Hofmann' },
            { code: '2B', name: '2B', headEmail: 'wagner@schule.demo', headName: 'Peter Wagner' },
            { code: '3A', name: '3A', headEmail: 'leitner@schule.demo', headName: 'Sophie Leitner' },
            { code: '4A', name: '4A', headEmail: 'binder@schule.demo', headName: 'Klaus Binder' }
          ],
          students: [
            { name: 'Ali Demo', email: 'ali.demo@schule.demo', klasse: '1A', code: 'DEMOA' },
            { name: 'Ben Beispiel', email: 'ben.beispiel@schule.demo', klasse: '1A', code: 'BEISP' },
            { name: 'Carla Muster', email: 'carla.muster@schule.demo', klasse: '1B', code: 'MUSTE' },
            { name: 'David Schule', email: 'david.schule@schule.demo', klasse: '2A', code: 'SCHUL' },
            { name: 'Elena Probe', email: 'elena.probe@schule.demo', klasse: '2B', code: 'PROBE' },
            { name: 'Felix Test', email: 'felix.test@schule.demo', klasse: '3A', code: 'TESTF' },
            { name: 'Greta Sample', email: 'greta.sample@schule.demo', klasse: '3A', code: 'SAMPL' },
            { name: 'Hans Beispiel', email: 'hans.beispiel@schule.demo', klasse: '4A', code: 'BEISH' }
          ],
          guardians: [
            {
              name: 'Eltern Demo',
              email: 'eltern.demo@example.com',
              studentEmails: ['ali.demo@schule.demo']
            }
          ],
          studentCouncil: [
            { klasse: '3A', name: 'Felix Test', email: 'felix.test@schule.demo' }
          ],
          parentLists: [],
          unterrichtsbelegung: {
            updatedAt: '2026-12-07T10:00:00.000Z',
            yearPrefix: '2026',
            rows: [
              {
                klasse: '1A',
                lehrerCode: 'MU',
                lehrerEmail: 'mueller@schule.demo',
                lehrerName: 'Maria Müller',
                fach: 'Deutsch',
                teamName: '1A Deutsch'
              },
              {
                klasse: '1A',
                lehrerCode: 'GR',
                lehrerEmail: 'gruber@schule.demo',
                lehrerName: 'Thomas Gruber',
                fach: 'Mathematik',
                teamName: '1A Mathematik'
              },
              {
                klasse: '2A',
                lehrerCode: 'HO',
                lehrerEmail: 'hofmann@schule.demo',
                lehrerName: 'Anna Hofmann',
                fach: 'Englisch',
                teamName: '2A Englisch'
              }
            ]
          },
          classChats: null
        }
      }
    },
    structure: { rows: [], memberships: {}, settings: {} },
    tenant: { cache: { rows: [], users: [], loadedAt: '' } },
    match: { links: {} },
    setup: {
      wizardStep: 4,
      completedSteps: [1, 2, 3],
      finishedAt: null,
      lastVisitedAt: '2026-12-07T09:00:00.000Z',
      portalReleasedAt: '',
      schoolName: 'MS Musterstadt',
      domain: 'schule.demo',
      schoolCode: '123456',
      intranetSiteUrl: 'https://schule.demo.sharepoint.com/sites/Intranet',
      schoolProfile: {
        schoolCode: '123456',
        standort: 'Musterstadt',
        street: 'Schulplatz 1',
        postalCode: '1234',
        city: 'Musterstadt',
        country: 'Österreich',
        phone: '+43 1 234567',
        email: 'office@schule.demo',
        website: 'https://ms-musterstadt.schule.demo',
        direktion: 'Dir. Maria Beispiel',
        direktionEmail: 'direktion@schule.demo',
        schuladministration: 'Sabine Verwaltung',
        schuladministrationEmail: 'verwaltung@schule.demo',
        itM365Admin: 'IT Admin',
        itM365AdminEmail: 'it@schule.demo'
      }
    }
  };
}
