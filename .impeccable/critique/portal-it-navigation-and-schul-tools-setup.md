---
target: Portal/IT navigation and Schul-Tools setup
total_score: 21
max_score: 40
na_heuristics:
p0_count: 3
p1_count: 4
---

# Portal/IT Navigation and Schul-Tools Setup

## Design Health Score

| # | Heuristic | Score | Key Issue |
|---|---|---:|---|
| 1 | Visibility of system status | 2 | Working mode, app role and setup/app page are shown separately but not as one context. |
| 2 | Match system / real world | 3 | School terminology fits; IT/Portal/Persona labels overlap. |
| 3 | User control and freedom | 2 | Back targets and shell transitions are not always explicit. |
| 4 | Consistency and standards | 2 | Header, account menu and app role use different visual/semantic concepts. |
| 5 | Error prevention | 2 | Role and preview switches can occur without a consequence explanation. |
| 6 | Recognition rather than recall | 2 | Setup/app pairing is mostly implicit. |
| 7 | Flexibility and efficiency | 3 | Rails, search and setup steps support repeat use. |
| 8 | Aesthetic and minimalist design | 2 | Persistent navigation, role chips and breadcrumbs compete for attention. |
| 9 | Error recovery | 2 | Back destinations vary by shell and setup/page state. |
| 10 | Help and documentation | 1 | Portal, IT, app role and preview concepts are not explained visibly. |

**Gesamt:** 21/40

## Design-Specificity Verdict

Technically specific and conceptually useful. It is not yet a coherent first-timer mental model.

The core strength is the existing separation of:

- Portal versus IT,
- app role versus account identity,
- app page versus setup page,
- active rail versus breadcrumb.

The main weakness is that these dimensions are visually independent and can send mixed signals.

## Overall Impression

The architecture is capable, but users must infer too much. The interface should present one persistent context strip and two explicit paired workflows: application and setup.

## Priority Issues

1. **P0 — Context hierarchy**
   Show one persistent context line: working mode, app role, setup/app view.

2. **P0 — Dual-role clarity**
   An IT+KV user needs both identities, with the app role explicitly selected or clearly indicated.

3. **P0 — Setup/app pairing**
   Setup and app pages need explicit paired actions and stable page-specific active state.

4. **P1 — Schul-Tools Setup naming**
   The category is renamed consistently, while the entry labels clarify setup/list/automation roles.

5. **P1 — Portal/IT switching**
   Add consequence text and a direct target, not only a two-button shell switch.

## Iteration 1

- Add a persistent context status.
- Add explicit `Zur Anwendung` / `Zum Setup` controls.
- Separate context dimensions: working mode, app role, current view.
- Restore the app role on the Portal when switching back from IT.
- Mark preview states visibly.
- Replace ambiguous back labels with exact destinations.

## Iteration 2

- Reduce IT category breadth.
- Put Playbooks after setup tasks or in an explicit guidance area.
- Increase touch targets to 44px for primary controls.
- Improve tab semantics and arrow-key navigation.
- Add setup route completeness for all app pairs.
- Add first-run guidance for the Portal/IT distinction.

## Technical Evidence

- Portal/IT shell state: `dashboard-layout-mode.js`
- Switcher: `dashboard-auth-menu-policy.js`
- Setup/app routing: `portal-app-link.js`
- Portal rail: `portal-workspace-shell.js`
- IT rail: `it-workspace-shell.js`
- App role: `app-role-chrome.js`
- Setup catalog: `it-nav-catalog.js`

## Open Risks

- Stale full-IT state may win before persona resolution.
- SharePoint-list setup routes may fall out of app/setup mapping.
- Student preview can appear active without a persistent preview banner.
- Setup tab semantics need keyboard review.
