# BMB / Bildungsportal – Nachfassen Ticket #12337

**Stand:** 2026-12-06  
**Ticket:** #12337 (eingereicht 2026-09-28 über https://bip.gv.at/support)  
**Anwendung:** MS365-Schul-Tools  
**Partner:** Kurt Söser / #kurtrocks.edu.innovation  

Verwandt: [`edtech-bmb-einreichung-todo.md`](./edtech-bmb-einreichung-todo.md) · [`edtech-bildungsportal-stammdatenanbindung.md`](./edtech-bildungsportal-stammdatenanbindung.md) · Screenshots: [`edtech-bip-screenshots/`](./edtech-bip-screenshots/)

**Hintergrund (Antwort Bildungsportal ~29.09.2026):**  
SSO über Bildungsportal ist Grundvoraussetzung; Hinweis auf Projekt **ID Push** (BIP-Nutzerkonto ↔ schulische Infrastruktur / Microsoft-Cloud) – Doppelentwicklungen vermeiden.

---

## 1. Antwort-Mail an support@bildung.gv.at (kopieren)

> Betreff: Re: Ticket #12337 – MS365-Schul-Tools: SSO-Zusage, Abgrenzung ID Push, aktualisierter Anwendungsstand  
>  
> Sehr geehrtes Bildungsportal-Team,  
>  
> vielen Dank für Ihre Rückmeldung vom September zu Ticket **#12337** und den Hinweis auf die SSO-Voraussetzung sowie auf das Vorhaben **ID Push**.  
>  
> **1) Single Sign-On (Bildungsportal-SSO)**  
> Ich nehme die Anforderung ausdrücklich an: Die Teilnahme am Bildungsportal setzt die Anmeldung via **Bildungsportal-SSO** voraus. In meiner Erstfassung war Anhang E (SSO) noch nicht beantragt – das hole ich nach.  
> MS365-Schul-Tools läuft heute bereits mit Microsoft-Anmeldung im jeweiligen Schul-Tenant (MSAL / Microsoft Graph). Bildungsportal-SSO soll ergänzend als Einstieg aus dem Portal (Dashboard / Partneranwendung) dienen.  
> Ich bitte um die aktuelle technische Dokumentation bzw. Freigabe zur Integration in der **Q-Umgebung** (Client-IDs, Redirect-URIs, Testkonten) sowie um die Bestätigung, welche Unterlagen zu Anhang E ich nachreichen soll.  
>  
> **2) Abgrenzung zu ID Push – keine Doppelentwicklung**  
> Den Hinweis zu ID Push nehme ich sehr ernst. Mein Ziel ist **nicht**, die Synchronisation von Bildungsportal-Nutzerkonten in Active Directory / Microsoft Entra bzw. die zentrale Identitäts- und Kennwortpflege nachzubauen.  
> ID Push bleibt aus meiner Sicht der richtige Weg für **Konten und Anmeldedaten** in der schulischen Infrastruktur und in weiterer Folge in der Microsoft-Cloud.  
> Mit MS365-Schul-Tools setze ich dort an, wo Schulen **nach** vorhandenen Microsoft-365-Konten konkrete Strukturen und **schulische Abläufe** brauchen – ohne Excel-/WebUntis-Exporte als Dauerlösung für Stammdaten.  
>  
> **3) Aktualisierter Anwendungsstand (seit der Einreichung)**  
> Seit Ende September habe ich die Anwendung deutlich über die reine Gruppenanlage hinaus weiterentwickelt. **MS365-Schul-Tools** (https://app.ms365.schule / https://ms365.schule) umfasst heute insbesondere:  
>  
> - **Fachliche Schulabläufe**, u. a. **Freistellungen** (Schüler:innen und Lehrkräfte), **Schulveranstaltungen / Schulaktivitäten**, Schularbeiten-Planer, Förderkurse, Projektwochen, Technik-Meldungen, Termine-Hub, Elternbrief, Einsammler, Krankmeldung, SRDP-Anmeldung, Schulsprecherwahl  
> - **Stammdaten & Schulstruktur** als Grundlage dafür: zentrale Stammdaten, Schul-Organigramm/Landkarte, Import-Playbooks (derzeit noch WebUntis/Sokrates/Dateien), Datenhygiene  
> - **Microsoft-365-Strukturpflege:** Klassen-, Lehrer-, Verwaltungs- und Sammelgruppen, Kursteams, Mitgliedschafts- und Attributabgleiche  
>  
> **Datenspeicher – zentraler Punkt:**  
> Die **Listen und Fachdaten** (Freistellungen, Veranstaltungen, Anträge, Klassen-/Personenstammdaten nach dem Abgleich usw.) liegen **ausschließlich im Microsoft-365-Tenant der jeweiligen Schule** (typischerweise SharePoint/Listen bzw. lokal im Browser der Schule bis zur Sicherung in deren Tenant).  
> **Bei mir persönlich / in meiner Infrastruktur werden diese Schul- und Schülerdaten nicht als Produkt-Datenbank gespeichert.** Es gibt keinen zentralen App-Stammdatenspeicher außerhalb des Schul-Tenants. Online-Aktionen laufen über Microsoft Graph **im Auftrag und im Tenant der Schule**. Den optionalen BIP-Abruf plane ich nur für den Abgleich in diesen schulischen Bestand – nicht als Datensammlung bei mir.  
>  
> **4) Beantragte Schnittstellen (unverändert / bestätigt)**  
> Ich beantrage weiterhin die Standardschnittstellen  
> **`local_eduportal_iface_readorgdata`** und **`local_eduportal_iface_readuserdata_v3`**  
> (optional **`local_eduportal_iface_searchuserdata_v3`**), Nutzertypen **`std`** und **`tch`**, schulbezogen über `orgids`.  
> Schreiben (`manageuserdata`) beantrage ich weiterhin **nicht**.  
> Neu bzw. nachzuziehen: **Bildungsportal-SSO (Anhang E)**. Widgets (Anhang C) sind für mich weiterhin optional / später.  
>  
> **5) Bitte um nächsten Schritt**  
> Könnten Sie mir bitte mitteilen:  
> 1. welche Unterlagen ich zu **SSO / Anhang E** konkret nachreichen soll,  
> 2. ob und wann ein Zugang zur **Q-Umgebung** (SSO + Read-APIs) möglich ist,  
> 3. ob bereits eine **fachliche Ansprechperson** zugewiesen ist bzw. ein kurzer Abstimmungstermin sinnvoll wäre – insbesondere zur sauberen Abgrenzung gegenüber **ID Push**?  
>  
> Für Rückfragen und einen Call bin ich jederzeit erreichbar.  
>  
> Mit freundlichen Grüßen  
> Kurt Söser  
> #kurtrocks.edu.innovation / MS365-Schul-Tools  
> Berggasse 75, 4400 Steyr  
> Tel. +43 670 1951157 · kontakt@kurtrocks.com  
> https://app.ms365.schule/hilfe.html  
> https://ms365.schule

---

## 2. Was du jetzt noch tun musst

1. [x] Antwort-Mail an **support@bildung.gv.at** gesendet (**2026-12-06**)  
2. Parallel mit ID Austria: Partner-Dashboard prüfen (App, Public Key, IP) – Tabelle unten.  
3. Infobox lesen (SSO-/Q-Hinweise), Notizen hier oder in der ToDo sichern.  
4. Auf BMB-Antwort warten → dann SSO-Doku + Q-Zugang; Anhang E nachziehen; Phase E abhaken.  
5. Screenshots für BIP/BMB liegen bereit: [`edtech-bip-screenshots/`](./edtech-bip-screenshots/) (Freistellung, Schulaktivitäten, Organigramm, Gruppen, Dashboard).  
6. Optional parallel (nicht blockierend): VPS mit fester IP / `backend/bip-api`-Skeleton – erst sinnvoll mit Q-Zugang oder klarer SSO-Doku.  
7. Merksatz: **ID Push ≠ unser Job** (Konten). **Unser Job** = Stammdaten lesen + M365-Strukturen/Werkzeuge + BIP-SSO.

---

## 3. Checkliste Onboarding (ID Austria)

Öffnen: https://bip.gv.at/edtech/onboarding

| Prüfpunkt | Erwartung | Notiz (hier eintragen) |
|-----------|-----------|------------------------|
| Partner angelegt | Organisation „edTech Partner“ sichtbar | |
| Anwendung | Name **MS365-Schul-Tools** | |
| Kurzbeschreibung | ggf. aktualisieren (Werkzeuge + SSO) | |
| Support | kontakt@kurtrocks.com / Hilfe-URL | |
| Logo | vorhanden | |
| Public Key (Schnittstellen) | PEM hinterlegt | [x] 2026-12-06 = lokal `bip-schnittstellen-public.pem` (exact match) |
| IP-Einschränkung | Übergang `86.56.206.76` oder VPS-IPv4 | [x] Übergang noch `86.56.206.76` |
| Screenshots | App-Bilder im Partnerprofil | [x] 2026-12-06 hochgeladen |
| SSO / Anhang E | nach Zusage beantragen / nachreichen | |
| Rechte | Kurt Söser berechtigt | |
| Schnittstellen-Status | beantragt / freigeschaltet? | |
| Umgebung | Q-Zugang / Credentials? | |

Public Key lokal (nicht ins Git):  
`%USERPROFILE%\.ms365schule-secrets\bip\bip-schnittstellen-public.pem`

---

## 4. Infobox / Tech-Doku

Öffnen nach Login: https://bip.gv.at/infobox

- [ ] SSO-Anbindung (Redirect, Client, Scopes)  
- [ ] Q-Base-URL / Credentials / Client-Hinweise  
- [ ] Partner-Key / IP-Whitelist / Basic Auth für Read-APIs  

Swagger (öffentlich, 2026-12-06 geprüft): https://www.bildung.gv.at/swagger/  
Bestätigt vorhanden: `readorgdata`, `readuserdata_v3`, `searchuserdata_v3` (Basic Auth).

---

## 5. Nach Feedback vom BMB dokumentieren

| Feld | Wert |
|------|------|
| Datum Antwort | |
| Ansprechperson / E-Mail | |
| SSO-Anforderung / Doku-Link | |
| Freigegebene Endpoints | |
| Freigegebene Usertypes | |
| Unterschriftenstatus Vertrag/AVV / Anhang E | |
| Q-Zugang / nächster Termin | |
| Hinweise zu ID Push | |
| Offene Nachforderungen | |

Dann: Anhang E nachreichen, Q-Zugang nutzen, Phase F (`backend/bip-api` + SSO-Login) starten.
