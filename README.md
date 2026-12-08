# roHD

## Instalare

1. Descarcă fișierul `roHD.zip` si fișierul `setup.bat` din acest repository.
2. Deschide folderul unde ai descărcat fișierele.
3. Trage fișierul `roHD.zip` peste `setup.bat` (drag & drop).
4. Așteaptă ca instalarea să se finalizeze.

## Dezinstalare

dublu clic pe setup.bat. Atentie: se sterg toate fisierele cu exceptia bazelor de date dispozitii.txt si hotarari.txt

## Actualizare

Identic cu #**Instalare**#

bazele de date dispozitii.txt si hotarari.txt raman neatinse (nu se modifica)

## Cerințe

- Microsoft Word
- Windows

## Fișiere

- `roHD.zip` — arhiva care se instalează prin `setup.bat`
- `setup.bat` — scriptul de instalare/dezinstalare/actualizare
- celelalte fisiere sunt deja existente in arhiva roHD.zip publicate doar ca backup

# roDisp: aplicație Word pentru dispozițiile primarului

**Fișier:** `roDisp.docm` (document Word cu macro-uri VBA)
**Scop:** completarea, salvarea, generarea în PDF, arhivarea și trimiterea prin email a dispozițiilor emise de primărie (dispoziții normative și individuale, proiecte de dispoziție, referate și adrese de înaintare).

---

## 1. Prezentare generală

roDisp arată ca un formular Word, dar funcționează ca o mică aplicație:

- **Formularul** este un document Word cu *content controls* (câmpuri editabile cu un tag, de exemplu `nr`, `data`, `titlu`). Valorile introduse se completează automat în șabloanele de dispoziție.
- **Baza de date** este un fișier text simplu, `dispozitii.txt`, aflat lângă document. Fiecare dispoziție este o linie.
- **Generarea PDF** creează dispozițiile, proiectele, referatele și GRPD-urile din șabloane Word.
- **Salvarea online** copiază PDF-urile în Google Drive sau OneDrive, dacă sunt instalate.
- **Email** pregătește un fișier `Post.ini` și lansează programul `word\roMail.exe`, care trimite mesajul.
- **Ribbon-ul** este un tab propriu, *roDispozitii*, cu butoane grupate. Celelalte taburi Word sunt ascunse.

---

## 2. Structura fișierelor

Documentul trebuie păstrat într-un folder de lucru, de exemplu:

```
<folder_aplicatie>\
├── roDisp.docm              ← formularul
├── dispozitii.txt           ← baza de date (creată automat)
├── config.ini               ← setările aplicației
├── Post.ini                 ← generat temporar la trimiterea email
├── word\
│   ├── roMail.exe           ← programul de trimitere email
│   ├── dispoN.docx          ← șablon dispoziție normativă
│   ├── dispoN_pr.docx       ← șablon proiect normativ
│   ├── dispoI.docx          ← șablon dispoziție individuală
│   ├── dispoI_pr.docx       ← șablon proiect individual
│   └── dispoRef.docx        ← șablon referat
└── ...
```

Fișierele PDF se salvează în subfoldere după act și an (de exemplu `Dispozitiile Autoritatii Executive\<an>\`). Actele sunt:

| Folder | Conținut |
|---|---|
| Dispozitiile Autoritatii Executive | Dispoziția (publică) |
| Proiectele de dispozitii ale autoritatii executive | Proiectul de dispoziție (public) |
| GRPD | Dispoziția individuală, versiunea anonimizată (privat) |
| ProiecteGRPD | Proiectul individual, anonimizat (privat) |
| Referate | Referatul de aprobare (public) |
| Adrese | Adresa de înaintare (public) |

Numele fișierului are forma `Dispozitia nr.NNN-AAAA <titlu>.pdf`, de exemplu `Dispozitia nr.012-2026 ...pdf`.

---

## 3. Interfața (tabul roDispozitii)

### Grupul „Introducere Date"
| Buton | Ce face |
|---|---|
| **Adauga nou** | Golește formularul pentru o dispoziție nouă. |
| **Caut in arhiva** | Deschide fereastra de căutare și editare în arhiva din `dispozitii.txt`. |
| **Import** | Preia textul dintr-un fișier Word sau PDF (inclusiv scanat) și completează titlul, legislația și articolele. |
| **Cauta pe internet** | Deschide în browser o căutare Google cu „legislatie dispozitie primar" plus titlul. |

### Grupul „Acțiuni"
| Buton | Ce face |
|---|---|
| **Generare** | Verifică câmpurile obligatorii, salvează în baza de date și generează toate PDF-urile. |

### Grupul „Documente"
| Buton | Ce face |
|---|---|
| **Dispozitie** / **Proiect Dispozitie** | Deschide PDF-ul sau îl trimite direct la imprimantă. |
| **Dispozitie GRPD** / **Proiect GRPD** | Același lucru, dar doar pentru dispoziții de tip *Individual*. |
| **Referat** | Deschide referatul. |
| **Tiparesc toate PDF** | Trimite la imprimantă toate PDF-urile dispoziției curente. |
| **Deschid toate PDF** | Deschide toate PDF-urile dispoziției curente. |

### Grupul „Publicare"
| Buton | Ce face |
|---|---|
| **Adresa PJT** | Creează adresa de înaintare pentru un interval de dispoziții (câmpurile „De la" și „Pana la"). |
| **Publicare pe site** | Trimite prin email dispoziția către adresa de publicare pe site-ul WordPress. |
| **Email** | Trimite dispoziția, proiectul și referatul către consilieri. |

### Meniul „Dosare"
- **Dosar dispozitii**: deschide folderul local cu PDF-urile.
- **online Drive**: deschide folderul local sincronizat cu Google Drive sau OneDrive.
- **Monitorul Oficial Local**: deschide pagina de internet a instituției.

### Meniul „Setări"
- **Modific denumiri**: deschide formularul de editare a setărilor din `config.ini`.
- **Regenerare dispozitii**: apelează procedura de tipărire pe interval (`PrintRange`).

### Grupul „Închid"
- **Inchid**: închide aplicația fără să salveze modificările Word.

---

## 4. Câmpurile formularului

| Tag | Descriere | Obligatoriu |
|---|---|---|
| `nr` | Numărul dispoziției (numai cifre) | Da |
| `data` | Data emiterii (format zi.lună.an) | Da |
| `titlu` | Titlul dispoziției | Da |
| `legislatie` | Temeiul legal | Da |
| `articole` | Textul articolelor | Da |
| `articole_GRPD` | Versiunea anonimizată a articolelor (se completează automat la tipul Individual) | Da, la tip Individual |
| `tip` | Normativ, Individual sau Abrogat | Da |
| `compartiment` | Compartimentul emitent (listă din `config.ini`) | Da |
| `numecomp` | Numele reprezentantului compartimentului (se completează automat) | Nu |
| `nrpr` | Numărul proiectului (numai cifre) | Nu |
| `referat` | Textul referatului | Da |
| `anexe` | Anexe (se alege fișierul din calculator) | Nu |
| `loc`, `primar` | Localitatea și numele primarului, folosite în emailuri | Nu |
| `adresaPJT` | Lista dispozițiilor incluse în adresă (se completează automat) | Nu |

Câmpurile sunt validate la ieșire: numerele trebuie să fie cifre, datele trebuie să fie valide, iar comboboxurile au valori fixe.

---

## 5. Fluxul de lucru pas cu pas

### A. Dispoziție nouă
1. Deschideți `roDisp.docm` cu macro-urile activate.
2. Apăsați **Adauga nou** pentru un formular curat.
3. Completați câmpurile. Tabul trece automat prin câmpuri.
4. Alegeți **tip** (Normativ sau Individual) și **compartimentul**.
5. Apăsați **Generare**. Aplicația verifică datele, salvează în `dispozitii.txt`, generează PDF-urile și le copiază în cloud, dacă există.
6. Dacă numărul există deja, aplicația întreabă: *Suprascrie* sau *Adaugă cu primul număr liber*.

### B. Publicare și trimitere
1. Apăsați **Email** pentru consilieri sau **Publicare pe site** pentru WordPress.
2. Aplicația scrie `word\Post.ini` cu destinatarul, subiectul, mesajul și fișierul atașat.
3. Se lansează `roMail.exe`, care trimite mesajul.

### C. Abrogare
1. În câmpul **tip** alegeți *Abrogat*.
2. Aplicația redenumește PDF-urile existente cu sufixul de abrogare (`AbrogataName`) și le actualizează în cloud.
3. Înregistrarea din `dispozitii.txt` rămâne, dar primește tipul *Abrogat*.

### D. Adresă de înaintare
1. Introduceți numerele din câmpurile **De la** și **Pana la**.
2. Apăsați **Adresa PJT**. Aplicația găsește PDF-urile din interval și creează adresa.

### E. Import dintr-un document existent
1. Apăsați **Import** și alegeți fișierul Word sau PDF.
2. Aplicația extrage titlul, legislația și articolele. Textul este curățat (spații, linii goale, diacritice).
3. Verificați rezultatul înainte de **Generare**.

---

## 6. Baza de date `dispozitii.txt`

- Fișier text UTF-8, o linie pentru fiecare dispoziție.
- Câmpurile sunt separate prin `#`. Fiecare linie se termină cu `#`.
- Fiecare câmp are 11 poziții: nr, data, titlu, legislație, articole, articole GRPD, tip, nr. proiect, compartiment (index numeric), nr. și data referatului, referat.
- Enterurile din text sunt salvate ca `\n`.
- Limita este de 1000 de înregistrări.
- Căutarea și editarea se fac din **Caut in arhiva**. Ștergerea întregii arhive este posibilă, dar cere confirmare explicită.

**Atenție:** fișierul trebuie păstrat. Copia de siguranță se face automat în cloud, dar merită și o copie manuală periodică.

---

## 7. Salvarea online

- Aplicația detectează Google Drive sau OneDrive instalat și sincronizat.
- La deschidere, `dispozitii.txt` se copiază în cloud cu numele `dispozitii s<săptămâna>.txt`, deci există o copie săptămânală.
- PDF-urile publice (dispoziții, proiecte, referate) se copiază în folderele cloud corespunzătoare tipului de act.
- La închidere, se generează registrul anual al dispozițiilor (`registru dispozitii <an>.pdf`) și se copiază în cloud.
- Configurația cloud este în `config.ini`.

---

## 8. Email și publicare pe site

| Acțiune | Destinatar | Subiect (exemplu) |
|---|---|---|
| Email | adresa din `config.ini` la `[array] email` | `[consilieri] Dispozitia nr. 12/08.12.2026` |
| Publicare pe site | adresa din `config.ini` la `[array] wordpress` | `[public] Publicare online pentru Dispozitia nr. 12/08.12.2026` |

Mesajul este de forma: *Primarul comunei ..., ... , a emis Dispozitia nr. ...*

Programul `roMail.exe` trebuie să fie în folderul `word\`. Se citește `Post.ini` și se trimite emailul fără alte intervenții.

---

## 9. Anonimizare (GRPD)

Pentru dispozițiile de tip *Individual*, textul din `articole` este copiat în `articole_GRPD` și anonimizat automat:
- numele persoanelor sunt înlocuite;
- CNP-urile sunt șterse;
- domiciliile sunt înlocuite.

Anonimizarea se face prin expresii regulate și poate să nu prindă toate cazurile. Verificați mereu `articole_GRPD` înainte de generare.

---

## 10. Fișierul `config.ini`

| Secțiune | Cheie | Rol |
|---|---|---|
| `[general]` | `warn` | Afișează avertismentele Word (`da`/`nu`) |
| `[general]` | `depanare` | Export de depanare a codurilor VBA (`da`/`nu`) |
| `[array]` | `email` | Adresa consilierilor |
| `[array]` | `wordpress` | Adresa de publicare pe site |
| `[array]` | `google` | Setări Google |
| `[array]` | `online` | Setări online |
| `[array]` | `emol` | Adresa Monitorului Oficial Local |
| `[array]` | `lastdisp` | Ultima dispoziție emisă |
| `[combo]` | `compartiment` | Lista compartimentelor, de forma `Nume\|Reprezentant;...` |

---

## 11. Ce se întâmplă la deschidere și închidere

**La deschidere:**
- se încarcă `dispozitii.txt` în memorie;
- se face copia săptămânală în cloud;
- se verifică folderele și fișierele necesare; dacă lipsesc, aplicația se închide;
- se ascund taburile Word și rigla;
- se protejează toate câmpurile, ca utilizatorul să editeze doar câmpurile permise;
- se șterge `Post.ini` vechi.

**La închidere:**
- se generează registrul anual al dispozițiilor;
- se copiază registrul în cloud.

---

## 12. Puncte de atenție

1. **Macro-urile trebuie activate.** Fără ele, butoanele nu funcționează.
2. **Căile și numele sunt fixe.** Șabloanele trebuie să fie exact în folderul `word\`, cu numele din tabelul de la punctul 2.
3. **Aplicația se închide dacă lipsesc fișierele necesare** la deschidere. Verificați mesajele de eroare.
4. **Limita de 1000 de înregistrări** din baza de date. Dacă se atinge, este nevoie de o arhivare sau de extinderea codului.
5. **`roMail.exe` trebuie să existe** în `word\`. Altfel emailul nu pleacă.
6. **Butonul „Regenerare dispozitii"** apelează `PrintRange`, deci numele nu corespunde exact cu acțiunea. Verificați ce face înainte să-l folosiți.
7. **Căutarea pe internet** folosește textul „legislatie dispozitie primar" și nu se poate schimba fără modificarea codului.
8. **Anonimizarea GRPD** este automată, dar trebuie verificată manual.
9. **Copia cloud se face fără confirmare.** Dacă sincronizarea nu rulează, fișierele rămân doar local.

---

## 13. Rezumat rapid

1. Completați formularul (numărul, data, titlul, legislația, articolele, tipul, compartimentul).
2. **Generare**: salvează, creează PDF-urile și le copiază în cloud.
3. **Email** sau **Publicare pe site**: trimite dispoziția.
4. **Adresa PJT**: creează adresa pentru un interval de dispoziții.
5. **Abrogat**: marchează dispoziția și redenumește PDF-urile.
6. **Caut in arhiva**: găsește și editează dispozițiile existente.

# roHot: aplicație Word pentru hotărârile Consiliului Local

**Fișier:** `roHot.docm` (document Word cu macro-uri VBA)
**Scop:** pregătirea și gestionarea ședințelor Consiliului Local: proiecte de hotărâre, hotărâri adoptate pe baza votului consilierilor, dispoziția de convocare cu ordinea de zi, anunțul public, minuta, procesul-verbal, prezența și rapoartele anuale.

---

## 1. Prezentare generală

roHot funcționează ca roDisp, dar pentru activitatea consiliului:

- **Formularul** este un document Word cu *content controls* (câmpuri cu tag, de exemplu `nr`, `data`, `titlu`, `nrpr`, `tipsed`).
- **Baza de date** este fișierul text `hotarari.txt`, cu o linie pentru fiecare proiect sau hotărâre.
- **Votul** se înregistrează într-un tabel cu consilierii și se centralizează automat într-un text.
- **Documentele** se generează în PDF din șabloane: proiectul, hotărârea, varianta GRPD, referatul, convocatorul, anunțul, minuta și procesul-verbal.
- **Salvarea online** copiază fișierele în Google Drive sau OneDrive, dacă sunt instalate.
- **Email** pregătește `Post.ini` și lansează `word\roMail.exe`, pentru consilieri, pentru publicare pe site sau pentru anunțul public.
- **Ribbon-ul** este tabul *roHotarari*, cu butoane grupate.

Diferența față de roDisp: aici o ședință grupează mai multe proiecte, iar fiecare proiect trece printr-un vot înainte să devină hotărâre.

---

## 2. Structura fișierelor

```
<folder_aplicatie>\
├── roHot.docm               ← formularul
├── hotarari.txt             ← baza de date (creată automat)
├── dispozitii.txt           ← dispozițiile (convocarea se adaugă aici)
├── config.ini               ← setările aplicației
├── Post.ini                 ← generat temporar la trimiterea email
├── word\
│   ├── roMail.exe           ← programul de trimitere email
│   └── șabloanele Word ale documentelor (proiect, hotărâre, GRPD, referat, convocator, anunț, minută, PV)
└── ...
```

**Atenție:** convocatorul adaugă o linie în `dispozitii.txt` din același folder. Dacă folosiți și roDisp, cele două aplicații trebuie să lucreze cu același fișier, altfel dispoziția de convocare nu apare în arhiva de dispoziții.

### Folderele de lucru

| Folder | Conținut |
|---|---|
| Hotararile Autoritatii Deliberative | Hotărârile adoptate (publice) |
| Proiectele de hotarari ale autoritatii deliberative | Proiectele de hotărâre (publice) |
| GRPD | Varianta anonimizată a hotărârii individuale (privat) |
| ProiecteGRPD | Varianta anonimizată a proiectului individual (privat) |
| Referate | Referatele de aprobare (publice) |
| Adrese | Adresele de înaintare către Prefect (publice) |
| Anunturi publice | Anunțul public pentru proiectele de hotărâre (public) |
| Procese-verbale de sedinta | Procesele-verbale (public) |
| Minute de sedinta | Minutele ședinței |
| Sedinte CL\Sedinta din AAAA-LL-ZZ | Toate documentele unei ședințe, într-un subfolder cu data ședinței |

Numele fișierelor sunt de forma `Hotararea nr.NNN-AAAA <titlu>.pdf` sau `Proiect ... .pdf`.

---

## 3. Interfața (tabul roHotarari)

### Grupul „Introducere Date"
| Buton | Ce face |
|---|---|
| **Adauga nou** | Golește formularul pentru un proiect nou. |
| **Arhiva** | Deschide arhiva din `hotarari.txt` pentru căutare și editare. |
| **Import** | Preia textul dintr-un fișier Word sau PDF (inclusiv scanat). |
| **Internet** | Caută pe Google legislația pentru titlul curent. |

### Grupul „Acțiuni"
| Buton | Ce face |
|---|---|
| **+ Proiect** | Verifică datele, salvează proiectul și generează PDF-ul proiectului. |
| **+ Hotarare** | După vot, generează hotărârea, dar doar dacă proiectul există. |
| **+ Dispoziție** | Creează dispoziția de convocare cu ordinea de zi a ședinței și o salvează în `dispozitii.txt`. |

### Grupul „Documente" (meniul *Deschid PDF*)
| Buton | Ce face |
|---|---|
| **Hotărâre** | Deschide sau tipărește hotărârea. |
| **Proiect** | Deschide sau tipărește proiectul de hotărâre. |
| **Hotărâre GRPD** / **Proiect GRPD** | Doar pentru tipul *Individual*. |
| **Referat** | Deschide referatul. |
| **Tiparesc toate** | Tipărește toate PDF-urile pentru proiectul curent. |
| **Deschid toate PDF** | Deschide toate PDF-urile proiectului curent. |

### Grupul „Publicare"
| Buton | Ce face |
|---|---|
| **Adresă** | Creează adresa de înaintare către Prefect cu hotărârile din ședință. |
| **Anunț public** | Generează anunțul și îl trimite prin email pentru publicare. |
| **Postare site** | Trimite documentele ședinței pe adresa de publicare de pe site. |
| **Email** | Trimite documentele ședinței consilierilor. |

### Grupul „Dosare"
- **Dosar sedință**: deschide folderul ședinței curente.
- **Online Drive**: deschide folderul sincronizat cu Google Drive sau OneDrive.
- **Monitor local**: deschide pagina de internet a instituției.

### Grupul „Rezumate"
- **Minuta ședinței**: generează minuta și o copiază în cloud.
- **Proces verbal**: generează procesul-verbal și îl copiază în cloud, dacă există hotărâri generate.

### Grupul „Sinteze"
- **Prezență**: generează raportul lunar de prezență.
- **Raport anual**: generează raportul anual al hotărârilor.

### Grupul „Setări"
- **Modific Comisii**: deschide formularul pentru comisiile de specialitate.
- **Modific setări**: deschide formularul pentru consilieri, compartimente, inițiatori și alte liste din `config.ini`.
- **Refac PDF**: regenerează PDF-urile pentru un interval de numere (`PrintRange`).

### Grupul „Închid"
- **Inchid**: închide aplicația fără să salveze modificările Word.

---

## 4. Câmpurile formularului

| Tag | Descriere | Obligatoriu |
|---|---|---|
| `nr` | Numărul hotărârii (numai cifre) | Da |
| `nrpr` | Numărul proiectului (numai cifre) | Da |
| `data` | Data ședinței (zz.ll.aaaa) | Da |
| `ora` | Ora ședinței | Da (pentru convocare) |
| `tipsed` | Tipul ședinței (ordinară, extraordinară) | Da |
| `titlu` | Titlul proiectului | Da |
| `legislatie` | Temeiul legal | Da |
| `articole` | Textul articolelor | Da |
| `articole_GRPD` | Versiunea anonimizată a articolelor (la tipul Individual) | Da, la tip Individual |
| `tip` | Normativ sau Individual | Da |
| `init` și `numeinit` | Inițiatorul și numele acestuia (din combo) | Da |
| `raportor` și `numerap` | Raportorul și numele acestuia | Nu |
| `nrrap` | Numărul raportului | Nu |
| `comisie` și `prescom` | Comisia de specialitate și președintele comisiei | Da |
| `compartiment` și `numecomp` | Compartimentul emitent | Da |
| `datapr` | Data proiectului | Nu |
| `referat` | Textul referatului | Da |
| `anexe` | Anexe (se alege fișierul) | Nu |
| `majoritate` | Tipul majorității necesare (simplă, calificată, absolută) | Da |
| `sitvot` | Centralizarea voturilor (se completează automat) | Nu |
| `pres` | Președintele de ședință | Da |
| `nrdisp` | Numărul dispoziției de convocare (se propune automat) | Nu |
| `convoc` | Ordinea de zi (se completează automat) | Nu |
| `loc`, `primar`, `emol` | Localitatea, primarul și adresa Monitorului Oficial, folosite în documente | Nu |

Mai există un tabel cu cei 9 consilieri (etichetele `c1`–`c9`). Consilierii sunt citiți din `config.ini` și au câte un câmp de vot.

---

## 5. Fluxul de lucru pas cu pas

### A. Pregătirea ședinței
1. Deschideți `roHot.docm` cu macro-urile activate. Aplicația propune automat numărul dispoziției de convocare, adică ultima dispoziție + 1.
2. Pentru fiecare proiect de hotărâre, apăsați **Adauga nou**, completați câmpurile și apăsați **+ Proiect**.
3. Aplicația verifică numărul proiectului. Dacă nu este primul număr liber din an, vă propune corectarea.
4. Aplicația salvează proiectul în `hotarari.txt` și generează PDF-ul proiectului.
5. Repetați pentru toate proiectele ședinței. Ele vor apărea în ordinea de zi.

### B. Convocarea
1. Apăsați **+ Dispoziție**.
2. Aplicația construiește ordinea de zi din toate proiectele cu aceeași dată și textul convocării.
3. Se generează PDF-ul convocatorului și se adaugă o linie de tip *Normativ* în `dispozitii.txt`.
4. Apăsați **Anunț public** pentru publicarea anunțului. Apăsați **Email** pentru consilieri.

### C. Votul și hotărârea
1. Completați câmpul `majoritate` (tipul majorității necesare) pentru proiect. Butonul de explicație afișează articolul din Codul administrativ.
2. În tabelul consilierilor alegeți pentru fiecare consilier una dintre opțiunile: *pentru*, *impotriva*, *abtinere*, *nu delibereaza*, *nu voteaza*, *absent* sau *absent motivat*.
3. Aplicația centralizează voturile în câmpul `sitvot` (de exemplu „5 voturi Pentru, 1 voturi Impotriva, 1 voturi Abtinere, ...").
4. Apăsați **+ Hotarare**. Aplicația cere confirmarea rezultatului înainte să genereze hotărârea. Dacă proiectul nu există, nu generează nimic.

### D. Documentele de după ședință
1. **Minuta ședinței** pentru minută.
2. **Proces verbal** pentru procesul-verbal.
3. **Adresă** pentru înaintarea hotărârilor către Prefect.
4. **Dosar sedință** pentru a vedea toate documentele ședinței.

### E. Import dintr-un document existent
1. Apăsați **Import** și alegeți fișierul.
2. Aplicația extrage titlul, legislația și articolele.
3. Verificați rezultatul înainte de generare.

---

## 6. Baza de date `hotarari.txt`

- Fișier text UTF-8, o linie pentru fiecare proiect sau hotărâre.
- Câmpurile sunt separate prin `#`.
- Are 28 de câmpuri, printre care: data, ora, tipul ședinței, numărul și data proiectului, titlul, inițiatorul, raportorul, comisia, compartimentul, referatul, anexele, majoritatea, numărul dispoziției, starea votului și numărul hotărârii.
- Limita este de 10 000 de înregistrări.
- **Arhiva** permite căutarea și editarea. Un număr care există deja poate fi suprascris, sau se poate adăuga cu primul număr liber.

---

## 7. Salvarea online

- Aplicația detectează Google Drive sau OneDrive instalat și sincronizat.
- La deschidere, `hotarari.txt` se copiază în cloud cu numele `hotarari s<săptămâna>.txt`.
- PDF-urile publice (hotărâri, proiecte, referate, anunțuri, PV și minute) se copiază în folderele cloud corespunzătoare.
- La închidere se generează registrul anual (`registru hotarari <an>.pdf`) și se copiază în cloud.
- Cloud-ul se configurează în `config.ini`.

---

## 8. Email și publicare

| Acțiune | Destinatar | Subiect (exemplu) |
|---|---|---|
| Email | consilierii, adresa din `config.ini` | `Sedinta din 08.12.2026` |
| Postare site | adresa de publicare din `config.ini` | `[consilieri] Sedinta din 08.12.2026` |
| Anunț public | adresa de publicare din `config.ini` | `Anunt public 08.12.2026` |

Mesajele sunt generate automat și includ numele primarului și localitatea. Fișierul atașat este folderul ședinței, deci consilierii primesc toate documentele.

Programul `roMail.exe` trebuie să fie în folderul `word\`. Se citește `Post.ini` și se trimite emailul fără alte intervenții.

---

## 9. Anonimizare (GRPD)

Pentru proiectele de tip *Individual*, textul din `articole` este copiat în `articole_GRPD` și anonimizat automat: numele sunt înlocuite, CNP-urile sunt șterse și domiciliile sunt înlocuite. Anonimizarea se face prin expresii regulate și trebuie verificată mereu înainte de generare.

---

## 10. Fișierul `config.ini`

| Secțiune | Cheie | Rol |
|---|---|---|
| `[general]` | `warn` | Afișează avertismentele Word (`da`/`nu`) |
| `[general]` | `depanare` | Export de depanare a codurilor VBA (`da`/`nu`) |
| `[array]` | `email` | Adresa consilierilor |
| `[array]` | `wordpress` | Adresa de publicare pe site |
| `[array]` | `emol` | Adresa Monitorului Oficial Local |
| `[array]` | `lasthot` | Ultimul număr de hotărâre folosit |
| `[array]` | `lastdisp` | Ultimul număr de dispoziție folosit |
| `[array]` | `consilieri` | Lista consilierilor, separată prin `;` |
| `[array]` | `google`, `online` | Setări online |
| `[combo]` | `compartiment` | Compartimentele, de forma `Nume\|Reprezentant;...` |
| `[combo]` | `init`, `comisie`, `raportor` | Liste de inițiatori, comisii și raportori |
| `[general]` | `actualizare` | Reîncarcă listele combo din `config.ini` la deschidere (`da`/`nu`) |

---

## 11. Ce se întâmplă la deschidere și închidere

**La deschidere:**
- se verifică fișierele necesare, iar dacă lipsesc aplicația se închide;
- se încarcă `hotarari.txt` și se face copia săptămânală în cloud;
- se reîncarcă listele combo, dacă este activată actualizarea;
- se propune numărul dispoziției de convocare (`lastdisp` + 1);
- se completează automat președintele, comisia, raportorul și compartimentul;
- se protejează câmpurile și se ascund taburile Word;
- se șterge `Post.ini` vechi.

**La închidere:**
- se generează registrul anual al hotărârilor;
- se copiază registrul în cloud.

---

## 12. Reguli importante

1. **Nu se pot modifica hotărârile din anii anteriori.** Dacă data ședinței nu este în anul curent, aplicația propune data ultimei ședințe sau data de azi.
2. **Numărul proiectului se corectează automat** la primul număr disponibil, dacă utilizatorul acceptă.
3. **Hotărârea nu se poate genera fără proiect.**
4. **Votul trebuie completat înainte de hotărâre.** Rezultatul se confirmă înainte de generare.
5. **Majoritatea** se alege din listă: simplă (peste jumătate din consilierii prezenți), calificată (două treimi din consilierii în funcție) sau absolută (peste jumătate din consilierii în funcție).

---

## 13. Puncte de atenție

1. **Macro-urile trebuie activate.** Fără ele butoanele nu funcționează.
2. **Șabloanele trebuie să fie în folderul `word\`** cu numele așteptate de cod.
3. **Dispoziția de convocare se scrie în `dispozitii.txt`** din folderul aplicației. Dacă folosiți și roDisp, păstrați ambele aplicații în același folder.
4. **Textele legale sunt în cod.** Articolele citate din Codul administrativ (OUG 57/2019) și explicațiile despre majorități sunt scrise direct în VBA. Schimbările legislative cer modificarea codului.
5. **Limita de 10 000 de înregistrări** din `hotarari.txt`.
6. **Butonul „Refac PDF"** apelează `PrintRange`, deci regenerează un interval de numere, nu toate documentele.
7. **Anonimizarea GRPD** trebuie verificată manual.
8. **Copia cloud se face fără confirmare.** Dacă sincronizarea nu rulează, fișierele rămân doar local.
9. **`roMail.exe` trebuie să existe** în `word\`, altfel emailul nu pleacă.

---

## 14. Rezumat rapid

1. Pentru fiecare proiect: completați formularul și apăsați **+ Proiect**.
2. Pentru convocare: **+ Dispoziție**, apoi **Anunț public** și **Email**.
3. După ședință: completați majoritatea și votul pentru fiecare consilier, apoi **+ Hotarare**.
4. Documentele finale: **Minuta ședinței**, **Proces verbal**, **Adresă**.
5. Arhiva și căutarea: **Arhiva**.
