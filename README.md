# roHD

## Instalare

1. Descarcă fișierul `roHD.zip` din acest repository.
2. Deschide folderul unde ai descărcat fișierul.
3. Trage fișierul `roHD.zip` peste `setup.bat` (drag & drop).
4. Așteaptă ca instalarea să se finalizeze.

## Cerințe

- Microsoft Word
- Windows

## Fișiere

- `roHD.zip` — arhiva care se instalează prin `setup.bat`
- `setup.bat` — scriptul de instalare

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
