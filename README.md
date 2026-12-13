# Βεβαίωση Παραλαβής B2G (UBL 2.1 → DOCX)

Αυτόνομη επέκταση περιηγητή (**Chrome**, **Microsoft Edge** & **Firefox**, Manifest V3) σε καθαρή client-side JavaScript (χωρίς backend server) που διαβάζει ελληνικά B2G ηλεκτρονικά τιμολόγια σε μορφή **UBL 2.1 XML**, εμπλουτίζει τα στοιχεία σύμβασης από το **ΚΗΜΔΗΣ Open Data API** και παράγει έτοιμη βεβαίωση παραλαβής σε Word (`.docx`).

## Δυνατότητες
- **Αυτόματη ανάγνωση από την ενεργή καρτέλα:** Εντοπίζει τον σύνδεσμο λήψης UBL 2.1 XML (π.χ. Epsilon Digital / `Save as UBL 2.1` / `fileType=4`) και ανακτά το XML μέσα από τη συνεδρία της σελίδας (`credentials: 'include'`).
- **Τοπικό αρχείο `.xml` (Fallback):** Υποστήριξη Drag & Drop ή επιλογής αρχείου UBL 2.1 XML.
- **Εμπλουτισμός από ΚΗΜΔΗΣ Open Data API:** Ανάκτηση τίτλου, αριθμού σύμβασης και είδους (Προμήθεια/Υπηρεσία) από το `cerpp.eprocurement.gov.gr`, με τοπική cache, αυτόματο backoff σε `HTTP 429` και μη-δεσμευτική χειροκίνητη συμπλήρωση αν το ΚΗΜΔΗΣ δεν είναι διαθέσιμο ή πρόκειται για ανάθεση (`AWRD`).
- **Αυτόματος εντοπισμός τύπου:**
  - `SYMV` → *σύμβαση / σύμβασης*, `AWRD` → *ανάθεση / ανάθεσης*.
  - `Προμήθεια` (1 σελίδα — αφαίρεση 2ης σελίδας διατηρώντας το `<w:sectPr>`) vs `Υπηρεσία` (2 σελίδες), από ΚΗΜΔΗΣ → κωδικούς CPV → σειρά παραστατικού, με δυνατότητα χειροκίνητης παράκαμψης.
- **100% τοπική δημιουργία `.docx`:** Χρήση vendored `PizZip` + `DOMParser`/`XMLSerializer`, run-safe αντικατάσταση `{{...}}` placeholders, μορφοποιημένος πίνακας ειδών & συνόλων, και υποστήριξη προσαρμοσμένου υποδείγματος `.docx`.

## Δομή αποθετηρίου
```text
.
├── extension/            # Chrome & Microsoft Edge (Manifest V3)
├── extension-firefox/    # Mozilla Firefox (Manifest V3)
├── package_stores.py     # Δημιουργία έτοιμων .zip για Chrome Web Store, Edge & Firefox AMO
├── PRIVACY.md            # Πολιτική Απορρήτου (για store listings)
└── README.md
```

## Εγκατάσταση σε λειτουργία ανάπτυξης (Developer Mode)

### Google Chrome / Microsoft Edge
1. Ανοίξτε `chrome://extensions` (ή `edge://extensions`).
2. Ενεργοποιήστε το **Developer mode**.
3. Πατήστε **Load unpacked** και επιλέξτε τον φάκελο `extension/`.

### Mozilla Firefox
1. Ανοίξτε `about:debugging#/runtime/this-firefox`.
2. Πατήστε **Load Temporary Add-on…** και επιλέξτε το `extension-firefox/manifest.json`.

## Δημιουργία πακέτων για Stores (`.zip`)
```bash
python package_stores.py
```
Τα έτοιμα πακέτα παράγονται στον φάκελο `dist/`:
- `dist/paralavi-b2g-chrome-v<version>.zip` — για Chrome Web Store & Microsoft Edge Add-ons
- `dist/paralavi-b2g-firefox-v<version>.zip` — για Firefox Add-ons (AMO)

## Αποποίηση Ευθύνης
Η επέκταση παρέχεται «ως έχει» (AS IS) και λειτουργεί αποκλειστικά ως υποβοηθητικό εργαλείο σύνταξης εγγράφων. Ο χρήστης φέρει την αποκλειστική ευθύνη να ελέγχει προσεκτικά την ακρίβεια και πληρότητα όλων των στοιχείων (ποσά, περιγραφές, ΑΔΑΜ, στοιχεία σύμβασης, κείμενο βεβαίωσης) πριν την υπογραφή και υποβολή οποιουδήποτε παραγόμενου εγγράφου. Ο δημιουργός δεν φέρει καμία ευθύνη για τυχόν σφάλματα, παραλείψεις ή ανακρίβειες που προκύπτουν από τα αρχεία UBL XML, το ΚΗΜΔΗΣ ή το παραγόμενο `.docx`.

## Πολιτική Απορρήτου
Δείτε το [PRIVACY.md](PRIVACY.md). Όλη η επεξεργασία γίνεται τοπικά στον περιηγητή σας.
