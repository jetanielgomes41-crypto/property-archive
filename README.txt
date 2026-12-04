PROPERTY ARCHIVE | by Eiger Visuals

What it does
Files the paperwork of a real estate mediation business. Every document of a
property (caderneta, certidão permanente, licença, certificado energético,
contrato de mediação, CPCV, escritura...) goes into that property's own folder,
renamed the same way every time, checked and locked. Each property shows which
documents it still needs and which ones expire soon. Invoices (commissions and
expenses) are filed as in Invoice Archive and can be linked to a property.


GETTING THE PROGRAM
The programs are built on GitHub every time the files here change.
Download them from this repository's Releases page, "Property Archive (latest)":
  Windows: PropertyArchive-V...-FULL-Windows.zip (unzip it, keep the whole
           folder, run PropertyArchive.exe inside it)
  Mac: PropertyArchive-V...-FULL-Mac.zip (unzip it)
To build again by hand: Actions > Build Property Archive > Run workflow.

Windows, first start
"Windows protected your PC" may appear because the program is not signed.
Click More info > Run anyway. Only the first time. The program then offers to
install itself with shortcuts on the desktop and in the Start menu.
The downloaded folder is only read, never changed: keep it (or the zip) on a
USB stick or in the cloud to install the same version on another computer.

Mac, first start
The app is not signed by Apple, so macOS refuses it the first time.
Open System Settings > Privacy & Security, scroll down, click "Open Anyway"
next to Property Archive, then confirm. After that it opens normally.


UPDATES WITHOUT A NEW DOWNLOAD
Every release also has an UPDATE zip (Windows and Mac). Drag it onto the
program window, or Settings > Program > Install an update file, then Restart
now. An update older than the installed program is ignored, and a damaged
update falls back to the built-in files.


FIRST START
A setup page opens first: language, business name and tax number, date format,
folder name language, month folders and archive folder (Documents/Property
Archive). Settings > Setup opens it again.


PROPERTIES
Properties tab > + New property. The reference is your own (from your CRM or
the portal). Fill in the matrix article (artigo matricial) and the land
registry number (descrição predial) when you have them: with those the program
recognises the property's documents by itself.
Business: sale or rent. Status: listing in progress, on the market, reserved
(CPCV), sold / rented, withdrawn. Sold, rented and withdrawn properties stop
giving expiry warnings.


DAILY USE
1. Drop PDFs or scans onto the window, click + Add files, or let the scanner
   save into the inbox folder. From a property, "Add documents" files them
   straight to that property.
2. Every file is read on its own. The program works out whether it is a
   property document or an invoice (an AT QR code means an invoice), which
   document it is, the issue date and the valid-until date, and which property
   it belongs to (artigo, descrição, reference or address).
   Scans without text are filled by hand: choose the property and the
   document. "Property for the ticked files" sets one property on many rows.
   A document of a property that does not exist yet: choose "+ New property"
   in the list; the article and registry number already read are filled in.
3. File selected.
     Imóveis / REF-0123 - Rua da Liberdade 23 / 01 Imóvel / Certidão permanente_REF-0123_03-11-2026.pdf
   Folders inside each property: 01 Imóvel, 02 Proprietário, 03 Mediação,
   04 Negócio, 05 Outros.
   Invoices are filed twice, as in Invoice Archive:
     Contabilidade / 2026 / 11. Novembro / Despesas (or Receitas)
     Fornecedores (or Clientes) / name / 2026 / 11. Novembro


VALIDITY AND WARNINGS
The valid-until date is read from the document when it is printed on it.
Otherwise the program proposes one from the kind of document:
  certidão permanente 6 months, caderneta predial 12 months,
  certificado energético 10 years (housing).
Always check it against the document: large commercial buildings have 8-year
energy certificates, and some offices ask for a more recent caderneta.
A mediation contract or an ID card gets its end date by hand.
The Properties tab lists what expired or expires within 30 days (Settings >
Properties changes the number of days). The red number on the tab counts them.


CHECKLISTS
Each property shows the documents it needs (Settings > Properties sets the
list for sales and for rentals). A document that does not apply to one
property (no ficha técnica for a building licensed before 2004, no condominium
for a house) is marked "Not applicable" on that property. The CPCV is asked
for from "reserved", the deed and the lease from "sold / rented".
These lists are a starting point, not legal advice: what the notary, the bank
or the buyer's lawyer asks for decides.


DOSSIER
Properties tab > a property > Dossier zip: all its documents in their
folders, its invoices, and the document checklist in Excel. Ready for the
notary, the bank or the buyer's lawyer.


EXPORT FOR THE ACCOUNTANT
Export tab, as in Invoice Archive: invoices only, by month, quarter or year,
with the summary in Excel and CSV. Property documents never go in it.


NOTHING IS DELETED
Remove and Discard move files to the _Removed folder. Every filing, change,
removal and export is written to a history in the archive database.
"Check the archive" compares every file with the fingerprint taken when it
was filed. Changing a property's reference or address moves and renames its
documents; a file open in another program stays and moves on the next save.


PERSONAL DATA
Owner and client identification, contracts and bank papers are personal data
(GDPR). Keep the archive folder on this computer or an encrypted drive, keep
the backup somewhere equally safe, and delete what you no longer need to keep.


FOLDERS
Program data (settings, fonts, updates):
  Windows: %LOCALAPPDATA%\Programs\PropertyArchive (the installed program
           folder), also when the program runs from the downloaded folder
  Mac: ~/Library/Application Support/PropertyArchive
Archive: the folder chosen in Settings. Everything about the archive lives
inside it (_archive/archive.db holds the list and the history), so the
whole archive can be moved or restored by copying that one folder.

Fonts: Prosto One and Catamaran (SIL Open Font License) are built in.
Calibri is not free to redistribute, so Carlito (same measurements) is
used. To use your own Calibri, put its .ttf files in the fonts folder.
