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
folder name language and archive folder (Documents/Property Archive). Settings > Setup opens it again.


PROCESSES (V2)
Every mediation is a process tied to a property, from the first contact to
the archive. Sale: Angariação, Contrato de mediação, Preparação,
Comercialização, Reserva e CPCV, Escritura, Fecho. Rent: the same up to
Comercialização, then Arrendamento and Fecho.

Four tabs: Processes, Documents, People, Settings.

Processes (home): one line per process with its stage (3/7 Preparação), the
next task and what needs attention: expired or expiring documents, overdue
tasks, a deed in the next 7 days, files waiting to be filed. Those come
first. Active / Closed switches to the closed processes. The search finds a
reference, address, owner, article or year.

+ New process: reference (your own), address, article and registry number
(with those the program recognises the property's documents by itself),
price, commission, owner. All folders of the process are created at once:
  Processos / REF-0123 - Rua da Liberdade 23 / 01 Angariação ... 07 Fecho
  plus Fotografias and Identificação, used in every stage.

Organize an old process: the same form, with the stage it reached. The
tasks of the earlier stages are marked done; drop the old files in and
close it.

THE PROCESS SCREEN
Stage tabs along the top. Each stage shows the documents it asks for
(OK, missing, expires soon, expired, not applicable, later), its tasks
with due dates, and the other documents filed in it. On the right: drop
zone, people (owner, buyer, tenant, notary, bank, lawyer), key dates (CPCV,
deed), notes, history. "Next" moves the process to the following stage.
Filing a document of a later stage moves the process there by itself (a
CPCV: Reserva e CPCV). It never moves back by itself.

FILING DOCUMENTS
- Inside a process: drop files on its drop zone or click Add documents. They
  belong to that process at once and the "Por arquivar" screen opens: what the
  program recognised is already on its line, the rest waits on the left.
  One click shows a file large on the left, a double click opens it with
  every field. Select one or several (Ctrl or Shift) and click the line where
  they go, or drag them. "Arquivar tudo" files everything.
- In the inbox: one click on a line shows the file on the right, a double
  click opens it large. Ctrl click or Shift click ticks several lines. When
  you change the process or the document on a ticked line while others are
  ticked, the program asks: this file only, or all the ticked ones.
- Anywhere else (window, Add files on the Processes tab, scanner folder): the
  program recognises the process from the article, registry number,
  reference or address. When it cannot, it asks once for the whole batch:
  which process, a new one, or decide one by one. Files still without a
  process wait under "n files without a process" on the Processes tab:
  select them and click their process.
- Images with no text are photos, kept as JPG, named REF-0123_001.jpg,
  _002... An image that looks like a scanned page waits to be identified.
- A document with no date takes the file's date (shown in grey). No
  valid-until date is worked out from it.
- Invoices: the commission invoice (AT QR code, issued by your company) is
  filed in the process (Fecho). The business accounting belongs in Invoice
  Archive.

VIEWING
Click any document: it opens large. The arrows (on screen or on the
keyboard) go through the list it was opened from: all the photos of the
process, the search results, a person's documents. Zoom with Ctrl + mouse
wheel, a trackpad pinch, a double click, or + and -; drag to move around.
Open in its program, Save a copy (anywhere, for example to attach it to an
email), Print.

DOCUMENTS
Every filed document. One search box finds the kind of document, process,
person, number, file name and the words inside the documents. Filters by
process, person, kind (also the buttons under the search), year and month.
Double click opens the viewer. Tick documents and Export selected, or
Export this list: a ZIP, in folders by process.

PEOPLE
Click a person: details, the processes they are in, and every document of
those processes, theirs first (identification, and documents with their name
or tax number, green dot). Export their documents as a ZIP.

VALIDITY AND WARNINGS
The valid-until date is read from the document when it is printed on it.
Otherwise the program proposes one: certidão permanente 6 months, caderneta
predial 12 months, certificado energético 10 years (housing). Always check it
against the document. Settings > Processes sets how many days before.

CLOSING
Close and archive (Fecho) or Withdraw: the whole folder moves to
  Arquivo / 2026 / REF-0123 - ...
with the final dossier zip (documents, checklist in Excel) inside. Closed
processes are under Processes > Closed and can be reopened.

TWO PEOPLE, ONE COMPUTER
Settings > Processes > Who works in the program: with names there, the top
bar asks who is working, and every task, note and filed document records the
name. The archive must not be opened from two computers at the same time.

SETTINGS > PROCESSES
Documents each stage asks for and the tasks it starts with (changed tasks
apply to new processes), warning days, document name pattern, users.
These lists are a starting point, not legal advice: what the notary, the bank
or the buyer's lawyer asks for decides.

FROM V1
On the first start of V2 the V1 properties become processes (stage from
their status, owner as a person) and their documents move from Imóveis/ to
Processos/. Nothing is deleted; every move is in the history.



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
