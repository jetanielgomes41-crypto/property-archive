PROPERTY ARCHIVE | by Eiger Visuals

What it does
Files the paperwork of a real estate mediation business. Every document of a
property (caderneta, certidão permanente, licença, certificado energético,
contrato de mediação, CPCV, escritura...) goes into that property's own folder,
renamed the same way every time, checked and locked. Each property shows which
documents it still needs and which ones expire soon. Invoices (commissions and
expenses) are read from their AT QR code, filed for the accountant and can be
linked to a process. Reports show income, expenses and a VAT estimate.


GETTING THE PROGRAM
The programs are built on GitHub every time the files here change.
Download them from this repository's Releases page, "Property Archive (latest)":
  Windows, easiest: PropertyArchive-V...-Setup-Windows.exe. Double-click it:
           it installs the program with its shortcuts, or updates the one
           already installed (data stays). Uninstall in Settings > Apps.
  Windows, as a folder: PropertyArchive-V...-FULL-Windows.zip (Extract All,
           run PropertyArchive.exe inside it; it offers to install itself)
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
Then "Your company": legal name, NIPC, AMI licence, head office, capital, registry,
insurance, dispute resolution entity, manager, and the prefix of the process
references (SAL gives SAL-2026-001). Written once, used by every contract.


PROCESSES
Every mediation is a process, from the first contact to the archive.
Venda: Angariação, Contrato de mediação, Preparação, Comercialização,
Reserva e CPCV, Escritura, Fecho. Arrendamento: the same up to
Comercialização, then Arrendamento and Fecho. Compra (working for the buyer):
Angariação do cliente, Contrato de mediação, Pesquisa e visitas, Reserva e
CPCV, Escritura, Fecho. Trespasse: Angariação, Contrato de mediação,
Preparação, Comercialização, Contrato-promessa, Trespasse, Comunicação ao
senhorio, Fecho.
References: SMI-VENDA-2026-001, one count per kind, starting again every
year. Settings > Kinds of process and references changes the letters and the
words, and adds kinds (Permuta, Terreno...) that follow the stages of an
existing kind.

Tabs: Processes, To identify, Documents, People, Settings.

Processes (home): one line per process with its stage (3/7 Preparação), the
next task and what needs attention: expired or expiring documents, overdue
tasks, a deed in the next 7 days, files waiting to be identified. Those come
first. Active / Closed switches to the closed processes. The search finds a
reference, address, owner, article or year.

+ New process: reference (the next one is proposed, SAL-2026-001...; it can be changed), address, article and registry number
(with those the program recognises the property's documents by itself),
price, commission, owner. All folders of the process are created at once:
  Processos / REF-0123 - Rua da Liberdade 23 / 01 Angariação ... 07 Fecho
  plus Fotografias and Identificação, used in every stage.

Organize an old process: the same form, with the stage it reached. The
tasks of the earlier stages are marked done; drop the old files in and
close it.

THE PROCESS SCREEN
Tabs along the top: one per stage (what it asks for, what is OK or missing,
its tasks), then Photos and videos, Identification, Expenses and Contracts.
Listings (right side): portal, the portal's ad code, link. Typing the ad code
in the process search finds the process.
Photos and videos: "Add photos and videos" opens the system's file window;
files of any size are copied (the originals stay where they are), with who
made them. Videos go to their own Vídeos folder and play in the viewer. A missing document has
"+ Add" next to it: the file chosen is that document, filed at once.
The stage moves by itself: when a document of a later stage is filed (a
CPCV: Reserva e CPCV) or when everything the current stage asks for is done.
"Change stage..." is there for the exceptions. A passed stage with documents
still missing shows its number in amber instead of a tick. On the right:
drop zone, people, key dates (CPCV, deed), notes, history.

GETTING DOCUMENTS IN
Drop files, or a whole folder, anywhere on the window or on a process, or
save them from the scanner app to the inbox folder. The program reads every
file, scans too (it reads the words on scanned pages by itself), and:
- files at once what it is sure about: the process (article, registry
  number, reference, or dropped inside that process) and the kind of
  document (its title, file name or folder name; a photo; an invoice with
  its AT QR code);
- splits by itself a scan holding several documents (a caderneta, a
  certidao and a CPCV scanned together), and the parts follow each other
  into the same process;
- learns: a caderneta or certidao filed in a process that had no article or
  registry number gives the process that number;
- puts the rest in "To identify": the file large, the process with its best
  guess, "Which document is it?" buttons, Enter files and goes to the next.
  Ctrl or Shift in the strip below selects several, and one click on a kind
  applies to all of them. "Split pages" for a PDF it did not split itself.
Everything filed automatically can be undone (Ctrl+Z) and corrected later in
the viewer (Correct: another kind, process or date).
- Images with no text are photos, kept as JPG, named REF-0123_001.jpg,
  _002... An image that looks like a scanned page waits to be identified.
- A document with no date takes the file's date (shown in grey). No
  valid-until date is worked out from it.
- Settings > Filing: turn off automatic filing to see every file first.

EXPENSES
Each process has an Expenses tab: expected commission (price x %),
expenses, and what is left. "Save expense" (fuel, a banner, photos...) with
or without the receipt. A supplier invoice dropped in a process (scan or
PDF, AT QR code) becomes an expense by itself: supplier, amount and date are
read from it. Export to Excel.
The commission invoice (issued by your company, "Fatura emitida") is an
income invoice of the process. Amounts are shown without VAT.

INVOICES (FATURAS TAB)
Every invoice, received or issued, with or without a process. Office rent,
phone or fuel go in with "Sem processo (fatura geral)". The AT QR code fills
supplier, NIF, number, date, total and VAT. Files go to
Contabilidade/Year/Month/Despesas or Receitas/<supplier or client>.
"Editar dados" corrects any field or links the invoice to a process.
Monthly zip for the accountant: the invoices of the month plus Resumo.xlsx.
Import from Invoice Archive: copies its invoices here once. Invoice Archive
itself is not changed; invoices already here are skipped.

REPORTS (RELATORIOS TAB)
Month, quarter or year: income, expenses, result, a chart per month, totals
per process and per category, and VAT per quarter (charged minus paid).
Export to Excel. The VAT figure is an estimate for the accountant: IVA and
Seguranca Social returns are filed on the government portals.

MANAGED RENTALS (RENDAS TAB)
Rentals the agency looks after for owners. Start one from a rental process
("Começar gestão") or with "Novo arrendamento gerido". Each month's rent is
marked paid, partly paid or late; the electronic rent receipt is issued by the
landlord on Portal das Finanças, the program only records that it was issued.
Expenses paid for the owner (condominium, repairs, insurance, IMI...) are added
by hand or as invoices (the QR code is read). "Relatório ao proprietário" makes
one numbered report per owner and period, in Word and PDF, with the agency's
header, in Arrendamentos geridos/Relatórios/<owner>. The report's wording and
look come from a Word template: Settings > Rentals. Rent and the owner's
expenses are the owner's money and never count as the agency's income or costs.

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


CONTRACTS (V3.1)
Settings > Contract models > Upload a Word model. The program reads the
document and finds every blank (_____, ....., [ ], {{ }}) and every box (☐).
On the check screen it shows the document on the right and, on the left, what
it thinks goes in each blank (company name, owner NIF, article, price, price in
words...). Correct what is wrong once and save; what is left as "write by hand"
is asked in the form every time.
Process > Contracts: Fill in next to a model. The form comes filled from the
process, the company and the people linked to it (owner, buyer); the page on
the right changes as you type. Generate Word writes the contract in the
process's folder with its number (001/2026...), and opens it. The register
(Contracts in the process, and Settings > Contract models > Register) lists
every contract made, with export to Excel.
The format of the model (fonts, bold, tables, logo) is kept: only the blanks
change.
The official mediation contract (CMI, Portaria 228/2018) is included since
V3.3, word for word from Diário da República, with its blanks mapped. The
agency must have sent it, filled with its data, to IMPIC (cmi@impic.pt) at
least 5 working days before first use. It is offered in sales, rentals and
trespasse; a buyer's mediation needs the agency's own approved model.
Each model says which kinds of process it is for; the Contracts tab shows
only those. A second model, Ficha de visita, is included and can be changed
in Word.

CONTRACTS WRITTEN BY THE PROGRAM (V4.2)
Besides the Word models, the program writes six contracts from its own
clauses, between the agency's clients:
- CPCV (contrato-promessa de compra e venda), seller and buyer from the
  process; mediation clause with the agency's name and AMI licence.
- Lease (arrendamento) between owner and tenant: pick the kind of property
  (room, flat, house, parking space, shop, storage, other) and the use; the
  clauses change. A management clause when the rent is paid to the agency.
- Lease management (gestão do arrendamento) between owner and agency: fee from
  the managed rental, rent transfers, repairs limit, reports.
- Lease termination (revogação, CC art. 1082): keys, rent owed, deposit.
- Promissory business transfer and business transfer (trespasse): deposit,
  landlord's notice and preference (CC art. 1112), staff, non-compete.
Each process shows the ones it needs in its Contracts tab: Sale and Purchase
the CPCV, Rental the management contract and the lease, Trespasse the promise
and the transfer. A managed rental has "Write contract" for the lease, the
management contract and the termination. The Contracts page has all six.
Every clause can be switched off, edited, moved, added, or saved to the
agency's clause library. A clause is never cut across two pages. The Word file
is numbered (CPV, ARR, GES, REV, PTR, TRP - 001/2026), filed in the process
or the rental (or Contratos), and "Use as base" starts the next one from it.
Warnings never block: missing use licence, CPCV signatures to certify in person
(CC art. 410(3)), deposit above 2 rents, landlord to notify in a trespasse.
The texts are a careful starting point, not legal advice: have a lawyer read
the first contract of each kind once.
Every Word, PDF and Excel document the program makes carries the agency's
logo on the left of the header (Settings > Your company > logo).
