# Property Archive versions

Each version says how to get it:
- Update file: computers that already have the program can drop the UPDATE file onto the window.
- Full install: the FULL download is needed (new outside component or a change to the launcher).

## V4.2.0
Main: The contracts of each process, written by the program
Install: Full install (Windows Setup file, Mac FULL zip). It adds a new program file, so an Update file is not enough. Archive and data stay
- Six contracts written from the program's own clauses: CPCV, lease (with a choice of kind of property and use), lease management between owner and agency, lease termination (CC art. 1082), promissory business transfer and business transfer (CC art. 1112)
- Each process's Contracts tab shows the ones it needs: Sale and Purchase the CPCV, Rental the management contract and the lease, Trespasse the promise and the transfer. A managed rental writes its lease, management contract and termination, filled from the owner, tenant, rent, deposit and fee. The Contracts page has a picker with all six
- Every clause can be switched off, edited, moved and new ones added; clauses refer to each other by number. Agency clause library. Live preview with blanks marked, legal warnings that never block
- Numbered CPV, ARR, GES, REV, PTR, TRP per year, filed in the process or the rental, recorded in the register with its data; "Use as base" starts a new contract from an old one
- Clauses are never cut in the middle: no paragraph breaks across two pages, a clause up to about a page moves whole to the next page, its title stays with its text, table rows never split. Applies to the Word models and the owner report too
- Every Excel file the program makes starts with the agency header: logo on the left, name, address and contacts on the right, landscape and fitted to the page width
- Fixed: after making a contract inside a process, the program went back to the process's first tab instead of Contracts
- Fixed: "Data do contrato-promessa" wrapped in the dates of a trespasse process

## V4.1.1
Main: One company, asked once
Install: Windows: double-click the Setup file, or drop the UPDATE zip onto the window. Mac: update file. Archive and data stay
- Settings had two cards called "Your company": the company of the invoices (name, tax number, accountant) and the agency's details for contracts. Now there is one: "Your company", edited in one form, with the accountant in it. The invoices, the accountant's zip and its Excel list follow it, so a placeholder name such as "A minha empresa" never reaches the accountant
- The name and tax number typed at the first start are also the agency's details: the company form no longer asks for them a second time
- The accountant's page no longer asks which company when there is only one
- Settings: the hidden Invoice Archive block is gone and the card is now just "Filing"

## V4.1.0
Main: Managed rentals and owner reports
Install: Windows: double-click the Setup file, or drop the UPDATE zip onto the window. Mac: update file. Archive and data stay
- New Rendas tab: every rental the agency looks after for owners. Rent of each month (paid, partly paid, late), with an alert when rent is late and when a lease is close to its end or its notice date. The tab shows how many rentals have rent in arrears
- Each rental has its page: the rent month by month ("Paga" marks it paid today; a click on a month changes amount, date and whether the receipt was issued), the owner's expenses and other income, the lease (owner, tenant, dates, deposit, fee, who receives the rent), its documents and the reports sent
- Owner report: choose the owner and the month, quarter or year. One numbered report for all of that owner's rentals: rent, expenses, management fee and VAT, and the amount to transfer (or what the owner owes, when the tenant pays the owner directly). Made in Word and PDF with the agency's header (logo on the left, contacts on the right), kept in Arrendamentos geridos/Relatórios/<owner>. The expense invoices can be added at the end of the PDF
- The report comes from a Word template in Settings > Rentals: download it, change wording, fonts or colours in Word, put it back. The fields in square brackets are filled in by the program
- A rental process has "Começar gestão": the managed rental starts with the owner, tenant, address and rent of the process. A rental can also be created without a process
- Documents of a rental (lease, condominium or repair invoices, proof of payment) go to the rental's folder. An invoice of an expense is read (QR code) and becomes an expense of the rental. In To identify, the rentals are in the same list as the processes
- Rent and the owner's expenses are the owner's money: they do not count in Faturas or Relatórios and do not go to the accountant. The management fee invoice, issued in the certified program, is the agency's income and can be linked to the rental
- People: an owner's or tenant's page lists their rentals, with the owner report button
- Layout: the top bar and the steps of a process fit any screen size without wrapping or hiding a tab. Faturas, Contratos and Relatórios use the full width; Settings and the accountant's page use two columns on a wide screen. Buttons, amounts and field labels no longer wrap
- Every version is now checked at six screen sizes (1024x640 to 2560x1440) before it is published

## V4.0.0
Main: Invoices and reports in the program
Install: Windows: double-click the Setup file, or drop the UPDATE zip onto the window. Mac: update file. Archive and data stay
- New Faturas tab: every invoice received or issued, by month, quarter or year, filtered by process, supplier or client. Totals for income, expenses and VAT. "Editar dados" fixes supplier, NIF, number, date, amount, VAT or links the invoice to a process
- Invoices are read from their AT QR code when they come in: supplier, NIF, number, date, total and VAT are filled in. A process is optional: office rent, phone or fuel are filed with no process
- Files go to Contabilidade/Year/Month/Despesas or Receitas, then the supplier or client folder
- Process expenses and commission invoices are now real invoices: "Despesa (fatura ou recibo)" and "Fatura emitida (comissão)". The process shows commission invoiced, expenses and what is left, without VAT. The "send to Invoice Archive" buttons are gone
- Monthly zip for the accountant, with the Excel list (Resumo.xlsx), from the Faturas tab
- New Relatórios tab: month, quarter or year. Income, expenses and result, a chart per month, per process and per category, and a VAT estimate per quarter (VAT charged minus VAT paid). Export to Excel. Amounts are without VAT where the VAT is known. The VAT figure is a guide for the accountant, not the return: IVA and Segurança Social are filed on the government portals
- Import from Invoice Archive (Faturas tab): copies every invoice from the Invoice Archive library into this program once. Invoice Archive itself is not changed, and invoices already here are skipped

## V3.4.3
Main: Windows Setup file
Install: Windows: double-click the Setup file (it updates the installed program, data stays). Or the update file as before. Mac: update file
- New download for Windows: PropertyArchive-V...-Setup-Windows.exe. One file, double-click: installs the program in its usual place with the Desktop and Start menu shortcuts, or updates the one already installed. No administrator rights. The program appears in Windows Settings > Apps, where it can be uninstalled (the archive and the program's data stay)
- The FULL zip and the UPDATE zip stay as they are: the update zip still installs from Settings > Program or by dropping it onto the window

## V3.4.2
Main: Update zip installs when dropped on the window
Install: update file. Settings > Program > Install an update (zip), then Restart now
- An UPDATE zip dragged onto the window installs the update, wherever it is dropped (also on a process page). It no longer ends up in To identify
- The "unzipped update folder" button is gone: the zip itself is all that is needed
- Windows full download: Extract All gives one folder named with the version, with PropertyArchive.exe straight inside (no folder in a folder)
- Viewer: a click on the dark area around a photo, video or document closes it. Clicks on the picture, the arrows and the buttons do not, nor does dragging a zoomed photo

## V3.4.1
Install: update file. Includes everything in V3.4.0, so it can be installed straight over V3.2 or V3.3
- Clauses are no longer cut badly at the end of a page: a heading always stays with its text, a short or medium clause moves whole to the next page, a long one breaks only between its paragraphs and never leaves one or two lines alone. These are Word's own rules written into the file, so they hold whatever is typed and after editing in Word
- On by default for every template; "Keep clauses whole" can be turned off per template

## V3.4.0
Install: update file (Settings > Program > Install an update, or from V3.4.2 on, drop the zip onto the window). Coming from V3.1 or older: full download
- Contracts has its own tab: every contract and form made, searchable, filtered by template or "no process", with the Excel register
- A contract can be made before the process exists: "Make a document", then "No process". People come from People (or a new person), the property is typed in. It is numbered and kept in Contratos/<year>; "Link to a process" moves it into the process later
- Company logo (Settings > Your company): trimmed of empty margins and placed at the same height (1.6 cm, at most 5 cm wide) on the left of the header of every document, with name, address, phone, email, website and AMI on the right. Each template has "Use the company header", off by default when the template already has its own header
- Filled data in bold, on by default, per template; the preview shows it the same way
- The price in words follows the price typed in the form
- Settings > Contracts: "Restore the official template (CMI)" when it is missing

## V3.3.0
Install: update file (drop it onto the window) or full download. Coming from V3.1 or older: full download
- The official mediation contract (CMI, annex of Portaria n.º 228/2018) is included, word for word from Diário da República. It is filled from the process, the company and the client: number, agency, client, capacity (Proprietário, Senhorio, Trespassante), property, business ticked, price and price in words, commission (percentage or fixed, with VAT), insurance, place and date. What only the people signing know stays to be written in the form or by hand
- Offered in sales, rentals and trespasse. Not in purchases: the official text says the client owns the property, so a buyer's mediation needs the agency's own model approved by IMPIC
- Each template says which kinds of process it is for (Settings > Contracts, when checking a template); the Contracts tab of a process shows only those, and says how many are hidden
- Settings > Your company: registry number of the agency (empty: the NIPC)

## V3.2.0
Install: full download (new: iPhone photos). The update file works too, but without HEIC photos
- Four kinds of process, each with its own stages and documents: Venda, Compra (the agency works for the buyer: client, search and visits, reserve, deed), Arrendamento, Trespasse (business transfer: activity licence, lease of the premises, accounts, promissory contract, transfer contract, notice to the landlord)
- References per kind, each with its own count: SMI-VENDA-2026-001, SMI-COMPRA-2026-001, SMI-ARRENDAMENTO-2026-001, SMI-TRESPASSE-2026-001. Settings > Kinds of process and references: change the letters or any word, or add a kind (Permuta, Terreno...) that follows the stages of an existing one. A reference typed by hand is kept, and the count skips it
- Listings per process: portal, the portal's ad code, link, date, active or removed. Searching the ad code in the process list finds the process
- Contracts: choose the owner, buyer or tenant from People (or a new person) right in the form; "Make a document" on the process list picks the template and the process
- Commission invoices: "Send to Invoice Archive" in Fecho, or automatically (Settings), where they are filed as income
- Photos and videos: the tab is now "Photos and videos"; videos have their own Vídeos folder and play in the viewer; each batch records who made it (own or a hired photographer) and can be linked to the photographer's expense; any size is copied straight from the card or disk, with a warning above 2 GB
- iPhone photos (HEIC) are read and shown like any other photo

## V3.1.0
Install: full download (new: Word contracts). The update file alone does not work coming from V3.0.x
- Company data entered once (first start, or Settings > Your company): name, NIPC, AMI licence, head office, capital, registry, insurance, dispute resolution entity, manager. Every contract and form takes it from there
- Process references made by the program: SAL-2026-001, SAL-2026-002... (prefix in Settings); the reference can still be written by hand
- People: marital status, property regime, spouse, ID card number and validity, nationality, profession, date of birth
- Contracts: upload your own Word models in Settings > Contract models. The program finds every blank (_____, ...., [ ], {{ }}) and every box (☐), says what it thinks goes in each one, and you confirm once
- Process > Contracts tab: pick a model, the form is already filled from the process, the company and the people, the page updates as you type, "Generate Word" files the contract in the process with its number (001/2026...) and opens it
- Register of contracts made, per process and for the whole office, with export to Excel
- A first model is included: Ficha de visita (visit form). The official mediation contract (CMI, Portaria 228/2018) is not included: download it from IMPIC and upload it as a model

## V3.0.2
Install: update file (drop it onto the window) or full download. Coming from V2: full download
- To identify: type the kind of document and pick it from the suggestions (arrows and Enter); one or several selected files at once
- A kind that does not exist yet: "Save as a new kind of document", with the stage it belongs to; it is then offered everywhere (Settings lists them, and deletes one with no documents)
- Documents open whole, fitted to the window, in the viewer, in To identify and in the large view; zoom only when you want it
- The program follows the size of the screen (smaller on a laptop, larger on a big monitor); Settings > Size on screen, or Ctrl + / Ctrl - / Ctrl 0
- A passed stage with missing documents shows its number in amber

## V3.0.1
Install: update file (drop it onto the window) or full download. Coming from V2: full download
- Settings > Filing shows whether reading scans works on this computer
- Scan reading copes with every version of the text recognition engine

## V3.0.0
Install: full download (new: reading scanned documents). The update file works too, but without reading scans
- Reads scanned documents (PDF scans and photos of pages): the words on the page are recognised, so a scanned caderneta, certidao or CPCV is identified like a text PDF
- Files by itself what it is sure about (process and kind of document); the rest goes to one place: "To identify" (Por identificar), which replaces the inbox, "Por arquivar" and "files without a process"
- To identify: one file at a time, large, with the process (best guess) and "Which document is it?" buttons; Enter files and goes to the next; Ctrl/Shift in the strip for several; split a PDF by pages
- A scan holding several documents is split by itself; its parts go to the same process
- Folder names help: an old process dropped as a folder with "Escrituras", "CPCV", "Fotos" sub-folders is recognised from them
- Learns the article and registry number of a process from its caderneta or certidao
- Process screen: stage tabs kept; new Photos, Identification and Expenses tabs; "+ Add" next to each missing document; "Change stage..." replaces the Next button; the stage moves by itself when its documents and tasks are done; a passed stage with missing documents shows in amber
- Expenses per process: expected commission, expenses, what is left; manual expenses with or without receipt; supplier invoices (scan or PDF) become expenses by themselves; export to Excel
- Link to Invoice Archive: finds its inbox by itself; sends expense receipts there by a click or automatically
- Viewer: Correct (kind, process, dates) for anything filed wrong
- Fixed: a window opened from the viewer appeared behind it; a folder dropped on a process drop zone was not read
- The automatic-filing message counts every file of the drop, not only the last batch

## V2.2.0
Install: update file (drop it onto the window) or full download
- Four tabs: Processes, Documents, People, Settings. Inbox, Archive and Export are gone as tabs; nothing they did is lost
- Processes: one line per process with its stage, next task and warnings, those that need attention first; Active / Closed replaces the Archive tab; search by reference, address, owner, article, year
- Files the program can't place wait under "n files without a process": select them and click the process (or drag); each process then shows them in "Por arquivar"
- A document of a later stage moves the process to that stage by itself (never back)
- The viewer: arrows and arrow keys go through the photos of a process, the search results or a person's documents; zoom with Ctrl + wheel, trackpad pinch, double click; drag to move; Open in its program, Save a copy, Print
- Documents: one search for kind, process, person, number, file name and the words inside the documents (documents filed before are read once in the background); kind buttons; person filter; tick and export a ZIP, or export the whole list
- People: a page per person with their processes and every document of those processes, theirs first; export as ZIP
- Invoices are no longer filed for the accountant (that is Invoice Archive's job): a commission invoice is a document of the process (Fecho); other invoices wait to be identified. Invoices filed before stay visible
- The next task shown is the one of the current stage
- Settings: invoice-only parts hidden

## V2.1.2
Install: update file (drop it onto the window) or full download
- A document with no date on it (ID scan, other document) no longer blocks filing: the file's own date is used, shown in grey, and can be corrected
- No valid-until date is worked out from a file date, since it is not the real issue date; typing the issue date works it out
- Changing the date on a ticked line while others are ticked asks too: this file only, or all the ticked ones
- Images (JPG, PNG) with no text are filed as Fotografias by themselves, also small ones and WhatsApp photos; an image that looks like a scanned page (mostly white paper) or is named like one (scan, cc, cartão, documento) waits to be identified; a file named "planta" goes to Plantas, as a PDF or an image

## V2.1.1
Install: update file (drop it onto the window) or full download
- Inbox: one click on a line shows the file on the right, a double click opens it large (one click used to open it large)
- Inbox: Ctrl click ticks or unticks a line, Shift click ticks every line in between
- Changing the process, the kind or the document on a ticked line while other lines are ticked asks: this file only, or all the ticked ones
- Review screen: one click shows the file large on the left; a double click on it opens every field; Esc clears the selection
- Fixed: changing the language on a process page or the review screen stopped half way (part of the screen stayed in the old language)
- Closing a process ticks the task "Fechar e arquivar o processo"; reopening it unticks it again
- The close question also says when files are still waiting to be filed in that process
- A closed process no longer offers to link or remove people
- Small fixes: the "Documento" column was cut off, the selected line is easier to see, photo names no longer show "_###" before a process is chosen, the stage counters no longer start with a stray dot

## V2.1.0
Install: update file (drop it onto the window) or full download
- Every process has its own inbox: files dropped into a process wait there, and the board card and the process screen show how many
- New review screen "Por arquivar": the program reads every file and places what it recognised on its line (stage documents, photos, identification, other, invoices); the rest waits in "Por identificar"
- Select one or many files (Ctrl or Shift) and click a line, or drag them; double click opens the file large; one button files everything
- Files dropped elsewhere that the program recognises for one process open that process's review screen; otherwise it asks which process, then opens it
- Tasks that wait for a document tick themselves when it is filed (certidão, caderneta, CPCV, commission invoice...)
- A document 15 days from expiring in an open process gets a renewal task in its stage, due on the expiry day
- When every document and task of the current stage is done, the process offers to move to the next stage
- Inbox: one document kind for all ticked files at once
- Small pictures of PDF pages in the review screen

## V2.0.1
Install: update file (drop it onto the window) or full download
- Fixed: on some computers the own window did not open after installing ("Failed to resolve Python.Runtime.Loader.Initialize") and the fallback window showed "127.0.0.1 refused to connect". Windows marks downloaded files as coming from the internet and the window engine refuses a marked DLL; the program now removes that mark from its own files (once per version, and when installing)
- The fallback Edge window no longer loses the program behind it when Edge hands the window to an Edge already running

## V2.0.0
Install: full download (new screens and new archive layout)
- The program now manages the whole mediation process, archiving is the last step
- Processes with stages: sale (Angariação, Contrato de mediação, Preparação, Comercialização, Reserva e CPCV, Escritura, Fecho) and rent (with Arrendamento)
- Board as the home screen: open processes by stage, with expired or expiring documents, overdue tasks and deeds within 7 days
- Process screen: stage tabs, documents asked per stage, tasks with due dates, other documents, people, CPCV and deed dates, notes, history, photo strip, invoices
- Starting tasks for every stage, editable in Settings; documents asked per stage editable in Settings
- People (owner, buyer, tenant, notary, bank, lawyer, other), saved once and linked to any process
- Drop documents into a process: they belong to it at once; the large view shows one button per document of the stage, keys 1 to 9 and Enter
- Files dropped elsewhere: the process is recognised or asked once for the whole batch (existing, new, or one by one)
- Photos kept as JPG, numbered REF_001, REF_002
- Folders: Processos/REF - address/01 Angariação ... 07 Fecho, Fotografias, Identificação, all created with the process
- Close and archive or withdraw: the folder moves to Arquivo/<year> with the final dossier zip; archived processes can be reopened
- Organize an old process: start at the stage it reached, earlier tasks marked done
- Who is working: names in Settings, every task, note and filed document records who did it
- Commission invoice (income invoice linked to the process) ticks the Fecho checklist
- Typed dates also accepted as 8 digits (01122026)
- V1 data moves over by itself on the first start

## V1.0.2
Install: full download (the part that starts the program changed)
- The downloaded folder is never written to on Windows: settings, fonts, updates and the log always go to the installed program folder, even before installing. The same downloaded folder or zip can install any number of computers
- Installing no longer copies settings out of the downloaded folder
- A downloaded folder used by V1.0.0 or V1.0.1 is cleaned on the first start: its settings move to the installed folder

## V1.0.1
Install: full download (V1.0.0 does not open on Windows, so its update cannot be dropped onto the window)
- Fixed: the program did not open on Windows ("No package metadata was found for werkzeug"). A new version of the web component, released after V1.0.0 was tested, needs its package information inside the program; the build now includes it, and the program works without it too

## V1.0.0
Install: full download (first version)
- Built on the Invoice Archive V2.9.1 engine: inbox, reading, filing, locking, history, backup, updates, Windows install
- Properties: your own reference, address, parish, business (sale or rent), status, typology, owner, matrix article, land registry number, price, note
- Property documents: 24 kinds in five folders (property, owner, mediation, deal, other), one folder per property, named {type}_{ref}_{date}
- Reading of property documents: kind of document, issue date, valid-until date, matrix article, registry number and certificate number from the text; the property is found by article, registry number, reference or address
- Valid-until proposed from the kind of document (certidão permanente 6 months, caderneta 12 months, certificado energético 10 years), always editable
- Checklist per property (sale and rent lists in Settings), with OK, missing, expires soon, expired, not applicable, later (CPCV from reserved, deed and lease from sold / rented)
- Warnings for documents that expired or expire within 30 days (open properties only), with a counter on the Properties tab
- New property from the inbox, with what was read filled in; other inbox documents with the same article get it too
- One property for all ticked files at once
- Invoices can be linked to a property; the property shows them with totals
- Dossier zip per property: documents in their folders, invoices, checklist in Excel
- Changing a property's reference or address moves and renames its documents (a file open elsewhere moves on the next save)
- Archive tab: filter by documents or invoices, by property and by kind of document; valid-until column
- The accountant's export holds invoices only
- English, Portuguese, Spanish and French
