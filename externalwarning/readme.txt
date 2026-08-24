============================================================
externalwarning – Outlook-add-in
============================================================

Denna add-in visar en gul varningsruta när ett meddelande,
svar, mötesbokning etc. har minst en extern mottagare i
To, CC eller BCC.

En mottagare räknas som INTERN om:
  - adressen saknar @ (lokalt användarnamn), ELLER
  - domänen matchar @riksbank.se eller @<subdomän>.riksbank.se

Alla andra mottagare räknas som externa.

Text:
  Svensk Outlook: "En eller flera mottagare är externa."
  Övriga språk:   "One or more recipients are external."


------------------------------------------------------------
FÖRUTSÄTTNINGAR
------------------------------------------------------------
- Du behöver Node.js installerat (https://nodejs.org).
  Detta krävs bara för att köra en lokal webbserver som
  serverar add-in-filerna. Inga admin-rättigheter behövs.
- Alla filer ska ligga i:
  c:\Users\ianvit\Documents\VS\externalwarning\


------------------------------------------------------------
STEG 1 – Hosta filerna via HTTPS
------------------------------------------------------------
Add-in-filerna MÅSTE serveras via HTTPS. Du har två val:

ALTERNATIV A (rekommenderas – ingen lokal server):
  Ladda upp ALLA filer (taskpane.html, taskpane.css,
  taskpane.js, commands.html, commands.js, support.html,
  icon-64.png, icon-128.png) till din webbplats:
      https://sigtrap.org/static/public/externalwarning/
  Manifestet pekar redan på denna URL.
  Testa i webbläsaren att
      https://sigtrap.org/static/public/externalwarning/taskpane.html
  laddas utan certifikatvarning.
  Ladda INTE upp manifest.xml till webbservern – den
  installerar du lokalt (se STEG 2).

  OBS: SharePoint/OneDrive (t.ex. mysite2019) fungerar
  oftast INTE, eftersom HTML-filer där inte får visas i
  Outlooks task pane (fel headers/iframe-blockering).

ALTERNATIV B (lokal server – kräver att manifestet pekar
på https://localhost:3000/):
    cd c:\Users\ianvit\Documents\VS\externalwarning
    npx office-addin-dev-certs install
    npx http-server -S -p 3000 --cors
  Låt terminalen stå öppen så länge add-in används.

Kommandot "office-addin-dev-certs install" installerar ett
betrott utvecklingscertifikat för localhost (behöver inga
admin-rättigheter, godkänn ev. dialogruta).

Låt terminalfönstret stå öppet så länge du använder add-in.
Testa i webbläsaren att https://localhost:3000/taskpane.html
laddas utan certifikatvarning.


------------------------------------------------------------
STEG 2a – Installera i OUTLOOK PÅ WEBBEN (OWA)
------------------------------------------------------------
1. Öppna Outlook på webben (OWA).
2. Klicka på kugghjulet (Inställningar).
3. Sök efter "add-in" / "Hantera tillägg" (Manage add-ins),
   eller gå till "Anpassade tillägg" / "Get Add-ins".
4. Välj "Mina tillägg" (My add-ins).
5. Under "Anpassade tillägg" välj:
      "Lägg till från fil..." (Add from file / Custom add-in)
6. Bläddra till och välj manifest.xml i mappen ovan.
7. Bekräfta installationen.

Add-in visas nu när du skriver ett nytt mejl. Öppna task
pane via knappen "External Warning" i menyfliken.


------------------------------------------------------------
STEG 2b – Installera i KLASSISKA OUTLOOK (desktop, M365)
------------------------------------------------------------
Enklaste sättet utan admin (sideloading via nätverksmapp):

1. Öppna klassiska Outlook.
2. Gå till fliken "Start" (Home).
3. Klicka på "Hämta tillägg" / "Alla appar" ->
   "Hämta tillägg" (Get Add-ins).
4. Välj "Mina tillägg" (My add-ins).
5. Under "Anpassade tillägg" (Custom Addins) välj:
      "Lägg till anpassat tillägg" ->
      "Lägg till från fil..." (Add from file)
6. Välj manifest.xml.
7. Bekräfta.

Starta om Outlook. Öppna ett nytt mejl och klicka på
knappen "External Warning" i menyfliken för att visa rutan.


------------------------------------------------------------
SLÅ PÅ / STÄNGA AV ADD-IN
------------------------------------------------------------
Gå tillbaka till "Mina tillägg" (My add-ins) enligt ovan.
Där kan du:
  - Ta bort tillägget (papperskorgen / Remove), eller
  - I OWA kan du avmarkera det för att stänga av.

För att helt stänga av: stoppa den lokala servern
(Ctrl+C i terminalen) – då kan add-in inte längre laddas.


------------------------------------------------------------
FILER I DENNA MAPP
------------------------------------------------------------
manifest.xml    - Beskriver add-in för Outlook (installeras)
taskpane.html   - Rutan som visar varningen
taskpane.css    - Stil för varningsrutan (gul bakgrund)
taskpane.js     - Logik: räknar externa mottagare
commands.html   - Krävs för send-hantering
commands.js     - Send-handler (blockerar inte utskick)
support.html    - Supportsida
icon-64.png     - Ikon 64x64 (du har skapat denna)
icon-128.png    - Ikon 128x128 (du har skapat denna)
readme.txt      - Denna fil


------------------------------------------------------------
FELSÖKNING
------------------------------------------------------------
- Certifikatvarning i webbläsaren för localhost:3000:
  kör "npx office-addin-dev-certs install" igen och starta
  om webbläsaren/Outlook.

- Rutan visas inte automatiskt mellan subject och meddelande:
  Outlook placerar egna task panes i en sidopanel, inte som
  en fast rad mellan subject och brödtext. Denna add-in
  visar därför varningen i task pane-panelen. Om du vill ha
  en varning som ligger inline (mellan subject och body)
  krävs "notification messages" – säg till så visar jag hur.

- Ändringar i to/cc/bcc uppdateras inte direkt:
  add-in pollar var 3:e sekund som fallback, så det kan ta
  någon sekund innan varningen försvinner/visas.
