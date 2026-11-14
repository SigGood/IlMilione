# Il Milione

App personale per vedere dove siamo stati: mappa degli spostamenti, collezione di bandiere, percentuale di regioni visitate per paese, classifica delle città e sfida tra fratelli.

- `index.html`, `sw.js`, `manifest.webmanifest`, icone: l'app, pubblicata con GitHub Pages e installabile da Chrome.
- `Code.gs`: lo script da incollare nel Foglio Google (Estensioni → Apps Script). Riceve le posizioni da GPSLogger e le passa all'app.

I dati non stanno qui: restano nel Foglio Google, protetti dalla parola segreta.

Dati geografici: confini da amCharts geodata, città da GeoNames (via all-the-cities), mappe © OpenStreetMap e CARTO.
