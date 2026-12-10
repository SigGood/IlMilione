# Il Milione

App personale per vedere dove siamo stati: mappa degli spostamenti, collezione di bandiere, percentuale di regioni visitate per paese, classifica delle città e sfida tra fratelli.

- `index.html`, `sw.js`, `manifest.webmanifest`, icone: l'app, pubblicata con GitHub Pages e installabile da Chrome.
- `Code.gs`: lo script da incollare nel Foglio Google (Estensioni → Apps Script). Salva le visite e i viaggi e li passa all'app.
- `luoghi-esclusi.json`: aeroporti e stazioni, per non contare le soste di passaggio.

I dati non stanno qui: restano nel Foglio Google, protetti dalla parola segreta. Nel Foglio non ci sono posizioni esatte: l'app trasforma la cronologia e le foto in "città, regione, paese, giorno" direttamente sul telefono, durante l'import.

Dati geografici: confini da amCharts geodata, città da GeoNames (via all-the-cities), aeroporti da OurAirports, stazioni da Trainline (trainline-eu/stations), mappe © OpenStreetMap.
