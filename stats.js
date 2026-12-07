// stats.js - EXACTE EXCEL VBA MACRO KLASSEMENT OPMAAK
// ==================== INITIALISATIE ====================
document.addEventListener('DOMContentLoaded', function() {
    console.log('✅ stats.js geladen - Exacte Excel VBA macro opmaak');
    
    const currentPage = document.querySelector('.page.active');
    if (currentPage && currentPage.id === 'page8') {
        loadStatsPage();
    }
    if (currentPage && currentPage.id === 'page9') {
        loadRankingPage();
    }
});

// ==================== GEGEVENS UIT DE PLANNER ====================
// De score-app rekent de rangschikking en de statistieken NIET zelf uit. Ze vraagt het resultaat aan de planner,
// alleen wanneer de gebruiker de pagina opent. De laatst ontvangen versie wordt in localStorage bewaard en getoond als
// de planner niet bereikbaar is (met "bijgewerkt op ...").
const PLANNER_CACHE_SLEUTEL = 'plannerRangschikkingCache';
let rangData = null;            // laatste rangschikking in weergavevorm (zie rangNaarWeergave)
let rangKeuze = { seizoen: null, tot: null };
let statistiekData = null;      // laatste lijst met spelers en totalen
let detailData = null;          // laatste spelerdetails

function plannerCacheLees(sleutel) {
    try {
        const alles = JSON.parse(localStorage.getItem(PLANNER_CACHE_SLEUTEL) || '{}');
        return alles[sleutel] || null;
    } catch (e) { return null; }
}

function plannerCacheSchrijf(sleutel, data) {
    try {
        const alles = JSON.parse(localStorage.getItem(PLANNER_CACHE_SLEUTEL) || '{}');
        alles[sleutel] = { data: data, opgehaald: new Date().toISOString() };
        const sleutels = Object.keys(alles);
        if (sleutels.length > 40) { delete alles[sleutels[0]]; }      // klein houden
        localStorage.setItem(PLANNER_CACHE_SLEUTEL, JSON.stringify(alles));
    } catch (e) { console.warn('Bewaren van de laatste versie is mislukt:', e); }
}

// Haalt een pagina uit de planner. Geeft { data } of { fout: 'tekst' }.
async function plannerOphalen(pad) {
    const verbinding = (typeof leesVerbinding === 'function') ? leesVerbinding() : {};
    if (!verbinding.adres || !verbinding.sleutel) {
        return { fout: 'De verbinding met de planner is nog niet ingesteld (zie Beheer).' };
    }
    const afbreker = new AbortController();
    const timer = setTimeout(function() { afbreker.abort(); }, 10000);
    try {
        const antwoord = await fetch(verbinding.adres + pad, {
            headers: { 'X-API-Key': verbinding.sleutel }, cache: 'no-store', signal: afbreker.signal
        });
        if (antwoord.status === 401) { return { fout: 'De planner weigert de sleutel (Beheer).' }; }
        if (!antwoord.ok) { return { fout: 'De planner gaf een fout (' + antwoord.status + ').' }; }
        return { data: await antwoord.json() };
    } catch (e) {
        return { fout: 'De planner is niet bereikbaar.' };
    } finally {
        clearTimeout(timer);
    }
}

function formatLokaleTijd(iso) {
    const d = new Date(iso);
    if (isNaN(d.getTime())) { return iso || ''; }
    return d.toLocaleString('nl-BE', { day: '2-digit', month: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit' });
}

function getSeizoen() {
    return rangData ? rangData.seizoenNaam : '';
}

// Zet het antwoord van de planner om naar de vorm die de tabel hieronder verwacht.
function rangNaarWeergave(api) {
    const maanden = ['jan', 'feb', 'mrt', 'apr', 'mei', 'jun', 'jul', 'aug', 'sep', 'okt', 'nov', 'dec'];
    const speeldagen = api.speeldagen.map(function(d) {
        const delen = d.datum.split('-');
        return {
            datum: d.datum,
            speeldagNummer: d.volgnummer,
            datumShort: parseInt(delen[2], 10) + '-' + maanden[parseInt(delen[1], 10) - 1]
        };
    });
    const spelersKlassement = api.spelers.map(function(sp) {
        const puntenPerDatum = {};
        const tussentotalen = [];
        let lopend = 0;
        api.speeldagen.forEach(function(d) {
            puntenPerDatum[d.datum] = (sp.matchpunten && sp.matchpunten[String(d.volgnummer)]) || [];
            lopend += (sp.per_dag && sp.per_dag[String(d.volgnummer)]) || 0;
            tussentotalen.push(lopend);
        });
        return { id: sp.id, naam: sp.naam, positie: sp.positie, puntenPerDatum: puntenPerDatum,
                 tussentotalen: tussentotalen, eindtotaal: sp.totaal };
    });
    return {
        speeldagen: speeldagen, spelersKlassement: spelersKlassement,
        seizoenNaam: api.seizoen.naam, seizoenId: api.seizoen.id, seizoenen: api.seizoenen || [],
        bijgewerktOp: api.bijgewerkt_op, bevroren: !!api.bevroren, tot: api.tot_volgnummer,
        alleDagen: api.alle_speeldagen || api.speeldagen
    };
}

// ==================== EXACTE MACRO KLASSEMENT PAGINA ====================
function tekenRangschikking(rang, melding) {
    try {
        const { speeldagen, spelersKlassement } = rang;
        const seizoen = rang.seizoenNaam;
        const bediening = rangschikkingBediening(rang, melding);
        
        if (spelersKlassement.length === 0 || speeldagen.length === 0) {
            const leeg = document.getElementById('rankingContent');
            if (leeg) {
                leeg.innerHTML = bediening + '<div class="no-data-message"><h3>Nog geen uitslagen</h3><p>Er zijn nog geen voltooide matchen in dit seizoen.</p></div>';
            }
            return;
        }
        
        const aantalSpeeldagen = speeldagen.length;
        const totaleKolommen = 2 + (aantalSpeeldagen * 3) + 1;
        
        // START HTML BOUWEN - EXACT ZOALS EXCEL MACRO
        let html = `
            <div class="excel-macro-klassement" style="font-family: 'Calibri', Arial, sans-serif;">
                <!-- TITEL RIJ (RIJ 1) - LICHTBLAUW ACHTERGROND, RODE TEKST -->
                <table style="width: ${totaleKolommen * 40 + 100}px; border-collapse: collapse; margin-bottom: 20px;">
                    <tr>
                        <td colspan="${totaleKolommen}" 
                            style="height: 37.5px; background: #4472c4; color: #ffe599; font-family: 'Comic Sans MS'; 
                                   font-size: 24px; font-weight: bold; text-align: center; vertical-align: middle; border: 1px solid #000000;">
                            Klassement Biljartclub SPORT & VERMAAK ${seizoen}
                        </td>
                    </tr>
                </table>
                
                <!-- HOOFDTABEL -->
                <div style="overflow-x: auto; border: 1px solid #000000;">
                    <table style="border-collapse: collapse; min-width: ${totaleKolommen * 40}px;">
                        <!-- KOPTEKST 2 RIJEN -->
                        <thead>
                            <!-- RIJ 2: Naam + Speeldagnummers -->
                            <tr>
                                <!-- NAAM KOLOM (B) - ACHTERGROND #E2EFDA -->
                                <td rowspan="2" 
                                    style="border: 1px solid #000000; background: #E2EFDA; color: #000000; font-weight: bold; 
                                           text-align: center; vertical-align: bottom; white-space: nowrap; padding: 2px 8px; min-width: 120px;">
                                    Naam
                                </td>
        `;
        
        // PER SPEELDAG: SPEELDAGNUMMER (2 kolommen) + TOTAAL KOLOM
        speeldagen.forEach((speeldag, index) => {
            // Speeldagnummer over 2 kolommen
            html += `
                <!-- Speeldag ${speeldag.speeldagNummer} - Nummer -->
                <td colspan="2" 
                    style="border: 1px solid #000000; background: #E2EFDA; color: #000000; font-weight: bold; 
                           text-align: center; vertical-align: middle; padding: 2px; min-width: 20px;">
                    ${speeldag.speeldagNummer}
                </td>
                
                <!-- Tussentotaal kolom voor deze speeldag - TEKST LICHTBLAUW -->
                <td rowspan="2"
                    style="border: 1px solid #000000; background: #E2EFDA; color: #0078d4; font-weight: bold; 
                           writing-mode: vertical-lr; text-align: center; vertical-align: middle;
                           transform: rotate(180deg); padding: 2px; min-width: 15px;">
                    totaal
                </td>
            `;
        });
        
        // LAATSTE TOTAAL KOLOM (EINDTOTAAL) - TEKST LICHTBLAUW
        html += `
                                <!-- Eindtotaal kolom - TEKST LICHTBLAUW -->
                                <td rowspan="2"
                                    style="border: 1px solid #000000; background: #E2EFDA; color: #0078d4; font-weight: bold; 
                                           writing-mode: vertical-lr; text-align: center; vertical-align: middle;
                                           transform: rotate(180deg); padding: 2px; min-width: 20px;">
                                    totaal
                                </td>
                            </tr>
                            
                            <!-- RIJ 3: Datums -->
                            <tr>
        `;
        
        // DATUM KOLOMMEN (2 per speeldag)
        speeldagen.forEach((speeldag, index) => {
            html += `
                <!-- Datum voor speeldag ${speeldag.speeldagNummer} -->
                <td colspan="2"
                    style="border: 1px solid #000000; background: #E2EFDA; color: #000000; 
                           font-size: 11px; text-align: center; vertical-align: middle; padding: 2px;">
                    ${speeldag.datumShort}
                </td>
            `;
        });
        
        html += `
                            </tr>
                        </thead>
                        
                        <!-- SPELER RIJEN -->
                        <tbody>
        `;
        
        // SPELER DATA
        spelersKlassement.forEach((speler, spelerIndex) => {
            html += `
                <tr>
                    <!-- SPELER NAAM - ACHTERGROND #DDEBF7 -->
                    <td style="border: 1px solid #000000; background: #DDEBF7; padding: 2px 8px; font-weight: bold; white-space: nowrap; color: #000000;">
                        ${speler.positie}. ${speler.naam}
                    </td>
            `;
            
            // MATCHPUNTEN PER SPEELDAG (2 kolommen per speeldag)
            speeldagen.forEach((speeldag, dagIndex) => {
                const punten = speler.puntenPerDatum[speeldag.datum] || [];
                
                // Bepaal achtergrond voor matchkolommen (alternerend per datum)
                // Oneven speeldag: #FFF2CC, Even speeldag: wit
                const isOnevenDatum = (dagIndex % 2 === 0); // 0-based index
                const matchAchtergrond = isOnevenDatum ? '#FFF2CC' : '#ffffff';
                
                // Match 1
                const match1Punten = punten[0] || '';
                html += `
                    <td style="border: 1px solid #000000; background: ${matchAchtergrond}; text-align: center; padding: 2px; min-width: 20px; color: #000000;">
                        ${match1Punten}
                    </td>
                `;
                
                // Match 2
                const match2Punten = punten[1] || '';
                html += `
                    <td style="border: 1px solid #000000; background: ${matchAchtergrond}; text-align: center; padding: 2px; min-width: 20px; color: #000000;">
                        ${match2Punten}
                    </td>
                `;
                
                // TUSSENTOTAAL voor deze speeldag - ACHTERGROND #F8CBAD, TEKST LICHTBLAUW
                const tussentotaal = speler.tussentotalen[dagIndex] || 0;
                html += `
                    <td style="border: 1px solid #000000; background: #F8CBAD; font-weight: bold; color: #0078d4; text-align: center; padding: 2px; min-width: 15px;">
                        ${tussentotaal}
                    </td>
                `;
            });
            
            // EINDTOTAAL KOLOM - ACHTERGROND #F4DBBC, RODE TEKST
            html += `
                    <td style="border: 1px solid #000000; background: #F4DBBC; font-weight: bold; color: #c00000; text-align: center; padding: 4px; min-width: 20px;">
                        ${speler.eindtotaal}
                    </td>
                </tr>
            `;
        });
        
        // SLUIT TABEL
        html += `
                        </tbody>
                    </table>
                </div>
                
                <!-- KLEUREN LEGENDA VERWIJDERD UIT RANGSCHIKKING -->
                
                <!-- PRINT OPTIMALISATIE -->
                <style>
                    @media print {
                        .excel-macro-klassement {
                            zoom: 85%;
                        }
                        
                        table {
                            page-break-inside: auto !important;
                        }
                        
                        tr {
                            page-break-inside: avoid !important;
                            page-break-after: auto !important;
                        }
                        
                        /* Verberg knoppen bij printen */
                        button {
                            display: none !important;
                        }
                    }
                </style>
            </div>
        `;
        
        const content = document.getElementById('rankingContent');
        if (content) {
            content.innerHTML = bediening + html;
        }
        
    } catch (error) {
        console.error('❌ Fout in tekenRangschikking:', error);
        showErrorMessage('rankingContent', error);
    }
}

// Knoppen per seizoen, keuze "stand na speeldag X" en de regel "bijgewerkt op ...".
function rangschikkingBediening(rang, melding) {
    let h = '<div class="no-print" style="margin-bottom:15px;">';
    h += '<div style="display:flex; gap:8px; flex-wrap:wrap; margin-bottom:10px;">';
    (rang.seizoenen || []).forEach(function(sz) {
        const gekozen = sz.id === rang.seizoenId;
        h += '<button onclick="loadRankingPage({seizoen:' + sz.id + ', tot:null})" style="padding:10px 16px; border-radius:6px; border:2px solid ' + (gekozen ? '#3498db' : 'transparent') + '; background:' + (gekozen ? '#3b5998' : '#34495e') + '; color:white; cursor:pointer;">' +
             sz.naam + (sz.afgesloten ? ' (afgesloten)' : (sz.actief ? ' (lopend)' : '')) + '</button>';
    });
    h += '</div>';
    if (rang.alleDagen && rang.alleDagen.length > 0) {
        h += '<label style="color:#bdc3c7;">Stand na speeldag <select onchange="loadRankingPage({seizoen:' + rang.seizoenId + ', tot:this.value===\'\'?null:parseInt(this.value,10)})" style="padding:8px; border-radius:5px;">';
        h += '<option value="">alle speeldagen</option>';
        rang.alleDagen.forEach(function(d) {
            h += '<option value="' + d.volgnummer + '"' + (rang.tot === d.volgnummer ? ' selected' : '') + '>' + d.volgnummer + '</option>';
        });
        h += '</select></label>';
    }
    h += '<p style="margin:8px 0 0 0; color:#bdc3c7; font-size:0.9em;">Bijgewerkt op ' + formatLokaleTijd(rang.bijgewerktOp) +
         (rang.bevroren ? ' &mdash; eindstand van het afgesloten seizoen' : '') + '</p>';
    if (melding) {
        h += '<p style="margin:6px 0 0 0; color:#f1c40f;">' + melding + '</p>';
    }
    h += '</div>';
    return h;
}

// Opent de rangschikking: toont meteen de laatst bewaarde versie (als die er is) en vraagt daarna de planner om de nieuwste.
async function loadRankingPage(keuze) {
    if (keuze && typeof keuze === 'object' && 'seizoen' in keuze) {
        rangKeuze = { seizoen: keuze.seizoen, tot: keuze.tot };
    } else if (!keuze || typeof keuze !== 'object') {
        rangKeuze = { seizoen: null, tot: null };      // pagina vers geopend: lopend seizoen
    }
    const pad = '/api/rangschikking' + (rangKeuze.seizoen !== null || rangKeuze.tot !== null
        ? '?' + [rangKeuze.seizoen !== null ? 'seizoen=' + rangKeuze.seizoen : '', rangKeuze.tot !== null ? 'tot=' + rangKeuze.tot : ''].filter(Boolean).join('&') : '');
    const sleutel = 'rang:' + pad;
    const bewaard = plannerCacheLees(sleutel);
    const inhoud = document.getElementById('rankingContent');
    if (bewaard && inhoud) {
        rangData = rangNaarWeergave(bewaard.data);
        tekenRangschikking(rangData, 'Bezig met vernieuwen...');
    } else if (inhoud) {
        inhoud.innerHTML = '<div class="no-data-message"><p>Rangschikking ophalen uit de planner...</p></div>';
    }
    const antwoord = await plannerOphalen(pad);
    if (antwoord.data && antwoord.data.spelers && antwoord.data.speeldagen) {
        plannerCacheSchrijf(sleutel, antwoord.data);
        rangData = rangNaarWeergave(antwoord.data);
        tekenRangschikking(rangData, '');
    } else if (bewaard) {
        rangData = rangNaarWeergave(bewaard.data);
        tekenRangschikking(rangData, antwoord.fout + ' Dit is de laatst ontvangen versie van ' + formatLokaleTijd(bewaard.opgehaald) + '.');
    } else if (inhoud) {
        rangData = null;
        inhoud.innerHTML = '<div class="no-data-message"><h3>Geen rangschikking beschikbaar</h3><p>' + antwoord.fout + '</p></div>';
    }
}

// ==================== SPELER STATISTIEKEN PAGINA (ORIGINEEL) ====================
function loadStatsPage() {
    return toonStatistieken();
}

async function toonStatistieken() {
    const inhoud = document.getElementById('statsContent');
    if (!inhoud) { return; }
    const sleutel = 'stat';
    const bewaard = plannerCacheLees(sleutel);
    if (bewaard) {
        statistiekData = bewaard.data;
        tekenStatistieken(statistiekData, 'Bezig met vernieuwen...');
    } else {
        inhoud.innerHTML = '<div class="no-data-message"><p>Statistieken ophalen uit de planner...</p></div>';
    }
    const antwoord = await plannerOphalen('/api/statistieken');
    if (antwoord.data && Array.isArray(antwoord.data.spelers)) {
        plannerCacheSchrijf(sleutel, antwoord.data);
        statistiekData = antwoord.data;
        tekenStatistieken(statistiekData, '');
    } else if (bewaard) {
        tekenStatistieken(bewaard.data, antwoord.fout + ' Dit is de laatst ontvangen versie van ' + formatLokaleTijd(bewaard.opgehaald) + '.');
    } else {
        inhoud.innerHTML = '<div class="no-data-message"><h3>Geen statistieken beschikbaar</h3><p>' + antwoord.fout + '</p></div>';
    }
}

function tekenStatistieken(data, melding) {
    try {
        const spelers = data.spelers || [];
        if (spelers.length === 0) {
            return showNoDataMessage('statsContent', 'spelers');
        }
        const totaalMatchen = spelers.reduce(function(som, sp) { return som + sp.totalen.matchen; }, 0) / 2;
        let html = `
            <div class="stats-header">
                <h2>📊 Speler Statistieken</h2>
                <p style="color: #ffffff;">Seizoen ${data.seizoen.naam}: ${spelers.length} spelers, ${totaalMatchen} voltooide matches</p>
                <p style="color: #bdc3c7; font-size:0.9em;">Bijgewerkt op ${formatLokaleTijd(data.bijgewerkt_op)}${data.bevroren ? ' &mdash; afgesloten seizoen' : ''}</p>
                ${melding ? '<p style="color:#f1c40f;">' + melding + '</p>' : ''}
            </div>
            <div class="players-stats-grid">
        `;
        spelers.forEach(function(sp) {
            const t = sp.totalen;
            const tsg = sp.tsg ? Number(sp.tsg).toFixed(3).replace('.', ',') : 'N/A';
            if (!t.matchen) {
                html += `
                    <div class="player-stats-card no-data-card">
                        <h3>${sp.naam}</h3>
                        <p class="no-data-text" style="color: #ff6b6b;">Geen voltooide matches</p>
                        <div class="stats-summary">
                            <p><strong>TSG:</strong> ${tsg}</p>
                            <p><strong>Target:</strong> ${sp.target || 'N/A'}</p>
                        </div>
                        <button class="detail-btn disabled-btn" disabled>📈 Geen data</button>
                    </div>
                `;
                return;
            }
            html += `
                <div class="player-stats-card">
                    <div class="card-header-excel">
                        <h3>${sp.naam}</h3>
                        <span class="match-count-badge">${t.matchen} matchen</span>
                    </div>
                    <button onclick="showSpelerDetail(${sp.id})" class="detail-btn">📈 Detail Statistieken</button>
                    <div class="stats-summary">
                        <p><strong>Gesp.:</strong> ${t.matchen}</p>
                        <p><strong>Gew.:</strong> ${t.gewonnen}</p>
                        <p><strong>Win %:</strong> ${t.perc_gewonnen.toFixed(1)}%</p>
                        <p><strong>Gem.:</strong> ${t.gemiddelde.toFixed(2)}</p>
                        <p><strong>HR:</strong> ${t.hoogste}</p>
                        <p><strong>TSG:</strong> ${tsg}</p>
                    </div>
                </div>
            `;
        });
        html += `</div>`;
        document.getElementById('statsContent').innerHTML = html;
    } catch (error) {
        console.error('❌ Fout in tekenStatistieken:', error);
        showErrorMessage('statsContent', error);
    }
}

// ==================== SPELER DETAIL FUNCTIES (ORIGINEEL) ====================
function formatDateForKlassement(dateStr) {
    if (!dateStr) return '';
    try {
        const d = new Date(dateStr);
        const dag = d.getDate();
        const maanden = ['jan', 'feb', 'mrt', 'apr', 'mei', 'jun', 
                        'jul', 'aug', 'sep', 'okt', 'nov', 'dec'];
        const maand = maanden[d.getMonth()];
        return `${dag} ${maand}`;
    } catch (error) {
        return dateStr;
    }
}

function createExcelTableHTML(playerName, player, rows) {
    const lastRow = rows[rows.length - 1];
    const targetEersteZes = player.targetEersteZes || '';
    const tsgEersteZes = player.tsgEersteZes || '';
    
    const totaalPunten = rows.reduce((sum, row) => sum + row.punten, 0);
    const totaalBeurten = rows.reduce((sum, row) => sum + row.beurten, 0);
    const maxHoogsteReeks = rows.reduce((max, row) => Math.max(max, row.hoogsteReeks), 0);
    const totaalMatchpunten = rows.reduce((sum, row) => sum + row.matchpunten, 0);
    
    // TSG en Target van de speler (algemeen)
    let tsgSpeler = '—';
    if (player.tsg) {
        const num = parseFloat(player.tsg.toString().replace(',', '.'));
        if (!isNaN(num)) {
            tsgSpeler = num.toFixed(2).replace('.', ',');
        }
    }
    const targetSpeler = player.target || '—';
    
    let html = `
        <div class="excel-table-container">
            <div class="table-header">
                <h3>${playerName} - Overzicht</h3>
                <button class="small-btn" onclick="exportPlayerExcel('${playerName}')">📥 Exporteer</button>
            </div>
            
            <div class="table-wrapper">
                <table class="excel-table">
                    <thead class="excel-header">
                        <tr>
                            <th colspan="3" style="text-align: center; background: #c8e6c9; color: #000;">${playerName}</th>
                            <th colspan="3" style="text-align: center; background: #c8e6c9; color: #000;">Gemiddelde eerste 6 matchen</th>
                            <th style="background: #f4dbbc; text-align: center;">${targetEersteZes}</th>
                            <th colspan="3" style="text-align: center; background: #c8e6c9; color: #000;">Te maken punten eerste 6 matchen</th>
                            <th style="background: #f4dbbc; text-align: center;">${tsgEersteZes}</th>
                            <th style="background: #c8e6c9; text-align: center;">Gemiddelde<br><span style="font-size:0.8em;">(TSG)</span></th>
                            <th style="background: #ffcccc; text-align: center; color: #d00;">${tsgSpeler}</th>
                            <th style="background: #c8e6c9; text-align: center;">Te maken punten<br><span style="font-size:0.8em;">(Target)</span></th>
                            <th style="background: #ffcccc; text-align: center; color: #d00;">${targetSpeler}</th>
                            <th rowspan="2" style="background: #c8e6c9; vertical-align: middle; text-align: center;">Behaalde<br>matchpunten</th>
                        </tr>
                        
                        <tr class="excel-subheader">
                            <th>Speeldag</th>
                            <th>Tegenspeler</th>
                            <th>Datum</th>
                            <th>Punten</th>
                            <th>Beurten</th>
                            <th>Hoogste Reeks</th>
                            <th>Aantal<br>Partijen</th>
                            <th>Gewonnen</th>
                            <th>Totaal<br>Gewonnen</th>
                            <th>Gemiddelde<br>per Partij</th>
                            <th>Totaal<br>Gemiddelde</th>
                            <th>% Winst<br>Verlies</th>
                            <th>% Hoogste<br>Reeks</th>
                            <th>%<br>Gewonnen</th>
                            <th>%<br>Verloren</th>
                        </tr>
                    </thead>
                    
                    
                    <tbody>
    `;
    
    rows.forEach((row, index) => {
        const rowClass = index % 2 === 0 ? 'excel-even' : 'excel-odd';
        const gewonnenClass = row.gewonnen === "Ja" ? 'excel-won' : 'excel-lost';
        
        html += `
            <tr class="${rowClass} ${gewonnenClass}">
                <td class="excel-cell number">${row.speeldag}</td>
                <td class="excel-cell">${row.tegenstander}</td>
                <td class="excel-cell">${formatDateForKlassement(row.datum)}</td>
                <td class="excel-cell number">${row.punten}</td>
                <td class="excel-cell number">${row.beurten}</td>
                <td class="excel-cell number">${row.hoogsteReeks}</td>
                <td class="excel-cell number">${row.aantalPartijen}</td>
                <td class="excel-cell">${row.gewonnen}</td>
                <td class="excel-cell number">${row.totaalGewonnen}</td>
                <td class="excel-cell number">${row.gemiddeldePerPartij.toFixed(2)}</td>
                <td class="excel-cell number">${row.totaalGemiddelde.toFixed(2)}</td>
                <td class="excel-cell number ${row.winstVerlies >= 0 ? 'percentage-positive' : 'percentage-negative'}">
                    ${row.winstVerlies.toFixed(1)}%
                </td>
                <td class="excel-cell number">${row.percHoogsteReeks.toFixed(1)}%</td>
                <td class="excel-cell number percentage-positive">${row.percGewonnen.toFixed(1)}%</td>
                <td class="excel-cell number percentage-negative">${row.percVerloren.toFixed(1)}%</td>
                <td class="excel-cell number">${row.matchpunten}</td>
            </tr>
        `;
    });
    
    html += `
                    </tbody>
                    
                    <tfoot>
                        <tr class="excel-summary-1">
                            <td colspan="3" class="summary-label">Totaal</td>
                            <td class="summary-value">${totaalPunten}</td>
                            <td class="summary-value">${totaalBeurten}</td>
                            <td class="summary-value">${maxHoogsteReeks}</td>
                            <td class="summary-value">${lastRow.aantalPartijen}</td>
                            <td class="summary-dash">-</td>
                            <td class="summary-value">${lastRow.totaalGewonnen}</td>
                            <td class="summary-dash">-</td>
                            <td class="summary-value">${lastRow.totaalGemiddelde.toFixed(2)}</td>
                            <td class="summary-value">${lastRow.winstVerlies.toFixed(1)}%</td>
                            <td class="summary-value">${lastRow.percHoogsteReeks.toFixed(1)}%</td>
                            <td class="summary-value">${lastRow.percGewonnen.toFixed(1)}%</td>
                            <td class="summary-value">${lastRow.percVerloren.toFixed(1)}%</td>
                            <td class="summary-value">${totaalMatchpunten}</td>
                        </tr>
                        
                        <tr class="excel-summary-2">
                            <td colspan="10" class="target-label">
                                Te maken punten volgend seizoen
                            </td>
                            <td class="target-calc">${(lastRow.totaalGemiddelde * 20).toFixed(2)}</td>
                            <td class="target-final">${calculateTargetValue(lastRow.totaalGemiddelde * 20, player.target)}</td>
                            <td colspan="4" class="warning-text">
                                ${lastRow.aantalPartijen < 20 ? '⚠️ Speler heeft geen 20 matchen gespeeld' : ''}
                            </td>
                        </tr>
                    </tfoot>
                </table>
            </div>
        </div>
    `;
    
    return html;
}

function calculateTargetValue(kValue, target) {
    if (!target || target === 0) return 20;
    
    let resultaatL = 20;
    
    if (kValue < 20) {
        resultaatL = 20;
    } else if (kValue > target) {
        resultaatL = kValue;
    } else if (kValue < (target * 0.9)) {
        resultaatL = target * 0.9;
    } else {
        resultaatL = kValue;
    }
    
    return Math.ceil(resultaatL);
}

async function showSpelerDetail(spelerId) {
    const inhoud = document.getElementById('statsContent');
    if (!inhoud) { return; }
    const sleutel = 'speler:' + spelerId;
    const bewaard = plannerCacheLees(sleutel);
    inhoud.innerHTML = '<div class="no-data-message"><p>Gegevens ophalen uit de planner...</p></div>';
    let data = null, melding = '';
    const antwoord = await plannerOphalen('/api/speler/' + spelerId + '/details');
    if (antwoord.data && antwoord.data.speler && Array.isArray(antwoord.data.matchen)) {
        data = antwoord.data;
        plannerCacheSchrijf(sleutel, data);
    } else if (bewaard) {
        data = bewaard.data;
        melding = antwoord.fout + ' Dit is de laatst ontvangen versie van ' + formatLokaleTijd(bewaard.opgehaald) + '.';
    } else {
        inhoud.innerHTML = '<div class="error-message"><h3>Gegevens niet beschikbaar</h3><p>' + antwoord.fout + '</p><button class="back-btn" onclick="loadStatsPage()">← Terug naar overzicht</button></div>';
        return;
    }
    detailData = data;
    const sp = data.speler;
    const tsgTekst = sp.tsg ? Number(sp.tsg).toFixed(3).replace('.', ',') : '';
    const refItems = [
        { label: 'TSG:', value: tsgTekst },
        { label: 'Target:', value: sp.target || '' },
        { label: 'TSG eerste 6:', value: sp.tsg_eerste_zes ? Number(sp.tsg_eerste_zes).toFixed(3).replace('.', ',') : '' },
        { label: 'Target eerste 6:', value: sp.target_eerste_zes || '' }
    ].filter(function(item) { return item.value !== '' && item.value !== null && item.value !== undefined; });
    const refValuesHtml = refItems.length > 0
        ? '<div class="ref-values">' + refItems.map(function(item) {
              return '<div class="ref-item"><span class="ref-label">' + item.label + '</span><span class="ref-value">' + item.value + '</span></div>';
          }).join('') + '</div>'
        : '';
    let tabel;
    if (data.matchen.length === 0) {
        tabel = '<div class="no-data-message"><h3>Geen match geschiedenis</h3><p>' + sp.naam + ' heeft nog geen voltooide matches.</p></div>';
    } else {
        const rijen = data.matchen.map(function(m) {
            return {
                speeldag: m.speeldag, tegenstander: m.tegenstander, datum: m.datum, punten: m.score,
                beurten: m.beurten, hoogsteReeks: m.hoogste, aantalPartijen: m.aantal_partijen,
                gewonnen: m.gewonnen ? 'Ja' : 'Nee', totaalGewonnen: m.totaal_gewonnen,
                gemiddeldePerPartij: m.gemiddelde, totaalGemiddelde: m.totaal_gemiddelde,
                winstVerlies: m.winst_verlies, percHoogsteReeks: m.perc_hoogste_reeks,
                percGewonnen: m.perc_gewonnen, percVerloren: m.perc_verloren, matchpunten: m.punten
            };
        });
        tabel = createExcelTableHTML(sp.naam, {
            tsg: sp.tsg, target: sp.target, tsgEersteZes: sp.tsg_eerste_zes, targetEersteZes: sp.target_eerste_zes
        }, rijen);
    }
    inhoud.innerHTML = `
        <style>
            .detail-header {
                display: flex;
                align-items: center;
                flex-wrap: wrap;
                gap: 20px;
                margin-bottom: 20px;
            }
            .ref-values {
                display: flex;
                flex-wrap: wrap;
                gap: 15px;
                margin-left: 0; /* links uitlijnen */
            }
            .ref-item {
                background: #e9ecef;
                padding: 4px 12px;
                border-radius: 20px;
                white-space: nowrap;
                font-size: 14px;
            }
            .ref-label {
                font-weight: 600;
                margin-right: 5px;
                color: #495057;
            }
            .ref-value {
                background: #e9ecef;
                font-weight: 700;
                color: #0d6efd;
            }
            @media (max-width: 768px) {
                .detail-header {
                    flex-direction: column;
                    align-items: flex-start;
                }
                .ref-values {
                    margin-left: 0;
                    width: 100%;
                }
            }
        </style>
        <div class="excel-detail-view">
            <div class="detail-header">
                <button class="back-btn" onclick="loadStatsPage()">← Terug naar overzicht</button>
                <h2>${sp.naam} - Overzicht</h2>
                ${refValuesHtml}
            </div>
            ${melding ? '<p style="color:#f1c40f;">' + melding + '</p>' : ''}
            ${tabel}
        </div>
    `;
}

// ==================== EXPORT FUNCTIES ====================
function exportMacroKlassement() {
    if (!rangData) {
        alert('Geen data om te exporteren');
        return;
    }
    const { speeldagen, spelersKlassement } = rangData;
    const seizoen = getSeizoen();
    
    if (spelersKlassement.length === 0) {
        alert('Geen data om te exporteren');
        return;
    }
    
    let csv = '\uFEFF';
    csv += `"Klassement Biljartclub SPORT & VERMAAK ${seizoen}","","","","","","","","",""\n\n`;
    csv += '"Naam",';
    
    speeldagen.forEach((speeldag, index) => {
        if (index < speeldagen.length - 1) {
            csv += `"${speeldag.speeldagNummer}","","totaal",`;
        } else {
            csv += `"${speeldag.speeldagNummer}","","totaal","totaal"\n`;
        }
    });
    
    csv += '"",';
    speeldagen.forEach((speeldag, index) => {
        csv += `"${speeldag.datumShort}","",`;
    });
    csv += '\n';
    
    spelersKlassement.forEach(speler => {
        csv += `"${speler.positie}. ${speler.naam}",`;
        
        speeldagen.forEach((speeldag, dagIndex) => {
            const punten = speler.puntenPerDatum[speeldag.datum] || [];
            const match1 = punten[0] || '';
            const match2 = punten[1] || '';
            const tussentotaal = speler.tussentotalen[dagIndex] || 0;
            
            csv += `"${match1}","${match2}","${tussentotaal}",`;
        });
        
        csv += `"${speler.eindtotaal}"\n`;
    });
    
    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `Klassement_Excel_Macro_${seizoen.replace('-', '_')}_${new Date().toISOString().split('T')[0]}.csv`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
    
    alert(`Excel Macro Klassement geëxporteerd!\n\n${spelersKlassement.length} spelers\n${speeldagen.length} speeldagen\nSeizoen: ${seizoen}`);
}

function exportSpelerData(spelerNaam) {
    const rijen = (detailData && detailData.speler && detailData.speler.naam === spelerNaam) ? detailData.matchen : [];
    if (rijen.length === 0) {
        alert('Geen data om te exporteren');
        return;
    }
    let csv = 'Datum;Tegenstander;Eigen Score;Target;Beurten;Gewonnen;Hoogste Reeks;Matchpunten\n';
    rijen.forEach(function(m) {
        csv += `${m.datum};${m.tegenstander};${m.score};${m.target};${m.beurten};${m.gewonnen ? 'Ja' : 'Nee'};${m.hoogste};${m.punten}\n`;
    });
    const blob = new Blob(["\uFEFF" + csv], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `${spelerNaam}_matches_${new Date().toISOString().split('T')[0]}.csv`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
    alert(`Match data van ${spelerNaam} geëxporteerd!`);
}

function exportPlayerExcel(spelerNaam) {
    exportSpelerData(spelerNaam);
}

function printMacroKlassement() {
    const klassementElement = document.querySelector('.excel-macro-klassement');
    if (!klassementElement) {
        alert('Klassement niet gevonden');
        return;
    }
    
    const printContent = klassementElement.innerHTML;
    const originalContent = document.body.innerHTML;
    
    document.body.innerHTML = `
        <!DOCTYPE html>
        <html>
        <head>
            <title>Klassement Biljart - Excel VBA Macro Stijl</title>
            <style>
                @page {
                    size: landscape;
                    margin: 0.5cm;
                }
                body {
                    font-family: 'Calibri', Arial, sans-serif;
                    margin: 0;
                    padding: 10px;
                    background: white;
                    color: black;
                }
                table {
                    border-collapse: collapse;
                    width: 100%;
                    font-size: 10pt;
                }
                td, th {
                    border: 1px solid #000;
                    padding: 2px 4px;
                    text-align: center;
                    height: 18px;
                }
                .title-cell {
                    background: #4472c4;
                    color: #c00000;
                    font-family: 'Comic Sans MS';
                    font-size: 20pt;
                    text-align: center;
                    height: 37.5px;
                    border: 1px solid #000;
                }
                .no-print {
                    display: none !important;
                }
                .print-info {
                    text-align: right;
                    font-size: 9pt;
                    color: #666;
                    margin-bottom: 10px;
                }
            </style>
        </head>
        <body>
            <div class="print-info">
                Geprint op: ${new Date().toLocaleDateString('nl-NL')} | 
                Klassement Biljartclub SPORT & VERMAAK ${getSeizoen()}
            </div>
            ${printContent}
        </body>
        </html>
    `;
    
    document.querySelectorAll('button, .no-print').forEach(el => el.style.display = 'none');
    
    window.print();
    
    document.body.innerHTML = originalContent;
    location.reload();
}

// ==================== HELPER FUNCTIES ====================
function showNoDataMessage(elementId, dataType) {
    const content = document.getElementById(elementId);
    if (content) {
        content.innerHTML = `
            <div class="no-data-message">
                <h3>Geen ${dataType} gevonden</h3>
                <p>Voeg eerst spelers en voltooide matches toe in de hoofdapp.</p>
                <button onclick="showPage(1)" class="action-btn">
                    ← Terug naar Home
                </button>
            </div>
        `;
    }
}

function showErrorMessage(elementId, error) {
    const content = document.getElementById(elementId);
    if (content) {
        content.innerHTML = `
            <div class="error-message">
                <h3>❌ Fout opgetreden</h3>
                <p><strong>${error.message}</strong></p>
                <button onclick="location.reload()" class="action-btn">
                    Herlaad Pagina
                </button>
            </div>
        `;
    }
}

function refreshKlassement() {
    loadRankingPage(rangKeuze);       // opnieuw ophalen bij de planner
}

// ============================================================
// ✅ PUUR OVERZICHT ONDERBROKEN MATCH (GEEN RESTORE, ALLEEN WEERGEVEN)
// ============================================================

function showBackupOverview() {
  console.log('🔍 showBackupOverview() gestart');
  
  const modal = document.getElementById('backupRecoveryModal');
  const list = document.getElementById('backupList');
  
  if (!modal || !list) {
    console.error('❌ Elementen niet gevonden');
    return;
  }

  const saved = localStorage.getItem('currentMatchBackup');
  
  if (!saved) {
    list.innerHTML = '<p style="color:#95a5a6; text-align:center; padding:20px;">💾 Geen opgeslagen match gevonden.</p>';
  } else {
    try {
      const d = JSON.parse(saved);
      
      // Data ophalen (rekening houdend met zowel platte als geneste structuur)
      const p1 = d.player1 || d.matchData?.player1 || 'Speler 1';
      const p2 = d.player2 || d.matchData?.player2 || 'Speler 2';
      const s1 = d.p1Score ?? d.matchData?.p1Score ?? 0;
      const s2 = d.p2Score ?? d.matchData?.p2Score ?? 0;
      
      // Beurten arrays ophalen
      const turns1 = d.p1Turns || d.matchData?.p1Turns || [];
      const turns2 = d.p2Turns || d.matchData?.p2Turns || [];
      
      // 🚀 HOOGSTE REEKS BEREKENEN UIT BEURTEN (valt terug op 0 als leeg)
      const h1 = d.p1Highest ?? d.matchData?.p1Highest ?? (turns1.length ? Math.max(...turns1) : 0);
      const h2 = d.p2Highest ?? d.matchData?.p2Highest ?? (turns2.length ? Math.max(...turns2) : 0);
      
      // ✅ TIJDSTIP: Gebruik `timestamp` voor het exacte opslagmoment (incl. uur/min)
      const rawDate = d.timestamp || d.matchData?.timestamp || d.date;
      let formattedDate = 'Onbekend';
      if (rawDate) {
        const dateObj = new Date(rawDate);
        if (!isNaN(dateObj.getTime())) {
          formattedDate = dateObj.toLocaleString('nl-NL', {
            day: 'numeric', month: 'short', year: 'numeric',
            hour: '2-digit', minute: '2-digit'
          }).replace(',', ' om');
        }
      }

      list.innerHTML = `
        <div style="background:#2c3e50; padding:20px; border-radius:12px; color:#ecf0f1; text-align:center;">
          <div style="font-size:1.2em; font-weight:600; margin-bottom:10px;">⚔️ ${p1} vs ${p2}</div>
          <div style="color:#7f8c8d; font-size:0.9em; margin-bottom:15px;">📅 ${formattedDate}</div>
          
          <div style="display:grid; grid-template-columns:1fr 1fr; gap:15px; text-align:center;">
            <div style="background:#34495e; padding:15px; border-radius:8px;">
              <div style="font-weight:bold; color:#ffffff; margin-bottom:5px; text-shadow: 0 1px 3px rgba(0,0,0,0.5);">⚪ ${p1} (Wit)</div>
              <div style="font-size:1.8em; font-weight:bold;">${s1} pt</div>
              <div style="font-size:0.9em; color:#bdc3c7; margin-top:5px;">🔄 ${turns1.length} beurten | 🎯 HR: ${h1}</div>
            </div>
            <div style="background:#34495e; padding:15px; border-radius:8px;">
              <div style="font-weight:bold; color:#f1c40f; margin-bottom:5px;">🟡 ${p2} (Geel)</div>
              <div style="font-size:1.8em; font-weight:bold;">${s2} pt</div>
              <div style="font-size:0.9em; color:#bdc3c7; margin-top:5px;">🔄 ${turns2.length} beurten | 🎯 HR: ${h2}</div>
            </div>
          </div>
          
          <p style="margin-top:15px; color:#95a5a6; font-size:0.85em; line-height:1.4;">
            ℹ️ Dit is alleen een overzicht.<br>Start een nieuwe match en vul de waarden handmatig in.
          </p>
        </div>
      `;
    } catch (e) {
      console.error('❌ Fout bij parsen backup:', e);
      list.innerHTML = '<p style="color:#e74c3c; text-align:center; padding:20px;">❌ Fout bij laden van backup</p>';
    }
  }
  
  modal.style.display = 'flex';
  console.log('✅ Modal getoond');
}

function closeBackupModal() {
  document.getElementById('backupRecoveryModal').style.display = 'none';
}
// 🏁 MATCH SAMENVATTING RENDEREN
function renderMatchSummary() {
  const p1 = state.player1;
  const p2 = state.player2;

  const avg1 = p1.turns.length > 0 ? (p1.score / p1.turns.length).toFixed(2).replace('.', ',') : '0,00';
  const avg2 = p2.turns.length > 0 ? (p2.score / p2.turns.length).toFixed(2).replace('.', ',') : '0,00';

  const tsg1 = p1.fixedTSG || '—';
  const tsg2 = p2.fixedTSG || '—';

  const statHTML = (emoji, label, value) => `
    <div class="summary-stat">
      <div class="summary-label">${emoji} ${label}</div>
      <div class="summary-value">${value}</div>
    </div>`;

  document.getElementById('summaryPlayer1').innerHTML = `
    <div class="summary-player-name">${state.currentMatch.p1} ⚪</div>
    ${statHTML('🔄', 'Beurten', p1.turns.length)}
    ${statHTML('🎯', 'Score', p1.score)}
    ${statHTML('📊', 'Gemiddelde', avg1)}
    ${statHTML('🌟', 'Hoogste Reeks', p1.highestSeries)}
    ${statHTML('📈', 'Te Spelen Gem.', tsg1)}
  `;

  document.getElementById('summaryPlayer2').innerHTML = `
    <div class="summary-player-name">${state.currentMatch.p2} 🟡</div>
    ${statHTML('🔄', 'Beurten', p2.turns.length)}
    ${statHTML('🎯', 'Score', p2.score)}
    ${statHTML('📊', 'Gemiddelde', avg2)}
    ${statHTML('🌟', 'Hoogste Reeks', p2.highestSeries)}
    ${statHTML('📈', 'Te Spelen Gem.', tsg2)}
  `;
}
// 🗣️ AUDIO FEEDBACK VOOR PUNTEN (Web Speech API)
let scoreVoice = null;
let lastSpeechTime = 0;
const SPEECH_COOLDOWN = 650; // ms - voorkomt overlappende geluiden bij snel klikken

function initScoreAudio() {
  // Browser laadt voices asynchroon; wacht op signaal of laad direct
  if (speechSynthesis.onvoiceschanged !== undefined) {
    speechSynthesis.onvoiceschanged = () => { loadDutchVoice(); };
  }
  loadDutchVoice();
}

function loadDutchVoice() {
  const voices = speechSynthesis.getVoices();
  if (!voices.length) return;
  
  // Filter op Nederlands, bij voorkeur mannelijk
  const nlVoices = voices.filter(v => v.lang.startsWith('nl'));
  // Probekende NL stemmen, fallback naar eerste NL stem
  scoreVoice = nlVoices.find(v => /male|mannelijk|david|xander|claas|robert/i.test(v.name.toLowerCase())) || nlVoices[0] || null;
}

function playScoreSound(currentPoints) {
  if (!window.speechSynthesis || currentPoints <= 0) return;
  const now = Date.now();
  if (now - lastSpeechTime < SPEECH_COOLDOWN) return; // Debounce

  if (!scoreVoice) loadDutchVoice();

  const utterance = new SpeechSynthesisUtterance(String(currentPoints));
  utterance.lang = 'nl-NL';
  if (scoreVoice) utterance.voice = scoreVoice;
  utterance.rate = 1.05; // Iets vlotter dan standaard
  utterance.pitch = 1.0;

  speechSynthesis.cancel(); // Stop vorige direct als die nog loopt
  speechSynthesis.speak(utterance);
  lastSpeechTime = now;
}

// Initialiseer bij laden script
initScoreAudio();
// ==================== GLOBAL EXPORTS ====================
window.loadStatsPage = loadStatsPage;
window.loadRankingPage = loadRankingPage;
window.showSpelerDetail = showSpelerDetail;
window.createExcelTableHTML = createExcelTableHTML;
window.calculateTargetValue = calculateTargetValue;
window.exportMacroKlassement = exportMacroKlassement;
window.exportSpelerData = exportSpelerData;
window.exportPlayerExcel = exportPlayerExcel;
window.printMacroKlassement = printMacroKlassement;
window.refreshKlassement = refreshKlassement;
window.showBackupOverview = showBackupOverview;
window.closeBackupModal = closeBackupModal;
window.renderMatchSummary = renderMatchSummary;

console.log('🎯 Excel VBA Macro stats.js functies geregistreerd');
