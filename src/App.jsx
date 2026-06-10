import { useState, useEffect, useRef, useCallback } from "react";

// ─── EXPORT EXCEL ─────────────────────────────────────────────────────────────
async function loadXLSX() {
  if (window.XLSX) return window.XLSX;
  await new Promise((res,rej)=>{
    const sc=document.createElement("script");
    sc.src="https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js";
    sc.onload=res; sc.onerror=rej; document.head.appendChild(sc);
  });
  return window.XLSX;
}

async function exportExcel(state) {
  const XLSX = await loadXLSX();
  const wb = XLSX.utils.book_new();
  const today = new Date().toISOString().split("T")[0];

  // 1. Prenotazioni
  const pren = (state.prenotazioni||[]).map(p=>({
    Data:p.date, Turno:p.turno, Nome:p.nome, Telefono:p.telefono||"",
    Persone:p.persone, Ora:p.ora, Tavolo:p.tavolo||"non assegnato", Note:p.note||""
  }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(pren.length?pren:[{Info:"Nessuna prenotazione"}]), "Prenotazioni");

  // 2. Food Cost cucina
  const fc = (state.menu||[]).map(m=>({
    Piatto:m.nome, Categoria:m.cat, "Prezzo (€)":m.prezzo, "Costo (€)":m.costo,
    "Food Cost %":m.fc, "Margine (€)":+(m.prezzo/1.10-m.costo).toFixed(2)
  }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(fc), "Food Cost Cucina");

  // 3. Food Cost pizze
  const fcp = (state.pizze||[]).map(m=>({
    Pizza:m.nome, "Prezzo (€)":m.prezzo, "Costo (€)":m.costo,
    "Food Cost %":m.fc, "Margine (€)":+(m.prezzo/1.10-m.costo).toFixed(2)
  }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(fcp), "Food Cost Pizze");

  // 4. Magazzini (bar, cucina, pizzeria, sala)
  ["bar","cucina","pizzeria","sala"].forEach(rep=>{
    const items=(state.stock?.[rep]||[]).map(i=>({
      Prodotto:i.name, Categoria:i.cat||"", "Qta attuale":i.qty, "Scorta minima":i.par,
      Unita:i.unit, "Da ordinare":i.qty<i.par?+(i.par-i.qty).toFixed(1):0
    }));
    if(items.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(items), "Magazzino "+rep);
  });

  // 5. Lista ordini (tutto sotto scorta)
  const ordini=[];
  ["bar","cucina","pizzeria","sala"].forEach(rep=>{
    (state.stock?.[rep]||[]).filter(i=>i.qty<i.par).forEach(i=>{
      ordini.push({Reparto:rep, Prodotto:i.name, "Da ordinare":+(i.par-i.qty).toFixed(1), Unita:i.unit});
    });
  });
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(ordini.length?ordini:[{Info:"Niente da ordinare"}]), "Ordini");

  // 6. Turni
  const GG=["Lun","Mar","Mer","Gio","Ven","Sab","Dom"];
  const turni=(state.staff||[]).map(s=>{
    const row={Nome:s.nome, Reparto:s.reparto};
    GG.forEach((g,d)=>{ const k=state.shifts?.[s.id]?.[d]||"riposo"; row[g]=SHIFT_TYPES[k]?.label||"Riposo"; });
    return row;
  });
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(turni.length?turni:[{Info:"Nessuno staff"}]), "Turni");

  // 7. Statistiche / storico
  const hist=(state.history||[]).map(h=>{
    const pren=h.prenotazioni||[];
    return {Data:h.date, Prenotazioni:pren.length, Coperti:pren.reduce((a,p)=>a+Number(p.persone),0)};
  });
  const todayPren=(state.prenotazioni||[]).filter(p=>p.date===today);
  hist.push({Data:today+" (oggi)", Prenotazioni:todayPren.length, Coperti:todayPren.reduce((a,p)=>a+Number(p.persone),0)});
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(hist), "Statistiche");

  XLSX.writeFile(wb, `Lido_Report_${today}.xlsx`);
}

// ─── STORAGE ────────────────────────────────────────────────────────────────
const SK = "lido_v14";
const load = async () => { try { const r = await window.storage.get(SK); return r ? JSON.parse(r.value) : null; } catch { return null; } };
const save = async (d) => { try { await window.storage.set(SK, JSON.stringify(d)); } catch {} };

// ─── PALETTE ────────────────────────────────────────────────────────────────
const C = {
  bg:"#07090f", card:"#0d1420", card2:"#131c2e", card3:"#182035",
  border:"#1a2640", accent:"#e8a020", text:"#dde3f0", muted:"#4e5e7a",
  green:"#10b981", red:"#ef4444", blue:"#3b82f6", purple:"#8b5cf6",
  orange:"#f59e0b", teal:"#14b8a6", yellow:"#fbbf24",
};
const RC = { direttore:"#e8a020", sala:"#10b981", bar:"#3b82f6", cucina:"#8b5cf6", pizzeria:"#e74c3c" };
const TABLE_STATES = {
  libero:   { label:"Libero",    color:C.green,  emoji:"🟢" },
  occupato: { label:"Occupato",  color:C.red,    emoji:"🔴" },
  pulire:   { label:"Da pulire", color:C.orange, emoji:"🟡" },
  riservato:{ label:"Riservato", color:C.purple, emoji:"🟣" },
};

// ─── TURNI / SHIFT TYPES ──────────────────────────────────────────────────────
const SHIFT_TYPES = {
  riposo:  {label:"Riposo",   short:"R",        orario:"—",                       color:"#5a6a85"},
  mattina: {label:"Mattina",  short:"Mattina",  orario:"7:30 – 15:30",            color:"#3b82f6"},
  sera:    {label:"Sera",     short:"Sera",     orario:"15:30 – 23:30",           color:"#8b5cf6"},
  cena:    {label:"Cena",     short:"Cena",     orario:"18:00 – 23:30",           color:"#e74c3c"},
  spezzato:{label:"Spezzato", short:"Spezzato", orario:"11:00-15:30 / 18:00-23:30",color:"#e8a020"},
  full:    {label:"Full",     short:"Full",     orario:"Giornata intera",         color:"#10b981"},
  giornata:{label:"9-18",     short:"9:00-18:00",orario:"9:00 – 18:00",           color:"#14b8a6"},
  pizza:   {label:"Pizza",    short:"10:30/19", orario:"10:30-15:30 / 19:00-23:30",color:"#f59e0b"},
};
const GIORNI = ["Lun","Mar","Mer","Gio","Ven","Sab","Dom"];

// Staff precaricato (reparto modificabile dal direttore)
const DEFAULT_STAFF = [
  {id:"st1", nome:"Marius Muntean",       reparto:"bar"},
  {id:"st2", nome:"Alessandro Tosi",      reparto:"sala"},
  {id:"st3", nome:"Desiree Cazziolato",   reparto:"sala"},
  {id:"st4", nome:"Emanuele Nocciolini",  reparto:"sala"},
  {id:"st5", nome:"Yulia Chiriac",        reparto:"sala"},
  {id:"st6", nome:"Christian Haruta",     reparto:"sala"},
  {id:"st7", nome:"Mia Fontanelli Corbini",reparto:"sala"},
  {id:"st8", nome:"Benedetta Carapelli",  reparto:"sala"},
  {id:"st9", nome:"Irena",                reparto:"sala"},
  {id:"st10",nome:"Curti",                reparto:"sala"},
  {id:"st11",nome:"Yulia",                reparto:"sala"},
  {id:"st12",nome:"Pietro",               reparto:"cucina"},
  {id:"st13",nome:"Elena",                reparto:"cucina"},
  {id:"st14",nome:"Tony",                 reparto:"cucina"},
  {id:"st15",nome:"Davide Chen",          reparto:"cucina"},
];

// ─── ROLES & PIN ─────────────────────────────────────────────────────────────
const ROLES = [
  {id:"direttore",label:"Direttore",emoji:"👔"},
  {id:"sala",     label:"Sala",     emoji:"🍽️"},
  {id:"bar",      label:"Bar",      emoji:"🍹"},
  {id:"cucina",   label:"Cucina",   emoji:"👨‍🍳"},
  {id:"pizzeria", label:"Pizzeria", emoji:"🍕"},
];
const DEFAULT_PINS = { direttore:"1234", sala:"1111", bar:"2222", cucina:"3333", pizzeria:"4444" };

const ZONE = [
  {id:"veranda",  label:"Veranda",     emoji:"🌅"},
  {id:"ala_ovest",label:"Ala Ovest",   emoji:"⬅️"},
  {id:"ala_est",  label:"Ala Est",     emoji:"➡️"},
  {id:"toretta",  label:"Toretta",     emoji:"🗼"},
  {id:"lounge_a", label:"Lounge A",    emoji:"🛋️"},
  {id:"lounge_b", label:"Lounge B",    emoji:"🛋️"},
];
const TURNI = ["Pranzo","Aperitivo","Cena"];

// ─── DEFAULT TABLES ──────────────────────────────────────────────────────────
const DEFAULT_TABLES = () => {
  const t = [];
  const add = (zona,n,posti,x,y) => t.push({id:`T${n}`,zona,numero:n,posti,x,y,label:`T${n}`});

  // Griglia ordinata: colonne uniformi, righe spaziate.
  // Helper per disporre N tavoli su una griglia di `cols` colonne
  const grid = (zona, startN, defs, cols=4) => {
    const xs = []; for(let c=0;c<cols;c++) xs.push(Math.round(12 + c*(76/(cols-1))));
    defs.forEach((posti,i)=>{
      const row = Math.floor(i/cols), col = i%cols;
      const y = 14 + row*22;
      add(zona, startN+i, posti, xs[col], y);
    });
  };

  // ALA OVEST — 14 tavoli, griglia 4 colonne
  grid("ala_ovest", 1, [4,4,4,6, 4,4,6,4, 4,4,2,4, 2,4], 4);
  // ALA EST — 14 tavoli, griglia 4 colonne
  grid("ala_est", 15, [4,4,4,6, 4,4,6,4, 4,4,2,4, 2,4], 4);
  // VERANDA — 6 tavoli, griglia 3 colonne
  grid("veranda", 29, [4,2,4, 6,6,4], 3);
  // TORETTA — 3 tavoli, griglia 3 colonne
  grid("toretta", 35, [2,4,2], 3);
  // LOUNGE A — 5 postazioni, griglia 3 colonne
  grid("lounge_a", 38, [4,2,6, 4,2], 3);
  // LOUNGE B — 5 postazioni, griglia 3 colonne
  grid("lounge_b", 43, [4,2,6, 4,2], 3);

  return t;
};

// ─── CHECKLIST TEMPLATES ─────────────────────────────────────────────────────
const CL_TPL = {
  sala:{
    Pranzo:["Controllare prenotazioni e quaderno","Aggiornare TheFork disponibilità","Assegnare tavoli ai camerieri","Allestire tavoli: tovaglie, posate, bicchieri","Verificare mise en place completa","Controllare menu e speciali del giorno","Briefing squadra","Verificare cassa e POS"],
    Aperitivo:["Allestire area aperitivo","Verificare dotazione stoviglie","Esporre menu cocktail","Briefing squadra: promozioni","Accendere impianto audio/luci"],
    Cena:["Controllare prenotazioni cena","Aggiornare TheFork turni serali","Assegnare tavoli camerieri","Verificare mise en place","Controllare illuminazione","Briefing serale: VIP, allergie, compleanni","Coordinare con cucina","Cassa e POS funzionanti"],
  },
  bar:{
    Pranzo:["Accendere macchina caffè e testare","Caricare frigo: acqua, bibite, vini","Tagliare guarnizioni fresche","Verificare stock spirits","Pulire bancone"],
    Aperitivo:["Mise en place cocktail aperitivo","Tagliare guarnizioni: limone, lime, menta","Caricare prosecco e vini freddi","Preparare stuzzichini","Aggiornare lavagna cocktail"],
    Cena:["Verificare carta vini ed esauriti","Preparare secchielli ghiaccio","Allestire stazione digestivi","Briefing con sala: vini prenotati","Ciclo pulizia macchina caffè"],
  },
  cucina:{
    Pranzo:["Verificare mise en place cucina","Controllare freschezza ingredienti","Preparare fondi e basi","Comunicare speciali alla sala","Verificare temperature frigoriferi"],
    Aperitivo:["Preparare finger food e stuzzichini","Aggiornare sala su esauriti","Mantenere ordine area lavoro"],
    Cena:["Controllare prenotazioni e coperti","Preparare mise en place cena","Verificare stock ingredienti","Comunicare esauriti a sala e bar","Pulizia e sanificazione cucina","Lista ordini per domani"],
  },
  pizzeria:{
    Pranzo:["Accendere e portare in temperatura il forno","Preparare/controllare i panetti di impasto","Verificare lievitazione impasto","Stendere base mise en place (pomodoro, mozzarella)","Tagliare e preparare i topping","Controllare farina e semola per stesura","Verificare freschezza ingredienti freschi"],
    Aperitivo:["Preparare pizzette/sfizi per aperitivo","Tenere forno in temperatura","Reintegrare mozzarella e pomodoro"],
    Cena:["Verificare temperatura forno per servizio","Controllare panetti sufficienti per la sera","Reintegrare tutti i topping in linea","Verificare stock impasto/farina","Coordinare con sala su tempi di uscita","Pulizia piano e forno a fine servizio","Lista ordini impasto/ingredienti per domani"],
  },
};
const STOCK_TPL = {
  bar:[
    {id:"b1",name:'Prosecco',unit:'bt',par:12,qty:50,cat:'Distillati & Liquori'},
    {id:"b2",name:'Aperol',unit:'bt',par:6,qty:14,cat:'Distillati & Liquori'},
    {id:"b3",name:'Campari Bitter',unit:'bt',par:2,qty:3,cat:'Distillati & Liquori'},
    {id:"b4",name:'Gin Bickens',unit:'bt',par:3,qty:9,cat:'Distillati & Liquori'},
    {id:"b5",name:'Cachaça',unit:'bt',par:1,qty:2,cat:'Distillati & Liquori'},
    {id:"b6",name:'Triple Sec',unit:'bt',par:1,qty:1,cat:'Distillati & Liquori'},
    {id:"b7",name:'Gin Bombay',unit:'bt',par:3,qty:11,cat:'Distillati & Liquori'},
    {id:"b8",name:'Tequila',unit:'bt',par:2,qty:4.5,cat:'Distillati & Liquori'},
    {id:"b9",name:'Jägermeister 100cl',unit:'bt',par:1,qty:1.5,cat:'Distillati & Liquori'},
    {id:"b10",name:'Amaro del Capo 100cl',unit:'bt',par:1,qty:1.5,cat:'Distillati & Liquori'},
    {id:"b11",name:'Montenegro 150cl',unit:'bt',par:1,qty:2,cat:'Distillati & Liquori'},
    {id:"b12",name:'Liquore Sambuco',unit:'bt',par:1,qty:1,cat:'Distillati & Liquori'},
    {id:"b13",name:'Limoncello',unit:'bt',par:1,qty:2.5,cat:'Distillati & Liquori'},
    {id:"b14",name:'Tennents',unit:'ct',par:2,qty:1.5,cat:'Birre (scatole 24)'},
    {id:"b15",name:'Forst',unit:'ct',par:2,qty:2,cat:'Birre (scatole 24)'},
    {id:"b16",name:'Ichnusa filtrata',unit:'ct',par:2,qty:1.5,cat:'Birre (scatole 24)'},
    {id:"b17",name:'Ichnusa non filtrata',unit:'ct',par:2,qty:2.5,cat:'Birre (scatole 24)'},
    {id:"b18",name:'Corona',unit:'ct',par:1,qty:1,cat:'Birre (scatole 24)'},
    {id:"b19",name:"Beck's",unit:'ct',par:1,qty:1,cat:'Birre (scatole 24)'},
    {id:"b20",name:'Ceres',unit:'ct',par:1,qty:1,cat:'Birre (scatole 24)'},
    {id:"b21",name:'Moretti',unit:'ct',par:1,qty:1,cat:'Birre (scatole 24)'},
    {id:"b22",name:'Bulldog',unit:'ct',par:1,qty:1,cat:'Birre (scatole 24)'},
    {id:"b23",name:'Peroni Nastro Azzurro',unit:'ct',par:1,qty:0.5,cat:'Birre (scatole 24)'},
    {id:"b24",name:'Heineken 0 alcol',unit:'ct',par:1,qty:0.5,cat:'Birre (scatole 24)'},
    {id:"b25",name:'Raffo',unit:'ct',par:1,qty:1.5,cat:'Birre (scatole 24)'},
    {id:"b26",name:'Messina',unit:'ct',par:1,qty:1,cat:'Birre (scatole 24)'},
    {id:"b27",name:'Menabrea',unit:'ct',par:2,qty:3,cat:'Birre (scatole 24)'},
    {id:"b28",name:'Heineken',unit:'ct',par:1,qty:1,cat:'Birre (scatole 24)'},
    {id:"b29",name:'Succo Arancia Sicilia',unit:'ct',par:1,qty:1.5,cat:'Succhi & Bevande (scatole 24)'},
    {id:"b30",name:'Succo Pesca',unit:'ct',par:1,qty:1.5,cat:'Succhi & Bevande (scatole 24)'},
    {id:"b31",name:'Succo Pera',unit:'ct',par:1,qty:1.5,cat:'Succhi & Bevande (scatole 24)'},
    {id:"b32",name:'Succo Arancia Rossa',unit:'ct',par:1,qty:0.5,cat:'Succhi & Bevande (scatole 24)'},
    {id:"b33",name:'Succo Albicocca',unit:'ct',par:1,qty:1,cat:'Succhi & Bevande (scatole 24)'},
    {id:"b34",name:'Succo ACE',unit:'ct',par:1,qty:1,cat:'Succhi & Bevande (scatole 24)'},
    {id:"b35",name:'Fuse Tea Limone',unit:'ct',par:1,qty:1,cat:'Succhi & Bevande (scatole 24)'},
    {id:"b36",name:'Fuse Tea Pesca',unit:'ct',par:1,qty:1,cat:'Succhi & Bevande (scatole 24)'},
    {id:"b37",name:'Gatorade Limone',unit:'ct',par:1,qty:1.5,cat:'Succhi & Bevande (scatole 24)'},
    {id:"b38",name:'Gatorade Arancia',unit:'ct',par:1,qty:1,cat:'Succhi & Bevande (scatole 24)'},
    {id:"b39",name:'Gatorade Blood Orange',unit:'pz',par:6,qty:6,cat:'Succhi & Bevande (scatole 24)'},
    {id:"b40",name:'Red Bull',unit:'ct',par:1,qty:1,cat:'Succhi & Bevande (scatole 24)'},
    {id:"b41",name:'Estathè Limone',unit:'ct',par:1,qty:1.5,cat:'Succhi & Bevande (scatole 24)'},
    {id:"b42",name:'Estathè Pesca',unit:'ct',par:1,qty:0.5,cat:'Succhi & Bevande (scatole 24)'},
    {id:"b43",name:'Sprite',unit:'ct',par:1,qty:0.5,cat:'Succhi & Bevande (scatole 24)'},
    {id:"b44",name:'Red Bull Lemon',unit:'ct',par:1,qty:1,cat:'Succhi & Bevande (scatole 24)'},
    {id:"b45",name:'Fanta',unit:'ct',par:1,qty:1,cat:'Succhi & Bevande (scatole 24)'},
    {id:"b46",name:'Coca lattina',unit:'ct',par:1,qty:1,cat:'Succhi & Bevande (scatole 24)'},
    {id:"b47",name:'Coca Zero lattina',unit:'ct',par:1,qty:1,cat:'Succhi & Bevande (scatole 24)'},
    {id:"b48",name:'Coca vetro',unit:'ct',par:2,qty:2.5,cat:'Succhi & Bevande (scatole 24)'},
    {id:"b49",name:'Coca Zero vetro',unit:'ct',par:2,qty:3,cat:'Succhi & Bevande (scatole 24)'},
    {id:"b50",name:'Crodino',unit:'ct',par:1,qty:1,cat:'Succhi & Bevande (scatole 24)'},
    {id:"b51",name:'Campari Soda',unit:'ct',par:1,qty:2,cat:'Succhi & Bevande (scatole 24)'},
    {id:"b52",name:'Tassoni Cedrata',unit:'ct',par:1,qty:1,cat:'Succhi & Bevande (scatole 24)'},
    {id:"b53",name:'Ginger Beer & Chilli',unit:'ct',par:1,qty:1,cat:'Schweppes Premium'},
    {id:"b54",name:'Ginger Ale',unit:'ct',par:1,qty:1,cat:'Schweppes Premium'},
    {id:"b55",name:'Lemon & Quinine',unit:'ct',par:2,qty:2,cat:'Schweppes Premium'},
    {id:"b56",name:'Touch of Lime Tonic',unit:'ct',par:2,qty:2,cat:'Schweppes Premium'},
    {id:"b57",name:'Tonic Basil & Sicilian Lemon',unit:'ct',par:2,qty:2,cat:'Schweppes Premium'},
    {id:"b58",name:'Tonica normale',unit:'ct',par:1,qty:0,cat:'Schweppes Premium'},
    {id:"b59",name:'Tonica al Pompelmo',unit:'ct',par:1,qty:1,cat:'Schweppes Premium'},
    {id:"b60",name:'Monster Nitro',unit:'pz',par:12,qty:12,cat:'Monster'},
    {id:"b61",name:'Monster VR46',unit:'pz',par:9,qty:9,cat:'Monster'},
    {id:"b62",name:'Monster normale',unit:'pz',par:12,qty:13,cat:'Monster'},
    {id:"b63",name:'Monster Mango Loco',unit:'pz',par:12,qty:14,cat:'Monster'},
    {id:"b64",name:'Lurisia Arancia',unit:'ct',par:1,qty:1,cat:'Lurisia'},
    {id:"b65",name:'Lurisia Arancia Rossa',unit:'ct',par:1,qty:1,cat:'Lurisia'},
    {id:"b66",name:'Lurisia Arancia Amara',unit:'ct',par:1,qty:1,cat:'Lurisia'},
    {id:"b67",name:'Lurisia Chinotto',unit:'ct',par:1,qty:1,cat:'Lurisia'},
    {id:"b68",name:'Lurisia Gazzosa',unit:'ct',par:1,qty:0,cat:'Lurisia'},
    {id:"b69",name:'Lurisia Lemon Soda',unit:'ct',par:1,qty:0,cat:'Lurisia'},
    {id:"b70",name:'Caffè (buste)',unit:'buste',par:4,qty:6,cat:'Caffetteria'},
    {id:"b71",name:'Ginseng',unit:'pz',par:1,qty:1,cat:'Caffetteria'},
    {id:"b72",name:'Orzo',unit:'pz',par:1,qty:1,cat:'Caffetteria'},
    {id:"b73",name:'Decaffeinato',unit:'pz',par:1,qty:2,cat:'Caffetteria'},
    {id:"b74",name:'Succo Ananas 20cl',unit:'ct',par:1,qty:0,cat:'Succhi 20cl'},
    {id:"b75",name:'Succo Mirtillo 20cl',unit:'ct',par:1,qty:0,cat:'Succhi 20cl'},
    {id:"b76",name:'Red Bull Tonica',unit:'ct',par:1,qty:0,cat:'Red Bull (gusti)'},
    {id:"b77",name:'Red Bull Frutti di Bosco',unit:'ct',par:1,qty:0,cat:'Red Bull (gusti)'},
    {id:"b78",name:'Limoni',unit:'pz',par:10,qty:0,cat:'Aperitivo & Food'},
    {id:"b79",name:'Lime',unit:'pz',par:10,qty:0,cat:'Aperitivo & Food'},
    {id:"b80",name:'San Carlo classica',unit:'scat',par:2,qty:2,cat:'Aperitivo & Food'},
    {id:"b81",name:'Tortillas miste GF/rustiche',unit:'scat',par:2,qty:2,cat:'Aperitivo & Food'},
    {id:"b82",name:'Taralli',unit:'scat',par:2,qty:0,cat:'Aperitivo & Food'},
    {id:"b83",name:'Stuzzichini aperitivo',unit:'scat',par:2,qty:0,cat:'Aperitivo & Food'},
    {id:"b84",name:'Fragole',unit:'kg',par:2,qty:0,cat:'Aperitivo & Food'},
    {id:"b85",name:'Zucchero di canna',unit:'scat',par:2,qty:1,cat:'Aperitivo & Food'},
    {id:"b86",name:'Acqua Frizz 0,5L',unit:'pz',par:60,qty:158,cat:'Acqua'},
    {id:"b87",name:'Acqua Nat 0,5L',unit:'pz',par:60,qty:106,cat:'Acqua'},
    {id:"b88",name:'Acqua Frizz 1L',unit:'pz',par:24,qty:26,cat:'Acqua'},
    {id:"b89",name:'Acqua Nat 1L',unit:'pz',par:24,qty:24,cat:'Acqua'}
  ],
  cucina:[
    {id:"k1",name:'Tonno pinna gialla',unit:'kg',par:3,qty:0,cat:'Pesce & Crudo'},
    {id:"k2",name:'Polpo',unit:'kg',par:4,qty:0,cat:'Pesce & Crudo'},
    {id:"k3",name:'Baccalà / Merluzzo',unit:'kg',par:3,qty:0,cat:'Pesce & Crudo'},
    {id:"k4",name:'Gallinella (filetti)',unit:'kg',par:2,qty:0,cat:'Pesce & Crudo'},
    {id:"k5",name:'Gamberi',unit:'kg',par:3,qty:0,cat:'Pesce & Crudo'},
    {id:"k6",name:'Gamberi rosa',unit:'kg',par:2,qty:0,cat:'Pesce & Crudo'},
    {id:"k7",name:'Calamari',unit:'kg',par:3,qty:0,cat:'Pesce & Crudo'},
    {id:"k8",name:'Vongole lupini',unit:'kg',par:4,qty:0,cat:'Pesce & Crudo'},
    {id:"k9",name:'Alici fresche',unit:'kg',par:2,qty:0,cat:'Pesce & Crudo'},
    {id:"k10",name:'Bottarga di muggine',unit:'pz',par:3,qty:0,cat:'Pesce & Crudo'},
    {id:"k11",name:'Acciughe del Cantabrico',unit:'pz',par:3,qty:0,cat:'Conserve'},
    {id:"k12",name:'Acciughe salate',unit:'pz',par:2,qty:0,cat:'Conserve'},
    {id:"k13",name:'Controfiletto',unit:'kg',par:4,qty:0,cat:'Carne'},
    {id:"k14",name:'Cinghiale (polpa)',unit:'kg',par:3,qty:0,cat:'Carne'},
    {id:"k15",name:'Fegatini di pollo',unit:'kg',par:2,qty:0,cat:'Carne'},
    {id:"k16",name:'Petto di pollo',unit:'kg',par:2,qty:0,cat:'Carne'},
    {id:"k17",name:'Tagliolini',unit:'pz',par:6,qty:0,cat:'Pasta & Pane'},
    {id:"k18",name:'Pici artigianali',unit:'pz',par:6,qty:0,cat:'Pasta & Pane'},
    {id:"k19",name:'Paccheri',unit:'pz',par:6,qty:0,cat:'Pasta & Pane'},
    {id:"k20",name:'Tortelli ricotta/spinaci',unit:'pz',par:5,qty:0,cat:'Pasta & Pane'},
    {id:"k21",name:'Gnocchi',unit:'kg',par:4,qty:0,cat:'Pasta & Pane'},
    {id:"k22",name:'Pane carasau',unit:'pz',par:6,qty:0,cat:'Pasta & Pane'},
    {id:"k23",name:'Crostini/pane',unit:'pz',par:6,qty:0,cat:'Pasta & Pane'},
    {id:"k24",name:'Crackers di riso',unit:'pz',par:2,qty:0,cat:'Pasta & Pane'},
    {id:"k25",name:'Farina 00',unit:'pz',par:5,qty:0,cat:'Pasta & Pane'},
    {id:"k26",name:'Stracciatella',unit:'kg',par:2,qty:0,cat:'Latticini'},
    {id:"k27",name:'Burrata',unit:'pz',par:10,qty:0,cat:'Latticini'},
    {id:"k28",name:'Pecorino romano',unit:'kg',par:2,qty:0,cat:'Latticini'},
    {id:"k29",name:'Burro',unit:'kg',par:1,qty:0,cat:'Latticini'},
    {id:"k30",name:'Ceci cotti',unit:'pz',par:4,qty:0,cat:'Dispensa'},
    {id:"k31",name:'Doppio concentrato',unit:'pz',par:4,qty:0,cat:'Dispensa'},
    {id:"k32",name:'Maionese',unit:'pz',par:2,qty:0,cat:'Dispensa'},
    {id:"k33",name:'Salsa soia',unit:'pz',par:2,qty:0,cat:'Dispensa'},
    {id:"k34",name:'Salsa barbecue',unit:'pz',par:2,qty:0,cat:'Dispensa'},
    {id:"k35",name:'Senape',unit:'pz',par:1,qty:0,cat:'Dispensa'},
    {id:"k36",name:'Capperi',unit:'pz',par:1,qty:0,cat:'Dispensa'},
    {id:"k37",name:'Pinoli',unit:'kg',par:1,qty:0,cat:'Frutta secca'},
    {id:"k38",name:'Pistacchio granella',unit:'kg',par:1,qty:0,cat:'Frutta secca'},
    {id:"k39",name:'Mandorle',unit:'kg',par:1,qty:0,cat:'Frutta secca'},
    {id:"k40",name:'Uvetta',unit:'kg',par:1,qty:0,cat:'Frutta secca'},
    {id:"k41",name:'Olio EVO',unit:'pz',par:4,qty:0,cat:'Olio & Sale'},
    {id:"k42",name:'Olio di semi (frittura)',unit:'pz',par:3,qty:0,cat:'Olio & Sale'},
    {id:"k43",name:'Sale fino',unit:'pz',par:2,qty:0,cat:'Olio & Sale'},
    {id:"k44",name:'Pepe nero',unit:'pz',par:1,qty:0,cat:'Olio & Sale'},
    {id:"k45",name:'Aceto balsamico',unit:'pz',par:2,qty:0,cat:'Olio & Sale'},
    {id:"k46",name:'Patate',unit:'kg',par:10,qty:0,cat:'Verdura'},
    {id:"k47",name:'Spinaci',unit:'kg',par:4,qty:0,cat:'Verdura'},
    {id:"k48",name:'Insalata iceberg',unit:'kg',par:3,qty:0,cat:'Verdura'},
    {id:"k49",name:'Rucola',unit:'kg',par:2,qty:0,cat:'Verdura'},
    {id:"k50",name:'Pomodorini gialli',unit:'kg',par:3,qty:0,cat:'Verdura'},
    {id:"k51",name:'Pomodorini rossi',unit:'kg',par:3,qty:0,cat:'Verdura'},
    {id:"k52",name:'Arance',unit:'kg',par:3,qty:0,cat:'Verdura'},
    {id:"k53",name:'Limoni',unit:'kg',par:3,qty:0,cat:'Verdura'},
    {id:"k54",name:'Lime',unit:'kg',par:2,qty:0,cat:'Verdura'},
    {id:"k55",name:'Cipolla',unit:'kg',par:3,qty:0,cat:'Verdura'},
    {id:"k56",name:'Aglio',unit:'kg',par:1,qty:0,cat:'Verdura'},
    {id:"k57",name:'Carote',unit:'kg',par:3,qty:0,cat:'Verdura'},
    {id:"k58",name:'Prezzemolo',unit:'maz',par:4,qty:0,cat:'Verdura'},
    {id:"k59",name:'Zucchero',unit:'kg',par:2,qty:0,cat:'Dispensa'}
  ],
  sala:[{id:"s1",name:"Tovaglie",unit:"pz",par:50,qty:0},{id:"s2",name:"Tovaglioli",unit:"pz",par:200,qty:0},{id:"s3",name:"Candele/lumi",unit:"pz",par:20,qty:0},{id:"s4",name:"Menu plastificati",unit:"pz",par:20,qty:0},{id:"s5",name:"Sali e pepi",unit:"set",par:15,qty:0}],
  pizzeria:[
    {id:"p1",name:'Farina 00 pizza',unit:'kg',par:25,qty:0,cat:'Impasto'},
    {id:"p2",name:'Semola rimacinata',unit:'kg',par:5,qty:0,cat:'Impasto'},
    {id:"p3",name:'Lievito di birra fresco',unit:'pz',par:4,qty:0,cat:'Impasto'},
    {id:"p4",name:'Sale grosso',unit:'kg',par:3,qty:0,cat:'Impasto'},
    {id:"p5",name:'Olio EVO',unit:'pz',par:4,qty:0,cat:'Impasto'},
    {id:"p6",name:'Polpa/passata pomodoro',unit:'kg',par:12,qty:0,cat:'Base'},
    {id:"p7",name:'Pelati',unit:'kg',par:6,qty:0,cat:'Base'},
    {id:"p8",name:'Mozzarella fior di latte',unit:'kg',par:10,qty:0,cat:'Latticini'},
    {id:"p9",name:'Mozzarella julienne',unit:'kg',par:8,qty:0,cat:'Latticini'},
    {id:"p10",name:'Mozzarella di bufala',unit:'kg',par:4,qty:0,cat:'Latticini'},
    {id:"p11",name:'Burrata',unit:'pz',par:10,qty:0,cat:'Latticini'},
    {id:"p12",name:'Stracciatella',unit:'kg',par:3,qty:0,cat:'Latticini'},
    {id:"p13",name:'Grana/Parmigiano',unit:'kg',par:2,qty:0,cat:'Latticini'},
    {id:"p14",name:'Gorgonzola',unit:'kg',par:2,qty:0,cat:'Latticini'},
    {id:"p15",name:'Scamorza affumicata',unit:'kg',par:2,qty:0,cat:'Latticini'},
    {id:"p16",name:'Ricotta',unit:'kg',par:2,qty:0,cat:'Latticini'},
    {id:"p17",name:'Prosciutto cotto',unit:'kg',par:3,qty:0,cat:'Salumi'},
    {id:"p18",name:'Prosciutto crudo',unit:'kg',par:3,qty:0,cat:'Salumi'},
    {id:"p19",name:'Speck',unit:'kg',par:2,qty:0,cat:'Salumi'},
    {id:"p20",name:'Salame piccante',unit:'kg',par:2,qty:0,cat:'Salumi'},
    {id:"p21",name:'Salsiccia',unit:'kg',par:3,qty:0,cat:'Salumi'},
    {id:"p22",name:'Nduja',unit:'kg',par:1,qty:0,cat:'Salumi'},
    {id:"p23",name:'Funghi champignon',unit:'kg',par:3,qty:0,cat:'Verdura'},
    {id:"p24",name:'Funghi misti',unit:'kg',par:2,qty:0,cat:'Verdura'},
    {id:"p25",name:'Melanzane',unit:'kg',par:3,qty:0,cat:'Verdura'},
    {id:"p26",name:'Zucchine',unit:'kg',par:3,qty:0,cat:'Verdura'},
    {id:"p27",name:'Peperoni',unit:'kg',par:2,qty:0,cat:'Verdura'},
    {id:"p28",name:'Cipolla',unit:'kg',par:3,qty:0,cat:'Verdura'},
    {id:"p29",name:'Pomodorini',unit:'kg',par:3,qty:0,cat:'Verdura'},
    {id:"p30",name:'Rucola',unit:'kg',par:2,qty:0,cat:'Verdura'},
    {id:"p31",name:'Patate',unit:'kg',par:4,qty:0,cat:'Verdura'},
    {id:"p32",name:'Olive nere',unit:'kg',par:2,qty:0,cat:'Conserve'},
    {id:"p33",name:'Capperi',unit:'pz',par:1,qty:0,cat:'Conserve'},
    {id:"p34",name:'Acciughe',unit:'pz',par:2,qty:0,cat:'Conserve'},
    {id:"p35",name:'Tonno',unit:'pz',par:3,qty:0,cat:'Conserve'},
    {id:"p36",name:'Carciofini',unit:'pz',par:3,qty:0,cat:'Conserve'},
    {id:"p37",name:'Wurstel',unit:'kg',par:2,qty:0,cat:'Conserve'},
    {id:"p38",name:'Mais',unit:'pz',par:2,qty:0,cat:'Conserve'},
    {id:"p39",name:'Basilico fresco',unit:'maz',par:6,qty:0,cat:'Aromi'},
    {id:"p40",name:'Origano',unit:'pz',par:2,qty:0,cat:'Aromi'},
    {id:"p41",name:'Peperoncino',unit:'pz',par:1,qty:0,cat:'Aromi'}
  ]
};;

// ─── UTILS ───────────────────────────────────────────────────────────────────
const MENU = [
  {nome:"Tartare di tonno pinna gialla, chips di riso e riduzione agli agrumi",cat:"Antipasti",prezzo:18,costo:3.6,fc:22.0,ing:[{n:"Tonno pinna gialla",q:120,u:"g"}, {n:"Chips di riso (crackers)",q:15,u:"g"}, {n:"Arancia",q:40,u:"g"}, {n:"Zucchero",q:10,u:"g"}, {n:"Olio EVO",q:10,u:"ml"}, {n:"Sale",q:2,u:"g"}]},
  {nome:"Alici fritte con maionese alla soia",cat:"Antipasti",prezzo:17,costo:2.25,fc:14.6,ing:[{n:"Alici fresche",q:150,u:"g"}, {n:"Farina",q:30,u:"g"}, {n:"Maionese",q:30,u:"g"}, {n:"Salsa soia",q:10,u:"ml"}, {n:"Sale",q:2,u:"g"}, {n:"Olio frittura",q:20,u:"ml"}]},
  {nome:"Baccalà mantecato con pane carasau e salsa verde",cat:"Antipasti",prezzo:16,costo:1.62,fc:11.1,ing:[{n:"Baccalà (merluzzo)",q:120,u:"g"}, {n:"Olio EVO",q:20,u:"ml"}, {n:"Pane carasau",q:30,u:"g"}, {n:"Prezzemolo",q:10,u:"g"}, {n:"Acciughe",q:10,u:"g"}, {n:"Sale",q:2,u:"g"}]},
  {nome:"Crostini di fegatini toscani e cipolle caramellate",cat:"Antipasti",prezzo:16,costo:1.52,fc:10.5,ing:[{n:"Fegatini di pollo",q:80,u:"g"}, {n:"Petto di pollo",q:40,u:"g"}, {n:"Pane (crostino)",q:60,u:"g"}, {n:"Capperi",q:10,u:"g"}, {n:"Acciughe",q:10,u:"g"}, {n:"Senape",q:5,u:"g"}, {n:"Burro",q:15,u:"g"}, {n:"Cipolla",q:60,u:"g"}, {n:"Zucchero",q:10,u:"g"}, {n:"Olio EVO",q:10,u:"ml"}]},
  {nome:"Tagliolini con bisque di gamberi, tartare di gamberi e stracciatella",cat:"Primi",prezzo:22,costo:3.73,fc:18.6,ing:[{n:"Tagliolini",q:100,u:"g"}, {n:"Gamberi (carapaci+polpa)",q:120,u:"g"}, {n:"Doppio concentrato",q:15,u:"g"}, {n:"Stracciatella",q:50,u:"g"}, {n:"Olio EVO",q:15,u:"ml"}, {n:"Limone",q:10,u:"g"}, {n:"Sale",q:3,u:"g"}]},
  {nome:"Pici artigianali alle vongole, granella di pistacchio e bottarga",cat:"Primi",prezzo:20,costo:2.89,fc:15.9,ing:[{n:"Pici artigianali",q:120,u:"g"}, {n:"Vongole",q:150,u:"g"}, {n:"Pistacchio granella",q:15,u:"g"}, {n:"Bottarga",q:8,u:"g"}, {n:"Prezzemolo",q:8,u:"g"}, {n:"Olio EVO",q:15,u:"ml"}, {n:"Sale",q:3,u:"g"}]},
  {nome:"Gnocchi al ragù di gallinella, pinoli, zest di limone e salsa verde",cat:"Primi",prezzo:19,costo:2.26,fc:13.1,ing:[{n:"Gallinella",q:100,u:"g"}, {n:"Pomodorini gialli",q:40,u:"g"}, {n:"Pomodorini rossi",q:40,u:"g"}, {n:"Pinoli",q:10,u:"g"}, {n:"Limone",q:10,u:"g"}, {n:"Prezzemolo",q:8,u:"g"}, {n:"Acciuga",q:8,u:"g"}, {n:"Olio EVO",q:15,u:"ml"}, {n:"Sale",q:3,u:"g"}]},
  {nome:"Paccheri cacio, pepe e tartare di gambero al lime",cat:"Primi",prezzo:19,costo:2.73,fc:15.8,ing:[{n:"Paccheri",q:100,u:"g"}, {n:"Pecorino",q:40,u:"g"}, {n:"Pepe",q:2,u:"g"}, {n:"Gamberi",q:80,u:"g"}, {n:"Lime",q:10,u:"g"}, {n:"Olio EVO",q:10,u:"ml"}, {n:"Sale",q:3,u:"g"}]},
  {nome:"Tortelli maremmani al ragù di cinghiale",cat:"Primi",prezzo:16,costo:2.67,fc:18.3,ing:[{n:"Tortelli",q:150,u:"g"}, {n:"Cinghiale (polpa)",q:80,u:"g"}, {n:"Doppio concentrato",q:15,u:"g"}, {n:"Carote",q:30,u:"g"}, {n:"Olio EVO",q:10,u:"ml"}, {n:"Sale",q:3,u:"g"}]},
  {nome:"Tonno tataky",cat:"Secondi",prezzo:22,costo:4.53,fc:22.7,ing:[{n:"Tonno pinna gialla",q:150,u:"g"}, {n:"Insalata iceberg",q:40,u:"g"}, {n:"Salsa soia",q:10,u:"ml"}, {n:"Maionese",q:20,u:"g"}, {n:"Olio EVO",q:10,u:"ml"}, {n:"Sale",q:2,u:"g"}]},
  {nome:"Polpo su crema di ceci e salsa barbecue",cat:"Secondi",prezzo:19,costo:3.5,fc:20.3,ing:[{n:"Polpo",q:200,u:"g"}, {n:"Ceci",q:100,u:"g"}, {n:"Salsa barbecue",q:20,u:"g"}, {n:"Olio EVO",q:15,u:"ml"}, {n:"Sale",q:3,u:"g"}]},
  {nome:"Frittura di calamari e gamberi rosa, maionese soia",cat:"Secondi",prezzo:19,costo:3.29,fc:19.0,ing:[{n:"Calamari",q:100,u:"g"}, {n:"Gamberi rosa",q:100,u:"g"}, {n:"Farina",q:40,u:"g"}, {n:"Maionese",q:20,u:"g"}, {n:"Salsa soia",q:10,u:"ml"}, {n:"Olio frittura",q:30,u:"ml"}, {n:"Sale",q:3,u:"g"}]},
  {nome:"Tagliata di controfiletto",cat:"Secondi",prezzo:20,costo:5.63,fc:31.0,ing:[{n:"Controfiletto",q:250,u:"g"}, {n:"Rucola",q:30,u:"g"}, {n:"Pomodorini gialli",q:30,u:"g"}, {n:"Pomodorini rossi",q:30,u:"g"}, {n:"Olio EVO",q:10,u:"ml"}, {n:"Sale",q:3,u:"g"}]},
  {nome:"Spinaci saltati con uvetta e mandorle",cat:"Contorni",prezzo:7,costo:1.25,fc:19.7,ing:[{n:"Spinaci",q:200,u:"g"}, {n:"Uvetta",q:15,u:"g"}, {n:"Mandorle",q:15,u:"g"}, {n:"Aglio",q:5,u:"g"}, {n:"Olio EVO",q:10,u:"ml"}, {n:"Sale",q:2,u:"g"}]},
  {nome:"Insalata verde",cat:"Contorni",prezzo:6,costo:0.66,fc:12.1,ing:[{n:"Insalata iceberg",q:80,u:"g"}, {n:"Rucola",q:30,u:"g"}, {n:"Pomodorini gialli",q:40,u:"g"}, {n:"Pomodorini rossi",q:40,u:"g"}]},
  {nome:"Patatine fritte",cat:"Contorni",prezzo:6,costo:1.38,fc:25.3,ing:[{n:"Patate",q:250,u:"g"}, {n:"Olio frittura",q:30,u:"ml"}, {n:"Sale",q:2,u:"g"}]},
];

const MENU_PIZZE = [
  {nome:"Margherita",cat:"Pizze",prezzo:7.0,costo:1.38,fc:21.7,ing:[{n:"Impasto (panetto)",q:250,u:"g"}, {n:"Pomodoro",q:100,u:"g"}, {n:"Mozzarella",q:100,u:"g"}, {n:"Basilico",q:5,u:"g"}, {n:"Olio EVO",q:8,u:"g"}]},
  {nome:"Marinara",cat:"Pizze",prezzo:6.0,costo:0.79,fc:14.4,ing:[{n:"Impasto (panetto)",q:250,u:"g"}, {n:"Pomodoro",q:120,u:"g"}, {n:"Aglio",q:10,u:"g"}, {n:"Origano",q:3,u:"g"}, {n:"Olio EVO",q:10,u:"g"}]},
  {nome:"Napoli",cat:"Pizze",prezzo:8.5,costo:1.61,fc:20.9,ing:[{n:"Impasto (panetto)",q:250,u:"g"}, {n:"Pomodoro",q:100,u:"g"}, {n:"Mozzarella",q:100,u:"g"}, {n:"Acciughe",q:20,u:"g"}, {n:"Capperi",q:10,u:"g"}, {n:"Origano",q:3,u:"g"}]},
  {nome:"Diavola",cat:"Pizze",prezzo:9.0,costo:2.04,fc:24.9,ing:[{n:"Impasto (panetto)",q:250,u:"g"}, {n:"Pomodoro",q:100,u:"g"}, {n:"Mozzarella",q:100,u:"g"}, {n:"Salame piccante",q:60,u:"g"}]},
  {nome:"Prosciutto e funghi",cat:"Pizze",prezzo:9.5,costo:1.98,fc:22.9,ing:[{n:"Impasto (panetto)",q:250,u:"g"}, {n:"Pomodoro",q:100,u:"g"}, {n:"Mozzarella",q:100,u:"g"}, {n:"Prosciutto cotto",q:50,u:"g"}, {n:"Funghi",q:50,u:"g"}]},
  {nome:"Capricciosa",cat:"Pizze",prezzo:10.0,costo:2.11,fc:23.2,ing:[{n:"Impasto (panetto)",q:250,u:"g"}, {n:"Pomodoro",q:100,u:"g"}, {n:"Mozzarella",q:100,u:"g"}, {n:"Prosciutto cotto",q:40,u:"g"}, {n:"Funghi",q:40,u:"g"}, {n:"Carciofini",q:40,u:"g"}, {n:"Olive",q:20,u:"g"}]},
  {nome:"Quattro formaggi",cat:"Pizze",prezzo:10.0,costo:2.07,fc:22.8,ing:[{n:"Impasto (panetto)",q:250,u:"g"}, {n:"Mozzarella",q:80,u:"g"}, {n:"Gorgonzola",q:40,u:"g"}, {n:"Scamorza",q:40,u:"g"}, {n:"Grana",q:20,u:"g"}]},
  {nome:"Quattro stagioni",cat:"Pizze",prezzo:10.0,costo:2.11,fc:23.2,ing:[{n:"Impasto (panetto)",q:250,u:"g"}, {n:"Pomodoro",q:100,u:"g"}, {n:"Mozzarella",q:100,u:"g"}, {n:"Prosciutto cotto",q:40,u:"g"}, {n:"Funghi",q:40,u:"g"}, {n:"Carciofini",q:40,u:"g"}, {n:"Olive",q:20,u:"g"}]},
  {nome:"Bufala e pomodorini",cat:"Pizze",prezzo:11.0,costo:2.35,fc:23.5,ing:[{n:"Impasto (panetto)",q:250,u:"g"}, {n:"Pomodoro",q:80,u:"g"}, {n:"Mozzarella di bufala",q:125,u:"g"}, {n:"Pomodorini",q:60,u:"g"}, {n:"Basilico",q:5,u:"g"}]},
  {nome:"Burrata e crudo",cat:"Pizze",prezzo:13.0,costo:3.91,fc:33.1,ing:[{n:"Impasto (panetto)",q:250,u:"g"}, {n:"Pomodoro",q:80,u:"g"}, {n:"Mozzarella",q:80,u:"g"}, {n:"Burrata",q:1,u:"pz"}, {n:"Prosciutto crudo",q:50,u:"g"}, {n:"Rucola",q:20,u:"g"}]},
  {nome:"Salsiccia e friarielli",cat:"Pizze",prezzo:11.0,costo:2.01,fc:20.1,ing:[{n:"Impasto (panetto)",q:250,u:"g"}, {n:"Mozzarella",q:100,u:"g"}, {n:"Salsiccia",q:80,u:"g"}, {n:"Funghi",q:40,u:"g"}, {n:"Olio EVO",q:10,u:"g"}]},
  {nome:"Tonno e cipolla",cat:"Pizze",prezzo:9.5,costo:1.86,fc:21.5,ing:[{n:"Impasto (panetto)",q:250,u:"g"}, {n:"Pomodoro",q:100,u:"g"}, {n:"Mozzarella",q:100,u:"g"}, {n:"Tonno",q:60,u:"g"}, {n:"Cipolla",q:40,u:"g"}]},
  {nome:"Vegetariana",cat:"Pizze",prezzo:10.0,costo:1.59,fc:17.5,ing:[{n:"Impasto (panetto)",q:250,u:"g"}, {n:"Pomodoro",q:100,u:"g"}, {n:"Mozzarella",q:100,u:"g"}, {n:"Melanzane",q:40,u:"g"}, {n:"Zucchine",q:40,u:"g"}, {n:"Peperoni",q:40,u:"g"}]},
  {nome:"Patate e salsiccia",cat:"Pizze",prezzo:11.0,costo:1.79,fc:17.9,ing:[{n:"Impasto (panetto)",q:250,u:"g"}, {n:"Mozzarella",q:100,u:"g"}, {n:"Patate",q:80,u:"g"}, {n:"Salsiccia",q:70,u:"g"}, {n:"Rosmarino",q:3,u:"g"}]},
  {nome:"Nduja e stracciatella",cat:"Pizze",prezzo:12.0,costo:2.32,fc:21.2,ing:[{n:"Impasto (panetto)",q:250,u:"g"}, {n:"Pomodoro",q:80,u:"g"}, {n:"Mozzarella",q:80,u:"g"}, {n:"Nduja",q:40,u:"g"}, {n:"Stracciatella",q:60,u:"g"}]},
  {nome:"Speck e gorgonzola",cat:"Pizze",prezzo:11.0,costo:2.4,fc:24.0,ing:[{n:"Impasto (panetto)",q:250,u:"g"}, {n:"Mozzarella",q:100,u:"g"}, {n:"Speck",q:50,u:"g"}, {n:"Gorgonzola",q:50,u:"g"}]},
];

// Prezzi materie prime: €/unità reale. 'v' = da verificare (peso confezione non rilevato)
const ING_PREZZI = {
  "Tonno pinna gialla":{p:25.0,u:"pz",v:true},
  "Chips di riso (crackers)":{p:11.81,u:"kg"},
  "Olio EVO":{p:6.18,u:"lt"},
  "Olio frittura":{p:2.44,u:"lt"},
  "Sale":{p:9.04,u:"pz",v:true},
  "Farina":{p:0.99,u:"kg"},
  "Maionese":{p:2.89,u:"kg"},
  "Salsa soia":{p:8.4,u:"lt"},
  "Acciuga del Cantabrico":{p:49.16,u:"kg"},
  "Acciughe":{p:12.52,u:"kg"},
  "Acciuga":{p:12.52,u:"kg"},
  "Aceto balsamico":{p:9.36,u:"lt"},
  "Baccalà (merluzzo)":{p:0.62,u:"kg",v:true},
  "Pane carasau":{p:13.45,u:"kg"},
  "Fegatini di pollo":{p:4.15,u:"pz",v:true},
  "Petto di pollo":{p:10.45,u:"kg"},
  "Pane (crostino)":{p:6.8,u:"kg"},
  "Capperi":{p:4.31,u:"kg"},
  "Senape":{p:4.55,u:"kg"},
  "Burro":{p:6.73,u:"kg"},
  "Tagliolini":{p:5.83,u:"kg"},
  "Doppio concentrato":{p:5.05,u:"kg"},
  "Stracciatella":{p:13.53,u:"kg"},
  "Pici artigianali":{p:5.47,u:"kg"},
  "Vongole":{p:2.34,u:"kg"},
  "Pistacchio granella":{p:40.14,u:"kg"},
  "Bottarga":{p:108.0,u:"kg"},
  "Gallinella":{p:9.72,u:"kg"},
  "Pinoli":{p:52.4,u:"kg"},
  "Paccheri":{p:6.42,u:"kg"},
  "Pecorino":{p:18.11,u:"kg"},
  "Pepe":{p:13.21,u:"kg"},
  "Tortelli":{p:8.02,u:"pz",v:true},
  "Cinghiale (polpa)":{p:5.28,u:"kg"},
  "Polpo":{p:12.4,u:"pz",v:true},
  "Ceci":{p:1.98,u:"kg"},
  "Salsa barbecue":{p:6.37,u:"kg"},
  "Calamari":{p:14.14,u:"kg"},
  "Gamberi rosa":{p:10.55,u:"kg"},
  "Controfiletto":{p:19.5,u:"pz",v:true},
  "Spinaci":{p:2.89,u:"pz",v:true},
  "Uvetta":{p:6.88,u:"pz",v:true},
  "Mandorle":{p:14.49,u:"kg"},
  "Patate":{p:2.53,u:"pz",v:true},
  "Burrata":{p:17.3,u:"kg"},
  "Salsiccia":{p:7.78,u:"pz",v:true},
  "Arancia":{p:2.0,u:"kg"},
  "Limone":{p:2.2,u:"kg"},
  "Lime":{p:4.5,u:"kg"},
  "Zucchero":{p:1.2,u:"kg"},
  "Zucchero di canna":{p:1.8,u:"kg"},
  "Alici fresche":{p:8.0,u:"kg"},
  "Gamberi":{p:16.0,u:"kg"},
  "Insalata iceberg":{p:2.0,u:"kg"},
  "Rucola":{p:6.0,u:"kg"},
  "Pomodorini gialli":{p:4.5,u:"kg"},
  "Pomodorini rossi":{p:3.5,u:"kg"},
  "Pomodorini":{p:3.8,u:"kg"},
  "Prezzemolo":{p:6.0,u:"kg"},
  "Cipolla":{p:1.2,u:"kg"},
  "Aglio":{p:5.0,u:"kg"},
  "Carote":{p:1.3,u:"kg"},
};

const today = () => new Date().toISOString().split("T")[0];
const fmtDate = (d) => { try { return new Date(d+"T12:00:00").toLocaleDateString("it-IT",{weekday:"long",day:"numeric",month:"long"}); } catch { return d; } };
const fmtDateShort = (d) => { try { return new Date(d+"T12:00:00").toLocaleDateString("it-IT",{day:"numeric",month:"short"}); } catch { return d; } };
const progress = (items) => !items?.length ? 0 : Math.round(items.filter(i=>i.done).length/items.length*100);
const uid = () => Math.random().toString(36).slice(2,9);

const initState = () => {
  const checks = {};
  ["sala","bar","cucina","pizzeria"].forEach(r => {
    checks[r]={};
    TURNI.forEach(t => { checks[r][t]=(CL_TPL[r][t]||[]).map((txt,i)=>({id:`${r}_${t}_${i}`,text:txt,done:false})); });
  });
  return {
    date:today(), checks,
    stock:JSON.parse(JSON.stringify(STOCK_TPL)),
    notes:[], prenotazioni:[],
    tableStatus:{}, // tableId -> stato
    staff: JSON.parse(JSON.stringify(DEFAULT_STAFF)),
    shifts: {}, // { staffId: {0..6: shiftTypeKey} }
    menu: JSON.parse(JSON.stringify(MENU)),
    pizze: JSON.parse(JSON.stringify(MENU_PIZZE)),
    ingPrezzi: JSON.parse(JSON.stringify(ING_PREZZI)),
    tables: DEFAULT_TABLES(),
    pins: {...DEFAULT_PINS},
    history:[], // array of daily snapshots
  };
};

// ─── SMALL UI ────────────────────────────────────────────────────────────────
const Ring = ({pct,size=48,stroke=4,color=C.accent}) => {
  const r=(size-stroke)/2,circ=2*Math.PI*r,dash=(pct/100)*circ;
  return <svg width={size} height={size} style={{transform:"rotate(-90deg)"}}>
    <circle cx={size/2} cy={size/2} r={r} fill="none" stroke={C.border} strokeWidth={stroke}/>
    <circle cx={size/2} cy={size/2} r={r} fill="none" stroke={color} strokeWidth={stroke}
      strokeDasharray={`${dash} ${circ}`} strokeLinecap="round" style={{transition:"stroke-dasharray .4s"}}/>
  </svg>;
};
const Badge = ({children,color=C.accent,small}) => (
  <span style={{background:color+"22",color,border:`1px solid ${color}44`,borderRadius:5,
    padding:small?"1px 6px":"2px 8px",fontSize:small?10:11,fontWeight:700,letterSpacing:.4,whiteSpace:"nowrap"}}>
    {children}
  </span>
);
const Btn = ({children,onClick,color=C.accent,outline,full,style:s={}}) => (
  <button onClick={onClick} style={{background:outline?"transparent":color,color:outline?color:"#fff",
    border:`1.5px solid ${color}`,borderRadius:10,padding:"10px 16px",fontFamily:"inherit",
    fontWeight:700,fontSize:13,cursor:"pointer",width:full?"100%":undefined,...s}}>
    {children}
  </button>
);
const Input = ({label,value,onChange,type="text",placeholder=""}) => (
  <div style={{marginBottom:11}}>
    {label&&<div style={{fontSize:11,color:C.muted,marginBottom:4,fontWeight:600}}>{label}</div>}
    <input type={type} value={value} onChange={e=>onChange(e.target.value)} placeholder={placeholder}
      style={{width:"100%",background:C.card2,border:`1px solid ${C.border}`,borderRadius:9,
        padding:"10px 12px",color:C.text,fontFamily:"inherit",fontSize:13,boxSizing:"border-box",outline:"none"}}/>
  </div>
);
const Modal = ({children,onClose,title}) => (
  <div style={{position:"fixed",inset:0,background:"rgba(0,0,0,.75)",zIndex:50,
    display:"flex",alignItems:"flex-end",justifyContent:"center"}} onClick={onClose}>
    <div style={{background:C.card,borderRadius:"20px 20px 0 0",padding:22,width:"100%",
      maxWidth:480,maxHeight:"92vh",overflowY:"auto"}} onClick={e=>e.stopPropagation()}>
      {title&&<div style={{fontSize:16,fontWeight:800,color:C.text,marginBottom:18}}>{title}</div>}
      {children}
    </div>
  </div>
);

// ─── PIN LOGIN ────────────────────────────────────────────────────────────────
function PinLogin({role,pin,onSuccess,onBack}) {
  const [entered,setEntered]=useState("");
  const [err,setErr]=useState(false);
  const color=RC[role];
  const ri=ROLES.find(r=>r.id===role);

  const press=(d) => {
    if(d==="del"){setEntered(e=>e.slice(0,-1));setErr(false);return;}
    const next=entered+d;
    setEntered(next);
    if(next.length===4){
      if(next===pin){onSuccess();}
      else{setErr(true);setEntered("");}
    }
  };

  return (
    <div style={{minHeight:"100vh",background:C.bg,display:"flex",flexDirection:"column",
      alignItems:"center",justifyContent:"center",padding:24,fontFamily:"'DM Sans',sans-serif"}}>
      <div style={{fontSize:40,marginBottom:8}}>{ri.emoji}</div>
      <div style={{fontSize:22,fontWeight:800,color:C.text,marginBottom:4}}>{ri.label}</div>
      <div style={{fontSize:13,color:C.muted,marginBottom:36}}>Inserisci il PIN (4 cifre)</div>

      {/* Dots */}
      <div style={{display:"flex",gap:16,marginBottom:32}}>
        {[0,1,2,3].map(i=>(
          <div key={i} style={{width:16,height:16,borderRadius:"50%",
            background:i<entered.length?(err?C.red:color):C.border,
            transition:"background .15s",border:`2px solid ${i<entered.length?(err?C.red:color):C.muted}`}}/>
        ))}
      </div>
      {err&&<div style={{fontSize:12,color:C.red,marginBottom:16,fontWeight:600}}>PIN errato, riprova</div>}

      {/* Keypad */}
      <div style={{display:"grid",gridTemplateColumns:"repeat(3,72px)",gap:10}}>
        {["1","2","3","4","5","6","7","8","9","","0","del"].map((d,i)=>(
          d===""?<div key={i}/>:
          <button key={i} onClick={()=>press(d)}
            style={{width:72,height:72,borderRadius:16,
              background:d==="del"?C.card2:C.card,
              border:`1.5px solid ${C.border}`,color:C.text,
              fontSize:d==="del"?18:24,fontWeight:d==="del"?400:700,
              cursor:"pointer",fontFamily:"inherit",transition:"all .1s"}}
            onMouseDown={e=>e.currentTarget.style.background=color+"33"}
            onMouseUp={e=>e.currentTarget.style.background=d==="del"?C.card2:C.card}>
            {d==="del"?"⌫":d}
          </button>
        ))}
      </div>
      <button onClick={onBack} style={{marginTop:28,background:"transparent",border:"none",
        color:C.muted,cursor:"pointer",fontFamily:"inherit",fontSize:13}}>← Torna alla selezione ruolo</button>
    </div>
  );
}

// ─── LOGIN SCREEN ─────────────────────────────────────────────────────────────
function Login({onLogin}) {
  const [choosingPin,setChoosingPin]=useState(null);
  const [pins,setPins]=useState(DEFAULT_PINS);

  useEffect(()=>{
    load().then(d=>{ if(d?.pins) setPins(d.pins); });
  },[]);

  if(choosingPin) return <PinLogin role={choosingPin} pin={pins[choosingPin]}
    onSuccess={()=>{setChoosingPin(null);onLogin(choosingPin);}} onBack={()=>setChoosingPin(null)}/>;

  return (
    <div style={{minHeight:"100vh",background:C.bg,display:"flex",flexDirection:"column",
      alignItems:"center",justifyContent:"center",padding:24,fontFamily:"'DM Sans',sans-serif"}}>
      <link href="https://fonts.googleapis.com/css2?family=DM+Sans:wght@300;400;500;600;700;800&display=swap" rel="stylesheet"/>
      <div style={{fontSize:54,marginBottom:6}}>🌊</div>
      <div style={{fontSize:27,fontWeight:800,color:C.text,letterSpacing:-0.5,marginBottom:2}}>
        LIDO <span style={{color:C.accent}}>MANAGER</span>
      </div>
      <div style={{fontSize:11,color:C.muted,letterSpacing:2,marginBottom:44}}>GESTIONE OPERATIVA</div>
      <div style={{width:"100%",maxWidth:360,display:"grid",gridTemplateColumns:"1fr 1fr",gap:10}}>
        {ROLES.map(r=>(
          <button key={r.id} onClick={()=>setChoosingPin(r.id)}
            style={{background:C.card,border:`1.5px solid ${C.border}`,borderRadius:16,
              padding:"22px 12px",cursor:"pointer",color:C.text,fontFamily:"inherit",
              display:"flex",flexDirection:"column",alignItems:"center",gap:8,transition:"all .2s"}}
            onMouseEnter={e=>{e.currentTarget.style.borderColor=RC[r.id];e.currentTarget.style.background=RC[r.id]+"20";}}
            onMouseLeave={e=>{e.currentTarget.style.borderColor=C.border;e.currentTarget.style.background=C.card;}}>
            <span style={{fontSize:34}}>{r.emoji}</span>
            <span style={{fontSize:14,fontWeight:700}}>{r.label}</span>
            <span style={{fontSize:10,color:C.muted}}>🔐 PIN richiesto</span>
          </button>
        ))}
      </div>
      <div style={{marginTop:28,fontSize:12,color:C.muted}}>{fmtDate(today())}</div>
    </div>
  );
}

// ─── CHECKLIST ───────────────────────────────────────────────────────────────
function Checklist({role,state,onToggle}) {
  const [turno,setTurno]=useState("Pranzo");
  const items=state.checks[role]?.[turno]||[];
  const pct=progress(items);
  const color=RC[role];
  return (
    <div style={{paddingBottom:80}}>
      <div style={{display:"flex",gap:7,marginBottom:14}}>
        {TURNI.map(t=>{const p=progress(state.checks[role]?.[t]||[]),act=t===turno;
          return <button key={t} onClick={()=>setTurno(t)}
            style={{flex:1,padding:"9px 4px",borderRadius:10,border:"none",cursor:"pointer",
              background:act?color:C.card2,color:act?"#fff":C.muted,fontFamily:"inherit",fontWeight:700,fontSize:12,
              display:"flex",flexDirection:"column",alignItems:"center",gap:2}}>
            <span>{t}</span><span style={{fontSize:10,opacity:.8}}>{p}%</span>
          </button>;
        })}
      </div>
      <div style={{background:C.card,borderRadius:12,padding:13,marginBottom:12,
        display:"flex",alignItems:"center",gap:13,border:`1px solid ${C.border}`}}>
        <div style={{position:"relative"}}>
          <Ring pct={pct} color={color} size={44} stroke={3}/>
          <div style={{position:"absolute",inset:0,display:"flex",alignItems:"center",
            justifyContent:"center",fontSize:9,fontWeight:700,color:C.text}}>{pct}%</div>
        </div>
        <div>
          <div style={{fontSize:14,fontWeight:700,color:C.text}}>{turno} — {items.filter(i=>i.done).length}/{items.length}</div>
          <div style={{fontSize:11,color:C.muted,marginTop:1}}>{pct===100?"✅ Completato!":pct===0?"Da iniziare":"In corso..."}</div>
        </div>
      </div>
      <div style={{display:"flex",flexDirection:"column",gap:7}}>
        {items.map((item,idx)=>(
          <button key={item.id} onClick={()=>onToggle(role,turno,idx)}
            style={{background:item.done?color+"18":C.card,border:`1px solid ${item.done?color+"55":C.border}`,
              borderRadius:11,padding:"12px 13px",cursor:"pointer",display:"flex",alignItems:"center",
              gap:11,textAlign:"left",color:C.text,fontFamily:"inherit",transition:"all .2s"}}>
            <div style={{width:20,height:20,borderRadius:5,flexShrink:0,background:item.done?color:"transparent",
              border:`2px solid ${item.done?color:C.muted}`,display:"flex",alignItems:"center",justifyContent:"center"}}>
              {item.done&&<span style={{fontSize:11,color:"#fff"}}>✓</span>}
            </div>
            <span style={{fontSize:13,fontWeight:item.done?400:500,color:item.done?C.muted:C.text,
              textDecoration:item.done?"line-through":"none"}}>{item.text}</span>
          </button>
        ))}
      </div>
    </div>
  );
}

// ─── STOCK & ORDINI ──────────────────────────────────────────────────────────
function Stock({role,state,onQty}) {
  const items=state.stock[role]||[];
  const color=RC[role];
  const critici=items.filter(i=>i.qty<i.par);
  const [search,setSearch]=useState("");
  const [collapsed,setCollapsed]=useState({});

  // round to avoid float noise
  const r1=(n)=>Math.round(n*10)/10;

  // group by category (fallback "Altro")
  const filtered = items.filter(i=>!search||i.name.toLowerCase().includes(search.toLowerCase()));
  const groups={};
  filtered.forEach(i=>{ const c=i.cat||"Altro"; (groups[c]=groups[c]||[]).push(i); });
  const cats=Object.keys(groups);

  const Row = (item) => {
    const low=item.qty<item.par;
    return (
      <div key={item.id} style={{background:C.card,border:`1px solid ${low?C.red+"55":C.border}`,borderRadius:11,padding:"10px 12px",marginBottom:6}}>
        <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:6}}>
          <span style={{fontSize:13,fontWeight:600,color:C.text}}>{item.name}</span>
          <Badge color={low?C.red:C.green} small>{low?"ORDINE":"OK"}</Badge>
        </div>
        <div style={{display:"flex",alignItems:"center",gap:6}}>
          <span style={{fontSize:11,color:C.muted,flex:1}}>Min: {item.par} {item.unit}</span>
          <button onClick={()=>onQty(role,item.id,Math.max(0,r1(item.qty-0.5)))} style={{width:26,height:26,borderRadius:7,border:`1px solid ${C.border}`,background:C.card2,color:C.text,cursor:"pointer",fontSize:13,fontFamily:"inherit"}}>−½</button>
          <button onClick={()=>onQty(role,item.id,Math.max(0,r1(item.qty-1)))} style={{width:26,height:26,borderRadius:7,border:`1px solid ${C.border}`,background:C.card2,color:C.text,cursor:"pointer",fontSize:15,fontFamily:"inherit"}}>−</button>
          <span style={{fontSize:16,fontWeight:700,color:low?C.red:C.green,minWidth:34,textAlign:"center"}}>{item.qty}</span>
          <button onClick={()=>onQty(role,item.id,r1(item.qty+1))} style={{width:26,height:26,borderRadius:7,border:`1px solid ${C.border}`,background:C.card2,color:C.text,cursor:"pointer",fontSize:15,fontFamily:"inherit"}}>+</button>
          <button onClick={()=>onQty(role,item.id,r1(item.qty+0.5))} style={{width:26,height:26,borderRadius:7,border:`1px solid ${C.border}`,background:C.card2,color:C.text,cursor:"pointer",fontSize:13,fontFamily:"inherit"}}>+½</button>
          <span style={{fontSize:11,color:C.muted,minWidth:30}}>{item.unit}</span>
        </div>
      </div>
    );
  };

  return (
    <div style={{paddingBottom:80}}>
      {critici.length>0&&<div style={{background:C.red+"18",border:`1px solid ${C.red}44`,borderRadius:12,
        padding:"11px 14px",marginBottom:12,display:"flex",alignItems:"center",gap:10}}>
        <span>⚠️</span>
        <div><div style={{fontSize:13,fontWeight:700,color:C.red}}>{critici.length} prodotti sotto scorta</div>
        <div style={{fontSize:11,color:C.muted}}>{critici.length} da riordinare — vedi scheda Ordini</div></div>
      </div>}

      {/* Search */}
      <input value={search} onChange={e=>setSearch(e.target.value)} placeholder="🔍 Cerca prodotto..."
        style={{width:"100%",background:C.card,border:`1px solid ${C.border}`,borderRadius:10,
          padding:"10px 12px",color:C.text,fontFamily:"inherit",fontSize:13,boxSizing:"border-box",
          outline:"none",marginBottom:12}}/>

      {cats.map(cat=>{
        const list=groups[cat];
        const catCritici=list.filter(i=>i.qty<i.par).length;
        const isOpen=!collapsed[cat];
        return <div key={cat} style={{marginBottom:10}}>
          <button onClick={()=>setCollapsed(c=>({...c,[cat]:!c[cat]}))}
            style={{width:"100%",background:C.card2,border:`1px solid ${C.border}`,borderRadius:10,
              padding:"10px 13px",cursor:"pointer",color:C.text,fontFamily:"inherit",
              display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:isOpen?7:0}}>
            <span style={{fontSize:13,fontWeight:700}}>{isOpen?"▾":"▸"} {cat}</span>
            <span style={{display:"flex",gap:6,alignItems:"center"}}>
              {catCritici>0&&<Badge color={C.red} small>{catCritici} da ord.</Badge>}
              <span style={{fontSize:11,color:C.muted}}>{list.length}</span>
            </span>
          </button>
          {isOpen&&list.map(Row)}
        </div>;
      })}
    </div>
  );
}
function Ordini({role,state}) {
  const items=(state.stock[role]||[]).filter(i=>i.qty<i.par);
  const r1=(n)=>Math.round(n*10)/10;
  if(!items.length) return <div style={{textAlign:"center",padding:"60px 0"}}><div style={{fontSize:44,marginBottom:10}}>✅</div><div style={{fontSize:15,fontWeight:700,color:C.text}}>Tutto in ordine!</div></div>;
  const groups={};
  items.forEach(i=>{ const c=i.cat||"Altro"; (groups[c]=groups[c]||[]).push(i); });
  return <div style={{paddingBottom:80}}>
    <div style={{background:C.card,border:`1px solid ${C.border}`,borderRadius:12,padding:"11px 13px",marginBottom:12}}>
      <div style={{fontSize:13,fontWeight:700,color:C.accent}}>📋 Lista ordini — {fmtDate(today())}</div>
      <div style={{fontSize:11,color:C.muted,marginTop:2}}>{items.length} prodotti da ordinare</div>
    </div>
    {Object.keys(groups).map(cat=>(
      <div key={cat} style={{marginBottom:12}}>
        <div style={{fontSize:12,fontWeight:700,color:C.muted,margin:"4px 2px 7px",textTransform:"uppercase",letterSpacing:.5}}>{cat}</div>
        {groups[cat].map(item=>(
          <div key={item.id} style={{background:C.card,border:`1px solid ${C.red}33`,borderRadius:11,padding:"10px 12px",marginBottom:6,display:"flex",alignItems:"center",justifyContent:"space-between"}}>
            <div><div style={{fontSize:13,fontWeight:600,color:C.text}}>{item.name}</div>
              <div style={{fontSize:11,color:C.muted,marginTop:2}}>Attuale: <span style={{color:C.red,fontWeight:700}}>{item.qty}</span> / Min: <span style={{fontWeight:700,color:C.text}}>{item.par}</span> {item.unit}</div></div>
            <div style={{textAlign:"right"}}><div style={{fontSize:10,color:C.muted}}>Da ordinare</div>
              <div style={{fontSize:16,fontWeight:800,color:C.accent}}>+{r1(item.par-item.qty)} {item.unit}</div></div>
          </div>
        ))}
      </div>
    ))}
  </div>;
}

// ─── MENU & FOOD COST ─────────────────────────────────────────────────────────
function Menu({showCost,data=MENU,cats=["Tutti","Antipasti","Primi","Secondi","Contorni"],canEdit=false,onEdit,prezzi={}}) {
  const [cat,setCat]=useState("Tutti");
  const [open,setOpen]=useState(null);
  const [editIdx,setEditIdx]=useState(null); // index in data being edited
  const [draft,setDraft]=useState(null);
  const fcColor=(fc)=> fc<=28?C.green : fc<=35?C.orange : C.red;
  const list=data.filter(m=>cat==="Tutti"||m.cat===cat);

  // calcola costo da ingredienti + listino prezzi
  const calcCosto=(ings)=>{
    let tot=0, mancanti=false;
    ings.forEach(ig=>{
      const pr=prezzi[ig.n];
      const q=parseFloat(ig.q)||0;
      if(pr){
        if(ig.u==="g"||ig.u==="ml") tot += pr.p*q/1000;
        else tot += pr.p*q; // pz
      } else { mancanti=true; }
    });
    return {costo:+tot.toFixed(2), mancanti};
  };

  const startEdit=(m)=>{
    const idx=data.findIndex(x=>x.nome===m.nome);
    setEditIdx(idx);
    setDraft({prezzo:String(m.prezzo),costo:String(m.costo),ing:m.ing.map(i=>({...i})),autoCalc:true});
  };
  const saveEdit=()=>{
    const prezzo=parseFloat(draft.prezzo)||0;
    const ings=draft.ing.map(i=>({...i,q:parseFloat(i.q)||0}));
    const auto=calcCosto(ings);
    const costo = draft.autoCalc ? auto.costo : (parseFloat(draft.costo)||0);
    const netto=prezzo/1.10;
    const fc=netto>0?+(costo/netto*100).toFixed(1):0;
    onEdit(editIdx,{prezzo,costo,fc,ing:ings});
    setEditIdx(null); setDraft(null);
  };
  return (
    <div style={{paddingBottom:80}}>
      {/* Cat filter */}
      <div style={{display:"flex",gap:6,marginBottom:14,overflowX:"auto",paddingBottom:4}}>
        {cats.map(c=>(
          <button key={c} onClick={()=>setCat(c)}
            style={{flex:"0 0 auto",padding:"8px 14px",borderRadius:9,border:"none",cursor:"pointer",
              whiteSpace:"nowrap",background:cat===c?RC.cucina:C.card2,color:cat===c?"#fff":C.muted,
              fontFamily:"inherit",fontWeight:700,fontSize:12}}>{c}</button>
        ))}
      </div>

      {showCost&&<div style={{background:C.card,border:`1px solid ${C.border}`,borderRadius:12,
        padding:"11px 14px",marginBottom:12,display:"flex",gap:18,alignItems:"center"}}>
        <div style={{textAlign:"center"}}>
          <div style={{fontSize:19,fontWeight:800,color:C.green}}>{(data.reduce((s,m)=>s+m.fc,0)/data.length).toFixed(1)}%</div>
          <div style={{fontSize:10,color:C.muted}}>Food cost medio</div>
        </div>
        <div style={{textAlign:"center"}}>
          <div style={{fontSize:19,fontWeight:800,color:C.accent}}>{data.length}</div>
          <div style={{fontSize:10,color:C.muted}}>Piatti</div>
        </div>
        <div style={{fontSize:11,color:C.muted,flex:1}}>Tocca un piatto per ingredienti e dettaglio costi</div>
      </div>}

      {cats.filter(c=>c!=="Tutti"&&(cat==="Tutti"||cat===c)).map(c=>{
        const items=list.filter(m=>m.cat===c);
        if(!items.length) return null;
        return <div key={c} style={{marginBottom:14}}>
          <div style={{fontSize:13,fontWeight:800,color:RC.cucina,letterSpacing:1,
            margin:"4px 2px 8px",textTransform:"uppercase"}}>{c}</div>
          {items.map((m,i)=>{
            const isOpen=open===m.nome;
            return <div key={i} style={{background:C.card,border:`1px solid ${isOpen?RC.cucina+"66":C.border}`,
              borderRadius:12,padding:"12px 14px",marginBottom:8}}>
              <div onClick={()=>setOpen(isOpen?null:m.nome)} style={{cursor:"pointer",
                display:"flex",alignItems:"flex-start",justifyContent:"space-between",gap:10}}>
                <div style={{flex:1}}>
                  <div style={{fontSize:14,fontWeight:600,color:C.text,lineHeight:1.3}}>{m.nome}</div>
                </div>
                <div style={{textAlign:"right",flexShrink:0}}>
                  <div style={{fontSize:16,fontWeight:800,color:C.text}}>{m.prezzo}€</div>
                  {showCost&&<div style={{fontSize:11,fontWeight:700,color:fcColor(m.fc)}}>FC {m.fc}%</div>}
                </div>
              </div>
              {isOpen&&<div style={{marginTop:10,paddingTop:10,borderTop:`1px solid ${C.border}`}}>
                <div style={{fontSize:11,fontWeight:700,color:C.muted,marginBottom:6}}>INGREDIENTI (per porzione):</div>
                <div style={{display:"flex",flexWrap:"wrap",gap:6,marginBottom:showCost?10:0}}>
                  {m.ing.map((ig,j)=>(
                    <span key={j} style={{background:C.card2,borderRadius:6,padding:"4px 9px",fontSize:11,color:C.text}}>
                      {ig.n} <span style={{color:C.muted}}>{ig.q}{ig.u}</span>
                    </span>
                  ))}
                </div>
                {showCost&&<div style={{display:"flex",gap:8}}>
                  <div style={{flex:1,background:C.red+"15",borderRadius:8,padding:"8px 10px",textAlign:"center"}}>
                    <div style={{fontSize:10,color:C.muted}}>Food cost</div>
                    <div style={{fontSize:14,fontWeight:800,color:C.red}}>{m.costo.toFixed(2)}€</div>
                  </div>
                  <div style={{flex:1,background:C.green+"15",borderRadius:8,padding:"8px 10px",textAlign:"center"}}>
                    <div style={{fontSize:10,color:C.muted}}>Margine</div>
                    <div style={{fontSize:14,fontWeight:800,color:C.green}}>{(m.prezzo/1.1-m.costo).toFixed(2)}€</div>
                  </div>
                  <div style={{flex:1,background:fcColor(m.fc)+"22",borderRadius:8,padding:"8px 10px",textAlign:"center"}}>
                    <div style={{fontSize:10,color:C.muted}}>Food cost %</div>
                    <div style={{fontSize:14,fontWeight:800,color:fcColor(m.fc)}}>{m.fc}%</div>
                  </div>
                </div>}
                {canEdit&&<button onClick={()=>startEdit(m)}
                  style={{marginTop:10,width:"100%",padding:"9px",borderRadius:9,border:`1.5px solid ${C.accent}`,
                    background:C.accent+"18",color:C.accent,cursor:"pointer",fontFamily:"inherit",
                    fontWeight:700,fontSize:13}}>✏️ Modifica grammature e prezzi</button>}
              </div>}
            </div>;
          })}
        </div>;
      })}

      {/* Modal modifica piatto */}
      {editIdx!==null && draft && (()=>{
        const ings=draft.ing.map(i=>({...i,q:parseFloat(i.q)||0}));
        const auto=calcCosto(ings);
        const costoUsato = draft.autoCalc ? auto.costo : (parseFloat(draft.costo)||0);
        const pr=parseFloat(draft.prezzo)||0;
        const fc=pr>0?(costoUsato/(pr/1.10)*100):0;
        const col=fc<=28?C.green:fc<=35?C.orange:C.red;
        return <Modal onClose={()=>{setEditIdx(null);setDraft(null);}} title={`✏️ ${data[editIdx]?.nome}`}>
          {/* prezzo */}
          <div style={{marginBottom:12}}>
            <div style={{fontSize:11,color:C.muted,marginBottom:4,fontWeight:600}}>Prezzo vendita (€)</div>
            <input type="number" step="0.5" value={draft.prezzo} onChange={e=>setDraft(d=>({...d,prezzo:e.target.value}))}
              style={{width:"100%",background:C.card2,border:`1px solid ${C.border}`,borderRadius:9,
                padding:"10px 12px",color:C.text,fontFamily:"inherit",fontSize:14,boxSizing:"border-box",outline:"none"}}/>
          </div>

          {/* toggle auto-calc */}
          <div style={{display:"flex",gap:8,marginBottom:10}}>
            <button onClick={()=>setDraft(d=>({...d,autoCalc:true}))}
              style={{flex:1,padding:"9px",borderRadius:9,border:`1.5px solid ${draft.autoCalc?C.green:C.border}`,
                background:draft.autoCalc?C.green+"22":"transparent",color:draft.autoCalc?C.green:C.muted,
                cursor:"pointer",fontFamily:"inherit",fontSize:12,fontWeight:700}}>
              🔄 Costo automatico
            </button>
            <button onClick={()=>setDraft(d=>({...d,autoCalc:false}))}
              style={{flex:1,padding:"9px",borderRadius:9,border:`1.5px solid ${!draft.autoCalc?C.accent:C.border}`,
                background:!draft.autoCalc?C.accent+"22":"transparent",color:!draft.autoCalc?C.accent:C.muted,
                cursor:"pointer",fontFamily:"inherit",fontSize:12,fontWeight:700}}>
              ✏️ Costo manuale
            </button>
          </div>

          {!draft.autoCalc && <div style={{marginBottom:12}}>
            <div style={{fontSize:11,color:C.muted,marginBottom:4,fontWeight:600}}>Costo ingredienti (€)</div>
            <input type="number" step="0.1" value={draft.costo} onChange={e=>setDraft(d=>({...d,costo:e.target.value}))}
              style={{width:"100%",background:C.card2,border:`1px solid ${C.border}`,borderRadius:9,
                padding:"10px 12px",color:C.text,fontFamily:"inherit",fontSize:14,boxSizing:"border-box",outline:"none"}}/>
          </div>}

          {/* food cost + costo live */}
          <div style={{background:col+"18",border:`1px solid ${col}55`,borderRadius:10,
            padding:"10px 14px",marginBottom:6,display:"flex",justifyContent:"space-between",alignItems:"center"}}>
            <div>
              <div style={{fontSize:10,color:C.muted}}>Costo {draft.autoCalc?"(da ingredienti)":"(manuale)"}</div>
              <div style={{fontSize:16,fontWeight:800,color:C.text}}>{costoUsato.toFixed(2)}€</div>
            </div>
            <div style={{textAlign:"right"}}>
              <div style={{fontSize:10,color:C.muted}}>Food cost</div>
              <div style={{fontSize:20,fontWeight:800,color:col}}>{fc.toFixed(1)}%</div>
            </div>
          </div>
          {draft.autoCalc && auto.mancanti && <div style={{fontSize:10,color:C.orange,marginBottom:10}}>
            ⚠️ Alcuni ingredienti non hanno prezzo a listino: il costo automatico è parziale. Aggiorna i prezzi nella scheda Listino o usa il costo manuale.
          </div>}

          <div style={{fontSize:11,color:C.muted,margin:"8px 0 8px",fontWeight:600}}>GRAMMATURE INGREDIENTI</div>
          <div style={{maxHeight:200,overflowY:"auto",marginBottom:14}}>
            {draft.ing.map((ig,j)=>{
              const hasPrice=!!prezzi[ig.n];
              return <div key={j} style={{display:"flex",alignItems:"center",gap:8,marginBottom:6}}>
                <span style={{flex:1,fontSize:12,color:hasPrice?C.text:C.orange}}>{ig.n}{!hasPrice&&" ⚠️"}</span>
                <input type="number" value={ig.q} onChange={e=>setDraft(d=>{const ing=[...d.ing];ing[j]={...ing[j],q:e.target.value};return{...d,ing};})}
                  style={{width:64,background:C.card2,border:`1px solid ${C.border}`,borderRadius:7,
                    padding:"6px 8px",color:C.text,fontFamily:"inherit",fontSize:13,textAlign:"center",outline:"none"}}/>
                <span style={{fontSize:11,color:C.muted,width:24}}>{ig.u}</span>
              </div>;
            })}
          </div>
          <div style={{display:"flex",gap:8}}>
            <Btn outline onClick={()=>{setEditIdx(null);setDraft(null);}} style={{flex:1}}>Annulla</Btn>
            <Btn onClick={saveEdit} style={{flex:2}}>💾 Salva</Btn>
          </div>
        </Modal>;
      })()}
    </div>
  );
}
function Note({role,state,onAdd}) {
  const [txt,setTxt]=useState("");
  const notes=state.notes.filter(n=>role==="direttore"||n.role===role);
  return <div style={{paddingBottom:80}}>
    {role!=="direttore"&&<div style={{marginBottom:14}}>
      <textarea value={txt} onChange={e=>setTxt(e.target.value)} placeholder="Scrivi una nota per il direttore..."
        style={{width:"100%",background:C.card,border:`1px solid ${C.border}`,borderRadius:12,padding:13,
          color:C.text,fontFamily:"inherit",fontSize:13,resize:"none",height:80,boxSizing:"border-box",outline:"none"}}/>
      <Btn full onClick={()=>{if(txt.trim()){onAdd({id:Date.now(),role,text:txt.trim(),
        time:new Date().toLocaleTimeString("it-IT",{hour:"2-digit",minute:"2-digit"}),date:today()});setTxt("");}}}
        style={{marginTop:7}}>📤 Invia segnalazione</Btn>
    </div>}
    {!notes.length&&<div style={{textAlign:"center",padding:"40px 0",color:C.muted,fontSize:13}}>Nessuna nota per oggi</div>}
    {notes.map(n=>(
      <div key={n.id} style={{background:C.card,border:`1px solid ${C.border}`,borderRadius:12,padding:"12px 13px",marginBottom:8}}>
        <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:5}}>
          <span style={{fontSize:15}}>{ROLES.find(r=>r.id===n.role)?.emoji}</span>
          <span style={{fontSize:12,fontWeight:700,color:RC[n.role]}}>{ROLES.find(r=>r.id===n.role)?.label}</span>
          <span style={{fontSize:10,color:C.muted,marginLeft:"auto"}}>{n.time}</span>
        </div>
        <div style={{fontSize:13,color:C.text}}>{n.text}</div>
      </div>
    ))}
  </div>;
}

// ─── PRENOTAZIONI ─────────────────────────────────────────────────────────────
function Prenotazioni({state,onAdd,onDelete,onAssign,turno}) {
  const [showForm,setShowForm]=useState(false);
  const [form,setForm]=useState({nome:"",persone:"2",ora:"12:30",note:"",telefono:""});
  const list=state.prenotazioni.filter(p=>p.date===today()&&p.turno===turno).sort((a,b)=>a.ora.localeCompare(b.ora));
  const totPax=list.reduce((s,p)=>s+Number(p.persone),0);
  const assegnate=list.filter(p=>p.tavolo).length;

  const handleAdd=()=>{
    if(!form.nome.trim()) return;
    onAdd({id:uid(),date:today(),turno,...form,persone:Number(form.persone),tavolo:null,stato:"confermata"});
    setForm({nome:"",persone:"2",ora:"12:30",note:"",telefono:""});
    setShowForm(false);
  };

  return <div style={{paddingBottom:80}}>
    {/* Stats bar */}
    <div style={{background:C.card,border:`1px solid ${C.border}`,borderRadius:12,padding:"11px 14px",marginBottom:12,display:"flex",gap:16,alignItems:"center"}}>
      {[["Prenotazioni",list.length,RC.sala],["Coperti",totPax,C.accent],["Assegnati",`${assegnate}/${list.length}`,assegnate===list.length&&list.length>0?C.green:C.orange]].map(([l,v,co])=>(
        <div key={l} style={{textAlign:"center"}}>
          <div style={{fontSize:20,fontWeight:800,color:co}}>{v}</div>
          <div style={{fontSize:10,color:C.muted}}>{l}</div>
        </div>
      ))}
      <Btn onClick={()=>setShowForm(true)} style={{marginLeft:"auto",padding:"8px 14px",fontSize:12}}>+ Nuova</Btn>
    </div>

    {!list.length&&<div style={{textAlign:"center",padding:"40px 0",color:C.muted,fontSize:13}}>Nessuna prenotazione per {turno}</div>}
    {list.map(p=>{
      const tav=p.tavolo?state.tables.find(t=>t.id===p.tavolo):null;
      return <div key={p.id} style={{background:C.card,border:`1px solid ${p.tavolo?RC.sala+"55":C.border}`,borderRadius:12,padding:"12px 13px",marginBottom:8}}>
        <div style={{display:"flex",alignItems:"flex-start",justifyContent:"space-between",marginBottom:5}}>
          <div>
            <span style={{fontSize:14,fontWeight:700,color:C.text}}>{p.nome}</span>
            {p.telefono&&<span style={{fontSize:11,color:C.muted,marginLeft:8}}>{p.telefono}</span>}
          </div>
          <div style={{display:"flex",gap:5,alignItems:"center",flexWrap:"wrap",justifyContent:"flex-end"}}>
            <Badge color={RC.sala} small>{p.persone} pax</Badge>
            <Badge color={C.blue} small>{p.ora}</Badge>
            <button onClick={()=>onDelete(p.id)} style={{background:"transparent",border:"none",color:C.muted,cursor:"pointer",fontSize:13,padding:"0 2px"}}>✕</button>
          </div>
        </div>
        {p.note&&<div style={{fontSize:11,color:C.muted,marginBottom:6,fontStyle:"italic"}}>{p.note}</div>}
        <div style={{display:"flex",alignItems:"center",gap:8}}>
          {tav
            ?<div style={{display:"flex",alignItems:"center",gap:7}}>
                <span style={{fontSize:11,color:C.green,fontWeight:700}}>✓ {tav.label||tav.id} ({tav.posti}p) — {ZONE.find(z=>z.id===tav.zona)?.label}</span>
                <button onClick={()=>onAssign(p.id,null)} style={{background:"transparent",border:"none",color:C.muted,cursor:"pointer",fontSize:11}}>cambia</button>
              </div>
            :<select onChange={e=>e.target.value&&onAssign(p.id,e.target.value)} defaultValue=""
                style={{flex:1,background:C.card2,border:`1px solid ${C.border}`,borderRadius:8,
                  color:C.text,padding:"6px 10px",fontFamily:"inherit",fontSize:12,cursor:"pointer"}}>
                <option value="">📍 Assegna tavolo...</option>
                {ZONE.map(z=>{
                  const avail=state.tables.filter(t=>t.zona===z.id&&t.posti>=p.persone&&
                    !state.prenotazioni.some(pr=>pr.tavolo===t.id&&pr.turno===p.turno&&pr.date===today()&&pr.id!==p.id));
                  return avail.length?<optgroup key={z.id} label={`${z.emoji} ${z.label}`}>
                    {avail.map(t=><option key={t.id} value={t.id}>{t.label||t.id} — {t.posti} posti</option>)}
                  </optgroup>:null;
                })}
              </select>}
        </div>
      </div>;
    })}

    {showForm&&<Modal onClose={()=>setShowForm(false)} title="➕ Nuova Prenotazione">
      <Input label="Nome / Cognome" value={form.nome} onChange={v=>setForm(f=>({...f,nome:v}))}/>
      <Input label="Telefono" value={form.telefono} onChange={v=>setForm(f=>({...f,telefono:v}))} type="tel"/>
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10,marginBottom:11}}>
        <Input label="Persone" value={form.persone} onChange={v=>setForm(f=>({...f,persone:v}))} type="number"/>
        <Input label="Orario" value={form.ora} onChange={v=>setForm(f=>({...f,ora:v}))} type="time"/>
      </div>
      <div style={{marginBottom:11}}>
        <div style={{fontSize:11,color:C.muted,marginBottom:4,fontWeight:600}}>Note (allergie, occasioni…)</div>
        <textarea value={form.note} onChange={e=>setForm(f=>({...f,note:e.target.value}))}
          style={{width:"100%",background:C.card2,border:`1px solid ${C.border}`,borderRadius:9,padding:"10px 12px",
            color:C.text,fontFamily:"inherit",fontSize:13,resize:"none",height:60,boxSizing:"border-box",outline:"none"}}/>
      </div>
      <div style={{display:"flex",gap:8}}>
        <Btn onClick={()=>setShowForm(false)} outline style={{flex:1}}>Annulla</Btn>
        <Btn onClick={handleAdd} style={{flex:2}}>✅ Conferma</Btn>
      </div>
    </Modal>}
  </div>;
}

// ─── MAPPA TAVOLI ─────────────────────────────────────────────────────────────
function MappaTavoli({state,turno,onAssignFromMap,onChangeStatus}) {
  const [zona,setZona]=useState("interni");
  const [selected,setSelected]=useState(null);

  const prenTurno=state.prenotazioni.filter(p=>p.date===today()&&p.turno===turno);
  const getPren=(tid)=>prenTurno.find(p=>p.tavolo===tid);
  const nonAssegnate=prenTurno.filter(p=>!p.tavolo);
  const zonaTavoli=state.tables.filter(t=>t.zona===zona);
  const getStatus=(tid)=>state.tableStatus[tid]||"libero";

  const getVisualState=(t)=>{
    const pren=getPren(t.id);
    if(pren) return {bg:C.red+"cc",border:C.red,text:"#fff",label:pren.nome.split(" ")[0]};
    const st=getStatus(t.id);
    const sc=TABLE_STATES[st]||TABLE_STATES.libero;
    return {bg:sc.color+"33",border:sc.color,text:sc.color,label:st==="libero"?"":sc.label.split(" ")[0]};
  };

  const zoneStats=ZONE.map(z=>({
    ...z,
    tot:state.tables.filter(t=>t.zona===z.id).length,
    occ:prenTurno.filter(p=>{const t=state.tables.find(tt=>tt.id===p.tavolo);return t?.zona===z.id;}).length,
  }));

  return <div style={{paddingBottom:80}}>
    {/* Zone tabs */}
    <div style={{display:"flex",gap:6,marginBottom:12,overflowX:"auto",paddingBottom:4}}>
      {zoneStats.map(z=>(
        <button key={z.id} onClick={()=>{setZona(z.id);setSelected(null);}}
          style={{flex:"0 0 auto",minWidth:72,padding:"8px 10px",borderRadius:10,border:"none",cursor:"pointer",
            background:zona===z.id?RC.sala:C.card2,color:zona===z.id?"#fff":C.muted,
            fontFamily:"inherit",fontWeight:700,fontSize:11,
            display:"flex",flexDirection:"column",alignItems:"center",gap:2}}>
          <span style={{whiteSpace:"nowrap"}}>{z.emoji} {z.label}</span>
          <span style={{fontSize:10,opacity:.8}}>{z.occ}/{z.tot}</span>
        </button>
      ))}
    </div>

    {/* Legenda */}
    <div style={{display:"flex",gap:10,marginBottom:10,flexWrap:"wrap"}}>
      {Object.entries(TABLE_STATES).map(([k,v])=>(
        <div key={k} style={{display:"flex",alignItems:"center",gap:4}}>
          <div style={{width:9,height:9,borderRadius:3,background:v.color,opacity:.85}}/>
          <span style={{fontSize:10,color:C.muted}}>{v.label}</span>
        </div>
      ))}
      <div style={{display:"flex",alignItems:"center",gap:4}}>
        <div style={{width:9,height:9,borderRadius:3,background:C.red,opacity:.85}}/>
        <span style={{fontSize:10,color:C.muted}}>Prenotato</span>
      </div>
    </div>

    {/* Canvas */}
    <div style={{background:C.card,border:`1px solid ${C.border}`,borderRadius:14,
      padding:10,marginBottom:12,position:"relative"}}>
      <div style={{position:"relative",width:"100%",paddingBottom:"80%",background:C.card2,borderRadius:10,overflow:"hidden"}}>
        {/* Zone label */}
        <div style={{position:"absolute",top:8,right:10,fontSize:11,color:C.muted,fontWeight:700,zIndex:1}}>
          {ZONE.find(z=>z.id===zona)?.emoji} {ZONE.find(z=>z.id===zona)?.label}
        </div>
        {zonaTavoli.map(t=>{
          const vs=getVisualState(t);
          const isSel=selected===t.id;
          const posti=t.posti;
          const w=posti>=8?62:posti>=6?56:posti>=4?50:42;
          const h=posti>=6?34:posti>=4?30:26;
          return <div key={t.id} onClick={()=>setSelected(isSel?null:t.id)}
            style={{position:"absolute",left:`${t.x}%`,top:`${t.y}%`,transform:"translate(-50%,-50%)",
              width:w,height:h,background:vs.bg,border:`2px solid ${isSel?C.yellow:vs.border}`,
              borderRadius:8,cursor:"pointer",display:"flex",flexDirection:"column",alignItems:"center",
              justifyContent:"center",transition:"all .15s",
              boxShadow:isSel?`0 0 0 3px ${C.yellow}55`:"none",zIndex:isSel?3:1}}>
            <span style={{fontSize:9,fontWeight:800,color:isSel?C.yellow:vs.text}}>{t.label||t.id}</span>
            <span style={{fontSize:8,color:isSel?C.yellow:vs.text,opacity:.85}}>{t.posti}p</span>
            {vs.label&&<span style={{fontSize:7,color:isSel?C.yellow:vs.text,opacity:.9,maxWidth:w-4,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{vs.label}</span>}
          </div>;
        })}
      </div>
    </div>

    {/* Dettaglio tavolo selezionato */}
    {selected&&(()=>{
      const t=state.tables.find(x=>x.id===selected);
      if(!t) return null;
      const pren=getPren(selected);
      const st=getStatus(selected);
      return <div style={{background:C.card,border:`1px solid ${C.yellow}55`,borderRadius:12,padding:"13px 14px",marginBottom:12}}>
        <div style={{fontSize:14,fontWeight:700,color:C.text,marginBottom:4}}>{t.label||t.id} — {t.posti} posti — {ZONE.find(z=>z.id===t.zona)?.label}</div>

        {/* Cambia stato */}
        <div style={{marginBottom:10}}>
          <div style={{fontSize:11,color:C.muted,marginBottom:6}}>Stato tavolo:</div>
          <div style={{display:"flex",gap:5,flexWrap:"wrap"}}>
            {Object.entries(TABLE_STATES).map(([k,v])=>(
              <button key={k} onClick={()=>onChangeStatus(t.id,k)}
                style={{padding:"5px 10px",borderRadius:8,border:`1.5px solid ${st===k?v.color:C.border}`,
                  background:st===k?v.color+"22":"transparent",color:st===k?v.color:C.muted,
                  cursor:"pointer",fontFamily:"inherit",fontSize:11,fontWeight:700}}>
                {v.emoji} {v.label}
              </button>
            ))}
          </div>
        </div>

        {pren
          ?<div>
              <div style={{fontSize:13,color:C.text,marginBottom:5}}>👤 <b>{pren.nome}</b> — {pren.persone} pax — {pren.ora}</div>
              {pren.note&&<div style={{fontSize:11,color:C.muted,fontStyle:"italic",marginBottom:8}}>{pren.note}</div>}
              <Btn onClick={()=>{onAssignFromMap(pren.id,null);setSelected(null);}} outline style={{fontSize:12,padding:"7px 13px"}}>🔄 Libera tavolo</Btn>
            </div>
          :<div>
              <div style={{fontSize:12,color:C.green,marginBottom:8}}>✅ Nessuna prenotazione assegnata</div>
              {nonAssegnate.filter(p=>p.persone<=t.posti).length>0&&<>
                <div style={{fontSize:11,color:C.muted,marginBottom:7}}>Assegna prenotazione:</div>
                {nonAssegnate.filter(p=>p.persone<=t.posti).map(p=>(
                  <button key={p.id} onClick={()=>{onAssignFromMap(p.id,t.id);setSelected(null);}}
                    style={{width:"100%",background:RC.sala+"20",border:`1px solid ${RC.sala}55`,borderRadius:9,
                      padding:"9px 12px",cursor:"pointer",color:C.text,fontFamily:"inherit",
                      display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:5}}>
                    <span style={{fontSize:13,fontWeight:600}}>{p.nome}</span>
                    <span style={{fontSize:11,color:C.muted}}>{p.persone} pax — {p.ora}</span>
                  </button>
                ))}
              </>}
            </div>}
      </div>;
    })()}

    {nonAssegnate.length>0&&<div style={{background:C.orange+"15",border:`1px solid ${C.orange}44`,borderRadius:12,padding:"11px 13px"}}>
      <div style={{fontSize:12,fontWeight:700,color:C.orange,marginBottom:7}}>⚠️ {nonAssegnate.length} senza tavolo</div>
      {nonAssegnate.map(p=><div key={p.id} style={{fontSize:12,color:C.muted,padding:"2px 0"}}>• {p.nome} — {p.persone} pax — {p.ora}</div>)}
    </div>}
  </div>;
}

// ─── EDITOR MAPPA ─────────────────────────────────────────────────────────────
function EditorMappa({state,onSaveTables,onSavePins}) {
  const [tab,setTab]=useState("tavoli");
  const [zona,setZona]=useState("interni");
  const [tables,setTables]=useState(JSON.parse(JSON.stringify(state.tables)));
  const [pins,setPins]=useState(JSON.parse(JSON.stringify(state.pins)));
  const [editTable,setEditTable]=useState(null); // table id being edited
  const [dragging,setDragging]=useState(null);
  const mapRef=useRef(null);

  const zonaTavoli=tables.filter(t=>t.zona===zona);

  // Drag on canvas
  const handleMapMove=(e)=>{
    if(!dragging||!mapRef.current) return;
    e.preventDefault();
    const rect=mapRef.current.getBoundingClientRect();
    const clientX=e.touches?e.touches[0].clientX:e.clientX;
    const clientY=e.touches?e.touches[0].clientY:e.clientY;
    const x=Math.max(5,Math.min(92,((clientX-rect.left)/rect.width)*100));
    const y=Math.max(5,Math.min(90,((clientY-rect.top)/rect.height)*100));
    setTables(prev=>prev.map(t=>t.id===dragging?{...t,x:Math.round(x),y:Math.round(y)}:t));
  };

  const addTable=()=>{
    const nums=tables.map(t=>t.numero).filter(Boolean);
    const nextN=(Math.max(0,...nums))+1;
    const newT={id:`T${nextN}`,zona,numero:nextN,posti:4,x:50,y:50,label:`T${nextN}`};
    setTables(prev=>[...prev,newT]);
  };

  const deleteTable=(id)=>setTables(prev=>prev.filter(t=>t.id!==id));

  const updateTable=(id,field,val)=>setTables(prev=>prev.map(t=>t.id===id?{...t,[field]:field==="posti"?Number(val):val}:t));

  const editingTable=editTable?tables.find(t=>t.id===editTable):null;

  return <div style={{paddingBottom:80}}>
    <div style={{display:"flex",gap:7,marginBottom:14}}>
      {[["tavoli","🗺️ Tavoli"],["pin","🔐 PIN"]].map(([k,l])=>(
        <button key={k} onClick={()=>setTab(k)}
          style={{flex:1,padding:"10px",borderRadius:10,border:"none",cursor:"pointer",
            background:tab===k?C.accent:C.card2,color:tab===k?"#fff":C.muted,
            fontFamily:"inherit",fontWeight:700,fontSize:13}}>
          {l}
        </button>
      ))}
    </div>

    {tab==="pin"&&<div>
      <div style={{background:C.card,border:`1px solid ${C.orange}44`,borderRadius:12,padding:"11px 13px",marginBottom:14}}>
        <div style={{fontSize:12,color:C.orange,fontWeight:700}}>⚠️ Attenzione</div>
        <div style={{fontSize:11,color:C.muted,marginTop:3}}>Cambiare il PIN lo applica subito per tutti. Comunica il nuovo PIN ai tuoi collaboratori.</div>
      </div>
      {ROLES.map(r=>(
        <div key={r.id} style={{background:C.card,border:`1px solid ${C.border}`,borderRadius:12,padding:"12px 13px",marginBottom:8}}>
          <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:8}}>
            <span style={{fontSize:18}}>{r.emoji}</span>
            <span style={{fontSize:14,fontWeight:700,color:C.text}}>{r.label}</span>
          </div>
          <div style={{display:"flex",gap:8,alignItems:"center"}}>
            <span style={{fontSize:11,color:C.muted}}>PIN:</span>
            <input type="number" value={pins[r.id]} onChange={e=>setPins(p=>({...p,[r.id]:e.target.value.slice(0,4)}))}
              style={{width:80,background:C.card2,border:`1px solid ${C.border}`,borderRadius:8,
                padding:"7px 10px",color:C.text,fontFamily:"inherit",fontSize:14,fontWeight:700,
                textAlign:"center",outline:"none"}}/>
          </div>
        </div>
      ))}
      <Btn full onClick={()=>onSavePins(pins)} style={{marginTop:8}}>💾 Salva PIN</Btn>
    </div>}

    {tab==="tavoli"&&<div>
      {/* Zone tabs */}
      <div style={{display:"flex",gap:6,marginBottom:12,overflowX:"auto",paddingBottom:4}}>
        {ZONE.map(z=>(
          <button key={z.id} onClick={()=>{setZona(z.id);setEditTable(null);}}
            style={{flex:"0 0 auto",padding:"8px 11px",borderRadius:10,border:"none",cursor:"pointer",
              whiteSpace:"nowrap",background:zona===z.id?RC.sala:C.card2,color:zona===z.id?"#fff":C.muted,
              fontFamily:"inherit",fontWeight:700,fontSize:11}}>
            {z.emoji} {z.label} ({tables.filter(t=>t.zona===z.id).length})
          </button>
        ))}
      </div>

      <div style={{background:C.card,border:`1px solid ${C.border}`,borderRadius:12,padding:10,marginBottom:12}}>
        <div style={{fontSize:11,color:C.muted,marginBottom:8}}>
          🖐️ Trascina i tavoli per riposizionarli. Tocca per selezionare.
        </div>
        <div ref={mapRef}
          style={{position:"relative",width:"100%",paddingBottom:"78%",background:C.card2,
            borderRadius:10,overflow:"hidden",cursor:"crosshair",touchAction:"none"}}
          onMouseMove={handleMapMove} onMouseUp={()=>setDragging(null)}
          onTouchMove={handleMapMove} onTouchEnd={()=>setDragging(null)}>
          {zonaTavoli.map(t=>{
            const isSel=editTable===t.id;
            const isDrag=dragging===t.id;
            const w=t.posti>=8?60:t.posti>=6?54:t.posti>=4?48:40;
            const h=t.posti>=6?32:28;
            return <div key={t.id}
              onMouseDown={e=>{e.preventDefault();setEditTable(t.id);setDragging(t.id);}}
              onTouchStart={e=>{e.preventDefault();setEditTable(t.id);setDragging(t.id);}}
              style={{position:"absolute",left:`${t.x}%`,top:`${t.y}%`,transform:"translate(-50%,-50%)",
                width:w,height:h,background:isSel?C.accent+"44":RC.sala+"22",
                border:`2px solid ${isSel?C.accent:RC.sala}`,borderRadius:8,
                cursor:isDrag?"grabbing":"grab",display:"flex",flexDirection:"column",
                alignItems:"center",justifyContent:"center",userSelect:"none",zIndex:isSel?3:1}}>
              <span style={{fontSize:9,fontWeight:800,color:isSel?C.accent:RC.sala}}>{t.label||t.id}</span>
              <span style={{fontSize:8,color:isSel?C.accent:C.muted}}>{t.posti}p</span>
            </div>;
          })}
        </div>
      </div>

      {/* Edit selected table */}
      {editingTable&&<div style={{background:C.card,border:`1px solid ${C.accent}55`,borderRadius:12,padding:"13px 14px",marginBottom:12}}>
        <div style={{fontSize:13,fontWeight:700,color:C.accent,marginBottom:10}}>✏️ Modifica {editingTable.label||editingTable.id}</div>
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8,marginBottom:8}}>
          <div>
            <div style={{fontSize:11,color:C.muted,marginBottom:4}}>Nome/Label</div>
            <input value={editingTable.label||editingTable.id} onChange={e=>updateTable(editingTable.id,"label",e.target.value)}
              style={{width:"100%",background:C.card2,border:`1px solid ${C.border}`,borderRadius:8,
                padding:"8px 10px",color:C.text,fontFamily:"inherit",fontSize:13,boxSizing:"border-box",outline:"none"}}/>
          </div>
          <div>
            <div style={{fontSize:11,color:C.muted,marginBottom:4}}>Posti</div>
            <input type="number" min={1} max={20} value={editingTable.posti} onChange={e=>updateTable(editingTable.id,"posti",e.target.value)}
              style={{width:"100%",background:C.card2,border:`1px solid ${C.border}`,borderRadius:8,
                padding:"8px 10px",color:C.text,fontFamily:"inherit",fontSize:13,boxSizing:"border-box",outline:"none"}}/>
          </div>
        </div>
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8,marginBottom:10}}>
          <div>
            <div style={{fontSize:11,color:C.muted,marginBottom:4}}>X (%)</div>
            <input type="number" min={0} max={100} value={editingTable.x} onChange={e=>updateTable(editingTable.id,"x",Number(e.target.value))}
              style={{width:"100%",background:C.card2,border:`1px solid ${C.border}`,borderRadius:8,
                padding:"8px 10px",color:C.text,fontFamily:"inherit",fontSize:13,boxSizing:"border-box",outline:"none"}}/>
          </div>
          <div>
            <div style={{fontSize:11,color:C.muted,marginBottom:4}}>Y (%)</div>
            <input type="number" min={0} max={100} value={editingTable.y} onChange={e=>updateTable(editingTable.id,"y",Number(e.target.value))}
              style={{width:"100%",background:C.card2,border:`1px solid ${C.border}`,borderRadius:8,
                padding:"8px 10px",color:C.text,fontFamily:"inherit",fontSize:13,boxSizing:"border-box",outline:"none"}}/>
          </div>
        </div>
        <div style={{display:"flex",gap:7}}>
          <Btn onClick={()=>deleteTable(editingTable.id)} outline color={C.red} style={{flex:1,fontSize:12,padding:"8px"}}>🗑️ Elimina</Btn>
          <Btn onClick={()=>setEditTable(null)} outline style={{flex:1,fontSize:12,padding:"8px"}}>Chiudi</Btn>
        </div>
      </div>}

      <div style={{display:"flex",gap:8,marginBottom:10}}>
        <Btn onClick={addTable} outline style={{flex:1,fontSize:12}}>➕ Aggiungi tavolo</Btn>
        <Btn onClick={()=>onSaveTables(tables)} style={{flex:2,fontSize:12}}>💾 Salva mappa</Btn>
      </div>
    </div>}
  </div>;
}

// ─── LISTINO PREZZI MATERIE PRIME ─────────────────────────────────────────────
function Listino({state,onUpdatePrice}) {
  const [search,setSearch]=useState("");
  const prezzi=state.ingPrezzi||{};
  const names=Object.keys(prezzi).filter(n=>!search||n.toLowerCase().includes(search.toLowerCase())).sort();
  const daVerificare=Object.entries(prezzi).filter(([,d])=>d.v).length;

  return (
    <div style={{paddingBottom:80}}>
      <div style={{background:`linear-gradient(135deg, ${C.accent}22, ${C.teal}22)`,
        border:`1px solid ${C.accent}55`,borderRadius:14,padding:"13px 15px",marginBottom:14}}>
        <div style={{fontSize:15,fontWeight:800,color:C.text,marginBottom:3}}>💶 Listino materie prime</div>
        <div style={{fontSize:12,color:C.muted}}>I costi dei piatti si calcolano da qui. Aggiorna un prezzo e il food cost si ricalcola.</div>
      </div>

      {daVerificare>0 && <div style={{background:C.orange+"15",border:`1px solid ${C.orange}44`,borderRadius:12,
        padding:"11px 14px",marginBottom:12}}>
        <div style={{fontSize:12,fontWeight:700,color:C.orange}}>⚠️ {daVerificare} prezzi da verificare</div>
        <div style={{fontSize:11,color:C.muted,marginTop:2}}>Per questi non ho rilevato il peso della confezione: controlla che il prezzo sia per kg/lt/pz corretto.</div>
      </div>}

      <input value={search} onChange={e=>setSearch(e.target.value)} placeholder="🔍 Cerca materia prima..."
        style={{width:"100%",background:C.card,border:`1px solid ${C.border}`,borderRadius:10,
          padding:"10px 12px",color:C.text,fontFamily:"inherit",fontSize:13,boxSizing:"border-box",
          outline:"none",marginBottom:12}}/>

      {names.map(n=>{
        const d=prezzi[n];
        return <div key={n} style={{background:C.card,border:`1px solid ${d.v?C.orange+"55":C.border}`,
          borderRadius:11,padding:"11px 13px",marginBottom:7,display:"flex",alignItems:"center",gap:10}}>
          <span style={{flex:1,fontSize:13,color:C.text}}>{n}{d.v&&<span style={{color:C.orange}}> ⚠️</span>}</span>
          <span style={{fontSize:12,color:C.muted}}>€</span>
          <input type="number" step="0.01" value={d.p}
            onChange={e=>onUpdatePrice(n,parseFloat(e.target.value)||0)}
            style={{width:74,background:C.card2,border:`1px solid ${C.border}`,borderRadius:7,
              padding:"7px 8px",color:C.text,fontFamily:"inherit",fontSize:13,textAlign:"right",outline:"none"}}/>
          <span style={{fontSize:11,color:C.muted,width:26}}>/{d.u}</span>
        </div>;
      })}
      {!names.length&&<div style={{textAlign:"center",padding:"30px 0",color:C.muted,fontSize:13}}>Nessun risultato</div>}
    </div>
  );
}

// ─── ANALISI FOOD COST (AI) ───────────────────────────────────────────────────
function FoodCostAI({state}) {
  const [tab,setTab]=useState("piatti");      // piatti | spingere | simulatore
  const all=[...(state?.menu||MENU), ...(state?.pizze||MENU_PIZZE)];
  const fcColor=(fc)=> fc<=20?C.green : fc<=30?"#7cb342" : fc<=35?C.orange : C.red;

  // ── Analisi: ordina per margine e per food cost ──
  const withMargin = all.map(m=>({
    ...m, margine: +(m.prezzo/1.10 - m.costo).toFixed(2),
  }));
  const fcMedio = (all.reduce((s,m)=>s+m.fc,0)/all.length).toFixed(1);
  const margineMedio = (withMargin.reduce((s,m)=>s+m.margine,0)/withMargin.length).toFixed(2);

  // piatti da spingere: alto margine assoluto + food cost basso
  const daSpingere = [...withMargin].sort((a,b)=>{
    const scoreA = a.margine - a.fc*0.05;
    const scoreB = b.margine - b.fc*0.05;
    return scoreB-scoreA;
  }).slice(0,5);
  // piatti critici: food cost alto
  const critici = [...withMargin].filter(m=>m.fc>30).sort((a,b)=>b.fc-a.fc);

  // ── Simulatore nuovo piatto ──
  const [ingsCost,setIngsCost]=useState("");
  const [targetFc,setTargetFc]=useState(28);
  const costoNum = parseFloat(ingsCost)||0;
  const prezzoConsigliato = costoNum>0 ? (costoNum/(targetFc/100))*1.10 : 0;
  const arrotonda=(n)=> Math.ceil(n*2)/2; // arrotonda a 0.50

  const Section=({children})=> <div style={{paddingBottom:80}}>{children}</div>;

  return (
    <Section>
      {/* Intro AI */}
      <div style={{background:`linear-gradient(135deg, ${C.accent}22, ${C.purple}22)`,
        border:`1px solid ${C.accent}55`,borderRadius:14,padding:"14px 16px",marginBottom:14}}>
        <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:4}}>
          <span style={{fontSize:20}}>🤖</span>
          <span style={{fontSize:15,fontWeight:800,color:C.text}}>Analisi Food Cost</span>
        </div>
        <div style={{fontSize:12,color:C.muted}}>
          Suggerimenti automatici sui tuoi {all.length} piatti. Food cost medio <b style={{color:fcColor(fcMedio)}}>{fcMedio}%</b> · margine medio <b style={{color:C.green}}>{margineMedio}€</b>
        </div>
      </div>

      {/* Tabs */}
      <div style={{display:"flex",gap:6,marginBottom:14}}>
        {[["piatti","📊 Tutti"],["spingere","🚀 Da spingere"],["simulatore","🧮 Nuovo piatto"]].map(([k,l])=>(
          <button key={k} onClick={()=>setTab(k)}
            style={{flex:1,padding:"9px 4px",borderRadius:10,border:"none",cursor:"pointer",
              background:tab===k?C.accent:C.card2,color:tab===k?"#fff":C.muted,
              fontFamily:"inherit",fontWeight:700,fontSize:12}}>{l}</button>
        ))}
      </div>

      {/* ── TAB: tutti i piatti ordinati per margine ── */}
      {tab==="piatti" && <>
        <div style={{fontSize:12,color:C.muted,marginBottom:8}}>Ordinati per food cost (dal migliore al peggiore):</div>
        {[...withMargin].sort((a,b)=>a.fc-b.fc).map((m,i)=>(
          <div key={i} style={{background:C.card,border:`1px solid ${C.border}`,borderRadius:11,
            padding:"11px 13px",marginBottom:7,display:"flex",alignItems:"center",gap:10}}>
            <div style={{width:46,textAlign:"center"}}>
              <div style={{fontSize:16,fontWeight:800,color:fcColor(m.fc)}}>{m.fc}%</div>
            </div>
            <div style={{flex:1}}>
              <div style={{fontSize:13,fontWeight:600,color:C.text}}>{m.nome}</div>
              <div style={{fontSize:11,color:C.muted}}>Costo {m.costo}€ · Vendi {m.prezzo}€ · Margine <b style={{color:C.green}}>{m.margine}€</b></div>
            </div>
            <div style={{width:8,height:38,borderRadius:4,background:fcColor(m.fc)}}/>
          </div>
        ))}
      </>}

      {/* ── TAB: da spingere ── */}
      {tab==="spingere" && <>
        <div style={{background:C.green+"15",border:`1px solid ${C.green}44`,borderRadius:12,
          padding:"12px 14px",marginBottom:12}}>
          <div style={{fontSize:13,fontWeight:700,color:C.green,marginBottom:3}}>🚀 I 5 piatti più redditizi</div>
          <div style={{fontSize:11,color:C.muted}}>Alto margine e food cost basso: spingili con i camerieri, mettili in evidenza nel menu.</div>
        </div>
        {daSpingere.map((m,i)=>(
          <div key={i} style={{background:C.card,border:`1px solid ${C.green}44`,borderRadius:11,
            padding:"12px 13px",marginBottom:7}}>
            <div style={{display:"flex",alignItems:"center",gap:8}}>
              <span style={{fontSize:18,fontWeight:800,color:C.green}}>#{i+1}</span>
              <div style={{flex:1}}>
                <div style={{fontSize:13,fontWeight:700,color:C.text}}>{m.nome}</div>
                <div style={{fontSize:11,color:C.muted}}>Margine <b style={{color:C.green}}>{m.margine}€</b> a porzione · food cost {m.fc}%</div>
              </div>
            </div>
          </div>
        ))}

        {critici.length>0 && <>
          <div style={{background:C.red+"15",border:`1px solid ${C.red}44`,borderRadius:12,
            padding:"12px 14px",margin:"16px 0 12px"}}>
            <div style={{fontSize:13,fontWeight:700,color:C.red,marginBottom:3}}>⚠️ Piatti da tenere d'occhio</div>
            <div style={{fontSize:11,color:C.muted}}>Food cost sopra il 30%: valuta di alzare il prezzo, ridurre la porzione o rivedere l'ingrediente più caro.</div>
          </div>
          {critici.map((m,i)=>{
            const prezzoSano=arrotonda((m.costo/0.28)*1.10);
            return <div key={i} style={{background:C.card,border:`1px solid ${C.red}44`,borderRadius:11,padding:"12px 13px",marginBottom:7}}>
              <div style={{fontSize:13,fontWeight:700,color:C.text}}>{m.nome}</div>
              <div style={{fontSize:11,color:C.muted,marginTop:2}}>Food cost attuale <b style={{color:C.red}}>{m.fc}%</b> (vendi {m.prezzo}€)</div>
              <div style={{fontSize:11,color:C.green,marginTop:4}}>💡 Per scendere al 28%: prezzo consigliato <b>{prezzoSano}€</b></div>
            </div>;
          })}
        </>}
      </>}

      {/* ── TAB: simulatore nuovo piatto ── */}
      {tab==="simulatore" && <>
        <div style={{background:C.card,border:`1px solid ${C.border}`,borderRadius:12,padding:"14px 16px",marginBottom:12}}>
          <div style={{fontSize:13,fontWeight:700,color:C.accent,marginBottom:10}}>🧮 Che prezzo dare a un nuovo piatto?</div>
          <div style={{fontSize:11,color:C.muted,marginBottom:4,fontWeight:600}}>Costo ingredienti per porzione (€)</div>
          <input type="number" value={ingsCost} onChange={e=>setIngsCost(e.target.value)} placeholder="es. 4.50"
            style={{width:"100%",background:C.card2,border:`1px solid ${C.border}`,borderRadius:9,
              padding:"11px 12px",color:C.text,fontFamily:"inherit",fontSize:15,boxSizing:"border-box",
              outline:"none",marginBottom:14}}/>
          <div style={{fontSize:11,color:C.muted,marginBottom:6,fontWeight:600}}>Food cost obiettivo: <b style={{color:C.accent}}>{targetFc}%</b></div>
          <div style={{display:"flex",gap:6,marginBottom:6}}>
            {[22,25,28,30,35].map(t=>(
              <button key={t} onClick={()=>setTargetFc(t)}
                style={{flex:1,padding:"8px 4px",borderRadius:8,border:`1.5px solid ${targetFc===t?C.accent:C.border}`,
                  background:targetFc===t?C.accent+"22":"transparent",color:targetFc===t?C.accent:C.muted,
                  cursor:"pointer",fontFamily:"inherit",fontSize:12,fontWeight:700}}>{t}%</button>
            ))}
          </div>
          <div style={{fontSize:10,color:C.muted}}>Più basso il food cost, più alto il margine. Standard di settore: 28-30%.</div>
        </div>

        {costoNum>0 && <div style={{background:`linear-gradient(135deg, ${C.green}22, ${C.accent}22)`,
          border:`1px solid ${C.green}55`,borderRadius:14,padding:"18px 16px",textAlign:"center"}}>
          <div style={{fontSize:12,color:C.muted,marginBottom:4}}>Prezzo di vendita consigliato</div>
          <div style={{fontSize:38,fontWeight:800,color:C.green}}>{arrotonda(prezzoConsigliato)}€</div>
          <div style={{fontSize:11,color:C.muted,marginTop:6}}>
            Costo {costoNum.toFixed(2)}€ · Food cost {targetFc}% · Margine <b style={{color:C.green}}>{(arrotonda(prezzoConsigliato)/1.10-costoNum).toFixed(2)}€</b>
          </div>
          <div style={{fontSize:10,color:C.muted,marginTop:8,fontStyle:"italic"}}>Prezzo arrotondato a 0,50€ e IVA 10% inclusa</div>
        </div>}
        {costoNum===0 && <div style={{textAlign:"center",padding:"30px 0",color:C.muted,fontSize:13}}>
          Inserisci il costo degli ingredienti per vedere il prezzo consigliato
        </div>}
      </>}
    </Section>
  );
}

// ─── STATISTICHE ─────────────────────────────────────────────────────────────
function Statistiche({state}) {
  const history=[...state.history];
  // Add today as synthetic snapshot
  const todaySnap={
    date:today(),
    prenotazioni:state.prenotazioni.filter(p=>p.date===today()),
    checks:state.checks,
    stock:state.stock,
  };
  const allDays=[...history,todaySnap].slice(-14);

  const dayStats=(snap)=>{
    const pren=snap.prenotazioni||[];
    const coperti=pren.reduce((s,p)=>s+Number(p.persone),0);
    const totCheck=Object.values(snap.checks||{}).reduce((a,r)=>a+Object.values(r).reduce((b,t)=>b+t.length,0),0);
    const doneCheck=Object.values(snap.checks||{}).reduce((a,r)=>a+Object.values(r).reduce((b,t)=>b+t.filter(i=>i.done).length,0),0);
    return {date:snap.date,prenN:pren.length,coperti,checkPct:totCheck?Math.round(doneCheck/totCheck*100):0};
  };

  const stats=allDays.map(dayStats).reverse();
  const maxCoperti=Math.max(1,...stats.map(s=>s.coperti));
  const avgCoperti=stats.length?Math.round(stats.reduce((a,s)=>a+s.coperti,0)/stats.length):0;
  const avgPren=stats.length?Math.round(stats.reduce((a,s)=>a+s.prenN,0)/stats.length):0;

  // Coperti per turno today
  const prenToday=state.prenotazioni.filter(p=>p.date===today());
  const turniStats=TURNI.map(t=>({
    turno:t,
    n:prenToday.filter(p=>p.turno===t).length,
    pax:prenToday.filter(p=>p.turno===t).reduce((s,p)=>s+Number(p.persone),0),
  }));

  return <div style={{paddingBottom:80}}>
    {/* Export Excel */}
    <button onClick={()=>exportExcel(state).catch(()=>alert("Export non riuscito. Funziona nell'app pubblicata online."))}
      style={{width:"100%",padding:"13px",borderRadius:12,border:"none",cursor:"pointer",
        background:`linear-gradient(135deg, ${C.green}, #15a06a)`,color:"#fff",
        fontFamily:"inherit",fontWeight:700,fontSize:14,marginBottom:14,
        display:"flex",alignItems:"center",justifyContent:"center",gap:8}}>
      📊 Esporta tutto in Excel
    </button>
    {/* Oggi */}
    <div style={{background:C.card,border:`1px solid ${C.border}`,borderRadius:14,padding:14,marginBottom:12}}>
      <div style={{fontSize:12,fontWeight:700,color:C.accent,marginBottom:10}}>📅 Oggi — {fmtDate(today())}</div>
      <div style={{display:"flex",gap:8}}>
        {turniStats.map(t=>(
          <div key={t.turno} style={{flex:1,background:C.card2,borderRadius:10,padding:"10px 6px",textAlign:"center"}}>
            <div style={{fontSize:10,color:C.muted,marginBottom:3}}>{t.turno}</div>
            <div style={{fontSize:20,fontWeight:800,color:RC.sala}}>{t.n}</div>
            <div style={{fontSize:10,color:C.muted}}>prev.</div>
            <div style={{fontSize:14,fontWeight:700,color:C.accent,marginTop:2}}>{t.pax}</div>
            <div style={{fontSize:10,color:C.muted}}>pax</div>
          </div>
        ))}
      </div>
    </div>

    {/* Medie */}
    <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8,marginBottom:12}}>
      {[["Media coperti/giorno",avgCoperti,C.green,"👥"],["Media prenotazioni",avgPren,C.blue,"📋"]].map(([l,v,co,e])=>(
        <div key={l} style={{background:C.card,border:`1px solid ${C.border}`,borderRadius:12,padding:"12px 13px",textAlign:"center"}}>
          <div style={{fontSize:22}}>{e}</div>
          <div style={{fontSize:24,fontWeight:800,color:co,marginTop:4}}>{v}</div>
          <div style={{fontSize:10,color:C.muted,marginTop:2}}>{l}</div>
        </div>
      ))}
    </div>

    {/* Grafico coperti ultimi giorni */}
    {stats.length>1&&<div style={{background:C.card,border:`1px solid ${C.border}`,borderRadius:14,padding:14,marginBottom:12}}>
      <div style={{fontSize:12,fontWeight:700,color:C.accent,marginBottom:12}}>📊 Coperti ultimi {stats.length} giorni</div>
      <div style={{display:"flex",alignItems:"flex-end",gap:4,height:80}}>
        {stats.map((s,i)=>(
          <div key={s.date} style={{flex:1,display:"flex",flexDirection:"column",alignItems:"center",gap:3}}>
            <div style={{fontSize:8,color:C.accent,fontWeight:700}}>{s.coperti||""}</div>
            <div style={{width:"100%",background:s.date===today()?C.accent:RC.sala,borderRadius:"3px 3px 0 0",
              height:`${Math.max(4,(s.coperti/maxCoperti)*60)}px`,transition:"height .4s"}}/>
            <div style={{fontSize:7,color:C.muted,textAlign:"center"}}>{fmtDateShort(s.date).replace(" ","")}</div>
          </div>
        ))}
      </div>
    </div>}

    {/* Check completion */}
    <div style={{background:C.card,border:`1px solid ${C.border}`,borderRadius:14,padding:14}}>
      <div style={{fontSize:12,fontWeight:700,color:C.accent,marginBottom:10}}>✅ Completamento checklist</div>
      {["sala","bar","cucina","pizzeria"].map(rep=>{
        const tot=TURNI.reduce((a,t)=>a+(state.checks[rep]?.[t]?.length||0),0);
        const done=TURNI.reduce((a,t)=>a+(state.checks[rep]?.[t]?.filter(i=>i.done).length||0),0);
        const pct=tot?Math.round(done/tot*100):0;
        const color=RC[rep];
        return <div key={rep} style={{marginBottom:10}}>
          <div style={{display:"flex",justifyContent:"space-between",marginBottom:4}}>
            <span style={{fontSize:12,color:C.text,fontWeight:600}}>{ROLES.find(r=>r.id===rep)?.emoji} {ROLES.find(r=>r.id===rep)?.label}</span>
            <span style={{fontSize:12,fontWeight:700,color:pct===100?C.green:color}}>{pct}%</span>
          </div>
          <div style={{background:C.card2,borderRadius:6,height:8,overflow:"hidden"}}>
            <div style={{height:"100%",background:color,borderRadius:6,width:`${pct}%`,transition:"width .5s"}}/>
          </div>
        </div>;
      })}
    </div>
  </div>;
}

// ─── TURNI ────────────────────────────────────────────────────────────────────
function Turni({state,role,onSetShift,onSetReparto,onAddStaff,onDelStaff}) {
  const [repFilter,setRepFilter]=useState("tutti");
  const [editing,setEditing]=useState(null); // {staffId, day}
  const [showAdd,setShowAdd]=useState(false);
  const [newName,setNewName]=useState("");
  const [newRep,setNewRep]=useState("sala");
  const isDir = role==="direttore";

  const staff = state.staff||[];
  const shifts = state.shifts||{};

  // Per i dipendenti non-direttore: mostra solo lo staff del proprio reparto + sé stesso
  const visStaff = isDir
    ? staff.filter(s=>repFilter==="tutti"||s.reparto===repFilter)
    : staff.filter(s=>s.reparto===role);

  const getShift = (sid,day) => shifts[sid]?.[day] || "riposo";

  const repList=[{id:"tutti",label:"Tutti",emoji:"👥"},...ROLES.filter(r=>r.id!=="direttore").map(r=>({id:r.id,label:r.label,emoji:r.emoji}))];

  return (
    <div style={{paddingBottom:80}}>
      {/* Filtro reparto (solo direttore) */}
      {isDir&&<div style={{display:"flex",gap:6,marginBottom:12,overflowX:"auto",paddingBottom:4}}>
        {repList.map(r=>(
          <button key={r.id} onClick={()=>setRepFilter(r.id)}
            style={{flex:"0 0 auto",padding:"8px 12px",borderRadius:9,border:"none",cursor:"pointer",
              whiteSpace:"nowrap",background:repFilter===r.id?C.accent:C.card2,
              color:repFilter===r.id?"#fff":C.muted,fontFamily:"inherit",fontWeight:700,fontSize:12}}>
            {r.emoji} {r.label}
          </button>
        ))}
      </div>}

      {/* Legenda turni */}
      <div style={{display:"flex",gap:8,flexWrap:"wrap",marginBottom:12}}>
        {Object.entries(SHIFT_TYPES).filter(([k])=>k!=="riposo").map(([k,v])=>(
          <div key={k} style={{display:"flex",alignItems:"center",gap:4}}>
            <div style={{width:9,height:9,borderRadius:3,background:v.color}}/>
            <span style={{fontSize:10,color:C.muted}}>{v.label} <span style={{opacity:.7}}>{v.orario}</span></span>
          </div>
        ))}
      </div>

      {/* Tabella turni */}
      {visStaff.length===0&&<div style={{textAlign:"center",padding:"40px 0",color:C.muted,fontSize:13}}>Nessun dipendente in questo reparto</div>}

      {visStaff.map(s=>{
        return <div key={s.id} style={{background:C.card,border:`1px solid ${C.border}`,borderRadius:12,padding:"12px 13px",marginBottom:8}}>
          <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:10}}>
            <div style={{display:"flex",alignItems:"center",gap:8}}>
              <span style={{fontSize:16}}>{ROLES.find(r=>r.id===s.reparto)?.emoji||"👤"}</span>
              <span style={{fontSize:14,fontWeight:700,color:C.text}}>{s.nome}</span>
            </div>
            {isDir
              ?<select value={s.reparto} onChange={e=>onSetReparto(s.id,e.target.value)}
                  style={{background:C.card2,border:`1px solid ${C.border}`,borderRadius:7,color:RC[s.reparto]||C.text,
                    padding:"4px 8px",fontFamily:"inherit",fontSize:11,fontWeight:700,cursor:"pointer"}}>
                  {ROLES.filter(r=>r.id!=="direttore").map(r=><option key={r.id} value={r.id}>{r.label}</option>)}
                </select>
              :<Badge color={RC[s.reparto]} small>{ROLES.find(r=>r.id===s.reparto)?.label}</Badge>}
          </div>
          {/* Griglia 7 giorni */}
          <div style={{display:"grid",gridTemplateColumns:"repeat(7,1fr)",gap:4}}>
            {GIORNI.map((g,day)=>{
              const sk=getShift(s.id,day);
              const st=SHIFT_TYPES[sk];
              return <div key={day}
                onClick={()=> isDir && setEditing({staffId:s.id,day})}
                style={{background:sk==="riposo"?C.card2:st.color+"22",
                  border:`1px solid ${sk==="riposo"?C.border:st.color+"66"}`,
                  borderRadius:7,padding:"6px 2px",textAlign:"center",
                  cursor:isDir?"pointer":"default",minHeight:46,
                  display:"flex",flexDirection:"column",justifyContent:"center",gap:2}}>
                <div style={{fontSize:9,color:C.muted,fontWeight:700}}>{g}</div>
                <div style={{fontSize:9,fontWeight:700,color:sk==="riposo"?C.muted:st.color,lineHeight:1.1}}>{st.short}</div>
              </div>;
            })}
          </div>
        </div>;
      })}

      {/* Aggiungi dipendente (solo direttore) */}
      {isDir&&<Btn full outline onClick={()=>setShowAdd(true)} style={{marginTop:8}}>➕ Aggiungi dipendente</Btn>}

      {/* Modal selezione turno */}
      {editing&&<Modal onClose={()=>setEditing(null)} title={`Turno — ${staff.find(s=>s.id===editing.staffId)?.nome} · ${GIORNI[editing.day]}`}>
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8}}>
          {Object.entries(SHIFT_TYPES).map(([k,v])=>(
            <button key={k} onClick={()=>{onSetShift(editing.staffId,editing.day,k);setEditing(null);}}
              style={{background:v.color+"22",border:`1.5px solid ${v.color}`,borderRadius:10,
                padding:"12px 10px",cursor:"pointer",color:C.text,fontFamily:"inherit",textAlign:"left"}}>
              <div style={{fontSize:13,fontWeight:700,color:v.color}}>{v.label}</div>
              <div style={{fontSize:10,color:C.muted,marginTop:2}}>{v.orario}</div>
            </button>
          ))}
        </div>
      </Modal>}

      {/* Modal aggiungi dipendente */}
      {showAdd&&<Modal onClose={()=>setShowAdd(false)} title="➕ Nuovo dipendente">
        <Input label="Nome e cognome" value={newName} onChange={setNewName}/>
        <div style={{fontSize:11,color:C.muted,marginBottom:4,fontWeight:600}}>Reparto</div>
        <div style={{display:"flex",gap:6,flexWrap:"wrap",marginBottom:18}}>
          {ROLES.filter(r=>r.id!=="direttore").map(r=>(
            <button key={r.id} onClick={()=>setNewRep(r.id)}
              style={{padding:"8px 14px",borderRadius:9,border:`1.5px solid ${newRep===r.id?RC[r.id]:C.border}`,
                background:newRep===r.id?RC[r.id]+"22":"transparent",color:newRep===r.id?RC[r.id]:C.muted,
                cursor:"pointer",fontFamily:"inherit",fontSize:12,fontWeight:700}}>
              {r.emoji} {r.label}
            </button>
          ))}
        </div>
        <div style={{display:"flex",gap:8}}>
          <Btn outline onClick={()=>setShowAdd(false)} style={{flex:1}}>Annulla</Btn>
          <Btn onClick={()=>{if(newName.trim()){onAddStaff(newName.trim(),newRep);setNewName("");setShowAdd(false);}}} style={{flex:2}}>✅ Aggiungi</Btn>
        </div>
      </Modal>}
    </div>
  );
}

// ─── DASHBOARD ────────────────────────────────────────────────────────────────
function Dashboard({state}) {
  const reparti=["sala","bar","cucina","pizzeria"];
  const prenToday=state.prenotazioni.filter(p=>p.date===today());
  return <div style={{paddingBottom:80}}>
    <div style={{fontSize:12,color:C.muted,marginBottom:12}}>{fmtDate(today())}</div>

    {/* Prenotazioni oggi */}
    <div style={{background:C.card,border:`1px solid ${C.border}`,borderRadius:14,padding:14,marginBottom:12}}>
      <div style={{fontSize:12,fontWeight:700,color:C.accent,marginBottom:10}}>📅 Prenotazioni oggi</div>
      <div style={{display:"flex",gap:7}}>
        {TURNI.map(t=>{
          const list=prenToday.filter(p=>p.turno===t);
          const pax=list.reduce((s,p)=>s+Number(p.persone),0);
          const nonAss=list.filter(p=>!p.tavolo).length;
          return <div key={t} style={{flex:1,background:C.card2,borderRadius:10,padding:"10px 6px",textAlign:"center"}}>
            <div style={{fontSize:10,color:C.muted,marginBottom:2}}>{t}</div>
            <div style={{fontSize:19,fontWeight:800,color:RC.sala}}>{list.length}</div>
            <div style={{fontSize:10,color:C.muted}}>{pax} pax</div>
            {nonAss>0&&<div style={{fontSize:9,color:C.orange,marginTop:2}}>⚠️{nonAss} n/ass.</div>}
          </div>;
        })}
      </div>
    </div>

    {/* Stato tavoli */}
    <div style={{background:C.card,border:`1px solid ${C.border}`,borderRadius:14,padding:14,marginBottom:12}}>
      <div style={{fontSize:12,fontWeight:700,color:C.accent,marginBottom:10}}>🗺️ Stato tavoli</div>
      <div style={{display:"flex",gap:7}}>
        {Object.entries(TABLE_STATES).map(([k,v])=>{
          const cnt=k==="libero"
            ?state.tables.length-Object.values(state.tableStatus).filter(s=>s!=="libero").length
            :Object.values(state.tableStatus).filter(s=>s===k).length;
          return <div key={k} style={{flex:1,background:C.card2,borderRadius:10,padding:"10px 6px",textAlign:"center"}}>
            <div style={{fontSize:16}}>{v.emoji}</div>
            <div style={{fontSize:18,fontWeight:800,color:v.color}}>{cnt}</div>
            <div style={{fontSize:9,color:C.muted}}>{v.label}</div>
          </div>;
        })}
      </div>
    </div>

    {/* Reparti */}
    {reparti.map(rep=>{
      const color=RC[rep],role=ROLES.find(r=>r.id===rep);
      const tot=TURNI.reduce((a,t)=>a+(state.checks[rep]?.[t]?.length||0),0);
      const done=TURNI.reduce((a,t)=>a+(state.checks[rep]?.[t]?.filter(i=>i.done).length||0),0);
      const pct=tot?Math.round(done/tot*100):0;
      const sc=(state.stock[rep]||[]).filter(i=>i.qty<i.par).length;
      return <div key={rep} style={{background:C.card,border:`1px solid ${C.border}`,borderRadius:14,padding:13,marginBottom:9}}>
        <div style={{display:"flex",alignItems:"center",gap:9,marginBottom:10}}>
          <span style={{fontSize:20}}>{role.emoji}</span>
          <div style={{flex:1}}><div style={{fontSize:13,fontWeight:700,color:C.text}}>{role.label}</div></div>
          <div style={{position:"relative"}}>
            <Ring pct={pct} color={color} size={40} stroke={3}/>
            <div style={{position:"absolute",inset:0,display:"flex",alignItems:"center",justifyContent:"center",fontSize:8,fontWeight:700,color:C.text}}>{pct}%</div>
          </div>
        </div>
        <div style={{display:"flex",gap:5,marginBottom:sc>0?9:0}}>
          {TURNI.map(t=>{const p=progress(state.checks[rep]?.[t]||[]);
            return <div key={t} style={{flex:1,background:C.card2,borderRadius:7,padding:"6px 3px",textAlign:"center"}}>
              <div style={{fontSize:9,color:C.muted}}>{t}</div>
              <div style={{fontSize:11,fontWeight:700,color:p===100?C.green:p>0?C.accent:C.muted}}>{p}%</div>
            </div>;
          })}
        </div>
        {sc>0&&<div style={{background:C.red+"15",border:`1px solid ${C.red}33`,borderRadius:7,padding:"6px 10px",display:"flex",alignItems:"center",gap:5}}>
          <span style={{fontSize:12}}>⚠️</span><span style={{fontSize:11,color:C.red,fontWeight:600}}>{sc} prodotti da ordinare</span>
        </div>}
      </div>;
    })}

    {/* Note recenti */}
    {state.notes.length>0&&<div style={{background:C.card,border:`1px solid ${C.border}`,borderRadius:14,padding:13}}>
      <div style={{fontSize:12,fontWeight:700,color:C.accent,marginBottom:9}}>📩 Segnalazioni recenti</div>
      {state.notes.slice(-4).reverse().map(n=>(
        <div key={n.id} style={{display:"flex",alignItems:"flex-start",gap:7,padding:"7px 0",borderBottom:`1px solid ${C.border}`}}>
          <span style={{fontSize:13}}>{ROLES.find(r=>r.id===n.role)?.emoji}</span>
          <div style={{flex:1}}>
            <span style={{fontSize:11,fontWeight:700,color:RC[n.role]}}>{ROLES.find(r=>r.id===n.role)?.label}</span>
            <span style={{fontSize:9,color:C.muted,marginLeft:5}}>{n.time}</span>
            <div style={{fontSize:12,color:C.text,marginTop:1}}>{n.text}</div>
          </div>
        </div>
      ))}
    </div>}
  </div>;
}

// ─── MAIN APP ─────────────────────────────────────────────────────────────────
export default function App() {
  const [role,setRole]=useState(null);
  const [tab,setTab]=useState("checklist");
  const [state,setState]=useState(null);
  const [loading,setLoading]=useState(true);
  const [turno,setTurno]=useState("Pranzo");
  const [savedMsg,setSavedMsg]=useState(false);

  useEffect(()=>{
    load().then(saved=>{
      if(saved){
        // New day reset (keep history, tables, pins)
        if(saved.date!==today()){
          const snap={date:saved.date,prenotazioni:saved.prenotazioni||[],checks:saved.checks,stock:saved.stock};
          const fresh=initState();
          fresh.tables=saved.tables||fresh.tables;
          fresh.pins=saved.pins||fresh.pins;
          fresh.staff=saved.staff||fresh.staff;
          fresh.shifts=saved.shifts||fresh.shifts;
          fresh.menu=saved.menu||fresh.menu;
          fresh.pizze=saved.pizze||fresh.pizze;
          fresh.ingPrezzi=saved.ingPrezzi||fresh.ingPrezzi;
          fresh.history=[...(saved.history||[]),snap].slice(-30);
          setState(fresh);
        } else {
          setState(saved);
        }
      } else setState(initState());
      setLoading(false);
    });
  },[]);

  useEffect(()=>{ if(state) save(state); },[state]);

  const upd=(fn)=>setState(prev=>{ const n=JSON.parse(JSON.stringify(prev)); fn(n); return n; });
  const toggleCheck=(rep,t,idx)=>upd(s=>{ s.checks[rep][t][idx].done=!s.checks[rep][t][idx].done; });
  const updateQty=(rep,id,qty)=>upd(s=>{ const i=s.stock[rep].find(x=>x.id===id); if(i) i.qty=qty; });
  const addNote=(note)=>upd(s=>s.notes.push(note));
  const addPren=(pren)=>upd(s=>s.prenotazioni.push(pren));
  const delPren=(id)=>upd(s=>{ s.prenotazioni=s.prenotazioni.filter(p=>p.id!==id); });
  const assignTavolo=(prenId,tavoloId)=>upd(s=>{ const p=s.prenotazioni.find(x=>x.id===prenId); if(p) p.tavolo=tavoloId; });
  const changeStatus=(tid,status)=>upd(s=>{ s.tableStatus[tid]=status; });
  const setShift=(sid,day,key)=>upd(s=>{ if(!s.shifts) s.shifts={}; if(!s.shifts[sid]) s.shifts[sid]={}; s.shifts[sid][day]=key; });
  const editPiatto=(idx,patch)=>upd(s=>{ if(!s.menu) s.menu=JSON.parse(JSON.stringify(MENU)); s.menu[idx]={...s.menu[idx],...patch}; });
  const editPizza=(idx,patch)=>upd(s=>{ if(!s.pizze) s.pizze=JSON.parse(JSON.stringify(MENU_PIZZE)); s.pizze[idx]={...s.pizze[idx],...patch}; });
  const updatePrice=(name,p)=>upd(s=>{ if(!s.ingPrezzi) s.ingPrezzi=JSON.parse(JSON.stringify(ING_PREZZI)); s.ingPrezzi[name]={...s.ingPrezzi[name],p}; });
  const setReparto=(sid,rep)=>upd(s=>{ const m=s.staff.find(x=>x.id===sid); if(m) m.reparto=rep; });
  const addStaff=(nome,reparto)=>upd(s=>{ if(!s.staff) s.staff=[]; s.staff.push({id:"st"+Date.now(),nome,reparto}); });
  const delStaff=(sid)=>upd(s=>{ s.staff=s.staff.filter(x=>x.id!==sid); });
  const saveTables=(tables)=>{upd(s=>{ s.tables=tables; });setSavedMsg(true);setTimeout(()=>setSavedMsg(false),2000);};
  const savePins=(pins)=>{upd(s=>{ s.pins=pins; });setSavedMsg(true);setTimeout(()=>setSavedMsg(false),2000);};

  if(loading) return <div style={{minHeight:"100vh",background:C.bg,display:"flex",alignItems:"center",justifyContent:"center",fontFamily:"'DM Sans',sans-serif",color:C.muted}}>Caricamento...</div>;
  if(!role) return <Login onLogin={r=>{setRole(r);setTab(r==="direttore"?"dashboard":"checklist");}}/>;

  const roleInfo=ROLES.find(r=>r.id===role);
  const color=RC[role];

  const TABS={
    direttore:[{id:"dashboard",label:"Overview",emoji:"📊"},{id:"turni",label:"Turni",emoji:"🗓️"},{id:"prenotazioni",label:"Prenotazioni",emoji:"📅"},{id:"mappa",label:"Mappa",emoji:"🗺️"},{id:"menu",label:"Menù",emoji:"🍽️"},{id:"stats",label:"Statistiche",emoji:"📈"},{id:"analisi",label:"Analisi FC",emoji:"🤖"},{id:"listino",label:"Listino",emoji:"💶"},{id:"editor",label:"Editor",emoji:"⚙️"}],
    sala:[{id:"checklist",label:"Checklist",emoji:"✅"},{id:"turni",label:"Turni",emoji:"🗓️"},{id:"prenotazioni",label:"Prenotazioni",emoji:"📅"},{id:"mappa",label:"Mappa",emoji:"🗺️"},{id:"menu",label:"Menù",emoji:"🍽️"},{id:"stock",label:"Magazzino",emoji:"📦"},{id:"notes",label:"Note",emoji:"📝"}],
    bar:[{id:"checklist",label:"Checklist",emoji:"✅"},{id:"turni",label:"Turni",emoji:"🗓️"},{id:"stock",label:"Magazzino",emoji:"📦"},{id:"ordini",label:"Ordini",emoji:"🛒"},{id:"notes",label:"Note",emoji:"📝"}],
    cucina:[{id:"checklist",label:"Checklist",emoji:"✅"},{id:"turni",label:"Turni",emoji:"🗓️"},{id:"menu",label:"Menù",emoji:"🍽️"},{id:"analisi",label:"Analisi FC",emoji:"🤖"},{id:"stock",label:"Magazzino",emoji:"📦"},{id:"ordini",label:"Ordini",emoji:"🛒"},{id:"notes",label:"Note",emoji:"📝"}],
    pizzeria:[{id:"checklist",label:"Checklist",emoji:"✅"},{id:"turni",label:"Turni",emoji:"🗓️"},{id:"menu",label:"Pizze",emoji:"🍕"},{id:"stock",label:"Magazzino",emoji:"📦"},{id:"ordini",label:"Ordini",emoji:"🛒"},{id:"notes",label:"Note",emoji:"📝"}],
  };
  const tabs=TABS[role]||TABS.sala;
  const showTurnoSwitch=["mappa","prenotazioni"].includes(tab);

  return (
    <div style={{minHeight:"100vh",background:C.bg,fontFamily:"'DM Sans',sans-serif",color:C.text,maxWidth:480,margin:"0 auto"}}>
      <link href="https://fonts.googleapis.com/css2?family=DM+Sans:wght@300;400;500;600;700;800&display=swap" rel="stylesheet"/>

      {/* Saved toast */}
      {savedMsg&&<div style={{position:"fixed",top:16,left:"50%",transform:"translateX(-50%)",
        background:C.green,color:"#fff",borderRadius:10,padding:"8px 18px",fontSize:13,fontWeight:700,zIndex:100}}>
        ✅ Salvato!
      </div>}

      {/* Header */}
      <div style={{padding:"13px 16px 10px",background:C.card,borderBottom:`1px solid ${C.border}`,position:"sticky",top:0,zIndex:10}}>
        <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",gap:8}}>
          <div style={{display:"flex",alignItems:"center",gap:9}}>
            <span style={{fontSize:19}}>{roleInfo.emoji}</span>
            <div>
              <div style={{fontSize:14,fontWeight:700,color:C.text}}>{roleInfo.label}</div>
              <div style={{fontSize:9,color:C.muted}}>{new Date().toLocaleDateString("it-IT",{weekday:"short",day:"numeric",month:"short"})}</div>
            </div>
          </div>
          {showTurnoSwitch&&<div style={{display:"flex",gap:4,flex:1,justifyContent:"center"}}>
            {TURNI.map(t=>(
              <button key={t} onClick={()=>setTurno(t)}
                style={{padding:"4px 8px",borderRadius:7,border:"none",cursor:"pointer",fontSize:9,
                  fontFamily:"inherit",fontWeight:700,background:turno===t?color:C.card2,color:turno===t?"#fff":C.muted}}>
                {t}
              </button>
            ))}
          </div>}
          <button onClick={()=>{setRole(null);setTab("checklist");}}
            style={{background:"transparent",border:`1px solid ${C.border}`,borderRadius:7,
              padding:"5px 10px",color:C.muted,cursor:"pointer",fontFamily:"inherit",fontSize:11,whiteSpace:"nowrap"}}>
            Esci
          </button>
        </div>
      </div>

      {/* Content */}
      <div style={{padding:"13px 16px"}}>
        {tab==="dashboard"    &&<Dashboard state={state}/>}
        {tab==="turni"        &&<Turni state={state} role={role} onSetShift={setShift} onSetReparto={setReparto} onAddStaff={addStaff} onDelStaff={delStaff}/>}
        {tab==="checklist"    &&<Checklist role={role} state={state} onToggle={toggleCheck}/>}
        {tab==="prenotazioni" &&<Prenotazioni state={state} onAdd={addPren} onDelete={delPren} onAssign={assignTavolo} turno={turno}/>}
        {tab==="mappa"        &&<MappaTavoli state={state} turno={turno} onAssignFromMap={assignTavolo} onChangeStatus={changeStatus}/>}
        {tab==="stock"        &&<Stock role={role} state={state} onQty={updateQty}/>}
        {tab==="ordini"       &&<Ordini role={role} state={state}/>}
        {tab==="notes"        &&<Note role={role} state={state} onAdd={addNote}/>}
        {tab==="menu" && role==="pizzeria" &&<Menu showCost={true} data={state.pizze||MENU_PIZZE} cats={["Tutti","Pizze"]} canEdit={true} onEdit={editPizza} prezzi={state.ingPrezzi||ING_PREZZI}/>}
        {tab==="menu" && role!=="pizzeria" &&<Menu showCost={role==="direttore"||role==="cucina"} data={state.menu||MENU} canEdit={role==="direttore"} onEdit={editPiatto} prezzi={state.ingPrezzi||ING_PREZZI}/>}
        {tab==="stats"        &&<Statistiche state={state}/>}
        {tab==="analisi"      &&<FoodCostAI state={state}/>}
        {tab==="listino"      &&<Listino state={state} onUpdatePrice={updatePrice}/>}
        {tab==="editor"       &&<EditorMappa state={state} onSaveTables={saveTables} onSavePins={savePins}/>}
      </div>

      {/* Bottom nav */}
      <div style={{position:"fixed",bottom:0,left:"50%",transform:"translateX(-50%)",
        width:"100%",maxWidth:480,background:C.card,borderTop:`1px solid ${C.border}`,display:"flex",zIndex:10}}>
        {tabs.map(t=>{const active=t.id===tab;return(
          <button key={t.id} onClick={()=>setTab(t.id)}
            style={{flex:1,padding:"8px 2px 7px",border:"none",background:"transparent",cursor:"pointer",
              color:active?color:C.muted,fontFamily:"inherit",transition:"color .15s",
              display:"flex",flexDirection:"column",alignItems:"center",gap:2,
              borderTop:active?`2px solid ${color}`:"2px solid transparent"}}>
            <span style={{fontSize:15}}>{t.emoji}</span>
            <span style={{fontSize:8,fontWeight:active?700:400}}>{t.label}</span>
          </button>
        );})}
      </div>
    </div>
  );
}
