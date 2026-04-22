import { useState, useRef, useCallback } from "react";
import * as XLSX from "xlsx";

const COMPANIES = [
  "Overseas Medtech Solutions FZ-LLC","EXEO HC DMCC","EMIRATES INTERNATIONAL EQUIPMENTS MACHINERY L.L.C","BANK OF BARODA (BR)","JASEENA TRADING CO. (L.L.C)","AL NAWRAS MEDI - LAB SUPPLIES (L.L.C)","ITH BOLTING TECHNOLOGY MIDDLE EAST DWC- LLC","JOY ALUKKAS JEWELLERY L.L.C","KAYNAR TRADING DMCC","ALMAYA MART (L.L.C) BRANCH","SOGAT GENERAL TRADING L.L.C","ALIF SAFETY EQUIPMENT TRADING (L.L.C)","MUDRA EVENTS L.L.C","RMA MIDDLE EAST FZE","OFFSHORE MECHANICAL TRADING (L.L.C.)","SHINE SINO SKY TRADING L.L.C","AL MISBAH AL MUNEER TRADING L.L.C","ICT FZCO","PARAVISION FZ-LLC","TRENDZ LIFESTYLE & ACCESSORIES L.L.C","NEW BELLBIRD TRADING (L.L.C)","AL ITTIFAQ FOOD STUFF TRADING L.L.C","AL GHARBAWI TECHNICAL WORKS L.L.C","CARPET LAND (L.L.C.)","FLOW SOLUTIONS AIR & POWER L.L.C","SUPPLEXAN PHARMA GENERAL TRADING L.L.C","ACEROMET FZCO","BTS STRATEGY & EXECUTION DMCC","PRO AUDIO ELECTRONICS L.L.C","Invendis Technologies India Private Limited","MOORE LUXURY VACATION HOME RENTAL L.L.C","Thanet International DWC-LLC","KALINKA CAPITAL GROWTH PROJECT MANAGEMENT SERVICES CO. L.L.C","AGt advanced German technology FZCO","RADFAN TRADING (L.L.C)","NAJM ALEMARAT GENERAL TRADING L.L.C","BEST WAY GENERAL TRADING L.L.C","KVADRAT SYSTEMS L.L.C","MIKASA INTERNATIONAL LTD (BRANCH)","WORLDWIDE TRADING & INVESTMENT GROUP L.L.C","IP ENGINEERING PRO - FZCO","MOBIUS INDUSTRIAL DMCC","AL EMAD EDUCATIONAL CENTER","T L C WORLD GENERAL TRADING L.L.C","SSA AGRI DMCC","SINAK PLASTO INTERNATIONAL CO. L.L.C","GEOSEAS MARINE PROTECTION & DEMARCATION PRODUCTS MANUFACTURING L.L.C","ITALIAN CONSORTIUM OF TECHNOLOGIES DMCC","TRITEK MARINE EQUIPMENT REPAIRING","AL RAMAL AL DHAHABI TRADING L.L.C","S. VINODKUMAR FZCO","DERA EST COMMERCIAL ESTABLISHMENT","SOGAT TEXTILES FZCO","MII GLOBELINE TRADING - FZCO","Millennium Beauty Ladies Salon","SAFE DEAL GENERAL TRADING L.L.C","AGRO COMMODITIES FZCO","EJOOD COMMERCIAL BROKERS","EL BARZA TRADING - DUBAI BRANCH","MITHU GENERAL TRADING L.L.C","PINNACLE FZE","MPH GLOBAL SERVICES DMCC","AL ANSARI EXCHANGE L L C - DUBAI BRANCH","HUSAIN JAFFERALI GENERAL TRADING L.L.C","SHABKAT SHIRAZ INFORMATION TECHNOLOGY","ConvaTec middle east FZ LLC","WOLTON DMCC","Shaki Logistics FZE","Q A A TECHNICAL WORKS L.L.C","ABOULKHER GENERAL TRADING L.L.C","REAL SHADOW ADVERTISING L.L.C","WAHAT BUSTAAN GENERAL TRADING L.L.C","TRILUX Middle East FZCO","MATHAQAT RESTAURANT","TRADELUX TRADING FZE","ATS ADVANCED TECHNICAL SOLUTIONS DMCC","MECK PETROLEUM DMCC","Prime Home Building Materials Trading","MAYFAIR JETS DWC LLC","NEXT FUTURE ELECTRONICS FZCO","Chamberlain Access FZE","SEPCOIII ELECTRIC POWER CONSTRUCTION CO., LTD. (DMCC BRANCH)","IMT INNOVATIVE MEDICAL TECHNOLOGY FZE","3S DWC LLC","FOODCLOUD - FZCO","ROZE BIO HEALTH TRADING L.L.C","WARPS AND WEFTS (L.L.C)","DANAT AL NOOR GENERAL TRADING L.L.C","RETAIL EMOTIONS LIGHTING EQUIPMENT TRADING L.L.C","FAHAD KALAT GENERAL TRADING L.L.C","SKYLERS RESTAURANT","UNOX MIDDLE EAST DMCC","HAWK AUDIO VISUAL INTL L.L.C","ABBARCI GENERAL TRADING DMCC","SMIT LAMNALCO TOWAGE FZCO","INTERNATIONAL DRILLING FLUIDS & ENGINEERING SERVICES COMPANY ( IDEC ) LTD. (FZ BRANCH)","SUDEX MIDDLE EAST ADHESIVES MANUFACTURING L.L.C","ALRAKIS TRADINGDWC-LLC","DYNA TRADE MOTORS SERVICES CENTRE L.L.C","KERUI OILFIELD SERVICE FZCO","Serj Trading FZE","AGK International - FZCO","MATAR BIN LAHIJ EXHIBITION ORGANIZING","CIMEXS INTERNATIONAL DWC-LLC","NDT Global FZE","Advanced Computer Technology Middle East FZ LLC","SILVER DUNES INTERNATIONAL GENERAL TRADING L.L.C","DUBCO CONSTRUCTION (L.L.C.)","AL TAIF MEDICAL SURGICAL ARTICLES & REQUISITES TRADING L.L.C","AL SHERAA AL MALAKI MOTORS FZE","HELU TRADING FZCO","Biocad Hong Kong Limited","GOWELL OILFIELD TECHNOLOGY FZE","SFA GLOBEX DMCC","SUHAIL ALDEREI TECHNOLOGY","STEELFY FOR STEEL AND BASIC STEEL PRODUCTS TRADING CO. L.L.C","COMCO EPP MIDDLE EAST DMCC","IBN HAMIDU FOODSTUFF TRADING -FZCO","Oxus Interasia FZCO","WAHA Technology FZ-LLC","PURE ERA FOR TRADING L.L.C-FZ","ALI JASHOOEI GENERAL TRADING L.L.C","SANY MIDDLE EAST FZ-LLC","MEDITERRANEAN SEA FOOD L.L.C","TRANSATLANTIC (TRB) - FZCO","MAXIMUM TECHNICAL SERVICES FZCO","VAPORVM IT SERVICES DMCC","Business Solutions & Services-FZCO","V&V INT DMCC","YAHYA MINI MART ONE L.L.C","TRANSHOME TRANSLATION","AL YAMNA TRADING L.L.C","CJ ICM SERVICES DWC L.L.C","UNICO GLOBSE FZCO","TECHSYS TECHNOLOGY L.L.C","SONARTORI TRADE COMMERCIAL BROKERS","ARD ALBSHAER FOODSTUFF TRADING","ALBAIK STEEL BUILDING & CONSTRUCTION MATERIALS TRADING CO. L.L.C","OCEANIC IMPEX TRADING DMCC","CULTUREYES TOURISM","DPI WORLD SHIPPING SERVICES L.L.C (BRANCH)","GUIDEHOUSE EUROPE LIMITED-DUBAI BRANCH","ALUPRO FZE","MICHAEL PAGE INTERNATIONAL (UAE) LIMITED","GUNDLACH PACKAGING DMCC","NISHAT INTERNATIONAL FZE","Sahara Motors (Branch)","SELAM GENERAL TRADING L.L.C","H A M FOODSTUFF TRADING L.L.C","TECHRODEX INTERNATIONAL TRADING L.L.C","BEE BEAUTIFUL COSMETICS TRADING","D.N.DIAMONDS AND JEWELLERY DMCC","FIRST RESPONDER TRAINING DMCC","SKY EYE TECHNOLOGY L.L.C","IMQ Gulf FZCO","CRAVATEX GENERAL TRADING L.L.C","Happy Hands Cleaning Services","GROW GREEN DWC-LLC","LUXURY GEMS & DIAMOND TRADING DMCC","AVENTA MEDICAL SUPPLIES L.L.C","G.S.M GENERAL TRADING CO. L.L.C","MAX VOLUME GENERAL TRADING L.L.C","PETRODIVE DMCC","GLAMOURS WAY FOR PERSONAL SHOPPING SERVICES","ASCIRA KNOWLEDGE EDUCATIONAL TECHNOLOGIES RESEARCH & DEVELOPMENT L.L.C","NOOR AL SAHAB GENERAL TRADING L.L.C","MAJID ABDULLA SHIPPING (L.L.C)","PARAGON TRADING FZCO","Belgotex Middle East FZE","KSONS DMCC","ALLIANCE ASSOCIATES FZCO","MOTIVATE VAL MORGAN CINEMA ADVERTISING FZ-LLC","YW.FT TRADING FZCO","Acino MEA FZ-LLC","AL NABET FOODSTUFF TRADING L.L.C","Future General Trading FZE","FANCY GEM DMCC","Bugendaitech FZCO","CREWELL INTERNATIONAL DMCC","DHARA TECHNICAL SERVICES L.L.C","Abso Holdings FZE","ZESTOM FZE","LINKSYS MIDDLE EAST","ADVANCED PHARMA SOLUTION FZCO","SNF Trading ME FZE","MINIMAX FSI DWC LLC","WINFIELD GULF OIL SERVICES DMCC","TEMPLOY ME PORTAL","Yazan Awwad Interior Design","Naqel Company DWC - LLC","PEGASUS AUTOMOBILE FZE","FOQIN AUTOMOTIVE AUTO SPARE PARTS TRADING DWC-LLC","KLEIN-TECH TRADING FZCO","MARASEEM BIN JUMAH HOSPITALITY","HAPPINESS LOUNGE GENERAL TRADING L.L.C","SANAD AL FALAH DELIVERY SERVICES L.L.C","Global Technology DWC-LLC","Farmak FZ-LLC","Securna DMCC","SILVER LINE FACILITY MANAGEMENT SERVICES","MARS LINE SHIPPING L.L.C","PHARMACONS FZ-LLC","BAMJO GENERAL TRADING LLC","VAIBHAVII FZCO","Alfa Logistics FZCO","DAR AL RAWA HOUSE TRADING.","Servo Group-FZCO","TRIBUTE CHANDELIER MANUFACTURING L.LC","PANAMERA GLOBAL TEXTILE TRADING L.L.C","Electra Security Services","S A G E INTERNATIONAL GENERAL TRADING L.L.C","Crunchy food fze","HOUSE OF NICHE JLT","Proseeds FZCO","TATCO SERVICE LINES CORING & DITCHING CONTRACTING L.L.C","OLAM FOOD INGREDIENTS DMCC","VICTORY EXPRESS GENERAL TRADING L.L.C","NOOR ALQADEEM TECHNICAL SERVICES L.L.C","LAHAI ROI GENERAL TRADING L.L.C","Deliveryhero delivery services co","ntercars FZE","INTEGRATED FIXING SOLUTIONS D M C C","AVAXIA INTERNATIONAL TECHNOLOGIES","BETHEL TRADING L.L.C","AL MISK TRADING & TAILORS (L.L.C)","dasani connoisseur dmcc","FORTIS PROJECT MANAGEMENT SERVICES L.L.C","PAG Ltd","APL TECHNICAL SERVICES","M K H GENERAL TRADING P.J.S.C.","INNOV 8 GROUP GENERAL TRADING (L.L.C)","AL DHARA GENERAL TRADING CO. L.L.C","Apex Surgical Solutions L.L.C-FZ","ABSHERON GENERAL TRADING L.L.C","BRICK TECHNICIAN TOYS AND GAMES TRADING CO. L.L.C","Grotius Technology FZCO","Genasys Inc (Branch)","FARID INTERNATIONAL TRADING L.L.C","SMALL SKT INVESTMENTS L.L.C","AL MADINA CARS FZE","CITY PALACE INTERNATIONAL GENERAL TRADING L.L.C","Reliance Group of Companies L.L.C-FZ","Strategem DMCC","Sterling Heights L.L.C-FZ","VKF CONSULTING DWC-LLC","HEP MIDDLE EAST FZE","BEAUTYMAX LLC","Sygnius Marine Services DMCC","FORWARD THINKING DWC LLC","Maslistto International DMCC","AL SUMOOD TECHNOLOGIES","ASCENT PLUS INVESTMENT IN COMMERCIAL ENTERPRISES & MANAGEMENT CO. L.L.C","AHMED AL KENDI PAINTING WORKS","AISIN ASIA MIDDLE EAST & AFRICA DMCC","KHAYAL FINE JEWELRY","GODN TRADING FZCO","SOLVENT ORGANICS FZE","AGRI OCEAN INTERNATIONAL L.L.C-FZ","WASEEM ASHRAF FACILITIES MANAGEMENT","AWABAT AL MAJD BUILDING MAINTENANCE","AL KHEBRAH INSTITUTE FOR FINANCIAL AND MANAGERIAL TRAINING","VIABLE GENERAL TRADING L.L.C","BORSUK BUSINESS DOCUMENTS CLEARING SERVICES EST","NASSCO TRADING DWC-LLC","AL MASA IT DISTRIBUTION FZCO","DISCOUNT MOTORS FZCO","Wipro Limited (DWTCA Branch)","Marochem L.L.C-FZ","CONCEPT PLUS INTERIORS L L C","Ghosn Al Wafa Delivery Services","AGK FIRST FZCO","Alfalah Facilities Management","ALWATERA GOODS WHOLESALERS L.L.C","METCCA FZCO","Gallop Trading L.L.C-FZ","A S A V GENERAL TRADING L.L.C","GUARDIAN LIFE MANAGEMENT DMCC","ALGAZERA PAPER TRADING CO. L.L.C","Signora technologies","RAESM-FZCO","VIEWSONIC INTERNATIONAL CORPORATION (DMCC BRANCH)","LOSANI SWEETS","Phoenix Clinical Research","IMPERO ENERGY FZCO","ALKHAMSEEN FOODSTUFF TRADING","PHARMA CONSULT","ABDULRAHIM ALI GENERAL TRADING CO. L.L.C","Techno Tech Technologies","TABAKEURO FZE","LOSANGE JEWELLERY DESIGNING","ELEGANT HANDS BUILDING CONTRACTING L.L.C","FORSAN FOODS & CONSUMER PRODUCTS (DUBAI BRANCH)","BLUE SYSTEMS IBR DMCC","Aberworth Marketing Management","TITAN MODEL MAKERS","EXODUS INTERNATIONAL ELECTRONICS L.L.C","EXPAND CORPORATE SERVICES L.L.C","MDAE DMCC","AZHAR SAEED DELIVERY SERVICE EST","WITHYPE FOR PROJECT MANAGEMENT SERVICES","WORLD LINE FZE","BONJOUR PRODUCTS PRIVATE - FZCO","Chinese & Southeast Asian Products FZCO","STONE STYLE MARBLE","leopard project management","ATOP TRADING L.L.C-FZ","Falahh Human Recourses Consultancies","DURA SAB JET TECHNOLOGIES-FZCO","NEURO TECHNOLOGY MIDDLE EAST FZE","DICOTA MEA DMCC","PAN GLOBAL SPICES GENERAL TRADING L.L.C","ALA FARFOURA SHOE TRADING L.L.C","MAMMOET FZE","A N TOPLINE FACILITIES MANAGEMENT SERVICES L.L.C","GLOBAL FOODS TRADING LLC","BitMaker L.L.C-FZ","MASTER GRID TRADING L.L.C","SYED AHMED FZCO","MOBILE BUSINESS COMPANY FZE","SOMOCHEM DMCC","Blaze sales and supply FZCO","ANVA GROUP FZCO","WOW SOUQ GENERAL TRADING FZCO","TASITI OCCUPATIONAL SAFETY CONSULTANCY","INTERCOSTUME DMCC","VISHTECH SOLUTIONS DWC LLC","BIZ VAULT - FZE","AIMPACT PLUS LLC FZ","R K C GENERAL TRADING L.L.C-FZ","NOSANN INFORMATION TECHNOLOGY L.L.C-FZ","AL LAYTH EYES FOR CARS TRADING FZE","AVANI HOSPITALITY SERVICES CO.","NOUR AL HOUDA TRAVEL AGENCY","Define Automation Systems LLC FZ","MODERN MATERIALS DMCC","JSDC INC PORTAL","Hexxon Maritime Ships Repairing","METAL ENERGIES INDUSTRIAL SUPPLIES & SERVICES - FZCO","GLOBAL FASHION TRADING LLC","FASHINZA DMCC","EXPERT HOUSE CHARTERED ACCOUNTANTS","Amouage International FZ-LLC (Branch)","FIRST MAID CLEANING SERVICES","STAR SURGICAL SYSTEMS DMCC","ALSAADI & ASSOCIATES AUDITING","LUX ELECTRONIC FZCO","LCC MIDDLE EAST FZ-LLC","HEMSAR BUILDING CONTRACTING L.L.C","Zattoo Media And Digital Services LLC FZ","ROOH ALURUBA PROJECT MANAGEMENT","ACCORD ENTERPRISES dmcc","KAPACOR DRILLING PRODUCTS TRADING L.L.C","OCEAN STELLA MARINE SERVICES","PROTCO GENERAL TRADING L.L.C","Electrified Emobility Solutions FZ-LLC","DELUXE LOGISTIC - FZCO","G O P P R O MARKETING MANAGMENT","SOFTY DISPOSABLES (L.L.C)","FRUITFUL GLOBAL FOODSTUFF TRADING L.L.C","NANOSUN DMCC","FIVE G SHIPPING LLC ( BRANCH )","FENIX ENERGY DMCC","NOOR AL ANBAR VEGETABLES & FRUITS TRADING L.L.C","AL FAJER JEWELLERY L L C","FLOW ENERGY TRADING DMCC","XITE INTERNATIONAL GENERAL TRADING L.L.C","Connect Communication FZCO","COFFEE PLANET L.L.C","DREYMOOR FERTILIZERS OVERSEAS DMCC","RTS Consulting Group FZCO","CHARTERED INSTITUTE OF PROCUREMENT AND SUPPLY DUBAI BRANCH","AL YASIN TRADING L.L.C-FZ","CUBO SYSTEMS TECHNOLOGIES","EUROPEDGE FZCO","SYNTRA GLOBAL L.L.C-FZ","DATA PRIVACY GROUP L.L.C-FZ","Basma Smile DMCC","ACS MAJDI AUDITING OF ACCOUNTS","THE MOONARC FZCO","TIEJUN INTERNATIONAL DMCC","JS FOOD INGREDIENTS FZCO","ADVANCE LINE GENERAL TRADING L.L.C","Firm Automobile FZE","FAA INTERIORS L.L.C","R N G AUDITORS L.L.C","ROYAL STEP TECHNOLOGIES L.L.C","NIGWA PORTAL","METAINFINITY PROJECT DEVELOPMENT CONSULTANT L.L.C","HOUSE OF BUSINESS CITY ACCOUNT SERVICES L.L.C","Aelaf Technologies FZCO","BIRYANIWALLA AND CO EXPRESS RESTAURANT L.L.C","AL QARIB TRADING L.L.C","BEST GREEN TECHNICAL SERVICES & CONTRACTING L.L.C","CROSS DIGITAL GENERAL TRADING L.L.C","Segmic Engineering Trading FZE","SAM & MIKE LADIES SALON L.L.C","RADIANT BIZ MANAGEMENT CONSULTANCY L.L.C","Integrated Technical Solutions L.L.C-FZ","TERAS TECHNOLOGY AND PRODUCTS DMCC","Cloud 9 International FZCO","SHARP NEC DISPLAY SOLUTIONS EUROPE GMBH","MOHAMED ALMARZOOQI AUDITING L.L.C","RELATED DMCC","IAS INTERNATIONAL LLC","SILICA TRADING L.L.C","Wasim Al Nemah Trading DWC-LLC","IMPEX INNOVATION GENERAL TRADING L.L.C (BRANCH)","BLUE OCEAN TECHNOLOGIES AND TRADING DMCC","Zetwerk Impex FZE","CONTINENTAL MIDDLE EAST D M C C","IRIS GLOBAL DMCC","OPTI WAVE COMMERCIAL BROKERS","MEANS DESIGN L.L.C","MERAKI REAL ESTATE DEVELOPMENT L.L.C","HARSH GENERAL TRADING (L.L.C)","KALKAR REAL ESTATE BROKER","G S P U AUDITING OF ACCOUNTS","L&S TRADING DMCC","JSK GENERAL TRADING LLC-FZ","IL SALOTTO L.L.C-FZ","OMEGA WORLD TECHNICAL SERVICES","Online Instruments DWC LLC","Globex Agro General Trading L.L.C","Scope medical DEC-LLC","AGROMET TRADING L.L.C","Chemidex","ISLAND GREEN PRODUCTS DMCC","COOKIETECTURE - FZE","CELERIUM CHEMICALS DWC -LLC","Navigator Agri-Food Karambiry (NAK)","East Cars Trading","EDELWEISS EVOLUTION PROJECT MANAGEMENT SERVICES L.L.C","SHARPOWER MIDDLE EAST FZCO","TWO STARS TECHNICAL SERVICES L.L.C","AFRINIA INTELLI TECHNOLOGIES L.L.C","Hiba Jaber FZ LLC","ASFR PAPER TRADING L.L.C - FZ","THE SKIN CONCEPT BATH AND BEAUTY","CASTELLO NERO FOR MARBLE & GRANITE L.L.C","MEDMARK L.L.C - FZ","PROMED GENERAL TRADING L.L.C","P C M Travel Agency","Alabbar Marine LLC","SMARTER CHOICE FOOD","HOMELAND GENERAL TRADING L.L.C","BEYRIDGE DMCC","Super Master Technology FZCO","IBI GROUP - DUBAI BR","SHEDU TECHNOLOGY DMCC"
];

const SYSTEM_PROMPT = `You are a business research assistant. Given a company name (usually a UAE/Dubai-registered entity), estimate their global employee count. Use web search to look them up. Return ONLY valid JSON, no markdown, no explanation:
{"employees": <integer or null>, "confidence": "high"|"medium"|"low", "note": "<10 words max>"}
Rules: If truly unknown/micro-company, return null for employees. Be concise.`;

export default function App() {
  const [results, setResults] = useState({});
  const [running, setRunning] = useState(false);
  const [currentIdx, setCurrentIdx] = useState(0);
  const [error, setError] = useState(null);
  const stopRef = useRef(false);

  const processed = Object.keys(results).length;
  const bigCompanies = Object.entries(results).filter(([, r]) => r.employees >= 50);
  const smallCompanies = Object.entries(results).filter(([, r]) => r.employees !== null && r.employees < 50);
  const unknownCompanies = Object.entries(results).filter(([, r]) => r.employees === null);

  const researchCompany = useCallback(async (name) => {
    const response = await fetch("https://api.anthropic.com/v1/messages", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        model: "claude-sonnet-4-20250514",
        max_tokens: 200,
        system: SYSTEM_PROMPT,
        tools: [{ type: "web_search_20250305", name: "web_search" }],
        messages: [{ role: "user", content: `Company: ${name}` }],
      }),
    });
    const data = await response.json();
    const textBlock = data.content?.find(b => b.type === "text");
    if (!textBlock) return { employees: null, confidence: "low", note: "No response" };
    try {
      const clean = textBlock.text.replace(/```json|```/g, "").trim();
      return JSON.parse(clean);
    } catch {
      return { employees: null, confidence: "low", note: "Parse error" };
    }
  }, []);

  const startResearch = useCallback(async () => {
    stopRef.current = false;
    setRunning(true);
    setError(null);

    for (let i = currentIdx; i < COMPANIES.length; i++) {
      if (stopRef.current) break;
      setCurrentIdx(i);
      const name = COMPANIES[i];
      if (results[name]) continue;
      try {
        const result = await researchCompany(name);
        setResults(prev => ({ ...prev, [name]: result }));
      } catch (e) {
        setResults(prev => ({ ...prev, [name]: { employees: null, confidence: "low", note: "Error" } }));
      }
      await new Promise(r => setTimeout(r, 400));
    }
    setRunning(false);
  }, [currentIdx, results, researchCompany]);

  const stopResearch = () => { stopRef.current = true; setRunning(false); };

  const exportXLSX = () => {
    const wb = XLSX.utils.book_new();
    const headers = ["Company Name", "Est. Employees", "Confidence", "Note"];

    const bigRows = bigCompanies.map(([name, r]) => [name, r.employees, r.confidence, r.note || ""]);
    const smallRows = [
      ...smallCompanies.map(([name, r]) => [name, r.employees, r.confidence, r.note || ""]),
      ...unknownCompanies.map(([name, r]) => [name, "Unknown", r.confidence, r.note || ""]),
    ];

    const ws1 = XLSX.utils.aoa_to_sheet([headers, ...bigRows]);
    const ws2 = XLSX.utils.aoa_to_sheet([headers, ...smallRows]);

    ws1["!cols"] = [{ wch: 55 }, { wch: 16 }, { wch: 12 }, { wch: 30 }];
    ws2["!cols"] = [{ wch: 55 }, { wch: 16 }, { wch: 12 }, { wch: 30 }];

    XLSX.utils.book_append_sheet(wb, ws1, "Large (50+ employees)");
    XLSX.utils.book_append_sheet(wb, ws2, "Small (<50 employees)");
    XLSX.writeFile(wb, "Registar_Split.xlsx");
  };

  const pct = Math.round((processed / COMPANIES.length) * 100);

  return (
    <div style={{ fontFamily: "'DM Mono', 'Courier New', monospace", background: "#0a0a0f", minHeight: "100vh", color: "#e2e8f0", padding: "32px 24px" }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=DM+Mono:wght@300;400;500&family=Syne:wght@700;800&display=swap');
        * { box-sizing: border-box; }
        ::-webkit-scrollbar { width: 4px; } ::-webkit-scrollbar-track { background: #111; } ::-webkit-scrollbar-thumb { background: #334; }
        .tag { display: inline-block; font-size: 10px; padding: 2px 7px; border-radius: 3px; font-weight: 500; letter-spacing: .05em; }
        .tag-high { background: #14532d; color: #86efac; }
        .tag-medium { background: #1e3a5f; color: #7dd3fc; }
        .tag-low { background: #3b1f00; color: #fdba74; }
        .tag-unknown { background: #2a1a2e; color: #c084fc; }
        .btn { cursor: pointer; border: none; font-family: inherit; font-size: 13px; font-weight: 500; padding: 10px 22px; border-radius: 5px; letter-spacing: .06em; transition: all .15s; }
        .btn-start { background: #22c55e; color: #052e16; }
        .btn-start:hover { background: #16a34a; }
        .btn-stop { background: #ef4444; color: #fff; }
        .btn-stop:hover { background: #dc2626; }
        .btn-export { background: #3b82f6; color: #fff; }
        .btn-export:hover:not(:disabled) { background: #2563eb; }
        .btn-export:disabled { opacity: .4; cursor: not-allowed; }
        .row-big { background: rgba(34,197,94,.04); }
        .row-small { background: rgba(59,130,246,.03); }
        .row-unk { background: rgba(168,85,247,.03); }
        .pulse { animation: pulse 1.5s ease-in-out infinite; }
        @keyframes pulse { 0%,100%{opacity:1} 50%{opacity:.4} }
      `}</style>

      <div style={{ maxWidth: 900, margin: "0 auto" }}>
        {/* Header */}
        <div style={{ marginBottom: 32 }}>
          <div style={{ fontFamily: "'Syne', sans-serif", fontSize: 26, fontWeight: 800, letterSpacing: "-.02em", color: "#f8fafc", marginBottom: 4 }}>
            REGISTAR — SIZE CLASSIFIER
          </div>
          <div style={{ fontSize: 12, color: "#64748b", letterSpacing: ".08em" }}>
            {COMPANIES.length} COMPANIES · AI + WEB SEARCH · UAE REGISTRY
          </div>
        </div>

        {/* Stats Bar */}
        <div style={{ display: "grid", gridTemplateColumns: "repeat(4,1fr)", gap: 12, marginBottom: 24 }}>
          {[
            { label: "TOTAL", val: COMPANIES.length, color: "#94a3b8" },
            { label: "LARGE (50+)", val: bigCompanies.length, color: "#22c55e" },
            { label: "SMALL (<50)", val: smallCompanies.length, color: "#60a5fa" },
            { label: "UNKNOWN", val: unknownCompanies.length, color: "#a78bfa" },
          ].map(s => (
            <div key={s.label} style={{ background: "#111827", border: "1px solid #1e293b", borderRadius: 8, padding: "14px 16px" }}>
              <div style={{ fontSize: 22, fontWeight: 700, color: s.color, fontFamily: "'Syne', sans-serif" }}>{s.val}</div>
              <div style={{ fontSize: 10, color: "#475569", letterSpacing: ".1em", marginTop: 2 }}>{s.label}</div>
            </div>
          ))}
        </div>

        {/* Progress */}
        <div style={{ background: "#111827", border: "1px solid #1e293b", borderRadius: 8, padding: "16px 20px", marginBottom: 20 }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
            <div style={{ fontSize: 12, color: "#94a3b8" }}>
              {running ? (
                <span className="pulse">⬤ RESEARCHING: <span style={{ color: "#f1f5f9" }}>{COMPANIES[currentIdx]?.slice(0, 45)}{COMPANIES[currentIdx]?.length > 45 ? "…" : ""}</span></span>
              ) : processed === COMPANIES.length ? "✓ COMPLETE" : processed > 0 ? "⏸ PAUSED" : "READY TO START"}
            </div>
            <div style={{ fontSize: 12, color: "#64748b" }}>{processed} / {COMPANIES.length} ({pct}%)</div>
          </div>
          <div style={{ background: "#0f172a", borderRadius: 4, height: 6, overflow: "hidden" }}>
            <div style={{ height: "100%", width: `${pct}%`, background: "linear-gradient(90deg,#3b82f6,#22c55e)", borderRadius: 4, transition: "width .3s" }} />
          </div>
        </div>

        {/* Controls */}
        <div style={{ display: "flex", gap: 10, marginBottom: 28 }}>
          {!running ? (
            <button className="btn btn-start" onClick={startResearch} disabled={processed === COMPANIES.length}>
              {processed === 0 ? "▶ START RESEARCH" : "▶ RESUME"}
            </button>
          ) : (
            <button className="btn btn-stop" onClick={stopResearch}>■ PAUSE</button>
          )}
          <button className="btn btn-export" onClick={exportXLSX} disabled={processed === 0}>
            ↓ EXPORT XLSX ({processed} researched)
          </button>
        </div>

        {error && <div style={{ color: "#f87171", fontSize: 12, marginBottom: 16 }}>⚠ {error}</div>}

        {/* Results Table */}
        {processed > 0 && (
          <div style={{ background: "#111827", border: "1px solid #1e293b", borderRadius: 8, overflow: "hidden" }}>
            <div style={{ padding: "12px 16px", borderBottom: "1px solid #1e293b", fontSize: 11, color: "#475569", letterSpacing: ".08em", display: "grid", gridTemplateColumns: "1fr 100px 80px 140px" }}>
              <span>COMPANY</span><span>EMPLOYEES</span><span>CONF.</span><span>NOTE</span>
            </div>
            <div style={{ maxHeight: 420, overflowY: "auto" }}>
              {Object.entries(results).map(([name, r]) => (
                <div key={name}
                  className={r.employees >= 50 ? "row-big" : r.employees === null ? "row-unk" : "row-small"}
                  style={{ display: "grid", gridTemplateColumns: "1fr 100px 80px 140px", padding: "9px 16px", borderBottom: "1px solid #0f172a", fontSize: 12, alignItems: "center" }}>
                  <span style={{ color: "#cbd5e1", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", paddingRight: 12 }} title={name}>{name}</span>
                  <span style={{ color: r.employees >= 50 ? "#4ade80" : r.employees === null ? "#a78bfa" : "#93c5fd", fontWeight: 600 }}>
                    {r.employees !== null ? r.employees.toLocaleString() : "—"}
                  </span>
                  <span><span className={`tag tag-${r.confidence}`}>{r.confidence}</span></span>
                  <span style={{ color: "#64748b", fontSize: 11, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{r.note}</span>
                </div>
              ))}
            </div>
          </div>
        )}

        <div style={{ marginTop: 20, fontSize: 11, color: "#334155", lineHeight: 1.6 }}>
          Export available at any time. "Unknown" companies go into the small sheet. You can resume after pausing.
        </div>
      </div>
    </div>
  );
}
