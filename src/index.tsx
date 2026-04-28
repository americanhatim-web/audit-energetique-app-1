import React, { useState, useRef, useEffect } from "react";
import * as XLSX from 'xlsx';
import { createRoot } from "react-dom/client";
import {
  PieChart, Pie, Cell, Tooltip, ResponsiveContainer,
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Legend,
  LineChart, Line, ReferenceLine
} from "recharts";
import { Type } from "@google/genai";
import { analyzeInvoices, generateAuditReport } from "./services/geminiService";
import {
  LayoutDashboard,
  PlusCircle,
  History,
  ChevronLeft,
  ChevronRight,
  Zap,
  FileText,
  Home,
  CheckCircle2,
  AlertTriangle,
  ArrowRight,
  Info,
  Scan,
  Printer,
  Trash2,
  Plus,
  X,
  Star,
  MoreVertical
} from "lucide-react";
import { motion, AnimatePresence } from "framer-motion";

// ─── CONSTANTES ──────────────────────────────────────────────────────────────


const PRIORITY_COLOR: Record<string, string> = {
  "Immédiate": "#27ae60",
  "Moyen terme": "#f39c12",
  "Long terme": "#e74c3c"
};

const CAT_COLORS: Record<string, string> = {
  "Éclairage": "#f4d03f",
  "CVC / Climatisation": "#5dade2",
  "Bureautique": "#52be80",
  "Production / Machines": "#e74c3c",
  "Cuisson / Électroménager": "#f39c12",
  "Autre": "#af7ac5",
};

const CATEGORIES = Object.keys(CAT_COLORS);

type PeriodeGlobale = "Mensuelle" | "Trimestrielle" | "Annuelle";

const getMonthsFromPeriodeGlobale = (p: PeriodeGlobale) =>
  p === "Trimestrielle" ? 3 : p === "Annuelle" ? 12 : 1;

const getMonthsFromOrigPeriod = (orig?: string) => {
  if (orig === "Année") return 12;
  if (orig === "Trimestre") return 3;
  return 1; // "Mois" ou non renseigné → 1 mois
};

const getPeriodeGlobaleLabelLong = (p: PeriodeGlobale) =>
  p === "Trimestrielle"
    ? "Trimestrielle (3 mois)"
    : p === "Annuelle"
    ? "Annuelle (12 mois)"
    : "Mensuelle (1 mois)";

const getPeriodeGlobaleUnitShort = (p: PeriodeGlobale) =>
  p === "Annuelle" ? "an" : p === "Trimestrielle" ? "trim." : "mois";

const fmt = (n: number | string, d = 2) => {
  const num = typeof n === "string" ? parseFloat(n) : n;
  if (isNaN(num)) return "0";
  return num.toLocaleString("fr-MA", { minimumFractionDigits: d, maximumFractionDigits: d });
};


// ─── COMPOSANT PRINCIPAL ──────────────────────────────────────────────────────
function App() {
  const [step, setStep] = useState(0);
  const [auditMode, setAuditMode] = useState<"basique" | "detaille">("basique");

  const [showImportModal, setShowImportModal] = useState(false);
  const [showInvoiceImportModal, setShowInvoiceImportModal] = useState(false);

  // ---> VOICI LES DEUX NOUVELLES LIGNES À AJOUTER <---
  // État temporaire pour le choix de période dans le modal
  const [importedPeriodChoice, setImportedPeriodChoice] = useState("Mois");
  const [excelHeaders, setExcelHeaders] = useState([]);
  const [rawExcelData, setRawExcelData] = useState([]);
  const [workbook, setWorkbook] = useState<XLSX.WorkBook | null>(null);
  const [selectedSheet, setSelectedSheet] = useState<string>("");
  const [columnMap, setColumnMap] = useState({
    nom: "", categorie: "", quantite: "", puissance: "", heures: "", joursMode: "", jours: ""
  });

  const [invoiceExcelHeaders, setInvoiceExcelHeaders] = useState<string[]>([]);
  const [rawInvoiceExcelData, setRawInvoiceExcelData] = useState<any[]>([]);
  const [invoiceColumnMap, setInvoiceColumnMap] = useState({
    mois: "",
    kwh: "",
    puissanceSouscrite: "",
    montant: "",
    penalites: "",
    cosPhi: ""
  });
  // États contexte
  const [activite, setActivite] = useState("");
  const [surface, setSurface] = useState("");

  const [periodeGlobale, setPeriodeGlobale] = useState<PeriodeGlobale>("Mensuelle");
  const [factures, setFactures] = useState<any[]>([{
    mois: "",
    kwh: "",
    montant: "",
    puissanceSouscrite: "",
    cosPhi: "",
    penalites: ""
  }]);

  useEffect(() => {
    const count = getMonthsFromPeriodeGlobale(periodeGlobale);
    setFactures(Array.from({ length: count }, () => ({
      mois: "",
      kwh: "",
      montant: "",
      puissanceSouscrite: "",
      cosPhi: "",
      penalites: ""
    })));
  }, [periodeGlobale]);
  const [prixKwh, setPrixKwh] = useState<string>("");

  const [equip, setEquip] = useState<any[]>([]);
  const [newEq, setNewEq] = useState({ nom: "", categorie: "Éclairage", quantite: "1", puissance: "", heures: "", joursMode: "Personnalisé", jours: "22" });
  const [nextId, setNextId] = useState(1);
  // ---> VOICI LES DEUX NOUVELLES LIGNES <---
  const [auditMonth, setAuditMonth] = useState(new Date().getMonth() + 1);
  const [auditYear, setAuditYear] = useState(new Date().getFullYear());
  const [expandedEqId, setExpandedEqId] = useState(null);

  // --- PROTECTION DU SITE (SILENCIEUSE) ---
  useEffect(() => {
    const handleProtection = (e: Event) => e.preventDefault();

    const handleKeydown = (e: KeyboardEvent) => {
      // Bloquer F12 et Ctrl+Shift+I (ou Cmd+Option+I sur Mac)
      if (
        e.key === 'F12' || 
        ((e.ctrlKey || e.metaKey) && e.shiftKey && (e.key === 'I' || e.key === 'i'))
      ) {
        e.preventDefault();
      }
    };

    document.addEventListener('copy', handleProtection);
    document.addEventListener('contextmenu', handleProtection);
    document.addEventListener('keydown', handleKeydown);

    return () => {
      document.removeEventListener('copy', handleProtection);
      document.removeEventListener('contextmenu', handleProtection);
      document.removeEventListener('keydown', handleKeydown);
    };
  }, []);

  const periodeGlobaleMonths = getMonthsFromPeriodeGlobale(periodeGlobale);

  // --- 1. CALC CONSOMMATION normalisée sur la période globale ---
  const calcE = (eq: any) => {
    const q = parseInt(eq.quantite) || 1;
    const p = parseFloat(eq.puissance) || 0;
    const h = parseFloat(eq.heures) || 0;
    const j = parseFloat(eq.jours) || 0;
    const baseValue = q * p * h * j; // consommation sur la période d'origine de l'équipement

    const origMonths = getMonthsFromOrigPeriod(eq.periodeOrigine);
    const targetMonths = periodeGlobaleMonths;

    const scaled = origMonths > 0 ? baseValue * (targetMonths / origMonths) : baseValue;
    return parseFloat(scaled.toFixed(2));
  };

  const calcEWithPeriod = (eq: any, period: string) => {
    const q = parseInt(eq.quantite) || 1;
    const p = parseFloat(eq.puissance) || 0;
    const h = parseFloat(eq.heures) || 0;
    const j = parseFloat(eq.jours) || 0;
    const baseValue = q * p * h * j;

    const origMonths = getMonthsFromOrigPeriod(eq.periodeOrigine);
    const targetMonths =
      period === "Année" ? 12 : period === "Trimestre" ? 3 : 1;

    const scaled = origMonths > 0 ? baseValue * (targetMonths / origMonths) : baseValue;
    return parseFloat(scaled.toFixed(2));
  };

  // --- 2. NOTRE PROMPT IA SÉPARÉ QUI UTILISE CALCE ---
  const buildAIPrompt = () => {
    let totalConsoTheo = 0;
    const equipData = equip.map(e => {
      const consoEq = calcE(e); // <-- ON UTILISE calcE ICI !
      totalConsoTheo += consoEq;
      return `- Modèle : ${e.nom} (Catégorie: ${e.categorie}) | Quantité : ${e.quantite} | Puissance : ${e.puissance} kW | Heures/j : ${e.heures}h | Consommation EXACTE calculée : ${consoEq.toLocaleString("fr-FR")} kWh/mois.`;
    }).join('\n');

    let factureTexte = "";
    if (factureKwh > 0) {
      factureTexte = `Facture réelle fournie : ${factureKwh} kWh pour ${factureMad} MAD. Compare avec la conso théorique de ${totalConsoTheo.toLocaleString("fr-FR")} kWh.`;
    } else {
      factureTexte = `Pas de facture fournie. Base-toi uniquement sur la conso théorique de ${totalConsoTheo.toLocaleString("fr-FR")} kWh.`;
    }

    const prompt = `Tu es un ingénieur expert en audit énergétique au Maroc. Tu rédiges un rapport professionnel respectant les normes marocaines de l'efficacité énergétique.
    
CONTEXTE : Entreprise de type ${activite} (${surface} m²).
${factureTexte}

INVENTAIRE MATÉRIEL ET CONSOMMATION (VALEURS EXACTES À UTILISER) :
${equipData}

RÈGLES ÉCONOMIQUES STRICTES (MARCHÉ MAROCAIN) :
1. Éclairage (Relamping LED) : 
   - Coût d'investissement : entre 50 et 150 MAD par point lumineux.
   - TRI (Retour sur investissement) : doit être court, entre 0.5 et 1.5 an (max 2 ans).
   - Ne pas surestimer les frais d'installation.
2. Équipements lourds : 
   - Investissements élevés (> 1500 MAD) uniquement pour remplacements complets de luminaires industriels, dalles encastrées, variateurs de fréquence ou capteurs complexes.
3. Cohérence : L'équation "Investissement (MAD) / Économie (MAD/an) = TRI (années)" doit être respectée.

INSTRUCTIONS DE RÉDACTION (Format Markdown) :

I. Introduction et Graphiques
Fais une brève introduction.
ENSUITE, génère les données visuelles (Graphiques). Tu DOIS utiliser UNIQUEMENT les valeurs EXACTES de "Consommation EXACTE calculée" fournies ci-dessus. NE METS JAMAIS 0.
- Génère un graphique en barres montrant la consommation de chaque équipement.
- Génère un graphique circulaire (Camembert / Pie chart) montrant le pourcentage de consommation de chaque équipement par rapport au total.

II. Gestion de l'énergie
Évalue les pratiques et propose des améliorations de suivi.

III. Amélioration et Analyse des Modèles (TRÈS IMPORTANT)
Pour CHAQUE équipement listé ci-dessus, analyse le modèle exact fourni par l'utilisateur :
- Cherche s'il existe une alternative ou un modèle spécifique sur le marché actuel qui offre les mêmes performances mais consomme moins d'énergie. Si oui, donne le nom exact du nouveau modèle et la différence de performance.
- Si le modèle actuel est déjà très bon ou s'il n'y a pas d'alternative claire, donne des recommandations d'optimisation (réglages, maintenance) respectant les normes marocaines (la solution la moins chère).

IV. Plan d'Action (ROI) - OBLIGATOIRE
Tu as l'interdiction de laisser le plan d'actions vide.
Même si la facture présente 0 anomalie (Pas de pénalités, Cos Phi = 1, Puissance optimisée), tu DOIS générer au moins 2 recommandations axées sur l'amélioration continue :
- Maintenance préventive régulière.
- Sensibilisation du personnel aux éco-gestes.
- Installation de sous-compteurs divisionnaires.
- Étude de faisabilité pour une installation solaire photovoltaïque.
Si tout est parfait, félicite l'utilisateur tout en proposant ces pistes d'innovation.

Classe tes recommandations en 3 catégories obligatoires :
1. Sans investissement (gratuit, réglages)
2. ROI entre 1 et 3 ans (changement de modèle, LED, etc.)
3. ROI supérieur à 3 ans (gros investissements).
Utilise la devise MAD pour tes estimations.`;

    return prompt;
  };

  // Storage for multiple images
  const [selectedImages, setSelectedImages] = useState<{ base64: string, mimeType: string, name: string, lastModified: number }[]>([]);
  const [imgPreviews, setImgPreviews] = useState<string[]>([]);

  const [iaLoading, setIaLoading] = useState(false);
  const [iaMsg, setIaMsg] = useState("");
  const [aiReport, setAiReport] = useState<any>(null);
  const [aiLoading, setAiLoading] = useState(false);
  const [aiError, setAiError] = useState<string | null>(null);
  const fileRef = useRef<HTMLInputElement>(null);

  // --- NOUVEAUX ÉTATS SAAS ---
  const [currentView, setCurrentView] = useState<'landing' | 'audit-selection' | 'audit-form' | 'history-view'>('landing');
  const [isSidebarOpen, setIsSidebarOpen] = useState(true);
  const [history, setHistory] = useState<any[]>([]);
  const [selectedHistoryItem, setSelectedHistoryItem] = useState<any>(null);
  const [openDropdownId, setOpenDropdownId] = useState<number | null>(null);

  // --- PERSISTENCE HISTORIQUE ---
  useEffect(() => {
    const saved = localStorage.getItem('audit_history');
    if (saved) {
      try {
        setHistory(JSON.parse(saved));
      } catch (e) {
        console.error("Erreur chargement historique", e);
      }
    }
  }, []);

  useEffect(() => {
    const handleClickOutside = () => setOpenDropdownId(null);
    window.addEventListener('click', handleClickOutside);
    return () => window.removeEventListener('click', handleClickOutside);
  }, []);

  const saveReportToHistory = (reportData: any) => {
    const actualTotal = factures.reduce((sum, f) => sum + (parseFloat(f.montant) || 0), 0);
    const totalSavings = reportData.recommandations?.reduce((s: number, r: any) => s + (Number(r.economieMad) || 0), 0) || 0;
    const optimizedTotal = Math.max(0, actualTotal - totalSavings);
    const reductionPct = actualTotal > 0 ? (totalSavings / actualTotal) * 100 : 0;

    const periodeGlobaleLabel = getPeriodeGlobaleLabelLong(periodeGlobale);
    const newEntry = {
      id: Date.now(),
      date: new Date().toLocaleDateString('fr-FR', { day: '2-digit', month: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit' }),
      title: `Audit ${activite} - ${surface}m²`,
      report: reportData,
      factures: [...factures],
      equip: [...equip],
      mode: auditMode,
      // Valeurs calculées pour le bilan
      actualTotal,
      totalSavings,
      optimizedTotal,
      reductionPct,
      // Compatibilité avec l'ancien schéma + nouvelle période globale
      periodeAudit: periodeGlobale === "Trimestrielle" ? "Trimestre" : periodeGlobale === "Annuelle" ? "Année" : "Mois",
      facturePeriode: periodeGlobale,
      periodeGlobale,
      periodeGlobaleLabel,
      prixKwh: prixKwh
    };
    const updatedHistory = [newEntry, ...history];
    setHistory(updatedHistory);
    localStorage.setItem('audit_history', JSON.stringify(updatedHistory));
  };

  const handleDelete = (e: React.MouseEvent, id: number) => {
    e.stopPropagation();
    e.preventDefault();
    console.log('Delete clicked for ID:', id);
    if (window.confirm("Voulez-vous vraiment supprimer cet audit ?")) {
      deleteReport(id);
    }
  };

  const deleteReport = (id: number) => {
    setHistory(prev => {
      const updated = prev.filter(item => item.id !== id);
      localStorage.setItem('audit_history', JSON.stringify(updated));
      return updated;
    });
    if (selectedHistoryItem?.id === id) {
      setSelectedHistoryItem(null);
    }
  };

  const renameReport = (id: number) => {
    const item = history.find(h => h.id === id);
    if (!item) return;
    const newName = window.prompt('Entrez le nouveau nom :', item.title);
    if (newName && newName.trim()) {
      const trimmedName = newName.trim();
      setHistory(prev => {
        const updated = prev.map(h => h.id === id ? { ...h, title: trimmedName } : h);
        localStorage.setItem('audit_history', JSON.stringify(updated));
        return updated;
      });
      if (selectedHistoryItem?.id === id) {
        setSelectedHistoryItem((prev: any) => prev ? { ...prev, title: trimmedName } : null);
      }
    }
  };

  // ── Valeurs dérivées ──
  const factureKwh = factures.reduce((sum, f) => sum + (parseFloat(f.kwh) || 0), 0);
  const factureMad = factures.reduce((sum, f) => sum + (parseFloat(f.montant) || 0), 0);
  const tarifMoyen = factureKwh > 0 && factureMad > 0 ? factureMad / factureKwh : 1.29;
  const prixKwhNum = parseFloat(prixKwh) || 0;
  const effectiveTarif = prixKwhNum > 0 ? prixKwhNum : tarifMoyen;
  const totalTheo = equip.reduce((s, e) => s + calcE(e), 0);
  // Comparaison directement sur la période globale choisie
  const ecart = factureKwh > 0 ? factureKwh - totalTheo : 0;
  const ecartPct = factureKwh > 0 ? (ecart / factureKwh) * 100 : 0;

  const byCategory = CATEGORIES.map((cat) => {
    const items = equip.filter((e) => e.categorie === cat);
    const kwh = items.reduce((s, e) => s + calcE(e), 0);
    return { cat, kwh, items };
  }).filter((x) => x.kwh > 0);

  // ── Handlers for Image Management ──

  const handleImageSelect = (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files;
    if (!files?.length) return;
    Array.from(files).forEach((file) => {
      const reader = new FileReader();
      reader.onload = (ev) => {
        const dataUrl = ev.target?.result as string;
        if (!dataUrl) return;
        const [header, base64] = dataUrl.split(",");
        const mimeType = header?.match(/:(.*?);/)?.[1] || "image/jpeg";
        setSelectedImages((prev) => [...prev, { 
          base64: base64 || "", 
          mimeType, 
          name: file.name, 
          lastModified: file.lastModified 
        }]);
        setImgPreviews((prev) => [...prev, dataUrl]);
        setIaMsg("Document(s) ajouté(s). Cliquez sur « Scanner les documents » pour extraire les données.");
      };
      reader.readAsDataURL(file);
    });
    e.target.value = "";
  };

  const confirmSmartImport = () => {
    const translatedEquipments = rawExcelData.map((row, index) => {
      return {
        id: Date.now() + index,
        nom: row[columnMap.nom] || "Équipement importé",
        categorie: row[columnMap.categorie] || "Autre",
        quantite: parseInt(row[columnMap.quantite]) || 1,
        puissance: parseFloat(row[columnMap.puissance]) || 0,
        heures: parseFloat(row[columnMap.heures]) || 0,
        joursMode: row[columnMap.joursMode] || "Personnalisé",

        // ---> NOUVELLE LOGIQUE POUR LES JOURS <---
        jours: columnMap.jours && row[columnMap.jours]
          ? parseFloat(row[columnMap.jours])
          : (importedPeriodChoice === "Année" ? 365 : importedPeriodChoice === "Trimestre" ? 90 : 30),

        periodeOrigine: importedPeriodChoice
      };
    });

    // Ces deux lignes sont cruciales pour ajouter les données à ton tableau et fermer le popup
    setEquip(prev => [...prev, ...translatedEquipments]);
    setShowImportModal(false);
  };

  const removeImage = (index: number) => {
    setImgPreviews(prev => prev.filter((_, i) => i !== index));
    setSelectedImages(prev => prev.filter((_, i) => i !== index));
    const remainingCount = selectedImages.length - 1;
    if (remainingCount <= 0) {
      setIaMsg("");
    } else {
      setIaMsg(`${remainingCount} document(s) ajouté(s).`);
    }
  };

  const analyzeAllImages = async () => {
    if (selectedImages.length === 0) return;
    setIaLoading(true);
    setIaMsg("Analyse en cours...");

    const monthsCount = getMonthsFromPeriodeGlobale(periodeGlobale);

    try {
      const basePrompt = `Extrais les données de cette facture d'électricité marocaine. Tu dois renvoyer un tableau JSON contenant exactement les données pour ${periodeGlobale} (soit ${monthsCount} éléments). 

RÈGLES MATHÉMATIQUES ABSOLUES POUR LE JSON :
1. ARRONDI : Tous les nombres générés DOIVENT avoir au maximum 2 chiffres après la virgule (ex: 5008.67, 6309.71). Ne renvoie JAMAIS de nombres longs comme 6309.71333333.
2. puissanceSouscrite : Trouve la valeur de base sur la facture (ex: 13). NE L'ADDITIONNE SURTOUT PAS ET NE LA MULTIPLIE PAS. Si la facture indique 13 kVA, tu dois mettre EXACTEMENT '13' pour chaque mois (Ne mets surtout pas 39 !).
3. kwh (Consommation) : Ne divise pas bêtement le total par le nombre de mois. Cherche dans le tableau des index les colonnes '1er Mois', '2ème Mois', '3ème Mois' pour déduire ou trouver la consommation EXACTE de chaque mois. Si tu n'y arrives pas et dois estimer, arrondis strictement à 2 décimales.
4. montant : Ne divise pas le total par 3. Calcule le montant de chaque mois EXACTEMENT au prorata de sa propre consommation en kWh (Formule : (kWh du mois / kWh total) * Montant Total), puis arrondis strictement à 2 chiffres après la virgule.
5. penalites : S'il y a un total, répartis-le, mais arrondis STRICTEMENT à 2 décimales (ex: 74.95).

Autres consignes :
- mois : Nom du mois.
- cosPhi : S'il est absent, mets '0.99'.
Remplis UNIQUEMENT avec des chiffres (sans unités).`;

      const schema = {
        type: Type.ARRAY,
        items: {
          type: Type.OBJECT,
          properties: {
            mois: { type: Type.STRING },
            kwh: { type: Type.STRING },
            montant: { type: Type.STRING },
            puissanceSouscrite: { type: Type.STRING },
            cosPhi: { type: Type.STRING },
            penalites: { type: Type.STRING },
            moisIdentifie: { type: Type.STRING },
          },
          required: ["mois", "kwh", "montant", "puissanceSouscrite", "cosPhi", "penalites"]
        }
      };

      let data: any[] = [];

      if (periodeGlobale === 'Annuelle') {
        // 1. Tri automatique des images par nom de fichier
        const sortedImages = [...selectedImages].sort((a, b) => a.name.localeCompare(b.name));

        const annualPrompt = `${basePrompt}
        
CONSIGNE DE SÉCURITÉ ET FLEXIBILITÉ :
Tu reçois un lot d'images de factures d'électricité marocaines. 
ATTENTION : Ce lot peut contenir des factures d'une seule page, de deux pages, ou même des photos en double (doublons).
TA MISSION :
- Analyse ces images et regroupe-les logiquement par mois facturé (période).
- Si tu vois des doublons pour le même mois, ignore-les.
- Extrais les données (kwh exact du mois, montant exact du mois au prorata ou lu sur la facture, puissance souscrite fixe, et pénalités si existantes). Ne divise pas par 12.
- Renvoie OBLIGATOIREMENT un tableau (array) d'objets JSON. Chaque objet représente un mois UNIQUE trouvé dans ce lot.
- Inclus impérativement une clé 'moisIdentifie' avec la période trouvée (ex: 12/2025).`;

        // --- CAS ANNUEL : Traitement séquentiel par lots dynamiques ---
        const BATCH_SIZE = 5;
        const batches = [];
        for (let i = 0; i < sortedImages.length; i += BATCH_SIZE) {
          batches.push(sortedImages.slice(i, i + BATCH_SIZE));
        }

        let allResults: any[] = [];

        for (let i = 0; i < batches.length; i++) {
          setIaMsg(`Analyse du lot d'images ${i + 1}/${batches.length}...`);
          const batchImages = batches[i];
          const rawText = await analyzeInvoices(batchImages, annualPrompt, schema);
          const batchData = JSON.parse(rawText || "[]");

          if (Array.isArray(batchData)) {
            allResults = [...allResults, ...batchData];
          }

          if (i < batches.length - 1) {
            await new Promise(r => setTimeout(r, 1500));
          }
        }

        // Fusion et Dé-doublonnage final (Code JS)
        const uniqueMonths = new Map();
        allResults.forEach(item => {
          const key = (item.moisIdentifie || item.mois || "").toLowerCase().trim();
          if (!key) return;
          
          if (!uniqueMonths.has(key)) {
            uniqueMonths.set(key, item);
          } else {
            const existing = uniqueMonths.get(key);
            const existingScore = (existing.kwh ? 1 : 0) + (existing.montant ? 1 : 0);
            const newScore = (item.kwh ? 1 : 0) + (item.montant ? 1 : 0);
            if (newScore > existingScore) {
              uniqueMonths.set(key, item);
            }
          }
        });

        const cleanedResults = Array.from(uniqueMonths.values());
        data = Array.from({ length: 12 }, (_, i) => cleanedResults[i] || {
          mois: "", kwh: "", montant: "", puissanceSouscrite: "", cosPhi: "", penalites: "", moisIdentifie: ""
        });
      } else {
        // --- CAS MENSUEL / TRIMESTRIEL : Code existant intouchable ---
        const rawText = await analyzeInvoices(selectedImages, basePrompt, schema);
        data = JSON.parse(rawText || "[]");
      }

      const cleanNumber = (val: any) => {
        if (!val) return "";
        return String(val).replace(/[^0-9.,]/g, '').replace(',', '.');
      };

      if (Array.isArray(data)) {
        const cleanedData = data.map((item: any) => ({
          mois: item.mois || "",
          kwh: cleanNumber(item.kwh) || "",
          montant: cleanNumber(item.montant) || "",
          puissanceSouscrite: cleanNumber(item.puissanceSouscrite) || "",
          cosPhi: cleanNumber(item.cosPhi) || "",
          penalites: cleanNumber(item.penalites) || "",
        }));

        const finalData = Array.from({ length: monthsCount }, (_, i) => cleanedData[i] || {
          mois: "", kwh: "", montant: "", puissanceSouscrite: "", cosPhi: "", penalites: ""
        });

        setFactures(finalData);

        const totalK = finalData.reduce((s, f) => s + (parseFloat(f.kwh) || 0), 0);
        const totalM = finalData.reduce((s, f) => s + (parseFloat(f.montant) || 0), 0);
        if (totalK > 0 && totalM > 0) {
          setPrixKwh((totalM / totalK).toFixed(2));
        }
      }

      setIaMsg("Données extraites avec succès.");
    } catch (err: any) {
      console.error(err);
      window.alert("Erreur lors de la lecture de l'image. Assurez-vous que votre clé API est valide.");
      setIaMsg("Échec de l'analyse.");
    } finally {
      setIaLoading(false);
    }
  };

  const generateReport = async () => {
    setStep(3);
    setAiLoading(true);
    setAiError(null);
    setAiReport(null);

    const periodeGlobaleLabel = getPeriodeGlobaleLabelLong(periodeGlobale);
    let prompt = "";
    try {
      if (auditMode === "basique") {
        prompt = `Tu es un Ingénieur en Audit Énergétique au Maroc, conforme aux normes en vigueur (Loi 47-09, AMEE, audits selon cahier des charges marocain).

RÈGLES OBLIGATOIRES — NE JAMAIS ENFRANDRES :
1. Tu travailles UNIQUEMENT avec les données fournies ci-dessous. Le champ "Activité" (ex: boulangerie) est un simple libellé pour identifier le site. Tu N'AS PAS LE DROIT de déduire, supposer ou inventer aucun équipement (pas de four, fourneau, réfrigérateur, machine, etc.). Même si l'activité suggère un type de métier, tes recommandations ne doivent JAMAIS mentionner d'équipements non fournis.
2. Tes recommandations portent EXCLUSIVEMENT sur : optimisation de la Puissance Souscrite (ONEE/Régies), facteur de puissance (Cos φ), pénalités (dépassement, énergie réactive), et structure tarifaire. Aucune recommandation sur des appareils ou machines.
3. Utilise le vocabulaire des audits énergétiques au Maroc : PAEE (Plan d'Actions d'Efficacité Énergétique), IPE (Indicateur de Performance Énergétique), AMEE, et références aux tarifs ONEE / régies. Les montants en MAD et les TRI doivent être réalistes et cohérents avec le marché marocain.
4. ATTENTION : Toutes les données fournies (consommation, facture, économies potentielles) sont calculées sur une base ${periodeGlobaleLabel}. Tes recommandations, tes calculs de ROI et les chiffres présentés dans le rapport final DOIVENT impérativement respecter cette même période temporelle (ne change jamais la période de référence).
5. RÈGLE MÉTIER STRICTE : Si le montant des pénalités est supérieur à 0, il s'agit TOUJOURS d'un 'Dépassement de la puissance souscrite' (la puissance appelée a dépassé les kVA souscrits). Le Cos Phi n'a rien à voir avec cette pénalité spécifique. Dans ton analyse et tes recommandations, ne dis jamais que la pénalité est 'atypique' ou 'inconnue'. Recommande explicitement d'analyser les pointes de puissance (appel de charge) pour ajuster l'abonnement de la puissance souscrite.

Données fournies (utilise UNIQUEMENT celles-ci) :
- Libellé du site / Activité : ${activite}
- Surface : ${surface} m²
- Période globale de l'audit (et de la facture) : ${periodeGlobaleLabel}
- Consommation facturée : ${factureKwh} kWh sur cette période
- Montant facturé : ${factureMad} MAD
- Puissance souscrite : ${factures[0]?.puissanceSouscrite || "non renseigné"} kVA
- Cos φ : ${factures[0]?.cosPhi || "non renseigné"}
- Pénalités : ${factures.reduce((s, f) => s + (parseFloat(f.penalites) || 0), 0)} MAD
- Prix du kWh utilisé pour les calculs : ${effectiveTarif.toFixed(2)} MAD`;

        if (periodeGlobale === "Mensuelle") {
          prompt += `
Même s'il s'agit d'un Audit Simple sans liste d'équipements, tu DOIS obligatoirement fournir des recommandations dans la section plan d'actions. Pour cela, analyse les détails de la facture : le Cos Phi (énergie réactive), les pénalités éventuelles, et la Puissance Souscrite par rapport à la consommation. 
RÈGLES :
- S'il y a des anomalies (pénalités, Cos Phi faible, puissance potentiellement surdimensionnée), propose des actions correctives (ex: ajustement de la puissance souscrite, correction du Cos Phi).
- SI ET SEULEMENT SI les paramètres de la facture sont parfaits (Cos Phi excellent, 0 pénalité, puissance cohérente), tu dois quand même générer une recommandation positive indiquant explicitement à l'utilisateur : 'Votre consommation et votre contrat sont parfaitement optimisés sur ce mois, aucune anomalie contractuelle n'a été détectée'.`;
        }
      } else {
        const inventoryStr = equip.map(e => `- ${e.nom} (${e.categorie}) : ${e.puissance} kW, ${e.heures}h/j, ${e.jours}j/m = ${calcE(e)} kWh`).join("\n");
        const facturesStr = factures.map((f, i) => `Mois ${i + 1}: ${f.kwh || 0} kWh, ${f.montant || 0} MAD, P.S: ${f.puissanceSouscrite || "—"}, Cos φ: ${f.cosPhi || "—"}, Pénalités: ${f.penalites || "0"}`).join("\n");
        prompt = `Tu es un Ingénieur en Audit Énergétique au Maroc, conforme aux normes en vigueur (Loi 47-09, AMEE, PAEE, cahier des charges des audits énergétiques au Maroc).

RÈGLES OBLIGATOIRES — NE JAMAIS ENFRANDRES :
1. Tu travailles UNIQUEMENT avec les données fournies ci-dessous. L'inventaire ci-après est EXHAUSTIF : tu ne dois recommander des actions QUE pour les équipements listés. Interdiction totale de mentionner, supposer ou recommander quoi que ce soit pour des équipements non listés (ex: si le client est une boulangerie mais n'a listé que l'éclairage et un PC, ne parle pas de fours ni de chambres froides).
2. Analyse l'écart entre consommation théorique (inventaire) et facture réelle. Tes recommandations doivent être précises, chiffrées en MAD, avec TRI (Temps de Retour sur Investissement) réaliste selon le marché marocain. Référence les bonnes pratiques AMEE/ONEE quand pertinent.
3. Priorise : actions sans investissement (réglages, bonnes pratiques), puis investissements à TRI court (1–3 ans), puis long terme. Chaque recommandation doit être applicable au Maroc (fournisseurs, normes, tarifs ONEE/régies).
4. ATTENTION : Toutes les données fournies (consommation, facture, économies potentielles) sont calculées sur une base ${periodeGlobaleLabel}. Tes recommandations, tes calculs de ROI et les chiffres présentés dans le rapport final DOIVENT impérativement respecter cette même période temporelle (ne change jamais la période de référence).
5. RÈGLE MÉTIER STRICTE : Si le montant des pénalités est supérieur à 0, il s'agit TOUJOURS d'un 'Dépassement de la puissance souscrite' (la puissance appelée a dépassé les kVA souscrits). Le Cos Phi n'a rien à voir avec cette pénalité spécifique. Dans ton analyse et tes recommandations, ne dis jamais que la pénalité est 'atypique' ou 'inconnue'. Recommande explicitement d'analyser les pointes de puissance (appel de charge) pour ajuster l'abonnement de la puissance souscrite.

Données fournies :
- Libellé du site : ${activite}
- Surface : ${surface} m²
- Période globale d'analyse : ${periodeGlobaleLabel}
- Factures détaillées sur la période :
${facturesStr}
- Consommation théorique (inventaire) : ${totalTheo.toFixed(1)} kWh/${getPeriodeGlobaleUnitShort(periodeGlobale)}
- Écart global : ${ecart.toFixed(1)} kWh (${ecartPct.toFixed(1)}%)
- Prix du kWh utilisé : ${effectiveTarif.toFixed(2)} MAD

Inventaire (uniquement ces équipements — ne recommande que pour eux) :
${inventoryStr}`;
      }

      const schema = {
        type: Type.OBJECT,
        properties: {
          observations: { type: Type.STRING },
          risques: { type: Type.ARRAY, items: { type: Type.STRING } },
          potentielEconomie: { type: Type.NUMBER },
          graphData: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                name: { type: Type.STRING },
                mad: { type: Type.NUMBER }
              }
            }
          },
          recommandations: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                priorite: { type: Type.STRING },
                action: { type: Type.STRING },
                description: { type: Type.STRING },
                economieKwh: { type: Type.NUMBER },
                economieMad: { type: Type.NUMBER },
                coutInvestissement: { type: Type.NUMBER }
              },
              required: ["priorite", "action", "description", "economieKwh", "economieMad", "coutInvestissement"]
            }
          }
        }
      };

      console.log("Appel Gemini pour le rapport d'audit...");
      
      // Timeout de sécurité de 60 secondes
      const timeoutPromise = new Promise((_, reject) => 
        setTimeout(() => reject(new Error("Délai d'attente dépassé (60s). L'IA met trop de temps à répondre.")), 60000)
      );

      const rawText = await Promise.race([
        generateAuditReport(prompt, schema),
        timeoutPromise
      ]) as string;

      console.log("Réponse brute reçue de Gemini.");
      
      let result;
      try {
        result = JSON.parse(rawText || "{}");
      } catch (parseErr) {
        console.error("Erreur de parsing JSON :", parseErr, "Texte brut :", rawText);
        throw new Error("La réponse de l'IA n'est pas au format JSON valide.");
      }

      setAiReport(result);
      saveReportToHistory(result);
    } catch (err: any) {
      console.error("Erreur détaillée lors de la génération du rapport :", err);
      const errorMsg = err?.message || "Une erreur inattendue est survenue lors de la génération du rapport.";
      setAiError(errorMsg);
    } finally {
      setAiLoading(false);
    }
  };

  const validateStep1 = (skip = false) => {
    // Si on ne skip pas, on exige les valeurs
    if (!skip) {
      const isComplete = factures.every(f => f.kwh && f.montant);
      if (!isComplete) {
        alert("Saisissez la consommation (kWh) et le montant (MAD) pour tous les mois.");
        return;
      }
    }

    // On passe à l'étape 2 (Appareils) ou on génère le rapport
    auditMode === "basique" ? generateReport() : setStep(2);
  };

  const addEq = () => {
    if (!newEq.nom || !newEq.puissance || !newEq.heures) return

    setEquip(prev => [...prev, { ...newEq, id: nextId, puissance: parseFloat(newEq.puissance), heures: parseFloat(newEq.heures), jours: parseFloat(newEq.jours) }]);
    setNextId(prev => prev + 1);
    setNewEq({ nom: "", categorie: "Éclairage", quantite: "1", puissance: "", heures: "", joursMode: "Personnalisé", jours: "22" });
  };

  // ── Styles (Nouvelle Palette 'Warm & Natural') ──
  const mainBg = "#F4F0E4";
  const cardBg = "#EAE6D7";
  const inputBg = "#DFDACB";
  const primaryText = "#2C3D30";
  const secondaryText = "#526356";
  const borderColor = "#C4C5BA";
  const accentColor = "#D98359"; // Terracotta
  const secondaryBtnColor = "#6B806F"; // Sage
  const buttonTextColor = "#F4F0E4";
  const cardShadow = '0 4px 12px rgba(44, 61, 48, 0.08)';

  const buttonStyle: React.CSSProperties = {
    padding: "12px 20px",
    color: buttonTextColor,
    border: "none",
    borderRadius: 8,
    fontWeight: 'bold',
    cursor: 'pointer',
    fontFamily: "inherit",
    fontSize: 14,
    transition: "all 0.2s ease"
  };

  const inputStyle: React.CSSProperties = {
    background: inputBg,
    border: `1px solid ${borderColor}`,
    borderRadius: 8,
    padding: "10px 14px",
    color: primaryText,
    fontSize: 14,
    fontFamily: "inherit",
    outline: "none",
    width: "100%",
    boxSizing: "border-box",
    transition: "border-color 0.2s, box-shadow 0.2s"
  };
  const labelStyle: React.CSSProperties = {
    fontSize: 11,
    color: secondaryText,
    letterSpacing: "0.05em",
    display: "block",
    marginBottom: 6,
    textTransform: "uppercase",
    fontWeight: 600
  };
  const cardStyle: React.CSSProperties = {
    background: cardBg,
    padding: 25,
    borderRadius: 16,
    border: `1px solid ${borderColor}`,
    boxShadow: cardShadow
  };
  const innerCardStyle: React.CSSProperties = {
    background: inputBg,
    padding: 20,
    borderRadius: 12,
    border: `1px solid ${borderColor}`
  };

  const resetAudit = () => {
    setStep(0); // First page = period + prix kWh (obligatory)
    setAiReport(null);
    setEquip([]);
    setFactures(Array.from({ length: getMonthsFromPeriodeGlobale(periodeGlobale) }, () => ({
      mois: "", kwh: "", montant: "", puissanceSouscrite: "", cosPhi: "", penalites: ""
    })));
    setPeriodeGlobale("Mensuelle");
    setPrixKwh("");
    setSelectedImages([]);
    setImgPreviews([]);
    setIaMsg("");
    setCurrentView('audit-form');
  };

  const renderSidebar = () => (
    <motion.nav
      className="no-print"
      aria-label="Navigation principale"
      initial={false}
      animate={{ width: isSidebarOpen ? 280 : 80 }}
      style={{
        background: cardBg,
        color: primaryText,
        height: "100vh",
        position: "fixed",
        left: 0,
        top: 0,
        display: "flex",
        flexDirection: "column",
        zIndex: 100,
        overflow: "hidden",
        borderRight: `1px solid ${borderColor}`
      }}
    >
      <div style={{ padding: "20px", display: "flex", alignItems: "center", justifyContent: isSidebarOpen ? "space-between" : "center", borderBottom: `1px solid ${borderColor}` }}>
        {isSidebarOpen && <span style={{ fontWeight: "bold", fontSize: 18, letterSpacing: 1, color: primaryText }}>AUDIT PRO</span>}
        <button onClick={() => setIsSidebarOpen(!isSidebarOpen)} style={{ background: "none", border: "none", color: primaryText, cursor: "pointer" }}>
          {isSidebarOpen ? <ChevronLeft size={20} /> : <ChevronRight size={20} />}
        </button>
      </div>

      <div style={{ padding: "20px", flex: 1, overflowY: "auto" }}>
        <button
          onClick={() => { setCurrentView('audit-selection'); setStep(0); }}
          style={{
            width: "100%",
            padding: "12px",
            background: accentColor,
            color: buttonTextColor,
            border: "none",
            borderRadius: 8,
            display: "flex",
            alignItems: "center",
            gap: 10,
            cursor: "pointer",
            marginBottom: 30,
            justifyContent: isSidebarOpen ? "flex-start" : "center",
            fontWeight: "bold"
          }}
        >
          <PlusCircle size={20} />
          {isSidebarOpen && <span>Nouvel Audit</span>}
        </button>

        <div style={{ marginBottom: 20 }}>
          {isSidebarOpen && <p style={{ fontSize: 10, color: secondaryText, opacity: 0.7, marginBottom: 15, textTransform: "uppercase", letterSpacing: 1 }}>Menu</p>}
          <div
            onClick={() => setCurrentView('landing')}
            style={{ display: "flex", alignItems: "center", gap: 15, padding: "10px", borderRadius: 8, cursor: "pointer", background: currentView === 'landing' ? "rgba(44, 61, 48, 0.1)" : "transparent", marginBottom: 5 }}
          >
            <Home size={18} />
            {isSidebarOpen && <span>Accueil</span>}
          </div>
          <div
            onClick={() => setCurrentView('history-view')}
            style={{ display: "flex", alignItems: "center", gap: 15, padding: "10px", borderRadius: 8, cursor: "pointer", background: currentView === 'history-view' ? "rgba(44, 61, 48, 0.1)" : "transparent" }}
          >
            <History size={18} />
            {isSidebarOpen && <span>Historique</span>}
          </div>
        </div>

        {isSidebarOpen && history.length > 0 && (
          <div style={{ marginTop: 30 }}>
            <p style={{ fontSize: 10, color: secondaryText, opacity: 0.7, marginBottom: 15, textTransform: "uppercase", letterSpacing: 1 }}>Audits Récents</p>
            {history.slice(0, 5).map((item) => (
              <div
                key={item.id}
                onClick={() => { setSelectedHistoryItem(item); setCurrentView('history-view'); }}
                style={{
                  padding: "10px",
                  borderRadius: 8,
                  cursor: "pointer",
                  fontSize: 13,
                  marginBottom: 5,
                  background: "rgba(44, 61, 48, 0.05)",
                  border: `1px solid ${borderColor}`,
                  display: "flex",
                  justifyContent: "space-between",
                  alignItems: "center",
                  position: 'relative'
                }}
                onMouseEnter={(e) => {
                  const btn = e.currentTarget.querySelector('.sidebar-kebab-btn') as HTMLElement;
                  if (btn) btn.style.opacity = '1';
                }}
                onMouseLeave={(e) => {
                  const btn = e.currentTarget.querySelector('.sidebar-kebab-btn') as HTMLElement;
                  if (btn && openDropdownId !== item.id) btn.style.opacity = '0';
                }}
              >
                <div style={{ flex: 1, overflow: "hidden" }}>
                  <div style={{ fontWeight: "bold", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis", color: primaryText }}>{item.title}</div>
                  <div style={{ fontSize: 11, color: secondaryText }}>{item.date}</div>
                </div>

                <div style={{ position: 'relative' }}>
                  <button
                    className="sidebar-kebab-btn"
                    onClick={(e) => {
                      e.stopPropagation();
                      e.preventDefault();
                      setOpenDropdownId(openDropdownId === item.id ? null : item.id);
                    }}
                    style={{
                      background: "none",
                      border: "none",
                      color: primaryText,
                      cursor: "pointer",
                      padding: "4px",
                      display: "flex",
                      alignItems: "center",
                      justifyContent: "center",
                      borderRadius: "50%",
                      transition: "all 0.2s",
                      opacity: openDropdownId === item.id ? 1 : 0
                    }}
                    onMouseOver={(e) => e.currentTarget.style.background = inputBg}
                    onMouseOut={(e) => e.currentTarget.style.background = 'none'}
                  >
                    <MoreVertical size={16} />
                  </button>

                  {openDropdownId === item.id && (
                    <div
                      style={{
                        position: 'absolute',
                        top: '100%',
                        right: 0,
                        background: cardBg,
                        border: `1px solid ${borderColor}`,
                        borderRadius: 8,
                        boxShadow: cardShadow,
                        zIndex: 150,
                        minWidth: 120,
                        overflow: 'hidden'
                      }}
                      onClick={(e) => e.stopPropagation()}
                    >
                      <button
                        onClick={(e) => { e.stopPropagation(); renameReport(item.id); setOpenDropdownId(null); }}
                        style={{ width: '100%', padding: '8px 12px', textAlign: 'left', background: 'none', border: 'none', cursor: 'pointer', fontSize: 12, color: primaryText, borderBottom: `1px solid ${borderColor}` }}
                        onMouseOver={(e) => e.currentTarget.style.background = inputBg}
                        onMouseOut={(e) => e.currentTarget.style.background = 'none'}
                      >
                        Renommer
                      </button>
                      <button
                        onClick={(e) => { e.stopPropagation(); handleDelete(e, item.id); setOpenDropdownId(null); }}
                        style={{ width: '100%', padding: '8px 12px', textAlign: 'left', background: 'none', border: 'none', cursor: 'pointer', fontSize: 12, color: '#e74c3c' }}
                        onMouseOver={(e) => e.currentTarget.style.background = inputBg}
                        onMouseOut={(e) => e.currentTarget.style.background = 'none'}
                      >
                        Supprimer
                      </button>
                    </div>
                  )}
                </div>
              </div>
            ))}
          </div>
        )}
      </div>

      <div style={{ padding: "20px", borderTop: `1px solid ${borderColor}` }}>
        <p style={{ fontSize: 10, color: secondaryText, textAlign: "center", opacity: 0.5 }}>© {new Date().getFullYear()} Audit Pro — Audit énergétique professionnel</p>
      </div>
    </motion.nav>
  );

  const renderLanding = () => (
    <div style={{ maxWidth: 1000, margin: "0 auto", padding: "40px 20px" }}>
      <motion.div initial={{ opacity: 0, y: 20 }} animate={{ opacity: 1, y: 0 }}>
        <div style={{ textAlign: "center", marginBottom: 60 }}>
          <h1 style={{ fontSize: 48, fontWeight: "bold", color: primaryText, marginBottom: 20 }}>Optimisez votre Énergie</h1>
          <p style={{ fontSize: 20, color: secondaryText, maxWidth: 700, margin: "0 auto", lineHeight: 1.6 }}>
            Une solution d'audit énergétique intelligente pour les entreprises marocaines. Réduisez vos factures ONEE/Régies grâce à l'IA.
          </p>

          {/* Vidéo de démonstration */}
          <div style={{ marginTop: 40, textAlign: "center" }}>
            <p style={{ fontSize: 16, color: secondaryText, marginBottom: 15, fontWeight: "500" }}>
              Découvrez comment réaliser un audit complet en 2 minutes
            </p>
            <div style={{ 
              maxWidth: "800px", 
              margin: "0 auto", 
              borderRadius: 16, 
              overflow: "hidden", 
              boxShadow: "0 20px 40px rgba(44, 61, 48, 0.15)",
              border: `1px solid ${borderColor}`,
              aspectRatio: "16/9",
              width: "100%"
            }}>
              <iframe 
                src="https://www.youtube.com/embed/ZRh5X4_6nS4?rel=0" 
                title="Démonstration Smart Audit" 
                frameBorder="0" 
                allow="accelerometer; autoplay; clipboard-write; encrypted-media; gyroscope; picture-in-picture" 
                allowFullScreen
                style={{ width: "100%", height: "100%", border: "none" }}
              >
              </iframe>
            </div>
          </div>

          <button
            onClick={() => setCurrentView('audit-selection')}
            style={{ marginTop: 40, padding: "15px 40px", background: accentColor, color: buttonTextColor, border: "none", borderRadius: 12, fontSize: 18, fontWeight: "bold", cursor: "pointer", boxShadow: "0 10px 20px rgba(217, 131, 89, 0.2)" }}
          >
            Commencer un audit
          </button>
        </div>

        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(300px, 1fr))", gap: 30, marginBottom: 60 }}>
          <div style={cardStyle}>
            <div style={{ width: 50, height: 50, background: accentColor, borderRadius: 12, display: "flex", alignItems: "center", justifyContent: "center", color: buttonTextColor, marginBottom: 20 }}>
              <Zap size={24} />
            </div>
            <h3 style={{ fontSize: 20, fontWeight: "bold", marginBottom: 10, color: primaryText }}>Analyse Intelligente</h3>
            <p style={{ color: secondaryText, fontSize: 14, lineHeight: 1.5 }}>Scan automatique de vos factures et détection instantanée des anomalies tarifaires et pénalités.</p>
          </div>
          <div style={cardStyle}>
            <div style={{ width: 50, height: 50, background: secondaryBtnColor, borderRadius: 12, display: "flex", alignItems: "center", justifyContent: "center", color: buttonTextColor, marginBottom: 20 }}>
              <FileText size={24} />
            </div>
            <h3 style={{ fontSize: 20, fontWeight: "bold", marginBottom: 10, color: primaryText }}>Rapport Expert</h3>
            <p style={{ color: secondaryText, fontSize: 14, lineHeight: 1.5 }}>Génération de rapports conformes aux standards ISO 50002 avec calcul de TRI pour chaque action.</p>
          </div>
          <div style={cardStyle}>
            <div style={{ width: 50, height: 50, background: "#D98359", borderRadius: 12, display: "flex", alignItems: "center", justifyContent: "center", color: buttonTextColor, marginBottom: 20 }}>
              <History size={24} />
            </div>
            <h3 style={{ fontSize: 20, fontWeight: "bold", marginBottom: 10, color: primaryText }}>Suivi Historique</h3>
            <p style={{ color: secondaryText, fontSize: 14, lineHeight: 1.5 }}>Conservez tous vos audits en un seul endroit pour suivre l'évolution de votre performance énergétique.</p>
          </div>
        </div>

        <div style={{ ...cardStyle, background: primaryText, color: buttonTextColor, textAlign: "center", padding: "60px" }}>
          <h2 style={{ fontSize: 32, marginBottom: 20, color: buttonTextColor }}>Prêt à réduire vos coûts ?</h2>
          <p style={{ opacity: 0.8, marginBottom: 40, maxWidth: 600, margin: "0 auto 40px", color: buttonTextColor }}>Rejoignez les entreprises qui utilisent Audit Pro pour maîtriser leur consommation d'énergie.</p>
          <button
            onClick={() => setCurrentView('audit-selection')}
            style={{ padding: "12px 30px", background: buttonTextColor, color: primaryText, border: "none", borderRadius: 8, fontWeight: "bold", cursor: "pointer" }}
          >
            Démarrer maintenant
          </button>
        </div>
      </motion.div>

      {/* Footer Professionnel */}
      <footer style={{ 
        marginTop: "80px", 
        padding: "40px 0", 
        borderTop: `1px solid ${borderColor}`,
        textAlign: "center",
        color: "#6b7280",
        fontSize: "14px"
      }}>
        <div style={{ marginBottom: "20px" }}>
          <p style={{ fontWeight: "600", marginBottom: "15px", color: primaryText }}>Conçu et développé par :</p>
          <div style={{ 
            display: "flex", 
            flexWrap: "wrap", 
            justifyContent: "center", 
            gap: "15px",
            alignItems: "center",
            lineHeight: "1.6"
          }}>
            <span style={{ whiteSpace: "nowrap" }}>Hatim Miloudi</span>
            <span style={{ opacity: 0.4 }}>•</span>
            <span style={{ whiteSpace: "nowrap" }}>Yahya Chafii</span>
            <span style={{ opacity: 0.4 }}>•</span>
            <span style={{ whiteSpace: "nowrap" }}>ElMahdi Akarkaou</span>
            <span style={{ opacity: 0.4 }}>•</span>
            <span style={{ whiteSpace: "nowrap" }}>Fatima zahra mouzoun</span>
            <span style={{ opacity: 0.4 }}>•</span>
            <span style={{ whiteSpace: "nowrap" }}>Lamyaa kassid</span>
          </div>
        </div>
        <p style={{ opacity: 0.7, marginTop: "20px" }}>© 2026 Smart Audit. Tous droits réservés.</p>
      </footer>
    </div>
  );

  const renderAuditSelection = () => (
    <div style={{ maxWidth: 900, margin: "0 auto", padding: "60px 20px" }}>
      <h2 style={{ fontSize: 32, fontWeight: "bold", textAlign: "center", marginBottom: 50, color: primaryText }}>Choisissez votre type d'audit</h2>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(350px, 1fr))", gap: 30 }}>
        <motion.div
          whileHover={{ y: -10 }}
          style={{ ...cardStyle, cursor: "pointer", border: `2px solid transparent`, transition: "all 0.3s" }}
          onClick={() => { setAuditMode("basique"); resetAudit(); }}
        >
          <div>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 20 }}>
              <div style={{ padding: "8px 12px", background: inputBg, borderRadius: 6, fontSize: 10, fontWeight: "bold", color: primaryText }}>RAPIDE</div>
              <FileText size={20} color={primaryText} />
            </div>
            <h3 style={{ fontSize: 24, fontWeight: "bold", marginBottom: 15, color: primaryText }}>Audit Simple</h3>
            <p style={{ color: secondaryText, fontSize: 15, lineHeight: 1.6, marginBottom: 30 }}>
              Analyse rapide basée uniquement sur vos factures pour identifier les gains immédiats sans inventaire matériel.
            </p>
            <div style={{ display: "flex", alignItems: "center", gap: 10, fontWeight: "bold", color: accentColor }}>
              Démarrer l'audit <ArrowRight size={18} />
            </div>
          </div>
        </motion.div>

        <motion.div
          whileHover={{ y: -10 }}
          style={{ ...cardStyle, cursor: "pointer", border: `2px solid ${accentColor}`, transition: "all 0.3s" }}
          onClick={() => { setAuditMode("detaille"); resetAudit(); }}
        >
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 20 }}>
            <div style={{ padding: "8px 12px", background: inputBg, color: accentColor, borderRadius: 6, fontSize: 10, fontWeight: "bold" }}>RECOMMANDÉ</div>
            <Zap size={20} color={accentColor} />
          </div>
          <h3 style={{ fontSize: 24, fontWeight: "bold", marginBottom: 15, color: primaryText }}>Audit Détaillé</h3>
          <p style={{ color: secondaryText, fontSize: 15, lineHeight: 1.6, marginBottom: 30 }}>
            Audit complet incluant l'inventaire de vos équipements, calcul des IPE et plan d'actions chiffré avec TRI.
          </p>
          <div style={{ display: "flex", alignItems: "center", gap: 10, fontWeight: "bold", color: accentColor }}>
            Démarrer l'audit <ArrowRight size={18} />
          </div>
        </motion.div>
      </div>
    </div>
  );
  const handleInvoiceExcelUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      const bstr = evt.target.result;
      const wb = XLSX.read(bstr, { type: 'binary' });
      const wsname = wb.SheetNames[0];
      const ws = wb.Sheets[wsname];
      const rawData: any[][] = XLSX.utils.sheet_to_json(ws, { header: 1, blankrows: false });

      if (rawData.length > 0) {
        // Heuristique pour trouver l'en-tête : ligne contenant 'mois' ou 'conso' ou 'kwh'
        let headerRowIndex = -1;
        const potentialHeaderRow = rawData.find((row, index) => {
          const rowText = row.map(cell => cell?.toString().toLowerCase() || "").join(' ');
          return rowText.includes('mois') || rowText.includes('période') || rowText.includes('conso') || rowText.includes('kwh');
        });

        if (potentialHeaderRow) {
          headerRowIndex = rawData.indexOf(potentialHeaderRow);
          const headers = potentialHeaderRow.map((cell: any) => cell?.toString().trim() || "");
          setInvoiceExcelHeaders(headers);

          const tableData = rawData.slice(headerRowIndex + 1);
          const finalRawData = tableData.map(row => {
            const obj: any = {};
            headers.forEach((header, i) => {
              if (row[i] !== undefined) obj[header] = row[i];
            });
            return obj;
          });

          if (finalRawData.length > 0) {
            setRawInvoiceExcelData(finalRawData);
            setInvoiceColumnMap({ mois: "", kwh: "", puissanceSouscrite: "", montant: "", penalites: "", cosPhi: "" });
            setShowInvoiceImportModal(true);
          } else {
            alert("Aucune donnée trouvée sous les en-têtes.");
          }
        } else {
          alert("Impossible de trouver les en-têtes dans le fichier Excel.");
        }
      } else {
        alert("Le fichier Excel est vide.");
      }
    };
    reader.readAsBinaryString(file);
    e.target.value = "";
  };

  const confirmInvoiceSmartImport = () => {
    const limit = getMonthsFromPeriodeGlobale(periodeGlobale);
    
    const importedFactures = rawInvoiceExcelData.slice(0, limit).map(row => {
      return {
        mois: invoiceColumnMap.mois ? String(row[invoiceColumnMap.mois] || "") : "",
        kwh: invoiceColumnMap.kwh ? String(row[invoiceColumnMap.kwh] || "") : "",
        puissanceSouscrite: invoiceColumnMap.puissanceSouscrite ? String(row[invoiceColumnMap.puissanceSouscrite] || "") : "",
        montant: invoiceColumnMap.montant ? String(row[invoiceColumnMap.montant] || "") : "",
        penalites: invoiceColumnMap.penalites ? String(row[invoiceColumnMap.penalites] || "") : "",
        cosPhi: invoiceColumnMap.cosPhi ? String(row[invoiceColumnMap.cosPhi] || "") : ""
      };
    });

    // Compléter à 'limit' si besoin
    const finalFactures = Array.from({ length: limit }, (_, i) => importedFactures[i] || {
      mois: "", kwh: "", montant: "", puissanceSouscrite: "", cosPhi: "", penalites: ""
    });

    setFactures(finalFactures);
    setShowInvoiceImportModal(false);
    setIaMsg(`Données Excel (${finalFactures.length} ligne(s)) importées avec succès.`);
  };

  const loadSheetData = (wb: XLSX.WorkBook, sheetName: string) => {
    const ws = wb.Sheets[sheetName];
    if (!ws) return;

    const rawData: any[][] = XLSX.utils.sheet_to_json(ws, { header: 1, blankrows: false });

    if (rawData.length > 0) {
      let headerRowIndex = -1;
      const potentialHeaderRow = rawData.find((row, index) => {
        const rowText = row.map(cell => cell?.toString().toLowerCase() || "").join(' ');
        const hasNom = rowText.includes('nom') || rowText.includes('appareil');
        const hasPuissance = rowText.includes('puissance') || rowText.includes('kw');
        const hasHeures = rowText.includes('heures') || rowText.includes('h/j');

        if (hasNom && hasPuissance && hasHeures) {
          headerRowIndex = index;
          return true;
        }
        return false;
      });

      if (headerRowIndex !== -1 && potentialHeaderRow) {
        const headers = potentialHeaderRow.map((cell: any) => cell?.toString().trim() || "");
        setExcelHeaders(headers);

        const tableData = rawData.slice(headerRowIndex + 1);
        const finalRawData = tableData.map(row => {
          const obj: any = {};
          headers.forEach((header, i) => {
            if (row[i] !== undefined) {
              obj[header] = row[i];
            }
          });
          return obj;
        });

        if (finalRawData.length > 0) {
          setRawExcelData(finalRawData);
          setColumnMap({ nom: "", categorie: "", quantite: "", puissance: "", heures: "", joursMode: "", jours: "" });
        } else {
          setRawExcelData([]);
          alert("Aucune donnée de tableau n'a été trouvée sous les en-têtes sur cette feuille.");
        }
      } else {
        setExcelHeaders([]);
        setRawExcelData([]);
        alert("Impossible de trouver un tableau de données avec les en-têtes 'Nom', 'Puissance' et 'Heures' sur cette feuille.");
      }
    } else {
      setExcelHeaders([]);
      setRawExcelData([]);
      alert("Cette feuille est vide.");
    }
  };

  const handleSheetChange = (sheetName: string) => {
    if (!workbook) return;
    setSelectedSheet(sheetName);
    loadSheetData(workbook, sheetName);
  };

  const handleExcelUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      const bstr = evt.target.result;
      const wb = XLSX.read(bstr, { type: 'binary' });
      setWorkbook(wb);
      const firstSheet = wb.SheetNames[0];
      setSelectedSheet(firstSheet);
      
      loadSheetData(wb, firstSheet);
      
      // Par défaut, aligner la période d'import sur la période globale de l'audit
      setImportedPeriodChoice(
        periodeGlobale === "Trimestrielle" ? "Trimestre" : periodeGlobale === "Annuelle" ? "Année" : "Mois"
      );
      setShowImportModal(true);
    };
    reader.readAsBinaryString(file);
    e.target.value = null;
  };
  const renderHistory = () => (
    <div style={{ maxWidth: 1000, margin: "0 auto", padding: "40px 20px" }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 40 }}>
        <h2 style={{ fontSize: 28, fontWeight: "bold", color: primaryText }}>Historique des Audits</h2>
        <button
          onClick={() => setCurrentView('audit-selection')}
          style={{ padding: "10px 20px", background: accentColor, color: buttonTextColor, border: "none", borderRadius: 8, fontWeight: "bold", cursor: "pointer", display: "flex", alignItems: "center", gap: 8 }}
        >
          <PlusCircle size={18} /> Nouvel Audit
        </button>
      </div>

      {selectedHistoryItem ? (
        <motion.div initial={{ opacity: 0 }} animate={{ opacity: 1 }}>
          <button
            onClick={() => setSelectedHistoryItem(null)}
            className="no-print"
            style={{ marginBottom: 20, display: "flex", alignItems: "center", gap: 5, background: "none", border: "none", color: accentColor, cursor: "pointer", fontWeight: "bold" }}
          >
            <ChevronLeft size={18} /> Retour à la liste
          </button>

          <div style={cardStyle} className="card-to-print">
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 30 }}>
              <div>
                <h3 style={{ fontSize: 24, fontWeight: "bold", color: primaryText }}>{selectedHistoryItem.title}</h3>
                <p style={{ color: secondaryText }}>Réalisé le {selectedHistoryItem.date}</p>
              </div>
              <div style={{ display: "flex", gap: 10 }}>
                <button onClick={() => window.print()} className="no-print" style={{ padding: "10px 20px", background: accentColor, color: buttonTextColor, border: "none", borderRadius: 8, cursor: "pointer", display: "flex", alignItems: "center", gap: 8 }}>
                  <Printer size={18} /> Imprimer
                </button>
              </div>
            </div>

            <div style={{ ...innerCardStyle, marginBottom: 25 }}>
              <p style={{ fontSize: 12, color: secondaryText, marginBottom: 12, fontWeight: "bold" }}>SYNTHÈSE DU RAPPORT</p>
              <p style={{ color: primaryText, lineHeight: "1.7", whiteSpace: "pre-wrap" }}>{selectedHistoryItem.report.observations}</p>
            </div>

            {(() => {
              const histEquip = selectedHistoryItem.equip || [];
              const histPeriod =
                (selectedHistoryItem.periodeGlobale === "Trimestrielle"
                  ? "Trimestre"
                  : selectedHistoryItem.periodeGlobale === "Annuelle"
                  ? "Année"
                  : selectedHistoryItem.periodeGlobale === "Mensuelle"
                  ? "Mois"
                  : selectedHistoryItem.periodeAudit) || "Mois";
              const chartEquipData = histEquip.map((e: any) => ({
                name: e.nom.length > 22 ? e.nom.slice(0, 20) + "…" : e.nom,
                fullName: e.nom,
                consommation: Math.round(calcEWithPeriod(e, histPeriod) * 100) / 100,
                categorie: e.categorie
              })).filter((d: any) => d.consommation > 0);
              const monthlyData = (selectedHistoryItem.factures || []).map((f: any, i: number) => ({
                month: f.mois || `Mois ${i + 1}`,
                kwh: Math.round((parseFloat(f.kwh) || 0) * 100) / 100
              })).filter((d: any) => d.kwh > 0);

              const cosPhiData = (selectedHistoryItem.factures || []).map((f: any, i: number) => ({
                month: f.mois || `Mois ${i + 1}`,
                cosPhi: parseFloat(f.cosPhi) || null
              })).filter((d: any) => d.cosPhi !== null);

              return (
                <>
                  {chartEquipData.length > 0 && (
                    <>
                      <p style={{ fontSize: 12, color: secondaryText, marginBottom: 10, fontWeight: "bold" }}>CONSOMMATION PAR APPAREIL (kWh{histPeriod === "Année" ? "/an" : histPeriod === "Trimestre" ? "/trim." : "/mois"})</p>
                      <div style={{ width: "100%", height: Math.max(280, chartEquipData.length * 36), background: inputBg, padding: 20, borderRadius: 12, marginBottom: 25, border: `1px solid ${borderColor}` }}>
                        <ResponsiveContainer width="100%" height="100%">
                          <BarChart data={chartEquipData} layout="vertical" margin={{ left: 8, right: 20 }}>
                            <CartesianGrid stroke={borderColor} horizontal={false} />
                            <XAxis type="number" stroke={secondaryText} fontSize={11} unit=" kWh" />
                            <YAxis type="category" dataKey="name" width={140} stroke={secondaryText} fontSize={11} tick={{ fill: primaryText }} />
                            <Tooltip cursor={{ fill: mainBg }} contentStyle={{ background: inputBg, border: `1px solid ${borderColor}`, borderRadius: 8, color: primaryText }} formatter={(val: number) => [val.toFixed(2) + " kWh", "Consommation"]} labelFormatter={(_: string, payload: any[]) => payload[0]?.payload?.fullName || ""} />
                            <Bar dataKey="consommation" radius={[0, 4, 4, 0]} barSize={24}>
                              {chartEquipData.map((entry: any, i: number) => (
                                <Cell key={i} fill={CAT_COLORS[entry.categorie] || accentColor} />
                              ))}
                            </Bar>
                          </BarChart>
                        </ResponsiveContainer>
                      </div>
                    </>
                  )}
                  {monthlyData.length > 1 && (
                    <>
                      <p style={{ fontSize: 12, color: secondaryText, marginBottom: 10, fontWeight: "bold" }}>ÉVOLUTION DE LA CONSOMMATION (kWh mensuel équivalent)</p>
                      <div style={{ width: "100%", height: 280, background: inputBg, padding: 20, borderRadius: 12, marginBottom: 25, border: `1px solid ${borderColor}` }}>
                        <ResponsiveContainer width="100%" height="100%">
                          <LineChart data={monthlyData} margin={{ top: 5, right: 20, left: 0, bottom: 5 }}>
                            <CartesianGrid stroke={borderColor} vertical={false} />
                            <XAxis dataKey="month" stroke={secondaryText} fontSize={11} tick={{ fill: primaryText }} />
                            <YAxis stroke={secondaryText} fontSize={11} unit=" kWh" tick={{ fill: primaryText }} />
                            <Tooltip cursor={{ stroke: borderColor }} contentStyle={{ background: inputBg, border: `1px solid ${borderColor}`, borderRadius: 8, color: primaryText }} formatter={(val: number) => [val.toFixed(2) + " kWh", "Consommation"]} />
                            <Line type="monotone" dataKey="kwh" stroke={accentColor} strokeWidth={2} dot={{ fill: accentColor, r: 4 }} name="kWh" />
                          </LineChart>
                        </ResponsiveContainer>
                      </div>
                    </>
                  )}
                  {cosPhiData.length > 1 && (
                    <>
                      <p style={{ fontSize: 12, color: secondaryText, marginBottom: 10, fontWeight: "bold" }}>ÉVOLUTION DU COS PHI</p>
                      <div style={{ width: "100%", height: 280, background: inputBg, padding: 20, borderRadius: 12, marginBottom: 25, border: `1px solid ${borderColor}` }}>
                        <ResponsiveContainer width="100%" height="100%">
                          <LineChart data={cosPhiData} margin={{ top: 5, right: 20, left: 0, bottom: 5 }}>
                            <CartesianGrid stroke={borderColor} vertical={false} />
                            <XAxis dataKey="month" stroke={secondaryText} fontSize={11} tick={{ fill: primaryText }} />
                            <YAxis stroke={secondaryText} fontSize={11} domain={[0, 1.1]} tick={{ fill: primaryText }} />
                            <Tooltip cursor={{ stroke: borderColor }} contentStyle={{ background: inputBg, border: `1px solid ${borderColor}`, borderRadius: 8, color: primaryText }} />
                            <ReferenceLine y={0.8} stroke="red" strokeDasharray="3 3" label={{ position: 'right', value: 'Seuil 0.80', fill: 'red', fontSize: 10 }} />
                            <Line type="monotone" dataKey="cosPhi" stroke="#8e44ad" strokeWidth={2} dot={{ fill: "#8e44ad", r: 4 }} name="Cos Phi" />
                          </LineChart>
                        </ResponsiveContainer>
                      </div>
                    </>
                  )}
                </>
              );
            })()}

            <div style={{ marginBottom: 30 }}>
              <p style={{ fontSize: 12, color: secondaryText, marginBottom: 15, fontWeight: "bold" }}>RECOMMANDATIONS</p>
              {selectedHistoryItem.report.recommandations?.map((rec: any, i: number) => {
                const economieMadAn = Number(rec.economieMad) || 0;
                const invest = Number(rec.coutInvestissement) || 0;
                const triAnnees = economieMadAn > 0 && invest >= 0 ? invest / economieMadAn : null;
                return (
                  <div key={i} style={{ background: inputBg, padding: 20, borderRadius: 12, border: `1px solid ${PRIORITY_COLOR[rec.priorite] || borderColor}`, marginBottom: 15 }}>
                    <p style={{ fontSize: 12, color: PRIORITY_COLOR[rec.priorite] || primaryText, fontWeight: "bold", marginBottom: 8 }}>{rec.priorite.toUpperCase()}</p>
                    <p style={{ fontSize: 17, fontWeight: "bold", color: primaryText, marginBottom: 10 }}>{rec.action}</p>
                    <p style={{ fontSize: 14, color: secondaryText, marginBottom: 15 }}>{rec.description}</p>
                    <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 15 }}>
                      <div><p style={{ fontSize: 10, color: secondaryText }}>Économie kWh/an</p><p style={{ fontSize: 14, fontWeight: "bold", color: "#27ae60" }}>{fmt(rec.economieKwh, 2)}</p></div>
                      <div><p style={{ fontSize: 10, color: secondaryText }}>Économie MAD/an</p><p style={{ fontSize: 14, fontWeight: "bold", color: "#27ae60" }}>{fmt(rec.economieMad, 2)}</p></div>
                      <div><p style={{ fontSize: 10, color: secondaryText }}>Invest. (MAD)</p><p style={{ fontSize: 14, fontWeight: "bold", color: "#f39c12" }}>{fmt(rec.coutInvestissement, 2)}</p></div>
                      <div><p style={{ fontSize: 10, color: secondaryText }}>Retour inv. (TRI)</p><p style={{ fontSize: 14, fontWeight: "bold", color: primaryText }}>{triAnnees != null ? (triAnnees >= 100 ? ">99 an" : triAnnees < 0.1 ? "<0,1 an" : fmt(triAnnees, 2) + " an(s)") : "—"}</p></div>
                    </div>
                  </div>
                );
              })}
            </div>

            <div style={{ marginBottom: 30 }}>
              <p style={{ fontSize: 12, color: secondaryText, marginBottom: 15, fontWeight: "bold" }}>BILAN COMPARATIF AVANT / APRÈS</p>
              <div style={{ width: "100%", height: 300, background: inputBg, padding: 20, borderRadius: 12, border: `1px solid ${borderColor}` }}>
                {(() => {
                  const histFactureMad = selectedHistoryItem.actualTotal ?? (selectedHistoryItem.factures || []).reduce((sum: number, f: any) => sum + (parseFloat(f.montant) || 0), 0);
                  const histTotalSavingsMad = selectedHistoryItem.totalSavings ?? (selectedHistoryItem.report.recommandations?.reduce((s: number, r: any) => s + (Number(r.economieMad) || 0), 0) || 0);
                  const histReductionPct = selectedHistoryItem.reductionPct ?? (histFactureMad > 0 ? (histTotalSavingsMad / histFactureMad) * 100 : 0);
                  
                  return (
                    <>
                      <ResponsiveContainer width="100%" height="100%">
                        <BarChart
                          data={[{
                            name: "Coût",
                            actuelle: Math.round(histFactureMad * 100) / 100,
                            optimisee: Math.round(Math.max(0, histFactureMad - histTotalSavingsMad) * 100) / 100
                          }]}
                          margin={{ top: 20, right: 30, left: 20, bottom: 5 }}
                        >
                          <CartesianGrid stroke={borderColor} vertical={false} />
                          <XAxis dataKey="name" hide />
                          <YAxis stroke={secondaryText} fontSize={11} unit=" MAD" />
                          <Tooltip cursor={{ fill: mainBg }} contentStyle={{ background: inputBg, border: `1px solid ${borderColor}`, borderRadius: 8, color: primaryText }} formatter={(val: number) => [val.toFixed(2) + " MAD", "Montant"]} />
                          <Legend />
                          <Bar dataKey="actuelle" name="Coût Total Actuel" fill="#e67e22" radius={[4, 4, 0, 0]} barSize={60} />
                          <Bar dataKey="optimisee" name="Coût Total Optimisé" fill="#27ae60" radius={[4, 4, 0, 0]} barSize={60} />
                        </BarChart>
                      </ResponsiveContainer>
                      <div style={{ marginTop: 20, textAlign: "center" }}>
                        <p style={{ fontSize: 24, fontWeight: "bold", color: "#27ae60" }}>
                          Réduction potentielle de la facture : {histReductionPct.toFixed(2)} %
                        </p>
                      </div>
                    </>
                  );
                })()}
              </div>
            </div>
          </div>
        </motion.div>
      ) : (
        <div style={{ display: "grid", gap: 15 }}>
          {history.length === 0 ? (
            <div style={{ textAlign: "center", padding: "100px", background: cardBg, borderRadius: 16 }}>
              <History size={48} style={{ opacity: 0.2, marginBottom: 20, color: primaryText }} />
              <p style={{ color: secondaryText }}>Aucun audit enregistré pour le moment.</p>
            </div>
          ) : (
            history.map((item) => (
              <motion.div
                key={item.id}
                whileHover={{ x: 10 }}
                onClick={() => setSelectedHistoryItem(item)}
                style={{ ...cardStyle, cursor: "pointer", display: "flex", justifyContent: "space-between", alignItems: "center", padding: "20px 30px" }}
              >
                <div style={{ display: "flex", alignItems: "center", gap: 20 }}>
                  <div style={{ width: 40, height: 40, background: inputBg, borderRadius: 8, display: "flex", alignItems: "center", justifyContent: "center", color: accentColor }}>
                    <FileText size={20} />
                  </div>
                  <div>
                    <h4 style={{ fontWeight: "bold", fontSize: 16, color: primaryText }}>{item.title}</h4>
                    <p style={{ fontSize: 12, color: secondaryText }}>{item.date} • {item.mode === 'detaille' ? 'Audit Détaillé' : 'Audit Simple'}</p>
                  </div>
                </div>
                <div style={{ display: "flex", alignItems: "center", gap: 15 }}>
                  <ChevronRight size={20} style={{ opacity: 0.3, color: primaryText }} />
                </div>
              </motion.div>
            ))
          )}
        </div>
      )}
    </div>
  );

  return (
    <div style={{ background: mainBg, color: primaryText, minHeight: "100vh", fontFamily: "inherit" }}>
      {renderSidebar()}

      <main 
        className="print-container"
        style={{
          marginLeft: isSidebarOpen ? 280 : 80,
          transition: "margin-left 0.3s ease",
          padding: "20px",
          minHeight: "100vh",
          background: mainBg
        }}
      >
        <AnimatePresence mode="wait">
          {currentView === 'landing' && (
            <motion.div key="landing" initial={{ opacity: 0 }} animate={{ opacity: 1 }} exit={{ opacity: 0 }}>
              {renderLanding()}
            </motion.div>
          )}

          {currentView === 'audit-selection' && (
            <motion.div key="selection" initial={{ opacity: 0 }} animate={{ opacity: 1 }} exit={{ opacity: 0 }}>
              {renderAuditSelection()}
            </motion.div>
          )}

          {currentView === 'history-view' && (
            <motion.div key="history" initial={{ opacity: 0 }} animate={{ opacity: 1 }} exit={{ opacity: 0 }}>
              {renderHistory()}
            </motion.div>
          )}

          {currentView === 'audit-form' && (
            <motion.div key="form" initial={{ opacity: 0 }} animate={{ opacity: 1 }} exit={{ opacity: 0 }}>
              <div style={{ maxWidth: 1200, margin: "0 auto" }}>
                <h1 style={{ textAlign: "center", marginBottom: 30, fontSize: 28, fontWeight: "bold", color: primaryText }}>Audit énergétique</h1>

                {step === 0 && (
                  <div style={cardStyle}>
                    <h2 style={{ fontSize: 20, marginBottom: 25, color: primaryText }}>Période globale de l'audit <span style={{ fontSize: 12, color: "#e74c3c", fontWeight: "normal" }}>(obligatoire)</span></h2>
                    <p style={{ fontSize: 14, color: secondaryText, marginBottom: 25 }}>Choisissez une seule période globale qui servira de base à tous les calculs (consommation, factures, économies, ROI) dans l'application.</p>

                    <div style={{ marginBottom: 25, background: inputBg, padding: "20px", borderRadius: 12, border: `1px solid ${borderColor}` }}>
                      <label style={labelStyle}>Période globale de l'audit</label>
                      <select
                        value={periodeGlobale}
                        onChange={(e) => setPeriodeGlobale(e.target.value as PeriodeGlobale)}
                        style={{ ...inputStyle, maxWidth: 320 }}
                      >
                        <option value="Mensuelle">Mensuelle (1 mois)</option>
                        <option value="Trimestrielle">Trimestrielle (3 mois)</option>
                        <option value="Annuelle">Annuelle (1 an)</option>
                      </select>
                    </div>

                    <div style={{ marginBottom: 30, background: inputBg, padding: "20px", borderRadius: 12, border: `1px solid ${borderColor}` }}>
                      <label style={labelStyle}>Prix du kWh (MAD)</label>
                      <input type="number" step="0.01" min="0" placeholder="Ex. 1.29 — laissé vide, il sera calculé après scan ou saisie de la facture" value={prixKwh} onChange={(e) => setPrixKwh(e.target.value)} style={inputStyle} />
                      <p style={{ fontSize: 11, color: secondaryText, marginTop: 6, marginBottom: 0 }}>Appliqué par défaut à tous les calculs d'économies. Modifiable plus tard si besoin.</p>
                    </div>

                    <div style={{ display: 'flex', gap: 15 }}>
                      <button type="button" onClick={() => setCurrentView('audit-selection')} style={{ padding: "12px 20px", background: secondaryBtnColor, color: buttonTextColor, border: "none", borderRadius: 8, cursor: 'pointer', fontWeight: "bold" }}>Retour</button>
                      <button type="button" onClick={() => setStep(1)} style={{ flex: 1, padding: "12px 20px", background: accentColor, color: buttonTextColor, border: "none", borderRadius: 8, fontWeight: 'bold', cursor: 'pointer' }}>Suivant →</button>
                    </div>
                  </div>
                )}

                {step === 1 && (
                  <div style={cardStyle}>
                    <h2 style={{ fontSize: 20, marginBottom: 25, color: primaryText }}>Analyse de Facture</h2>
                    <div style={{ marginBottom: 30, display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 20 }}>
                      <div><label style={labelStyle}>Secteur d'activité</label><input type="text" value={activite} onChange={(e) => setActivite(e.target.value)} style={inputStyle} /></div>
                      <div><label style={labelStyle}>Surface (m²)</label><input type="number" value={surface} onChange={(e) => setSurface(e.target.value)} style={inputStyle} /></div>
                    </div>

                    <div style={{ marginBottom: 20, background: inputBg, padding: "15px", borderRadius: 12, border: `1px solid ${borderColor}` }}>
                      <label style={labelStyle}>Période globale appliquée à la facture</label>
                      <p style={{ fontSize: 13, color: primaryText, margin: 0 }}>
                        {getPeriodeGlobaleLabelLong(periodeGlobale)}
                      </p>
                      <p style={{ fontSize: 11, color: secondaryText, marginTop: 6, marginBottom: 0 }}>
                        Toute facture saisie ou scannée est interprétée sur cette période globale (1 mois, 3 mois ou 1 an).
                      </p>
                    </div>

                    {prixKwhNum > 0 && (
                      <div style={{ marginBottom: 20, background: inputBg, padding: "12px 15px", borderRadius: 12, border: `1px solid ${borderColor}` }}>
                        <span style={{ fontSize: 12, color: secondaryText }}>Prix du kWh utilisé : </span>
                        <strong style={{ color: primaryText }}>{fmt(effectiveTarif, 2)} MAD</strong>
                        <button type="button" onClick={() => setPrixKwh("")} style={{ marginLeft: 12, fontSize: 11, background: "none", border: "none", color: accentColor, cursor: "pointer", textDecoration: "underline" }}>Réinitialiser (calcul auto)</button>
                      </div>
                    )}

                    {periodeGlobale !== "Annuelle" ? (
                      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(280px, 1fr))', gap: 20, marginBottom: 30 }}>
                        {/* Option A: Photo Upload */}
                        <div style={{ background: inputBg, padding: 25, borderRadius: 12, border: `1px dashed ${borderColor}`, textAlign: 'center', display: 'flex', flexDirection: 'column', justifyContent: 'center' }}>
                          <h4 style={{ margin: "0 0 10px 0", color: primaryText, fontSize: "15px" }}>Option A : Scan Photo</h4>
                          <p style={{ margin: "0 0 15px 0", color: secondaryText, fontSize: "12px" }}>Prenez en photo vos factures papier.</p>
                          <input ref={fileRef} type="file" multiple accept="image/*" onChange={handleImageSelect} style={{ display: "none" }} aria-label="Ajouter une photo de facture" />
                          <div style={{ display: 'flex', flexDirection: 'column', gap: 10, alignItems: 'center' }}>
                            <button type="button" onClick={() => fileRef.current?.click()} style={{ width: '100%', padding: "12px 20px", background: accentColor, color: buttonTextColor, border: "none", borderRadius: 8, cursor: "pointer", fontWeight: "bold", display: "flex", alignItems: "center", justifyContent: 'center', gap: 8 }}>
                              <Plus size={18} /> Ajouter photo
                            </button>
                            {selectedImages.length > 0 && (
                              <button type="button" onClick={analyzeAllImages} disabled={iaLoading} style={{ width: '100%', padding: "12px 20px", background: "#27ae60", color: buttonTextColor, border: "none", borderRadius: 8, fontWeight: 'bold', cursor: iaLoading ? 'wait' : 'pointer', display: "flex", alignItems: "center", justifyContent: 'center', gap: 8 }}>
                                <Scan size={18} /> {iaLoading ? "Analyse..." : "Scanner"}
                              </button>
                            )}
                          </div>
                          <div style={{ display: 'flex', flexWrap: 'wrap', gap: 10, justifyContent: 'center', marginTop: 15 }}>
                            {imgPreviews.map((p, i) => (
                              <div key={i} style={{ position: 'relative' }}>
                                <img src={p} style={{ maxWidth: "50px", borderRadius: 4, border: `1px solid ${borderColor}` }} />
                                <button onClick={() => removeImage(i)} style={{ position: 'absolute', top: -5, right: -5, background: '#e74c3c', color: buttonTextColor, border: 'none', borderRadius: '50%', width: 18, height: 18, cursor: 'pointer', fontSize: 11, display: 'flex', alignItems: 'center', justifyContent: 'center' }}><X size={12} /></button>
                              </div>
                            ))}
                          </div>
                        </div>

                        {/* Option B: Excel Import (Recommended) */}
                        <div style={{ background: inputBg, padding: 25, borderRadius: 12, border: `2px solid #27ae60`, textAlign: 'center', position: 'relative', display: 'flex', flexDirection: 'column', justifyContent: 'center' }}>
                          <div style={{ position: 'absolute', top: -12, left: '50%', transform: 'translateX(-50%)', background: '#27ae60', color: '#fff', padding: '4px 12px', borderRadius: '20px', fontSize: '11px', fontWeight: 'bold', boxShadow: '0 2px 4px rgba(0,0,0,0.1)', display: 'flex', alignItems: 'center', gap: 5 }}>
                            <Star size={12} fill="#fff" /> RECOMMANDÉ
                          </div>
                          <h4 style={{ margin: "0 0 10px 0", color: primaryText, fontSize: "15px" }}>Option B : Import Excel</h4>
                          <p style={{ margin: "0 0 20px 0", color: secondaryText, fontSize: "12px" }}>Importation directe pour une précision maximale.</p>
                          <label htmlFor="invoice-excel-import-quick" style={{ display: "inline-flex", alignItems: "center", justifyContent: 'center', gap: "8px", padding: "12px 20px", background: "#27ae60", color: buttonTextColor, borderRadius: "8px", cursor: "pointer", fontSize: "14px", fontWeight: "bold" }}>
                            <FileText size={18} /> Importer Excel
                            <input id="invoice-excel-import-quick" type="file" accept=".xlsx,.xls" style={{ display: "none" }} onChange={handleInvoiceExcelUpload} />
                          </label>
                          {iaMsg && <p style={{ fontSize: 13, color: primaryText, marginTop: 15 }}>{iaMsg}</p>}
                        </div>
                      </div>
                    ) : (
                      <div style={{ marginBottom: 30, background: inputBg, padding: "30px 20px", borderRadius: 12, border: `2px solid #27ae60`, textAlign: 'center', position: 'relative' }}>
                        <div style={{ position: 'absolute', top: -12, left: '50%', transform: 'translateX(-50%)', background: '#27ae60', color: '#fff', padding: '4px 12px', borderRadius: '20px', fontSize: '11px', fontWeight: 'bold', boxShadow: '0 2px 4px rgba(0,0,0,0.1)', display: 'flex', alignItems: 'center', gap: 5 }}>
                          <Star size={12} fill="#fff" /> RECOMMANDÉ
                        </div>
                        <h4 style={{ margin: 0, color: primaryText, fontSize: "18px" }}>Importation des données annuelles</h4>
                        <p style={{ margin: "10px 0 20px 0", color: secondaryText, fontSize: "13px" }}>Importez vos 12 mois de consommation depuis un fichier Excel pour plus de précision.</p>
                        <label htmlFor="invoice-excel-import" style={{ display: "inline-flex", alignItems: "center", gap: "8px", padding: "12px 25px", background: "#27ae60", color: buttonTextColor, borderRadius: "8px", cursor: "pointer", fontSize: "15px", fontWeight: "bold" }}>
                          <FileText size={20} /> Importer Excel (12 mois)
                          <input id="invoice-excel-import" type="file" accept=".xlsx,.xls" style={{ display: "none" }} onChange={handleInvoiceExcelUpload} aria-label="Importer un fichier Excel pour les factures annuelles" />
                        </label>
                        {iaMsg && <p style={{ fontSize: 13, color: primaryText, marginTop: 15 }}>{iaMsg}</p>}
                      </div>
                    )}

                    <div style={{ maxHeight: "500px", overflowY: "auto", paddingRight: "10px", marginBottom: "30px" }}>
                      {factures.map((f, index) => (
                        <div key={index} style={{ ...innerCardStyle, marginBottom: "20px" }}>
                          <p style={{ ...labelStyle, color: accentColor, borderBottom: `1px solid ${borderColor}`, paddingBottom: "5px", marginBottom: "15px" }}>
                            {periodeGlobale === "Mensuelle" ? "Données de la facture" : `Mois ${index + 1}`}
                          </p>
                          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(200px, 1fr))", gap: 15 }}>
                            <div>
                              <label style={labelStyle}>Mois / Période</label>
                              <input
                                type="text"
                                value={f.mois}
                                onChange={(e) => {
                                  const newFactures = [...factures];
                                  newFactures[index].mois = e.target.value;
                                  setFactures(newFactures);
                                }}
                                style={inputStyle}
                                placeholder="ex: Janvier 2026"
                              />
                            </div>
                            <div>
                              <label style={labelStyle}>Consommation (kWh)</label>
                              <input
                                type="number"
                                value={f.kwh}
                                onChange={(e) => {
                                  const newFactures = [...factures];
                                  newFactures[index].kwh = e.target.value;
                                  setFactures(newFactures);
                                }}
                                style={inputStyle}
                              />
                            </div>
                            <div>
                              <label style={labelStyle}>Montant (MAD)</label>
                              <input
                                type="number"
                                value={f.montant}
                                onChange={(e) => {
                                  const newFactures = [...factures];
                                  newFactures[index].montant = e.target.value;
                                  setFactures(newFactures);
                                }}
                                style={inputStyle}
                              />
                            </div>
                            <div>
                              <label style={labelStyle}>P. Souscrite (kVA)</label>
                              <input
                                type="number"
                                value={f.puissanceSouscrite}
                                onChange={(e) => {
                                  const newFactures = [...factures];
                                  newFactures[index].puissanceSouscrite = e.target.value;
                                  setFactures(newFactures);
                                }}
                                style={inputStyle}
                              />
                            </div>
                            <div>
                              <label style={labelStyle}>Cos φ</label>
                              <input
                                type="number"
                                value={f.cosPhi}
                                onChange={(e) => {
                                  const newFactures = [...factures];
                                  newFactures[index].cosPhi = e.target.value;
                                  setFactures(newFactures);
                                }}
                                style={inputStyle}
                              />
                            </div>
                            <div>
                              <label style={labelStyle}>Pénalités (MAD)</label>
                              <input
                                type="number"
                                value={f.penalites}
                                onChange={(e) => {
                                  const newFactures = [...factures];
                                  newFactures[index].penalites = e.target.value;
                                  setFactures(newFactures);
                                }}
                                style={inputStyle}
                              />
                            </div>
                          </div>
                        </div>
                      ))}
                    </div>

                    <div style={{ display: 'flex', gap: 15 }}>
                      <button type="button" onClick={() => setStep(0)} style={{ padding: "12px 20px", background: secondaryBtnColor, color: buttonTextColor, border: "none", borderRadius: 8, cursor: 'pointer', fontWeight: "bold" }}>Retour</button>
                      <button type="button" onClick={() => validateStep1()} style={{ flex: 1, padding: "12px 20px", background: accentColor, color: buttonTextColor, border: "none", borderRadius: 8, fontWeight: 'bold', cursor: 'pointer' }}>Suivant →</button>
                      {auditMode === "detaille" && (
                        <button
                          type="button"
                          onClick={() => validateStep1(true)}
                          style={{
                            padding: "12px 20px",
                            background: secondaryBtnColor,
                            color: buttonTextColor,
                            border: "none",
                            borderRadius: 8,
                            cursor: 'pointer',
                            fontWeight: "bold"
                          }}
                        >
                          Skip
                        </button>
                      )}
                    </div>
                  </div>
                )}

                {step === 2 && (
                  <div style={cardStyle}>
                    <h2 style={{ marginBottom: 25, fontSize: 20, color: primaryText }}>Inventaire Matériel</h2>

                    {/* SÉLECTEUR GLOBAL PÉRIODE (relié à la période globale d'audit) */}
                    <div style={{ display: "flex", flexWrap: "wrap", alignItems: "center", gap: 15, marginBottom: 25, background: inputBg, padding: "15px", borderRadius: "12px", border: `1px solid ${borderColor}` }}>
                      <label style={{ fontWeight: "bold", color: primaryText }}>Période globale d'analyse :</label>
                      <select
                        value={periodeGlobale}
                        onChange={(e) => setPeriodeGlobale(e.target.value as PeriodeGlobale)}
                        style={{ padding: "8px", borderRadius: "6px", border: `1px solid ${borderColor}`, background: mainBg, color: primaryText, fontWeight: "bold" }}
                      >
                        <option value="Mensuelle">Mensuelle (1 mois)</option>
                        <option value="Trimestrielle">Trimestrielle (3 mois)</option>
                        <option value="Annuelle">Annuelle (1 an)</option>
                      </select>

                      {/* Affiche les mois UNIQUEMENT si "Mensuelle" est sélectionnée */}
                      {periodeGlobale === "Mensuelle" && (
                        <select value={auditMonth} onChange={(e) => setAuditMonth(parseInt(e.target.value))} style={{ padding: "8px", borderRadius: "6px", border: `1px solid ${borderColor}`, background: mainBg, color: primaryText, fontWeight: "bold" }}>
                          <option value={1}>Janvier (31j)</option>
                          <option value={2}>Février (28/29j)</option>
                          <option value={3}>Mars (31j)</option>
                          <option value={4}>Avril (30j)</option>
                          <option value={5}>Mai (31j)</option>
                          <option value={6}>Juin (30j)</option>
                          <option value={7}>Juillet (31j)</option>
                          <option value={8}>Août (31j)</option>
                          <option value={9}>Septembre (30j)</option>
                          <option value={10}>Octobre (31j)</option>
                          <option value={11}>Novembre (30j)</option>
                          <option value={12}>Décembre (31j)</option>
                        </select>
                      )}

                      {/* L'année est toujours affichée (pour calculer les années bissextiles si besoin) */}
                      <input
                        type="number"
                        value={auditYear}
                        onChange={(e) => setAuditYear(parseInt(e.target.value) || new Date().getFullYear())}
                        style={{ padding: "8px", borderRadius: "6px", border: `1px solid ${borderColor}`, background: mainBg, color: primaryText, fontWeight: "bold", width: "80px" }}
                      />
                    </div>

                    {/* BOUTON IMPORT EXCEL */}
                    <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "25px", background: inputBg, padding: "15px", borderRadius: "12px", border: `1px dashed ${borderColor}` }}>
                      <div>
                        <h4 style={{ margin: 0, color: primaryText, fontSize: "16px" }}>Importation Rapide</h4>
                        <p style={{ margin: "5px 0 0 0", color: secondaryText, fontSize: "12px" }}>Gagnez du temps en important votre liste d'équipements depuis Excel.</p>
                      </div>
                      <label htmlFor="excel-import-input" style={{ display: "flex", alignItems: "center", gap: "8px", padding: "10px 20px", background: accentColor, color: buttonTextColor, borderRadius: "8px", cursor: "pointer", fontSize: "14px", fontWeight: "bold" }}>
                        <FileText size={18} />
                        Importer Excel
                        <input id="excel-import-input" type="file" accept=".xlsx,.xls" style={{ display: "none" }} onChange={handleExcelUpload} aria-label="Importer un fichier Excel" />
                      </label>
                    </div>
                    {/* FIN BOUTON IMPORT EXCEL */}

                    <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(200px, 1fr))", gap: 15, marginBottom: 25 }}>
                      {equip.map(e => (
                        <div key={e.id} style={{ ...innerCardStyle, position: 'relative', display: "flex", flexDirection: "column", minHeight: "100px" }}>
                          {/* Bouton de suppression */}
                          <button onClick={() => setEquip(equip.filter(x => x.id !== e.id))} style={{ position: 'absolute', top: 5, right: 5, background: "none", border: "none", color: "#e74c3c", cursor: "pointer", fontSize: 18 }}>×</button>

                          {/* Infos principales toujours visibles */}
                          <div>
                            <p style={{ fontSize: 11, color: accentColor, fontWeight: 'bold' }}>{e.categorie}</p>
                            <p style={{ fontSize: 14, fontWeight: "bold", color: primaryText, marginTop: 2 }}>{e.nom}</p>
                            <p style={{ fontSize: 12, color: secondaryText, marginTop: 5 }}>
                              {calcE(e).toLocaleString("fr-FR")} kWh/{getPeriodeGlobaleUnitShort(periodeGlobale)}
                            </p>
                          </div>

                          {/* Bouton flèche pour dérouler */}
                          <button
                            onClick={() => setExpandedEqId(expandedEqId === e.id ? null : e.id)}
                            style={{ marginTop: "auto", paddingTop: 10, background: "none", border: "none", color: accentColor, cursor: "pointer", fontSize: 12, display: "flex", alignItems: "center", justifyContent: "center", width: "100%", fontWeight: "bold" }}
                          >
                            {expandedEqId === e.id ? "▲ Moins de détails" : "▼ Plus de détails"}
                          </button>

                          {/* Détails cachés de l'Excel */}
                          {expandedEqId === e.id && (
                            <div style={{ marginTop: 10, paddingTop: 10, borderTop: "1px solid rgba(0,0,0,0.1)", fontSize: 11, color: secondaryText, display: "grid", gridTemplateColumns: "1fr 1fr", gap: "8px" }}>
                              <p><strong>Qté :</strong> {e.quantite || 1}</p>
                              <p><strong>Puissance :</strong> {e.puissance} kW</p>
                              <p><strong>Heures/j :</strong> {e.heures}h</p>
                              <p><strong>Mode :</strong> {e.joursMode || "Personnalisé"}</p>
                              {e.joursMode !== "Toujours" && <p><strong>Jours :</strong> {e.jours}</p>}
                            </div>
                          )}
                        </div>
                      ))}
                    </div>

                    <div style={{ background: mainBg, padding: 20, borderRadius: 12, border: `1px solid ${borderColor}`, marginBottom: 25 }}>
                      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(130px, 1fr))", gap: 10, marginBottom: 15 }}>
                        <input type="text" placeholder="Nom / Modèle exact (ex: Daikin Inverter TX50)..." value={newEq.nom || ''} onChange={(e) => setNewEq({ ...newEq, nom: e.target.value })} style={inputStyle} />
                        <select value={newEq.categorie || ''} onChange={(e) => setNewEq({ ...newEq, categorie: e.target.value })} style={inputStyle}>{CATEGORIES.map(c => <option key={c} value={c}>{c}</option>)}</select>
                        <input type="number" placeholder="Qté" value={newEq.quantite || ''} onChange={(e) => setNewEq({ ...newEq, quantite: e.target.value })} style={inputStyle} />
                        <input type="number" placeholder="kW/unité" value={newEq.puissance || ''} onChange={(e) => setNewEq({ ...newEq, puissance: e.target.value })} style={inputStyle} />

                        <input type="number" placeholder="Heures/jour" value={newEq.heures || ''} onChange={(e) => setNewEq({ ...newEq, heures: e.target.value })} style={inputStyle} />

                        <select value={newEq.joursMode || 'Personnalisé'} onChange={(e) => setNewEq({ ...newEq, joursMode: e.target.value })} style={inputStyle}>
                          <option value="Personnalisé">Personnalisé</option>
                          <option value="Toujours">Toujours</option>
                        </select>

                        {newEq.joursMode !== 'Toujours' && (
                          <input type="number" placeholder="Nb Jours" value={newEq.jours || ''} onChange={(e) => setNewEq({ ...newEq, jours: e.target.value })} style={inputStyle} />
                        )}
                      </div>
                      <button onClick={addEq} style={{ padding: "10px 20px", background: "#27ae60", color: buttonTextColor, border: "none", borderRadius: 8, cursor: "pointer", fontWeight: 'bold' }}>Ajouter</button>
                    </div>

                    <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 20, marginBottom: 30 }}>
                      <div style={innerCardStyle}>
                        <p style={{ fontSize: 11, color: secondaryText }}>
                          CONSO THÉORIQUE ({getPeriodeGlobaleUnitShort(periodeGlobale)})
                        </p>
                        <p style={{ fontSize: 24, fontWeight: "bold", color: primaryText }}>{fmt(totalTheo, 2)} kWh</p>
                      </div>
                      <div style={innerCardStyle}><p style={{ fontSize: 11, color: secondaryText }}>ÉCART (vs mensuel équiv.)</p><p style={{ fontSize: 24, fontWeight: "bold", color: ecart > 0 ? "#e74c3c" : "#27ae60" }}>{fmt(ecartPct, 2)}%</p></div>
                    </div>

                    <div style={{ display: "flex", gap: 15 }}>
                      <button onClick={() => setStep(1)} style={{ padding: "12px 20px", background: secondaryBtnColor, color: buttonTextColor, border: "none", borderRadius: 8, cursor: 'pointer', fontWeight: "bold" }}>Retour</button>
                      <button onClick={generateReport} style={{ flex: 1, padding: "12px 20px", background: accentColor, color: buttonTextColor, border: "none", borderRadius: 8, fontWeight: 'bold', cursor: 'pointer' }}>Générer l'audit →</button>
                    </div>
                  </div>
                )}

                {step === 3 && (
                  <div style={cardStyle} className="card-to-print">
                    <h2 style={{ marginBottom: 25, fontSize: 20, color: primaryText }}>Rapport d'Audit</h2>
                    {aiLoading && <div style={{ textAlign: "center", padding: 60 }}><p style={{ fontSize: 18, color: primaryText }}>Analyse par l'Ingénieur IA en cours...</p></div>}
                    {aiError && (
                      <div style={{ textAlign: "center", padding: 40, background: "#f8d7da", borderRadius: 12, border: "1px solid #f5c6cb", marginBottom: 20 }}>
                        <p style={{ color: "#721c24", fontWeight: "bold", marginBottom: 15 }}>{aiError}</p>
                        <button 
                          onClick={() => generateReport()}
                          style={{ ...buttonStyle, background: accentColor, marginRight: 10 }}
                        >
                          Réessayer
                        </button>
                        <button 
                          onClick={() => setStep(0)}
                          style={{ ...buttonStyle, background: secondaryBtnColor }}
                        >
                          Retour à l'accueil
                        </button>
                      </div>
                    )}
                    {!aiLoading && !aiError && aiReport && (
                      <>
                        <div style={{ ...innerCardStyle, marginBottom: 25 }}>
                          <p style={{ fontSize: 12, color: secondaryText, marginBottom: 12, fontWeight: "bold" }}>SYNTHÈSE PAEE / IPE</p>
                          <p style={{ color: primaryText, lineHeight: "1.7", whiteSpace: "pre-wrap" }}>{aiReport.observations}</p>
                        </div>

                        {(() => {
                          const chartEquipData = equip.map((e) => ({
                            name: e.nom.length > 22 ? e.nom.slice(0, 20) + "…" : e.nom,
                            fullName: e.nom,
                            consommation: Math.round(calcE(e) * 100) / 100,
                            categorie: e.categorie
                          })).filter((d) => d.consommation > 0);
                          const monthlyData = factures.map((f, i) => ({
                            month: f.mois || `Mois ${i + 1}`,
                            kwh: Math.round((parseFloat(f.kwh) || 0) * 100) / 100
                          })).filter(d => d.kwh > 0);
                          const cosPhiData = factures.map((f, i) => ({
                            month: f.mois || `Mois ${i + 1}`,
                            cosPhi: parseFloat(f.cosPhi) || 0
                          })).filter(d => d.cosPhi > 0);

                          return (
                            <>
                              {chartEquipData.length > 0 && (
                                <>
                                  <p style={{ fontSize: 12, color: secondaryText, marginBottom: 10, fontWeight: "bold" }}>
                                    CONSOMMATION PAR APPAREIL (kWh/{getPeriodeGlobaleUnitShort(periodeGlobale)})
                                  </p>
                                  <div style={{ width: "100%", height: Math.max(280, chartEquipData.length * 36), background: inputBg, padding: 20, borderRadius: 12, marginBottom: 25, border: `1px solid ${borderColor}` }}>
                                    <ResponsiveContainer width="100%" height="100%">
                                      <BarChart data={chartEquipData} layout="vertical" margin={{ left: 8, right: 20 }}>
                                        <CartesianGrid stroke={borderColor} horizontal={false} />
                                        <XAxis type="number" stroke={secondaryText} fontSize={11} unit=" kWh" />
                                        <YAxis type="category" dataKey="name" width={140} stroke={secondaryText} fontSize={11} tick={{ fill: primaryText }} />
                                        <Tooltip cursor={{ fill: mainBg }} contentStyle={{ background: inputBg, border: `1px solid ${borderColor}`, borderRadius: 8, color: primaryText }} formatter={(val: number) => [val.toFixed(2) + " kWh", "Consommation"]} labelFormatter={(_: string, payload: any[]) => payload[0]?.payload?.fullName || ""} />
                                        <Bar dataKey="consommation" radius={[0, 4, 4, 0]} barSize={24}>
                                          {chartEquipData.map((entry, i) => (
                                            <Cell key={i} fill={CAT_COLORS[entry.categorie] || accentColor} />
                                          ))}
                                        </Bar>
                                      </BarChart>
                                    </ResponsiveContainer>
                                  </div>
                                </>
                              )}

                              {monthlyData.length > 1 && (
                                <>
                                  <p style={{ fontSize: 12, color: secondaryText, marginBottom: 10, fontWeight: "bold" }}>ÉVOLUTION DE LA CONSOMMATION (kWh mensuel équivalent)</p>
                                  <div style={{ width: "100%", height: 280, background: inputBg, padding: 20, borderRadius: 12, marginBottom: 25, border: `1px solid ${borderColor}` }}>
                                    <ResponsiveContainer width="100%" height="100%">
                                      <LineChart data={monthlyData} margin={{ top: 5, right: 20, left: 0, bottom: 5 }}>
                                        <CartesianGrid stroke={borderColor} vertical={false} />
                                        <XAxis dataKey="month" stroke={secondaryText} fontSize={11} tick={{ fill: primaryText }} />
                                        <YAxis stroke={secondaryText} fontSize={11} unit=" kWh" tick={{ fill: primaryText }} />
                                        <Tooltip cursor={{ stroke: borderColor }} contentStyle={{ background: inputBg, border: `1px solid ${borderColor}`, borderRadius: 8, color: primaryText }} formatter={(val: number) => [val.toFixed(2) + " kWh", "Consommation"]} />
                                        <Line type="monotone" dataKey="kwh" stroke={accentColor} strokeWidth={2} dot={{ fill: accentColor, r: 4 }} name="kWh" />
                                      </LineChart>
                                    </ResponsiveContainer>
                                  </div>
                                </>
                              )}

                              {cosPhiData.length > 1 && (
                                <>
                                  <p style={{ fontSize: 12, color: secondaryText, marginBottom: 10, fontWeight: "bold" }}>ÉVOLUTION DU COS PHI</p>
                                  <div style={{ width: "100%", height: 280, background: inputBg, padding: 20, borderRadius: 12, marginBottom: 25, border: `1px solid ${borderColor}` }}>
                                    <ResponsiveContainer width="100%" height="100%">
                                      <LineChart data={cosPhiData} margin={{ top: 5, right: 20, left: 0, bottom: 5 }}>
                                        <CartesianGrid stroke={borderColor} vertical={false} />
                                        <XAxis dataKey="month" stroke={secondaryText} fontSize={11} tick={{ fill: primaryText }} />
                                        <YAxis stroke={secondaryText} fontSize={11} domain={[0, 1.1]} tick={{ fill: primaryText }} />
                                        <Tooltip cursor={{ stroke: borderColor }} contentStyle={{ background: inputBg, border: `1px solid ${borderColor}`, borderRadius: 8, color: primaryText }} />
                                        <ReferenceLine y={0.8} stroke="red" strokeDasharray="3 3" label={{ position: 'right', value: 'Seuil 0.80', fill: 'red', fontSize: 10 }} />
                                        <Line type="monotone" dataKey="cosPhi" stroke="#8e44ad" strokeWidth={2} dot={{ fill: "#8e44ad", r: 4 }} name="Cos Phi" />
                                      </LineChart>
                                    </ResponsiveContainer>
                                  </div>
                                </>
                              )}
                            </>
                          );
                        })()}

                        <div style={{ marginBottom: 30 }}>
                          <p style={{ fontSize: 12, color: secondaryText, marginBottom: 15, fontWeight: "bold" }}>PLAN D'ACTIONS PRIORITAIRES</p>
                          {aiReport.recommandations?.map((rec: any, i: number) => {
                            const economieMadAn = Number(rec.economieMad) || 0;
                            const invest = Number(rec.coutInvestissement) || 0;
                            const triAnnees = economieMadAn > 0 && invest >= 0 ? invest / economieMadAn : null;
                            const prioriteStr = String(rec.priorite || "Moyenne").toUpperCase();
                            return (
                              <div key={i} style={{ background: inputBg, padding: 20, borderRadius: 12, border: `1px solid ${PRIORITY_COLOR[rec.priorite] || borderColor}`, marginBottom: 15, boxShadow: cardShadow }}>
                                <p style={{ fontSize: 12, color: PRIORITY_COLOR[rec.priorite] || primaryText, fontWeight: "bold", marginBottom: 8 }}>{prioriteStr}</p>
                                <p style={{ fontSize: 17, fontWeight: "bold", color: primaryText, marginBottom: 10 }}>{rec.action}</p>
                                <p style={{ fontSize: 14, color: secondaryText, marginBottom: 15 }}>{rec.description}</p>
                                <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 15 }}>
                                  <div><p style={{ fontSize: 10, color: secondaryText }}>Économie kWh/an</p><p style={{ fontSize: 16, fontWeight: "bold", color: "#27ae60" }}>{fmt(rec.economieKwh, 2)}</p></div>
                                  <div><p style={{ fontSize: 10, color: secondaryText }}>Économie MAD/an</p><p style={{ fontSize: 16, fontWeight: "bold", color: "#27ae60" }}>{fmt(rec.economieMad, 2)}</p></div>
                                  <div><p style={{ fontSize: 10, color: secondaryText }}>Invest. (MAD)</p><p style={{ fontSize: 16, fontWeight: "bold", color: "#f39c12" }}>{fmt(rec.coutInvestissement, 2)}</p></div>
                                  <div><p style={{ fontSize: 10, color: secondaryText }}>Retour inv. (TRI)</p><p style={{ fontSize: 16, fontWeight: "bold", color: primaryText }}>{triAnnees != null ? (triAnnees >= 100 ? ">99 an" : triAnnees < 0.1 ? "<0,1 an" : fmt(triAnnees, 2) + " an(s)") : "—"}</p></div>
                                </div>
                              </div>
                            );
                          })}
                        </div>

                        <div style={{ marginBottom: 30 }}>
                          <p style={{ fontSize: 12, color: secondaryText, marginBottom: 15, fontWeight: "bold" }}>BILAN COMPARATIF AVANT / APRÈS</p>
                          <div style={{ width: "100%", height: 300, background: inputBg, padding: 20, borderRadius: 12, border: `1px solid ${borderColor}` }}>
                            <ResponsiveContainer width="100%" height="100%">
                              <BarChart
                                data={[{
                                  name: "Coût",
                                  actuelle: Math.round(factureMad * 100) / 100,
                                  optimisee: Math.round(Math.max(0, factureMad - ((Array.isArray(aiReport.recommandations) ? aiReport.recommandations : []).reduce((s: number, r: any) => s + (Number(r.economieMad) || 0), 0) || 0)) * 100) / 100
                                }]}
                                margin={{ top: 20, right: 30, left: 20, bottom: 5 }}
                              >
                                <CartesianGrid stroke={borderColor} vertical={false} />
                                <XAxis dataKey="name" hide />
                                <YAxis stroke={secondaryText} fontSize={11} unit=" MAD" />
                                <Tooltip cursor={{ fill: mainBg }} contentStyle={{ background: inputBg, border: `1px solid ${borderColor}`, borderRadius: 8, color: primaryText }} formatter={(val: number) => [val.toFixed(2) + " MAD", "Montant"]} />
                                <Legend />
                                <Bar dataKey="actuelle" name="Coût Total Actuel" fill="#e67e22" radius={[4, 4, 0, 0]} barSize={60} />
                                <Bar dataKey="optimisee" name="Coût Total Optimisé" fill="#27ae60" radius={[4, 4, 0, 0]} barSize={60} />
                              </BarChart>
                            </ResponsiveContainer>
                          </div>
                          {(() => {
                            const totalSavingsMad = (Array.isArray(aiReport.recommandations) ? aiReport.recommandations : []).reduce((s: number, r: any) => s + (Number(r.economieMad) || 0), 0) || 0;
                            const reductionPct = factureMad > 0 ? (totalSavingsMad / factureMad) * 100 : 0;
                            return (
                              <div style={{ marginTop: 20, textAlign: "center" }}>
                                <p style={{ fontSize: 24, fontWeight: "bold", color: "#27ae60" }}>
                                  Réduction potentielle de la facture : {reductionPct.toFixed(2)} %
                                </p>
                              </div>
                            );
                          })()}
                        </div>

                        <div style={{ display: "flex", gap: 15 }} className="no-print">
                          <button onClick={() => setCurrentView('landing')} style={{ flex: 1, padding: "12px 25px", background: secondaryBtnColor, color: buttonTextColor, border: "none", borderRadius: 8, cursor: 'pointer', fontWeight: "bold" }}>Retour Accueil</button>
                          <button onClick={() => window.print()} style={{ padding: "12px 25px", background: accentColor, color: buttonTextColor, border: "none", borderRadius: 8, cursor: 'pointer', fontWeight: "bold" }}>Imprimer Rapport</button>
                        </div>
                      </>
                    )}
                  </div>
                )}
              </div>
            </motion.div>
          )}
        </AnimatePresence>
      </main>
      {/* Modal d'import Excel */}
      {showImportModal && (
        <div role="dialog" aria-modal="true" aria-labelledby="import-modal-title" style={{ position: "fixed", top: 0, left: 0, right: 0, bottom: 0, backgroundColor: "rgba(0,0,0,0.6)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 9999 }}>
          <div style={{ background: mainBg, padding: "30px", borderRadius: "12px", width: "450px", maxWidth: "90%", boxShadow: "0 10px 25px rgba(0,0,0,0.2)" }}>
            <h3 id="import-modal-title" style={{ marginTop: 0, color: primaryText, marginBottom: "5px" }}>Lier les colonnes</h3>
            <p style={{ fontSize: 14, color: secondaryText, marginBottom: "20px" }}>Sélectionnez à quoi correspondent les colonnes de votre fichier Excel.</p>
            
            {/* --- SÉLECTEUR DE FEUILLE --- */}
            {workbook && workbook.SheetNames.length > 0 && (
              <div style={{ marginBottom: "20px", background: inputBg, padding: "15px", borderRadius: "8px", border: `1px solid ${borderColor}` }}>
                <label style={{ fontSize: 14, fontWeight: "bold", color: primaryText, display: "block", marginBottom: "8px" }}>
                  Sélectionner la feuille à importer :
                </label>
                <select
                  value={selectedSheet}
                  onChange={(e) => handleSheetChange(e.target.value)}
                  style={{ width: "100%", padding: "8px", borderRadius: "6px", border: `1px solid ${borderColor}`, background: mainBg, color: primaryText }}
                >
                  {workbook.SheetNames.map(name => (
                    <option key={name} value={name}>{name}</option>
                  ))}
                </select>
              </div>
            )}

            {/* --- NOUVEAU SÉLECTEUR DE PÉRIODE IMPORT --- */}
            <div style={{ marginBottom: "20px", background: mainBg, padding: "15px", borderRadius: "8px", border: `1px solid ${borderColor}` }}>
              <p style={{ fontSize: 14, color: secondaryText, marginBottom: "15px", marginTop: 0 }}>
                L'inventaire Excel que vous importez est calculé sur une base :
              </p>
              <div style={{ display: "flex", flexWrap: "wrap", gap: "16px 24px" }}>
                <label style={{ display: "flex", alignItems: "center", cursor: "pointer", fontSize: 14, color: primaryText }}>
                  <input type="radio" value="Mois" checked={importedPeriodChoice === "Mois"} onChange={() => setImportedPeriodChoice("Mois")} style={{ marginRight: "8px" }} />
                  Mensuelle (jours/mois)
                </label>
                <label style={{ display: "flex", alignItems: "center", cursor: "pointer", fontSize: 14, color: primaryText }}>
                  <input type="radio" value="Trimestre" checked={importedPeriodChoice === "Trimestre"} onChange={() => setImportedPeriodChoice("Trimestre")} style={{ marginRight: "8px" }} />
                  Trimestrielle (3 mois)
                </label>
                <label style={{ display: "flex", alignItems: "center", cursor: "pointer", fontSize: 14, color: primaryText }}>
                  <input type="radio" value="Année" checked={importedPeriodChoice === "Année"} onChange={() => setImportedPeriodChoice("Année")} style={{ marginRight: "8px" }} />
                  Annuelle (jours/an)
                </label>
              </div>
            </div>
            {/* --- FIN DU SÉLECTEUR --- */}

            <div style={{ display: "flex", flexDirection: "column", gap: "15px" }}>
              {/* On crée un sélecteur pour chaque champ dont on a besoin */}
              {[
                { label: "Nom de l'équipement", key: "nom" },
                { label: "Catégorie", key: "categorie" },
                { label: "Quantité", key: "quantite" },
                { label: "Puissance (kW)", key: "puissance" },
                { label: "Heures par jour", key: "heures" },
                { label: "Mode de jours (Toujours/Perso)", key: "joursMode" },
                { label: "Nombre de Jours", key: "jours" }
              ].map((field) => (
                <div key={field.key} style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                  <label style={{ fontSize: 14, fontWeight: "bold", color: primaryText }}>{field.label} :</label>
                  <select
                    value={columnMap[field.key]}
                    onChange={(e) => setColumnMap({ ...columnMap, [field.key]: e.target.value })}
                    style={{ padding: "6px", borderRadius: "6px", border: "1px solid #ccc", width: "180px" }}
                  >
                    <option value="">-- Ignorer --</option>
                    {excelHeaders.map(header => (
                      <option key={header} value={header}>{header}</option>
                    ))}
                  </select>
                </div>
              ))}
            </div>

            <div style={{ display: "flex", justifyContent: "flex-end", gap: "10px", marginTop: "30px" }}>
              <button
                onClick={() => setShowImportModal(false)}
                style={{ padding: "10px 15px", borderRadius: "6px", border: "none", background: "#ccc", color: "#333", cursor: "pointer", fontWeight: "bold" }}
              >
                Annuler
              </button>
              <button
                onClick={confirmSmartImport}
                style={{ padding: "10px 15px", borderRadius: "6px", border: "none", background: "#27ae60", color: "#fff", cursor: "pointer", fontWeight: "bold" }}
              >
                Valider l'importation
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal d'import Excel Factures */}
      {showInvoiceImportModal && (
        <div role="dialog" aria-modal="true" aria-labelledby="invoice-import-modal-title" style={{ position: "fixed", top: 0, left: 0, right: 0, bottom: 0, backgroundColor: "rgba(0,0,0,0.6)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 9999 }}>
          <div style={{ background: mainBg, padding: "30px", borderRadius: "12px", width: "450px", maxWidth: "90%", boxShadow: "0 10px 25px rgba(0,0,0,0.2)" }}>
            <h3 id="invoice-import-modal-title" style={{ marginTop: 0, color: primaryText, marginBottom: "5px" }}>Lier les colonnes (Factures)</h3>
            <p style={{ fontSize: 14, color: secondaryText, marginBottom: "20px" }}>Sélectionnez à quoi correspondent les colonnes de votre fichier Excel pour vos factures.</p>
            
            <div style={{ display: "flex", flexDirection: "column", gap: "15px" }}>
              {[
                { label: "Mois / Période", key: "mois" },
                { label: "Consommation (kWh)", key: "kwh" },
                { label: "Puissance Souscrite (kVA)", key: "puissanceSouscrite" },
                { label: "Montant TTC (MAD)", key: "montant" },
                { label: "Pénalités (MAD)", key: "penalites" },
                { label: "Cos Phi", key: "cosPhi" }
              ].map((field) => (
                <div key={field.key} style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                  <label style={{ fontSize: 14, fontWeight: "bold", color: primaryText }}>{field.label} :</label>
                  <select
                    value={invoiceColumnMap[field.key as keyof typeof invoiceColumnMap]}
                    onChange={(e) => setInvoiceColumnMap({ ...invoiceColumnMap, [field.key]: e.target.value })}
                    style={{ padding: "6px", borderRadius: "6px", border: "1px solid #ccc", width: "180px" }}
                  >
                    <option value="">-- Ignorer --</option>
                    {invoiceExcelHeaders.map(header => (
                      <option key={header} value={header}>{header}</option>
                    ))}
                  </select>
                </div>
              ))}
            </div>

            <div style={{ display: "flex", justifyContent: "flex-end", gap: "10px", marginTop: "30px" }}>
              <button
                onClick={() => setShowInvoiceImportModal(false)}
                style={{ padding: "10px 15px", borderRadius: "6px", border: "none", background: "#ccc", color: "#333", cursor: "pointer", fontWeight: "bold" }}
              >
                Annuler
              </button>
              <button
                onClick={confirmInvoiceSmartImport}
                style={{ padding: "10px 15px", borderRadius: "6px", border: "none", background: "#27ae60", color: "#fff", cursor: "pointer", fontWeight: "bold" }}
              >
                Valider l'importation
              </button>
            </div>
          </div>
        </div>
      )}
    </div>

  );
}

const rootElement = document.getElementById("root");
if (rootElement) {
  createRoot(rootElement).render(<App />);
}
