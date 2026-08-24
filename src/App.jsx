import { useState, useEffect, useRef, createContext, useContext, useReducer, useMemo } from "react";
import Papa from "papaparse";
import * as XLSX from "xlsx";

// ─── COLOR TOKENS ────────────────────────────────────────────────────
// Primary: #0F2D4A (deep navy BTP)
// Accent:  #F5A623 (construction amber)
// Success: #1E7D45 (site green)
// Danger:  #C0392B (alert red)
// Neutral: #F0F4F8 / #E2E8F0
// Surface: #FFFFFF / #1A2B3C (dark sidebar)

const COLORS = {
  navy: "#0F2D4A",
  amber: "#F5A623",
  green: "#1E7D45",
  red: "#C0392B",
  lightBlue: "#2A7FC1",
  darkSurface: "#1A2B3C",
  bg: "#F0F4F8",
};

// ─── LOGO SIGIC BTP (vectoriel, 100% SVG — net à toute taille) ────────
// Signature graphique : un hexagone "chantier connecté" — la silhouette
// d'un crochet de grue (le métier BTP) traversée par un petit réseau de
// nœuds reliés (le "S" de Système / l'intelligence du logiciel). Le
// wordmark associe SIGIC (le produit) à un tampon BTP (le secteur) et,
// en option, la signature complète du nom du système.
function SigicMark({ size = 40, variant = "dark" }) {
  const isLight = variant === "light";
  const ring = isLight ? "#F5A623" : "#0F2D4A";
  const face = isLight ? "#0B2038" : "#EAF1F8";
  const crane = "#F5A623";
  const nodes = isLight ? "#FFFFFF" : "#2A7FC1";
  return (
    <svg width={size} height={size} viewBox="0 0 64 64" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">
      <polygon points="32,2 59,17.5 59,46.5 32,62 5,46.5 5,17.5" fill={face} stroke={ring} strokeWidth="2.5" />
      <path d="M32 13 L32 33" stroke={crane} strokeWidth="3.2" strokeLinecap="round" />
      <path d="M19 19.5 L45 19.5" stroke={crane} strokeWidth="3.2" strokeLinecap="round" />
      <circle cx="32" cy="38.5" r="5.5" stroke={crane} strokeWidth="3.2" fill="none" />
      <circle cx="19" cy="47" r="2.7" fill={nodes} />
      <circle cx="32" cy="51.5" r="2.7" fill={nodes} />
      <circle cx="45" cy="47" r="2.7" fill={nodes} />
      <path d="M19 47 L32 51.5 L45 47" stroke={nodes} strokeWidth="1.6" fill="none" strokeLinecap="round" />
      <path d="M32 44 L32 48.5" stroke={nodes} strokeWidth="1.6" strokeLinecap="round" />
    </svg>
  );
}

function SigicLogo({ height = 56, showTagline = false, variant = "dark", onLight }) {
  if (onLight) variant = "dark"; // compat ascendante avec l'ancien prop
  const isLight = variant === "light";
  const textMain = isLight ? "#FFFFFF" : COLORS.navy;
  const textTag = isLight ? "rgba(255,255,255,0.68)" : "rgba(15,45,74,0.55)";
  return (
    <div style={{ display: "inline-flex", alignItems: "center", gap: Math.round(height * 0.22) }}>
      <SigicMark size={height} variant={variant} />
      <div style={{ display: "flex", flexDirection: "column", lineHeight: 1 }}>
        <div style={{
          fontSize: Math.max(12, Math.round(height * 0.26)), fontWeight: 800, letterSpacing: 1.2,
          textTransform: "uppercase", color: COLORS.amber, marginBottom: 2, whiteSpace: "nowrap",
        }}>FOBUPREST</div>
        <div style={{ display: "flex", alignItems: "baseline", gap: 6 }}>
          <span style={{ fontSize: Math.round(height * 0.36), fontWeight: 800, letterSpacing: 0.5, color: textMain, whiteSpace: "nowrap" }}>SIGIC</span>
          <span style={{
            fontSize: Math.round(height * 0.36 * 0.6), fontWeight: 800, letterSpacing: 1, color: COLORS.amber,
            background: isLight ? "rgba(255,255,255,0.14)" : "rgba(245,166,35,0.14)", padding: "1px 6px", borderRadius: 4, whiteSpace: "nowrap",
          }}>BTP</span>
        </div>
        {showTagline && (
          <div style={{
            fontSize: Math.max(8, Math.round(height * 0.125)), fontWeight: 600, letterSpacing: 0.7,
            textTransform: "uppercase", color: textTag, marginTop: 2, whiteSpace: "nowrap",
          }}>
            Système Intégré de Gestion Intelligent des Chantiers
          </div>
        )}
      </div>
    </div>
  );
}

// ─── MOCK DATA ────────────────────────────────────────────────────────
const mockData = {
  user: { name: "Kouadio Aimé", role: "Directeur de Projet", avatar: "KA" },
  kpis: [
    { label: "Chantiers Actifs", value: "7", delta: "+2", icon: "🏗️", color: COLORS.lightBlue },
    { label: "Budget Global", value: "2,4 Mds", delta: "FCFA", icon: "💰", color: COLORS.amber },
    { label: "Taux d'Avancement", value: "63%", delta: "+5%", icon: "📈", color: COLORS.green },
    { label: "Incidents HSE", value: "2", delta: "-3", icon: "⚠️", color: COLORS.red },
  ],
  chantiers: [
    { id: 1, nom: "Cité Pénitentiaire Korhogo", lieu: "Korhogo",  avancement: 45, budget: 2800, depense: 1260, statut: "En cours",   chef: "Kouadio A.",   equipe: 62, risque: "Moyen",  client: "Ministère de la Justice", dateDebut: "15/01/2026", dateFin: "31/12/2026",
      modules: { dqe: true, planning: true, stocks: true, caisse: true, journal: true, equipes: true, logistique: true, hse: true, depenses: true, documents: true, transferts: true, repli: true } },
    { id: 2, nom: "Gaba",                        lieu: "Abidjan",  avancement: 28, budget: 950,  depense: 266,  statut: "En cours",   chef: "Ouattara M.",  equipe: 34, risque: "Faible", client: "SICOGI",                   dateDebut: "01/03/2026", dateFin: "28/02/2027",
      modules: { dqe: true, planning: true, stocks: true, caisse: true, journal: true, equipes: true, logistique: false, hse: true, depenses: true, documents: false, transferts: true, repli: true } },
    { id: 3, nom: "Mac Azaguié",                 lieu: "Azaguié",  avancement: 12, budget: 420,  depense: 50,   statut: "Démarrage", chef: "Diallo K.",    equipe: 18, risque: "Faible", client: "Mairie d'Azaguié",         dateDebut: "10/04/2026", dateFin: "30/09/2026",
      modules: { dqe: true, planning: true, stocks: true, caisse: true, journal: true, equipes: true, logistique: false, hse: false, depenses: true, documents: false, transferts: false, repli: true } },
    { id: 4, nom: "Projet INJS",                 lieu: "Marcory",  avancement: 62, budget: 680,  depense: 422,  statut: "En cours",   chef: "Bamba A.",     equipe: 28, risque: "Moyen",  client: "INJS / MJS",               dateDebut: "01/10/2025", dateFin: "30/06/2026",
      modules: { dqe: true, planning: true, stocks: true, caisse: true, journal: true, equipes: true, logistique: true, hse: true, depenses: true, documents: true, transferts: false, repli: true } },
  ],
  planning: [
    { tache: "Terrassement & fouilles",          chantier: "Cité Pénitentiaire Korhogo", debut: "15/01", fin: "28/02", avancement: 100, resp: "Kouadio A."  },
    { tache: "Fondations bloc cellulaire A",     chantier: "Cité Pénitentiaire Korhogo", debut: "01/03", fin: "30/04", avancement: 100, resp: "Kouadio A."  },
    { tache: "Élévation murs enceinte",          chantier: "Cité Pénitentiaire Korhogo", debut: "01/05", fin: "31/07", avancement: 60,  resp: "Kouadio A."  },
    { tache: "Toiture bloc administratif",       chantier: "Cité Pénitentiaire Korhogo", debut: "01/08", fin: "30/09", avancement: 0,   resp: "Kouadio A."  },
    { tache: "Préparation terrain",              chantier: "Gaba",                        debut: "01/03", fin: "31/03", avancement: 100, resp: "Ouattara M." },
    { tache: "Infrastructure VRD",               chantier: "Gaba",                        debut: "01/04", fin: "30/06", avancement: 55,  resp: "Ouattara M." },
    { tache: "Gros œuvre bâtiment principal",    chantier: "Gaba",                        debut: "01/07", fin: "31/10", avancement: 0,   resp: "Ouattara M." },
    { tache: "Topographie et implantation",      chantier: "Mac Azaguié",                 debut: "10/04", fin: "30/04", avancement: 100, resp: "Diallo K."   },
    { tache: "Terrassement voirie",              chantier: "Mac Azaguié",                 debut: "01/05", fin: "30/06", avancement: 25,  resp: "Diallo K."   },
    { tache: "Terrain synthétique homologué",    chantier: "Projet INJS",                 debut: "01/10", fin: "31/12", avancement: 100, resp: "Bamba A."    },
    { tache: "Tribune et vestiaires",            chantier: "Projet INJS",                 debut: "01/01", fin: "31/03", avancement: 95,  resp: "Bamba A."    },
    { tache: "Éclairage et VRD finitions",       chantier: "Projet INJS",                 debut: "01/04", fin: "30/06", avancement: 40,  resp: "Bamba A."    },
  ],
  equipes: [
    { id: 1, nom: "Équipe Génie Civil — Korhogo A", chantier: "Cité Pénitentiaire Korhogo", effectif: 24, chef: "Sekongo P.", statut: "Actif", pointage: 23 },
    { id: 2, nom: "Équipe Maçonnerie — Korhogo B",  chantier: "Cité Pénitentiaire Korhogo", effectif: 22, chef: "Koffi J.",   statut: "Actif", pointage: 22 },
    { id: 3, nom: "Équipe Ferraillage — Korhogo C", chantier: "Cité Pénitentiaire Korhogo", effectif: 16, chef: "Soro N.",    statut: "Actif", pointage: 15 },
    { id: 4, nom: "Équipe VRD — Gaba",              chantier: "Gaba",                        effectif: 20, chef: "Gbane L.",  statut: "Actif", pointage: 20 },
    { id: 5, nom: "Équipe Gros Œuvre — Gaba",       chantier: "Gaba",                        effectif: 14, chef: "Touré B.", statut: "Actif", pointage: 13 },
    { id: 6, nom: "Équipe TP — Mac Azaguié",         chantier: "Mac Azaguié",                 effectif: 18, chef: "Mobio C.", statut: "Actif", pointage: 18 },
    { id: 7, nom: "Équipe Finitions — INJS",         chantier: "Projet INJS",                 effectif: 28, chef: "Sanogo D.",statut: "Actif", pointage: 27 },
  ],
  stocks: [
    // ── Matériaux ─────────────────────────────────────────────────────────
    { produit: "Ciment Portland CEM II/B",  categorie: "materiau", unite: "Sacs 50kg", stock: 1240, seuil: 500,  mouvement: "+200", chantier: "Multi",               statut: "OK",     etat: "Bon"    },
    { produit: "Sable de rivière",           categorie: "materiau", unite: "M³",        stock: 85,   seuil: 50,   mouvement: "+30",  chantier: "Multi",               statut: "OK",     etat: "Bon"    },
    { produit: "Gravier 20/40",              categorie: "materiau", unite: "M³",        stock: 62,   seuil: 40,   mouvement: "-15",  chantier: "Cité Pénitentiaire Korhogo",           statut: "OK",     etat: "Bon"    },
    { produit: "Fer à béton Ø12",           categorie: "materiau", unite: "Barres",    stock: 340,  seuil: 400,  mouvement: "-80",  chantier: "Gaba",   statut: "Alerte", etat: "Bon"    },
    { produit: "Fer à béton Ø8",            categorie: "materiau", unite: "Barres",    stock: 620,  seuil: 300,  mouvement: "+100", chantier: "Multi",               statut: "OK",     etat: "Bon"    },
    { produit: "Treillis soudé Ø6",        categorie: "materiau", unite: "Panneaux",  stock: 48,   seuil: 30,   mouvement: "-12",  chantier: "Mac Azaguié",       statut: "OK",     etat: "Moyen"  },
    { produit: "Bloc de ciment 20×40",      categorie: "materiau", unite: "Unités",    stock: 4200, seuil: 1000, mouvement: "+1200",chantier: "Multi",               statut: "OK",     etat: "Bon"    },
    { produit: "Parpaing 15×20×40",         categorie: "materiau", unite: "Unités",    stock: 870,  seuil: 500,  mouvement: "-320", chantier: "Cité Pénitentiaire Korhogo",           statut: "OK",     etat: "Bon"    },
    { produit: "Carrelage 60×60 grès cérame",categorie: "materiau", unite: "M²",       stock: 180,  seuil: 200,  mouvement: "-40",  chantier: "Cité Pénitentiaire Korhogo",           statut: "Alerte", etat: "Moyen"  },
    { produit: "Carrelage 30×30 sol",       categorie: "materiau", unite: "M²",        stock: 420,  seuil: 150,  mouvement: "+200", chantier: "Projet INJS",      statut: "OK",     etat: "Bon"    },
    { produit: "Peinture intérieure blanche",categorie: "materiau", unite: "Seaux 25L",stock: 95,   seuil: 30,   mouvement: "+20",  chantier: "Cité Pénitentiaire Korhogo",           statut: "OK",     etat: "Bon"    },
    { produit: "Peinture façade",           categorie: "materiau", unite: "Seaux 25L", stock: 18,   seuil: 25,   mouvement: "-12",  chantier: "Gaba",   statut: "Alerte", etat: "Mauvais"},
    { produit: "Plâtre projeté",            categorie: "materiau", unite: "Sacs 25kg", stock: 280,  seuil: 100,  mouvement: "+80",  chantier: "Cité Pénitentiaire Korhogo",           statut: "OK",     etat: "Bon"    },
    { produit: "Colle à carrelage",         categorie: "materiau", unite: "Sacs 25kg", stock: 140,  seuil: 60,   mouvement: "+60",  chantier: "Projet INJS",      statut: "OK",     etat: "Bon"    },
    { produit: "Bois coffrage 50×100",      categorie: "materiau", unite: "ML",        stock: 680,  seuil: 200,  mouvement: "-120", chantier: "Multi",               statut: "OK",     etat: "Moyen"  },
    { produit: "Contreplaqué 18mm",         categorie: "materiau", unite: "Panneaux",  stock: 56,   seuil: 30,   mouvement: "+20",  chantier: "Multi",               statut: "OK",     etat: "Bon"    },
    { produit: "Tube PVC Ø110",            categorie: "materiau", unite: "ML",         stock: 340,  seuil: 100,  mouvement: "+100", chantier: "Cité Pénitentiaire Korhogo",           statut: "OK",     etat: "Bon"    },
    { produit: "Câble électrique 2.5mm²",  categorie: "materiau", unite: "ML",         stock: 820,  seuil: 300,  mouvement: "+300", chantier: "Projet INJS",      statut: "OK",     etat: "Bon"    },
    { produit: "Mortier de jointoiement",   categorie: "materiau", unite: "Sacs 25kg", stock: 68,   seuil: 40,   mouvement: "-18",  chantier: "Cité Pénitentiaire Korhogo",           statut: "OK",     etat: "Bon"    },
    { produit: "Enduit de façade",          categorie: "materiau", unite: "Sacs 25kg", stock: 95,   seuil: 50,   mouvement: "+40",  chantier: "Gaba",   statut: "OK",     etat: "Bon"    },
    // ── Matériels (outillage) ─────────────────────────────────────────────
    { produit: "Marteau de maçon 500g",     categorie: "materiel", unite: "Unités",    stock: 22,   seuil: 10,   mouvement: "+5",   chantier: "Multi",               statut: "OK",     etat: "Bon"    },
    { produit: "Pioche",                    categorie: "materiel", unite: "Unités",    stock: 18,   seuil: 8,    mouvement: "+8",   chantier: "Multi",               statut: "OK",     etat: "Bon"    },
    { produit: "Pelle ronde",               categorie: "materiel", unite: "Unités",    stock: 30,   seuil: 15,   mouvement: "+10",  chantier: "Multi",               statut: "OK",     etat: "Bon"    },
    { produit: "Pelle plate",               categorie: "materiel", unite: "Unités",    stock: 24,   seuil: 10,   mouvement: "+8",   chantier: "Multi",               statut: "OK",     etat: "Bon"    },
    { produit: "Brouette acier 80L",        categorie: "materiel", unite: "Unités",    stock: 12,   seuil: 8,    mouvement: "-2",   chantier: "Multi",               statut: "OK",     etat: "Moyen"  },
    { produit: "Binette",                   categorie: "materiel", unite: "Unités",    stock: 15,   seuil: 6,    mouvement: "+5",   chantier: "Multi",               statut: "OK",     etat: "Bon"    },
    { produit: "Truelle de maçon",          categorie: "materiel", unite: "Unités",    stock: 28,   seuil: 12,   mouvement: "+10",  chantier: "Multi",               statut: "OK",     etat: "Bon"    },
    { produit: "Niveau à bulle 1.2m",       categorie: "materiel", unite: "Unités",    stock: 9,    seuil: 4,    mouvement: "-1",   chantier: "Cité Pénitentiaire Korhogo",           statut: "OK",     etat: "Bon"    },
    { produit: "Fil à plomb",               categorie: "materiel", unite: "Unités",    stock: 14,   seuil: 6,    mouvement: "+4",   chantier: "Multi",               statut: "OK",     etat: "Bon"    },
    { produit: "Perceuse électrique 850W",  categorie: "materiel", unite: "Unités",    stock: 5,    seuil: 3,    mouvement: "-1",   chantier: "Cité Pénitentiaire Korhogo",           statut: "OK",     etat: "Mauvais"},
    { produit: "Meuleuse angulaire 125mm",  categorie: "materiel", unite: "Unités",    stock: 7,    seuil: 4,    mouvement: "+2",   chantier: "Multi",               statut: "OK",     etat: "Bon"    },
    { produit: "Poste à souder 180A",       categorie: "materiel", unite: "Unités",    stock: 3,    seuil: 2,    mouvement: "+0",   chantier: "Projet INJS",      statut: "OK",     etat: "Bon"    },
    { produit: "Vibreur à béton 2m",        categorie: "materiel", unite: "Unités",    stock: 4,    seuil: 2,    mouvement: "+0",   chantier: "Multi",               statut: "OK",     etat: "Bon"    },
    { produit: "Coupe-fer Ø12",            categorie: "materiel", unite: "Unités",     stock: 2,    seuil: 2,    mouvement: "-1",   chantier: "Gaba",   statut: "Alerte", etat: "Mauvais"},
    { produit: "Règle de maçon 2m",        categorie: "materiel", unite: "Unités",     stock: 11,   seuil: 5,    mouvement: "+3",   chantier: "Multi",               statut: "OK"    },
    { produit: "Casque de chantier",        categorie: "materiel", unite: "Unités",    stock: 35,   seuil: 20,   mouvement: "+10",  chantier: "Multi",               statut: "OK"    },
    { produit: "Gilet haute visibilité",    categorie: "materiel", unite: "Unités",    stock: 42,   seuil: 20,   mouvement: "+12",  chantier: "Multi",               statut: "OK"    },
    { produit: "Bottes de sécurité",        categorie: "materiel", unite: "Paires",    stock: 24,   seuil: 12,   mouvement: "+8",   chantier: "Multi",               statut: "OK"    },
    { produit: "Gants de maçon",            categorie: "materiel", unite: "Paires",    stock: 60,   seuil: 20,   mouvement: "+20",  chantier: "Multi",               statut: "OK"    },
    { produit: "Escabeau 6 marches",        categorie: "materiel", unite: "Unités",    stock: 6,    seuil: 3,    mouvement: "+0",   chantier: "Cité Pénitentiaire Korhogo",           statut: "OK"    },
    { produit: "Échafaudage tube (lot 4m)", categorie: "materiel", unite: "Lots",      stock: 3,    seuil: 2,    mouvement: "+0",   chantier: "Gaba",   statut: "OK"    },
  ],
  depenses: [
    { date: "22/06/26", libelle: "Achat ciment - BCI Trade", categorie: "Matériaux", montant: 3200000, chantier: "Cité Pénitentiaire Korhogo", statut: "Validé" },
    { date: "21/06/26", libelle: "Location grue mobile", categorie: "Matériel", montant: 850000, chantier: "Gaba", statut: "Validé" },
    { date: "20/06/26", libelle: "Salaires équipe semaine 24", categorie: "Main d'œuvre", montant: 5600000, chantier: "Multi", statut: "Validé" },
    { date: "19/06/26", libelle: "Ferraillage Ø16 - Ivoirmet", categorie: "Matériaux", montant: 2100000, chantier: "Projet INJS", statut: "En attente" },
    { date: "18/06/26", libelle: "Transport agrégats", categorie: "Transport", montant: 420000, chantier: "Mac Azaguié", statut: "Validé" },
    { date: "17/06/26", libelle: "Réparation bétonneuse", categorie: "Maintenance", montant: 180000, chantier: "Cité Pénitentiaire Korhogo", statut: "Validé" },
  ],
  notifications: [
    { type: "alerte", msg: "Stock Fer à béton Ø12 sous le seuil — Gaba", temps: "il y a 23 min" },
    { type: "info", msg: "Rapport journalier Mac Azaguié soumis par Diallo K.", temps: "il y a 1h" },
    { type: "alerte", msg: "Incident HSE signalé — Projet INJS (EPI manquant)", temps: "il y a 2h" },
    { type: "success", msg: "Milestone atteint : Fondations Cité Pénitentiaire Korhogo validées", temps: "il y a 3h" },
    { type: "info", msg: "Nouvelle facture soumise par sous-traitant SOGEBAT", temps: "il y a 5h" },
    { type: "alerte", msg: "Carrelage 60x60 sous le seuil d'approvisionnement", temps: "il y a 6h" },
  ],
  hse: [
    { date: "20/06", type: "Incident", gravite: "Mineur", description: "Chute outil de hauteur", chantier: "Projet INJS", statut: "En cours" },
    { date: "18/06", type: "Observation", gravite: "Faible", description: "Port casque non respecté zone B", chantier: "Gaba", statut: "Résolu" },
    { date: "15/06", type: "Non-conformité", gravite: "Modéré", description: "Béton hors tolérance R+2", chantier: "Résidence Palmiers", statut: "Action corrective" },
    { date: "10/06", type: "Audit", gravite: "—", description: "Audit sécurité trimestriel", chantier: "Multi-chantiers", statut: "Complété" },
  ],
};

// ─── HELPERS ──────────────────────────────────────────────────────────
const formatFCFA = (n) => `${(n / 1000000).toFixed(1)} M FCFA`;

// ─── ALERTE SONORE (3x2 bips) ──────────────────────────────────────────
// Génère 3 paires de 2 bips (6 bips au total) via Web Audio API, sans
// fichier audio externe. Appelé chaque fois qu'une alerte de seuil
// (budget ou stock) se déclenche et que le son est activé.
function playAlertBeep() {
  try {
    const Ctx = window.AudioContext || window.webkitAudioContext;
    if (!Ctx) return;
    const ctx = new Ctx();
    const beep = (startTime) => {
      const osc = ctx.createOscillator();
      const gain = ctx.createGain();
      osc.type = "sine";
      osc.frequency.value = 1760;
      gain.gain.setValueAtTime(0.0001, startTime);
      gain.gain.exponentialRampToValueAtTime(0.35, startTime + 0.008);
      gain.gain.exponentialRampToValueAtTime(0.0001, startTime + 0.11);
      osc.connect(gain).connect(ctx.destination);
      osc.start(startTime);
      osc.stop(startTime + 0.14);
    };
    const now = ctx.currentTime;
    let t = now;
    for (let pair = 0; pair < 3; pair++) {
      beep(t);
      beep(t + 0.17);
      t += 0.17 + 0.17 + 0.22; // pause entre chaque paire
    }
    setTimeout(() => { try { ctx.close(); } catch (e) {} }, 2200);
  } catch (e) { /* audio indisponible — on ignore silencieusement */ }
}
const progressColor = (v) => v >= 80 ? COLORS.green : v >= 40 ? COLORS.amber : COLORS.red;

// Palette de couleurs distinctes pour identifier visuellement les tâches
// dans le Gantt — deux tâches de même libellé (ex. "Maçonnerie" répétée sur
// plusieurs lots) reçoivent toujours la même couleur, quel que soit le
// chantier ou l'ordre d'affichage, grâce à un hachage stable du libellé.
const GANTT_TASK_PALETTE = [
  "#2A7FC1", "#F5A623", "#1E7D45", "#8B5CF6", "#C0392B", "#0E7490",
  "#16A34A", "#DB2777", "#EA580C", "#0891B2", "#7C3AED", "#CA8A04",
  "#059669", "#B91C1C", "#4F46E5", "#0D9488", "#9333EA", "#65A30D",
  "#E11D48", "#0284C7",
];
function couleurTache(label) {
  const str = String(label || "").trim().toLowerCase().replace(/^[a-z0-9]{1,8}\s*—\s*/, "");
  let hash = 0;
  for (let i = 0; i < str.length; i++) hash = (hash * 31 + str.charCodeAt(i)) >>> 0;
  return GANTT_TASK_PALETTE[hash % GANTT_TASK_PALETTE.length];
}
// ─── ALERTES PLANNING — retard et échéance proche ──────────────────────
// Date de référence "aujourd'hui" de l'application (cohérente avec le
// reste des données mock, datées 2026)
const AUJOURDHUI = new Date(2026, 5, 30);
// Parse une date au format "JJ/MM" (sans année, comme dans les tâches de
// planning) en objet Date, en supposant l'année 2026
function parseDatePlanning(str) {
  if (!str) return null;
  const [j, m] = str.split("/").map(Number);
  if (!j || !m) return null;
  return new Date(2026, m - 1, j);
}
// Nombre de jours entre aujourd'hui et la date de fin d'une tâche
// (négatif si la date est déjà passée)
function joursAvantEcheance(t) {
  const fin = parseDatePlanning(t.fin);
  if (!fin) return null;
  return Math.round((fin - AUJOURDHUI) / 86400000);
}
// Une tâche est en retard si sa date de fin est dépassée et qu'elle n'est
// pas terminée à 100%
function tacheEnRetard(t) {
  const j = joursAvantEcheance(t);
  return j !== null && j < 0 && t.avancement < 100;
}
// Une tâche approche de son échéance (mais n'est pas encore en retard) si
// sa fin est dans les N prochains jours (seuil configurable, 5 par défaut)
function tacheEcheanceProche(t, joursSeuil = 5) {
  const j = joursAvantEcheance(t);
  return j !== null && j >= 0 && j <= joursSeuil && t.avancement < 100;
}
const risqueColor = (r) => ({ Faible: "#1E7D45", Moyen: "#F5A623", Élevé: "#C0392B" }[r] || "#888");

// ─── PLANNING GANTT — modèle réel importé (Projet INJS) ──────────────────
const PLANNING_INJS_GANTT = [
  { niveau: 0, sommaire: true, label: "PLANNING DES TRAVAUX A L'INJS", duree: "760 jrs", debut: "2025-12-15", fin: "2028-10-21" },
  { niveau: 1, sommaire: true, label: "Préparation et Installation de chantier", duree: "760 jrs", debut: "2025-12-15", fin: "2028-10-21" },
  { niveau: 2, sommaire: false, label: "Préparation de chantier", duree: "75 jrs", debut: "2025-12-15", fin: "2026-03-26" },
  { niveau: 2, sommaire: false, label: "Installation de chantier", duree: "75 jrs", debut: "2025-12-15", fin: "2026-03-26" },
  { niveau: 2, sommaire: false, label: "Nettoyage de livraison / OPR", duree: "30 jrs", debut: "2028-09-12", fin: "2028-10-21" },
  { niveau: 0, sommaire: true, label: "AMPHITHÉÂTRE", duree: "655 jrs", debut: "2026-03-26", fin: "2028-09-12" },
  { niveau: 1, sommaire: true, label: "Gros Œuvre (Rdc - Étage)", duree: "365 jrs", debut: "2026-03-26", fin: "2027-08-12" },
  { niveau: 2, sommaire: true, label: "Terrassement généraux", duree: "109 jrs", debut: "2026-03-26", fin: "2026-08-29" },
  { niveau: 3, sommaire: false, label: "Décapage de la terre végétale", duree: "8 jrs", debut: "2026-03-26", fin: "2026-04-07" },
  { niveau: 3, sommaire: false, label: "Implantation", duree: "4 jrs", debut: "2026-04-07", fin: "2026-04-13" },
  { niveau: 3, sommaire: false, label: "Fouille en rigole et en trou", duree: "30 jrs", debut: "2026-04-13", fin: "2026-05-28" },
  { niveau: 3, sommaire: false, label: "Remblai des fouilles", duree: "15 jrs", debut: "2026-07-08", fin: "2026-07-28" },
  { niveau: 3, sommaire: false, label: "Remblai compacté sous dallage", duree: "37 jrs", debut: "2026-07-08", fin: "2026-08-29" },
  { niveau: 2, sommaire: true, label: "Fondations et infrastructure", duree: "131 jrs", debut: "2026-04-07", fin: "2026-10-08" },
  { niveau: 3, sommaire: false, label: "Béton de propreté", duree: "5 jrs", debut: "2026-05-28", fin: "2026-06-04" },
  { niveau: 3, sommaire: false, label: "Semelle filante et isolée", duree: "21 jrs", debut: "2026-04-07", fin: "2026-05-07" },
  { niveau: 3, sommaire: false, label: "Maçonnerie soubassement en agglos 20 pleins", duree: "25 jrs", debut: "2026-06-04", fin: "2026-07-07" },
  { niveau: 3, sommaire: false, label: "Amorces de poteaux et raidisseurs", duree: "10 jrs", debut: "2026-05-07", fin: "2026-05-22" },
  { niveau: 3, sommaire: false, label: "Chainage bas", duree: "10 jrs", debut: "2026-07-08", fin: "2026-07-21" },
  { niveau: 3, sommaire: false, label: "Longrine et voile", duree: "15 jrs", debut: "2026-06-04", fin: "2026-06-24" },
  { niveau: 3, sommaire: false, label: "Dallage épaisseur 13 cm", duree: "30 jrs", debut: "2026-08-29", fin: "2026-10-08" },
  { niveau: 2, sommaire: true, label: "Ouvrages en superstructure", duree: "163 jrs", debut: "2026-10-08", fin: "2027-05-19" },
  { niveau: 3, sommaire: false, label: "Poteaux et raidisseurs RDC", duree: "21 jrs", debut: "2026-10-08", fin: "2026-11-05" },
  { niveau: 3, sommaire: false, label: "Poteaux et raidisseurs Étage", duree: "15 jrs", debut: "2027-02-17", fin: "2027-03-09" },
  { niveau: 3, sommaire: false, label: "Chainage haut RDC", duree: "10 jrs", debut: "2026-11-05", fin: "2026-11-18" },
  { niveau: 3, sommaire: false, label: "Chainage haut Étage", duree: "10 jrs", debut: "2027-03-09", fin: "2027-03-22" },
  { niveau: 3, sommaire: false, label: "Poutres RDC", duree: "21 jrs", debut: "2026-11-19", fin: "2026-12-16" },
  { niveau: 3, sommaire: false, label: "Poutres Étage", duree: "21 jrs", debut: "2027-02-17", fin: "2027-03-17" },
  { niveau: 3, sommaire: false, label: "Maçonnerie en Aggl. creux RDC", duree: "21 jrs", debut: "2027-02-17", fin: "2027-03-17" },
  { niveau: 3, sommaire: false, label: "Maçonnerie en Aggl. creux Étage", duree: "21 jrs", debut: "2027-04-19", fin: "2027-05-19" },
  { niveau: 2, sommaire: true, label: "Planchers et Enduits", duree: "174 jrs", debut: "2026-12-17", fin: "2027-08-12" },
  { niveau: 3, sommaire: false, label: "Planchers RDC", duree: "45 jrs", debut: "2026-12-17", fin: "2027-02-17" },
  { niveau: 3, sommaire: false, label: "Planchers Étage", duree: "45 jrs", debut: "2027-02-17", fin: "2027-04-19" },
  { niveau: 3, sommaire: false, label: "Escalier B.A, Emmarchements, Rampes", duree: "15 jrs", debut: "2027-04-19", fin: "2027-05-10" },
  { niveau: 3, sommaire: false, label: "Enduits Rdc et finitions", duree: "28 jrs", debut: "2027-05-19", fin: "2027-06-25" },
  { niveau: 3, sommaire: false, label: "Enduits Étage et finitions", duree: "35 jrs", debut: "2027-06-25", fin: "2027-08-12" },
  { niveau: 1, sommaire: true, label: "Second Œuvre Amphithéâtre", duree: "398 jrs", debut: "2027-03-17", fin: "2028-09-12" },
  { niveau: 2, sommaire: false, label: "Étanchéité", duree: "90 jrs", debut: "2027-07-10", fin: "2027-11-10" },
  { niveau: 2, sommaire: false, label: "Plomberie (Tuyauterie)", duree: "45 jrs", debut: "2027-03-17", fin: "2027-05-19" },
  { niveau: 2, sommaire: false, label: "Plomberie (Appareillage)", duree: "35 jrs", debut: "2027-11-15", fin: "2028-01-03" },
  { niveau: 2, sommaire: false, label: "Assainissement", duree: "45 jrs", debut: "2027-05-19", fin: "2027-07-19" },
  { niveau: 2, sommaire: false, label: "Électricité (tuyauterie et filerie)", duree: "60 jrs", debut: "2027-03-17", fin: "2027-06-08" },
  { niveau: 2, sommaire: false, label: "Électricité (Appareillage)", duree: "60 jrs", debut: "2028-02-18", fin: "2028-05-11" },
  { niveau: 2, sommaire: false, label: "Téléphonie - Informatique (Tuyauterie - filerie)", duree: "142 jrs", debut: "2027-03-17", fin: "2027-09-27" },
  { niveau: 2, sommaire: false, label: "Téléphonie - Informatique (Appareillage)", duree: "63 jrs", debut: "2027-11-15", fin: "2028-02-09" },
  { niveau: 2, sommaire: false, label: "Climatisation - Ventil.-Désenfumage (Tuyauterie)", duree: "45 jrs", debut: "2027-03-17", fin: "2027-05-19" },
  { niveau: 2, sommaire: false, label: "Climatisation - Ventil.-Désenfumage (Appareillage)", duree: "15 jrs", debut: "2027-11-15", fin: "2027-12-04" },
  { niveau: 2, sommaire: false, label: "Sécurité Incendie", duree: "32 jrs", debut: "2027-11-15", fin: "2027-12-29" },
  { niveau: 2, sommaire: false, label: "Menuiserie Aluminium", duree: "70 jrs", debut: "2027-08-12", fin: "2027-11-15" },
  { niveau: 2, sommaire: false, label: "Serrurerie", duree: "21 jrs", debut: "2027-08-12", fin: "2027-09-09" },
  { niveau: 2, sommaire: false, label: "Revêtements Durs", duree: "35 jrs", debut: "2027-09-28", fin: "2027-11-15" },
  { niveau: 2, sommaire: false, label: "Revêtements souples", duree: "15 jrs", debut: "2028-02-18", fin: "2028-03-09" },
  { niveau: 2, sommaire: false, label: "Menuiserie Bois", duree: "25 jrs", debut: "2027-11-15", fin: "2027-12-18" },
  { niveau: 2, sommaire: false, label: "Faux plafond", duree: "35 jrs", debut: "2027-08-12", fin: "2027-09-28" },
  { niveau: 2, sommaire: false, label: "Charpente Métallique", duree: "60 jrs", debut: "2027-04-19", fin: "2027-07-10" },
  { niveau: 2, sommaire: false, label: "Couverture", duree: "30 jrs", debut: "2027-07-10", fin: "2027-08-20" },
  { niveau: 2, sommaire: false, label: "Peinture", duree: "70 jrs", debut: "2027-11-15", fin: "2028-02-18" },
  { niveau: 2, sommaire: false, label: "Passage de piéton (pavé SIBM et bordure)", duree: "60 jrs", debut: "2028-02-18", fin: "2028-05-11" },
  { niveau: 2, sommaire: false, label: "Espace vert (terre végétale et engazonnement)", duree: "90 jrs", debut: "2028-05-11", fin: "2028-09-12" },
  { niveau: 0, sommaire: true, label: "BÂTIMENTS SPÉCIALISÉS", duree: "456,13 jrs", debut: "2026-01-24", fin: "2027-10-12" },
  { niveau: 1, sommaire: true, label: "Gros Œuvre (Rdc - Étages)", duree: "416,13 jrs", debut: "2026-01-24", fin: "2027-08-19" },
  { niveau: 2, sommaire: true, label: "Terrassement généraux", duree: "110,13 jrs", debut: "2026-01-24", fin: "2026-06-26" },
  { niveau: 3, sommaire: false, label: "Démolitions de 2 bâtiments et évacuation de gravats", duree: "5 jrs", debut: "2026-01-24", fin: "2026-01-30" },
  { niveau: 3, sommaire: false, label: "Implantation", duree: "5 jrs", debut: "2026-03-26", fin: "2026-04-02" },
  { niveau: 3, sommaire: false, label: "Décapage de la terre végétale", duree: "5 jrs", debut: "2026-04-02", fin: "2026-04-10" },
  { niveau: 3, sommaire: false, label: "Fouille en rigole et en trou", duree: "15 jrs", debut: "2026-04-10", fin: "2026-05-02" },
  { niveau: 3, sommaire: false, label: "Remblai des fouilles", duree: "15 jrs", debut: "2026-05-29", fin: "2026-06-18" },
  { niveau: 3, sommaire: false, label: "Remblai compacté sous dallage", duree: "21 jrs", debut: "2026-05-29", fin: "2026-06-26" },
  { niveau: 2, sommaire: true, label: "Fondations et infrastructure", duree: "360 jrs", debut: "2026-04-10", fin: "2027-08-19" },
  { niveau: 3, sommaire: false, label: "Béton de propreté", duree: "5 jrs", debut: "2026-05-02", fin: "2026-05-08" },
  { niveau: 3, sommaire: false, label: "Semelle filante et isolée", duree: "18 jrs", debut: "2026-04-10", fin: "2026-05-06" },
  { niveau: 3, sommaire: false, label: "Cuvette ascenseur", duree: "5 jrs", debut: "2026-05-09", fin: "2026-05-16" },
  { niveau: 3, sommaire: false, label: "Amorces de poteaux et raidisseurs", duree: "5 jrs", debut: "2026-05-06", fin: "2026-05-13" },
  { niveau: 3, sommaire: false, label: "Voile en infrastructure", duree: "7 jrs", debut: "2026-05-09", fin: "2026-05-19" },
  { niveau: 3, sommaire: false, label: "Maçonnerie soubassement en agglos 15 et 20 pleins", duree: "10 jrs", debut: "2026-05-13", fin: "2026-05-29" },
  { niveau: 3, sommaire: false, label: "Chainage bas", duree: "7 jrs", debut: "2026-05-29", fin: "2026-06-08" },
  { niveau: 3, sommaire: false, label: "Dallage épaisseur 13 cm", duree: "20 jrs", debut: "2026-06-08", fin: "2026-07-04" },
  { niveau: 3, sommaire: false, label: "Bêche et renfort sous dallage", duree: "5 jrs", debut: "2027-08-12", fin: "2027-08-19" },
  { niveau: 2, sommaire: true, label: "Ouvrages en superstructure", duree: "150 jrs", debut: "2026-07-04", fin: "2027-01-27" },
  { niveau: 3, sommaire: false, label: "Poteaux et raidisseurs RDC", duree: "15 jrs", debut: "2026-07-04", fin: "2026-07-24" },
  { niveau: 3, sommaire: false, label: "Poteaux et raidisseurs Étage 1", duree: "15 jrs", debut: "2026-10-29", fin: "2026-11-18" },
  { niveau: 3, sommaire: false, label: "Poteaux et raidisseurs Étage 2", duree: "15 jrs", debut: "2026-12-22", fin: "2027-01-13" },
  { niveau: 3, sommaire: false, label: "Chainage haut RDC", duree: "10 jrs", debut: "2026-07-24", fin: "2026-08-08" },
  { niveau: 3, sommaire: false, label: "Chainage haut Étage 1", duree: "10 jrs", debut: "2026-11-19", fin: "2026-12-02" },
  { niveau: 3, sommaire: false, label: "Chainage haut Étage 2", duree: "10 jrs", debut: "2026-11-19", fin: "2026-12-02" },
  { niveau: 3, sommaire: false, label: "Poutres RDC", duree: "15 jrs", debut: "2026-08-08", fin: "2026-08-31" },
  { niveau: 3, sommaire: false, label: "Poutres Étage 1", duree: "15 jrs", debut: "2026-10-29", fin: "2026-11-18" },
  { niveau: 3, sommaire: false, label: "Poutres Étage 2", duree: "15 jrs", debut: "2026-11-19", fin: "2026-12-09" },
  { niveau: 3, sommaire: false, label: "Cage d'ascenseur RDC", duree: "7 jrs", debut: "2026-07-04", fin: "2026-07-14" },
  { niveau: 3, sommaire: false, label: "Cage d'ascenseur Étage 1", duree: "7 jrs", debut: "2026-12-22", fin: "2027-01-02" },
  { niveau: 3, sommaire: false, label: "Cage d'ascenseur Étage 2", duree: "7 jrs", debut: "2026-12-17", fin: "2026-12-26" },
  { niveau: 3, sommaire: false, label: "Maçonnerie en Aggl. creux RDC", duree: "21 jrs", debut: "2026-10-29", fin: "2026-11-26" },
  { niveau: 3, sommaire: false, label: "Maçonnerie en Aggl. creux Étage 1", duree: "25 jrs", debut: "2026-12-23", fin: "2027-01-27" },
  { niveau: 3, sommaire: false, label: "Maçonnerie en Aggl. creux Étage 2", duree: "25 jrs", debut: "2026-12-17", fin: "2027-01-21" },
  { niveau: 2, sommaire: true, label: "Planchers et Enduits", duree: "205 jrs", debut: "2026-08-31", fin: "2027-06-05" },
  { niveau: 3, sommaire: false, label: "Planchers RDC", duree: "45 jrs", debut: "2026-08-31", fin: "2026-10-29" },
  { niveau: 3, sommaire: false, label: "Planchers Étage 1", duree: "40 jrs", debut: "2026-10-29", fin: "2026-12-22" },
  { niveau: 3, sommaire: false, label: "Planchers Étage 2", duree: "21 jrs", debut: "2026-11-19", fin: "2026-12-16" },
  { niveau: 3, sommaire: false, label: "Escalier B.A, Emmarchements, Rampes, Paillasse Rdc", duree: "15 jrs", debut: "2026-10-29", fin: "2026-11-18" },
  { niveau: 3, sommaire: false, label: "Escalier B.A, Emmarchements, Rampes, Socle placard Étage 1", duree: "15 jrs", debut: "2026-12-22", fin: "2027-01-13" },
  { niveau: 3, sommaire: false, label: "Escalier B.A, Emmarchements, Rampes, Socle placard Étage 2", duree: "15 jrs", debut: "2026-12-17", fin: "2027-01-08" },
  { niveau: 3, sommaire: false, label: "Enduits Rdc et finitions", duree: "45 jrs", debut: "2026-12-22", fin: "2027-02-22" },
  { niveau: 3, sommaire: false, label: "Enduits Étage 1 et finitions", duree: "45 jrs", debut: "2027-02-23", fin: "2027-04-24" },
  { niveau: 3, sommaire: false, label: "Enduits Étage 2 et finitions", duree: "30 jrs", debut: "2027-04-24", fin: "2027-06-05" },
  { niveau: 1, sommaire: true, label: "Second Œuvre Bâtiments Spécialisés", duree: "340 jrs", debut: "2026-07-04", fin: "2027-10-12" },
  { niveau: 2, sommaire: false, label: "Étanchéité Étage 1", duree: "15 jrs", debut: "2026-12-22", fin: "2027-01-13" },
  { niveau: 2, sommaire: false, label: "Étanchéité Étage 2", duree: "21 jrs", debut: "2027-01-08", fin: "2027-02-05" },
  { niveau: 2, sommaire: false, label: "Plomberie (Tuyauterie)", duree: "75 jrs", debut: "2026-07-04", fin: "2026-10-16" },
  { niveau: 2, sommaire: false, label: "Plomberie (Appareillage)", duree: "25 jrs", debut: "2027-05-15", fin: "2027-06-19" },
  { niveau: 2, sommaire: false, label: "Électricité (tuyauterie et filerie)", duree: "75 jrs", debut: "2026-07-04", fin: "2026-10-16" },
  { niveau: 2, sommaire: false, label: "Électricité (Appareillage)", duree: "30 jrs", debut: "2027-09-02", fin: "2027-10-12" },
  { niveau: 2, sommaire: false, label: "Téléphonie - Informatique (Tuyauterie - filerie)", duree: "90 jrs", debut: "2026-07-04", fin: "2026-11-05" },
  { niveau: 2, sommaire: false, label: "Téléphonie - Informatique (Appareillage)", duree: "21 jrs", debut: "2027-09-02", fin: "2027-09-29" },
  { niveau: 2, sommaire: false, label: "Climatisation - Ventil.-Désenfumage (Tuyauterie)", duree: "45 jrs", debut: "2026-07-04", fin: "2026-09-07" },
  { niveau: 2, sommaire: false, label: "Climatisation - Ventil.-Désenfumage (Appareillage)", duree: "21 jrs", debut: "2027-09-02", fin: "2027-09-29" },
  { niveau: 2, sommaire: false, label: "Sécurité Incendie", duree: "30 jrs", debut: "2026-07-04", fin: "2026-08-14" },
  { niveau: 2, sommaire: false, label: "Menuiserie Aluminium", duree: "75 jrs", debut: "2027-02-23", fin: "2027-06-05" },
  { niveau: 2, sommaire: false, label: "Serrurerie", duree: "21 jrs", debut: "2027-02-23", fin: "2027-03-22" },
  { niveau: 2, sommaire: false, label: "Revêtements Durs", duree: "60 jrs", debut: "2027-02-23", fin: "2027-05-15" },
  { niveau: 2, sommaire: false, label: "Menuiserie Bois", duree: "30 jrs", debut: "2027-05-15", fin: "2027-06-25" },
  { niveau: 2, sommaire: false, label: "Charpente Bois", duree: "15 jrs", debut: "2026-12-17", fin: "2027-01-08" },
  { niveau: 2, sommaire: false, label: "Couverture", duree: "15 jrs", debut: "2027-01-03", fin: "2027-01-28" },
  { niveau: 2, sommaire: false, label: "Peinture", duree: "80 jrs", debut: "2027-05-15", fin: "2027-09-01" },
];

const statutColor = (s) => ({ "En cours": "#2A7FC1", "Clôture": "#1E7D45", "Démarrage": "#F5A623", "En attente": "#888" }[s] || "#555");
// Taux de consommation budget d'un chantier (%) et seuil d'alerte applicable
// (seuil personnalisé du chantier si défini, sinon seuil global de l'app)
const ratioBudget = (c) => c.budget ? Math.round((c.depense / c.budget) * 100) : 0;
const seuilBudgetOf = (c, state) => (c.seuilBudget ?? state?.seuils?.budget ?? 80);
// Une alerte de chantier se déclenche seulement si l'alerte globale budget est
// activée ET que ce chantier précis n'a pas désactivé sa propre alerte
const alerteChantierActive = (c, state) => (state?.seuils?.budgetActif !== false) && (c.alerteActive !== false);
// Seuil budget exprimé soit en % (par défaut), soit en montant FCFA fixe
// (saisi directement par l'utilisateur) — c.seuilBudgetType vaut "montant"
// pour basculer sur un seuil en valeur absolue.
function chantierSeuilDepasse(c, state) {
  if (c.seuilBudgetType === "montant" && c.seuilBudgetMontant) {
    const seuilM = Number(c.seuilBudgetMontant); // exprimé en M FCFA, comme c.depense/c.budget
    return { depasse: c.depense >= seuilM, label: `${seuilM} M FCFA`, type: "montant", seuilValeur: seuilM };
  }
  const seuil = seuilBudgetOf(c, state);
  return { depasse: ratioBudget(c) >= seuil, label: `${seuil}%`, type: "pourcentage", seuilValeur: seuil };
}

// ─── COMPONENTS ───────────────────────────────────────────────────────

function ProgressBar({ value, color, height = 8 }) {
  return (
    <div style={{ background: "#E2E8F0", borderRadius: 99, height, overflow: "hidden" }}>
      <div style={{
        width: `${value}%`, height: "100%", borderRadius: 99,
        background: color || progressColor(value),
        transition: "width 0.6s ease"
      }} />
    </div>
  );
}

function Badge({ label, color }) {
  return (
    <span style={{
      background: color + "20", color, border: `1px solid ${color}40`,
      borderRadius: 99, padding: "2px 10px", fontSize: 11, fontWeight: 700, letterSpacing: 0.5
    }}>{label}</span>
  );
}

function KpiCard({ kpi }) {
  return (
    <div style={{
      background: "#fff", borderRadius: 12, padding: "20px 22px",
      borderLeft: `4px solid ${kpi.color}`, boxShadow: "0 2px 12px rgba(0,0,0,0.06)",
      display: "flex", flexDirection: "column", gap: 6
    }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
        <span style={{ fontSize: 22 }}>{kpi.icon}</span>
        <span style={{ color: kpi.color, fontSize: 11, fontWeight: 700, background: kpi.color + "15", padding: "2px 8px", borderRadius: 99 }}>
          {kpi.delta}
        </span>
      </div>
      <div style={{ fontSize: 28, fontWeight: 800, color: COLORS.navy, lineHeight: 1 }}>{kpi.value}</div>
      <div style={{ fontSize: 12, color: "#64748B", fontWeight: 500 }}>{kpi.label}</div>
    </div>
  );
}

const CHART_PALETTE = [COLORS.lightBlue, COLORS.amber, COLORS.green, COLORS.red, "#8B5CF6", "#0EA5E9", "#EC4899", "#64748B"];

// ─── Graphique circulaire (donut) — 100% SVG, sans dépendance externe ──
function DonutChart({ data, size = 150, thickness = 20, title }) {
  const total = data.reduce((a, d) => a + d.value, 0);
  const r = (size - thickness) / 2;
  const c = 2 * Math.PI * r;
  let cumul = 0;
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 18, flexWrap: "wrap" }}>
      <svg width={size} height={size} viewBox={`0 0 ${size} ${size}`}>
        <g transform={`rotate(-90 ${size / 2} ${size / 2})`}>
          <circle cx={size / 2} cy={size / 2} r={r} fill="none" stroke="#EEF2F6" strokeWidth={thickness} />
          {total > 0 && data.map((d, i) => {
            const frac = d.value / total;
            const dash = frac * c;
            const offset = -cumul * c;
            cumul += frac;
            return (
              <circle key={i} cx={size / 2} cy={size / 2} r={r} fill="none"
                stroke={d.color || CHART_PALETTE[i % CHART_PALETTE.length]} strokeWidth={thickness}
                strokeDasharray={`${dash} ${c - dash}`} strokeDashoffset={offset} strokeLinecap="butt" />
            );
          })}
        </g>
        <text x="50%" y="47%" textAnchor="middle" fontSize={16} fontWeight={800} fill={COLORS.navy}>{total > 0 ? total.toLocaleString("fr-FR") : "0"}</text>
        <text x="50%" y="60%" textAnchor="middle" fontSize={9} fill="#94A3B8">{title || "Total"}</text>
      </svg>
      <div style={{ display: "flex", flexDirection: "column", gap: 6, minWidth: 130 }}>
        {data.map((d, i) => (
          <div key={i} style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 11 }}>
            <span style={{ width: 9, height: 9, borderRadius: 3, background: d.color || CHART_PALETTE[i % CHART_PALETTE.length], flexShrink: 0 }} />
            <span style={{ color: "#475569", flex: 1 }}>{d.label}</span>
            <span style={{ fontWeight: 700, color: COLORS.navy }}>{total > 0 ? Math.round((d.value / total) * 100) : 0}%</span>
          </div>
        ))}
      </div>
    </div>
  );
}

// ─── Graphique en barres groupées — 100% SVG ───────────────────────────
function GroupedBarChart({ data, series, height = 200, valueFormatter }) {
  const maxVal = Math.max(1, ...data.flatMap(d => series.map(s => d[s.key] || 0)));
  const barW = 14, groupGap = 26, groupW = series.length * barW + 8;
  const chartW = data.length * (groupW + groupGap);
  const fmt = valueFormatter || (v => v.toLocaleString("fr-FR"));
  return (
    <div style={{ overflowX: "auto" }}>
      <svg width={Math.max(chartW, 260)} height={height + 34} viewBox={`0 0 ${Math.max(chartW, 260)} ${height + 34}`}>
        <line x1="0" y1={height} x2={Math.max(chartW, 260)} y2={height} stroke="#E2E8F0" strokeWidth="1" />
        {data.map((d, gi) => (
          <g key={gi} transform={`translate(${gi * (groupW + groupGap) + groupGap / 2}, 0)`}>
            {series.map((s, si) => {
              const v = d[s.key] || 0;
              const h = (v / maxVal) * (height - 10);
              return (
                <g key={si}>
                  <rect x={si * (barW + 4)} y={height - h} width={barW} height={h} rx={3} fill={s.color} />
                  <title>{`${s.name}: ${fmt(v)}`}</title>
                </g>
              );
            })}
            <text x={(groupW - 8) / 2} y={height + 16} textAnchor="middle" fontSize={9} fill="#64748B">
              {d.label.length > 12 ? d.label.slice(0, 11) + "…" : d.label}
            </text>
          </g>
        ))}
      </svg>
      <div style={{ display: "flex", gap: 16, marginTop: 4, flexWrap: "wrap" }}>
        {series.map((s, i) => (
          <div key={i} style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 11, color: "#475569" }}>
            <span style={{ width: 9, height: 9, borderRadius: 3, background: s.color }} />{s.name}
          </div>
        ))}
      </div>
    </div>
  );
}

// ─── Graphique en courbe (ligne) — 100% SVG ────────────────────────────
function LineChartSVG({ data, height = 160, color, unit = "%" }) {
  const w = Math.max(280, data.length * 70);
  const maxVal = Math.max(100, ...data.map(d => d.value));
  const stepX = data.length > 1 ? (w - 30) / (data.length - 1) : 0;
  const points = data.map((d, i) => {
    const x = 20 + i * stepX;
    const y = height - 24 - (d.value / maxVal) * (height - 40);
    return { x, y, ...d };
  });
  const path = points.map((p, i) => `${i === 0 ? "M" : "L"} ${p.x} ${p.y}`).join(" ");
  const areaPath = `${path} L ${points[points.length - 1]?.x || 0} ${height - 24} L ${points[0]?.x || 0} ${height - 24} Z`;
  const lineColor = color || COLORS.lightBlue;
  return (
    <div style={{ overflowX: "auto" }}>
      <svg width={w} height={height} viewBox={`0 0 ${w} ${height}`}>
        <line x1="0" y1={height - 24} x2={w} y2={height - 24} stroke="#E2E8F0" strokeWidth="1" />
        {points.length > 1 && <path d={areaPath} fill={lineColor + "18"} stroke="none" />}
        {points.length > 1 && <path d={path} fill="none" stroke={lineColor} strokeWidth="2.5" strokeLinejoin="round" strokeLinecap="round" />}
        {points.map((p, i) => (
          <g key={i}>
            <circle cx={p.x} cy={p.y} r={4} fill="#fff" stroke={lineColor} strokeWidth="2.5" />
            <text x={p.x} y={p.y - 10} textAnchor="middle" fontSize={10} fontWeight={700} fill={COLORS.navy}>{p.value}{unit}</text>
            <text x={p.x} y={height - 8} textAnchor="middle" fontSize={9} fill="#64748B">
              {p.label.length > 10 ? p.label.slice(0, 9) + "…" : p.label}
            </text>
          </g>
        ))}
      </svg>
    </div>
  );
}

function SidebarItem({ icon, label, active, onClick, badge }) {
  return (
    <div onClick={onClick} style={{
      display: "flex", alignItems: "center", gap: 12, padding: "10px 16px",
      borderRadius: 8, cursor: "pointer", margin: "1px 0",
      background: active ? COLORS.amber + "20" : "transparent",
      borderLeft: active ? `3px solid ${COLORS.amber}` : "3px solid transparent",
      color: active ? COLORS.amber : "#94A3B8",
      transition: "all 0.2s",
    }}>
      <span style={{ fontSize: 17, minWidth: 20, textAlign: "center" }}>{icon}</span>
      <span style={{ fontSize: 13, fontWeight: active ? 700 : 500, flex: 1 }}>{label}</span>
      {badge && <span style={{ background: COLORS.red, color: "#fff", borderRadius: 99, fontSize: 10, padding: "1px 6px", fontWeight: 700 }}>{badge}</span>}
    </div>
  );
}

// ─── NOUVEAU CHANTIER MODAL ───────────────────────────────────────────
const STEPS = [
  { id: 1, label: "Identification",  icon: "📋" },
  { id: 2, label: "Localisation",    icon: "📍" },
  { id: 3, label: "Budget & Délais", icon: "💰" },
  { id: 4, label: "Équipe",          icon: "👷" },
  { id: 5, label: "Modules",         icon: "⚙️" },
  { id: 6, label: "DQE",             icon: "📐" },
  { id: 7, label: "Confirmation",    icon: "✅" },
];

// Modules disponibles par chantier — chacun peut être activé ou désactivé
// indépendamment. DQE en particulier structure toute la gestion budgétaire.
const MODULES_CHANTIER = [
  { id: "dqe",       label: "DQE",             desc: "Décomposition du Quantitatif et des Estimatifs — structure le budget ligne par ligne. Module central recommandé.",  icon: "📐", defaut: true,  critique: true  },
  { id: "planning",  label: "Planning",         desc: "Planification des tâches, suivi d'avancement et alertes de retard.",                                               icon: "📅", defaut: true,  critique: false },
  { id: "stocks",    label: "Stocks",           desc: "Gestion des matériaux (ciment, fer, sable…) et matériels (outils, EPI) affectés au chantier.",                   icon: "📦", defaut: true,  critique: false },
  { id: "caisse",    label: "Caisse",           desc: "Caisse de chantier gérée par le commis — approvisionnements, dépenses courantes, retour en fin de chantier.",     icon: "💰", defaut: true,  critique: false },
  { id: "journal",   label: "Journal",          desc: "Publication de photos et observations par conducteur de travaux et commis — travaux, incidents, réceptions.",      icon: "📸", defaut: true,  critique: false },
  { id: "equipes",   label: "Équipes",          desc: "Gestion des équipes, pointage quotidien et suivi des effectifs.",                                                   icon: "👥", defaut: true,  critique: false },
  { id: "logistique",label: "Logistique",       desc: "Suivi des engins (CAT, bétonnière, grue…) et véhicules affectés — carburant, mécanique, durée de travail.",      icon: "🚜", defaut: false, critique: false },
  { id: "hse",       label: "Qualité & HSE",    desc: "Suivi des incidents, audits de sécurité et indicateurs qualité.",                                                   icon: "⛑️", defaut: true,  critique: false },
  { id: "depenses",  label: "Dépenses",         desc: "Enregistrement et suivi de toutes les dépenses affectées au chantier.",                                            icon: "💸", defaut: true,  critique: false },
  { id: "documents", label: "Documents",        desc: "Gestion documentaire — plans, contrats, PV de réception, attestations.",                                           icon: "📁", defaut: false, critique: false },
  { id: "transferts",label: "Transferts stock", desc: "Transferts de matériaux ou d'outillage entre chantiers.",                                                          icon: "🔄", defaut: false, critique: false },
  { id: "repli",     label: "Repli de chantier",desc: "Rapatriement des stocks restants à l'entrepôt central en fin de chantier.",                                       icon: "🏭", defaut: true,  critique: false },
];

const CHEFS = ["Konan B.", "Ouattara M.", "Diallo K.", "Traoré F.", "Bamba A.", "Coulibaly R.", "Yao E.", "Sanogo D.", "Kouadio A."];
const TYPES = ["Bâtiment résidentiel", "Bâtiment commercial", "Infrastructure routière", "Ouvrage d'art", "Établissement public", "Génie civil", "Pénitentiaire", "Sportif", "Scolaire", "Sanitaire", "Autre"];
const STATUTS_INIT = ["Démarrage", "En cours"];

function NouveauChantierModal({ onClose, onSave }) {
  const { creerChantier, importerDQE } = useAppData();
  const [step, setStep] = useState(1);
  const [form, setForm] = useState({
    nom: "", type: "", description: "",
    lieu: "", ville: "", region: "", coordonnees: "",
    budget: "", deviseB: "FCFA", dateDebut: "", dateFin: "", statut: "Démarrage",
    chef: "", equipeInitiale: "", sousTraitant: "",
    logo: null,
    modules: Object.fromEntries(MODULES_CHANTIER.map(m => [m.id, m.defaut])),
    dqeChapitres: [], dqeFileName: "", dqeFileType: null,
  });
  const [errors, setErrors] = useState({});
  const [saving, setSaving] = useState(false);
  const [saved, setSaved] = useState(false);
  const [dqeParsing, setDqeParsing] = useState(false);
  const [dqeDragOver, setDqeDragOver] = useState(false);
  const dqeFileRef = useRef(null);

  const set = (k, v) => setForm(f => ({ ...f, [k]: v }));
  const toggleModule = (id) => setForm(f => ({ ...f, modules: { ...f.modules, [id]: !f.modules[id] } }));
  const modulesActifs = MODULES_CHANTIER.filter(m => form.modules[m.id]);

  const validateStep = () => {
    const e = {};
    if (step === 1) {
      if (!form.nom.trim()) e.nom = "Le nom est requis";
      if (!form.type) e.type = "Choisissez un type";
    }
    if (step === 2) {
      if (!form.lieu.trim()) e.lieu = "L'adresse est requise";
      if (!form.ville.trim()) e.ville = "La ville est requise";
    }
    if (step === 3) {
      if (!form.budget || isNaN(form.budget)) e.budget = "Budget invalide";
      if (!form.dateDebut) e.dateDebut = "Date de début requise";
      if (!form.dateFin) e.dateFin = "Date de fin requise";
    }
    if (step === 4) {
      if (!form.chef) e.chef = "Désignez un chef de chantier";
    }
    setErrors(e);
    return Object.keys(e).length === 0;
  };

  const next = () => { if (validateStep()) setStep(s => Math.min(s + 1, 7)); };
  const prev = () => setStep(s => Math.max(s - 1, 1));

  // Import du DQE directement depuis l'assistant de création — mêmes
  // parseurs (simulés côté client) que le module DQE existant, pour que le
  // résultat soit strictement identique à un import fait après coup depuis
  // la fiche chantier.
  const handleDqeFile = (f) => {
    if (!f) return;
    const ext = f.name.split(".").pop().toLowerCase();
    if (!["xlsx", "xls", "csv", "pdf"].includes(ext)) return;
    const fileType = ["xlsx", "xls", "csv"].includes(ext) ? "excel" : "pdf";
    setDqeParsing(true);
    setTimeout(() => {
      const result = fileType === "excel" ? parseExcelFile(f, form.nom || "—") : parsePDFFile(f, form.nom || "—");
      setForm(fm => ({ ...fm, dqeChapitres: result, dqeFileName: f.name, dqeFileType: fileType }));
      setDqeParsing(false);
    }, 1200);
  };
  const handleDqeDrop = (e) => { e.preventDefault(); setDqeDragOver(false); handleDqeFile(e.dataTransfer.files[0]); };
  const clearDqe = () => setForm(fm => ({ ...fm, dqeChapitres: [], dqeFileName: "", dqeFileType: null }));

  const dqeTotalLignes = form.dqeChapitres.reduce((s, ch) => s + ch.lignes.length, 0);
  const dqeTotalMontant = form.dqeChapitres.reduce((s, ch) => s + ch.lignes.reduce((ls, l) => ls + l.qte_marche * l.pu, 0), 0);

  const handleSave = () => {
    setSaving(true);
    setTimeout(() => {
      setSaving(false);
      setSaved(true);
      creerChantier(form);
      if (form.dqeChapitres.length > 0) {
        importerDQE({
          chantier: form.nom,
          parsed: form.dqeChapitres,
          nomFichier: form.dqeFileName || "DQE initial",
          fileType: form.dqeFileType || "excel",
        });
      }
      setTimeout(() => { onSave && onSave(form); onClose(); }, 1400);
    }, 1200);
  };

  const inp = (label, key, type = "text", placeholder = "", required = false) => (
    <div style={{ marginBottom: 14 }}>
      <label style={{ fontSize: 12, fontWeight: 600, color: "#475569", display: "block", marginBottom: 5 }}>
        {label}{required && <span style={{ color: COLORS.red }}> *</span>}
      </label>
      <input type={type} value={form[key]} onChange={e => set(key, e.target.value)} placeholder={placeholder}
        style={{
          width: "100%", padding: "10px 12px", border: `1px solid ${errors[key] ? COLORS.red : "#E2E8F0"}`,
          borderRadius: 8, fontSize: 13, outline: "none", boxSizing: "border-box",
          background: errors[key] ? "#FFF5F5" : "#fff", transition: "border-color 0.2s",
        }}
        onFocus={e => e.target.style.borderColor = COLORS.amber}
        onBlur={e => e.target.style.borderColor = errors[key] ? COLORS.red : "#E2E8F0"}
      />
      {errors[key] && <div style={{ fontSize: 11, color: COLORS.red, marginTop: 3 }}>⚠ {errors[key]}</div>}
    </div>
  );

  const sel = (label, key, options, required = false) => (
    <div style={{ marginBottom: 14 }}>
      <label style={{ fontSize: 12, fontWeight: 600, color: "#475569", display: "block", marginBottom: 5 }}>
        {label}{required && <span style={{ color: COLORS.red }}> *</span>}
      </label>
      <select value={form[key]} onChange={e => set(key, e.target.value)}
        style={{
          width: "100%", padding: "10px 12px", border: `1px solid ${errors[key] ? COLORS.red : "#E2E8F0"}`,
          borderRadius: 8, fontSize: 13, outline: "none", background: "#fff", cursor: "pointer", boxSizing: "border-box",
        }}>
        <option value="">— Sélectionner —</option>
        {options.map(o => <option key={o} value={o}>{o}</option>)}
      </select>
      {errors[key] && <div style={{ fontSize: 11, color: COLORS.red, marginTop: 3 }}>⚠ {errors[key]}</div>}
    </div>
  );

  const stepContent = {
    1: (
      <div>
        <div style={{ background: "#F8FAFC", borderRadius: 10, padding: "14px 16px", marginBottom: 18, borderLeft: `4px solid ${COLORS.amber}` }}>
          <div style={{ fontSize: 12, color: "#64748B", lineHeight: 1.6 }}>
            Renseignez les informations de base du nouveau chantier. Ces données seront visibles sur tous les tableaux de bord.
          </div>
        </div>
        {inp("Nom du chantier", "nom", "text", "Ex : Résidence Les Acacias Phase 3", true)}
        {sel("Type de chantier", "type", TYPES, true)}
        <div style={{ marginBottom: 14 }}>
          <label style={{ fontSize: 12, fontWeight: 600, color: "#475569", display: "block", marginBottom: 5 }}>Description</label>
          <textarea value={form.description} onChange={e => set("description", e.target.value)}
            placeholder="Description courte du projet..." rows={3}
            style={{ width: "100%", padding: "10px 12px", border: "1px solid #E2E8F0", borderRadius: 8, fontSize: 13, outline: "none", resize: "vertical", boxSizing: "border-box", fontFamily: "inherit" }}
            onFocus={e => e.target.style.borderColor = COLORS.amber}
            onBlur={e => e.target.style.borderColor = "#E2E8F0"} />
        </div>
        {sel("Statut initial", "statut", STATUTS_INIT, true)}
      </div>
    ),
    2: (
      <div>
        {inp("Adresse / Site", "lieu", "text", "Ex : Lot 45, Zone Industrielle Zone 4", true)}
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
          <div>
            {inp("Ville", "ville", "text", "Ex : Abidjan", true)}
          </div>
          <div>
            {inp("Région / Département", "region", "text", "Ex : Lagunes")}
          </div>
        </div>
        {inp("Coordonnées GPS (optionnel)", "coordonnees", "text", "Ex : 5.3484, -4.0167")}
        <div style={{ background: "#F0F4F8", borderRadius: 10, padding: 14, marginTop: 4 }}>
          <div style={{ fontSize: 12, color: "#64748B", marginBottom: 8, fontWeight: 600 }}>📍 Aperçu de localisation</div>
          <div style={{ background: "#E2E8F0", borderRadius: 8, height: 100, display: "flex", alignItems: "center", justifyContent: "center", color: "#94A3B8", fontSize: 13 }}>
            {form.ville ? `📌 ${form.lieu || "—"}, ${form.ville}` : "Renseignez la ville pour voir l'aperçu"}
          </div>
        </div>
      </div>
    ),
    3: (
      <div>
        <div style={{ display: "grid", gridTemplateColumns: "2fr 1fr", gap: 12 }}>
          <div>
            {inp("Budget prévisionnel", "budget", "number", "Ex : 450000000", true)}
          </div>
          <div>
            {sel("Devise", "deviseB", ["FCFA", "EUR", "USD"])}
          </div>
        </div>
        {form.budget && !isNaN(form.budget) && (
          <div style={{ background: COLORS.amber + "15", border: `1px solid ${COLORS.amber}40`, borderRadius: 8, padding: "10px 14px", marginBottom: 14, fontSize: 13, color: COLORS.navy, fontWeight: 600 }}>
            💰 {Number(form.budget).toLocaleString("fr-FR")} {form.deviseB}
          </div>
        )}
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
          <div>{inp("Date de début", "dateDebut", "date", "", true)}</div>
          <div>{inp("Date de fin prévisionnelle", "dateFin", "date", "", true)}</div>
        </div>
        {form.dateDebut && form.dateFin && new Date(form.dateFin) > new Date(form.dateDebut) && (
          <div style={{ background: "#F0FDF4", border: "1px solid #BBF7D0", borderRadius: 8, padding: "10px 14px", fontSize: 12, color: COLORS.green, fontWeight: 600 }}>
            📅 Durée : {Math.round((new Date(form.dateFin) - new Date(form.dateDebut)) / (1000 * 60 * 60 * 24 * 30))} mois
          </div>
        )}
      </div>
    ),
    4: (
      <div>
        {sel("Chef de chantier", "chef", CHEFS, true)}
        {inp("Effectif initial prévu", "equipeInitiale", "number", "Ex : 15")}
        {inp("Sous-traitant principal (optionnel)", "sousTraitant", "text", "Ex : SOGEBAT SARL")}
      </div>
    ),
    5: (
      <div>
        <div style={{ background: "#F0F9FF", borderRadius: 10, padding: "12px 16px", marginBottom: 18, borderLeft: `4px solid ${COLORS.lightBlue}` }}>
          <div style={{ fontSize: 13, fontWeight: 700, color: COLORS.navy, marginBottom: 4 }}>⚙️ Modules à activer sur ce chantier</div>
          <div style={{ fontSize: 12, color: "#64748B", lineHeight: 1.6 }}>
            Choisissez les modules à activer. Vous pourrez les modifier ultérieurement depuis la fiche du chantier.
            Les modules marqués <strong style={{ color: COLORS.amber }}>essentiels</strong> structurent la gestion budgétaire et opérationnelle.
          </div>
        </div>

        {/* Boutons tout activer / désactiver */}
        <div style={{ display: "flex", gap: 8, marginBottom: 14 }}>
          <button onClick={() => setForm(f => ({ ...f, modules: Object.fromEntries(MODULES_CHANTIER.map(m => [m.id, true])) }))}
            style={{ padding: "6px 14px", border: `1px solid ${COLORS.green}`, borderRadius: 7, background: "#F0FDF4", color: COLORS.green, fontSize: 11, fontWeight: 700, cursor: "pointer" }}>
            ✅ Tout activer
          </button>
          <button onClick={() => setForm(f => ({ ...f, modules: Object.fromEntries(MODULES_CHANTIER.map(m => [m.id, m.critique])) }))}
            style={{ padding: "6px 14px", border: `1px solid #E2E8F0`, borderRadius: 7, background: "#F8FAFC", color: "#64748B", fontSize: 11, fontWeight: 600, cursor: "pointer" }}>
            Essentiels seulement
          </button>
        </div>

        <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
          {MODULES_CHANTIER.map(m => (
            <div key={m.id} onClick={() => toggleModule(m.id)}
              style={{ display: "flex", alignItems: "center", gap: 12, padding: "12px 14px", borderRadius: 10, border: `1.5px solid ${form.modules[m.id] ? (m.critique ? COLORS.amber : COLORS.lightBlue) : "#E2E8F0"}`, background: form.modules[m.id] ? (m.critique ? "#FFFBEB" : "#F0F9FF") : "#F8FAFC", cursor: "pointer", transition: "all 0.15s" }}>
              {/* Toggle */}
              <div style={{ width: 36, height: 20, borderRadius: 99, background: form.modules[m.id] ? (m.critique ? COLORS.amber : COLORS.lightBlue) : "#CBD5E1", position: "relative", flexShrink: 0, transition: "background 0.2s" }}>
                <div style={{ position: "absolute", top: 2, left: form.modules[m.id] ? 18 : 2, width: 16, height: 16, borderRadius: "50%", background: "#fff", transition: "left 0.2s", boxShadow: "0 1px 3px rgba(0,0,0,0.15)" }} />
              </div>
              {/* Icône + texte */}
              <span style={{ fontSize: 18 }}>{m.icon}</span>
              <div style={{ flex: 1 }}>
                <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
                  <span style={{ fontSize: 13, fontWeight: 700, color: form.modules[m.id] ? COLORS.navy : "#94A3B8" }}>{m.label}</span>
                  {m.critique && <span style={{ fontSize: 10, fontWeight: 700, color: COLORS.amber, background: "#FFFBEB", border: `1px solid ${COLORS.amber}40`, borderRadius: 99, padding: "1px 7px" }}>Essentiel</span>}
                </div>
                <div style={{ fontSize: 11, color: "#94A3B8", marginTop: 2, lineHeight: 1.4 }}>{m.desc}</div>
              </div>
            </div>
          ))}
        </div>

        <div style={{ marginTop: 12, padding: "10px 14px", background: "#F8FAFC", borderRadius: 8, fontSize: 11, color: "#64748B" }}>
          {modulesActifs.length} module(s) activé(s) · {MODULES_CHANTIER.length - modulesActifs.length} désactivé(s)
        </div>
      </div>
    ),
    6: (
      <div>
        {!form.modules.dqe ? (
          <div style={{ background: "#FEF2F2", border: `1px solid ${COLORS.red}`, borderRadius: 10, padding: "14px 16px" }}>
            <div style={{ fontSize: 13, fontWeight: 700, color: COLORS.red, marginBottom: 6 }}>⚠️ Module DQE désactivé</div>
            <div style={{ fontSize: 12, color: "#64748B", lineHeight: 1.6, marginBottom: 10 }}>
              Le module DQE n'est pas activé pour ce chantier — impossible d'importer un devis quantitatif estimatif maintenant. Vous pouvez revenir à l'étape « Modules » pour l'activer, ou passer cette étape et l'importer plus tard depuis la fiche chantier.
            </div>
            <button onClick={() => setStep(5)} style={{ padding: "8px 16px", background: COLORS.navy, color: "#fff", border: "none", borderRadius: 8, fontWeight: 700, fontSize: 12, cursor: "pointer" }}>
              ← Retour aux modules
            </button>
          </div>
        ) : (
          <>
            <div style={{ background: "#F0F9FF", borderRadius: 10, padding: "12px 16px", marginBottom: 18, borderLeft: `4px solid ${COLORS.lightBlue}` }}>
              <div style={{ fontSize: 13, fontWeight: 700, color: COLORS.navy, marginBottom: 4 }}>📐 Devis Quantitatif Estimatif (DQE)</div>
              <div style={{ fontSize: 12, color: "#64748B", lineHeight: 1.6 }}>
                Importez dès maintenant le DQE du chantier — il alimentera automatiquement le budget par ligne, l'avancement et le module Planning (génération depuis le DQE). Cette étape est facultative : vous pourrez toujours l'importer plus tard depuis le module DQE.
              </div>
            </div>

            {form.dqeChapitres.length === 0 && !dqeParsing && (
              <div
                onDragOver={e => { e.preventDefault(); setDqeDragOver(true); }}
                onDragLeave={() => setDqeDragOver(false)}
                onDrop={handleDqeDrop}
                onClick={() => dqeFileRef.current?.click()}
                style={{
                  border: `2px dashed ${dqeDragOver ? COLORS.amber : "#CBD5E1"}`, borderRadius: 14, padding: "32px 20px",
                  textAlign: "center", cursor: "pointer", background: dqeDragOver ? COLORS.amber + "08" : "#FAFBFC", marginBottom: 16
                }}>
                <input ref={dqeFileRef} type="file" accept=".xlsx,.xls,.csv,.pdf" style={{ display: "none" }} onChange={e => handleDqeFile(e.target.files?.[0])} />
                <div style={{ fontSize: 36, marginBottom: 10 }}>📂</div>
                <div style={{ fontSize: 13, fontWeight: 700, color: COLORS.navy, marginBottom: 4 }}>Glissez le fichier DQE ici, ou cliquez</div>
                <div style={{ fontSize: 11, color: "#64748B" }}>Excel (.xlsx, .xls, .csv) ou PDF</div>
              </div>
            )}

            {dqeParsing && (
              <div style={{ textAlign: "center", padding: "30px 0" }}>
                <div style={{ fontSize: 36, marginBottom: 12 }}>⏳</div>
                <div style={{ fontSize: 13, fontWeight: 700, color: COLORS.navy }}>Lecture du fichier DQE…</div>
              </div>
            )}

            {form.dqeChapitres.length > 0 && !dqeParsing && (
              <div>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", background: "#F0FDF4", border: `1px solid ${COLORS.green}`, borderRadius: 8, padding: "10px 14px", marginBottom: 14 }}>
                  <div style={{ fontSize: 12.5, color: COLORS.green, fontWeight: 700 }}>
                    ✅ {form.dqeFileName} — {form.dqeChapitres.length} chapitre(s), {dqeTotalLignes} ligne(s), {(dqeTotalMontant / 1000000).toFixed(1)} M {form.deviseB}
                  </div>
                  <button onClick={clearDqe} style={{ background: "none", border: "1px solid #E2E8F0", borderRadius: 6, padding: "4px 10px", fontSize: 11, cursor: "pointer", color: "#64748B" }}>Changer</button>
                </div>
                <div style={{ maxHeight: 220, overflow: "auto", border: "1px solid #E2E8F0", borderRadius: 8 }}>
                  {form.dqeChapitres.map((ch, ci) => {
                    const mntCh = ch.lignes.reduce((s, l) => s + l.qte_marche * l.pu, 0);
                    return (
                      <div key={ci} style={{ padding: "10px 14px", borderTop: ci > 0 ? "1px solid #F1F5F9" : "none" }}>
                        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                          <span style={{ fontSize: 12.5, fontWeight: 700, color: COLORS.navy }}>📂 {ch.chapitre}</span>
                          <span style={{ fontSize: 11.5, color: "#64748B" }}>{ch.lignes.length} lignes · {(mntCh / 1000000).toFixed(2)} M {form.deviseB}</span>
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            )}
          </>
        )}
      </div>
    ),
    7: (
      <div>
        {saved ? (
          <div style={{ textAlign: "center", padding: "30px 0" }}>
            <div style={{ fontSize: 56, marginBottom: 16 }}>✅</div>
            <div style={{ fontSize: 18, fontWeight: 800, color: COLORS.green, marginBottom: 8 }}>Chantier créé avec succès !</div>
            <div style={{ fontSize: 13, color: "#64748B" }}>Redirection vers la fiche chantier…</div>
          </div>
        ) : (
          <div>
            <div style={{ background: "#F8FAFC", borderRadius: 12, padding: 18, marginBottom: 14 }}>
              <div style={{ fontSize: 13, fontWeight: 700, color: COLORS.navy, marginBottom: 14 }}>Récapitulatif du chantier</div>
              {[
                ["Nom", form.nom || "—"],
                ["Type", form.type || "—"],
                ["Localisation", [form.lieu, form.ville].filter(Boolean).join(", ") || "—"],
                ["Budget", form.budget ? `${Number(form.budget).toLocaleString("fr-FR")} ${form.deviseB}` : "—"],
                ["Période", form.dateDebut && form.dateFin ? `${form.dateDebut} → ${form.dateFin}` : "—"],
                ["Chef de chantier", form.chef || "—"],
                ["Effectif prévu", form.equipeInitiale || "—"],
                ["Statut", form.statut],
              ].map(([l, v], i) => (
                <div key={i} style={{ display: "flex", justifyContent: "space-between", padding: "7px 0", borderBottom: i < 7 ? "1px solid #E2E8F0" : "none" }}>
                  <span style={{ fontSize: 12, color: "#94A3B8" }}>{l}</span>
                  <span style={{ fontSize: 12, fontWeight: 600, color: COLORS.navy, maxWidth: 220, textAlign: "right" }}>{v}</span>
                </div>
              ))}
            </div>

            {/* Modules activés */}
            <div style={{ background: "#F0FDF4", border: `1px solid ${COLORS.green}30`, borderRadius: 10, padding: "12px 16px", marginBottom: 14 }}>
              <div style={{ fontSize: 12, fontWeight: 700, color: COLORS.navy, marginBottom: 8 }}>⚙️ Modules activés ({modulesActifs.length})</div>
              <div style={{ display: "flex", flexWrap: "wrap", gap: 6 }}>
                {modulesActifs.map(m => (
                  <span key={m.id} style={{ padding: "3px 10px", borderRadius: 99, background: m.critique ? "#FFF8E8" : "#fff", border: `1px solid ${m.critique ? COLORS.amber : COLORS.lightBlue}`, fontSize: 11, fontWeight: 600, color: m.critique ? COLORS.amber : COLORS.lightBlue }}>
                    {m.icon} {m.label}
                  </span>
                ))}
              </div>
              {MODULES_CHANTIER.filter(m => !form.modules[m.id]).length > 0 && (
                <div style={{ marginTop: 8, fontSize: 11, color: "#94A3B8" }}>
                  Désactivés : {MODULES_CHANTIER.filter(m => !form.modules[m.id]).map(m => m.label).join(", ")}
                </div>
              )}
            </div>

            {/* DQE */}
            <div style={{ background: form.dqeChapitres.length > 0 ? "#F0F9FF" : "#F8FAFC", border: `1px solid ${form.dqeChapitres.length > 0 ? COLORS.lightBlue : "#E2E8F0"}`, borderRadius: 10, padding: "12px 16px", marginBottom: 14 }}>
              <div style={{ fontSize: 12, fontWeight: 700, color: COLORS.navy, marginBottom: 4 }}>📐 DQE</div>
              <div style={{ fontSize: 12, color: "#64748B" }}>
                {form.dqeChapitres.length > 0
                  ? `${form.dqeFileName} — ${form.dqeChapitres.length} chapitre(s), ${dqeTotalLignes} ligne(s), ${(dqeTotalMontant / 1000000).toFixed(1)} M ${form.deviseB} — sera déployé à la création.`
                  : "Aucun DQE importé — pourra être ajouté plus tard depuis le module DQE."}
              </div>
            </div>

            <div style={{ background: COLORS.amber + "15", border: `1px solid ${COLORS.amber}40`, borderRadius: 8, padding: "10px 14px", fontSize: 12, color: "#92400E" }}>
              ℹ️ En confirmant, le chantier sera créé avec les modules sélectionnés activés immédiatement. Vous pourrez modifier la configuration depuis la fiche chantier.
            </div>
          </div>
        )}
      </div>
    ),
  };

  return (
    <div style={{ position: "fixed", inset: 0, background: "rgba(15,45,74,0.55)", zIndex: 1000, display: "flex", alignItems: "center", justifyContent: "center", backdropFilter: "blur(3px)" }}
      onClick={e => e.target === e.currentTarget && onClose()}>
      <div style={{ background: "#fff", borderRadius: 16, width: 540, maxHeight: "90vh", display: "flex", flexDirection: "column", boxShadow: "0 24px 80px rgba(0,0,0,0.2)", overflow: "hidden" }}>
        {/* Header */}
        <div style={{ background: COLORS.navy, padding: "20px 24px", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
          <div>
            <div style={{ color: COLORS.amber, fontSize: 11, fontWeight: 700, letterSpacing: 1, textTransform: "uppercase", marginBottom: 2, whiteSpace: "nowrap" }}>SIGIC BTP</div>
            <div style={{ color: "#fff", fontSize: 17, fontWeight: 800 }}>Nouveau chantier</div>
          </div>
          <button onClick={onClose} style={{ background: "rgba(255,255,255,0.1)", border: "none", borderRadius: 8, color: "#fff", width: 34, height: 34, cursor: "pointer", fontSize: 16, display: "flex", alignItems: "center", justifyContent: "center" }}>✕</button>
        </div>

        {/* Steps */}
        <div style={{ display: "flex", padding: "16px 24px 0", gap: 0, borderBottom: "1px solid #E2E8F0" }}>
          {STEPS.map((s, i) => (
            <div key={s.id} style={{ flex: 1, display: "flex", flexDirection: "column", alignItems: "center", cursor: step > s.id ? "pointer" : "default" }}
              onClick={() => step > s.id && setStep(s.id)}>
              <div style={{ display: "flex", alignItems: "center", width: "100%" }}>
                {i > 0 && <div style={{ flex: 1, height: 2, background: step > i ? COLORS.amber : "#E2E8F0", transition: "background 0.3s" }} />}
                <div style={{
                  width: 30, height: 30, borderRadius: "50%", display: "flex", alignItems: "center", justifyContent: "center",
                  fontSize: step > s.id ? 14 : 12, fontWeight: 700,
                  background: step === s.id ? COLORS.amber : step > s.id ? COLORS.green : "#E2E8F0",
                  color: step >= s.id ? "#fff" : "#94A3B8",
                  transition: "all 0.3s", flexShrink: 0,
                }}>
                  {step > s.id ? "✓" : s.id}
                </div>
                {i < STEPS.length - 1 && <div style={{ flex: 1, height: 2, background: step > s.id ? COLORS.amber : "#E2E8F0", transition: "background 0.3s" }} />}
              </div>
              <div style={{ fontSize: 10, color: step === s.id ? COLORS.amber : step > s.id ? COLORS.green : "#94A3B8", fontWeight: step === s.id ? 700 : 500, marginTop: 4, marginBottom: 8, textAlign: "center" }}>
                {s.label}
              </div>
            </div>
          ))}
        </div>

        {/* Step title */}
        <div style={{ padding: "16px 24px 0" }}>
          <div style={{ fontSize: 15, fontWeight: 700, color: COLORS.navy, display: "flex", alignItems: "center", gap: 8 }}>
            <span>{STEPS[step - 1].icon}</span> {STEPS[step - 1].label}
          </div>
        </div>

        {/* Content */}
        <div style={{ flex: 1, overflowY: "auto", padding: "14px 24px 0" }}>
          {stepContent[step]}
        </div>

        {/* Footer */}
        {!saved && (
          <div style={{ padding: "16px 24px", borderTop: "1px solid #E2E8F0", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
            <button onClick={prev} disabled={step === 1} style={{
              padding: "10px 20px", border: "1px solid #E2E8F0", borderRadius: 8, background: step === 1 ? "#F8FAFC" : "#fff",
              color: step === 1 ? "#CBD5E1" : "#475569", fontWeight: 600, fontSize: 13, cursor: step === 1 ? "not-allowed" : "pointer"
            }}>← Précédent</button>
            <div style={{ fontSize: 11, color: "#94A3B8" }}>Étape {step} / {STEPS.length}</div>
            {step < 7 ? (
              <button onClick={next} style={{ padding: "10px 22px", background: COLORS.amber, border: "none", borderRadius: 8, color: "#fff", fontWeight: 700, fontSize: 13, cursor: "pointer" }}>
                Suivant →
              </button>
            ) : (
              <button onClick={handleSave} disabled={saving} style={{ padding: "10px 22px", background: saving ? "#94A3B8" : COLORS.green, border: "none", borderRadius: 8, color: "#fff", fontWeight: 700, fontSize: 13, cursor: saving ? "not-allowed" : "pointer", display: "flex", alignItems: "center", gap: 8 }}>
                {saving ? "⏳ Création…" : "✅ Créer le chantier"}
              </button>
            )}
          </div>
        )}
      </div>
    </div>
  );
}

// ─── PAGE COMPONENTS ──────────────────────────────────────────────────

function computeKpisModules(state) {
  const { planning = [], equipes = [], stocks = [], logistique = [], factures = [], fournisseurs = [], commandes = [], documents = [], dqe = [] } = state;

  // DQE — avancement en valeur (exécuté / marché)
  let montantMarche = 0, montantExec = 0;
  dqe.forEach(chap => (chap.lignes || []).forEach(l => {
    montantMarche += (l.qte_marche || 0) * (l.pu || 0);
    montantExec += (l.qte_exec || 0) * (l.pu || 0);
  }));
  const avancementDQE = montantMarche > 0 ? Math.round((montantExec / montantMarche) * 100) : 0;

  // Planning — tâches en retard
  const tachesEnRetard = planning.filter(tacheEnRetard).length;

  // Équipes — effectif total
  const effectifTotal = equipes.reduce((a, e) => a + (e.effectif || 0), 0);

  // Stocks — articles en alerte
  const stocksAlerte = stocks.filter(s => s.statut === "Alerte").length;

  // Logistique — engins/véhicules en maintenance
  const enMaintenance = logistique.filter(l => l.statut === "En maintenance").length;

  // Fournisseurs & commandes — achats totaux, commandes en cours
  const totalAchats = fournisseurs.reduce((a, f) => a + (f.totalAchats || 0), 0);
  const commandesEnCours = commandes.filter(c => c.statut !== "Livré").length;

  // Facturation — facturé total, impayés / retards
  const totalFacture = factures.reduce((a, f) => a + (f.montant || 0), 0);
  const impaye = factures.filter(f => f.statut === "En retard").reduce((a, f) => a + (f.montant || 0), 0);

  return [
    { label: "Avancement DQE (valeur)", value: `${avancementDQE}%`, delta: `${formatFCFA(montantExec)} exécuté`, icon: "📐", color: COLORS.lightBlue },
    { label: "Tâches en retard", value: String(tachesEnRetard), delta: `${planning.length} tâches au total`, icon: "🗓️", color: tachesEnRetard > 0 ? COLORS.red : COLORS.green },
    { label: "Effectif total", value: String(effectifTotal), delta: `${equipes.length} équipes`, icon: "👷", color: COLORS.lightBlue },
    { label: "Alertes stock", value: String(stocksAlerte), delta: `${stocks.length} articles suivis`, icon: "📦", color: stocksAlerte > 0 ? COLORS.red : COLORS.green },
    { label: "Parc engins/véhicules", value: String(logistique.length), delta: `${enMaintenance} en maintenance`, icon: "🚜", color: enMaintenance > 0 ? COLORS.amber : COLORS.green },
    { label: "Achats fournisseurs", value: formatFCFA(totalAchats), delta: `${commandesEnCours} commande(s) en cours`, icon: "🧱", color: COLORS.lightBlue },
    { label: "Facturation totale", value: formatFCFA(totalFacture), delta: impaye > 0 ? `${formatFCFA(impaye)} en retard` : "Aucun retard", icon: "🧾", color: impaye > 0 ? COLORS.red : COLORS.green },
    { label: "Documents", value: String(documents.length), delta: "Tous chantiers", icon: "📁", color: COLORS.lightBlue },
  ];
}

function Dashboard({ onNavigate, onNewChantier }) {
  const [hoveredChantier, setHoveredChantier] = useState(null);
  const { state } = useAppData();
  const now = useNow(1000);
  const kpis = useMemo(() => computeKpis(state), [state.chantiers, state.hse]);
  const kpisModules = useMemo(() => computeKpisModules(state), [
    state.dqe, state.planning, state.equipes, state.stocks, state.logistique, state.factures, state.fournisseurs, state.commandes, state.documents,
  ]);

  // Données graphiques
  const depensesParCategorie = useMemo(() => {
    const map = {};
    (state.depenses || []).forEach(d => { map[d.categorie] = (map[d.categorie] || 0) + (d.montant || 0); });
    return Object.entries(map).map(([label, value], i) => ({ label, value, color: CHART_PALETTE[i % CHART_PALETTE.length] }));
  }, [state.depenses]);

  const facturesParStatut = useMemo(() => {
    const map = {};
    (state.factures || []).forEach(f => { map[f.statut] = (map[f.statut] || 0) + (f.montant || 0); });
    const couleurStatut = { "Payée": COLORS.green, "Envoyée": COLORS.lightBlue, "En retard": COLORS.red };
    return Object.entries(map).map(([label, value]) => ({ label, value, color: couleurStatut[label] || COLORS.amber }));
  }, [state.factures]);

  const { chantiers, notifications, depenses } = state;

  const budgetParChantier = useMemo(() => chantiers.map(c => ({ label: c.nom, budget: c.budget, depense: c.depense })), [chantiers]);

  const avancementParChantier = useMemo(() => chantiers.map(c => ({ label: c.nom, value: c.avancement })), [chantiers]);
  const budgetEngage = chantiers.reduce((a, c) => a + c.depense, 0);
  const budgetAlloue = chantiers.reduce((a, c) => a + c.budget, 0);
  const budgetRestant = Math.max(0, +(budgetAlloue - budgetEngage).toFixed(2));
  const caisses = state.caisses || [];
  const journalRecent = (state.journalChantier || []).slice(0, 3);
  const totalCaisses = caisses.reduce((s, c) => s + c.solde, 0);
  const caissesFaibles = caisses.filter(c => c.solde < 50000).length;
  const stocksMauvaisEtat = (state.stocks || []).filter(s => (s.etat || "Bon") === "Mauvais").length;
  const tachesRetardDash = (state.planning || []).filter(tacheEnRetard).length;

  return (
    <div style={{ padding: "24px 28px", display: "flex", flexDirection: "column", gap: 20 }}>
      {/* Header */}
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start" }}>
        <div>
          <div style={{ fontSize: 11, color: "#94A3B8", fontWeight: 600, letterSpacing: 1, textTransform: "uppercase" }}>
            {now.toLocaleDateString("fr-FR", { weekday: "long", day: "2-digit", month: "long", year: "numeric" })} — Semaine {getWeekNumber(now)}
          </div>
          <h1 style={{ fontSize: 24, fontWeight: 800, color: COLORS.navy, margin: "4px 0 0" }}>Tableau de Bord 🏗️</h1>
        </div>
        <button onClick={onNewChantier} style={{ background: COLORS.amber, color: "#fff", border: "none", borderRadius: 8, padding: "10px 20px", fontWeight: 700, cursor: "pointer", fontSize: 13 }}>+ Nouveau chantier</button>
      </div>

      {/* Alertes critiques */}
      {(caissesFaibles > 0 || stocksMauvaisEtat > 0 || tachesRetardDash > 0) && (
        <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
          {caissesFaibles > 0 && <div style={{ padding: "8px 14px", background: "#FFF8E8", border: `1px solid ${COLORS.amber}`, borderRadius: 9, fontSize: 12, fontWeight: 700, color: COLORS.amber }}>⚠️ {caissesFaibles} caisse(s) faible(s)</div>}
          {stocksMauvaisEtat > 0 && <div style={{ padding: "8px 14px", background: "#FFF5F5", border: `1px solid ${COLORS.red}`, borderRadius: 9, fontSize: 12, fontWeight: 700, color: COLORS.red }}>❌ {stocksMauvaisEtat} article(s) en mauvais état</div>}
          {tachesRetardDash > 0 && <div style={{ padding: "8px 14px", background: "#FFF5F5", border: `1px solid ${COLORS.red}`, borderRadius: 9, fontSize: 12, fontWeight: 700, color: COLORS.red }}>🚨 {tachesRetardDash} tâche(s) en retard</div>}
        </div>
      )}

      {/* KPIs */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 14 }}>
        {kpis.map((k, i) => <KpiCard key={i} kpi={k} />)}
      </div>

      {/* Vue analytique globale — tous modules */}
      <div>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
          <h3 style={{ margin: 0, fontSize: 14, fontWeight: 700, color: COLORS.navy }}>Vue analytique globale — tous modules</h3>
          <Badge label="DQE · Planning · Équipes · Stocks · Logistique · Achats · Facturation · Documents" color={COLORS.lightBlue} />
        </div>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 14 }}>
          {kpisModules.map((k, i) => <KpiCard key={i} kpi={k} />)}
        </div>
      </div>

      {/* Graphiques — répartitions et évolutions */}
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
        <div style={{ background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 2px 12px rgba(0,0,0,0.06)" }}>
          <h3 style={{ margin: "0 0 16px", fontSize: 14, fontWeight: 700, color: COLORS.navy }}>🥧 Dépenses par catégorie</h3>
          {depensesParCategorie.length === 0 ? <div style={{ fontSize: 12, color: "#94A3B8" }}>Aucune dépense enregistrée.</div>
            : <DonutChart data={depensesParCategorie} title="FCFA" />}
        </div>

        <div style={{ background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 2px 12px rgba(0,0,0,0.06)" }}>
          <h3 style={{ margin: "0 0 16px", fontSize: 14, fontWeight: 700, color: COLORS.navy }}>🥧 Factures par statut</h3>
          {facturesParStatut.length === 0 ? <div style={{ fontSize: 12, color: "#94A3B8" }}>Aucune facture enregistrée.</div>
            : <DonutChart data={facturesParStatut} title="FCFA" />}
        </div>
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
        <div style={{ background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 2px 12px rgba(0,0,0,0.06)" }}>
          <h3 style={{ margin: "0 0 16px", fontSize: 14, fontWeight: 700, color: COLORS.navy }}>📊 Budget engagé vs alloué par chantier</h3>
          <GroupedBarChart
            data={budgetParChantier}
            series={[{ key: "depense", name: "Engagé", color: COLORS.amber }, { key: "budget", name: "Alloué", color: COLORS.lightBlue }]}
            valueFormatter={v => `${v} M FCFA`}
          />
        </div>

        <div style={{ background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 2px 12px rgba(0,0,0,0.06)" }}>
          <h3 style={{ margin: "0 0 16px", fontSize: 14, fontWeight: 700, color: COLORS.navy }}>📈 Avancement par chantier</h3>
          <LineChartSVG data={avancementParChantier} color={COLORS.green} />
        </div>
      </div>

      {/* Caisses + planning */}
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
        <div style={{ background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 2px 12px rgba(0,0,0,0.06)" }}>
          <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 14 }}>
            <h3 style={{ margin: 0, fontSize: 14, fontWeight: 700, color: COLORS.navy }}>💰 Caisses de chantier</h3>
            <div style={{ fontSize: 12, fontWeight: 800, color: totalCaisses >= 0 ? COLORS.green : COLORS.red }}>{totalCaisses.toLocaleString("fr-FR")} FCFA</div>
          </div>
          {caisses.length === 0 ? <div style={{ fontSize: 12, color: "#94A3B8" }}>Aucune caisse créée.</div>
            : caisses.map(c => (
              <div key={c.id} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "8px 0", borderBottom: "1px solid #F1F5F9" }}>
                <div>
                  <div style={{ fontSize: 12, fontWeight: 600, color: "#334155" }}>{c.chantier}</div>
                  <div style={{ fontSize: 10, color: "#94A3B8" }}>Commis : {c.commis || "—"}</div>
                </div>
                <div style={{ textAlign: "right" }}>
                  <div style={{ fontSize: 13, fontWeight: 800, color: c.solde >= 100000 ? COLORS.green : c.solde >= 50000 ? COLORS.amber : COLORS.red }}>{c.solde.toLocaleString("fr-FR")} FCFA</div>
                  {c.solde < 50000 && <div style={{ fontSize: 9, color: COLORS.red, fontWeight: 700 }}>⚠️ Caisse faible</div>}
                </div>
              </div>
            ))}
          <button onClick={() => onNavigate("stocks")} style={{ marginTop: 10, width: "100%", padding: "8px", background: "#F8FAFC", border: "none", borderRadius: 8, color: COLORS.lightBlue, fontSize: 12, fontWeight: 700, cursor: "pointer" }}>Gérer les caisses →</button>
        </div>

        <div style={{ background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 2px 12px rgba(0,0,0,0.06)" }}>
          <h3 style={{ margin: "0 0 14px", fontSize: 14, fontWeight: 700, color: COLORS.navy }}>📸 Journal de chantier</h3>
          {journalRecent.length === 0 ? <div style={{ fontSize: 12, color: "#94A3B8" }}>Aucune publication récente.</div>
            : journalRecent.map(pub => (
              <div key={pub.id} style={{ padding: "8px 0", borderBottom: "1px solid #F1F5F9" }}>
                <div style={{ display: "flex", gap: 6, alignItems: "center", marginBottom: 2 }}>
                  <span style={{ fontSize: 13 }}>{{Travaux:"🏗️",Stock:"📦",Logistique:"🚜",Incident:"⚠️"}[pub.type]||"📝"}</span>
                  <span style={{ fontSize: 11, fontWeight: 700, color: COLORS.navy }}>{pub.auteur}</span>
                  <Badge label={pub.type} color="#6366F1" />
                  <span style={{ fontSize: 9, color: "#94A3B8" }}>{pub.date}</span>
                </div>
                <div style={{ fontSize: 11, color: "#475569", paddingLeft: 20 }}>{(pub.observation || "").slice(0, 90)}{(pub.observation || "").length > 90 ? "…" : ""}</div>
              </div>
            ))}
          <button onClick={() => onNavigate("stocks")} style={{ marginTop: 10, width: "100%", padding: "8px", background: "#F8FAFC", border: "none", borderRadius: 8, color: "#6366F1", fontSize: 12, fontWeight: 700, cursor: "pointer" }}>Voir le journal →</button>
        </div>
      </div>

      {/* Avancement chantiers + budget */}
      <div style={{ display: "grid", gridTemplateColumns: "2fr 1fr", gap: 16 }}>
        <div style={{ background: "#fff", borderRadius: 12, padding: 22, boxShadow: "0 2px 12px rgba(0,0,0,0.06)" }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
            <h3 style={{ margin: 0, fontSize: 14, fontWeight: 700, color: COLORS.navy }}>Avancement des chantiers actifs</h3>
            <Badge label={`${chantiers.length} chantiers`} color={COLORS.lightBlue} />
          </div>
          {chantiers.map((c, i) => (
            <div key={i} onMouseEnter={() => setHoveredChantier(i)} onMouseLeave={() => setHoveredChantier(null)}
              style={{ marginBottom: 14, padding: "8px 10px", borderRadius: 8, background: hoveredChantier === i ? "#F8FAFC" : "transparent", transition: "background 0.2s", cursor: "pointer" }}
              onClick={() => onNavigate("chantiers")}>
              <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 5 }}>
                <span style={{ fontSize: 12, fontWeight: 600, color: "#334155" }}>{c.nom}</span>
                <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
                  <Badge label={c.risque} color={risqueColor(c.risque)} />
                  <span style={{ fontSize: 13, fontWeight: 800, color: progressColor(c.avancement) }}>{c.avancement}%</span>
                </div>
              </div>
              <ProgressBar value={c.avancement} />
            </div>
          ))}
        </div>

        <div style={{ background: "#fff", borderRadius: 12, padding: 22, boxShadow: "0 2px 12px rgba(0,0,0,0.06)" }}>
          <h3 style={{ margin: "0 0 16px", fontSize: 14, fontWeight: 700, color: COLORS.navy }}>Répartition budgets (M FCFA)</h3>
          {chantiers.slice(0, 5).map((c, i) => {
            const ratio = (c.depense / c.budget) * 100;
            return (
              <div key={i} style={{ marginBottom: 14 }}>
                <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 4 }}>
                  <span style={{ fontSize: 11, color: "#64748B", maxWidth: 130, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{c.nom}</span>
                  <span style={{ fontSize: 11, fontWeight: 700, color: ratio > 80 ? COLORS.red : COLORS.green }}>{c.depense}/{c.budget}M</span>
                </div>
                <ProgressBar value={ratio} color={ratio > 90 ? COLORS.red : ratio > 70 ? COLORS.amber : COLORS.green} height={6} />
              </div>
            );
          })}
          <div style={{ marginTop: 14, padding: 12, background: "#F0F4F8", borderRadius: 8 }}>
            <div style={{ fontSize: 11, color: "#64748B" }}>Budget total engagé</div>
            <div style={{ fontSize: 18, fontWeight: 800, color: COLORS.navy }}>{budgetEngage.toLocaleString("fr-FR")} M FCFA</div>
            <div style={{ fontSize: 11, color: COLORS.amber, fontWeight: 600 }}>sur {budgetAlloue.toLocaleString("fr-FR")} M alloués</div>
          </div>
        </div>
      </div>

      {/* Notifications + Dépenses */}
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
        <div style={{ background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 2px 12px rgba(0,0,0,0.06)" }}>
          <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 14 }}>
            <h3 style={{ margin: 0, fontSize: 14, fontWeight: 700, color: COLORS.navy }}>Alertes & Notifications</h3>
            <Badge label={`${notifications.filter(n => n.type === "alerte").length} alertes`} color={COLORS.red} />
          </div>
          {notifications.slice(0, 4).map((n, i) => (
            <div key={n.id} style={{ display: "flex", gap: 10, padding: "8px 0", borderBottom: i < 3 ? "1px solid #F1F5F9" : "none" }}>
              <span style={{ fontSize: 16 }}>{n.type === "alerte" ? "⚠️" : n.type === "success" ? "✅" : "ℹ️"}</span>
              <div>
                <div style={{ fontSize: 12, color: "#334155", lineHeight: 1.4 }}>{n.msg}</div>
                <div style={{ fontSize: 11, color: "#94A3B8", marginTop: 2 }}>{timeAgo(n.ts)}</div>
              </div>
            </div>
          ))}
        </div>

        <div style={{ background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 2px 12px rgba(0,0,0,0.06)" }}>
          <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 14 }}>
            <h3 style={{ margin: 0, fontSize: 14, fontWeight: 700, color: COLORS.navy }}>Dernières dépenses</h3>
            <button onClick={() => onNavigate("depenses")} style={{ background: "none", border: "none", color: COLORS.lightBlue, fontSize: 12, cursor: "pointer", fontWeight: 600 }}>Voir tout →</button>
          </div>
          {depenses.slice(0, 4).map((d, i) => (
            <div key={i} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "7px 0", borderBottom: i < 3 ? "1px solid #F1F5F9" : "none" }}>
              <div>
                <div style={{ fontSize: 12, fontWeight: 600, color: "#334155" }}>{d.libelle}</div>
                <div style={{ fontSize: 11, color: "#94A3B8" }}>{d.date} · {d.categorie}</div>
              </div>
              <div style={{ textAlign: "right" }}>
                <div style={{ fontSize: 13, fontWeight: 700, color: COLORS.navy }}>{formatFCFA(d.montant)}</div>
                <Badge label={d.statut} color={d.statut === "Validé" ? COLORS.green : COLORS.amber} />
              </div>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}


function ChantiersPage({ onNavigate, onNewChantier }) {
  const { state, updateSeuilChantierBudget, updateSeuilGlobal, updateAlerteChantier, updateSeuilChantierType, updateSeuilChantierMontant, toggleModuleChantier } = useAppData();
  const [search, setSearch] = useState("");
  const [filter, setFilter] = useState("Tous");
  const [selectedChantier, setSelectedChantier] = useState(null);
  const [showSeuilModal, setShowSeuilModal] = useState(false);
  const statuts = ["Tous", "En cours", "Démarrage", "Clôture"];

  const filtered = state.chantiers.filter(c =>
    (filter === "Tous" || c.statut === filter) &&
    (c.nom.toLowerCase().includes(search.toLowerCase()) || c.lieu.toLowerCase().includes(search.toLowerCase()))
  );

  const selected = selectedChantier ? state.chantiers.find(x => x.id === selectedChantier.id) || selectedChantier : null;
  if (selected) {
    const c = selected;
    const ratio = c.budget ? Math.round((c.depense / c.budget) * 100) : 0;
    const seuilC = seuilBudgetOf(c, state);
    const seuilInfo = chantierSeuilDepasse(c, state);
    const seuilDepasse = seuilInfo.depasse;
    const montantAffiche = c.seuilBudgetMontant ?? Math.round(c.budget * seuilC / 100);
    const pctAffiche = c.budget > 0 ? Math.max(0, Math.min(100, Math.round((montantAffiche / c.budget) * 100))) : seuilC;

    const lignesChantier = state.dqe.filter(ch => ch.chantier === c.nom).flatMap(ch => ch.lignes);
    const totalDQE = lignesChantier.reduce((s, l) => s + l.qte_marche * l.pu, 0);
    const montantRealiseDQE = lignesChantier.reduce((s, l) => s + l.qte_exec * l.pu, 0);
    const nbLignesEnAlerte = lignesChantier.filter(l => {
      const budget = l.qte_marche * l.pu;
      const realise = l.qte_exec * l.pu;
      const seuil = Math.round(budget * (l.seuilPct ?? 80) / 100);
      return budget > 0 && realise >= seuil;
    }).length;
    const ecartRealisation = Math.round(montantRealiseDQE / 1000000) - c.depense;

    // Caisse du chantier
    const caisse = state.caisses?.find(ca => ca.chantier === c.nom);
    // Commis affectés au chantier
    const commisChantier = (state.commis || []).filter(cm => cm.chantiers.some(ch => ch.toLowerCase().includes(c.nom.split(" ")[0].toLowerCase())));
    // Publications récentes du chantier
    const pubsChantier = (state.journalChantier || []).filter(p => p.chantier === c.nom).slice(0, 3);
    // Stocks mauvais état pour ce chantier
    const stocksMauvaisEtat = (state.stocks || []).filter(s => (s.etat || "Bon") === "Mauvais" && (s.chantier || "").toLowerCase().includes(c.nom.split(" ")[0].toLowerCase()));

    return (
      <div style={{ padding: "24px 28px" }}>
        <button onClick={() => setSelectedChantier(null)} style={{ background: "none", border: "none", color: COLORS.lightBlue, cursor: "pointer", fontSize: 14, fontWeight: 600, marginBottom: 16 }}>← Retour aux chantiers</button>

        {/* Bannière critique */}
        {(seuilDepasse || stocksMauvaisEtat.length > 0 || (caisse && caisse.solde < 50000)) && (
          <div style={{ background: "#FEF2F2", border: `1px solid ${COLORS.red}30`, borderRadius: 10, padding: "10px 16px", marginBottom: 14, display: "flex", gap: 12, flexWrap: "wrap" }}>
            {seuilDepasse && <span style={{ fontSize: 12, fontWeight: 700, color: COLORS.red }}>🚨 Budget dépassé</span>}
            {stocksMauvaisEtat.length > 0 && <span style={{ fontSize: 12, fontWeight: 700, color: "#DC2626" }}>❌ {stocksMauvaisEtat.length} article(s) en mauvais état</span>}
            {caisse && caisse.solde < 50000 && <span style={{ fontSize: 12, fontWeight: 700, color: COLORS.amber }}>⚠️ Caisse faible : {caisse.solde.toLocaleString("fr-FR")} FCFA</span>}
          </div>
        )}

        <div style={{ display: "grid", gridTemplateColumns: "1fr 360px", gap: 20 }}>
          <div>
            {/* KPIs */}
            <div style={{ display: "grid", gridTemplateColumns: "repeat(4,1fr)", gap: 10, marginBottom: 18 }}>
              {[
                { l: "Budget", v: `${c.budget} M FCFA`, c: COLORS.navy },
                { l: "Dépenses", v: `${c.depense} M FCFA`, c: seuilDepasse ? COLORS.red : COLORS.amber },
                { l: "Avancement", v: `${c.avancement}%`, c: progressColor(c.avancement) },
                { l: "Reste à réaliser", v: `${Math.max(0, c.budget - c.depense)} M FCFA`, c: COLORS.green },
              ].map((k, i) => (
                <div key={i} style={{ background: "#fff", borderRadius: 10, padding: "12px 14px", boxShadow: "0 2px 12px rgba(0,0,0,0.06)", borderLeft: `4px solid ${k.c}` }}>
                  <div style={{ fontSize: 10, color: "#94A3B8", marginBottom: 2 }}>{k.l}</div>
                  <div style={{ fontSize: 16, fontWeight: 800, color: k.c }}>{k.v}</div>
                </div>
              ))}
            </div>
            <div style={{ marginBottom: 14 }}><ProgressBar value={ratio} label={`${ratio}% du budget consommé`} /></div>

            {/* DQE */}
            <div style={{ background: "#fff", borderRadius: 12, padding: "16px 20px", boxShadow: "0 2px 12px rgba(0,0,0,0.06)", marginBottom: 16 }}>
              <h4 style={{ margin: "0 0 4px", fontSize: 13, fontWeight: 700, color: COLORS.navy }}>📐 Issu du DQE</h4>
              <p style={{ fontSize: 10, color: "#94A3B8", margin: "0 0 12px" }}>Budget global = Σ budgets lignes DQE (toutes charges incluses par ligne).</p>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 8, marginBottom: 8 }}>
                {[
                  { label: "Budget DQE", v: `${(totalDQE / 1e6).toFixed(2)} M FCFA`, c: COLORS.navy },
                  { label: "Réalisé DQE", v: `${(montantRealiseDQE / 1e6).toFixed(2)} M FCFA`, c: COLORS.green },
                  { label: "Reste DQE", v: `${((totalDQE - montantRealiseDQE) / 1e6).toFixed(2)} M FCFA`, c: COLORS.amber },
                ].map((k, i) => (
                  <div key={i} style={{ background: "#F8FAFC", borderRadius: 8, padding: "9px 12px", borderLeft: `3px solid ${k.c}` }}>
                    <div style={{ fontSize: 10, color: "#94A3B8" }}>{k.label}</div>
                    <div style={{ fontSize: 13, fontWeight: 800, color: k.c }}>{k.v}</div>
                  </div>
                ))}
              </div>
              <div style={{ fontSize: 10, color: "#94A3B8" }}>{lignesChantier.length} ligne(s) · {nbLignesEnAlerte} en alerte</div>
            </div>

            {/* Caisse de chantier */}
            <div style={{ background: "#fff", borderRadius: 12, padding: "16px 20px", boxShadow: "0 2px 12px rgba(0,0,0,0.06)", marginBottom: 16 }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
                <h4 style={{ margin: 0, fontSize: 13, fontWeight: 700, color: COLORS.navy }}>💰 Caisse de chantier</h4>
                {caisse && <Badge label={`${caisse.solde.toLocaleString("fr-FR")} FCFA`} color={caisse.solde >= 100000 ? COLORS.green : caisse.solde >= 50000 ? COLORS.amber : COLORS.red} />}
              </div>
              {caisse ? (
                <>
                  <div style={{ fontSize: 11, color: "#64748B", marginBottom: 8 }}>Commis : {caisse.commis || "—"} · {caisse.mouvements.length} opération(s)</div>
                  {caisse.mouvements.slice(0, 4).map(m => (
                    <div key={m.id} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "6px 0", borderBottom: "1px solid #F1F5F9", fontSize: 11 }}>
                      <div>
                        <span style={{ color: "#334155", fontWeight: 600 }}>{m.libelle}</span>
                        <span style={{ color: "#94A3B8", marginLeft: 6 }}>{m.date} · {m.categorie}</span>
                      </div>
                      <span style={{ fontWeight: 700, color: m.montant > 0 ? COLORS.green : COLORS.red }}>{m.montant > 0 ? "+" : ""}{m.montant.toLocaleString("fr-FR")} FCFA</span>
                    </div>
                  ))}
                  {caisse.mouvements.length > 4 && <div style={{ fontSize: 10, color: "#94A3B8", marginTop: 6 }}>+{caisse.mouvements.length - 4} opération(s) — voir dans Stocks › Caisse</div>}
                </>
              ) : (
                <div style={{ fontSize: 11, color: "#94A3B8" }}>Aucune caisse créée pour ce chantier. Allez dans Stocks › Caisse pour en créer une.</div>
              )}
            </div>

            {/* Tâches du planning */}
            <div style={{ background: "#fff", borderRadius: 12, padding: 16, boxShadow: "0 2px 12px rgba(0,0,0,0.06)", marginBottom: 16 }}>
              <h3 style={{ margin: "0 0 12px", fontSize: 13, fontWeight: 700, color: COLORS.navy }}>Tâches du planning</h3>
              {state.planning.filter(p => p.chantier.includes(c.nom.split(" ")[0])).slice(0, 4).map((t, i) => {
                const retard = tacheEnRetard(t);
                const proche = !retard && tacheEcheanceProche(t, state.seuils.planningJours ?? 5);
                return (
                  <div key={i} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "7px 0", borderBottom: i < 3 ? "1px solid #F1F5F9" : "none" }}>
                    <div>
                      <div style={{ fontSize: 12, fontWeight: 600, color: retard ? COLORS.red : "#334155" }}>{t.tache}</div>
                      <div style={{ fontSize: 10, color: "#94A3B8" }}>{t.debut} → {t.fin} · {t.resp}</div>
                    </div>
                    <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                      {retard && <Badge label="⚠️ Retard" color={COLORS.red} />}
                      {proche && <Badge label="⏳ Bientôt" color={COLORS.amber} />}
                      <Badge label={`${t.avancement}%`} color={progressColor(t.avancement)} />
                    </div>
                  </div>
                );
              })}
              {state.planning.filter(p => p.chantier.includes(c.nom.split(" ")[0])).length === 0 && <div style={{ fontSize: 12, color: "#94A3B8" }}>Aucune tâche de planning pour ce chantier.</div>}
            </div>

            {/* Journal récent */}
            {pubsChantier.length > 0 && (
              <div style={{ background: "#fff", borderRadius: 12, padding: "16px 20px", boxShadow: "0 2px 12px rgba(0,0,0,0.06)", marginBottom: 16 }}>
                <h4 style={{ margin: "0 0 10px", fontSize: 13, fontWeight: 700, color: COLORS.navy }}>📸 Journal du chantier — Publications récentes</h4>
                {pubsChantier.map(pub => (
                  <div key={pub.id} style={{ padding: "8px 0", borderBottom: "1px solid #F1F5F9" }}>
                    <div style={{ display: "flex", gap: 8, alignItems: "center", marginBottom: 3 }}>
                      <span style={{ fontSize: 14 }}>{{Travaux:"🏗️",Stock:"📦",Logistique:"🚜",Incident:"⚠️"}[pub.type]||"📝"}</span>
                      <span style={{ fontSize: 12, fontWeight: 700, color: COLORS.navy }}>{pub.auteur}</span>
                      <Badge label={pub.type} color="#6366F1" />
                      <span style={{ fontSize: 10, color: "#94A3B8" }}>{pub.date}</span>
                    </div>
                    {pub.observation && <div style={{ fontSize: 11, color: "#475569", paddingLeft: 22 }}>{pub.observation.slice(0, 120)}{pub.observation.length > 120 ? "…" : ""}</div>}
                  </div>
                ))}
                <div style={{ fontSize: 10, color: "#94A3B8", marginTop: 8 }}>Voir toutes les publications dans Stocks › Journal</div>
              </div>
            )}
          </div>

          {/* Colonne droite */}
          <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
            {/* Infos générales */}
            <div style={{ background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 2px 12px rgba(0,0,0,0.06)" }}>
              <h4 style={{ margin: "0 0 12px", fontSize: 13, fontWeight: 700, color: COLORS.navy }}>Infos générales</h4>
              {[
                ["Client", c.client], ["Lieu", c.lieu], ["Chef de projet", c.chef],
                ["Début", c.dateDebut], ["Fin prévue", c.dateFin], ["Statut", c.statut],
              ].map(([l, v], i) => (
                <div key={i} style={{ display: "flex", justifyContent: "space-between", padding: "7px 0", borderBottom: i < 5 ? "1px solid #F1F5F9" : "none" }}>
                  <span style={{ fontSize: 12, color: "#64748B" }}>{l}</span>
                  <span style={{ fontSize: 12, fontWeight: 600, color: "#334155" }}>{v}</span>
                </div>
              ))}
            </div>

            {/* Commis */}
            <div style={{ background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 2px 12px rgba(0,0,0,0.06)" }}>
              <h4 style={{ margin: "0 0 10px", fontSize: 13, fontWeight: 700, color: COLORS.navy }}>👷 Commis affectés</h4>
              {commisChantier.length === 0 ? (
                <div style={{ fontSize: 11, color: "#94A3B8" }}>Aucun commis rattaché à ce chantier.</div>
              ) : commisChantier.map(cm => (
                <div key={cm.id} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "7px 0", borderBottom: "1px solid #F1F5F9" }}>
                  <div>
                    <div style={{ fontSize: 12, fontWeight: 700, color: COLORS.navy }}>{cm.nom}</div>
                    <div style={{ fontSize: 10, color: "#94A3B8" }}>📞 {cm.tel}</div>
                  </div>
                  <Badge label="Commis" color={COLORS.lightBlue} />
                </div>
              ))}
            </div>

            {/* Stocks en mauvais état */}
            {stocksMauvaisEtat.length > 0 && (
              <div style={{ background: "#FFF5F5", border: `1px solid ${COLORS.red}30`, borderRadius: 12, padding: 16 }}>
                <h4 style={{ margin: "0 0 10px", fontSize: 13, fontWeight: 700, color: COLORS.red }}>❌ Articles en mauvais état</h4>
                {stocksMauvaisEtat.map((s, i) => (
                  <div key={i} style={{ fontSize: 11, color: "#334155", padding: "4px 0", borderBottom: "1px solid #FECACA", display: "flex", justifyContent: "space-between" }}>
                    <span>{s.produit}</span>
                    <span style={{ fontWeight: 700, color: COLORS.red }}>{s.stock} {s.unite}</span>
                  </div>
                ))}
              </div>
            )}

            {/* Seuil d'alerte */}
            <div style={{ background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 2px 12px rgba(0,0,0,0.06)" }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
                <span style={{ fontSize: 12, fontWeight: 700, color: COLORS.navy }}>Alerte de ce chantier</span>
                <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                  <span style={{ fontSize: 11, color: "#64748B" }}>{c.alerteActive !== false ? "Activée" : "Désactivée"}</span>
                  <ToggleSwitch checked={c.alerteActive !== false} onChange={v => updateAlerteChantier(c.id, v)} />
                </div>
              </div>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
                <span style={{ fontSize: 12, fontWeight: 600, color: COLORS.navy }}>Seuil d'alerte budget</span>
                <span style={{ fontSize: 11, fontWeight: 700, color: seuilDepasse ? COLORS.red : COLORS.green }}>{seuilDepasse ? "⚠️ Dépassé" : "OK"}</span>
              </div>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10, padding: "8px 10px", background: "#F8FAFC", borderRadius: 8 }}>
                <span style={{ fontSize: 11, color: "#64748B" }}>Budget prévu</span>
                <span style={{ fontSize: 13, fontWeight: 800, color: COLORS.navy }}>{c.budget} M FCFA</span>
              </div>
              <div style={{ opacity: c.alerteActive !== false ? 1 : 0.45, pointerEvents: c.alerteActive !== false ? "auto" : "none" }}>
                <span style={{ fontSize: 11, color: "#64748B", display: "block", marginBottom: 6 }}>Seuil d'alerte (montant)</span>
                <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                  <input type="number" min={0} value={montantAffiche} placeholder={`Ex: ${Math.round(c.budget * 0.8)}`}
                    onChange={e => updateSeuilChantierMontant(c.id, e.target.value)}
                    style={{ flex: 1, padding: "8px 10px", border: "1px solid #E2E8F0", borderRadius: 8, fontSize: 13, outline: "none", boxSizing: "border-box" }} />
                  <span style={{ fontSize: 12, fontWeight: 700, color: COLORS.navy }}>M FCFA</span>
                </div>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginTop: 8, padding: "6px 10px", background: "#FFF8E8", borderRadius: 8 }}>
                  <span style={{ fontSize: 11, color: "#64748B" }}>≈ % du budget</span>
                  <span style={{ fontSize: 13, fontWeight: 800, color: COLORS.amber }}>{pctAffiche}%</span>
                </div>
              </div>
            </div>

            {/* HSE */}
            <div style={{ background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 2px 12px rgba(0,0,0,0.06)" }}>
              <h4 style={{ margin: "0 0 12px", fontSize: 13, fontWeight: 700, color: COLORS.navy }}>Indicateurs HSE</h4>
              {[["Niveau risque", c.risque, risqueColor(c.risque)], ["Incidents mois", "0", COLORS.green], ["Audits planifiés", "2", COLORS.lightBlue]].map(([l, v, col], i) => (
                <div key={i} style={{ display: "flex", justifyContent: "space-between", padding: "7px 0", borderBottom: i < 2 ? "1px solid #F1F5F9" : "none" }}>
                  <span style={{ fontSize: 12, color: "#64748B" }}>{l}</span>
                  <Badge label={v} color={col} />
                </div>
              ))}
            </div>

            {/* Gestion des modules */}
            <div style={{ background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 2px 12px rgba(0,0,0,0.06)" }}>
              <div style={{ fontSize: 13, fontWeight: 700, color: COLORS.navy, marginBottom: 12 }}>⚙️ Modules du chantier</div>
              <div style={{ fontSize: 10, color: "#94A3B8", marginBottom: 10 }}>Activez ou désactivez les modules selon les besoins du chantier.</div>
              <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
                {MODULES_CHANTIER.map(m => {
                  const actif = c.modules ? (c.modules[m.id] !== false) : m.defaut;
                  return (
                    <div key={m.id} onClick={() => !m.critique && toggleModuleChantier(c.id, m.id)}
                      style={{ display: "flex", alignItems: "center", gap: 10, padding: "8px 10px", borderRadius: 8, background: actif ? "#F8FAFC" : "#fff", border: `1px solid ${actif ? "#E2E8F0" : "#F1F5F9"}`, cursor: m.critique ? "not-allowed" : "pointer", opacity: m.critique ? 1 : 1 }}>
                      <div style={{ width: 30, height: 16, borderRadius: 99, background: actif ? (m.critique ? COLORS.amber : COLORS.lightBlue) : "#CBD5E1", position: "relative", flexShrink: 0, transition: "background 0.2s" }}>
                        <div style={{ position: "absolute", top: 1, left: actif ? 15 : 1, width: 14, height: 14, borderRadius: "50%", background: "#fff", transition: "left 0.2s", boxShadow: "0 1px 2px rgba(0,0,0,0.15)" }} />
                      </div>
                      <span style={{ fontSize: 13 }}>{m.icon}</span>
                      <div style={{ flex: 1 }}>
                        <span style={{ fontSize: 11, fontWeight: 700, color: actif ? COLORS.navy : "#94A3B8" }}>{m.label}</span>
                        {m.critique && <span style={{ fontSize: 9, color: COLORS.amber, marginLeft: 5 }}>Essentiel</span>}
                      </div>
                      {m.critique && <span style={{ fontSize: 9, color: "#CBD5E1" }}>🔒</span>}
                    </div>
                  );
                })}
              </div>
              <div style={{ fontSize: 10, color: "#94A3B8", marginTop: 8 }}>
                {MODULES_CHANTIER.filter(m => c.modules ? c.modules[m.id] !== false : m.defaut).length} module(s) actif(s)
              </div>
            </div>

            {/* Actions rapides */}
            <div style={{ background: COLORS.navy, borderRadius: 12, padding: 20, color: "#fff" }}>
              <h4 style={{ margin: "0 0 12px", fontSize: 13, fontWeight: 700 }}>Actions rapides</h4>
              {[
                ["📋 Rapport journalier", () => onNavigate && onNavigate("stocks", { sousOnglet: "journal", chantier: c.nom, openModal: "journal", type: "Travaux" })],
                ["📸 Publier une observation", () => onNavigate && onNavigate("stocks", { sousOnglet: "journal", chantier: c.nom, openModal: "journal" })],
                ["💰 Saisir une dépense de caisse", () => onNavigate && onNavigate("stocks", { sousOnglet: "caisse", chantier: c.nom, openModal: "caisse", caisseAction: "depense" })],
                ["📦 Sortie de stock", () => onNavigate && onNavigate("stocks", { sousOnglet: "stocks", chantier: c.nom, openModal: "mouvement", mvtType: "Sortie" })],
                ["🔄 Transfert inter-chantiers", () => onNavigate && onNavigate("stocks", { sousOnglet: "transferts", chantier: c.nom, openModal: "transfert" })],
              ].map(([a, action], i) => (
                <div key={i} onClick={action} style={{ padding: "8px 12px", background: "rgba(255,255,255,0.08)", borderRadius: 8, marginBottom: 6, cursor: "pointer", fontSize: 12, fontWeight: 500 }}
                  onMouseEnter={ev => ev.currentTarget.style.background = "rgba(255,255,255,0.16)"}
                  onMouseLeave={ev => ev.currentTarget.style.background = "rgba(255,255,255,0.08)"}>
                  {a}
                </div>
              ))}
            </div>
          </div>
        </div>
      </div>
    );
    return (
      <div style={{ padding: "24px 28px" }}>
        <button onClick={() => setSelectedChantier(null)} style={{ background: "none", border: "none", color: COLORS.lightBlue, cursor: "pointer", fontSize: 14, fontWeight: 600, marginBottom: 16 }}>← Retour aux chantiers</button>
        <div style={{ display: "grid", gridTemplateColumns: "2fr 1fr", gap: 20 }}>
          <div>
            <div style={{ background: "#fff", borderRadius: 12, padding: 24, boxShadow: "0 2px 12px rgba(0,0,0,0.06)", marginBottom: 16 }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 20 }}>
                <div>
                  <h2 style={{ margin: 0, fontSize: 20, fontWeight: 800, color: COLORS.navy }}>{c.nom}</h2>
                  <div style={{ color: "#64748B", fontSize: 13, marginTop: 4 }}>📍 {c.lieu} · Chef de chantier : {c.chef}</div>
                </div>
                <Badge label={c.statut} color={statutColor(c.statut)} />
              </div>
              {seuilDepasse && (
                <div style={{ background: COLORS.red + "12", border: `1px solid ${COLORS.red}40`, borderRadius: 8, padding: "10px 14px", marginBottom: 16, display: "flex", alignItems: "center", gap: 8 }}>
                  <span style={{ fontSize: 16 }}>⚠️</span>
                  <span style={{ fontSize: 12, fontWeight: 700, color: COLORS.red }}>
                    Seuil d'alerte budget franchi (seuil défini à {seuilInfo.label})
                  </span>
                </div>
              )}
              <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 16, marginBottom: 20 }}>
                {[
                  { label: "Budget alloué", value: `${c.budget} M FCFA`, color: COLORS.navy },
                  { label: "Dépensé", value: `${c.depense} M FCFA`, color: ratio > 80 ? COLORS.red : COLORS.green },
                  { label: "Budget restant", value: `${Math.max(0, +(c.budget - c.depense).toFixed(2))} M FCFA`, color: (c.budget - c.depense) <= c.budget * 0.1 ? COLORS.red : (c.budget - c.depense) <= c.budget * 0.3 ? COLORS.amber : COLORS.green },
                  { label: "Équipe", value: `${c.equipe} personnes`, color: COLORS.lightBlue },
                ].map((item, i) => (
                  <div key={i} style={{ background: "#F8FAFC", borderRadius: 8, padding: "14px 16px" }}>
                    <div style={{ fontSize: 11, color: "#94A3B8", marginBottom: 4 }}>{item.label}</div>
                    <div style={{ fontSize: 16, fontWeight: 800, color: item.color }}>{item.value}</div>
                  </div>
                ))}
              </div>
              <div>
                <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 8 }}>
                  <span style={{ fontSize: 13, fontWeight: 600, color: COLORS.navy }}>Avancement global</span>
                  <span style={{ fontSize: 16, fontWeight: 800, color: progressColor(c.avancement) }}>{c.avancement}%</span>
                </div>
                <ProgressBar value={c.avancement} height={12} />
              </div>
            </div>

            {/* Planning mini */}
            <div style={{ background: "#fff", borderRadius: 12, padding: 22, boxShadow: "0 2px 12px rgba(0,0,0,0.06)" }}>
              <h3 style={{ margin: "0 0 16px", fontSize: 14, fontWeight: 700, color: COLORS.navy }}>Tâches du planning</h3>
              {state.planning.filter(p => p.chantier.includes(c.nom.split(" ")[0])).map((t, i) => (
                <div key={i} style={{ padding: "10px 0", borderBottom: "1px solid #F1F5F9" }}>
                  <div style={{ display: "flex", justifyContent: "space-between" }}>
                    <span style={{ fontSize: 13, fontWeight: 600, color: "#334155" }}>{t.tache}</span>
                    <span style={{ fontSize: 12, color: "#94A3B8" }}>{t.debut} → {t.fin}</span>
                  </div>
                  <div style={{ marginTop: 6 }}>
                    <ProgressBar value={t.avancement} height={6} />
                  </div>
                </div>
              ))}
            </div>
          </div>

          <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
            <div style={{ background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 2px 12px rgba(0,0,0,0.06)" }}>
              <h4 style={{ margin: "0 0 12px", fontSize: 13, fontWeight: 700, color: COLORS.navy }}>Consommation budget</h4>
              <div style={{ position: "relative", margin: "10px auto", width: 120, height: 120 }}>
                <svg viewBox="0 0 36 36" style={{ transform: "rotate(-90deg)", width: "100%", height: "100%" }}>
                  <circle cx="18" cy="18" r="15.9" fill="none" stroke="#E2E8F0" strokeWidth="3" />
                  <circle cx="18" cy="18" r="15.9" fill="none"
                    stroke={ratio > 90 ? COLORS.red : ratio > 70 ? COLORS.amber : COLORS.green}
                    strokeWidth="3" strokeDasharray={`${ratio} ${100 - ratio}`} strokeLinecap="round"
                    style={{ transition: "stroke-dasharray 0.6s ease" }} />
                </svg>
                <div style={{ position: "absolute", inset: 0, display: "flex", alignItems: "center", justifyContent: "center", flexDirection: "column" }}>
                  <span style={{ fontSize: 20, fontWeight: 800, color: COLORS.navy }}>{ratio}%</span>
                  <span style={{ fontSize: 10, color: "#94A3B8" }}>consommé</span>
                </div>
              </div>
              <div style={{ textAlign: "center", fontSize: 12, color: "#64748B", marginBottom: 14 }}>
                {c.depense} M / {c.budget} M FCFA
              </div>

              {/* Budget restant — décrémente automatiquement à mesure que les dépenses / l'avancement progressent */}
              <div style={{ borderTop: "1px solid #F1F5F9", paddingTop: 14 }}>
                <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 6 }}>
                  <span style={{ fontSize: 12, fontWeight: 600, color: COLORS.navy }}>Budget restant</span>
                  <span style={{ fontSize: 14, fontWeight: 800, color: (c.budget - c.depense) <= c.budget * 0.1 ? COLORS.red : (c.budget - c.depense) <= c.budget * 0.3 ? COLORS.amber : COLORS.green }}>
                    {Math.max(0, +(c.budget - c.depense).toFixed(2))} M FCFA
                  </span>
                </div>
                <ProgressBar value={Math.max(0, 100 - ratio)} color={(c.budget - c.depense) <= c.budget * 0.1 ? COLORS.red : (c.budget - c.depense) <= c.budget * 0.3 ? COLORS.amber : COLORS.green} height={10} />
                <div style={{ fontSize: 10, color: "#94A3B8", marginTop: 4 }}>
                  {ratio >= 100 ? "⚠️ Budget épuisé" : `${100 - ratio}% du budget encore disponible`}
                </div>
              </div>

              {/* Seuil d'alerte budget personnalisable pour ce chantier */}
              <div style={{ borderTop: "1px solid #F1F5F9", marginTop: 14, paddingTop: 14 }}>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
                  <span style={{ fontSize: 12, fontWeight: 600, color: COLORS.navy }}>Alerte de ce chantier</span>
                  <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                    <span style={{ fontSize: 11, color: "#64748B" }}>{c.alerteActive !== false ? "Activée" : "Désactivée"}</span>
                    <ToggleSwitch checked={c.alerteActive !== false} onChange={v => updateAlerteChantier(c.id, v)} />
                  </div>
                </div>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
                  <span style={{ fontSize: 12, fontWeight: 600, color: COLORS.navy }}>Seuil d'alerte budget</span>
                  <span style={{ fontSize: 11, fontWeight: 700, color: seuilDepasse ? COLORS.red : COLORS.green }}>{seuilDepasse ? "⚠️ Dépassé" : "OK"}</span>
                </div>

                {/* Budget prévu affiché automatiquement comme référence */}
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10, padding: "8px 10px", background: "#F8FAFC", borderRadius: 8 }}>
                  <span style={{ fontSize: 11, color: "#64748B" }}>Budget prévu (initial)</span>
                  <span style={{ fontSize: 13, fontWeight: 800, color: COLORS.navy }}>{c.budget} M FCFA</span>
                </div>

                <div style={{ opacity: c.alerteActive !== false ? 1 : 0.45, pointerEvents: c.alerteActive !== false ? "auto" : "none" }}>
                  <span style={{ fontSize: 11, color: "#64748B", display: "block", marginBottom: 6 }}>Seuil d'alerte (montant)</span>
                  <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                    <input type="number" min={0} value={montantAffiche}
                      placeholder={`Ex: ${Math.round(c.budget * 0.8)}`}
                      onChange={e => updateSeuilChantierMontant(c.id, e.target.value)}
                      style={{ flex: 1, padding: "8px 10px", border: "1px solid #E2E8F0", borderRadius: 8, fontSize: 13, outline: "none", boxSizing: "border-box" }} />
                    <span style={{ fontSize: 12, fontWeight: 700, color: COLORS.navy }}>M FCFA</span>
                  </div>
                  <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginTop: 8, padding: "6px 10px", background: "#FFF8E8", borderRadius: 8 }}>
                    <span style={{ fontSize: 11, color: "#64748B" }}>≈ Pourcentage du budget</span>
                    <span style={{ fontSize: 13, fontWeight: 800, color: COLORS.amber }}>{pctAffiche}%</span>
                  </div>
                </div>
                <div style={{ fontSize: 10, color: "#94A3B8", marginTop: 8 }}>
                  L'alerte se déclenche dès que la dépense cumulée ({c.depense} M FCFA) atteint ce seuil. Une alerte sonore (3x2 bips) et une notification se déclenchent automatiquement.
                  {c.seuilBudgetMontant == null && " (seuil global actuel — non personnalisé)"}
                </div>
              </div>
            </div>

            <div style={{ background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 2px 12px rgba(0,0,0,0.06)", marginBottom: 16 }}>
              <h4 style={{ margin: "0 0 4px", fontSize: 13, fontWeight: 700, color: COLORS.navy }}>📐 Issu du DQE</h4>
              <p style={{ fontSize: 10, color: "#94A3B8", margin: "0 0 12px" }}>
                Le budget global et le montant de réalisation du chantier sont la somme des budgets et montants réalisés de chaque ligne du DQE. Le budget de chaque ligne inclut toutes les charges (matériaux, main-d'œuvre, matériel, frais).
              </p>

              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "8px 10px", background: "#F8FAFC", borderRadius: 8, marginBottom: 6 }}>
                <span style={{ fontSize: 11, color: "#64748B" }}>Budget global (Σ lignes DQE)</span>
                <span style={{ fontSize: 13, fontWeight: 800, color: COLORS.navy }}>{(totalDQE / 1000000).toFixed(2)} M FCFA</span>
              </div>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "8px 10px", background: "#F0FDF4", borderRadius: 8, marginBottom: 6 }}>
                <span style={{ fontSize: 11, color: "#64748B" }}>Réalisé cumulé (Σ lignes DQE)</span>
                <span style={{ fontSize: 13, fontWeight: 800, color: COLORS.green }}>{(montantRealiseDQE / 1000000).toFixed(2)} M FCFA</span>
              </div>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "8px 10px", background: "#FFF8E8", borderRadius: 8, marginBottom: 8 }}>
                <span style={{ fontSize: 11, color: "#64748B" }}>Reste à réaliser</span>
                <span style={{ fontSize: 13, fontWeight: 800, color: COLORS.amber }}>{((totalDQE - montantRealiseDQE) / 1000000).toFixed(2)} M FCFA</span>
              </div>

              {lignesChantier.length === 0 && (
                <div style={{ fontSize: 10, color: "#94A3B8" }}>Aucune ligne DQE rattachée à ce chantier pour le moment.</div>
              )}
              {lignesChantier.length > 0 && ecartRealisation !== 0 && (
                <div style={{ fontSize: 10, color: COLORS.amber, marginTop: 4 }}>
                  ℹ️ Écart de {Math.abs(ecartRealisation)} M FCFA avec le suivi manuel ({c.depense} M FCFA) — les lignes DQE font référence.
                </div>
              )}
              <div style={{ fontSize: 10, color: "#94A3B8", marginTop: 8 }}>
                {lignesChantier.length} ligne(s) DQE · {nbLignesEnAlerte} en alerte de seuil budget
              </div>
            </div>

            <div style={{ background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 2px 12px rgba(0,0,0,0.06)" }}>
              <h4 style={{ margin: "0 0 12px", fontSize: 13, fontWeight: 700, color: COLORS.navy }}>Indicateurs HSE</h4>
              {[["Niveau risque", c.risque, risqueColor(c.risque)], ["Incidents mois", "0", COLORS.green], ["Audits planifiés", "2", COLORS.lightBlue]].map(([l, v, col], i) => (
                <div key={i} style={{ display: "flex", justifyContent: "space-between", padding: "7px 0", borderBottom: i < 2 ? "1px solid #F1F5F9" : "none" }}>
                  <span style={{ fontSize: 12, color: "#64748B" }}>{l}</span>
                  <Badge label={v} color={col} />
                </div>
              ))}
            </div>

            <div style={{ background: COLORS.navy, borderRadius: 12, padding: 20, color: "#fff" }}>
              <h4 style={{ margin: "0 0 14px", fontSize: 13, fontWeight: 700 }}>Actions rapides</h4>
              {[
                ["📋 Rapport journalier", () => onNavigate && onNavigate("stocks", { sousOnglet: "journal", chantier: c.nom, openModal: "journal", type: "Travaux" })],
                ["💰 Enregistrer dépense", () => onNavigate && onNavigate("stocks", { sousOnglet: "caisse", chantier: c.nom, openModal: "caisse", caisseAction: "depense" })],
                ["👷 Pointer équipes", () => onNavigate && onNavigate("equipes", { chantier: c.nom })],
                ["📦 Sortie stock", () => onNavigate && onNavigate("stocks", { sousOnglet: "stocks", chantier: c.nom, openModal: "mouvement", mvtType: "Sortie" })],
              ].map(([a, action], i) => (
                <div key={i} onClick={action} style={{ padding: "8px 12px", background: "rgba(255,255,255,0.08)", borderRadius: 8, marginBottom: 6, cursor: "pointer", fontSize: 13, fontWeight: 500, transition: "background 0.2s" }}
                  onMouseEnter={ev => ev.currentTarget.style.background = "rgba(255,255,255,0.16)"}
                  onMouseLeave={ev => ev.currentTarget.style.background = "rgba(255,255,255,0.08)"}>
                  {a}
                </div>
              ))}
            </div>
          </div>
        </div>
      </div>
    );
  }

  return (
    <div style={{ padding: "24px 28px" }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
        <h1 style={{ margin: 0, fontSize: 22, fontWeight: 800, color: COLORS.navy }}>Chantiers</h1>
        <div style={{ display: "flex", gap: 8 }}>
          <button onClick={() => setShowSeuilModal(true)} style={{ padding: "9px 16px", border: `1px solid ${COLORS.navy}`, borderRadius: 8, background: "#fff", cursor: "pointer", fontSize: 12, fontWeight: 700, color: COLORS.navy }}>⚙️ Seuil budget global ({state.seuils.budget}%)</button>
          <button onClick={onNewChantier} style={{ background: COLORS.amber, color: "#fff", border: "none", borderRadius: 8, padding: "10px 20px", fontWeight: 700, cursor: "pointer", fontSize: 13 }}>+ Nouveau chantier</button>
        </div>
      </div>

      <div style={{ display: "flex", gap: 12, marginBottom: 20 }}>
        <input value={search} onChange={e => setSearch(e.target.value)} placeholder="Rechercher un chantier..."
          style={{ flex: 1, padding: "10px 14px", border: "1px solid #E2E8F0", borderRadius: 8, fontSize: 13, outline: "none", background: "#fff" }} />
        <div style={{ display: "flex", gap: 6 }}>
          {statuts.map(s => (
            <button key={s} onClick={() => setFilter(s)} style={{
              padding: "8px 14px", borderRadius: 8, border: "1px solid",
              borderColor: filter === s ? COLORS.navy : "#E2E8F0",
              background: filter === s ? COLORS.navy : "#fff",
              color: filter === s ? "#fff" : "#64748B",
              fontWeight: 600, fontSize: 12, cursor: "pointer"
            }}>{s}</button>
          ))}
        </div>
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "repeat(2, 1fr)", gap: 14 }}>
        {filtered.map((c, i) => {
          const seuilInfoCard = chantierSeuilDepasse(c, state);
          const seuilCardDepasse = seuilInfoCard.depasse;
          return (
          <div key={i} onClick={() => setSelectedChantier(c)} style={{
            background: "#fff", borderRadius: 12, padding: 20,
            boxShadow: "0 2px 12px rgba(0,0,0,0.06)", cursor: "pointer",
            border: seuilCardDepasse ? `1px solid ${COLORS.red}50` : "1px solid transparent", transition: "all 0.2s",
          }}
            onMouseEnter={e => e.currentTarget.style.borderColor = COLORS.amber}
            onMouseLeave={e => e.currentTarget.style.borderColor = seuilCardDepasse ? COLORS.red + "50" : "transparent"}>
            <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 12 }}>
              <div>
                <div style={{ fontSize: 14, fontWeight: 700, color: COLORS.navy }}>{c.nom}</div>
                <div style={{ fontSize: 12, color: "#94A3B8", marginTop: 2 }}>📍 {c.lieu} · {c.chef}</div>
              </div>
              <div style={{ display: "flex", flexDirection: "column", gap: 4, alignItems: "flex-end" }}>
                <Badge label={c.statut} color={statutColor(c.statut)} />
                <Badge label={c.risque} color={risqueColor(c.risque)} />
                {seuilCardDepasse && <Badge label={`⚠️ Seuil ${seuilInfoCard.label}`} color={COLORS.red} />}
              </div>
            </div>

            <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 8 }}>
              <span style={{ fontSize: 12, color: "#64748B" }}>Avancement</span>
              <span style={{ fontSize: 14, fontWeight: 800, color: progressColor(c.avancement) }}>{c.avancement}%</span>
            </div>
            <ProgressBar value={c.avancement} height={8} />

            <div style={{ display: "flex", justifyContent: "space-between", marginTop: 10, marginBottom: 4 }}>
              <span style={{ fontSize: 11, color: "#64748B" }}>Budget restant</span>
              <span style={{ fontSize: 12, fontWeight: 700, color: (c.budget - c.depense) <= c.budget * 0.1 ? COLORS.red : (c.budget - c.depense) <= c.budget * 0.3 ? COLORS.amber : COLORS.green }}>
                {Math.max(0, +(c.budget - c.depense).toFixed(2))} M / {c.budget} M
              </span>
            </div>
            <ProgressBar value={c.budget ? Math.max(0, 100 - (c.depense / c.budget) * 100) : 0} color={(c.budget - c.depense) <= c.budget * 0.1 ? COLORS.red : (c.budget - c.depense) <= c.budget * 0.3 ? COLORS.amber : COLORS.green} height={6} />

            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 8, marginTop: 12 }}>
              {[
                { l: "Budget", v: `${c.budget}M` },
                { l: "Dépensé", v: `${c.depense}M` },
                { l: "Équipe", v: `${c.equipe} pers.` },
              ].map((item, j) => (
                <div key={j} style={{ background: "#F8FAFC", borderRadius: 6, padding: "8px 10px" }}>
                  <div style={{ fontSize: 10, color: "#94A3B8" }}>{item.l}</div>
                  <div style={{ fontSize: 13, fontWeight: 700, color: COLORS.navy }}>{item.v}</div>
                </div>
              ))}
            </div>

          </div>
          );
        })}
      </div>

      {/* Modale Seuil budget global */}
      {showSeuilModal && (
        <div style={{ position: "fixed", inset: 0, background: "rgba(15,45,74,0.5)", zIndex: 1000, display: "flex", alignItems: "center", justifyContent: "center", backdropFilter: "blur(3px)" }}
          onClick={e => e.target === e.currentTarget && setShowSeuilModal(false)}>
          <div style={{ background: "#fff", borderRadius: 16, width: 420, padding: 28, boxShadow: "0 24px 80px rgba(0,0,0,0.2)" }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 18 }}>
              <h3 style={{ margin: 0, fontSize: 16, fontWeight: 800, color: COLORS.navy }}>⚙️ Seuil d'alerte budget global</h3>
              <button onClick={() => setShowSeuilModal(false)} style={{ background: "none", border: "none", fontSize: 18, cursor: "pointer", color: "#64748B" }}>✕</button>
            </div>
            <p style={{ fontSize: 12, color: "#64748B", lineHeight: 1.5, marginBottom: 18 }}>
              Ce seuil déclenche une alerte automatique dès qu'un chantier atteint ce niveau de consommation de son budget. Chaque chantier peut aussi définir son propre seuil dans sa fiche détaillée.
            </p>
            <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 8 }}>
              <input type="range" min={10} max={100} step={5} value={state.seuils.budget}
                onChange={e => updateSeuilGlobal(e.target.value)}
                style={{ flex: 1, accentColor: COLORS.amber, cursor: "pointer" }} />
              <span style={{ fontSize: 18, fontWeight: 800, color: COLORS.navy, minWidth: 48, textAlign: "right" }}>{state.seuils.budget}%</span>
            </div>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginTop: 18 }}>
              <button onClick={() => { setShowSeuilModal(false); onNavigate("alertes-seuils"); }} style={{ background: "none", border: "none", color: COLORS.lightBlue, fontSize: 12, fontWeight: 600, cursor: "pointer", padding: 0 }}>⚙️ Gérer tous les seuils →</button>
              <button onClick={() => setShowSeuilModal(false)} style={{ padding: "9px 22px", background: COLORS.amber, border: "none", borderRadius: 8, color: "#fff", fontWeight: 700, fontSize: 13, cursor: "pointer" }}>Fermer</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

// ─── IMPORT DE PLANNING (CSV / Excel / JSON) ─────────────────────────
// Normalise une ligne importée (peu importe la casse ou la langue des
// en-têtes de colonnes) vers le format interne { tache, chantier, debut,
// fin, resp, avancement }.
function findCol(row, aliases) {
  const keys = Object.keys(row);
  for (const alias of aliases) {
    const found = keys.find(k => k.trim().toLowerCase().replace(/[^a-z0-9]/g, "") === alias);
    if (found !== undefined && String(row[found]).trim() !== "") return row[found];
  }
  return "";
}

// Détecte un préfixe de numérotation hiérarchique (WBS) en tête du libellé
// d'une tâche importée — ex. "1.", "1.2", "1.2.3", "2)", "1-1-2" — très
// fréquent dans les exports MS Project / Excel de planning BTP. Le nombre de
// segments (séparés par un point ou un tiret) donne directement le niveau
// hiérarchique. Contrairement à l'indentation du texte (espaces en début de
// cellule), cette numérotation survit à l'export Excel/CSV même quand la
// mise en forme (retrait de cellule) ne suit pas le texte lui-même — c'est
// donc un indice bien plus fiable pour reconstituer la structure lots /
// sous-lots / tâches d'un planning importé.
function niveauDepuisNumerotation(tache) {
  const m = String(tache || "").trim().match(/^(\d+(?:[.\-]\d+)+|\d+)[.\)\-]?\s+\S/);
  if (!m) return null;
  const segments = m[1].split(/[.\-]/).filter(Boolean);
  return Math.max(0, segments.length - 1);
}

function normalizeImportedRow(row) {
  const tacheRaw = findCol(row, ["tache", "tâche", "task", "nom", "activite", "activité", "libelle", "libellé"]);
  const chantier = findCol(row, ["chantier", "site", "projet", "project"]);
  const debut = findCol(row, ["debut", "début", "start", "startdate", "datedebut", "datedébut"]);
  const fin = findCol(row, ["fin", "end", "enddate", "datefin"]);
  const resp = findCol(row, ["resp", "responsable", "owner", "chef", "assignee"]);
  let avancementRaw = findCol(row, ["avancement", "progress", "progression", "pourcentage", "avancementpct"]);
  let avancement = parseInt(String(avancementRaw).replace("%", "").trim(), 10);
  if (isNaN(avancement)) avancement = 0;
  avancement = Math.max(0, Math.min(100, avancement));

  // Hiérarchie (lots / sous-lots) — colonne "Niveau" explicite si le fichier
  // en contient une, sinon déduite de l'indentation du libellé (espaces ou
  // tabulations en début de cellule, comme dans un export MS Project ou un
  // plan Excel indenté). Par défaut : liste plate (niveau 0 pour tous).
  const tacheStr = String(tacheRaw || "");
  const niveauRaw = findCol(row, ["niveau", "level", "lvl", "rang", "wbs", "indent", "indentation"]);
  const indentMatch = tacheStr.match(/^[\s\u00A0]*/)[0].replace(/\t/g, "  ");
  const indentLevel = Math.floor(indentMatch.length / 2);
  let niveau = parseInt(String(niveauRaw).trim(), 10);
  if (isNaN(niveau)) {
    const niveauNumerote = niveauDepuisNumerotation(tacheStr);
    niveau = niveauNumerote !== null ? niveauNumerote : indentLevel;
  }
  niveau = Math.max(0, niveau);

  return {
    tache: tacheStr.trim(), chantier: String(chantier || "").trim(),
    debut: String(debut || "").trim(), fin: String(fin || "").trim(),
    resp: String(resp || "").trim(), avancement, niveau
  };
}

// Déduit automatiquement, pour une liste de tâches importées, quelles lignes
// sont des lots/sous-lots "sommaire" : une ligne l'est dès que la ligne
// suivante a un niveau hiérarchique plus profond que le sien — exactement la
// même règle que celle utilisée pour afficher et replier le Gantt, ce qui
// garantit que la hiérarchie importée reste toujours cohérente avec l'affichage.
function deriveSommaire(rows) {
  return rows.map((r, i) => ({
    ...r,
    sommaire: i + 1 < rows.length && rows[i + 1].niveau > r.niveau
  }));
}

// Génère des tâches de planning à partir des chapitres (et éventuellement des
// lignes) du DQE d'un chantier — l'avancement de chaque tâche est calculé à
// partir du rapport qté exécutée / qté marché du DQE, et chaque tâche garde
// une référence (refDQE) vers sa ligne ou son chapitre d'origine.
function genererPlanningDepuisDQE(chapitres, chantier, detail) {
  const rows = [];
  (chapitres || []).filter(ch => ch.chantier === chantier).forEach(ch => {
    const totalMarche = ch.lignes.reduce((s, l) => s + (Number(l.qte_marche) || 0), 0);
    const totalExec = ch.lignes.reduce((s, l) => s + (Number(l.qte_exec) || 0), 0);
    const avChapitre = totalMarche > 0 ? Math.round(Math.min(100, (totalExec / totalMarche) * 100)) : 0;
    if (detail) {
      rows.push({ tache: ch.chapitre, chantier, debut: "", fin: "", resp: "", avancement: avChapitre, niveau: 0, refDQE: `chap:${ch.id}` });
      ch.lignes.forEach(l => {
        const qm = Number(l.qte_marche) || 0, qe = Number(l.qte_exec) || 0;
        const av = qm > 0 ? Math.round(Math.min(100, (qe / qm) * 100)) : 0;
        rows.push({ tache: `${l.ref ? l.ref + " — " : ""}${l.designation}`, chantier, debut: "", fin: "", resp: "", avancement: av, niveau: 1, refDQE: `ligne:${l.id}` });
      });
    } else {
      rows.push({ tache: ch.chapitre, chantier, debut: "", fin: "", resp: "", avancement: avChapitre, niveau: 0, refDQE: `chap:${ch.id}` });
    }
  });
  return rows;
}

// Simulation d'extraction PDF (OCR) pour un planning — l'extraction réelle du
// texte/tableau d'un PDF n'est pas disponible côté client dans cet
// environnement (même limitation que pour l'import PDF du DQE). Le résultat
// simulé conserve une structure hiérarchique réaliste (lot > sous-tâches)
// pour que l'aperçu avant import reflète fidèlement le comportement attendu.
function parsePlanningPDFFile(file, chantierDefaut) {
  const c = chantierDefaut || "";
  return [
    { tache: "Préparation et installation de chantier", chantier: c, debut: "", fin: "", resp: "", avancement: 0, niveau: 0 },
    { tache: "  Installation de la base vie", chantier: c, debut: "", fin: "", resp: "", avancement: 0, niveau: 1 },
    { tache: "  Clôture et signalisation de chantier", chantier: c, debut: "", fin: "", resp: "", avancement: 0, niveau: 1 },
    { tache: "Gros œuvre", chantier: c, debut: "", fin: "", resp: "", avancement: 0, niveau: 0 },
    { tache: "  Terrassements généraux", chantier: c, debut: "", fin: "", resp: "", avancement: 0, niveau: 1 },
    { tache: "  Fondations", chantier: c, debut: "", fin: "", resp: "", avancement: 0, niveau: 1 },
  ].map(normalizeImportedRow).filter(r => r.tache);
}

function ImportPlanningModal({ onClose, onImport, dqeChapitres, chantiers }) {
  const [fileName, setFileName] = useState("");
  const [parsedRows, setParsedRows] = useState([]);
  const [error, setError] = useState("");
  const [loading, setLoading] = useState(false);
  const [mode, setMode] = useState("ajouter"); // "ajouter" ou "remplacer"
  const fileInputRef = useRef(null);

  // Chantier où exécuter le planning importé — sélectionné explicitement,
  // il est appliqué à toutes les tâches du fichier importé (le fichier n'a
  // donc pas besoin de colonne Chantier, et si il en contient une, elle est
  // ignorée au profit de ce choix explicite).
  const [chantierCible, setChantierCible] = useState((chantiers && chantiers[0]) || "");

  const resetState = () => { setParsedRows([]); setError(""); setFileName(""); };

  // Permet d'ajuster manuellement la hiérarchie (lot / sous-lot / tâche)
  // d'une ligne de l'aperçu avant import — utile quand le fichier source
  // n'a ni colonne "Niveau" explicite, ni numérotation, ni indentation
  // exploitable, et que la structure automatique ne suffit pas. Le niveau
  // ne peut pas dépasser celui de la ligne précédente + 1 (comme un retrait
  // de plan classique), et la hiérarchie affichée (sommaire) est
  // recalculée immédiatement après chaque changement.
  const indenterLigne = (idx) => setParsedRows(rows => {
    const precedent = idx > 0 ? (rows[idx - 1].niveau || 0) : 0;
    const next = rows.map((r, i) => i === idx ? { ...r, niveau: Math.min((r.niveau || 0) + 1, precedent + 1) } : r);
    return deriveSommaire(next);
  });
  const sortirLigne = (idx) => setParsedRows(rows => {
    const next = rows.map((r, i) => i === idx ? { ...r, niveau: Math.max(0, (r.niveau || 0) - 1) } : r);
    return deriveSommaire(next);
  });

  const assignerChantier = (rows) => rows.map(r => ({ ...r, chantier: chantierCible }));

  const handleFile = (file) => {
    if (!file) return;
    if (!chantierCible) { setError("Sélectionnez d'abord le chantier où exécuter ce planning."); return; }
    resetState();
    setFileName(file.name);
    setLoading(true);
    const ext = file.name.split(".").pop().toLowerCase();

    if (ext === "csv" || ext === "txt") {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const result = Papa.parse(e.target.result, { header: true, skipEmptyLines: true });
          const rows = deriveSommaire(assignerChantier(result.data.map(normalizeImportedRow).filter(r => r.tache)));
          if (rows.length === 0) throw new Error("Aucune tâche exploitable trouvée dans le fichier.");
          setParsedRows(rows);
        } catch (err) { setError(err.message || "Erreur lors de la lecture du fichier CSV."); }
        setLoading(false);
      };
      reader.onerror = () => { setError("Impossible de lire le fichier."); setLoading(false); };
      reader.readAsText(file);
    } else if (ext === "xlsx" || ext === "xls") {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const wb = XLSX.read(e.target.result, { type: "array" });
          const sheet = wb.Sheets[wb.SheetNames[0]];
          const json = XLSX.utils.sheet_to_json(sheet, { defval: "" });
          const rows = deriveSommaire(assignerChantier(json.map(normalizeImportedRow).filter(r => r.tache)));
          if (rows.length === 0) throw new Error("Aucune tâche exploitable trouvée dans le classeur.");
          setParsedRows(rows);
        } catch (err) { setError(err.message || "Erreur lors de la lecture du fichier Excel."); }
        setLoading(false);
      };
      reader.onerror = () => { setError("Impossible de lire le fichier."); setLoading(false); };
      reader.readAsArrayBuffer(file);
    } else if (ext === "json") {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const data = JSON.parse(e.target.result);
          const arr = Array.isArray(data) ? data : (data.planning || data.tasks || []);
          const rows = deriveSommaire(assignerChantier(arr.map(normalizeImportedRow).filter(r => r.tache)));
          if (rows.length === 0) throw new Error("Aucune tâche exploitable trouvée dans le fichier JSON.");
          setParsedRows(rows);
        } catch (err) { setError(err.message || "Fichier JSON invalide."); }
        setLoading(false);
      };
      reader.onerror = () => { setError("Impossible de lire le fichier."); setLoading(false); };
      reader.readAsText(file);
    } else if (ext === "pdf") {
      // Extraction simulée (voir parsePlanningPDFFile) — comme pour l'import
      // PDF du DQE, le texte réel du PDF n'est pas analysé côté client ici.
      setTimeout(() => {
        try {
          const rows = deriveSommaire(assignerChantier(parsePlanningPDFFile(file, chantierCible)));
          if (rows.length === 0) throw new Error("Aucune tâche exploitable trouvée dans le PDF.");
          setParsedRows(rows);
        } catch (err) { setError(err.message || "Erreur lors de la lecture du fichier PDF."); }
        setLoading(false);
      }, 1200);
    } else {
      setError("Format non supporté. Utilisez un fichier .csv, .xlsx, .xls, .pdf ou .json.");
      setLoading(false);
    }
  };

  const handleDrop = (e) => {
    e.preventDefault();
    const file = e.dataTransfer.files?.[0];
    handleFile(file);
  };

  const confirmImport = () => {
    if (parsedRows.length === 0) return;
    onImport(parsedRows, mode);
    onClose();
  };

  return (
    <div style={{ position: "fixed", inset: 0, background: "rgba(15,45,74,0.55)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1000, padding: 20 }} onClick={onClose}>
      <div style={{ background: "#fff", borderRadius: 14, width: "100%", maxWidth: 620, maxHeight: "85vh", overflow: "auto", padding: 26 }} onClick={e => e.stopPropagation()}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 6 }}>
          <h2 style={{ margin: 0, fontSize: 18, fontWeight: 800, color: COLORS.navy }}>📥 Importer un planning</h2>
          <button onClick={onClose} style={{ background: "none", border: "none", fontSize: 18, cursor: "pointer", color: "#94A3B8" }}>✕</button>
        </div>
        <div style={{ marginBottom: 14, marginTop: 10 }}>
          {chantiers && chantiers.length > 0 ? (
            <select value={chantierCible} onChange={e => setChantierCible(e.target.value)}
              style={{ width: "100%", padding: "9px 10px", borderRadius: 8, border: "1px solid #E2E8F0", fontSize: 13, color: COLORS.navy, boxSizing: "border-box" }}>
              {chantiers.map(c => <option key={c} value={c}>{c}</option>)}
            </select>
          ) : (
            <div style={{ background: "#FEF2F2", border: `1px solid ${COLORS.red}`, borderRadius: 8, padding: "10px 14px", fontSize: 12.5, color: COLORS.red }}>
              ⚠️ Aucun chantier disponible. Créez d'abord un chantier.
            </div>
          )}
        </div>

        <div
          onDragOver={e => e.preventDefault()}
          onDrop={handleDrop}
          onClick={() => chantierCible && fileInputRef.current?.click()}
          style={{
            border: `2px dashed ${error ? COLORS.red : "#CBD5E1"}`, borderRadius: 10, padding: "28px 16px",
            textAlign: "center", cursor: chantierCible ? "pointer" : "not-allowed", background: "#F8FAFC", marginBottom: 16,
            opacity: chantierCible ? 1 : 0.5
          }}>
          <div style={{ fontSize: 28, marginBottom: 8 }}>📁</div>
          <div style={{ fontSize: 13, fontWeight: 700, color: COLORS.navy }}>{fileName || "Cliquez ou déposez un fichier ici"}</div>
          <div style={{ fontSize: 11, color: "#94A3B8", marginTop: 4 }}>.xlsx · .xls · .pdf · .csv · .json</div>
          <input ref={fileInputRef} type="file" accept=".csv,.xlsx,.xls,.pdf,.json,.txt" style={{ display: "none" }}
            onChange={e => handleFile(e.target.files?.[0])} disabled={!chantierCible} />
        </div>

        {loading && <div style={{ fontSize: 12.5, color: "#64748B", marginBottom: 12 }}>⏳ Analyse du fichier...</div>}

        {error && (
          <div style={{ background: "#FEF2F2", border: `1px solid ${COLORS.red}`, borderRadius: 8, padding: "10px 14px", fontSize: 12.5, color: COLORS.red, marginBottom: 16 }}>
            ⚠️ {error}
          </div>
        )}

        {parsedRows.length > 0 && !loading && (
          <>
            <div style={{ background: "#F0FDF4", border: `1px solid ${COLORS.green}`, borderRadius: 8, padding: "10px 14px", fontSize: 12.5, color: COLORS.green, marginBottom: 14, fontWeight: 700 }}>
              ✅ {parsedRows.length} tâche(s) détectée(s) et prête(s) à être importée(s).
            </div>
            {fileName.toLowerCase().endsWith(".pdf") && (
              <div style={{ background: "#FFF8E8", border: `1px solid ${COLORS.amber}`, borderRadius: 8, padding: "10px 14px", fontSize: 12, color: "#92400E", marginBottom: 14 }}>
                ⚠️ Extraction PDF approximative — vérifiez les tâches et les dates ci-dessous avant de confirmer l'import.
              </div>
            )}

            <p style={{ fontSize: 11, color: "#94A3B8", marginTop: 0, marginBottom: 8 }}>
              La hiérarchie (lots / sous-lots / tâches) est déduite automatiquement du fichier. Si elle n'est pas correcte, ajustez-la ligne par ligne avec <strong>◀ ▶</strong> avant de confirmer l'import.
            </p>
            <div style={{ maxHeight: 220, overflow: "auto", border: "1px solid #E2E8F0", borderRadius: 8, marginBottom: 16 }}>
              <div style={{ display: "grid", gridTemplateColumns: "2fr 1.4fr 0.8fr 0.8fr 1.2fr 0.8fr", background: "#F8FAFC", padding: "8px 12px", position: "sticky", top: 0 }}>
                {["Tâche", "Chantier", "Début", "Fin", "Resp.", "%"].map((h, i) => (
                  <div key={i} style={{ fontSize: 10, fontWeight: 700, color: "#94A3B8", textTransform: "uppercase" }}>{h}</div>
                ))}
              </div>
              {parsedRows.slice(0, 50).map((r, i) => (
                <div key={i} style={{
                  display: "grid", gridTemplateColumns: "2fr 1.4fr 0.8fr 0.8fr 1.2fr 0.8fr", padding: "7px 12px",
                  borderTop: "1px solid #F1F5F9", fontSize: 11.5, color: "#334155",
                  background: r.sommaire ? "#F8FAFC" : "transparent", fontWeight: r.sommaire ? 700 : 400
                }}>
                  <div style={{ display: "flex", alignItems: "center", gap: 5, overflow: "hidden" }}>
                    <div style={{ display: "flex", gap: 1, flexShrink: 0 }}>
                      <button onClick={() => sortirLigne(i)} disabled={(r.niveau || 0) === 0} title="Diminuer le niveau"
                        style={{
                          width: 16, height: 16, fontSize: 8, lineHeight: 1, border: "1px solid #E2E8F0", borderRadius: 3,
                          background: (r.niveau || 0) === 0 ? "#F8FAFC" : "#fff", color: (r.niveau || 0) === 0 ? "#CBD5E1" : COLORS.navy,
                          cursor: (r.niveau || 0) === 0 ? "not-allowed" : "pointer", padding: 0
                        }}>◀</button>
                      <button onClick={() => indenterLigne(i)} title="Augmenter le niveau (rattacher au lot précédent)"
                        style={{ width: 16, height: 16, fontSize: 8, lineHeight: 1, border: "1px solid #E2E8F0", borderRadius: 3, background: "#fff", color: COLORS.navy, cursor: "pointer", padding: 0 }}>▶</button>
                    </div>
                    <div style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", paddingLeft: (r.niveau || 0) * 12 }}>
                      {r.refDQE && <span title="Lié au DQE" style={{ marginRight: 4 }}>🔗</span>}
                      {r.tache}
                    </div>
                  </div>
                  <div style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{r.chantier}</div>
                  <div>{r.debut}</div>
                  <div>{r.fin}</div>
                  <div style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{r.resp}</div>
                  <div>{r.avancement}%</div>
                </div>
              ))}
              {parsedRows.length > 50 && (
                <div style={{ padding: "8px 12px", fontSize: 11, color: "#94A3B8", borderTop: "1px solid #F1F5F9" }}>
                  … et {parsedRows.length - 50} autre(s) tâche(s).
                </div>
              )}
            </div>

            <div style={{ display: "flex", gap: 10, marginBottom: 18 }}>
              <button onClick={() => setMode("ajouter")} style={{
                flex: 1, padding: "9px 12px", borderRadius: 8, border: `1.5px solid ${mode === "ajouter" ? COLORS.navy : "#E2E8F0"}`,
                background: mode === "ajouter" ? "#EFF6FF" : "#fff", color: mode === "ajouter" ? COLORS.navy : "#64748B",
                fontWeight: 700, fontSize: 12, cursor: "pointer"
              }}>➕ Ajouter au planning existant</button>
              <button onClick={() => setMode("remplacer")} style={{
                flex: 1, padding: "9px 12px", borderRadius: 8, border: `1.5px solid ${mode === "remplacer" ? COLORS.red : "#E2E8F0"}`,
                background: mode === "remplacer" ? "#FEF2F2" : "#fff", color: mode === "remplacer" ? COLORS.red : "#64748B",
                fontWeight: 700, fontSize: 12, cursor: "pointer"
              }}>♻️ Remplacer le planning</button>
            </div>
          </>
        )}

        <div style={{ display: "flex", justifyContent: "flex-end", gap: 10 }}>
          <button onClick={onClose} style={{ padding: "10px 18px", background: "#fff", border: "1px solid #E2E8F0", borderRadius: 8, color: "#64748B", fontWeight: 600, fontSize: 12.5, cursor: "pointer" }}>Annuler</button>
          <button onClick={confirmImport} disabled={parsedRows.length === 0} style={{
            padding: "10px 18px", background: parsedRows.length ? COLORS.amber : "#E2E8F0", border: "none", borderRadius: 8,
            color: parsedRows.length ? "#fff" : "#94A3B8", fontWeight: 700, fontSize: 12.5, cursor: parsedRows.length ? "pointer" : "default"
          }}>Importer {parsedRows.length > 0 ? `(${parsedRows.length})` : ""}</button>
        </div>
      </div>
    </div>
  );
}

// ─── GANTT CHART — composant réutilisable (hiérarchie + frise chronologique) ──
function frDateCourte(d) {
  const p = n => String(n).padStart(2, "0");
  return `${p(d.getDate())}/${p(d.getMonth() + 1)}/${String(d.getFullYear()).slice(2)}`;
}

// ─── EXPORT PDF DU PLANNING — génère une vue imprimable (tous les lots/sous-lots) ──
// Ouvre un nouvel onglet avec un tableau complet du planning, puis déclenche
// l'impression du navigateur : l'utilisateur choisit "Enregistrer en PDF"
// comme destination pour obtenir le fichier PDF (aucune dépendance externe).
// Génère un rapport de présence imprimable pour une équipe donnée (mêmes
// principes que exportPlanningPDF : fenêtre HTML dédiée + impression).
function exportPresencePDF(equipe, membres) {
  const lignes = membres.slice(0, equipe.effectif).map((m, j) => `
    <tr>
      <td>${m}</td>
      <td style="text-align:center; color:${j < equipe.pointage ? "#1E7D45" : "#C0392B"}; font-weight:700;">${j < equipe.pointage ? "✓ Présent" : "✗ Absent"}</td>
    </tr>`).join("");

  const html = `<!DOCTYPE html>
<html lang="fr"><head><meta charset="utf-8" />
<title>Rapport de présence — ${equipe.nom} — SIGIC BTP</title>
<style>
  * { box-sizing: border-box; }
  body { font-family: Arial, Helvetica, sans-serif; color: #1E293B; margin: 24px; }
  .entete { display:flex; justify-content:space-between; align-items:flex-end; border-bottom:2px solid #0F2D4A; padding-bottom:10px; margin-bottom:16px; }
  .produit { font-size:15px; font-weight:800; color:#0F2D4A; }
  h1 { font-size:16px; margin:0; color:#0F2D4A; }
  .meta { font-size:11px; color:#64748B; }
  .stats { display:flex; gap:14px; margin-bottom:18px; }
  .stat { flex:1; background:#F8FAFC; border-radius:8px; padding:10px 14px; text-align:center; }
  .stat b { display:block; font-size:20px; color:#0F2D4A; }
  .stat span { font-size:10px; color:#94A3B8; text-transform:uppercase; }
  table { width:100%; border-collapse:collapse; font-size:12px; }
  th { text-align:left; background:#F8FAFC; border-bottom:1px solid #CBD5E1; padding:7px 10px; text-transform:uppercase; font-size:9.5px; letter-spacing:0.4px; color:#64748B; }
  td { padding:6px 10px; border-bottom:1px solid #F1F5F9; }
  @media print { @page { size:A4 portrait; margin:14mm; } }
</style></head>
<body>
  <div class="entete">
    <div class="produit">SIGIC BTP</div>
    <div style="text-align:right"><h1>Rapport de présence — ${equipe.nom}</h1><div class="meta">${equipe.chantier} · Chef : ${equipe.chef} · Édité le ${new Date().toLocaleDateString("fr-FR")}</div></div>
  </div>
  <div class="stats">
    <div class="stat"><b>${equipe.effectif}</b><span>Effectif</span></div>
    <div class="stat"><b style="color:#1E7D45">${equipe.pointage}</b><span>Présents</span></div>
    <div class="stat"><b style="color:#C0392B">${equipe.effectif - equipe.pointage}</b><span>Absents</span></div>
    <div class="stat"><b>${Math.round((equipe.pointage / equipe.effectif) * 100)}%</b><span>Taux de présence</span></div>
  </div>
  <table>
    <thead><tr><th>Membre</th><th style="text-align:center">Statut</th></tr></thead>
    <tbody>${lignes}</tbody>
  </table>
</body></html>`;

  const fenetre = window.open("", "_blank");
  if (!fenetre) return;
  fenetre.document.open();
  fenetre.document.write(html);
  fenetre.document.close();
  fenetre.onload = () => { fenetre.focus(); fenetre.print(); };
}

function exportPlanningPDF(rows, titre) {
  const fmt = d => (d instanceof Date ? frDateCourte(d) : (d || ""));
  const lignes = rows.map(r => `
    <tr class="${r.sommaire ? "sommaire niv-" + r.niveau : "detail"}">
      <td style="padding-left:${(r.niveau || 0) * 18 + 8}px">${r.label}</td>
      <td>${r.duree || ""}</td>
      <td>${fmt(r.debut)}</td>
      <td>${fmt(r.fin)}</td>
      <td>${typeof r.avancement === "number" ? r.avancement + " %" : ""}</td>
    </tr>`).join("");

  const html = `<!DOCTYPE html>
<html lang="fr"><head><meta charset="utf-8" />
<title>${titre} — SIGIC BTP</title>
<style>
  * { box-sizing: border-box; }
  body { font-family: Arial, Helvetica, sans-serif; color: #1E293B; margin: 24px; }
  .entete { display:flex; justify-content:space-between; align-items:flex-end; border-bottom:2px solid #0F2D4A; padding-bottom:10px; margin-bottom:16px; }
  .marque { font-size:10px; font-weight:700; letter-spacing:1.5px; text-transform:uppercase; color:#F5A623; }
  .produit { font-size:15px; font-weight:800; color:#0F2D4A; }
  h1 { font-size:16px; margin:0; color:#0F2D4A; }
  .meta { font-size:11px; color:#64748B; }
  table { width:100%; border-collapse:collapse; font-size:11px; }
  th { text-align:left; background:#F8FAFC; border-bottom:1px solid #CBD5E1; padding:6px 8px; text-transform:uppercase; font-size:9.5px; letter-spacing:0.4px; color:#64748B; }
  td { padding:5px 8px; border-bottom:1px solid #F1F5F9; }
  tr.sommaire td { font-weight:800; color:#0F2D4A; background:#F1F5F9; }
  tr.niv-0 td { background:#0F2D4A; color:#fff; }
  @media print { @page { size:A4 landscape; margin:14mm; } }
</style></head>
<body>
  <div class="entete">
    <div><div class="produit">SIGIC BTP</div></div>
    <div style="text-align:right"><h1>${titre}</h1><div class="meta">Édité le ${new Date().toLocaleDateString("fr-FR")} — ${rows.length} ligne(s), tous lots et sous-lots</div></div>
  </div>
  <table>
    <thead><tr><th>Désignation</th><th>Durée</th><th>Début</th><th>Fin</th><th>Avanc.</th></tr></thead>
    <tbody>${lignes}</tbody>
  </table>
</body></html>`;

  const fenetre = window.open("", "_blank");
  if (!fenetre) return;
  fenetre.document.open();
  fenetre.document.write(html);
  fenetre.document.close();
  fenetre.onload = () => { fenetre.focus(); fenetre.print(); };
}
// Détermine, pour chaque ligne du planning brut, si elle possède des
// enfants directs (la ligne suivante a un niveau de hiérarchie supérieur).
function ligneAEnfants(rows, i) {
  return i + 1 < rows.length && rows[i + 1].niveau > rows[i].niveau;
}

// Structure les lignes d'un planning pour l'affichage Gantt : les fichiers
// importés (Excel, CSV, PDF...) ne renseignent en général de vraies dates
// que sur les tâches de dernier niveau, pas sur les lots/sous-lots — alors
// que le planning détaillé de Projet INJS, saisi manuellement, porte déjà
// une date de début/fin et une durée sur chaque niveau. Pour que le Gantt de
// n'importe quel chantier importé soit organisé de la même façon, on calcule
// automatiquement, pour chaque ligne "sommaire" sans dates propres, le début
// le plus tôt et la fin la plus tardive de tout son sous-arbre (traitement
// du bas vers le haut, pour que les niveaux intermédiaires héritent bien des
// dates déjà agrégées de leurs propres enfants), puis en déduit sa durée en
// jours si elle n'est pas renseignée.
function structurerLignesGantt(rows) {
  const result = rows.map(r => ({ ...r }));
  for (let i = result.length - 1; i >= 0; i--) {
    const r = result[i];
    if (!ligneAEnfants(result, i)) continue;
    let finBloc = i + 1;
    while (finBloc < result.length && result[finBloc].niveau > r.niveau) finBloc++;
    const enfants = result.slice(i + 1, finBloc);
    if (!r.debut) {
      const debuts = enfants.map(e => e.debut).filter(Boolean);
      if (debuts.length) r.debut = new Date(Math.min(...debuts));
    }
    if (!r.fin) {
      const fins = enfants.map(e => e.fin).filter(Boolean);
      if (fins.length) r.fin = new Date(Math.max(...fins));
    }
  }
  result.forEach(r => {
    if (!r.duree && r.debut && r.fin) {
      const jours = Math.max(1, Math.round((r.fin - r.debut) / 86400000));
      r.duree = `${jours} jrs`;
    }
  });
  return result;
}

// Calcule la liste des lignes visibles compte tenu de l'état de repliage :
// toute ligne "sommaire" repliée masque l'intégralité de son sous-arbre
// (sous-lots ET tâches), quel que soit leur propre état de repliage.
function calculerLignesVisibles(rows, repliees) {
  const visibles = [];
  const pileRepli = []; // niveaux dont le sous-arbre est actuellement masqué
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    while (pileRepli.length && r.niveau <= pileRepli[pileRepli.length - 1]) pileRepli.pop();
    const masquee = pileRepli.length > 0;
    const aEnfants = ligneAEnfants(rows, i);
    if (!masquee) visibles.push({ ...r, _i: i, _aEnfants: aEnfants });
    if (!masquee && r.sommaire && aEnfants && repliees.has(i)) pileRepli.push(r.niveau);
  }
  return visibles;
}

function GanttChart({ rows: rowsBrutes }) {
  const ROW_H = 25;
  const HEADER_H = 34;
  const LEFT_W = 430;
  const COL_MIN_W = 22; // largeur minimale d'une colonne mensuelle, comme Excel

  // Toujours structurer les lignes (dates/durée des lots agrégées depuis
  // leurs enfants quand elles manquent) — garantit un Gantt bien organisé
  // quel que soit le chantier, y compris pour un planning fraîchement importé.
  const rows = useMemo(() => structurerLignesGantt(rowsBrutes), [rowsBrutes]);

  // Par défaut, tout est replié sauf les lots de premier niveau (niveau 0) :
  // on clique sur un lot pour dérouler ses sous-lots, puis sur un sous-lot
  // pour dérouler les tâches à exécuter.
  const [repliees, setRepliees] = useState(() => {
    const s = new Set();
    rows.forEach((r, i) => { if (r.sommaire && ligneAEnfants(rows, i)) s.add(i); });
    return s;
  });

  const toggleLigne = (i) => setRepliees(prev => {
    const next = new Set(prev);
    if (next.has(i)) next.delete(i); else next.add(i);
    return next;
  });

  const visibleRows = useMemo(() => calculerLignesVisibles(rows, repliees), [rows, repliees]);

  const dates = rows.flatMap(r => [r.debut, r.fin]).filter(Boolean);
  const minDate = new Date(Math.min(...dates));
  const maxDate = new Date(Math.max(...dates));
  const totalDays = Math.max(1, Math.round((maxDate - minDate) / 86400000));
  const pxPerDayBase = Math.min(6, Math.max(1.4, 2600 / totalDays));

  // Découpage en colonnes mensuelles — chacune se comporte comme une colonne
  // Excel : largeur par défaut proportionnelle au nombre de jours qu'elle
  // couvre, mais ajustable individuellement en glissant sa bordure droite.
  const months = [];
  const cur = new Date(minDate.getFullYear(), minDate.getMonth(), 1);
  while (cur <= maxDate) {
    months.push(new Date(cur));
    cur.setMonth(cur.getMonth() + 1);
  }
  const segments = months.map((m, i) => {
    const start = i === 0 ? minDate : m;
    const end = i === months.length - 1 ? maxDate : months[i + 1];
    const days = Math.max(0.5, (end - start) / 86400000);
    return { start, end, days };
  });
  const defaultWidths = segments.map(s => Math.max(COL_MIN_W, Math.round(s.days * pxPerDayBase)));
  const monthsKey = months.map(m => m.getTime()).join(",");

  // Largeurs des colonnes — état modifiable par l'utilisateur (glisser-déposer
  // des bordures, comme dans Excel). Réinitialisées uniquement si la plage de
  // mois change réellement (nouveau chantier), pour préserver les réglages
  // manuels lors des simples mises à jour de données (ex. avancement).
  const [widths, setWidths] = useState(defaultWidths);
  const prevMonthsKey = useRef(monthsKey);
  useEffect(() => {
    if (prevMonthsKey.current !== monthsKey) {
      prevMonthsKey.current = monthsKey;
      setWidths(defaultWidths);
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [monthsKey]);
  const safeWidths = widths.length === segments.length ? widths : defaultWidths;

  const lefts = [];
  let acc = 0;
  safeWidths.forEach(w => { lefts.push(acc); acc += w; });
  const totalWidth = Math.max(600, acc);

  const offsetPx = (d) => {
    if (!d) return 0;
    let i = segments.findIndex(s => d <= s.end);
    if (i === -1) i = segments.length - 1;
    const seg = segments[i];
    const span = Math.max(1, seg.days) * 86400000;
    const frac = Math.min(1, Math.max(0, (d - seg.start) / span));
    return lefts[i] + frac * safeWidths[i];
  };

  // Glisser-déposer d'une bordure de colonne pour en régler la largeur —
  // double-clic pour revenir à la largeur automatique de cette colonne.
  const [dragCol, setDragCol] = useState(null);
  const [hoverCol, setHoverCol] = useState(null);
  const dragState = useRef(null);

  useEffect(() => {
    const onMove = (e) => {
      if (!dragState.current) return;
      const { i, startX, startWidth } = dragState.current;
      const newWidth = Math.max(COL_MIN_W, Math.round(startWidth + (e.clientX - startX)));
      setWidths(prev => {
        const next = prev.length === segments.length ? [...prev] : [...defaultWidths];
        next[i] = newWidth;
        return next;
      });
    };
    const onUp = () => {
      dragState.current = null;
      setDragCol(null);
      document.body.style.cursor = "";
      document.body.style.userSelect = "";
    };
    window.addEventListener("mousemove", onMove);
    window.addEventListener("mouseup", onUp);
    return () => {
      window.removeEventListener("mousemove", onMove);
      window.removeEventListener("mouseup", onUp);
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [segments.length]);

  const startResize = (i, e) => {
    e.preventDefault();
    e.stopPropagation();
    dragState.current = { i, startX: e.clientX, startWidth: safeWidths[i] };
    setDragCol(i);
    document.body.style.cursor = "col-resize";
    document.body.style.userSelect = "none";
  };
  const resetColumn = (i) => setWidths(prev => {
    const next = prev.length === segments.length ? [...prev] : [...defaultWidths];
    next[i] = defaultWidths[i];
    return next;
  });
  const resetAllColumns = () => setWidths(defaultWidths);
  const espacementModifie = safeWidths.some((w, i) => w !== defaultWidths[i]);

  const aujourdhui = AUJOURDHUI;
  const showToday = aujourdhui >= minDate && aujourdhui <= maxDate;

  return (
    <div>
      {/* Indication — l'espacement de la frise se règle comme dans Excel : on
          glisse la bordure d'une colonne de mois pour l'élargir ou la resserrer. */}
      <div style={{
        display: "flex", alignItems: "center", justifyContent: "space-between", gap: 10, marginBottom: 8,
        padding: "6px 10px", background: "#F8FAFC", border: "1px solid #E2E8F0", borderRadius: 8
      }}>
        <span style={{ fontSize: 10.5, color: "#64748B" }}>
          ↔️ Glissez la bordure d'une colonne de mois, dans la frise ci-dessous, pour ajuster son espacement — double-clic pour la réinitialiser.
        </span>
        {espacementModifie && (
          <button
            onClick={resetAllColumns}
            style={{
              fontSize: 10.5, color: COLORS.lightBlue, background: "none", border: "none",
              cursor: "pointer", fontWeight: 700, padding: 0, whiteSpace: "nowrap"
            }}
          >Réinitialiser l'espacement</button>
        )}
      </div>

      <div style={{ display: "flex", border: "1px solid #E2E8F0", borderRadius: 10 }}>
      {/* Colonne gauche — hiérarchie des tâches */}
      <div style={{ width: LEFT_W, flexShrink: 0, borderRight: "1px solid #E2E8F0" }}>
        <div style={{
          position: "sticky", top: 0, zIndex: 2, height: HEADER_H, background: "#F8FAFC",
          display: "flex", alignItems: "center", borderBottom: "1px solid #E2E8F0", padding: "0 10px", gap: 8
        }}>
          <div style={{ flex: 1, fontSize: 10, fontWeight: 700, color: "#94A3B8", textTransform: "uppercase", letterSpacing: 0.4 }}>Tâche</div>
          <div style={{ width: 62, fontSize: 10, fontWeight: 700, color: "#94A3B8", textTransform: "uppercase" }}>Durée</div>
          <div style={{ width: 54, fontSize: 10, fontWeight: 700, color: "#94A3B8", textTransform: "uppercase" }}>Début</div>
          <div style={{ width: 54, fontSize: 10, fontWeight: 700, color: "#94A3B8", textTransform: "uppercase" }}>Fin</div>
        </div>
        {visibleRows.map((r) => (
          <div key={r._i} onClick={r._aEnfants ? () => toggleLigne(r._i) : undefined} style={{
            height: ROW_H, display: "flex", alignItems: "center", padding: "0 10px", gap: 8,
            background: r.sommaire ? "#F1F5F9" : (r._i % 2 === 0 ? "#fff" : "#FAFBFC"),
            borderBottom: "1px solid #F1F5F9", cursor: r._aEnfants ? "pointer" : "default",
            userSelect: "none"
          }}>
            <div style={{
              flex: 1, paddingLeft: r.niveau * 14, display: "flex", alignItems: "center", gap: 6,
              fontSize: 11.5, fontWeight: r.sommaire ? 800 : 500, color: r.sommaire ? COLORS.navy : "#475569",
              whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis"
            }} title={r.label}>
              {r._aEnfants ? (
                <span style={{
                  display: "inline-flex", alignItems: "center", justifyContent: "center",
                  width: 14, height: 14, fontSize: 9, color: COLORS.amber, flexShrink: 0,
                  transform: repliees.has(r._i) ? "rotate(0deg)" : "rotate(90deg)", transition: "transform 0.15s"
                }}>▶</span>
              ) : (
                <span style={{ display: "inline-block", width: 14, flexShrink: 0 }} />
              )}
              {!r.sommaire && (
                <span title="Couleur de la tâche" style={{
                  display: "inline-block", width: 8, height: 8, borderRadius: 2, flexShrink: 0,
                  background: couleurTache(r.label)
                }} />
              )}
              <span style={{ overflow: "hidden", textOverflow: "ellipsis" }}>
                {r.refDQE && <span title="Tâche liée au DQE" style={{ marginRight: 3 }}>🔗</span>}
                {r.label}
              </span>
            </div>
            <div style={{ width: 62, fontSize: 10.5, color: "#94A3B8" }}>{r.duree || ""}</div>
            <div style={{ width: 54, fontSize: 10.5, color: "#94A3B8" }}>{r.debut ? frDateCourte(r.debut) : ""}</div>
            <div style={{ width: 54, fontSize: 10.5, color: "#94A3B8" }}>{r.fin ? frDateCourte(r.fin) : ""}</div>
          </div>
        ))}
      </div>

      {/* Colonne droite — frise chronologique (colonnes de mois redimensionnables) */}
      <div style={{ flex: 1, overflowX: "auto" }}>
        <div style={{ width: totalWidth, position: "relative" }}>
          <div style={{ position: "sticky", top: 0, zIndex: 2, height: HEADER_H, background: "#F8FAFC", borderBottom: "1px solid #E2E8F0" }}>
            {months.map((m, i) => (
              <div key={i} style={{
                position: "absolute", left: lefts[i], top: 0, height: "100%", width: safeWidths[i],
                boxSizing: "border-box", borderLeft: "1px solid #E2E8F0", paddingLeft: 4, display: "flex",
                alignItems: "center", fontSize: 10, fontWeight: 700, color: "#64748B", whiteSpace: "nowrap", overflow: "hidden"
              }}>
                {m.toLocaleDateString("fr-FR", { month: "short", year: "2-digit" })}
                {/* Poignée de redimensionnement — glisser pour ajuster, double-clic pour réinitialiser */}
                <div
                  onMouseDown={(e) => startResize(i, e)}
                  onDoubleClick={() => resetColumn(i)}
                  onMouseEnter={() => setHoverCol(i)}
                  onMouseLeave={() => setHoverCol(null)}
                  title="Glisser pour ajuster l'espacement · double-clic pour réinitialiser"
                  style={{
                    position: "absolute", right: -3, top: 0, bottom: 0, width: 7, cursor: "col-resize",
                    zIndex: 3, display: "flex", justifyContent: "center"
                  }}
                >
                  <div style={{
                    width: 2, alignSelf: "center", height: (hoverCol === i || dragCol === i) ? "70%" : "50%",
                    background: (hoverCol === i || dragCol === i) ? COLORS.amber : COLORS.lightBlue,
                    opacity: (hoverCol === i || dragCol === i) ? 0.9 : 0.3, borderRadius: 1, transition: "all 0.1s"
                  }} />
                </div>
              </div>
            ))}
          </div>
          <div style={{ position: "relative" }}>
            {showToday && (
              <div style={{ position: "absolute", left: offsetPx(aujourdhui), top: 0, bottom: 0, width: 2, background: COLORS.green, zIndex: 1, opacity: 0.6 }} />
            )}
            {visibleRows.map((r) => {
              const left = offsetPx(r.debut);
              const width = Math.max(3, offsetPx(r.fin) - left);
              return (
                <div key={r._i} onClick={r._aEnfants ? () => toggleLigne(r._i) : undefined}
                  style={{ height: ROW_H, position: "relative", borderBottom: "1px solid #F8FAFC", background: r.sommaire ? "#FBFCFD" : "transparent", cursor: r._aEnfants ? "pointer" : "default" }}>
                  {r.sommaire ? (
                    <div style={{ position: "absolute", left, width, top: ROW_H / 2 - 3, height: 6, background: COLORS.navy, borderRadius: 2 }} />
                  ) : (
                    <>
                      <div title={r.label} style={{
                        position: "absolute", left, width, top: ROW_H / 2 - 7, height: 14, borderRadius: 4,
                        background: couleurTache(r.label) + "26", border: `1.5px solid ${couleurTache(r.label)}`, overflow: "hidden"
                      }}>
                        {typeof r.avancement === "number" && (
                          <div style={{ height: "100%", width: `${r.avancement}%`, background: couleurTache(r.label) }} />
                        )}
                      </div>
                      {typeof r.avancement === "number" && (
                        <div style={{
                          position: "absolute", left: left + width + 6, top: ROW_H / 2 - 7, height: 14,
                          display: "flex", alignItems: "center", fontSize: 10, fontWeight: 700,
                          color: progressColor(r.avancement), whiteSpace: "nowrap"
                        }}>{r.avancement}%</div>
                      )}
                    </>
                  )}
                </div>
              );
            })}
          </div>
        </div>
      </div>
      </div>
    </div>
  );
}

function PlanningPage() {
  const { state, addNotification } = useAppData();
  const [vue, setVue] = useState("liste");
  const [tasks] = useEntity('planning');

  const planningActif = state.seuils.planningActif !== false;
  const joursSeuil = state.seuils.planningJours ?? 5;
  const tachesRetard = planningActif ? tasks.filter(tacheEnRetard) : [];
  const tachesProches = planningActif ? tasks.filter(t => tacheEcheanceProche(t, joursSeuil)) : [];

  // Alerte automatique (notification + bip) au chargement de la page si des
  // tâches sont en retard ou approchent de leur échéance — ne se déclenche
  // qu'une seule fois par ouverture de page pour éviter le spam
  const alerteDejaJouee = useRef(false);
  useEffect(() => {
    if (alerteDejaJouee.current || !planningActif) return;
    alerteDejaJouee.current = true;
    if (tachesRetard.length > 0) {
      addNotification(`📅 ${tachesRetard.length} tâche(s) en retard sur le planning : ${tachesRetard.slice(0, 3).map(t => t.tache).join(", ")}${tachesRetard.length > 3 ? "…" : ""}`, "alerte");
      if (state.seuils.sonActif !== false) playAlertBeep();
    } else if (tachesProches.length > 0) {
      addNotification(`⏳ ${tachesProches.length} tâche(s) du planning arrivent à échéance dans moins de ${joursSeuil} jours`, "alerte");
      if (state.seuils.sonActif !== false) playAlertBeep();
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const [ganttChantier, setGanttChantier] = useState("Projet INJS");
  const chantiersDisponibles = [...new Set(tasks.map(t => t.chantier))];
  const ganttRows = ganttChantier === "Projet INJS"
    ? PLANNING_INJS_GANTT.map(r => ({ ...r, debut: new Date(r.debut), fin: new Date(r.fin) }))
    : tasks.filter(t => t.chantier === ganttChantier).map(t => ({
        niveau: typeof t.niveau === "number" ? t.niveau : 0, sommaire: !!t.sommaire, label: t.tache, duree: null, refDQE: t.refDQE,
        debut: parseDatePlanning(t.debut), fin: parseDatePlanning(t.fin), avancement: t.avancement
      }));

  return (
    <div style={{ padding:"24px 28px" }}>
      <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:20 }}>
        <h1 style={{ margin:0, fontSize:22, fontWeight:800, color:COLORS.navy }}>Planning des travaux</h1>
        <div style={{ display:"flex", gap:8 }}>
          {["liste","gantt"].map(v => (
            <button key={v} onClick={() => setVue(v)} style={{ padding:"9px 16px", borderRadius:8, border:"1px solid", borderColor: vue===v ? COLORS.navy:"#E2E8F0", background: vue===v ? COLORS.navy:"#fff", color: vue===v?"#fff":"#64748B", fontWeight:600, fontSize:12, cursor:"pointer" }}>
              {v==="liste" ? "📋 Liste" : "📊 Gantt"}
            </button>
          ))}
          <button onClick={() => exportPlanningPDF(
              vue === "gantt" ? ganttRows : tasks.map(t => ({ niveau: typeof t.niveau === "number" ? t.niveau : 0, sommaire: !!t.sommaire, label:t.tache, duree:null, debut:t.debut, fin:t.fin, avancement:t.avancement })),
              vue === "gantt" ? `Planning des travaux — ${ganttChantier}` : "Planning des travaux — Liste des tâches"
            )}
            style={{ padding:"9px 16px", background:"#fff", color:COLORS.navy, border:`1px solid ${COLORS.navy}`, borderRadius:8, cursor:"pointer", fontSize:12, fontWeight:700 }}>🖨️ Télécharger PDF</button>
        </div>
      </div>

      {/* Bannière d'alerte planning — retards et échéances proches */}
      {planningActif && (tachesRetard.length > 0 || tachesProches.length > 0) && (
        <div style={{
          display: "flex", alignItems: "center", justifyContent: "space-between", gap: 12,
          background: tachesRetard.length > 0 ? "#FEF2F2" : "#FFF8E8",
          border: `1px solid ${tachesRetard.length > 0 ? COLORS.red : COLORS.amber}`,
          borderRadius: 10, padding: "12px 16px", marginBottom: 16,
        }}>
          <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
            <span style={{ fontSize: 20 }}>{tachesRetard.length > 0 ? "🚨" : "⏳"}</span>
            <div>
              <div style={{ fontSize: 13, fontWeight: 800, color: tachesRetard.length > 0 ? COLORS.red : "#92400E" }}>
                {tachesRetard.length > 0
                  ? `${tachesRetard.length} tâche(s) en retard sur le planning`
                  : `${tachesProches.length} tâche(s) arrivent à échéance dans moins de ${joursSeuil} jours`}
              </div>
              <div style={{ fontSize: 11, color: "#64748B", marginTop: 2 }}>
                {tachesRetard.length > 0 && tachesProches.length > 0 && `+ ${tachesProches.length} tâche(s) à échéance proche. `}
                Une alerte sonore et une notification ont été déclenchées.
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Stats rapides */}
      <div style={{ display:"grid", gridTemplateColumns:"repeat(5,1fr)", gap:12, marginBottom:20 }}>
        {[
          { l:"Total tâches", v: tasks.length, c: COLORS.navy },
          { l:"Terminées (100%)", v: tasks.filter(t=>t.avancement===100).length, c: COLORS.green },
          { l:"En cours", v: tasks.filter(t=>t.avancement>0&&t.avancement<100).length, c: COLORS.amber },
          { l:"Non démarrées", v: tasks.filter(t=>t.avancement===0).length, c: COLORS.red },
          { l:"En retard", v: tachesRetard.length, c: COLORS.red },
        ].map((k,i) => (
          <div key={i} style={{ background:"#fff", borderRadius:10, padding:"14px 18px", boxShadow:"0 2px 12px rgba(0,0,0,0.06)", borderLeft:`4px solid ${k.c}` }}>
            <div style={{ fontSize:22, fontWeight:800, color:k.c }}>{k.v}</div>
            <div style={{ fontSize:11, color:"#64748B", marginTop:2 }}>{k.l}</div>
          </div>
        ))}
      </div>

      {vue === "liste" ? (
        <div style={{ background:"#fff", borderRadius:12, overflow:"hidden", boxShadow:"0 2px 12px rgba(0,0,0,0.06)" }}>
          <div style={{ display:"grid", gridTemplateColumns:"1.8fr 1.3fr 0.7fr 0.7fr 1.3fr 1.3fr 1.1fr", background:"#F8FAFC", padding:"12px 16px", borderBottom:"1px solid #E2E8F0" }}>
            {["Tâche","Chantier","Début","Fin","Responsable","Avancement","Échéance"].map((h,i) => (
              <div key={i} style={{ fontSize:11, fontWeight:700, color:"#94A3B8", textTransform:"uppercase", letterSpacing:0.5 }}>{h}</div>
            ))}
          </div>
          {tasks.map((t, i) => {
            const retard = tacheEnRetard(t);
            const proche = !retard && tacheEcheanceProche(t, joursSeuil);
            const j = joursAvantEcheance(t);
            return (
            <div key={i} style={{ display:"grid", gridTemplateColumns:"1.8fr 1.3fr 0.7fr 0.7fr 1.3fr 1.3fr 1.1fr", padding:"12px 16px", borderBottom:"1px solid #F1F5F9", alignItems:"center", background: retard ? "#FFF5F5" : i%2===0?"#fff":"#FAFBFC" }}>
              <div style={{ fontSize:13, fontWeight:600, color:"#334155" }}>
                {t.refDQE && <span title="Tâche liée au DQE" style={{ marginRight: 5 }}>🔗</span>}
                {t.tache}
              </div>
              <div style={{ fontSize:12, color:"#64748B" }}>{t.chantier}</div>
              <div style={{ fontSize:12, color:"#64748B" }}>{t.debut}</div>
              <div style={{ fontSize:12, color:"#64748B" }}>{t.fin}</div>
              <div style={{ fontSize:12, color:"#64748B" }}>{t.resp}</div>
              <div style={{ display:"flex", alignItems:"center", gap:6 }}>
                <ProgressBar value={t.avancement} height={6} />
                <span style={{ fontSize:11, fontWeight:700, color:progressColor(t.avancement), minWidth:28 }}>{t.avancement}%</span>
              </div>
              <div>
                {retard && <Badge label={`⚠️ Retard ${Math.abs(j)}j`} color={COLORS.red} />}
                {proche && <Badge label={`⏳ J-${j}`} color={COLORS.amber} />}
                {!retard && !proche && t.avancement === 100 && <Badge label="✅ Terminée" color={COLORS.green} />}
                {!retard && !proche && t.avancement < 100 && <Badge label="OK" color={COLORS.lightBlue} />}
              </div>
            </div>
          );})}
          {tasks.length === 0 && (
            <div style={{ padding:"40px", textAlign:"center", color:"#94A3B8", fontSize:13 }}>
              Aucune tâche de planning disponible.
            </div>
          )}
        </div>
      ) : (
        <div style={{ background:"#fff", borderRadius:12, padding:24, boxShadow:"0 2px 12px rgba(0,0,0,0.06)" }}>
          <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:16, flexWrap:"wrap", gap:10 }}>
            <h3 style={{ margin:0, fontSize:14, fontWeight:700, color:COLORS.navy }}>
              Vue Gantt — {ganttChantier}
              {ganttChantier === "Projet INJS" && <span style={{ fontWeight:500, color:"#94A3B8", fontSize:12 }}> · planning détaillé importé</span>}
            </h3>
            <select value={ganttChantier} onChange={e => setGanttChantier(e.target.value)}
              style={{ padding:"7px 12px", borderRadius:8, border:"1px solid #E2E8F0", fontSize:12, fontWeight:600, color:COLORS.navy, background:"#fff" }}>
              {["Projet INJS", ...chantiersDisponibles.filter(c => c !== "Projet INJS")].map(c => (
                <option key={c} value={c}>{c}</option>
              ))}
            </select>
          </div>
          {ganttRows.length > 0 ? (
            <GanttChart key={ganttChantier} rows={ganttRows} />
          ) : (
            <div style={{ padding:40, textAlign:"center", color:"#94A3B8", fontSize:13 }}>Aucune tâche pour ce chantier.</div>
          )}
        </div>
      )}
    </div>
  );
}

function EquipesPage({ params } = {}) {
  const { addNotification, dispatch, signalerHSE } = useAppData();
  const [equipes, setEquipes] = useEntity('equipes');
  const [chantiersOptions] = useEntity('chantiers');
  const [showModal, setShowModal] = useState(false);
  const [selectedEquipe, setSelectedEquipe] = useState(null);
  const [form, setForm] = useState({ nom:"", chantier:"", effectif:"", chef:"", statut:"Actif" });
  const [actionOuverte, setActionOuverte] = useState(null); // "message" | "materiel" | "incident" | null
  const [messageTexte, setMessageTexte] = useState("");
  const [materielForm, setMaterielForm] = useState({ designation: "", quantite: "", urgence: "Normale" });
  const [incidentForm, setIncidentForm] = useState({ gravite: "Mineur", description: "" });

  // Arrivée depuis "Pointer équipes" (Actions rapides d'un chantier) : ouvre la 1ère équipe du chantier.
  useEffect(() => {
    if (!params || !params.chantier) return;
    const idx = equipes.findIndex(e => e.chantier === params.chantier || params.chantier.includes(e.chantier) || (e.chantier || "").includes(params.chantier.split(" ")[0]));
    if (idx !== -1) setSelectedEquipe(idx);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [params]);

  const totalPresents = equipes.reduce((a,e) => a + e.pointage, 0);
  const totalEffectif = equipes.reduce((a,e) => a + e.effectif, 0);

  const pointer = (idx, delta) => {
    setEquipes(es => es.map((e, i) => {
      if (i !== idx) return e;
      const np = Math.max(0, Math.min(e.effectif, e.pointage + delta));
      return { ...e, pointage: np };
    }));
  };

  const membresListe = ["Dosso M.","Coulibaly A.","Bamba K.","Traoré L.","Ouédraogo P.","Koffi E.","Diabaté C.","Sawadogo R.","Gnambé N.","Touré S.","Koné Y.","Diallo B."];

  const envoyerRapportPresence = (e) => {
    exportPresencePDF(e, membresListe);
    addNotification(`📋 Rapport de présence généré pour ${e.nom} (${e.pointage}/${e.effectif} présents).`, "info");
  };
  const envoyerMessage = (e) => {
    if (!messageTexte.trim()) return;
    addNotification(`💬 Message envoyé à ${e.nom} : "${messageTexte.trim()}"`, "info");
    setMessageTexte("");
    setActionOuverte(null);
  };
  const envoyerDemandeMateriel = (e) => {
    if (!materielForm.designation.trim()) return;
    addNotification(`📦 Demande de matériel — ${e.nom} (${e.chantier}) : ${materielForm.designation}${materielForm.quantite ? ` x${materielForm.quantite}` : ""} — urgence ${materielForm.urgence}`, materielForm.urgence === "Urgente" ? "alerte" : "info");
    setMaterielForm({ designation: "", quantite: "", urgence: "Normale" });
    setActionOuverte(null);
  };
  const envoyerSignalementIncident = (e) => {
    if (!incidentForm.description.trim()) return;
    signalerHSE({
      type: "Incident", gravite: incidentForm.gravite, description: incidentForm.description.trim(),
      chantier: e.chantier, statut: "En cours", equipe: e.nom,
      date: new Date().toLocaleDateString("fr-FR", { day: "2-digit", month: "2-digit" }),
    });
    addNotification(`⚠️ Incident signalé pour ${e.nom} (${e.chantier}) — gravité ${incidentForm.gravite}.`, "alerte");
    setIncidentForm({ gravite: "Mineur", description: "" });
    setActionOuverte(null);
  };

  const addEquipe = () => {
    if (!form.nom.trim()) return;
    const effectif = Number(form.effectif) || 0;
    setEquipes(es => [...es, { ...form, id: Date.now(), effectif, pointage: 0 }]);
    dispatch({
      type: "PATCH",
      updater: s => ({
        ...s,
        chantiers: s.chantiers.map(c => c.nom === form.chantier ? { ...c, equipe: c.equipe + effectif } : c),
      }),
    });
    addNotification(`Nouvelle équipe créée : ${form.nom} (${effectif} pers.) — ${form.chantier || "non assignée"}`, "success");
    setForm({ nom:"", chantier:"", effectif:"", chef:"", statut:"Actif" });
    setShowModal(false);
  };

  if (selectedEquipe !== null) {
    const e = equipes[selectedEquipe];
    const membres = membresListe;
    return (
      <div style={{ padding:"24px 28px" }}>
        <button onClick={() => setSelectedEquipe(null)} style={{ background:"none", border:"none", color:COLORS.lightBlue, cursor:"pointer", fontSize:14, fontWeight:600, marginBottom:16 }}>← Retour aux équipes</button>
        <div style={{ display:"grid", gridTemplateColumns:"2fr 1fr", gap:20 }}>
          <div>
            <div style={{ background:"#fff", borderRadius:12, padding:24, boxShadow:"0 2px 12px rgba(0,0,0,0.06)", marginBottom:16 }}>
              <div style={{ display:"flex", justifyContent:"space-between", alignItems:"flex-start", marginBottom:20 }}>
                <div>
                  <h2 style={{ margin:0, fontSize:18, fontWeight:800, color:COLORS.navy }}>{e.nom}</h2>
                  <div style={{ color:"#64748B", fontSize:12, marginTop:4 }}>🏗️ {e.chantier} · Chef : {e.chef}</div>
                </div>
                <Badge label={e.statut} color={COLORS.green} />
              </div>
              <div style={{ display:"grid", gridTemplateColumns:"repeat(3,1fr)", gap:12, marginBottom:16 }}>
                {[["Effectif total", e.effectif, COLORS.navy],["Présents", e.pointage, e.pointage===e.effectif ? COLORS.green : COLORS.amber],["Absents", e.effectif-e.pointage, e.effectif-e.pointage > 0 ? COLORS.red : COLORS.green]].map(([l,v,c],j) => (
                  <div key={j} style={{ background:"#F8FAFC", borderRadius:8, padding:"12px 14px", textAlign:"center" }}>
                    <div style={{ fontSize:24, fontWeight:800, color:c }}>{v}</div>
                    <div style={{ fontSize:11, color:"#94A3B8" }}>{l}</div>
                  </div>
                ))}
              </div>
              <ProgressBar value={(e.pointage/e.effectif)*100} height={10} color={(e.pointage/e.effectif)>=0.9 ? COLORS.green : COLORS.amber} />
              <div style={{ display:"flex", justifyContent:"space-between", marginTop:6, fontSize:11, color:"#94A3B8" }}>
                <span>Présence : {Math.round((e.pointage/e.effectif)*100)}%</span>
                <span>Objectif : 100%</span>
              </div>
            </div>

            <div style={{ background:"#fff", borderRadius:12, padding:20, boxShadow:"0 2px 12px rgba(0,0,0,0.06)" }}>
              <h3 style={{ margin:"0 0 14px", fontSize:14, fontWeight:700, color:COLORS.navy }}>Liste des membres</h3>
              <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:8 }}>
                {membres.slice(0, e.effectif).map((m, j) => (
                  <div key={j} style={{ display:"flex", alignItems:"center", gap:10, padding:"8px 12px", borderRadius:8, background: j < e.pointage ? "#F0FDF4" : "#FFF5F5", border:`1px solid ${j < e.pointage ? "#BBF7D0" : "#FED7D7"}` }}>
                    <div style={{ width:28, height:28, borderRadius:"50%", background: j < e.pointage ? COLORS.green : "#E2E8F0", display:"flex", alignItems:"center", justifyContent:"center", fontSize:11, fontWeight:700, color:"#fff" }}>
                      {m.split(" ").map(n=>n[0]).join("")}
                    </div>
                    <div>
                      <div style={{ fontSize:12, fontWeight:600, color:"#334155" }}>{m}</div>
                      <div style={{ fontSize:10, color: j < e.pointage ? COLORS.green : COLORS.red }}>{j < e.pointage ? "✓ Présent" : "✗ Absent"}</div>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          </div>

          <div style={{ display:"flex", flexDirection:"column", gap:14 }}>
            <div style={{ background:"#fff", borderRadius:12, padding:20, boxShadow:"0 2px 12px rgba(0,0,0,0.06)" }}>
              <h4 style={{ margin:"0 0 14px", fontSize:13, fontWeight:700, color:COLORS.navy }}>Pointage rapide</h4>
              <div style={{ display:"flex", alignItems:"center", justifyContent:"center", gap:16, padding:"16px 0" }}>
                <button onClick={() => pointer(selectedEquipe, -1)} style={{ width:42, height:42, borderRadius:"50%", background:COLORS.red+"15", border:`2px solid ${COLORS.red}`, color:COLORS.red, fontSize:22, cursor:"pointer", fontWeight:700, display:"flex", alignItems:"center", justifyContent:"center" }}>−</button>
                <div style={{ textAlign:"center" }}>
                  <div style={{ fontSize:40, fontWeight:800, color:COLORS.navy }}>{e.pointage}</div>
                  <div style={{ fontSize:11, color:"#94A3B8" }}>sur {e.effectif}</div>
                </div>
                <button onClick={() => pointer(selectedEquipe, +1)} style={{ width:42, height:42, borderRadius:"50%", background:COLORS.green+"15", border:`2px solid ${COLORS.green}`, color:COLORS.green, fontSize:22, cursor:"pointer", fontWeight:700, display:"flex", alignItems:"center", justifyContent:"center" }}>+</button>
              </div>
              <div style={{ textAlign:"center", padding:"8px", background: e.pointage===e.effectif ? "#F0FDF4":"#FFF5F5", borderRadius:8, fontSize:12, fontWeight:700, color: e.pointage===e.effectif ? COLORS.green : COLORS.amber }}>
                {e.pointage === e.effectif ? "✅ Équipe complète" : `⚠️ ${e.effectif - e.pointage} absent(s)`}
              </div>
            </div>

            <div style={{ background: COLORS.navy, borderRadius:12, padding:18, color:"#fff" }}>
              <h4 style={{ margin:"0 0 12px", fontSize:13, fontWeight:700 }}>Actions</h4>
              <div onClick={() => envoyerRapportPresence(e)} style={{ padding:"9px 12px", background:"rgba(255,255,255,0.08)", borderRadius:8, marginBottom:6, cursor:"pointer", fontSize:12, fontWeight:500 }}>📋 Rapport de présence</div>
              <div onClick={() => setActionOuverte("message")} style={{ padding:"9px 12px", background:"rgba(255,255,255,0.08)", borderRadius:8, marginBottom:6, cursor:"pointer", fontSize:12, fontWeight:500 }}>💬 Message à l'équipe</div>
              <div onClick={() => setActionOuverte("materiel")} style={{ padding:"9px 12px", background:"rgba(255,255,255,0.08)", borderRadius:8, marginBottom:6, cursor:"pointer", fontSize:12, fontWeight:500 }}>📦 Demande de matériel</div>
              <div onClick={() => setActionOuverte("incident")} style={{ padding:"9px 12px", background:"rgba(255,255,255,0.08)", borderRadius:8, marginBottom:6, cursor:"pointer", fontSize:12, fontWeight:500 }}>⚠️ Signaler incident</div>
            </div>
          </div>
        </div>

        {actionOuverte && (
          <div style={{ position:"fixed", inset:0, background:"rgba(15,45,74,0.5)", zIndex:1000, display:"flex", alignItems:"center", justifyContent:"center" }}
            onClick={ev => ev.target === ev.currentTarget && setActionOuverte(null)}>
            <div style={{ background:"#fff", borderRadius:14, padding:26, width:440, boxShadow:"0 20px 60px rgba(0,0,0,0.2)" }}>
              {actionOuverte === "message" && (
                <>
                  <div style={{ fontSize:16, fontWeight:800, color:COLORS.navy, marginBottom:14 }}>💬 Message à {e.nom}</div>
                  <textarea value={messageTexte} onChange={ev => setMessageTexte(ev.target.value)} rows={4} placeholder="Votre message pour l'équipe…"
                    style={{ width:"100%", padding:"9px 12px", border:"1px solid #E2E8F0", borderRadius:8, fontSize:13, fontFamily:"inherit", boxSizing:"border-box", marginBottom:16 }} />
                  <div style={{ display:"flex", gap:10 }}>
                    <button onClick={() => setActionOuverte(null)} style={{ flex:1, padding:"10px", border:"1px solid #E2E8F0", borderRadius:8, background:"#fff", cursor:"pointer", fontWeight:600, color:"#64748B" }}>Annuler</button>
                    <button onClick={() => envoyerMessage(e)} style={{ flex:1, padding:"10px", background:COLORS.amber, border:"none", borderRadius:8, color:"#fff", fontWeight:700, cursor:"pointer" }}>Envoyer</button>
                  </div>
                </>
              )}
              {actionOuverte === "materiel" && (
                <>
                  <div style={{ fontSize:16, fontWeight:800, color:COLORS.navy, marginBottom:14 }}>📦 Demande de matériel — {e.nom}</div>
                  <div style={{ marginBottom:12 }}>
                    <label style={{ fontSize:12, fontWeight:600, color:"#475569", display:"block", marginBottom:4 }}>Désignation</label>
                    <input type="text" value={materielForm.designation} onChange={ev => setMaterielForm(f => ({ ...f, designation: ev.target.value }))}
                      placeholder="Ex. Ciment, brouettes, EPI…"
                      style={{ width:"100%", padding:"9px 12px", border:"1px solid #E2E8F0", borderRadius:8, fontSize:13, boxSizing:"border-box" }} />
                  </div>
                  <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:12, marginBottom:16 }}>
                    <div>
                      <label style={{ fontSize:12, fontWeight:600, color:"#475569", display:"block", marginBottom:4 }}>Quantité</label>
                      <input type="text" value={materielForm.quantite} onChange={ev => setMaterielForm(f => ({ ...f, quantite: ev.target.value }))}
                        style={{ width:"100%", padding:"9px 12px", border:"1px solid #E2E8F0", borderRadius:8, fontSize:13, boxSizing:"border-box" }} />
                    </div>
                    <div>
                      <label style={{ fontSize:12, fontWeight:600, color:"#475569", display:"block", marginBottom:4 }}>Urgence</label>
                      <select value={materielForm.urgence} onChange={ev => setMaterielForm(f => ({ ...f, urgence: ev.target.value }))}
                        style={{ width:"100%", padding:"9px 12px", border:"1px solid #E2E8F0", borderRadius:8, fontSize:13, background:"#fff" }}>
                        {["Normale", "Urgente"].map(u => <option key={u}>{u}</option>)}
                      </select>
                    </div>
                  </div>
                  <div style={{ display:"flex", gap:10 }}>
                    <button onClick={() => setActionOuverte(null)} style={{ flex:1, padding:"10px", border:"1px solid #E2E8F0", borderRadius:8, background:"#fff", cursor:"pointer", fontWeight:600, color:"#64748B" }}>Annuler</button>
                    <button onClick={() => envoyerDemandeMateriel(e)} style={{ flex:1, padding:"10px", background:COLORS.amber, border:"none", borderRadius:8, color:"#fff", fontWeight:700, cursor:"pointer" }}>Envoyer la demande</button>
                  </div>
                </>
              )}
              {actionOuverte === "incident" && (
                <>
                  <div style={{ fontSize:16, fontWeight:800, color:COLORS.navy, marginBottom:14 }}>⚠️ Signaler un incident — {e.nom}</div>
                  <div style={{ marginBottom:12 }}>
                    <label style={{ fontSize:12, fontWeight:600, color:"#475569", display:"block", marginBottom:4 }}>Gravité</label>
                    <select value={incidentForm.gravite} onChange={ev => setIncidentForm(f => ({ ...f, gravite: ev.target.value }))}
                      style={{ width:"100%", padding:"9px 12px", border:"1px solid #E2E8F0", borderRadius:8, fontSize:13, background:"#fff" }}>
                      {["Faible", "Mineur", "Modéré", "Élevé"].map(g => <option key={g}>{g}</option>)}
                    </select>
                  </div>
                  <div style={{ marginBottom:16 }}>
                    <label style={{ fontSize:12, fontWeight:600, color:"#475569", display:"block", marginBottom:4 }}>Description</label>
                    <textarea value={incidentForm.description} onChange={ev => setIncidentForm(f => ({ ...f, description: ev.target.value }))} rows={3}
                      style={{ width:"100%", padding:"9px 12px", border:"1px solid #E2E8F0", borderRadius:8, fontSize:13, fontFamily:"inherit", boxSizing:"border-box" }} />
                  </div>
                  <div style={{ background:"#F8FAFC", borderRadius:8, padding:"8px 12px", fontSize:11, color:"#64748B", marginBottom:16 }}>
                    Sera aussi enregistré dans le module Qualité & Sécurité (HSE), chantier « {e.chantier} ».
                  </div>
                  <div style={{ display:"flex", gap:10 }}>
                    <button onClick={() => setActionOuverte(null)} style={{ flex:1, padding:"10px", border:"1px solid #E2E8F0", borderRadius:8, background:"#fff", cursor:"pointer", fontWeight:600, color:"#64748B" }}>Annuler</button>
                    <button onClick={() => envoyerSignalementIncident(e)} style={{ flex:1, padding:"10px", background:COLORS.red, border:"none", borderRadius:8, color:"#fff", fontWeight:700, cursor:"pointer" }}>Signaler</button>
                  </div>
                </>
              )}
            </div>
          </div>
        )}
      </div>
    );
  }

  return (
    <div style={{ padding:"24px 28px" }}>
      <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:20 }}>
        <h1 style={{ margin:0, fontSize:22, fontWeight:800, color:COLORS.navy }}>Gestion des équipes</h1>
        <button onClick={() => setShowModal(true)} style={{ background:COLORS.amber, color:"#fff", border:"none", borderRadius:8, padding:"10px 20px", fontWeight:700, cursor:"pointer", fontSize:13 }}>+ Nouvelle équipe</button>
      </div>

      <div style={{ display:"grid", gridTemplateColumns:"repeat(3,1fr)", gap:14, marginBottom:20 }}>
        {[
          { label:"Effectif total actif", value: totalEffectif, icon:"👷", color:COLORS.navy },
          { label:"Présents aujourd'hui", value: totalPresents, icon:"✅", color:COLORS.green },
          { label:"Taux de présence", value: totalEffectif ? Math.round((totalPresents/totalEffectif)*100)+"%":"—", icon:"📊", color:(totalPresents/totalEffectif)>=0.9?COLORS.green:COLORS.amber },
        ].map((k,i) => (
          <div key={i} style={{ background:"#fff", borderRadius:12, padding:18, boxShadow:"0 2px 12px rgba(0,0,0,0.06)", display:"flex", gap:14, alignItems:"center" }}>
            <span style={{ fontSize:30 }}>{k.icon}</span>
            <div>
              <div style={{ fontSize:22, fontWeight:800, color:k.color }}>{k.value}</div>
              <div style={{ fontSize:12, color:"#64748B" }}>{k.label}</div>
            </div>
          </div>
        ))}
      </div>

      <div style={{ display:"grid", gridTemplateColumns:"repeat(2,1fr)", gap:14 }}>
        {equipes.map((e, i) => (
          <div key={i} onClick={() => setSelectedEquipe(i)} style={{ background:"#fff", borderRadius:12, padding:20, boxShadow:"0 2px 12px rgba(0,0,0,0.06)", cursor:"pointer", border:"1px solid transparent", transition:"all 0.2s" }}
            onMouseEnter={ev => ev.currentTarget.style.borderColor = COLORS.amber}
            onMouseLeave={ev => ev.currentTarget.style.borderColor = "transparent"}>
            <div style={{ display:"flex", justifyContent:"space-between", alignItems:"flex-start", marginBottom:12 }}>
              <div>
                <div style={{ fontSize:14, fontWeight:700, color:COLORS.navy }}>{e.nom}</div>
                <div style={{ fontSize:11, color:"#94A3B8", marginTop:2 }}>{e.chantier}</div>
              </div>
              <Badge label={e.statut} color={COLORS.green} />
            </div>
            <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr 1fr", gap:8, marginBottom:10 }}>
              {[["Chef", e.chef.split(" ")[0]],["Effectif", e.effectif],["Présents", `${e.pointage}/${e.effectif}`]].map(([l,v],j) => (
                <div key={j} style={{ background:"#F8FAFC", borderRadius:8, padding:"8px 10px" }}>
                  <div style={{ fontSize:10, color:"#94A3B8" }}>{l}</div>
                  <div style={{ fontSize:13, fontWeight:700, color: l==="Présents" && e.pointage<e.effectif ? COLORS.amber : COLORS.navy }}>{v}</div>
                </div>
              ))}
            </div>
            <ProgressBar value={(e.pointage/e.effectif)*100} color={(e.pointage/e.effectif)>=0.9?COLORS.green:COLORS.amber} height={6} />
            <div style={{ fontSize:10, color:"#94A3B8", marginTop:4, display:"flex", justifyContent:"space-between" }}>
              <span>Présence : {Math.round((e.pointage/e.effectif)*100)}%</span>
              <span style={{ color:COLORS.lightBlue, fontWeight:600 }}>Voir détail →</span>
            </div>
          </div>
        ))}
      </div>

      {/* Add équipe modal */}
      {showModal && (
        <div style={{ position:"fixed", inset:0, background:"rgba(15,45,74,0.5)", zIndex:1000, display:"flex", alignItems:"center", justifyContent:"center", backdropFilter:"blur(3px)" }}
          onClick={e => e.target===e.currentTarget && setShowModal(false)}>
          <div style={{ background:"#fff", borderRadius:16, width:440, padding:28, boxShadow:"0 24px 80px rgba(0,0,0,0.2)" }}>
            <div style={{ display:"flex", justifyContent:"space-between", marginBottom:18 }}>
              <h3 style={{ margin:0, fontSize:16, fontWeight:800, color:COLORS.navy }}>Nouvelle équipe</h3>
              <button onClick={() => setShowModal(false)} style={{ background:"none", border:"none", fontSize:18, cursor:"pointer", color:"#64748B" }}>✕</button>
            </div>
            {[["Nom de l'équipe","nom"],["Chantier","chantier"],["Chef d'équipe","chef"],["Effectif prévu","effectif"]].map(([label, key]) => (
              <div key={key} style={{ marginBottom:12 }}>
                <label style={{ fontSize:12, fontWeight:600, color:"#475569", display:"block", marginBottom:4 }}>{label}</label>
                <input value={form[key]} onChange={e => setForm(f=>({...f,[key]:e.target.value}))}
                  type={key==="effectif"?"number":"text"}
                  style={{ width:"100%", padding:"9px 12px", border:"1px solid #E2E8F0", borderRadius:8, fontSize:13, outline:"none", boxSizing:"border-box" }}
                  onFocus={e=>e.target.style.borderColor=COLORS.amber}
                  onBlur={e=>e.target.style.borderColor="#E2E8F0"} />
              </div>
            ))}
            <div style={{ display:"flex", justifyContent:"flex-end", gap:10, marginTop:6 }}>
              <button onClick={() => setShowModal(false)} style={{ padding:"9px 18px", border:"1px solid #E2E8F0", borderRadius:8, background:"#fff", cursor:"pointer", fontSize:13, color:"#64748B", fontWeight:600 }}>Annuler</button>
              <button onClick={addEquipe} style={{ padding:"9px 22px", background:COLORS.amber, border:"none", borderRadius:8, color:"#fff", fontWeight:700, fontSize:13, cursor:"pointer" }}>Créer l'équipe</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

// ─── STOCKS PAGE ─────────────────────────────────────────────────────────

const MATERIAUX_SUGGESTIONS = [
  "Ciment Portland CEM II/B","Sable de rivière","Gravier 20/40","Fer à béton Ø8","Fer à béton Ø10","Fer à béton Ø12","Fer à béton Ø16",
  "Treillis soudé","Bloc de ciment 20×40","Parpaing 15×20×40","Brique de terre cuite","Carrelage 60×60","Carrelage 30×30","Carrelage mural",
  "Peinture intérieure","Peinture façade","Peinture antirouille","Plâtre projeté","Colle à carrelage","Enduit de façade",
  "Bois coffrage","Contreplaqué 18mm","Tube PVC Ø110","Tube PVC Ø75","Câble électrique 2.5mm²","Câble électrique 4mm²",
  "Mortier de jointoiement","Ciment blanc","Chaux hydraulique","Isolant laine de roche","Membrane d'étanchéité",
];
const MATERIELS_SUGGESTIONS = [
  "Marteau de maçon 500g","Pioche","Pelle ronde","Pelle plate","Brouette acier 80L","Binette","Truelle de maçon",
  "Niveau à bulle 1.2m","Fil à plomb","Règle de maçon 2m","Taloche aluminium","Langue de chat",
  "Perceuse électrique 850W","Meuleuse angulaire 125mm","Meuleuse angulaire 230mm","Poste à souder 180A",
  "Vibreur à béton 2m","Coupe-fer Ø12","Coupe-fer Ø16","Marteau piqueur","Tronçonneuse béton",
  "Casque de chantier","Gilet haute visibilité","Bottes de sécurité","Gants de maçon","Lunettes de protection",
  "Escabeau 6 marches","Échafaudage tube","Chaîne de sécurité","Décamètre ruban 50m",
];

const CAT_ICON = { materiau: "🧱", materiel: "🔨" };
const CAT_LABEL = { materiau: "Matériaux", materiel: "Matériels" };
const CAT_DESC = {
  materiau: "Sable, ciment, fer, carreaux, peinture, bois, tubes…",
  materiel: "Marteau, pioche, brouette, perceuse, EPI, échafaudage…",
};

function StocksPage({ params } = {}) {
  const { state, mouvementStock, addNotification, updateSeuilStock, repliChantier, transfertEntrepot,
          updateEtatStock, transfertStockChantier, approvisionnerCaisse, depenseCaisse, retourCaisseCompta, publierJournal } = useAppData();
  const roleId = state.user?.roleId;
  const peutCaisse = roleId === "commis" || roleId === "compta" || roleId === "admin"; // Caisse de chantier strictement réservée au Commis, à la Comptabilité (et à l'Administrateur, accès total)
  const [stocks, setStocks] = useEntity('stocks');
  const [chantiersOptions] = useEntity('chantiers');
  const [commis] = useEntity('commis');
  const [replis] = useEntity('replis');
  const [caisses] = useEntity('caisses');
  const [journal] = useEntity('journalChantier');
  const [transfertsChantier] = useEntity('transfertsChantier');

  const [onglet, setOnglet] = useState("materiau");
  const [sousOnglet, setSousOnglet] = useState(roleId === "compta" ? "caisse" : "stocks"); // stocks | caisse | journal | transferts
  const [showModal, setShowModal] = useState(false);
  const [showAddModal, setShowAddModal] = useState(false);
  const [showRepliModal, setShowRepliModal] = useState(false);
  const [showCommandeModal, setShowCommandeModal] = useState(false);
  const [showTransfertModal, setShowTransfertModal] = useState(false);
  const [showJournalModal, setShowJournalModal] = useState(false);
  const [showCaisseModal, setShowCaisseModal] = useState(false);
  const [search, setSearch] = useState("");
  const [filterStatut, setFilterStatut] = useState("Tous");
  const [filterEtat, setFilterEtat] = useState("Tous");
  const [mvt, setMvt] = useState({ produit:"", type:"Entrée", quantite:"", chantier:"", note:"" });
  const [newProd, setNewProd] = useState({ produit:"", categorie:"materiau", unite:"", stock:"", seuil:"", chantier:"" });
  const [suggestion, setSuggestion] = useState("");
  const [toast, setToast] = useState(null);
  const [selectedCaisse, setSelectedCaisse] = useState(null);

  const [repliForm, setRepliForm] = useState({ date:new Date().toLocaleDateString("fr-FR"), chantier:"", commis:"", retourCaisse:"", articles:[{produit:"",quantite:"",unite:"",etat:"Bon"}], note:"" });
  const [cmdForm, setCmdForm] = useState({ produit:"", quantiteRequise:"", chantier:"" });
  const [transfertForm, setTransfertForm] = useState({ produit:"", quantite:"", chantierSrc:"", chantierDest:"", commis:"", note:"" });

  // Journal — publication
  const [pubForm, setPubForm] = useState({ chantier:"", auteur:"", role:"Commis", type:"Stock", observation:"", photos:[] });

  // Caisse — dépense / approvisionnement / retour
  const [caisseAction, setCaisseAction] = useState("depense"); // depense | appro | retour
  const [caisseForm, setCaisseForm] = useState({ chantier:"", montant:"", libelle:"", categorie:"Matériaux", date:new Date().toLocaleDateString("fr-FR") });
  const CATS_CAISSE = ["Matériaux","Carburant","Transport","Fluides","Maintenance","Loyer","Salaires","Divers","Retour caisse"];

  // Réagit aux "Actions rapides" venues d'un chantier : ouvre le bon onglet / modal, pré-rempli.
  useEffect(() => {
    if (!params) return;
    if (params.sousOnglet) setSousOnglet(params.sousOnglet === "caisse" && !peutCaisse ? "stocks" : params.sousOnglet);
    if (params.openModal === "journal") {
      setPubForm(f => ({ ...f, chantier: params.chantier || f.chantier, type: params.type || f.type }));
      setShowJournalModal(true);
    } else if (params.openModal === "caisse" && peutCaisse) {
      setCaisseForm(f => ({ ...f, chantier: params.chantier || f.chantier }));
      setCaisseAction(params.caisseAction || "depense");
      setShowCaisseModal(true);
    } else if (params.openModal === "mouvement") {
      setMvt(m => ({ ...m, chantier: params.chantier || m.chantier, type: params.mvtType || m.type }));
      setShowModal(true);
    } else if (params.openModal === "transfert") {
      setTransfertForm(f => ({ ...f, chantierSrc: params.chantier || f.chantierSrc }));
      setShowTransfertModal(true);
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [params]);

  const showToast = (msg, color=COLORS.green) => { setToast({msg,color}); setTimeout(()=>setToast(null),3000); };

  const materiaux  = stocks.filter(s => (s.categorie||"materiau") === "materiau");
  const materiels  = stocks.filter(s => (s.categorie||"materiau") === "materiel");
  const current    = onglet === "materiau" ? materiaux : materiels;
  const filtered   = current.filter(s =>
    (filterStatut==="Tous" || s.statut===filterStatut) &&
    (filterEtat==="Tous" || (s.etat||"Bon")===filterEtat) &&
    s.produit.toLowerCase().includes(search.toLowerCase())
  );

  const totalEntrepot     = stocks.reduce((s, p) => s + (p.stockEntrepot || 0), 0);
  const produitsEntrepot  = stocks.filter(p => (p.stockEntrepot || 0) > 0).length;
  const alertesMateriau   = materiaux.filter(s=>s.statut==="Alerte").length;
  const alertesMateriel   = materiels.filter(s=>s.statut==="Alerte").length;
  const alertesTotal      = alertesMateriau + alertesMateriel;
  const mauvaisEtat       = stocks.filter(s=>(s.etat||"Bon")==="Mauvais").length;
  const suggestions       = newProd.categorie === "materiau" ? MATERIAUX_SUGGESTIONS : MATERIELS_SUGGESTIONS;

  const cmdProduit  = cmdForm.produit ? stocks.find(s => s.produit === cmdForm.produit) : null;
  const cmdEntrepot = cmdProduit ? (cmdProduit.stockEntrepot || 0) : 0;
  const cmdRequise  = Number(cmdForm.quantiteRequise) || 0;
  const cmdNet      = Math.max(0, cmdRequise - cmdEntrepot);
  const cmdEconomie = Math.min(cmdEntrepot, cmdRequise);

  const commisChantierRepli = repliForm.chantier
    ? commis.filter(c => c.chantiers.some(ch => ch.toLowerCase().includes(repliForm.chantier.split(" ")[0].toLowerCase())))
    : commis;

  const ETAT_COLOR = { "Bon":"#16A34A", "Moyen":"#D97706", "Mauvais":"#DC2626" };
  const ETAT_BG    = { "Bon":"#F0FDF4", "Moyen":"#FFF8E8", "Mauvais":"#FFF5F5" };
  const TYPE_ICON  = { "Travaux":"🏗️", "Stock":"📦", "Logistique":"🚜", "Incident":"⚠️" };
  const TYPE_ROLE_COLOR = { "Conducteur de travaux":"#4F46E5", "Commis":"#0891B2" };

  const appliquerMvt = () => {
    if (!mvt.produit || !mvt.quantite) return;
    const q = Number(mvt.quantite);
    const produitAvant = stocks.find(s => s.produit === mvt.produit);
    if (produitAvant) mouvementStock({ ...mvt, quantite: q }, produitAvant);
    showToast(`Mouvement enregistré : ${mvt.type} ${q} × ${mvt.produit}`);
    setMvt({ produit:"", type:"Entrée", quantite:"", chantier:"", note:"" });
    setShowModal(false);
  };

  const ajouterProduit = () => {
    const nom = newProd.produit.trim() || suggestion.trim();
    if (!nom) return;
    const s = Number(newProd.stock)||0, seuil = Number(newProd.seuil)||0;
    setStocks(ss => [...ss, { ...newProd, produit:nom, stock:s, seuil, stockEntrepot:0, mouvement:"+0", statut:s<seuil?"Alerte":"OK", etat:"Bon" }]);
    showToast(`"${nom}" ajouté`);
    setNewProd({ produit:"", categorie:onglet, unite:"", stock:"", seuil:"", chantier:"" });
    setSuggestion(""); setShowAddModal(false);
  };

  const soumettrRepli = () => {
    const arts = repliForm.articles.filter(a => a.produit && Number(a.quantite) > 0);
    if (!repliForm.chantier || !repliForm.commis || arts.length === 0) return;
    repliChantier({ date:repliForm.date, chantier:repliForm.chantier, commis:repliForm.commis, retourCaisse:Number(repliForm.retourCaisse)||0, articles:arts.map(a=>({...a,quantite:Number(a.quantite)})), note:repliForm.note });
    showToast(`Repli "${repliForm.chantier}" enregistré`);
    setRepliForm({ date:new Date().toLocaleDateString("fr-FR"), chantier:"", commis:"", retourCaisse:"", articles:[{produit:"",quantite:"",unite:"",etat:"Bon"}], note:"" });
    setShowRepliModal(false);
  };

  const appliquerTransfert = () => {
    if (!cmdForm.produit || !cmdNet) return;
    transfertEntrepot(cmdForm.produit, cmdEconomie, cmdForm.chantier || "chantier");
    showToast(`Transfert entrepôt → ${cmdForm.chantier} : ${cmdEconomie} ${cmdProduit?.unite||""}`);
    setCmdForm({ produit:"", quantiteRequise:"", chantier:"" }); setShowCommandeModal(false);
  };

  const soumettrTransfert = () => {
    const { produit, quantite, chantierSrc, chantierDest } = transfertForm;
    if (!produit || !quantite || !chantierSrc || !chantierDest || chantierSrc===chantierDest) return;
    transfertStockChantier({ ...transfertForm, quantite:Number(quantite) });
    showToast(`Transfert effectué : ${quantite} × "${produit}" → ${chantierDest}`);
    setTransfertForm({ produit:"", quantite:"", chantierSrc:"", chantierDest:"", commis:"", note:"" }); setShowTransfertModal(false);
  };

  const soumettrPublication = () => {
    if (!pubForm.chantier || !pubForm.auteur || (!pubForm.observation && pubForm.photos.length===0)) return;
    publierJournal(pubForm);
    showToast("Publication ajoutée au journal du chantier");
    setPubForm({ chantier:"", auteur:"", role:"Commis", type:"Stock", observation:"", photos:[] }); setShowJournalModal(false);
  };

  const soumettreActionCaisse = () => {
    const { chantier, montant, libelle, categorie, date } = caisseForm;
    if (!chantier || !montant) return;
    const m = Number(montant);
    if (caisseAction==="appro") approvisionnerCaisse(chantier, m, libelle);
    else if (caisseAction==="depense") depenseCaisse(chantier, { montant:m, libelle, categorie, date });
    else retourCaisseCompta(chantier, m, libelle);
    showToast(`${caisseAction==="appro"?"Approvisionnement":caisseAction==="depense"?"Dépense":"Retour"} caisse enregistré`);
    setCaisseForm({ chantier:"", montant:"", libelle:"", categorie:"Matériaux", date:new Date().toLocaleDateString("fr-FR") }); setShowCaisseModal(false);
  };

  const handlePhotoUpload = (e) => {
    const files = Array.from(e.target.files);
    files.forEach(file => {
      const reader = new FileReader();
      reader.onload = ev => setPubForm(f => ({ ...f, photos:[...f.photos, { name:file.name, data:ev.target.result }] }));
      reader.readAsDataURL(file);
    });
  };



  return (
    <div style={{ padding:"24px 28px" }}>
      {toast && <div style={{ position:"fixed", top:24, right:24, background:toast.color, color:"#fff", padding:"12px 20px", borderRadius:10, fontSize:13, fontWeight:700, zIndex:2000, boxShadow:"0 8px 24px rgba(0,0,0,0.15)" }}>✅ {toast.msg}</div>}

      {/* Header */}
      <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:16 }}>
        <div>
          <h1 style={{ margin:0, fontSize:22, fontWeight:800, color:COLORS.navy }}>📦 Stocks & Chantier</h1>
          <p style={{ margin:"4px 0 0", fontSize:12, color:"#94A3B8" }}>Matériaux · Matériels · Caisse · Journal · Transferts inter-chantiers</p>
        </div>
        <div style={{ display:"flex", gap:8, flexWrap:"wrap" }}>
          <button onClick={()=>setShowJournalModal(true)} style={{ padding:"9px 14px", border:`2px solid #6366F1`, borderRadius:8, background:"#EEF2FF", cursor:"pointer", fontSize:12, fontWeight:700, color:"#6366F1" }}>📸 Publier</button>
          <button onClick={()=>setShowCaisseModal(true)} style={{ padding:"9px 14px", border:`2px solid ${COLORS.green}`, borderRadius:8, background:"#F0FDF4", cursor:"pointer", fontSize:12, fontWeight:700, color:COLORS.green }}>💰 Caisse</button>
          <button onClick={()=>setShowTransfertModal(true)} style={{ padding:"9px 14px", border:`2px solid ${COLORS.lightBlue}`, borderRadius:8, background:"#F0F9FF", cursor:"pointer", fontSize:12, fontWeight:700, color:COLORS.lightBlue }}>🔄 Transfert</button>
          <button onClick={()=>setShowCommandeModal(true)} style={{ padding:"9px 14px", border:`2px solid ${COLORS.green}`, borderRadius:8, background:"#F0FDF4", cursor:"pointer", fontSize:12, fontWeight:700, color:COLORS.green }}>🏭 Commande</button>
          <button onClick={()=>setShowRepliModal(true)} style={{ padding:"9px 14px", border:`2px solid ${COLORS.amber}`, borderRadius:8, background:"#FFFBEB", cursor:"pointer", fontSize:12, fontWeight:700, color:COLORS.amber }}>📦 Repli</button>
          <button onClick={()=>setShowModal(true)} style={{ background:COLORS.navy, color:"#fff", border:"none", borderRadius:8, padding:"9px 14px", fontWeight:700, cursor:"pointer", fontSize:12 }}>⇅ Mouvement</button>
        </div>
      </div>

      {/* KPIs globaux */}
      <div style={{ display:"grid", gridTemplateColumns:"repeat(7,1fr)", gap:10, marginBottom:16 }}>
        {[
          { l:"Total références",    v:stocks.length,        c:COLORS.navy      },
          { l:"🧱 Matériaux",        v:materiaux.length,     c:"#6366F1"        },
          { l:"🔨 Matériels",        v:materiels.length,     c:COLORS.lightBlue },
          { l:"🏭 Entrepôt central", v:produitsEntrepot,     c:COLORS.green     },
          { l:"Alertes stock",       v:alertesTotal,          c:COLORS.red       },
          { l:"État mauvais",        v:mauvaisEtat,           c:"#DC2626"        },
          { l:"Replis",              v:replis.length,         c:COLORS.amber     },
        ].map((k,i)=>(
          <div key={i} style={{ background:"#fff", borderRadius:10, padding:"10px 14px", boxShadow:"0 2px 12px rgba(0,0,0,0.06)", borderLeft:`4px solid ${k.c}` }}>
            <div style={{ fontSize:18, fontWeight:800, color:k.c }}>{k.v}</div>
            <div style={{ fontSize:10, color:"#64748B", marginTop:1 }}>{k.l}</div>
          </div>
        ))}
      </div>

      {/* Entrepôt central bandeau */}
      {produitsEntrepot > 0 && (
        <div style={{ display:"flex", alignItems:"center", gap:12, background:"linear-gradient(135deg,#F0FDF4,#ECFDF5)", border:`1px solid ${COLORS.green}40`, borderRadius:12, padding:"10px 16px", marginBottom:14 }}>
          <span style={{ fontSize:20 }}>🏭</span>
          <div style={{ flex:1, fontSize:11, color:"#64748B" }}><strong style={{ color:COLORS.green }}>{produitsEntrepot} produit(s)</strong> disponibles en entrepôt — à réutiliser en priorité.</div>
          <button onClick={()=>setShowCommandeModal(true)} style={{ padding:"7px 12px", background:COLORS.green, border:"none", borderRadius:8, color:"#fff", fontWeight:700, fontSize:11, cursor:"pointer" }}>Optimiser →</button>
        </div>
      )}

      {/* Sous-navigation */}
      <div style={{ display:"flex", gap:0, background:"#fff", borderRadius:10, boxShadow:"0 2px 12px rgba(0,0,0,0.06)", marginBottom:16, overflow:"hidden" }}>
        {(roleId === "compta"
          ? [["caisse","💰 Caisse"]]
          : [["stocks","📦 Stocks"],["caisse","💰 Caisse"],["journal","📸 Journal"],["transferts","🔄 Transferts"]].filter(([k]) => k !== "caisse" || peutCaisse)
        ).map(([k,lbl])=>(
          <button key={k} onClick={()=>setSousOnglet(k)} style={{ flex:1, padding:"12px", border:"none", borderBottom:`3px solid ${sousOnglet===k?COLORS.amber:"transparent"}`, background:sousOnglet===k?"#FFFBEB":"#fff", cursor:"pointer", fontSize:12, fontWeight:700, color:sousOnglet===k?COLORS.navy:"#94A3B8" }}>{lbl}</button>
        ))}
      </div>

      {/* ══════ ONGLET STOCKS ══════ */}
      {sousOnglet==="stocks" && <>
        <div style={{ display:"flex", gap:0, background:"#fff", borderRadius:10, boxShadow:"0 2px 12px rgba(0,0,0,0.06)", marginBottom:14, overflow:"hidden" }}>
          {[["materiau","🧱 Matériaux"],["materiel","🔨 Matériels"]].map(([val,lbl])=>(
            <button key={val} onClick={()=>{setOnglet(val);setSearch("");setFilterStatut("Tous");setFilterEtat("Tous");}} style={{ flex:1, padding:"12px 18px", border:"none", borderBottom:`3px solid ${onglet===val?COLORS.amber:"transparent"}`, background:onglet===val?"#FFFBEB":"#fff", cursor:"pointer", fontWeight:700, fontSize:13, color:onglet===val?COLORS.navy:"#94A3B8", textAlign:"left" }}>{lbl}</button>
          ))}
          <button onClick={()=>{setNewProd({produit:"",categorie:onglet,unite:"",stock:"",seuil:"",chantier:""});setSuggestion("");setShowAddModal(true);}} style={{ padding:"10px 16px", border:"none", background:"#F8FAFC", cursor:"pointer", fontSize:12, fontWeight:700, color:COLORS.lightBlue }}>+ Ajouter</button>
        </div>

        <div style={{ display:"flex", gap:8, marginBottom:12, alignItems:"center" }}>
          <input value={search} onChange={e=>setSearch(e.target.value)} placeholder={`Rechercher…`} style={{ flex:1, padding:"9px 14px", border:"1px solid #E2E8F0", borderRadius:8, fontSize:13, outline:"none" }} />
          {["Tous","OK","Alerte"].map(s=>(
            <button key={s} onClick={()=>setFilterStatut(s)} style={{ padding:"7px 12px", borderRadius:8, border:"1px solid", borderColor:filterStatut===s?COLORS.navy:"#E2E8F0", background:filterStatut===s?COLORS.navy:"#fff", color:filterStatut===s?"#fff":"#64748B", fontWeight:600, fontSize:11, cursor:"pointer" }}>{s}</button>
          ))}
          {["Tous","Bon","Moyen","Mauvais"].map(e=>(
            <button key={e} onClick={()=>setFilterEtat(e)} style={{ padding:"7px 10px", borderRadius:8, border:"1px solid", borderColor:filterEtat===e?(ETAT_COLOR[e]||COLORS.navy):"#E2E8F0", background:filterEtat===e?(ETAT_BG[e]||"#fff"):"#fff", color:filterEtat===e?(ETAT_COLOR[e]||COLORS.navy):"#64748B", fontWeight:600, fontSize:11, cursor:"pointer" }}>{e==="Tous"?"Tous états":e}</button>
          ))}
        </div>

        <div style={{ background:"#fff", borderRadius:12, overflow:"hidden", boxShadow:"0 2px 12px rgba(0,0,0,0.06)" }}>
          <div style={{ display:"grid", gridTemplateColumns:"2fr 0.6fr 1fr 0.8fr 0.8fr 0.8fr 0.7fr 0.8fr", background:"#F8FAFC", padding:"10px 16px", borderBottom:"1px solid #E2E8F0" }}>
            {["Produit","Unité","Stock actuel","Seuil mini","🏭 Entrepôt","État","Mouvement","Statut"].map((h,i)=>(
              <div key={i} style={{ fontSize:10, fontWeight:700, color:i===4?"#16A34A":i===5?"#6366F1":"#94A3B8", textTransform:"uppercase", letterSpacing:0.5 }}>{h}</div>
            ))}
          </div>
          {filtered.length===0 && <div style={{ padding:"36px", textAlign:"center", color:"#94A3B8", fontSize:13 }}>Aucun résultat.</div>}
          {filtered.map((s,i)=>(
            <div key={i} style={{ display:"grid", gridTemplateColumns:"2fr 0.6fr 1fr 0.8fr 0.8fr 0.8fr 0.7fr 0.8fr", padding:"10px 16px", borderBottom:"1px solid #F1F5F9", alignItems:"center", background:s.etat==="Mauvais"?"#FFF5F5":s.statut==="Alerte"?"#FFFBEB":"transparent" }}>
              <div>
                <div style={{ fontSize:12, fontWeight:600, color:"#334155" }}>{s.produit}</div>
                <div style={{ fontSize:10, color:"#94A3B8" }}>{s.chantier}</div>
              </div>
              <div style={{ fontSize:11, color:"#64748B" }}>{s.unite}</div>
              <div>
                <div style={{ fontSize:13, fontWeight:800, color:s.stock<s.seuil?COLORS.red:COLORS.navy }}>{s.stock.toLocaleString("fr-FR")}</div>
                <div style={{ marginTop:3 }}><ProgressBar value={Math.min((s.stock/Math.max(s.seuil*2,1))*100,100)} color={s.stock<s.seuil?COLORS.red:COLORS.green} height={4} /></div>
              </div>
              <div>
                <input type="number" min={0} value={s.seuil} onChange={e=>updateSeuilStock(s.produit,e.target.value)} onClick={e=>e.stopPropagation()}
                  style={{ width:60, padding:"3px 6px", border:"1px solid #E2E8F0", borderRadius:6, fontSize:11, color:"#475569", outline:"none" }}
                  onFocus={e=>e.target.style.borderColor=COLORS.amber} onBlur={e=>e.target.style.borderColor="#E2E8F0"} />
                {s.stock>0 && <div style={{ fontSize:9, color:"#94A3B8" }}>≈{Math.round((s.seuil/s.stock)*100)}%</div>}
              </div>
              <div>{(s.stockEntrepot||0)>0 ? <span style={{ fontSize:12, fontWeight:800, color:COLORS.green }}>{s.stockEntrepot||0}<br/><span style={{ fontSize:9 }}>en entrepôt</span></span> : <span style={{ fontSize:11, color:"#CBD5E1" }}>—</span>}</div>
              <div>
                <select value={s.etat||"Bon"} onChange={e=>{e.stopPropagation();updateEtatStock(s.produit,e.target.value);}}
                  style={{ padding:"4px 6px", border:`1px solid ${ETAT_COLOR[s.etat||"Bon"]}`, borderRadius:6, fontSize:11, fontWeight:700, color:ETAT_COLOR[s.etat||"Bon"], background:ETAT_BG[s.etat||"Bon"], outline:"none", cursor:"pointer" }}>
                  <option value="Bon">✅ Bon</option>
                  <option value="Moyen">⚠️ Moyen</option>
                  <option value="Mauvais">❌ Mauvais</option>
                </select>
              </div>
              <div style={{ fontSize:12, fontWeight:700, color:s.mouvement?.startsWith("+")?COLORS.green:COLORS.red }}>{s.mouvement}</div>
              <Badge label={s.statut} color={s.statut==="OK"?COLORS.green:COLORS.red} />
            </div>
          ))}
        </div>

        {/* Commis */}
        <div style={{ background:"#fff", borderRadius:12, padding:"16px 20px", boxShadow:"0 2px 12px rgba(0,0,0,0.06)", marginTop:16 }}>
          <div style={{ fontSize:13, fontWeight:700, color:COLORS.navy, marginBottom:10 }}>👷 Commis — responsables stocks & logistique chantier</div>
          <div style={{ display:"grid", gridTemplateColumns:"repeat(3,1fr)", gap:10 }}>
            {commis.map(c=>(
              <div key={c.id} style={{ background:"#F8FAFC", borderRadius:9, padding:"10px 14px", borderLeft:`3px solid ${COLORS.lightBlue}` }}>
                <div style={{ fontSize:12, fontWeight:700, color:COLORS.navy }}>{c.nom}</div>
                <div style={{ fontSize:11, color:"#64748B" }}>📞 {c.tel}</div>
                <div style={{ fontSize:10, color:"#94A3B8", marginTop:3 }}>{c.chantiers.join(" · ")}</div>
              </div>
            ))}
          </div>
        </div>

        {/* Historique replis */}
        {replis.length>0 && (
          <div style={{ background:"#fff", borderRadius:12, padding:"16px 20px", boxShadow:"0 2px 12px rgba(0,0,0,0.06)", marginTop:16 }}>
            <div style={{ fontSize:13, fontWeight:700, color:COLORS.navy, marginBottom:10 }}>📋 Historique des replis</div>
            {replis.map(r=>(
              <div key={r.id} style={{ padding:"10px 14px", borderRadius:9, background:"#F8FAFC", marginBottom:6, display:"flex", justifyContent:"space-between" }}>
                <div>
                  <div style={{ fontSize:12, fontWeight:700, color:COLORS.navy }}>{r.chantier}</div>
                  <div style={{ fontSize:11, color:"#64748B" }}>{r.date} · Commis : {r.commis} · {r.articles.length} réf.</div>
                  {r.retourCaisse>0 && <div style={{ fontSize:10, color:COLORS.green }}>Retour caisse : {r.retourCaisse.toLocaleString("fr-FR")} FCFA</div>}
                  {r.note && <div style={{ fontSize:10, color:"#94A3B8", fontStyle:"italic" }}>{r.note}</div>}
                </div>
                <Badge label={r.statut} color={COLORS.green} />
              </div>
            ))}
          </div>
        )}
      </>}

      {/* ══════ ONGLET CAISSE ══════ */}
      {sousOnglet==="caisse" && peutCaisse && (
        <div>
          <div style={{ display:"grid", gridTemplateColumns:"repeat(3,1fr)", gap:12, marginBottom:16 }}>
            {caisses.map(c=>(
              <div key={c.id} style={{ background:"#fff", borderRadius:12, padding:"16px 20px", boxShadow:"0 2px 12px rgba(0,0,0,0.06)", cursor:"pointer", border:selectedCaisse===c.id?`2px solid ${COLORS.amber}`:"2px solid transparent" }}
                onClick={()=>setSelectedCaisse(selectedCaisse===c.id?null:c.id)}>
                <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:8 }}>
                  <div style={{ fontSize:13, fontWeight:700, color:COLORS.navy }}>{c.chantier}</div>
                  <Badge label={c.solde>=0?"Créditeur":"Déficitaire"} color={c.solde>=0?COLORS.green:COLORS.red} />
                </div>
                <div style={{ fontSize:24, fontWeight:900, color:c.solde>=0?COLORS.green:COLORS.red }}>{c.solde.toLocaleString("fr-FR")} FCFA</div>
                <div style={{ fontSize:11, color:"#64748B", marginTop:4 }}>Commis : {c.commis||"—"} · {c.mouvements.length} opération(s)</div>
                <div style={{ fontSize:10, color:"#94A3B8", marginTop:2 }}>Cliquer pour voir le détail</div>
              </div>
            ))}
            {caisses.length===0 && (
              <div style={{ gridColumn:"1/-1", padding:"40px", textAlign:"center", color:"#94A3B8", background:"#fff", borderRadius:12, fontSize:13 }}>
                Aucune caisse de chantier. Cliquez sur « 💰 Caisse » pour créer une opération.
              </div>
            )}
          </div>

          {/* Détail caisse sélectionnée */}
          {selectedCaisse && (() => {
            const caisse = caisses.find(c=>c.id===selectedCaisse);
            if (!caisse) return null;
            const appros   = caisse.mouvements.filter(m=>m.type==="Approvisionnement").reduce((s,m)=>s+m.montant,0);
            const depenses_ = caisse.mouvements.filter(m=>m.type==="Dépense").reduce((s,m)=>s+m.montant,0);
            const retours   = caisse.mouvements.filter(m=>m.type==="Retour caisse").reduce((s,m)=>s+m.montant,0);
            return (
              <div style={{ background:"#fff", borderRadius:12, padding:"18px 22px", boxShadow:"0 2px 12px rgba(0,0,0,0.06)" }}>
                <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:14 }}>
                  <div style={{ fontSize:14, fontWeight:800, color:COLORS.navy }}>💰 Caisse — {caisse.chantier}</div>
                  <div style={{ display:"flex", gap:8 }}>
                    <button onClick={()=>{setCaisseAction("appro");setCaisseForm(f=>({...f,chantier:caisse.chantier}));setShowCaisseModal(true);}} style={{ padding:"7px 12px", background:"#F0FDF4", border:`1px solid ${COLORS.green}`, borderRadius:8, color:COLORS.green, fontWeight:700, fontSize:11, cursor:"pointer" }}>+ Approvisionner</button>
                    <button onClick={()=>{setCaisseAction("depense");setCaisseForm(f=>({...f,chantier:caisse.chantier}));setShowCaisseModal(true);}} style={{ padding:"7px 12px", background:"#FFF5F5", border:`1px solid ${COLORS.red}`, borderRadius:8, color:COLORS.red, fontWeight:700, fontSize:11, cursor:"pointer" }}>− Dépense</button>
                    <button onClick={()=>{setCaisseAction("retour");setCaisseForm(f=>({...f,chantier:caisse.chantier}));setShowCaisseModal(true);}} style={{ padding:"7px 12px", background:"#FFF8E8", border:`1px solid ${COLORS.amber}`, borderRadius:8, color:COLORS.amber, fontWeight:700, fontSize:11, cursor:"pointer" }}>🏦 Retour caisse</button>
                  </div>
                </div>
                {/* Bilan financier */}
                <div style={{ display:"grid", gridTemplateColumns:"repeat(4,1fr)", gap:10, marginBottom:16 }}>
                  {[
                    { l:"Solde actuel",         v:`${caisse.solde.toLocaleString("fr-FR")} FCFA`, c:caisse.solde>=0?COLORS.green:COLORS.red },
                    { l:"Total appros",          v:`${appros.toLocaleString("fr-FR")} FCFA`,        c:COLORS.green },
                    { l:"Total dépenses",        v:`${Math.abs(depenses_).toLocaleString("fr-FR")} FCFA`, c:COLORS.red },
                    { l:"Total retours caisse",  v:`${Math.abs(retours).toLocaleString("fr-FR")} FCFA`,    c:COLORS.amber },
                  ].map((k,i)=>(
                    <div key={i} style={{ background:"#F8FAFC", borderRadius:9, padding:"10px 14px", borderLeft:`3px solid ${k.c}` }}>
                      <div style={{ fontSize:10, color:"#94A3B8" }}>{k.l}</div>
                      <div style={{ fontSize:14, fontWeight:800, color:k.c }}>{k.v}</div>
                    </div>
                  ))}
                </div>
                {/* Journal des mouvements */}
                <div style={{ display:"grid", gridTemplateColumns:"1fr 1.5fr 1fr 1fr 0.8fr", background:"#F8FAFC", padding:"8px 14px", borderRadius:"8px 8px 0 0", borderBottom:"1px solid #E2E8F0" }}>
                  {["Date","Libellé","Catégorie","Montant","Type"].map((h,i)=><div key={i} style={{ fontSize:10, fontWeight:700, color:"#94A3B8", textTransform:"uppercase" }}>{h}</div>)}
                </div>
                {caisse.mouvements.map(m=>(
                  <div key={m.id} style={{ display:"grid", gridTemplateColumns:"1fr 1.5fr 1fr 1fr 0.8fr", padding:"9px 14px", borderBottom:"1px solid #F1F5F9", alignItems:"center", background:m.type==="Approvisionnement"?"#F0FDF4":m.type==="Retour caisse"?"#FFFBEB":"#fff" }}>
                    <div style={{ fontSize:11, color:"#64748B" }}>{m.date}</div>
                    <div style={{ fontSize:12, fontWeight:600, color:"#334155" }}>{m.libelle}</div>
                    <div style={{ fontSize:11, color:"#64748B" }}>{m.categorie}</div>
                    <div style={{ fontSize:13, fontWeight:800, color:m.montant>0?COLORS.green:COLORS.red }}>{m.montant>0?"+":""}{m.montant.toLocaleString("fr-FR")} FCFA</div>
                    <Badge label={m.type==="Approvisionnement"?"Appro":m.type==="Retour caisse"?"Retour":"Dépense"} color={m.type==="Approvisionnement"?COLORS.green:m.type==="Retour caisse"?COLORS.amber:COLORS.red} />
                  </div>
                ))}
              </div>
            );
          })()}
        </div>
      )}

      {/* ══════ ONGLET JOURNAL ══════ */}
      {sousOnglet==="journal" && (
        <div>
          <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:14 }}>
            <div style={{ fontSize:13, fontWeight:700, color:COLORS.navy }}>Journal de chantier — Publications & Observations</div>
            <button onClick={()=>setShowJournalModal(true)} style={{ padding:"8px 14px", background:"#6366F1", border:"none", borderRadius:8, color:"#fff", fontWeight:700, fontSize:12, cursor:"pointer" }}>📸 Nouvelle publication</button>
          </div>
          {journal.length===0 && <div style={{ padding:"40px", textAlign:"center", color:"#94A3B8", background:"#fff", borderRadius:12, fontSize:13 }}>Aucune publication. Cliquez sur « Nouvelle publication ».</div>}
          {journal.map(pub=>(
            <div key={pub.id} style={{ background:"#fff", borderRadius:12, padding:"16px 20px", boxShadow:"0 2px 12px rgba(0,0,0,0.06)", marginBottom:12 }}>
              <div style={{ display:"flex", justifyContent:"space-between", alignItems:"flex-start", marginBottom:10 }}>
                <div style={{ display:"flex", gap:10, alignItems:"center" }}>
                  <span style={{ fontSize:20 }}>{TYPE_ICON[pub.type]||"📝"}</span>
                  <div>
                    <div style={{ display:"flex", gap:8, alignItems:"center" }}>
                      <span style={{ fontSize:13, fontWeight:800, color:COLORS.navy }}>{pub.auteur}</span>
                      <span style={{ fontSize:10, fontWeight:700, color:"#fff", background:TYPE_ROLE_COLOR[pub.role]||COLORS.navy, borderRadius:99, padding:"2px 8px" }}>{pub.role}</span>
                      <Badge label={pub.type} color="#6366F1" />
                    </div>
                    <div style={{ fontSize:11, color:"#94A3B8", marginTop:2 }}>{pub.chantier} · {pub.date}</div>
                  </div>
                </div>
              </div>
              {pub.observation && <div style={{ fontSize:13, color:"#334155", background:"#F8FAFC", borderRadius:8, padding:"10px 14px", lineHeight:1.6 }}>{pub.observation}</div>}
              {pub.photos && pub.photos.length>0 && (
                <div style={{ display:"flex", gap:10, marginTop:10, flexWrap:"wrap" }}>
                  {pub.photos.map((ph,pi)=>(
                    <div key={pi} style={{ position:"relative" }}>
                      <img src={ph.data} alt={ph.name} style={{ width:120, height:90, objectFit:"cover", borderRadius:8, border:"1px solid #E2E8F0" }} />
                      <div style={{ fontSize:9, color:"#94A3B8", marginTop:2, textAlign:"center", maxWidth:120, overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{ph.name}</div>
                    </div>
                  ))}
                </div>
              )}
            </div>
          ))}
        </div>
      )}

      {/* ══════ ONGLET TRANSFERTS ══════ */}
      {sousOnglet==="transferts" && (
        <div>
          <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:14 }}>
            <div style={{ fontSize:13, fontWeight:700, color:COLORS.navy }}>Transferts de stock inter-chantiers</div>
            <button onClick={()=>setShowTransfertModal(true)} style={{ padding:"8px 14px", background:COLORS.lightBlue, border:"none", borderRadius:8, color:"#fff", fontWeight:700, fontSize:12, cursor:"pointer" }}>🔄 Nouveau transfert</button>
          </div>
          {transfertsChantier.length===0 && <div style={{ padding:"40px", textAlign:"center", color:"#94A3B8", background:"#fff", borderRadius:12, fontSize:13 }}>Aucun transfert. Un transfert permet de déplacer du stock ou de l'outillage d'un chantier vers un autre.</div>}
          {transfertsChantier.map(t=>(
            <div key={t.id} style={{ background:"#fff", borderRadius:10, padding:"12px 18px", boxShadow:"0 2px 12px rgba(0,0,0,0.06)", marginBottom:8, display:"flex", justifyContent:"space-between", alignItems:"center" }}>
              <div style={{ display:"flex", gap:10, alignItems:"center" }}>
                <span style={{ fontSize:18 }}>🔄</span>
                <div>
                  <div style={{ fontSize:13, fontWeight:700, color:COLORS.navy }}>{t.quantite} × {t.produit}</div>
                  <div style={{ fontSize:11, color:"#64748B" }}><strong>{t.chantierSrc}</strong> → <strong>{t.chantierDest}</strong> · {t.date}</div>
                  {t.commis && <div style={{ fontSize:10, color:"#94A3B8" }}>Commis : {t.commis}</div>}
                  {t.note && <div style={{ fontSize:10, color:"#94A3B8", fontStyle:"italic" }}>{t.note}</div>}
                </div>
              </div>
              <Badge label={t.statut} color={COLORS.green} />
            </div>
          ))}
        </div>
      )}

      {/* ══════ MODAL REPLI ══════ */}
      {showRepliModal && (
        <div style={{ position:"fixed", inset:0, background:"rgba(15,45,74,0.6)", zIndex:1200, display:"flex", alignItems:"center", justifyContent:"center", backdropFilter:"blur(4px)" }}
          onClick={e=>e.target===e.currentTarget&&setShowRepliModal(false)}>
          <div style={{ background:"#fff", borderRadius:16, width:580, maxHeight:"90vh", display:"flex", flexDirection:"column", boxShadow:"0 24px 80px rgba(0,0,0,0.25)", overflow:"hidden" }}>
            <div style={{ background:COLORS.navy, padding:"14px 20px", display:"flex", justifyContent:"space-between", alignItems:"center" }}>
              <div style={{ color:"#fff", fontSize:15, fontWeight:800 }}>📦 Repli de chantier → Entrepôt central</div>
              <button onClick={()=>setShowRepliModal(false)} style={{ background:"rgba(255,255,255,0.1)", border:"none", borderRadius:7, color:"#fff", width:28, height:28, cursor:"pointer" }}>✕</button>
            </div>
            <div style={{ overflowY:"auto", padding:"18px 22px", flex:1 }}>
              <div style={{ fontSize:11, color:"#64748B", background:"#F0FDF4", borderRadius:8, padding:"9px 12px", marginBottom:14 }}>ℹ️ Les stocks replié sont rapatriés à l'entrepôt central et réutilisables sur tout nouveau chantier.</div>
              <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:10, marginBottom:12 }}>
                <div>
                  <label style={{ fontSize:11, fontWeight:700, color:"#475569", display:"block", marginBottom:3 }}>Date</label>
                  <input value={repliForm.date} onChange={e=>setRepliForm(f=>({...f,date:e.target.value}))} style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12, outline:"none", boxSizing:"border-box" }} />
                </div>
                <div>
                  <label style={{ fontSize:11, fontWeight:700, color:"#475569", display:"block", marginBottom:3 }}>Chantier *</label>
                  <select value={repliForm.chantier} onChange={e=>setRepliForm(f=>({...f,chantier:e.target.value,commis:""}))} style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12, outline:"none", background:"#fff", boxSizing:"border-box" }}>
                    <option value="">— Choisir —</option>
                    {chantiersOptions.map(c=><option key={c.nom}>{c.nom}</option>)}
                    <option>Autre chantier clôturé</option>
                  </select>
                </div>
                <div>
                  <label style={{ fontSize:11, fontWeight:700, color:"#475569", display:"block", marginBottom:3 }}>Commis responsable *</label>
                  <select value={repliForm.commis} onChange={e=>setRepliForm(f=>({...f,commis:e.target.value}))} style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12, outline:"none", background:"#fff", boxSizing:"border-box" }}>
                    <option value="">— Choisir —</option>
                    {(repliForm.chantier?commisChantierRepli:commis).map(c=><option key={c.id}>{c.nom}</option>)}
                  </select>
                </div>
                <div>
                  <label style={{ fontSize:11, fontWeight:700, color:"#475569", display:"block", marginBottom:3 }}>Retour de caisse (FCFA)</label>
                  <input type="number" min={0} value={repliForm.retourCaisse} onChange={e=>setRepliForm(f=>({...f,retourCaisse:e.target.value}))} placeholder="0" style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12, outline:"none", boxSizing:"border-box" }} />
                </div>
              </div>
              <div style={{ fontSize:12, fontWeight:700, color:COLORS.navy, marginBottom:8 }}>Articles rapatriés</div>
              {repliForm.articles.map((art,idx)=>(
                <div key={idx} style={{ display:"grid", gridTemplateColumns:"2fr 1fr 1fr 1fr 0.3fr", gap:6, marginBottom:6, alignItems:"center" }}>
                  <select value={art.produit} onChange={e=>{const p=stocks.find(s=>s.produit===e.target.value);setRepliForm(f=>({...f,articles:f.articles.map((a,i)=>i===idx?{...a,produit:e.target.value,unite:p?.unite||""}:a)}));}} style={{ padding:"7px 8px", border:"1px solid #E2E8F0", borderRadius:6, fontSize:11, outline:"none", background:"#fff" }}>
                    <option value="">— Produit —</option>
                    <optgroup label="🧱 Matériaux">{materiaux.map(s=><option key={s.produit} value={s.produit}>{s.produit}</option>)}</optgroup>
                    <optgroup label="🔨 Matériels">{materiels.map(s=><option key={s.produit} value={s.produit}>{s.produit}</option>)}</optgroup>
                  </select>
                  <input type="number" min={0} placeholder="Qté" value={art.quantite} onChange={e=>setRepliForm(f=>({...f,articles:f.articles.map((a,i)=>i===idx?{...a,quantite:e.target.value}:a)}))} style={{ padding:"7px 8px", border:"1px solid #E2E8F0", borderRadius:6, fontSize:11, outline:"none" }} />
                  <div style={{ fontSize:10, color:"#94A3B8" }}>{art.unite||"—"}</div>
                  <select value={art.etat||"Bon"} onChange={e=>setRepliForm(f=>({...f,articles:f.articles.map((a,i)=>i===idx?{...a,etat:e.target.value}:a)}))} style={{ padding:"7px 6px", border:`1px solid ${ETAT_COLOR[art.etat||"Bon"]}`, borderRadius:6, fontSize:11, color:ETAT_COLOR[art.etat||"Bon"], fontWeight:700, background:ETAT_BG[art.etat||"Bon"], outline:"none" }}>
                    <option value="Bon">✅ Bon</option><option value="Moyen">⚠️ Moyen</option><option value="Mauvais">❌ Mauvais</option>
                  </select>
                  <button onClick={()=>setRepliForm(f=>({...f,articles:f.articles.filter((_,i)=>i!==idx)}))} style={{ background:"none", border:"none", cursor:"pointer", color:"#94A3B8", fontSize:13 }}>✕</button>
                </div>
              ))}
              <button onClick={()=>setRepliForm(f=>({...f,articles:[...f.articles,{produit:"",quantite:"",unite:"",etat:"Bon"}]}))} style={{ padding:"6px 12px", border:`1px dashed ${COLORS.lightBlue}`, borderRadius:6, background:"#fff", color:COLORS.lightBlue, fontSize:11, fontWeight:600, cursor:"pointer", marginBottom:12 }}>+ Article</button>
              <textarea value={repliForm.note} onChange={e=>setRepliForm(f=>({...f,note:e.target.value}))} rows={2} placeholder="Note / observations…" style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12, outline:"none", resize:"vertical", boxSizing:"border-box", fontFamily:"inherit" }} />
            </div>
            <div style={{ padding:"12px 20px", borderTop:"1px solid #E2E8F0", display:"flex", justifyContent:"space-between" }}>
              <button onClick={()=>setShowRepliModal(false)} style={{ padding:"9px 18px", border:"1px solid #E2E8F0", borderRadius:8, background:"#fff", cursor:"pointer", fontWeight:600, fontSize:13, color:"#475569" }}>Annuler</button>
              <button onClick={soumettrRepli} disabled={!repliForm.chantier||!repliForm.commis} style={{ padding:"9px 22px", background:COLORS.amber, border:"none", borderRadius:8, color:"#fff", fontWeight:700, fontSize:13, cursor:"pointer", opacity:(!repliForm.chantier||!repliForm.commis)?0.5:1 }}>✅ Valider le repli</button>
            </div>
          </div>
        </div>
      )}

      {/* ══════ MODAL TRANSFERT INTER-CHANTIERS ══════ */}
      {showTransfertModal && (
        <div style={{ position:"fixed", inset:0, background:"rgba(15,45,74,0.6)", zIndex:1200, display:"flex", alignItems:"center", justifyContent:"center", backdropFilter:"blur(4px)" }}
          onClick={e=>e.target===e.currentTarget&&setShowTransfertModal(false)}>
          <div style={{ background:"#fff", borderRadius:16, width:480, padding:28, boxShadow:"0 24px 80px rgba(0,0,0,0.25)" }}>
            <div style={{ display:"flex", justifyContent:"space-between", marginBottom:16 }}>
              <div style={{ fontSize:15, fontWeight:800, color:COLORS.navy }}>🔄 Transfert inter-chantiers</div>
              <button onClick={()=>setShowTransfertModal(false)} style={{ background:"none", border:"none", fontSize:18, cursor:"pointer", color:"#64748B" }}>✕</button>
            </div>
            <div style={{ fontSize:11, color:"#64748B", background:"#F0F9FF", borderRadius:8, padding:"9px 12px", marginBottom:14 }}>Transférer du stock ou de l'outillage d'un chantier vers un autre sans passer par l'entrepôt central.</div>
            {[["Produit *","produit","select-stock"],["Quantité *","quantite","number"],["Chantier source *","chantierSrc","select-ch"],["Chantier destination *","chantierDest","select-ch"],["Commis","commis","select-commis"],["Note","note","text"]].map(([lbl,key,type])=>(
              <div key={key} style={{ marginBottom:10 }}>
                <label style={{ fontSize:11, fontWeight:700, color:"#475569", display:"block", marginBottom:3 }}>{lbl}</label>
                {type==="select-stock" ? (
                  <select value={transfertForm[key]} onChange={e=>setTransfertForm(f=>({...f,[key]:e.target.value}))} style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12, outline:"none", background:"#fff", boxSizing:"border-box" }}>
                    <option value="">— Choisir —</option>
                    <optgroup label="🧱 Matériaux">{materiaux.map(s=><option key={s.produit} value={s.produit}>{s.produit} ({s.stock} {s.unite})</option>)}</optgroup>
                    <optgroup label="🔨 Matériels">{materiels.map(s=><option key={s.produit} value={s.produit}>{s.produit} ({s.stock} {s.unite})</option>)}</optgroup>
                  </select>
                ) : type==="select-ch" ? (
                  <select value={transfertForm[key]} onChange={e=>setTransfertForm(f=>({...f,[key]:e.target.value}))} style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12, outline:"none", background:"#fff", boxSizing:"border-box" }}>
                    <option value="">— Choisir —</option>
                    {chantiersOptions.map(c=><option key={c.nom} value={c.nom}>{c.nom}</option>)}
                  </select>
                ) : type==="select-commis" ? (
                  <select value={transfertForm[key]} onChange={e=>setTransfertForm(f=>({...f,[key]:e.target.value}))} style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12, outline:"none", background:"#fff", boxSizing:"border-box" }}>
                    <option value="">— Choisir (optionnel) —</option>
                    {commis.map(c=><option key={c.id}>{c.nom}</option>)}
                  </select>
                ) : (
                  <input type={type} value={transfertForm[key]} onChange={e=>setTransfertForm(f=>({...f,[key]:e.target.value}))} style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12, outline:"none", boxSizing:"border-box" }} />
                )}
              </div>
            ))}
            {transfertForm.chantierSrc && transfertForm.chantierSrc===transfertForm.chantierDest && <div style={{ fontSize:11, color:COLORS.red, marginBottom:8 }}>⚠️ Source et destination doivent être différents.</div>}
            <div style={{ display:"flex", justifyContent:"flex-end", gap:10, marginTop:8 }}>
              <button onClick={()=>setShowTransfertModal(false)} style={{ padding:"9px 18px", border:"1px solid #E2E8F0", borderRadius:8, background:"#fff", cursor:"pointer", fontWeight:600, color:"#475569" }}>Annuler</button>
              <button onClick={soumettrTransfert} style={{ padding:"9px 22px", background:COLORS.lightBlue, border:"none", borderRadius:8, color:"#fff", fontWeight:700, fontSize:13, cursor:"pointer" }}>🔄 Effectuer le transfert</button>
            </div>
          </div>
        </div>
      )}

      {/* ══════ MODAL CAISSE ══════ */}
      {showCaisseModal && (
        <div style={{ position:"fixed", inset:0, background:"rgba(15,45,74,0.6)", zIndex:1200, display:"flex", alignItems:"center", justifyContent:"center", backdropFilter:"blur(4px)" }}
          onClick={e=>e.target===e.currentTarget&&setShowCaisseModal(false)}>
          <div style={{ background:"#fff", borderRadius:16, width:480, padding:28, boxShadow:"0 24px 80px rgba(0,0,0,0.25)" }}>
            <div style={{ display:"flex", justifyContent:"space-between", marginBottom:14 }}>
              <div style={{ fontSize:15, fontWeight:800, color:COLORS.navy }}>💰 Opération de caisse</div>
              <button onClick={()=>setShowCaisseModal(false)} style={{ background:"none", border:"none", fontSize:18, cursor:"pointer", color:"#64748B" }}>✕</button>
            </div>
            <div style={{ display:"flex", gap:6, marginBottom:16 }}>
              {[["appro","📥 Approvisionner",COLORS.green],["depense","📤 Dépense",COLORS.red],["retour","🏦 Retour caisse",COLORS.amber]].map(([val,lbl,col])=>(
                <button key={val} onClick={()=>setCaisseAction(val)} style={{ flex:1, padding:"8px 6px", borderRadius:8, border:`2px solid ${caisseAction===val?col:"#E2E8F0"}`, background:caisseAction===val?col+"18":"#fff", color:caisseAction===val?col:"#64748B", fontWeight:700, fontSize:11, cursor:"pointer" }}>{lbl}</button>
              ))}
            </div>
            {[["Chantier *","chantier","select-ch"],["Montant (FCFA) *","montant","number"],["Libellé / Description","libelle","text"],["Date","date","text"]].map(([lbl,key,type])=>(
              <div key={key} style={{ marginBottom:10 }}>
                <label style={{ fontSize:11, fontWeight:700, color:"#475569", display:"block", marginBottom:3 }}>{lbl}</label>
                {type==="select-ch" ? (
                  <select value={caisseForm[key]} onChange={e=>setCaisseForm(f=>({...f,[key]:e.target.value}))} style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12, outline:"none", background:"#fff", boxSizing:"border-box" }}>
                    <option value="">— Choisir —</option>
                    {chantiersOptions.map(c=><option key={c.nom} value={c.nom}>{c.nom}</option>)}
                  </select>
                ) : (
                  <input type={type} value={caisseForm[key]} onChange={e=>setCaisseForm(f=>({...f,[key]:e.target.value}))} style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12, outline:"none", boxSizing:"border-box" }} />
                )}
              </div>
            ))}
            {caisseAction==="depense" && (
              <div style={{ marginBottom:10 }}>
                <label style={{ fontSize:11, fontWeight:700, color:"#475569", display:"block", marginBottom:3 }}>Catégorie</label>
                <select value={caisseForm.categorie} onChange={e=>setCaisseForm(f=>({...f,categorie:e.target.value}))} style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12, outline:"none", background:"#fff", boxSizing:"border-box" }}>
                  {CATS_CAISSE.map(c=><option key={c}>{c}</option>)}
                </select>
              </div>
            )}
            <div style={{ display:"flex", justifyContent:"flex-end", gap:10, marginTop:8 }}>
              <button onClick={()=>setShowCaisseModal(false)} style={{ padding:"9px 18px", border:"1px solid #E2E8F0", borderRadius:8, background:"#fff", cursor:"pointer", fontWeight:600, color:"#475569" }}>Annuler</button>
              <button onClick={soumettreActionCaisse} style={{ padding:"9px 22px", background:caisseAction==="appro"?COLORS.green:caisseAction==="depense"?COLORS.red:COLORS.amber, border:"none", borderRadius:8, color:"#fff", fontWeight:700, fontSize:13, cursor:"pointer" }}>Valider</button>
            </div>
          </div>
        </div>
      )}

      {/* ══════ MODAL JOURNAL / PUBLICATION ══════ */}
      {showJournalModal && (
        <div style={{ position:"fixed", inset:0, background:"rgba(15,45,74,0.6)", zIndex:1200, display:"flex", alignItems:"center", justifyContent:"center", backdropFilter:"blur(4px)" }}
          onClick={e=>e.target===e.currentTarget&&setShowJournalModal(false)}>
          <div style={{ background:"#fff", borderRadius:16, width:540, maxHeight:"88vh", overflowY:"auto", padding:28, boxShadow:"0 24px 80px rgba(0,0,0,0.25)" }}>
            <div style={{ display:"flex", justifyContent:"space-between", marginBottom:14 }}>
              <div style={{ fontSize:15, fontWeight:800, color:COLORS.navy }}>📸 Publication — Journal de chantier</div>
              <button onClick={()=>setShowJournalModal(false)} style={{ background:"none", border:"none", fontSize:18, cursor:"pointer", color:"#64748B" }}>✕</button>
            </div>
            {/* Type de publication */}
            <div style={{ display:"flex", gap:6, marginBottom:16, flexWrap:"wrap" }}>
              {[["Travaux","🏗️","Conducteur de travaux"],["Stock","📦","Commis"],["Logistique","🚜","Commis"],["Incident","⚠️","Commis"]].map(([val,ic,roleDefaut])=>(
                <button key={val} onClick={()=>setPubForm(f=>({...f,type:val,role:roleDefaut}))} style={{ padding:"8px 12px", borderRadius:8, border:`2px solid ${pubForm.type===val?"#6366F1":"#E2E8F0"}`, background:pubForm.type===val?"#EEF2FF":"#fff", color:pubForm.type===val?"#6366F1":"#64748B", fontWeight:700, fontSize:12, cursor:"pointer" }}>{ic} {val}</button>
              ))}
            </div>
            {[["Chantier *","chantier","select-ch"],["Auteur *","auteur","text"]].map(([lbl,key,type])=>(
              <div key={key} style={{ marginBottom:10 }}>
                <label style={{ fontSize:11, fontWeight:700, color:"#475569", display:"block", marginBottom:3 }}>{lbl}</label>
                {type==="select-ch" ? (
                  <select value={pubForm[key]} onChange={e=>setPubForm(f=>({...f,[key]:e.target.value}))} style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12, outline:"none", background:"#fff", boxSizing:"border-box" }}>
                    <option value="">— Choisir —</option>
                    {chantiersOptions.map(c=><option key={c.nom} value={c.nom}>{c.nom}</option>)}
                  </select>
                ) : (
                  <input value={pubForm[key]} onChange={e=>setPubForm(f=>({...f,[key]:e.target.value}))} placeholder={key==="auteur"?"Ex : Kouadio Aimé, Soro Moussa…":""} style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12, outline:"none", boxSizing:"border-box" }} />
                )}
              </div>
            ))}
            <div style={{ marginBottom:10 }}>
              <label style={{ fontSize:11, fontWeight:700, color:"#475569", display:"block", marginBottom:3 }}>Rôle</label>
              <div style={{ display:"flex", gap:6 }}>
                {["Conducteur de travaux","Commis","Chef de chantier"].map(r=>(
                  <button key={r} onClick={()=>setPubForm(f=>({...f,role:r}))} style={{ flex:1, padding:"7px 8px", borderRadius:7, border:`1px solid ${pubForm.role===r?TYPE_ROLE_COLOR[r]||COLORS.navy:"#E2E8F0"}`, background:pubForm.role===r?"#F0F9FF":"#fff", color:pubForm.role===r?TYPE_ROLE_COLOR[r]||COLORS.navy:"#64748B", fontWeight:600, fontSize:10, cursor:"pointer" }}>{r}</button>
                ))}
              </div>
            </div>
            <div style={{ marginBottom:10 }}>
              <label style={{ fontSize:11, fontWeight:700, color:"#475569", display:"block", marginBottom:3 }}>Observation écrite</label>
              <textarea value={pubForm.observation} onChange={e=>setPubForm(f=>({...f,observation:e.target.value}))} rows={3}
                placeholder="Décrivez les travaux réalisés, les stocks reçus, l'incident constaté, la logistique réceptionnée…"
                style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12, outline:"none", resize:"vertical", boxSizing:"border-box", fontFamily:"inherit" }} />
            </div>
            <div style={{ marginBottom:16 }}>
              <label style={{ fontSize:11, fontWeight:700, color:"#475569", display:"block", marginBottom:6 }}>📷 Photos (optionnel)</label>
              <label style={{ display:"inline-flex", alignItems:"center", gap:8, padding:"8px 14px", background:"#F8FAFC", border:"1px dashed #CBD5E1", borderRadius:8, cursor:"pointer", fontSize:12, color:"#475569" }}>
                <input type="file" accept="image/*" multiple onChange={handlePhotoUpload} style={{ display:"none" }} />
                📷 Sélectionner des photos
              </label>
              {pubForm.photos.length>0 && (
                <div style={{ display:"flex", gap:8, marginTop:10, flexWrap:"wrap" }}>
                  {pubForm.photos.map((ph,i)=>(
                    <div key={i} style={{ position:"relative" }}>
                      <img src={ph.data} alt={ph.name} style={{ width:80, height:60, objectFit:"cover", borderRadius:6, border:"1px solid #E2E8F0" }} />
                      <button onClick={()=>setPubForm(f=>({...f,photos:f.photos.filter((_,pi)=>pi!==i)}))} style={{ position:"absolute", top:-4, right:-4, background:COLORS.red, border:"none", borderRadius:99, color:"#fff", width:16, height:16, fontSize:9, cursor:"pointer", display:"flex", alignItems:"center", justifyContent:"center" }}>✕</button>
                    </div>
                  ))}
                </div>
              )}
            </div>
            <div style={{ display:"flex", justifyContent:"flex-end", gap:10 }}>
              <button onClick={()=>setShowJournalModal(false)} style={{ padding:"9px 18px", border:"1px solid #E2E8F0", borderRadius:8, background:"#fff", cursor:"pointer", fontWeight:600, color:"#475569" }}>Annuler</button>
              <button onClick={soumettrPublication} style={{ padding:"9px 22px", background:"#6366F1", border:"none", borderRadius:8, color:"#fff", fontWeight:700, fontSize:13, cursor:"pointer" }}>📸 Publier</button>
            </div>
          </div>
        </div>
      )}

      {/* ══════ MODAL COMMANDE INTELLIGENTE ══════ */}
      {showCommandeModal && (
        <div style={{ position:"fixed", inset:0, background:"rgba(15,45,74,0.6)", zIndex:1200, display:"flex", alignItems:"center", justifyContent:"center", backdropFilter:"blur(4px)" }}
          onClick={e=>e.target===e.currentTarget&&setShowCommandeModal(false)}>
          <div style={{ background:"#fff", borderRadius:16, width:480, padding:28, boxShadow:"0 24px 80px rgba(0,0,0,0.25)" }}>
            <div style={{ display:"flex", justifyContent:"space-between", marginBottom:14 }}>
              <div style={{ fontSize:15, fontWeight:800, color:COLORS.navy }}>🏭 Commande intelligente</div>
              <button onClick={()=>setShowCommandeModal(false)} style={{ background:"none", border:"none", fontSize:18, cursor:"pointer", color:"#64748B" }}>✕</button>
            </div>
            <div style={{ fontSize:11, color:"#64748B", background:"#F0FDF4", borderRadius:8, padding:"9px 12px", marginBottom:14 }}>💡 Saisissez la quantité requise — le système calcule ce qu'il faut vraiment commander après déduction du stock entrepôt.</div>
            <div style={{ marginBottom:10 }}>
              <label style={{ fontSize:11, fontWeight:700, color:"#475569", display:"block", marginBottom:3 }}>Produit</label>
              <select value={cmdForm.produit} onChange={e=>setCmdForm(f=>({...f,produit:e.target.value}))} style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12, outline:"none", background:"#fff", boxSizing:"border-box" }}>
                <option value="">— Choisir —</option>
                <optgroup label="🧱 Matériaux">{materiaux.map(s=><option key={s.produit} value={s.produit}>{s.produit}{(s.stockEntrepot||0)>0?` (🏭 ${s.stockEntrepot} en entrepôt)`:""}</option>)}</optgroup>
                <optgroup label="🔨 Matériels">{materiels.map(s=><option key={s.produit} value={s.produit}>{s.produit}{(s.stockEntrepot||0)>0?` (🏭 ${s.stockEntrepot})`:""}</option>)}</optgroup>
              </select>
            </div>
            <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:10, marginBottom:14 }}>
              <div>
                <label style={{ fontSize:11, fontWeight:700, color:"#475569", display:"block", marginBottom:3 }}>Quantité requise</label>
                <input type="number" min={0} value={cmdForm.quantiteRequise} onChange={e=>setCmdForm(f=>({...f,quantiteRequise:e.target.value}))} placeholder="Ex: 10" style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12, outline:"none", boxSizing:"border-box" }} />
              </div>
              <div>
                <label style={{ fontSize:11, fontWeight:700, color:"#475569", display:"block", marginBottom:3 }}>Chantier destination</label>
                <select value={cmdForm.chantier} onChange={e=>setCmdForm(f=>({...f,chantier:e.target.value}))} style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12, outline:"none", background:"#fff", boxSizing:"border-box" }}>
                  <option value="">— Choisir —</option>
                  {chantiersOptions.map(c=><option key={c.nom} value={c.nom}>{c.nom}</option>)}
                </select>
              </div>
            </div>
            {cmdProduit && cmdRequise>0 && (
              <div style={{ background:"#F8FAFC", borderRadius:10, padding:"12px 14px", marginBottom:14 }}>
                <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr 1fr", gap:8, marginBottom:8 }}>
                  {[["Requis",cmdRequise,COLORS.navy],["🏭 Entrepôt",cmdEntrepot,COLORS.green],["Net à commander",cmdNet,cmdNet>0?COLORS.amber:COLORS.green]].map(([l,v,c])=>(
                    <div key={l} style={{ background:"#fff", borderRadius:8, padding:"8px 10px", borderLeft:`3px solid ${c}` }}>
                      <div style={{ fontSize:10, color:"#94A3B8" }}>{l}</div>
                      <div style={{ fontSize:15, fontWeight:800, color:c }}>{v}</div>
                      <div style={{ fontSize:9, color:"#94A3B8" }}>{cmdProduit.unite}</div>
                    </div>
                  ))}
                </div>
                {cmdEconomie>0 && <div style={{ fontSize:11, fontWeight:700, color:COLORS.green, background:"#F0FDF4", borderRadius:7, padding:"7px 10px" }}>✅ Économie : {cmdEconomie} {cmdProduit.unite} récupérée(s) de l'entrepôt{cmdNet===0?" — aucune commande nécessaire !":` → commander seulement ${cmdNet}`}</div>}
              </div>
            )}
            <div style={{ display:"flex", justifyContent:"space-between", gap:8 }}>
              <button onClick={()=>setShowCommandeModal(false)} style={{ padding:"9px 18px", border:"1px solid #E2E8F0", borderRadius:8, background:"#fff", cursor:"pointer", fontWeight:600, color:"#475569" }}>Fermer</button>
              {cmdProduit&&cmdEconomie>0&&cmdForm.chantier && <button onClick={appliquerTransfert} style={{ padding:"9px 18px", background:COLORS.green, border:"none", borderRadius:8, color:"#fff", fontWeight:700, fontSize:12, cursor:"pointer" }}>🏭 Transférer {cmdEconomie} {cmdProduit.unite} → {cmdForm.chantier}</button>}
            </div>
          </div>
        </div>
      )}

      {/* ══════ MODAL MOUVEMENT ══════ */}
      {showModal && (
        <div style={{ position:"fixed", inset:0, background:"rgba(15,45,74,0.5)", zIndex:1000, display:"flex", alignItems:"center", justifyContent:"center", backdropFilter:"blur(3px)" }}
          onClick={e=>e.target===e.currentTarget&&setShowModal(false)}>
          <div style={{ background:"#fff", borderRadius:16, width:460, padding:26, boxShadow:"0 24px 80px rgba(0,0,0,0.2)" }}>
            <div style={{ display:"flex", justifyContent:"space-between", marginBottom:16 }}>
              <h3 style={{ margin:0, fontSize:15, fontWeight:800, color:COLORS.navy }}>⇅ Mouvement de stock</h3>
              <button onClick={()=>setShowModal(false)} style={{ background:"none", border:"none", fontSize:18, cursor:"pointer", color:"#64748B" }}>✕</button>
            </div>
            <div style={{ display:"flex", gap:8, marginBottom:14 }}>
              {["Entrée","Sortie"].map(t=>(
                <button key={t} onClick={()=>setMvt(m=>({...m,type:t}))} style={{ flex:1, padding:"9px", borderRadius:8, border:"2px solid", borderColor:mvt.type===t?(t==="Entrée"?COLORS.green:COLORS.red):"#E2E8F0", background:mvt.type===t?(t==="Entrée"?COLORS.green+"15":COLORS.red+"15"):"#fff", color:mvt.type===t?(t==="Entrée"?COLORS.green:COLORS.red):"#64748B", fontWeight:700, fontSize:13, cursor:"pointer" }}>
                  {t==="Entrée"?"📥 Entrée":"📤 Sortie"}
                </button>
              ))}
            </div>
            {[["Produit *","produit","select-stock"],["Quantité *","quantite","number"],["Chantier","chantier","select-ch"],["Note","note","text"]].map(([lbl,key,type])=>(
              <div key={key} style={{ marginBottom:10 }}>
                <label style={{ fontSize:11, fontWeight:600, color:"#475569", display:"block", marginBottom:3 }}>{lbl}</label>
                {type==="select-stock" ? (
                  <select value={mvt[key]} onChange={e=>setMvt(m=>({...m,[key]:e.target.value}))} style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12, outline:"none", background:"#fff", boxSizing:"border-box" }}>
                    <option value="">— Choisir —</option>
                    <optgroup label="🧱 Matériaux">{materiaux.map(s=><option key={s.produit} value={s.produit}>{s.produit} ({s.stock} {s.unite})</option>)}</optgroup>
                    <optgroup label="🔨 Matériels">{materiels.map(s=><option key={s.produit} value={s.produit}>{s.produit} ({s.stock} {s.unite})</option>)}</optgroup>
                  </select>
                ) : type==="select-ch" ? (
                  <select value={mvt[key]} onChange={e=>setMvt(m=>({...m,[key]:e.target.value}))} style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12, outline:"none", background:"#fff", boxSizing:"border-box" }}>
                    <option value="">— Choisir —</option>
                    {chantiersOptions.map(c=><option key={c.nom} value={c.nom}>{c.nom}</option>)}
                  </select>
                ) : (
                  <input type={type} value={mvt[key]} onChange={e=>setMvt(m=>({...m,[key]:e.target.value}))} style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12, outline:"none", boxSizing:"border-box" }} />
                )}
              </div>
            ))}
            <div style={{ display:"flex", justifyContent:"flex-end", gap:10, marginTop:6 }}>
              <button onClick={()=>setShowModal(false)} style={{ padding:"9px 18px", border:"1px solid #E2E8F0", borderRadius:8, background:"#fff", cursor:"pointer", fontSize:13, fontWeight:600, color:"#64748B" }}>Annuler</button>
              <button onClick={appliquerMvt} style={{ padding:"9px 22px", background:COLORS.amber, border:"none", borderRadius:8, color:"#fff", fontWeight:700, fontSize:13, cursor:"pointer" }}>Enregistrer</button>
            </div>
          </div>
        </div>
      )}

      {/* ══════ MODAL NOUVEAU PRODUIT ══════ */}
      {showAddModal && (
        <div style={{ position:"fixed", inset:0, background:"rgba(15,45,74,0.5)", zIndex:1000, display:"flex", alignItems:"center", justifyContent:"center", backdropFilter:"blur(3px)" }}
          onClick={e=>e.target===e.currentTarget&&setShowAddModal(false)}>
          <div style={{ background:"#fff", borderRadius:16, width:500, maxHeight:"88vh", overflowY:"auto", padding:26, boxShadow:"0 24px 80px rgba(0,0,0,0.2)" }}>
            <div style={{ display:"flex", justifyContent:"space-between", marginBottom:14 }}>
              <h3 style={{ margin:0, fontSize:15, fontWeight:800, color:COLORS.navy }}>+ Nouveau produit</h3>
              <button onClick={()=>setShowAddModal(false)} style={{ background:"none", border:"none", fontSize:18, cursor:"pointer", color:"#64748B" }}>✕</button>
            </div>
            <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:8, marginBottom:12 }}>
              {[["materiau","🧱 Matériaux"],["materiel","🔨 Matériels"]].map(([val,lbl])=>(
                <button key={val} onClick={()=>setNewProd(p=>({...p,categorie:val}))} style={{ padding:"10px", borderRadius:9, border:`2px solid ${newProd.categorie===val?COLORS.amber:"#E2E8F0"}`, background:newProd.categorie===val?"#FFFBEB":"#fff", cursor:"pointer", textAlign:"left", fontWeight:700, fontSize:12, color:newProd.categorie===val?COLORS.navy:"#64748B" }}>{lbl}</button>
              ))}
            </div>
            <div style={{ marginBottom:12 }}>
              <label style={{ fontSize:11, fontWeight:700, color:"#475569", display:"block", marginBottom:5 }}>Sélection rapide</label>
              <div style={{ display:"flex", flexWrap:"wrap", gap:4, maxHeight:72, overflowY:"auto" }}>
                {suggestions.map(s=>(
                  <button key={s} onClick={()=>{setSuggestion(s);setNewProd(p=>({...p,produit:s}));}} style={{ padding:"3px 9px", borderRadius:99, border:`1px solid ${newProd.produit===s?COLORS.amber:"#E2E8F0"}`, background:newProd.produit===s?"#FFFBEB":"#F8FAFC", color:newProd.produit===s?COLORS.navy:"#64748B", fontSize:10, cursor:"pointer" }}>{s}</button>
                ))}
              </div>
            </div>
            {[["Nom *","produit","text"],["Unité","unite","text"],["Stock initial","stock","number"],["Seuil mini","seuil","number"],["Chantier","chantier","text"]].map(([label,key,type])=>(
              <div key={key} style={{ marginBottom:9 }}>
                <label style={{ fontSize:11, fontWeight:600, color:"#475569", display:"block", marginBottom:3 }}>{label}</label>
                <input type={type} value={newProd[key]} onChange={e=>setNewProd(p=>({...p,[key]:e.target.value}))} style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12, outline:"none", boxSizing:"border-box" }} />
              </div>
            ))}
            <div style={{ display:"flex", justifyContent:"flex-end", gap:10, marginTop:8 }}>
              <button onClick={()=>setShowAddModal(false)} style={{ padding:"9px 18px", border:"1px solid #E2E8F0", borderRadius:8, background:"#fff", cursor:"pointer", fontSize:13, color:"#64748B", fontWeight:600 }}>Annuler</button>
              <button onClick={ajouterProduit} style={{ padding:"9px 22px", background:COLORS.amber, border:"none", borderRadius:8, color:"#fff", fontWeight:700, fontSize:13, cursor:"pointer" }}>Ajouter</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

// ─── ENTREPÔT CENTRAL ──────────────────────────────────────────────────
// Module dédié au Responsable Achats, Stock & Logistique : vue consolidée
// du matériel/matériaux rapatriés des chantiers (via "repli de chantier")
// et disponibles pour réaffectation vers un autre chantier.
function EntrepotPage() {
  const { transfertEntrepot } = useAppData();
  const [stocks] = useEntity('stocks');
  const [replis] = useEntity('replis');
  const [chantiersOptions] = useEntity('chantiers');
  const [search, setSearch] = useState("");
  const [filterCat, setFilterCat] = useState("Tous");
  const [showAffectModal, setShowAffectModal] = useState(false);
  const [affectForm, setAffectForm] = useState({ produit: "", quantite: "", chantier: "" });
  const [toast, setToast] = useState(null);

  const showToast = (msg, color = COLORS.green) => { setToast({ msg, color }); setTimeout(() => setToast(null), 3000); };

  const produitsEntrepot = stocks.filter(s => (s.stockEntrepot || 0) > 0);
  const filtered = produitsEntrepot.filter(s =>
    (filterCat === "Tous" || s.categorie === filterCat) &&
    s.produit.toLowerCase().includes(search.toLowerCase())
  );
  const totalQuantite = produitsEntrepot.reduce((a, s) => a + (s.stockEntrepot || 0), 0);
  const replisTries = [...replis].sort((a, b) => (a.id < b.id ? 1 : -1));
  const dernierRepli = replisTries[0];

  const ouvrirAffectation = (produit) => { setAffectForm({ produit: produit.produit, quantite: "", chantier: "" }); setShowAffectModal(true); };

  const confirmerAffectation = () => {
    const q = Number(affectForm.quantite);
    const prod = stocks.find(s => s.produit === affectForm.produit);
    const dispo = prod ? (prod.stockEntrepot || 0) : 0;
    if (!affectForm.chantier || !q || q <= 0) return;
    const qte = Math.min(q, dispo);
    transfertEntrepot(affectForm.produit, qte, affectForm.chantier);
    showToast(`${qte} × ${affectForm.produit} affecté(s) à ${affectForm.chantier}`);
    setShowAffectModal(false);
  };

  return (
    <div style={{ padding: "24px 28px" }}>
      <div style={{ marginBottom: 20 }}>
        <h1 style={{ margin: 0, fontSize: 22, fontWeight: 800, color: COLORS.navy }}>🏭 Entrepôt Central</h1>
        <div style={{ fontSize: 12, color: "#64748B", marginTop: 4 }}>Matériaux et matériels rapatriés des chantiers repliés — disponibles pour réaffectation avant tout nouvel achat.</div>
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "repeat(4,1fr)", gap: 14, marginBottom: 20 }}>
        {[
          { l: "Références en stock", v: produitsEntrepot.length, c: COLORS.navy, icon: "🏭" },
          { l: "Quantité totale", v: totalQuantite.toLocaleString("fr-FR"), c: COLORS.green, icon: "📦" },
          { l: "Replis enregistrés", v: replis.length, c: COLORS.lightBlue, icon: "🔄" },
          { l: "Dernier repli", v: dernierRepli ? dernierRepli.date : "—", c: COLORS.amber, icon: "🗓️" },
        ].map((k, i) => (
          <div key={i} style={{ background: "#fff", borderRadius: 12, padding: 18, boxShadow: "0 2px 12px rgba(0,0,0,0.06)", display: "flex", gap: 14, alignItems: "center" }}>
            <span style={{ fontSize: 26 }}>{k.icon}</span>
            <div>
              <div style={{ fontSize: 20, fontWeight: 800, color: k.c }}>{k.v}</div>
              <div style={{ fontSize: 11, color: "#64748B" }}>{k.l}</div>
            </div>
          </div>
        ))}
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "1.6fr 1fr", gap: 20 }}>
        <div>
          <div style={{ display: "flex", gap: 10, marginBottom: 14 }}>
            <input value={search} onChange={e => setSearch(e.target.value)} placeholder="Rechercher un produit…"
              style={{ flex: 1, padding: "10px 14px", border: "1px solid #E2E8F0", borderRadius: 8, fontSize: 13, outline: "none", background: "#fff" }} />
            <div style={{ display: "flex", gap: 6 }}>
              {["Tous", "materiau", "materiel"].map(c => (
                <button key={c} onClick={() => setFilterCat(c)} style={{
                  padding: "8px 14px", borderRadius: 8, border: "1px solid",
                  borderColor: filterCat === c ? COLORS.navy : "#E2E8F0",
                  background: filterCat === c ? COLORS.navy : "#fff",
                  color: filterCat === c ? "#fff" : "#64748B",
                  fontWeight: 600, fontSize: 12, cursor: "pointer"
                }}>{c === "Tous" ? "Tous" : CAT_LABEL[c]}</button>
              ))}
            </div>
          </div>

          <div style={{ background: "#fff", borderRadius: 12, boxShadow: "0 2px 12px rgba(0,0,0,0.06)", overflow: "hidden" }}>
            <div style={{ display: "grid", gridTemplateColumns: "2.2fr 1fr 1fr 1fr 1fr", padding: "12px 16px", background: "#F8FAFC", fontSize: 11, fontWeight: 700, color: "#64748B" }}>
              {["Produit", "Catégorie", "Unité", "Qté entrepôt", "Action"].map(h => <div key={h}>{h}</div>)}
            </div>
            {filtered.length === 0 && <div style={{ padding: 24, textAlign: "center", fontSize: 12, color: "#94A3B8" }}>Aucun produit en entrepôt pour le moment.</div>}
            {filtered.map(s => (
              <div key={s.produit} style={{ display: "grid", gridTemplateColumns: "2.2fr 1fr 1fr 1fr 1fr", padding: "12px 16px", borderTop: "1px solid #F1F5F9", alignItems: "center", fontSize: 12 }}>
                <div style={{ fontWeight: 600, color: "#334155" }}>{CAT_ICON[s.categorie]} {s.produit}</div>
                <div><Badge label={CAT_LABEL[s.categorie]} color={s.categorie === "materiau" ? COLORS.lightBlue : "#6366F1"} /></div>
                <div style={{ color: "#64748B" }}>{s.unite}</div>
                <div style={{ fontWeight: 800, color: COLORS.green }}>{s.stockEntrepot}</div>
                <div><button onClick={() => ouvrirAffectation(s)} style={{ padding: "6px 12px", background: "#F0F9FF", border: `1px solid ${COLORS.lightBlue}`, borderRadius: 8, color: COLORS.lightBlue, fontWeight: 700, fontSize: 11, cursor: "pointer" }}>Affecter →</button></div>
              </div>
            ))}
          </div>
        </div>

        <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
          <div style={{ background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 2px 12px rgba(0,0,0,0.06)" }}>
            <h4 style={{ margin: "0 0 12px", fontSize: 13, fontWeight: 700, color: COLORS.navy }}>Historique des replis</h4>
            {replisTries.length === 0 && <div style={{ fontSize: 12, color: "#94A3B8" }}>Aucun repli enregistré.</div>}
            {replisTries.slice(0, 6).map(r => (
              <div key={r.id} style={{ padding: "10px 0", borderBottom: "1px solid #F1F5F9" }}>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 3, gap: 8 }}>
                  <span style={{ fontSize: 12, fontWeight: 700, color: "#334155" }}>{r.chantier}</span>
                  <Badge label={r.statut} color={r.statut === "Clôturé" ? COLORS.green : COLORS.amber} />
                </div>
                <div style={{ fontSize: 10, color: "#94A3B8" }}>{r.date} · {r.commis} · {r.articles.length} référence(s)</div>
                {r.retourCaisse > 0 && <div style={{ fontSize: 10, color: COLORS.green, marginTop: 2 }}>💰 Retour caisse : {r.retourCaisse.toLocaleString("fr-FR")} FCFA</div>}
              </div>
            ))}
          </div>

          <div style={{ background: COLORS.navy, borderRadius: 12, padding: 20, color: "#fff" }}>
            <h4 style={{ margin: "0 0 10px", fontSize: 13, fontWeight: 700 }}>ℹ️ Fonctionnement</h4>
            <div style={{ fontSize: 11.5, lineHeight: 1.6, color: "rgba(255,255,255,0.85)" }}>
              À la clôture d'un chantier, le matériel restant est rapatrié ici via un « repli de chantier » (module Stocks → onglet Stocks → Repli). Il peut ensuite être réaffecté à un autre chantier depuis cette page, ce qui réduit d'autant les nouveaux achats fournisseurs.
            </div>
          </div>
        </div>
      </div>

      {showAffectModal && (
        <div style={{ position: "fixed", inset: 0, background: "rgba(15,45,74,0.5)", zIndex: 1000, display: "flex", alignItems: "center", justifyContent: "center", backdropFilter: "blur(3px)" }}
          onClick={e => e.target === e.currentTarget && setShowAffectModal(false)}>
          <div style={{ background: "#fff", borderRadius: 16, width: 420, padding: 26, boxShadow: "0 24px 80px rgba(0,0,0,0.2)" }}>
            <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 16 }}>
              <h3 style={{ margin: 0, fontSize: 16, fontWeight: 800, color: COLORS.navy }}>Affecter à un chantier</h3>
              <button onClick={() => setShowAffectModal(false)} style={{ background: "none", border: "none", fontSize: 18, cursor: "pointer", color: "#64748B" }}>✕</button>
            </div>
            <div style={{ marginBottom: 12 }}>
              <label style={{ fontSize: 12, fontWeight: 600, color: "#475569", display: "block", marginBottom: 4 }}>Produit</label>
              <div style={{ padding: "9px 12px", background: "#F8FAFC", borderRadius: 8, fontSize: 13, fontWeight: 700, color: COLORS.navy }}>{affectForm.produit}</div>
            </div>
            <div style={{ marginBottom: 12 }}>
              <label style={{ fontSize: 12, fontWeight: 600, color: "#475569", display: "block", marginBottom: 4 }}>Quantité à affecter (disponible : {(stocks.find(s => s.produit === affectForm.produit)?.stockEntrepot) || 0})</label>
              <input type="number" value={affectForm.quantite} onChange={e => setAffectForm(f => ({ ...f, quantite: e.target.value }))}
                style={{ width: "100%", padding: "9px 12px", border: "1px solid #E2E8F0", borderRadius: 8, fontSize: 13, outline: "none", boxSizing: "border-box" }} />
            </div>
            <div style={{ marginBottom: 18 }}>
              <label style={{ fontSize: 12, fontWeight: 600, color: "#475569", display: "block", marginBottom: 4 }}>Chantier destinataire</label>
              <select value={affectForm.chantier} onChange={e => setAffectForm(f => ({ ...f, chantier: e.target.value }))}
                style={{ width: "100%", padding: "9px 12px", border: "1px solid #E2E8F0", borderRadius: 8, fontSize: 13, outline: "none", background: "#fff", boxSizing: "border-box" }}>
                <option value="">— Sélectionner —</option>
                {chantiersOptions.map(c => <option key={c.id} value={c.nom}>{c.nom}</option>)}
              </select>
            </div>
            <div style={{ display: "flex", justifyContent: "flex-end", gap: 10 }}>
              <button onClick={() => setShowAffectModal(false)} style={{ padding: "9px 18px", border: "1px solid #E2E8F0", borderRadius: 8, background: "#fff", cursor: "pointer", fontSize: 13, color: "#64748B", fontWeight: 600 }}>Annuler</button>
              <button onClick={confirmerAffectation} style={{ padding: "9px 22px", background: COLORS.amber, border: "none", borderRadius: 8, color: "#fff", fontWeight: 700, fontSize: 13, cursor: "pointer" }}>Affecter</button>
            </div>
          </div>
        </div>
      )}

      {toast && (
        <div style={{ position: "fixed", bottom: 24, right: 24, background: toast.color, color: "#fff", padding: "12px 20px", borderRadius: 10, fontSize: 13, fontWeight: 700, boxShadow: "0 8px 24px rgba(0,0,0,0.2)", zIndex: 1100 }}>{toast.msg}</div>
      )}
    </div>
  );
}

function DepensesPage() {
  const { enregistrerDepense } = useAppData();
  const [depenses, setDepenses] = useEntity('depenses');
  const [chantiersOptions] = useEntity('chantiers');
  const [showModal, setShowModal] = useState(false);
  const [filterCat, setFilterCat] = useState("Tous");
  const [form, setForm] = useState({ date:"", libelle:"", categorie:"Matériaux", montant:"", chantier:"", statut:"En attente" });
  const [toast, setToast] = useState(null);

  const CATEGORIES = ["Matériaux","Main d'œuvre","Matériel","Transport","Maintenance","Sous-traitance","Divers"];
  const CAT_COLORS = { "Matériaux":COLORS.lightBlue, "Main d'œuvre":COLORS.amber, "Matériel":"#8B5CF6", "Transport":COLORS.green, "Maintenance":COLORS.red, "Sous-traitance":"#EC4899", "Divers":"#94A3B8" };

  const showToast = (msg) => { setToast(msg); setTimeout(()=>setToast(null), 2500); };

  const enregistrer = () => {
    if (!form.libelle.trim() || !form.montant) return;
    const today = new Date().toLocaleDateString("fr-FR",{day:"2-digit",month:"2-digit",year:"2-digit"});
    enregistrerDepense({ ...form, date: form.date || today, montant:Number(form.montant) });
    showToast("Dépense enregistrée !");
    setForm({ date:"", libelle:"", categorie:"Matériaux", montant:"", chantier:"", statut:"En attente" });
    setShowModal(false);
  };

  return (
    <div style={{ padding:"24px 28px" }}>
      {toast && <div style={{ position:"fixed", top:24, right:24, background:COLORS.green, color:"#fff", padding:"12px 20px", borderRadius:10, fontSize:13, fontWeight:700, zIndex:2000, boxShadow:"0 8px 24px rgba(0,0,0,0.15)" }}>✅ {toast}</div>}

      <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:20 }}>
        <h1 style={{ margin:0, fontSize:22, fontWeight:800, color:COLORS.navy }}>Dépenses</h1>
        <button onClick={()=>setShowModal(true)} style={{ background:COLORS.amber, color:"#fff", border:"none", borderRadius:8, padding:"10px 20px", fontWeight:700, cursor:"pointer", fontSize:13 }}>+ Enregistrer dépense</button>
      </div>

      <div style={{ display:"grid", gridTemplateColumns:"repeat(4,1fr)", gap:12, marginBottom:20 }}>
        {[
          { l:"Total filtré", v:formatFCFA(total), c:COLORS.navy },
          { l:"Validé", v:formatFCFA(valide), c:COLORS.green },
          { l:"En attente", v:formatFCFA(enAttente), c:COLORS.amber },
          { l:"Nb opérations", v:filtered.length, c:COLORS.lightBlue },
        ].map((k,i) => (
          <div key={i} style={{ background:"#fff", borderRadius:10, padding:"16px 18px", boxShadow:"0 2px 12px rgba(0,0,0,0.06)", borderLeft:`4px solid ${k.c}` }}>
            <div style={{ fontSize:17, fontWeight:800, color:k.c }}>{k.v}</div>
            <div style={{ fontSize:11, color:"#64748B", marginTop:2 }}>{k.l}</div>
          </div>
        ))}
      </div>

      <div style={{ display:"grid", gridTemplateColumns:"2fr 1fr", gap:16, marginBottom:20 }}>
        {/* Table */}
        <div>
          {/* Category filters */}
          <div style={{ display:"flex", gap:6, marginBottom:12, flexWrap:"wrap" }}>
            {["Tous",...CATEGORIES].map(c => (
              <button key={c} onClick={()=>setFilterCat(c)} style={{ padding:"6px 12px", borderRadius:99, border:"1px solid", borderColor:filterCat===c?(CAT_COLORS[c]||COLORS.navy):"#E2E8F0", background:filterCat===c?(CAT_COLORS[c]||COLORS.navy)+"15":"#fff", color:filterCat===c?(CAT_COLORS[c]||COLORS.navy):"#64748B", fontWeight:600, fontSize:11, cursor:"pointer" }}>{c}</button>
            ))}
          </div>
          <div style={{ background:"#fff", borderRadius:12, overflow:"hidden", boxShadow:"0 2px 12px rgba(0,0,0,0.06)" }}>
            <div style={{ display:"grid", gridTemplateColumns:"0.7fr 2fr 1fr 1fr 1fr", background:"#F8FAFC", padding:"11px 14px", borderBottom:"1px solid #E2E8F0" }}>
              {["Date","Libellé","Montant","Chantier","Action"].map((h,i)=>(
                <div key={i} style={{ fontSize:10, fontWeight:700, color:"#94A3B8", textTransform:"uppercase", letterSpacing:0.5 }}>{h}</div>
              ))}
            </div>
            {filtered.length===0 && <div style={{ padding:"30px", textAlign:"center", color:"#94A3B8", fontSize:13 }}>Aucune dépense pour ce filtre.</div>}
            {filtered.map((d,i) => (
              <div key={i} style={{ display:"grid", gridTemplateColumns:"0.7fr 2fr 1fr 1fr 1fr", padding:"11px 14px", borderBottom:"1px solid #F1F5F9", alignItems:"center", background:i%2===0?"#fff":"#FAFBFC" }}>
                <div style={{ fontSize:11, color:"#94A3B8" }}>{d.date}</div>
                <div>
                  <div style={{ fontSize:12, fontWeight:600, color:"#334155" }}>{d.libelle}</div>
                  <span style={{ fontSize:10, background:(CAT_COLORS[d.categorie]||"#888")+"20", color:CAT_COLORS[d.categorie]||"#888", padding:"1px 6px", borderRadius:99, fontWeight:700 }}>{d.categorie}</span>
                </div>
                <div style={{ fontSize:13, fontWeight:700, color:COLORS.navy }}>{formatFCFA(d.montant)}</div>
                <div style={{ fontSize:11, color:"#64748B", overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{d.chantier}</div>
                <div>
                  {d.statut==="En attente"
                    ? <button onClick={()=>validerDepense(depenses.indexOf(d))} style={{ background:COLORS.green+"15", border:`1px solid ${COLORS.green}40`, color:COLORS.green, borderRadius:6, padding:"4px 10px", fontSize:11, fontWeight:700, cursor:"pointer" }}>Valider</button>
                    : <Badge label="Validé" color={COLORS.green} />
                  }
                </div>
              </div>
            ))}
          </div>
        </div>

        {/* Category bar chart */}
        <div style={{ background:"#fff", borderRadius:12, padding:20, boxShadow:"0 2px 12px rgba(0,0,0,0.06)" }}>
          <h3 style={{ margin:"0 0 16px", fontSize:14, fontWeight:700, color:COLORS.navy }}>Répartition par catégorie</h3>
          {catTotals.map((c,i) => (
            <div key={i} style={{ marginBottom:12 }}>
              <div style={{ display:"flex", justifyContent:"space-between", marginBottom:4 }}>
                <span style={{ fontSize:11, fontWeight:600, color:"#475569" }}>{c.cat}</span>
                <span style={{ fontSize:11, fontWeight:700, color:CAT_COLORS[c.cat]||"#888" }}>{formatFCFA(c.total)}</span>
              </div>
              <ProgressBar value={(c.total/maxCat)*100} color={CAT_COLORS[c.cat]||"#888"} height={7} />
            </div>
          ))}
          <div style={{ marginTop:16, padding:"12px 14px", background:COLORS.navy, borderRadius:8, color:"#fff" }}>
            <div style={{ fontSize:11, color:"rgba(255,255,255,0.5)" }}>Total toutes catégories</div>
            <div style={{ fontSize:18, fontWeight:800, color:COLORS.amber }}>{formatFCFA(depenses.reduce((a,d)=>a+d.montant,0))}</div>
          </div>
        </div>
      </div>

      {/* Add depense modal */}
      {showModal && (
        <div style={{ position:"fixed", inset:0, background:"rgba(15,45,74,0.5)", zIndex:1000, display:"flex", alignItems:"center", justifyContent:"center", backdropFilter:"blur(3px)" }}
          onClick={e=>e.target===e.currentTarget&&setShowModal(false)}>
          <div style={{ background:"#fff", borderRadius:16, width:500, padding:28, boxShadow:"0 24px 80px rgba(0,0,0,0.2)" }}>
            <div style={{ display:"flex", justifyContent:"space-between", marginBottom:20 }}>
              <h3 style={{ margin:0, fontSize:16, fontWeight:800, color:COLORS.navy }}>💸 Nouvelle dépense</h3>
              <button onClick={()=>setShowModal(false)} style={{ background:"none", border:"none", fontSize:18, cursor:"pointer", color:"#64748B" }}>✕</button>
            </div>
            <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:12 }}>
              {[["Libellé","libelle","text"],["Montant (FCFA)","montant","number"],["Date","date","date"]].map(([l,k,t])=>(
                <div key={k} style={{ gridColumn: k==="libelle"?"1/3":"auto" }}>
                  <label style={{ fontSize:12, fontWeight:600, color:"#475569", display:"block", marginBottom:4 }}>{l}</label>
                  <input type={t} value={form[k]} onChange={e=>setForm(f=>({...f,[k]:e.target.value}))}
                    style={{ width:"100%", padding:"9px 12px", border:"1px solid #E2E8F0", borderRadius:8, fontSize:13, outline:"none", boxSizing:"border-box" }}
                    onFocus={e=>e.target.style.borderColor=COLORS.amber} onBlur={e=>e.target.style.borderColor="#E2E8F0"} />
                </div>
              ))}
              <div>
                <label style={{ fontSize:12, fontWeight:600, color:"#475569", display:"block", marginBottom:4 }}>Catégorie</label>
                <select value={form.categorie} onChange={e=>setForm(f=>({...f,categorie:e.target.value}))}
                  style={{ width:"100%", padding:"9px 12px", border:"1px solid #E2E8F0", borderRadius:8, fontSize:13, outline:"none", background:"#fff", boxSizing:"border-box" }}>
                  {CATEGORIES.map(c=><option key={c}>{c}</option>)}
                </select>
              </div>
              <div>
                <label style={{ fontSize:12, fontWeight:600, color:"#475569", display:"block", marginBottom:4 }}>Chantier</label>
                <select value={form.chantier} onChange={e=>setForm(f=>({...f,chantier:e.target.value}))}
                  style={{ width:"100%", padding:"9px 12px", border:"1px solid #E2E8F0", borderRadius:8, fontSize:13, outline:"none", background:"#fff", boxSizing:"border-box" }}>
                  <option value="">— Choisir —</option>
                  <option value="Multi">Multi-chantiers</option>
                  {chantiersOptions.map(c=><option key={c.nom} value={c.nom}>{c.nom}</option>)}
                </select>
              </div>
            </div>
            {form.montant && <div style={{ background:COLORS.amber+"15", border:`1px solid ${COLORS.amber}40`, borderRadius:8, padding:"9px 14px", marginTop:12, fontSize:13, fontWeight:700, color:COLORS.navy }}>
              💰 {Number(form.montant).toLocaleString("fr-FR")} FCFA
            </div>}
            <div style={{ display:"flex", justifyContent:"flex-end", gap:10, marginTop:18 }}>
              <button onClick={()=>setShowModal(false)} style={{ padding:"9px 18px", border:"1px solid #E2E8F0", borderRadius:8, background:"#fff", cursor:"pointer", fontSize:13, fontWeight:600, color:"#64748B" }}>Annuler</button>
              <button onClick={enregistrer} style={{ padding:"9px 22px", background:COLORS.amber, border:"none", borderRadius:8, color:"#fff", fontWeight:700, fontSize:13, cursor:"pointer" }}>Enregistrer</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

function HSEPage() {
  const { signalerHSE } = useAppData();
  const [hse] = useEntity('hse');
  const [chantiersOptions] = useEntity('chantiers');
  const [showForm, setShowForm] = useState(false);
  const [form, setForm] = useState({ type: "Incident", gravite: "Mineur", description: "", chantier: "", statut: "En cours" });

  const thisMonth = new Date().getMonth();
  const incidentsMois = hse.filter(h => h.type === "Incident").length;
  const nonConformites = hse.filter(h => h.type === "Non-conformité").length;
  const auditsCompletes = hse.filter(h => h.type === "Audit" && h.statut === "Complété").length;
  const actionsCorrectives = hse.filter(h => h.statut === "Action corrective" || h.statut === "En cours").length;

  const submit = () => {
    if (!form.description.trim() || !form.chantier) return;
    signalerHSE({ ...form, date: new Date().toLocaleDateString("fr-FR", { day: "2-digit", month: "2-digit" }) });
    setForm({ type: "Incident", gravite: "Mineur", description: "", chantier: "", statut: "En cours" });
    setShowForm(false);
  };

  return (
    <div style={{ padding: "24px 28px" }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
        <h1 style={{ margin: 0, fontSize: 22, fontWeight: 800, color: COLORS.navy }}>Qualité & Sécurité (HSE)</h1>
        <button onClick={() => setShowForm(true)} style={{ background: COLORS.amber, color: "#fff", border: "none", borderRadius: 8, padding: "10px 20px", fontWeight: 700, cursor: "pointer", fontSize: 13 }}>+ Signaler incident</button>
      </div>

      {showForm && (
        <div style={{ position: "fixed", inset: 0, background: "rgba(15,45,74,0.5)", zIndex: 1000, display: "flex", alignItems: "center", justifyContent: "center" }}
          onClick={e => e.target === e.currentTarget && setShowForm(false)}>
          <div style={{ background: "#fff", borderRadius: 14, padding: 28, width: 460, boxShadow: "0 20px 60px rgba(0,0,0,0.2)" }}>
            <div style={{ fontSize: 16, fontWeight: 800, color: COLORS.navy, marginBottom: 18 }}>🦺 Signaler un événement HSE</div>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12, marginBottom: 12 }}>
              <div>
                <label style={{ fontSize: 12, fontWeight: 600, color: "#475569", display: "block", marginBottom: 4 }}>Type</label>
                <select value={form.type} onChange={e => setForm(f => ({ ...f, type: e.target.value }))} style={{ width: "100%", padding: "9px 12px", border: "1px solid #E2E8F0", borderRadius: 8, fontSize: 13 }}>
                  {["Incident", "Observation", "Non-conformité", "Audit"].map(t => <option key={t}>{t}</option>)}
                </select>
              </div>
              <div>
                <label style={{ fontSize: 12, fontWeight: 600, color: "#475569", display: "block", marginBottom: 4 }}>Gravité</label>
                <select value={form.gravite} onChange={e => setForm(f => ({ ...f, gravite: e.target.value }))} style={{ width: "100%", padding: "9px 12px", border: "1px solid #E2E8F0", borderRadius: 8, fontSize: 13 }}>
                  {["Faible", "Mineur", "Modéré", "Élevé"].map(g => <option key={g}>{g}</option>)}
                </select>
              </div>
            </div>
            <div style={{ marginBottom: 12 }}>
              <label style={{ fontSize: 12, fontWeight: 600, color: "#475569", display: "block", marginBottom: 4 }}>Chantier concerné</label>
              <select value={form.chantier} onChange={e => setForm(f => ({ ...f, chantier: e.target.value }))} style={{ width: "100%", padding: "9px 12px", border: "1px solid #E2E8F0", borderRadius: 8, fontSize: 13 }}>
                <option value="">— Sélectionner —</option>
                {chantiersOptions.map(c => <option key={c.nom} value={c.nom}>{c.nom}</option>)}
              </select>
            </div>
            <div style={{ marginBottom: 16 }}>
              <label style={{ fontSize: 12, fontWeight: 600, color: "#475569", display: "block", marginBottom: 4 }}>Description</label>
              <textarea value={form.description} onChange={e => setForm(f => ({ ...f, description: e.target.value }))} rows={3}
                style={{ width: "100%", padding: "9px 12px", border: "1px solid #E2E8F0", borderRadius: 8, fontSize: 13, fontFamily: "inherit", boxSizing: "border-box" }} />
            </div>
            <div style={{ display: "flex", gap: 10 }}>
              <button onClick={() => setShowForm(false)} style={{ flex: 1, padding: "10px", border: "1px solid #E2E8F0", borderRadius: 8, background: "#fff", cursor: "pointer", fontWeight: 600, color: "#64748B" }}>Annuler</button>
              <button onClick={submit} style={{ flex: 1, padding: "10px", background: COLORS.red, border: "none", borderRadius: 8, color: "#fff", fontWeight: 700, cursor: "pointer" }}>Signaler</button>
            </div>
          </div>
        </div>
      )}

      <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 12, marginBottom: 20 }}>
        {[
          { l: "Incidents enregistrés", v: String(incidentsMois), c: COLORS.red, icon: "⚠️" },
          { l: "Non-conformités", v: String(nonConformites), c: COLORS.amber, icon: "🔍" },
          { l: "Audits complétés", v: String(auditsCompletes), c: COLORS.green, icon: "✅" },
          { l: "Actions en cours", v: String(actionsCorrectives), c: COLORS.lightBlue, icon: "🔧" },
        ].map((k, i) => (
          <div key={i} style={{ background: "#fff", borderRadius: 12, padding: 18, boxShadow: "0 2px 12px rgba(0,0,0,0.06)", display: "flex", gap: 12, alignItems: "center", borderLeft: `4px solid ${k.c}` }}>
            <span style={{ fontSize: 26 }}>{k.icon}</span>
            <div>
              <div style={{ fontSize: 24, fontWeight: 800, color: k.c }}>{k.v}</div>
              <div style={{ fontSize: 11, color: "#64748B" }}>{k.l}</div>
            </div>
          </div>
        ))}
      </div>

      <div style={{ background: "#fff", borderRadius: 12, overflow: "hidden", boxShadow: "0 2px 12px rgba(0,0,0,0.06)" }}>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1.5fr 1fr 2fr 2fr 1.5fr", background: "#F8FAFC", padding: "12px 16px", borderBottom: "1px solid #E2E8F0" }}>
          {["Date", "Type", "Gravité", "Description", "Chantier", "Statut"].map((h, i) => (
            <div key={i} style={{ fontSize: 11, fontWeight: 700, color: "#94A3B8", textTransform: "uppercase", letterSpacing: 0.5 }}>{h}</div>
          ))}
        </div>
        {hse.map((h, i) => {
          const gravCols = { Faible: COLORS.green, Mineur: COLORS.amber, Modéré: "#F97316", Élevé: COLORS.red, "—": "#94A3B8" };
          const statCols = { "Résolu": COLORS.green, "En cours": COLORS.amber, "Action corrective": COLORS.lightBlue, "Complété": COLORS.green };
          return (
            <div key={i} style={{ display: "grid", gridTemplateColumns: "1fr 1.5fr 1fr 2fr 2fr 1.5fr", padding: "13px 16px", borderBottom: "1px solid #F1F5F9", alignItems: "center" }}>
              <div style={{ fontSize: 12, color: "#94A3B8" }}>{h.date}</div>
              <div style={{ fontSize: 12, fontWeight: 600, color: "#334155" }}>{h.type}</div>
              <Badge label={h.gravite} color={gravCols[h.gravite] || "#888"} />
              <div style={{ fontSize: 12, color: "#64748B" }}>{h.description}</div>
              <div style={{ fontSize: 12, color: "#64748B" }}>{h.chantier}</div>
              <Badge label={h.statut} color={statCols[h.statut] || "#888"} />
            </div>
          );
        })}
      </div>
    </div>
  );
}

function RapportsPage() {
  const { state } = useAppData();
  const now = useNow(30000);
  const { chantiers, depenses, hse } = state;
  const enCours = chantiers.filter(c => c.statut === "En cours").length;
  const caFacture = depenses.reduce((a, d) => a + d.montant, 0);
  const avgAvancement = chantiers.length ? Math.round(chantiers.reduce((a, c) => a + c.avancement, 0) / chantiers.length) : 0;
  const incidents = hse.filter(h => h.type === "Incident").length;

  return (
    <div style={{ padding: "24px 28px" }}>
      <h1 style={{ margin: "0 0 20px", fontSize: 22, fontWeight: 800, color: COLORS.navy }}>Rapports & Analyses</h1>

      <div style={{ display: "grid", gridTemplateColumns: "repeat(3, 1fr)", gap: 16, marginBottom: 24 }}>
        {[
          { titre: "Rapport Journalier", desc: "Avancement quotidien par chantier", icon: "📋", color: COLORS.lightBlue },
          { titre: "Rapport Financier", desc: "Dépenses, budgets et rentabilité", icon: "💰", color: COLORS.green },
          { titre: "Rapport HSE", desc: "Incidents, audits, conformité", icon: "🦺", color: COLORS.amber },
          { titre: "Rapport DQE", desc: "Quantités exécutées vs prévisionnel", icon: "📐", color: "#8B5CF6" },
          { titre: "Rapport Équipes", desc: "Présence, productivité, pointage", icon: "👷", color: COLORS.navy },
          { titre: "Rapport Direction", desc: "Synthèse exécutive mensuelle", icon: "📊", color: COLORS.red },
        ].map((r, i) => (
          <div key={i} style={{ background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 2px 12px rgba(0,0,0,0.06)", cursor: "pointer", border: "1px solid transparent", transition: "border-color 0.2s" }}
            onMouseEnter={e => e.currentTarget.style.borderColor = r.color}
            onMouseLeave={e => e.currentTarget.style.borderColor = "transparent"}>
            <div style={{ display: "flex", gap: 12, alignItems: "flex-start", marginBottom: 12 }}>
              <div style={{ width: 44, height: 44, borderRadius: 10, background: r.color + "15", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>{r.icon}</div>
              <div>
                <div style={{ fontSize: 14, fontWeight: 700, color: COLORS.navy }}>{r.titre}</div>
                <div style={{ fontSize: 11, color: "#94A3B8", marginTop: 2 }}>{r.desc}</div>
              </div>
            </div>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
              <span style={{ fontSize: 11, color: "#94A3B8" }}>Données à jour au {now.toLocaleDateString("fr-FR")} {now.toLocaleTimeString("fr-FR", { hour: "2-digit", minute: "2-digit" })}</span>
              <button style={{ background: r.color, color: "#fff", border: "none", borderRadius: 6, padding: "5px 12px", fontSize: 11, fontWeight: 700, cursor: "pointer" }}>Générer</button>
            </div>
          </div>
        ))}
      </div>

      {/* Summary financier */}
      <div style={{ background: COLORS.navy, borderRadius: 16, padding: 28, color: "#fff" }}>
        <h3 style={{ margin: "0 0 20px", fontSize: 16, fontWeight: 700 }}>📊 Synthèse Directeur — {now.toLocaleDateString("fr-FR", { month: "long", year: "numeric" })}</h3>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 16 }}>
          {[
            { l: "Chantiers actifs", v: String(chantiers.filter(c => c.statut !== "Clôture").length), sub: `dont ${enCours} En cours` },
            { l: "Dépenses cumulées", v: formatFCFA(caFacture), sub: `${depenses.length} opérations` },
            { l: "Taux avancement moyen", v: `${avgAvancement}%`, sub: `sur ${chantiers.length} chantiers` },
            { l: "Incidents cumulés", v: String(incidents), sub: "Objectif : 0" },
          ].map((s, i) => (
            <div key={i} style={{ background: "rgba(255,255,255,0.08)", borderRadius: 10, padding: 16 }}>
              <div style={{ fontSize: 11, color: "rgba(255,255,255,0.5)", marginBottom: 4 }}>{s.l}</div>
              <div style={{ fontSize: 26, fontWeight: 800, color: COLORS.amber }}>{s.v}</div>
              <div style={{ fontSize: 11, color: "rgba(255,255,255,0.6)" }}>{s.sub}</div>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}

function NotificationsPage() {
  const [notifications, setNotifications] = useEntity('notifications');
  useNow(15000); // force un re-rendu périodique pour rafraîchir les horodatages relatifs

  const dismiss = (id) => setNotifications(ns => ns.filter(n => n.id !== id));

  return (
    <div style={{ padding: "24px 28px", maxWidth: 700 }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
        <h1 style={{ margin: 0, fontSize: 22, fontWeight: 800, color: COLORS.navy }}>Notifications</h1>
        {notifications.length > 0 && (
          <button onClick={() => setNotifications([])} style={{ background: "none", border: "1px solid #E2E8F0", borderRadius: 8, padding: "7px 14px", fontSize: 12, fontWeight: 600, color: "#64748B", cursor: "pointer" }}>Tout effacer</button>
        )}
      </div>
      <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
        {notifications.length === 0 && (
          <div style={{ textAlign: "center", color: "#94A3B8", padding: 40, fontSize: 13 }}>Aucune notification.</div>
        )}
        {notifications.map((n) => {
          const icons = { alerte: "⚠️", info: "ℹ️", success: "✅" };
          const bg = { alerte: "#FFF5F5", info: "#EFF6FF", success: "#F0FDF4" };
          const bdr = { alerte: COLORS.red, info: COLORS.lightBlue, success: COLORS.green };
          return (
            <div key={n.id} style={{ background: bg[n.type], borderRadius: 10, padding: "14px 18px", borderLeft: `4px solid ${bdr[n.type]}`, display: "flex", gap: 12, alignItems: "flex-start" }}>
              <span style={{ fontSize: 20 }}>{icons[n.type]}</span>
              <div style={{ flex: 1 }}>
                <div style={{ fontSize: 13, fontWeight: 600, color: "#334155" }}>{n.msg}</div>
                <div style={{ fontSize: 11, color: "#94A3B8", marginTop: 4 }}>{timeAgo(n.ts)}</div>
              </div>
              <button onClick={() => dismiss(n.id)} style={{ background: "none", border: "none", color: "#94A3B8", cursor: "pointer", fontSize: 16 }}>✕</button>
            </div>
          );
        })}
      </div>
    </div>
  );
}


// ─── ALERTES & SEUILS — paramétrage centralisé des seuils utilisateur ──
function ToggleSwitch({ checked, onChange }) {
  return (
    <div onClick={() => onChange(!checked)} style={{
      width: 40, height: 22, borderRadius: 99, cursor: "pointer",
      background: checked ? COLORS.green : "#CBD5E1", position: "relative", transition: "background 0.2s", flexShrink: 0,
    }}>
      <div style={{
        width: 18, height: 18, borderRadius: "50%", background: "#fff", position: "absolute", top: 2,
        left: checked ? 20 : 2, transition: "left 0.2s", boxShadow: "0 1px 3px rgba(0,0,0,0.2)",
      }} />
    </div>
  );
}

function AlertesSeuilsPage() {
  const { state, updateSeuilGlobal, updateSeuilActif, updateSeuilChantierBudget, updateSeuilStock, updateSeuilStockPourcentage, updateAlerteChantier, updateSeuilChantierType, updateSeuilChantierMontant, updateSeuilPlanningJours } = useAppData();
  const [search, setSearch] = useState("");
  const seuils = state.seuils;

  const stocksFiltres = state.stocks.filter(s => s.produit.toLowerCase().includes(search.toLowerCase()));
  const chantiersHorsSeuil = state.chantiers.filter(c => chantierSeuilDepasse(c, state).depasse).length;
  const stocksHorsSeuil = state.stocks.filter(s => s.statut === "Alerte").length;
  const tachesEnRetard = (state.planning || []).filter(tacheEnRetard).length;
  const tachesProches = (state.planning || []).filter(t => tacheEcheanceProche(t, seuils.planningJours ?? 5)).length;

  return (
    <div style={{ padding: "24px 28px", maxWidth: 980 }}>
      <div style={{ marginBottom: 20, display: "flex", justifyContent: "space-between", alignItems: "flex-start", gap: 16 }}>
        <div>
          <h1 style={{ margin: 0, fontSize: 22, fontWeight: 800, color: COLORS.navy }}>🚨 Alertes & Seuils</h1>
          <p style={{ margin: "6px 0 0", fontSize: 13, color: "#64748B" }}>
            Paramétrez ici les seuils qui déclenchent automatiquement une notification — et un signal sonore (3x2 bips) — sur la consommation du budget et l'état des stocks.
          </p>
        </div>
        <div style={{ background: "#fff", borderRadius: 10, padding: "12px 16px", boxShadow: "0 2px 12px rgba(0,0,0,0.06)", minWidth: 200, flexShrink: 0 }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
            <span style={{ fontSize: 12, fontWeight: 600, color: COLORS.navy }}>🔊 Son des alertes</span>
            <ToggleSwitch checked={seuils.sonActif !== false} onChange={v => updateSeuilActif("sonActif", v)} />
          </div>
          <div style={{ fontSize: 10, color: "#94A3B8", marginTop: 4 }}>3 paires de bips (6 au total) à chaque alerte</div>
          <button onClick={playAlertBeep} style={{ marginTop: 10, width: "100%", padding: "7px 0", border: `1px solid ${COLORS.lightBlue}`, borderRadius: 8, background: "#fff", color: COLORS.lightBlue, fontSize: 12, fontWeight: 700, cursor: "pointer" }}>▶️ Tester le son</button>
        </div>
      </div>

      {/* Résumé */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(5,1fr)", gap: 12, marginBottom: 22 }}>
        {[
          { l: "Seuil budget global", v: `${seuils.budget}%`, c: COLORS.amber },
          { l: "Chantiers en alerte", v: chantiersHorsSeuil, c: COLORS.red },
          { l: "Produits en alerte", v: stocksHorsSeuil, c: COLORS.red },
          { l: "Tâches en retard", v: tachesEnRetard, c: COLORS.red },
          { l: "Alertes actives", v: `${(seuils.budgetActif !== false ? 1 : 0) + (seuils.stockActif !== false ? 1 : 0) + (seuils.planningActif !== false ? 1 : 0)}/3`, c: COLORS.green },
        ].map((k, i) => (
          <div key={i} style={{ background: "#fff", borderRadius: 10, padding: "14px 18px", boxShadow: "0 2px 12px rgba(0,0,0,0.06)", borderLeft: `4px solid ${k.c}` }}>
            <div style={{ fontSize: 20, fontWeight: 800, color: k.c }}>{k.v}</div>
            <div style={{ fontSize: 11, color: "#64748B", marginTop: 2 }}>{k.l}</div>
          </div>
        ))}
      </div>

      {/* Bloc Budget */}
      <div style={{ background: "#fff", borderRadius: 12, padding: 22, boxShadow: "0 2px 12px rgba(0,0,0,0.06)", marginBottom: 18 }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 6 }}>
          <h3 style={{ margin: 0, fontSize: 14, fontWeight: 700, color: COLORS.navy }}>💰 Alertes de consommation budget</h3>
          <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
            <span style={{ fontSize: 12, color: "#64748B" }}>{seuils.budgetActif !== false ? "Activées" : "Désactivées"}</span>
            <ToggleSwitch checked={seuils.budgetActif !== false} onChange={v => updateSeuilActif("budgetActif", v)} />
          </div>
        </div>
        <p style={{ fontSize: 12, color: "#94A3B8", margin: "0 0 16px" }}>
          Une alerte est envoyée quand un chantier atteint ce pourcentage de consommation de son budget alloué.
        </p>

        <div style={{ opacity: seuils.budgetActif !== false ? 1 : 0.45, pointerEvents: seuils.budgetActif !== false ? "auto" : "none" }}>
          <div style={{ marginBottom: 18 }}>
            <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 6 }}>
              <span style={{ fontSize: 12, fontWeight: 600, color: COLORS.navy }}>Seuil global par défaut</span>
              <span style={{ fontSize: 14, fontWeight: 800, color: COLORS.navy }}>{seuils.budget}%</span>
            </div>
            <input type="range" min={10} max={100} step={5} value={seuils.budget}
              onChange={e => updateSeuilGlobal(e.target.value)}
              style={{ width: "100%", accentColor: COLORS.amber, cursor: "pointer" }} />
          </div>

          <div style={{ borderTop: "1px solid #F1F5F9", paddingTop: 14 }}>
            <div style={{ fontSize: 12, fontWeight: 600, color: COLORS.navy, marginBottom: 10 }}>Seuils personnalisés par chantier</div>
            <div style={{ display: "grid", gridTemplateColumns: "1.6fr 0.9fr 0.9fr 1.3fr 0.8fr 0.7fr 1.2fr", padding: "0 4px 8px", fontSize: 11, fontWeight: 700, color: "#94A3B8", textTransform: "uppercase", letterSpacing: 0.5 }}>
              <div>Chantier</div><div>Budget prévu</div><div>Consommé</div><div>Seuil (montant)</div><div>% du budget</div><div>Alerte</div><div></div>
            </div>
            {state.chantiers.map(c => {
              const ratio = ratioBudget(c);
              const seuilC = seuilBudgetOf(c, state);
              const info = chantierSeuilDepasse(c, state);
              const over = info.depasse;
              const montantAffiche = c.seuilBudgetMontant ?? Math.round(c.budget * seuilC / 100);
              const pctAffiche = c.budget > 0 ? Math.max(0, Math.min(100, Math.round((montantAffiche / c.budget) * 100))) : seuilC;
              return (
                <div key={c.id} style={{ display: "grid", gridTemplateColumns: "1.6fr 0.9fr 0.9fr 1.3fr 0.8fr 0.7fr 1.2fr", alignItems: "center", padding: "9px 4px", borderBottom: "1px solid #F1F5F9", opacity: c.alerteActive !== false ? 1 : 0.5 }}>
                  <div style={{ fontSize: 12, fontWeight: 600, color: "#334155", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{c.nom}</div>
                  <div style={{ fontSize: 12, fontWeight: 700, color: COLORS.navy }}>{c.budget} M</div>
                  <div style={{ fontSize: 12, fontWeight: 700, color: over ? COLORS.red : COLORS.green }}>{ratio}% · {c.depense}M</div>
                  <div style={{ display: "flex", alignItems: "center", gap: 4 }}>
                    <input type="number" min={0} value={montantAffiche} disabled={c.alerteActive === false}
                      placeholder={`${Math.round(c.budget * 0.8)}`}
                      onChange={e => updateSeuilChantierMontant(c.id, e.target.value)}
                      style={{ width: 76, padding: "4px 6px", border: "1px solid #E2E8F0", borderRadius: 6, fontSize: 12, outline: "none" }} />
                    <span style={{ fontSize: 10, color: "#94A3B8" }}>M FCFA</span>
                  </div>
                  <div style={{ fontSize: 12, fontWeight: 700, color: COLORS.amber }}>{pctAffiche}%</div>
                  <ToggleSwitch checked={c.alerteActive !== false} onChange={v => updateAlerteChantier(c.id, v)} />
                  <div>
                    {c.seuilBudgetMontant != null && (
                      <span style={{ fontSize: 11, color: COLORS.lightBlue, cursor: "pointer", fontWeight: 600 }} onClick={() => updateSeuilChantierMontant(c.id, "")}>
                        Réinitialiser
                      </span>
                    )}
                    {over && c.alerteActive !== false && <Badge label="⚠️ Dépassé" color={COLORS.red} />}
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      </div>

      {/* Bloc Stock */}
      <div style={{ background: "#fff", borderRadius: 12, padding: 22, boxShadow: "0 2px 12px rgba(0,0,0,0.06)" }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 6 }}>
          <h3 style={{ margin: 0, fontSize: 14, fontWeight: 700, color: COLORS.navy }}>📦 Alertes de seuil stock</h3>
          <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
            <span style={{ fontSize: 12, color: "#64748B" }}>{seuils.stockActif !== false ? "Activées" : "Désactivées"}</span>
            <ToggleSwitch checked={seuils.stockActif !== false} onChange={v => updateSeuilActif("stockActif", v)} />
          </div>
        </div>
        <p style={{ fontSize: 12, color: "#94A3B8", margin: "0 0 14px" }}>
          Chaque produit a son propre seuil minimum (réapprovisionnement). Une alerte est envoyée dès que le stock passe sous ce seuil.
        </p>

        <div style={{ opacity: seuils.stockActif !== false ? 1 : 0.45, pointerEvents: seuils.stockActif !== false ? "auto" : "none" }}>
          <input value={search} onChange={e => setSearch(e.target.value)} placeholder="Rechercher un produit..."
            style={{ width: "100%", padding: "8px 12px", border: "1px solid #E2E8F0", borderRadius: 8, fontSize: 12, outline: "none", marginBottom: 12, boxSizing: "border-box" }} />
          <div style={{ display: "grid", gridTemplateColumns: "2fr 1fr 1fr 1fr 1fr", padding: "0 4px 8px", fontSize: 11, fontWeight: 700, color: "#94A3B8", textTransform: "uppercase", letterSpacing: 0.5 }}>
            <div>Produit</div><div>Stock actuel</div><div>Seuil mini</div><div>% du stock</div><div>Statut</div>
          </div>
          {stocksFiltres.map(s => (
            <div key={s.produit} style={{ display: "grid", gridTemplateColumns: "2fr 1fr 1fr 1fr 1fr", alignItems: "center", padding: "9px 4px", borderBottom: "1px solid #F1F5F9" }}>
              <div style={{ fontSize: 12, fontWeight: 600, color: "#334155" }}>{s.produit}</div>
              <div style={{ fontSize: 12, fontWeight: 700, color: s.stock < s.seuil ? COLORS.red : COLORS.navy }}>{s.stock} {s.unite}</div>
              <div>
                <input type="number" min={0} value={s.seuil}
                  onChange={e => updateSeuilStock(s.produit, e.target.value)}
                  style={{ width: 64, padding: "4px 6px", border: "1px solid #E2E8F0", borderRadius: 6, fontSize: 12, outline: "none" }} />
              </div>
              <div style={{ fontSize: 12, fontWeight: 700, color: COLORS.amber }}>
                {s.stock > 0 ? Math.round((s.seuil / s.stock) * 100) : 0}%
              </div>
              <Badge label={s.statut} color={s.statut === "OK" ? COLORS.green : COLORS.red} />
            </div>
          ))}
          {stocksFiltres.length === 0 && (
            <div style={{ padding: 20, textAlign: "center", color: "#94A3B8", fontSize: 12 }}>Aucun produit trouvé.</div>
          )}
        </div>
      </div>

      {/* Bloc Planning */}
      <div style={{ background: "#fff", borderRadius: 12, padding: 22, boxShadow: "0 2px 12px rgba(0,0,0,0.06)", marginTop: 18 }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 6 }}>
          <h3 style={{ margin: 0, fontSize: 14, fontWeight: 700, color: COLORS.navy }}>📅 Alertes de planning</h3>
          <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
            <span style={{ fontSize: 12, color: "#64748B" }}>{seuils.planningActif !== false ? "Activées" : "Désactivées"}</span>
            <ToggleSwitch checked={seuils.planningActif !== false} onChange={v => updateSeuilActif("planningActif", v)} />
          </div>
        </div>
        <p style={{ fontSize: 12, color: "#94A3B8", margin: "0 0 14px" }}>
          Une alerte (notification + 3x2 bips) se déclenche dès qu'une tâche du planning dépasse sa date de fin sans être terminée, ou approche de son échéance.
        </p>

        <div style={{ opacity: seuils.planningActif !== false ? 1 : 0.45, pointerEvents: seuils.planningActif !== false ? "auto" : "none" }}>
          <div style={{ display: "flex", gap: 12, marginBottom: 16 }}>
            <div style={{ flex: 1, background: "#FFF5F5", border: `1px solid ${COLORS.red}30`, borderRadius: 9, padding: "10px 14px" }}>
              <div style={{ fontSize: 20, fontWeight: 800, color: COLORS.red }}>{tachesEnRetard}</div>
              <div style={{ fontSize: 11, color: "#64748B" }}>Tâche(s) en retard</div>
            </div>
            <div style={{ flex: 1, background: "#FFF8E8", border: `1px solid ${COLORS.amber}30`, borderRadius: 9, padding: "10px 14px" }}>
              <div style={{ fontSize: 20, fontWeight: 800, color: COLORS.amber }}>{tachesProches}</div>
              <div style={{ fontSize: 11, color: "#64748B" }}>Échéance proche</div>
            </div>
          </div>

          <label style={{ fontSize: 12, fontWeight: 600, color: COLORS.navy, display: "block", marginBottom: 8 }}>
            Anticiper l'alerte « échéance proche »
          </label>
          <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
            <input type="range" min={1} max={30} step={1} value={seuils.planningJours ?? 5}
              onChange={e => updateSeuilPlanningJours(e.target.value)}
              style={{ flex: 1, accentColor: COLORS.amber, cursor: "pointer" }} />
            <span style={{ fontSize: 13, fontWeight: 800, color: COLORS.navy, minWidth: 70, textAlign: "right" }}>{seuils.planningJours ?? 5} jour(s)</span>
          </div>
          <div style={{ fontSize: 10, color: "#94A3B8", marginTop: 8 }}>
            Une tâche est signalée « échéance proche » dès que sa date de fin se situe à {seuils.planningJours ?? 5} jour(s) ou moins, et « en retard » si la date est dépassée sans que la tâche soit à 100%.
          </div>
        </div>
      </div>
    </div>
  );
}
const dqeData = [
  { lot: "Gros œuvre", poste: "Fouilles en masse", unite: "M³", qte_prev: 850, qte_exec: 850, pu: 8500, statut: "Terminé" },
  { lot: "Gros œuvre", poste: "Béton de propreté", unite: "M³", qte_prev: 42, qte_exec: 42, pu: 95000, statut: "Terminé" },
  { lot: "Gros œuvre", poste: "Béton armé fondations", unite: "M³", qte_prev: 180, qte_exec: 165, pu: 185000, statut: "En cours" },
  { lot: "Gros œuvre", poste: "Maçonnerie parpaings 20cm", unite: "M²", qte_prev: 1240, qte_exec: 890, pu: 12500, statut: "En cours" },
  { lot: "Charpente", poste: "Charpente métallique IPN", unite: "T", qte_prev: 28, qte_exec: 0, pu: 950000, statut: "Non démarré" },
  { lot: "Charpente", poste: "Couverture bac acier", unite: "M²", qte_prev: 620, qte_exec: 0, pu: 18500, statut: "Non démarré" },
  { lot: "Finitions", poste: "Carrelage sol 60x60", unite: "M²", qte_prev: 980, qte_exec: 210, pu: 22000, statut: "En cours" },
  { lot: "Finitions", poste: "Peinture intérieure", unite: "M²", qte_prev: 2400, qte_exec: 480, pu: 3500, statut: "En cours" },
  { lot: "VRD", poste: "Canalisation PVC Ø200", unite: "ML", qte_prev: 320, qte_exec: 320, pu: 14000, statut: "Terminé" },
  { lot: "VRD", poste: "Regards béton 60x60", unite: "Unité", qte_prev: 24, qte_exec: 18, pu: 85000, statut: "En cours" },
];


// ─── DQE MODULE COMPLET ───────────────────────────────────────────────
// Import Excel/PDF → déploiement automatique → édition avec traçabilité

const DQE_CHANTIERS = [
  "Cité Pénitentiaire Korhogo",
  "Gaba",
  "Mac Azaguié",
  "Projet INJS",
  "Gaba",
];

const DQE_UNITES = ["M²", "M³", "ML", "T", "U", "Kg", "Forfait", "Sacs", "Barres"];

const DQE_CHAPITRES_STD = [
  "Installations de chantier",
  "Terrassement & VRD",
  "Fondations & Béton de propreté",
  "Gros Œuvre — Structure",
  "Maçonnerie & Remplissage",
  "Charpente & Couverture",
  "Second Œuvre",
  "Menuiseries & Vitrages",
  "Revêtements & Finitions",
  "Équipements techniques (lot E/P/CVC)",
  "Espaces extérieurs & Clôtures",
  "Divers & Imprévus",
];

// DQE initial de démonstration
const DQE_INITIAL = [
  {
    id: "chap-1", chantier: "Cité Pénitentiaire Korhogo", chapitre: "Terrassement & VRD",
    lignes: [
      { id: "l-101", ref: "T-01", designation: "Déblai général en grande masse", unite: "M³", qte_marche: 850, pu: 12000, qte_exec: 850, statut: "Terminé" },
      { id: "l-102", ref: "T-02", designation: "Remblai compacté à 95% OPN", unite: "M³", qte_marche: 420, pu: 15000, qte_exec: 390, statut: "Terminé" },
      { id: "l-103", ref: "T-03", designation: "Caniveaux béton armé 40×40", unite: "ML", qte_marche: 180, pu: 35000, qte_exec: 120, statut: "En cours" },
    ]
  },
  {
    id: "chap-2", chantier: "Cité Pénitentiaire Korhogo", chapitre: "Gros Œuvre — Structure",
    lignes: [
      { id: "l-201", ref: "G-01", designation: "Béton de propreté ep. 10 cm", unite: "M²", qte_marche: 620, pu: 12000, qte_exec: 620, statut: "Terminé" },
      { id: "l-202", ref: "G-02", designation: "Fondations semelles isolées 80×80", unite: "M³", qte_marche: 96, pu: 185000, qte_exec: 96, statut: "Terminé" },
      { id: "l-203", ref: "G-03", designation: "Poteaux BA 30×30 cm", unite: "M³", qte_marche: 48, pu: 220000, qte_exec: 38, statut: "En cours" },
      { id: "l-204", ref: "G-04", designation: "Dalles pleines ep. 15 cm", unite: "M²", qte_marche: 1200, pu: 45000, qte_exec: 720, statut: "En cours" },
      { id: "l-205", ref: "G-05", designation: "Maçonnerie parpaings creux 20×40", unite: "M²", qte_marche: 1850, pu: 18000, qte_exec: 1400, statut: "En cours" },
    ]
  },
  {
    id: "chap-3", chantier: "Cité Pénitentiaire Korhogo", chapitre: "Revêtements & Finitions",
    lignes: [
      { id: "l-301", ref: "F-01", designation: "Carrelage intérieur grès cérame 60×60", unite: "M²", qte_marche: 980, pu: 22000, qte_exec: 0, statut: "Non démarré" },
      { id: "l-302", ref: "F-02", designation: "Enduit ciment façade lissé", unite: "M²", qte_marche: 1400, pu: 9500, qte_exec: 0, statut: "Non démarré" },
      { id: "l-303", ref: "F-03", designation: "Peinture intérieure 2 couches", unite: "M²", qte_marche: 2400, pu: 4500, qte_exec: 0, statut: "Non démarré" },
    ]
  },
  {
    id: "chap-4", chantier: "Projet INJS", chapitre: "Terrassement & VRD",
    lignes: [
      { id: "l-401", ref: "HB-T01", designation: "Terrassement général déblai", unite: "M³", qte_marche: 3200, pu: 11000, qte_exec: 2800, statut: "Terminé" },
      { id: "l-402", ref: "HB-T02", designation: "Béton de propreté ep. 10 cm", unite: "M²", qte_marche: 2100, pu: 12000, qte_exec: 1800, statut: "En cours" },
    ]
  },
  {
    id: "chap-5", chantier: "Projet INJS", chapitre: "Gros Œuvre — Structure",
    lignes: [
      { id: "l-501", ref: "HB-G01", designation: "Voiles béton armé ep. 20 cm", unite: "M³", qte_marche: 380, pu: 250000, qte_exec: 190, statut: "En cours" },
      { id: "l-502", ref: "HB-G02", designation: "Dalles alvéolaires préfab. ep. 20 cm", unite: "M²", qte_marche: 2800, pu: 55000, qte_exec: 800, statut: "En cours" },
    ]
  },
];

// ─── PARSE EXCEL SIMULÉ ──────────────────────────────────────────────
function parseExcelFile(file, chantier) {
  // Simulation d'un parsing Excel → lignes DQE structurées
  const chapitresSim = [
    {
      chapitre: "Installations de chantier",
      lignes: [
        { ref: "IC-01", designation: "Installation de chantier — Base vie complète", unite: "Forfait", qte_marche: 1, pu: 8500000, qte_exec: 1, statut: "Terminé" },
        { ref: "IC-02", designation: "Clôture chantier panneau bois 2m", unite: "ML", qte_marche: 240, pu: 25000, qte_exec: 240, statut: "Terminé" },
      ]
    },
    {
      chapitre: "Terrassement & VRD",
      lignes: [
        { ref: "T-01", designation: "Déblai général en grande masse", unite: "M³", qte_marche: 1200, pu: 11500, qte_exec: 0, statut: "Non démarré" },
        { ref: "T-02", designation: "Remblai et compactage à 95% OPN", unite: "M³", qte_marche: 620, pu: 14000, qte_exec: 0, statut: "Non démarré" },
        { ref: "T-03", designation: "Réseau EU — tuyaux PVC DN200", unite: "ML", qte_marche: 380, pu: 28000, qte_exec: 0, statut: "Non démarré" },
      ]
    },
    {
      chapitre: "Gros Œuvre — Structure",
      lignes: [
        { ref: "G-01", designation: "Béton de propreté ep. 10 cm dosé 150", unite: "M²", qte_marche: 850, pu: 12000, qte_exec: 0, statut: "Non démarré" },
        { ref: "G-02", designation: "Semelles filantes BA 60×30", unite: "M³", qte_marche: 140, pu: 175000, qte_exec: 0, statut: "Non démarré" },
        { ref: "G-03", designation: "Poteaux BA 30×30 dosé 350", unite: "M³", qte_marche: 72, pu: 210000, qte_exec: 0, statut: "Non démarré" },
        { ref: "G-04", designation: "Dalle pleine ep. 15 cm armée", unite: "M²", qte_marche: 1600, pu: 42000, qte_exec: 0, statut: "Non démarré" },
        { ref: "G-05", designation: "Maçonnerie parpaings 20×40 cm", unite: "M²", qte_marche: 2400, pu: 17500, qte_exec: 0, statut: "Non démarré" },
      ]
    },
    {
      chapitre: "Second Œuvre",
      lignes: [
        { ref: "SO-01", designation: "Chape ciment lissée ep. 4 cm", unite: "M²", qte_marche: 1400, pu: 8500, qte_exec: 0, statut: "Non démarré" },
        { ref: "SO-02", designation: "Doublage placo BA13 sur ossature", unite: "M²", qte_marche: 980, pu: 14000, qte_exec: 0, statut: "Non démarré" },
      ]
    },
    {
      chapitre: "Revêtements & Finitions",
      lignes: [
        { ref: "F-01", designation: "Carrelage grès cérame 60×60 pose incluse", unite: "M²", qte_marche: 1400, pu: 24000, qte_exec: 0, statut: "Non démarré" },
        { ref: "F-02", designation: "Faïence murs salle d'eau 20×30", unite: "M²", qte_marche: 420, pu: 18000, qte_exec: 0, statut: "Non démarré" },
        { ref: "F-03", designation: "Enduit façade hydraulique grattée", unite: "M²", qte_marche: 1800, pu: 10500, qte_exec: 0, statut: "Non démarré" },
        { ref: "F-04", designation: "Peinture intérieure glycéro 2 couches", unite: "M²", qte_marche: 3200, pu: 5000, qte_exec: 0, statut: "Non démarré" },
      ]
    },
  ];
  return chapitresSim.map((ch, ci) => ({
    id: `imp-${Date.now()}-${ci}`,
    chantier,
    chapitre: ch.chapitre,
    lignes: ch.lignes.map((l, li) => ({
      ...l,
      id: `imp-l-${Date.now()}-${ci}-${li}`,
    }))
  }));
}

function parsePDFFile(file, chantier) {
  // Simulation parsing PDF (OCR) — structure similaire mais moins de lignes
  return [
    {
      id: `pdf-${Date.now()}-1`, chantier, chapitre: "Terrassement & VRD",
      lignes: [
        { id: `pdf-l-1`, ref: "T-01", designation: "Terrassement général (issu OCR PDF)", unite: "M³", qte_marche: 950, pu: 12500, qte_exec: 0, statut: "Non démarré" },
        { id: `pdf-l-2`, ref: "T-02", designation: "Réseau eau pluviale DN300", unite: "ML", qte_marche: 220, pu: 32000, qte_exec: 0, statut: "Non démarré" },
      ]
    },
    {
      id: `pdf-${Date.now()}-2`, chantier, chapitre: "Gros Œuvre — Structure",
      lignes: [
        { id: `pdf-l-3`, ref: "G-01", designation: "Fondations radier général ep. 30 cm", unite: "M³", qte_marche: 280, pu: 195000, qte_exec: 0, statut: "Non démarré" },
        { id: `pdf-l-4`, ref: "G-02", designation: "Voiles périphériques BA ep. 25 cm", unite: "M³", qte_marche: 180, pu: 235000, qte_exec: 0, statut: "Non démarré" },
      ]
    },
  ];
}

// ─── COMPOSANT MODAL IMPORT ──────────────────────────────────────────
function ImportDQEModal({ onClose, onImport, chantiers }) {
  const [step, setStep] = useState(1); // 1=upload, 2=aperçu, 3=confirmation
  const [file, setFile] = useState(null);
  const [fileType, setFileType] = useState(null);
  const [chantier, setChantier] = useState(chantiers[0]);
  const [parsing, setParsing] = useState(false);
  const [parsed, setParsed] = useState(null);
  const [dragOver, setDragOver] = useState(false);
  const fileRef = useRef(null);

  const handleFile = (f) => {
    if (!f) return;
    const ext = f.name.split(".").pop().toLowerCase();
    if (!["xlsx", "xls", "csv", "pdf"].includes(ext)) return;
    setFile(f);
    setFileType(["xlsx","xls","csv"].includes(ext) ? "excel" : "pdf");
  };

  const handleDrop = (e) => {
    e.preventDefault(); setDragOver(false);
    handleFile(e.dataTransfer.files[0]);
  };

  const lancerParsing = () => {
    setParsing(true);
    setTimeout(() => {
      const result = fileType === "excel" ? parseExcelFile(file, chantier) : parsePDFFile(file, chantier);
      setParsed(result);
      setParsing(false);
      setStep(2);
    }, 1800);
  };

  const totalLignes = parsed ? parsed.reduce((s, ch) => s + ch.lignes.length, 0) : 0;
  const totalMontant = parsed ? parsed.reduce((s, ch) => s + ch.lignes.reduce((ls, l) => ls + l.qte_marche * l.pu, 0), 0) : 0;

  return (
    <div style={{ position: "fixed", inset: 0, background: "rgba(15,45,74,0.6)", zIndex: 1100, display: "flex", alignItems: "center", justifyContent: "center", backdropFilter: "blur(4px)" }}
      onClick={e => e.target === e.currentTarget && onClose()}>
      <div style={{ background: "#fff", borderRadius: 16, width: 680, maxHeight: "88vh", display: "flex", flexDirection: "column", boxShadow: "0 32px 100px rgba(0,0,0,0.25)", overflow: "hidden" }}>
        {/* Header */}
        <div style={{ background: COLORS.navy, padding: "18px 24px", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
          <div>
            <div style={{ color: COLORS.amber, fontSize: 10, fontWeight: 700, letterSpacing: 1.5, textTransform: "uppercase", marginBottom: 3 }}>SIGIC BTP — DQE</div>
            <div style={{ color: "#fff", fontSize: 17, fontWeight: 800 }}>
              {step === 1 ? "📥 Importer un DQE" : step === 2 ? "👁️ Aperçu avant déploiement" : "✅ Déploiement confirmé"}
            </div>
          </div>
          <button onClick={onClose} style={{ background: "rgba(255,255,255,0.1)", border: "none", borderRadius: 8, color: "#fff", width: 34, height: 34, cursor: "pointer", fontSize: 16 }}>✕</button>
        </div>

        {/* Steps indicator */}
        <div style={{ display: "flex", borderBottom: "1px solid #E2E8F0" }}>
          {[["1", "Fichier"], ["2", "Aperçu"], ["3", "Déploiement"]].map(([num, lbl], i) => (
            <div key={i} style={{ flex: 1, display: "flex", alignItems: "center", justifyContent: "center", gap: 8, padding: "12px", background: step > i ? "#F8FAFC" : "#fff", borderRight: i < 2 ? "1px solid #E2E8F0" : "none" }}>
              <div style={{ width: 22, height: 22, borderRadius: "50%", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 11, fontWeight: 800, background: step > i+1 ? COLORS.green : step === i+1 ? COLORS.amber : "#E2E8F0", color: step >= i+1 ? "#fff" : "#94A3B8" }}>
                {step > i+1 ? "✓" : num}
              </div>
              <span style={{ fontSize: 12, fontWeight: step === i+1 ? 700 : 500, color: step === i+1 ? COLORS.amber : step > i+1 ? COLORS.green : "#94A3B8" }}>{lbl}</span>
            </div>
          ))}
        </div>

        <div style={{ flex: 1, overflowY: "auto", padding: "22px 24px" }}>
          {/* ── ÉTAPE 1 : UPLOAD ── */}
          {step === 1 && (
            <div>
              {/* Zone drop */}
              <div
                onDragOver={e => { e.preventDefault(); setDragOver(true); }}
                onDragLeave={() => setDragOver(false)}
                onDrop={handleDrop}
                onClick={() => !file && fileRef.current?.click()}
                style={{ border: `2px dashed ${dragOver ? COLORS.amber : file ? COLORS.green : "#CBD5E1"}`, borderRadius: 14, padding: "36px 24px", textAlign: "center", cursor: file ? "default" : "pointer", background: dragOver ? COLORS.amber + "08" : file ? COLORS.green + "05" : "#FAFBFC", transition: "all 0.2s", marginBottom: 20 }}>
                <input ref={fileRef} type="file" accept=".xlsx,.xls,.csv,.pdf" style={{ display: "none" }} onChange={e => handleFile(e.target.files[0])} />
                {!file ? (
                  <>
                    <div style={{ fontSize: 44, marginBottom: 12 }}>📂</div>
                    <div style={{ fontSize: 14, fontWeight: 700, color: COLORS.navy, marginBottom: 6 }}>Glissez votre DQE ici</div>
                    <div style={{ fontSize: 12, color: "#64748B", marginBottom: 14 }}>Formats acceptés : Excel (.xlsx, .xls, .csv) et PDF</div>
                    <div style={{ display: "flex", gap: 10, justifyContent: "center", flexWrap: "wrap" }}>
                      {[["📊 Excel .xlsx", "#E8F5E9"], ["📄 Excel .xls", "#E8F5E9"], ["📋 CSV", "#E8F5E9"], ["📑 PDF", "#FFF3E0"]].map(([lbl, bg]) => (
                        <span key={lbl} style={{ background: bg, fontSize: 12, padding: "4px 12px", borderRadius: 99, fontWeight: 600, color: "#334155" }}>{lbl}</span>
                      ))}
                    </div>
                  </>
                ) : (
                  <div>
                    <div style={{ fontSize: 36, marginBottom: 10 }}>{fileType === "excel" ? "📊" : "📑"}</div>
                    <div style={{ fontSize: 14, fontWeight: 700, color: COLORS.green, marginBottom: 4 }}>{file.name}</div>
                    <div style={{ fontSize: 12, color: "#64748B", marginBottom: 10 }}>{(file.size / 1024).toFixed(1)} Ko · {fileType === "excel" ? "Fichier Excel" : "Fichier PDF"}</div>
                    <button onClick={e => { e.stopPropagation(); setFile(null); setFileType(null); }} style={{ background: "none", border: "1px solid #E2E8F0", borderRadius: 6, padding: "4px 12px", fontSize: 11, cursor: "pointer", color: "#64748B" }}>Changer de fichier</button>
                  </div>
                )}
              </div>

              {/* Sélection chantier */}
              <div style={{ marginBottom: 16 }}>
                <label style={{ fontSize: 12, fontWeight: 700, color: "#475569", display: "block", marginBottom: 6 }}>Chantier de destination <span style={{ color: COLORS.red }}>*</span></label>
                <select value={chantier} onChange={e => setChantier(e.target.value)}
                  style={{ width: "100%", padding: "10px 14px", border: "1px solid #E2E8F0", borderRadius: 8, fontSize: 13, outline: "none", background: "#fff" }}>
                  {chantiers.map(c => <option key={c} value={c}>{c}</option>)}
                </select>
              </div>

              {/* Info format attendu */}
              <div style={{ background: "#F0F9FF", border: "1px solid #BAE6FD", borderRadius: 10, padding: "14px 18px" }}>
                <div style={{ fontSize: 12, fontWeight: 700, color: "#0369A1", marginBottom: 8 }}>📋 Format Excel attendu</div>
                <div style={{ display: "grid", gridTemplateColumns: "repeat(7,1fr)", gap: 4, marginBottom: 8 }}>
                  {["Chapitre", "Réf.", "Désignation", "Unité", "Qté Marché", "Prix Unit.", "Qté Exéc."].map((h, i) => (
                    <div key={i} style={{ background: "#0369A1", color: "#fff", fontSize: 9, fontWeight: 700, padding: "3px 6px", borderRadius: 4, textAlign: "center" }}>{h}</div>
                  ))}
                </div>
                <div style={{ display: "grid", gridTemplateColumns: "repeat(7,1fr)", gap: 4 }}>
                  {["Gros Œuvre", "G-01", "Poteaux BA 30×30", "M³", "48", "220000", "0"].map((v, i) => (
                    <div key={i} style={{ background: "#fff", fontSize: 9, color: "#334155", padding: "3px 6px", borderRadius: 4, textAlign: "center", border: "1px solid #E2E8F0" }}>{v}</div>
                  ))}
                </div>
                <div style={{ fontSize: 11, color: "#0369A1", marginTop: 8 }}>Pour les PDF : l'OCR extrait automatiquement les tableaux de décomposition. Un contrôle visuel est proposé avant déploiement.</div>
              </div>
            </div>
          )}

          {/* ── ÉTAPE 2 : APERÇU ── */}
          {step === 2 && parsed && (
            <div>
              {/* Résumé import */}
              <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 12, marginBottom: 20 }}>
                {[
                  { l: "Chapitres importés", v: parsed.length, c: COLORS.lightBlue, icon: "📂" },
                  { l: "Lignes DQE", v: totalLignes, c: COLORS.amber, icon: "📋" },
                  { l: "Montant marché", v: (totalMontant / 1000000).toFixed(1) + " M FCFA", c: COLORS.navy, icon: "💰" },
                  { l: "Source", v: fileType === "excel" ? "Excel" : "PDF OCR", c: fileType === "excel" ? COLORS.green : "#8B5CF6", icon: fileType === "excel" ? "📊" : "📑" },
                ].map((k, i) => (
                  <div key={i} style={{ background: "#fff", borderRadius: 10, padding: "14px 16px", boxShadow: "0 2px 10px rgba(0,0,0,0.06)", borderLeft: `4px solid ${k.c}` }}>
                    <div style={{ fontSize: 18, marginBottom: 4 }}>{k.icon}</div>
                    <div style={{ fontSize: 18, fontWeight: 800, color: k.c }}>{k.v}</div>
                    <div style={{ fontSize: 10, color: "#64748B" }}>{k.l}</div>
                  </div>
                ))}
              </div>

              {/* Alerte PDF */}
              {fileType === "pdf" && (
                <div style={{ background: "#FFF8F0", border: "1px solid #F97316", borderRadius: 10, padding: "12px 16px", marginBottom: 16, display: "flex", gap: 10, alignItems: "flex-start" }}>
                  <span style={{ fontSize: 18 }}>⚠️</span>
                  <div style={{ fontSize: 12, color: "#92400E", lineHeight: 1.6 }}>
                    <strong>Import depuis PDF (OCR) :</strong> Les données ont été extraites automatiquement par reconnaissance de caractères. Vérifiez les quantités et prix avant déploiement. Des corrections peuvent être nécessaires sur certaines lignes.
                  </div>
                </div>
              )}

              {/* Aperçu des chapitres */}
              {parsed.map((ch, ci) => {
                const mntCh = ch.lignes.reduce((s, l) => s + l.qte_marche * l.pu, 0);
                return (
                  <div key={ci} style={{ background: "#fff", borderRadius: 10, marginBottom: 10, overflow: "hidden", border: "1px solid #E2E8F0" }}>
                    <div style={{ background: "#F8FAFC", padding: "10px 16px", display: "flex", justifyContent: "space-between", alignItems: "center", borderBottom: "1px solid #E2E8F0" }}>
                      <div style={{ fontSize: 13, fontWeight: 700, color: COLORS.navy }}>📂 {ch.chapitre}</div>
                      <div style={{ display: "flex", gap: 10, alignItems: "center" }}>
                        <span style={{ fontSize: 11, color: "#64748B" }}>{ch.lignes.length} lignes</span>
                        <span style={{ fontSize: 12, fontWeight: 700, color: COLORS.green }}>{(mntCh / 1000000).toFixed(2)} M FCFA</span>
                      </div>
                    </div>
                    <div style={{ padding: "0 16px" }}>
                      {ch.lignes.slice(0, 3).map((l, li) => (
                        <div key={li} style={{ display: "flex", gap: 12, padding: "8px 0", borderBottom: li < Math.min(ch.lignes.length, 3) - 1 ? "1px solid #F1F5F9" : "none", alignItems: "center" }}>
                          <span style={{ fontSize: 10, color: "#94A3B8", fontFamily: "monospace", minWidth: 50 }}>{l.ref}</span>
                          <span style={{ fontSize: 12, color: "#334155", flex: 1 }}>{l.designation}</span>
                          <span style={{ fontSize: 11, color: "#64748B", minWidth: 40, textAlign: "right" }}>{l.qte_marche} {l.unite}</span>
                          <span style={{ fontSize: 11, fontWeight: 700, color: COLORS.navy, minWidth: 80, textAlign: "right" }}>{l.pu.toLocaleString("fr-FR")} FCFA</span>
                        </div>
                      ))}
                      {ch.lignes.length > 3 && (
                        <div style={{ padding: "8px 0", fontSize: 11, color: "#94A3B8", fontStyle: "italic" }}>+ {ch.lignes.length - 3} ligne(s) supplémentaire(s)…</div>
                      )}
                    </div>
                  </div>
                );
              })}
            </div>
          )}

          {/* PARSING en cours */}
          {parsing && (
            <div style={{ textAlign: "center", padding: "50px 0" }}>
              <div style={{ fontSize: 48, marginBottom: 20 }}>⏳</div>
              <div style={{ fontSize: 16, fontWeight: 700, color: COLORS.navy, marginBottom: 8 }}>
                {fileType === "excel" ? "Lecture du fichier Excel…" : "Analyse OCR du PDF…"}
              </div>
              <div style={{ fontSize: 13, color: "#64748B", marginBottom: 24 }}>Décomposition des chapitres, lignes et prix unitaires</div>
              <div style={{ width: 240, margin: "0 auto", background: "#E2E8F0", borderRadius: 99, height: 6, overflow: "hidden" }}>
                <div style={{ background: COLORS.amber, height: "100%", width: "70%", borderRadius: 99, animation: "shimmer 1s infinite" }} />
              </div>
            </div>
          )}
        </div>

        {/* Footer buttons */}
        <div style={{ padding: "14px 24px", borderTop: "1px solid #E2E8F0", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
          <button onClick={() => step > 1 ? setStep(step - 1) : onClose()} style={{ padding: "9px 18px", border: "1px solid #E2E8F0", borderRadius: 8, background: "#fff", cursor: "pointer", fontWeight: 600, fontSize: 13, color: "#475569" }}>
            {step === 1 ? "Annuler" : "← Retour"}
          </button>
          <div style={{ fontSize: 11, color: "#94A3B8" }}>
            {step === 1 && file ? `${file.name} · ${chantier}` : step === 2 ? `${totalLignes} lignes · ${(totalMontant / 1000000).toFixed(1)} M FCFA` : ""}
          </div>
          {step === 1 && (
            <button onClick={lancerParsing} disabled={!file || parsing}
              style={{ padding: "9px 22px", background: file && !parsing ? COLORS.amber : "#CBD5E1", border: "none", borderRadius: 8, color: "#fff", fontWeight: 700, fontSize: 13, cursor: file && !parsing ? "pointer" : "not-allowed" }}>
              {parsing ? "⏳ Analyse…" : "Analyser →"}
            </button>
          )}
          {step === 2 && !parsing && (
            <button onClick={() => { onImport(parsed, chantier, file.name, fileType); setStep(3); onClose(); }}
              style={{ padding: "9px 22px", background: COLORS.green, border: "none", borderRadius: 8, color: "#fff", fontWeight: 700, fontSize: 13, cursor: "pointer" }}>
              ✅ Déployer le DQE →
            </button>
          )}
        </div>
      </div>
    </div>
  );
}

// ─── MODAL ÉDITION LIGNE ─────────────────────────────────────────────
function EditLigneModal({ ligne, onClose, onSave, user }) {
  const [form, setForm] = useState({ ...ligne });
  const [motif, setMotif] = useState("");
  const hasChanged = JSON.stringify({
    designation: form.designation, unite: form.unite, qte_marche: form.qte_marche,
    pu: form.pu, qte_exec: form.qte_exec, statut: form.statut, seuilPct: form.seuilPct,
  }) !== JSON.stringify({
    designation: ligne.designation, unite: ligne.unite, qte_marche: ligne.qte_marche,
    pu: ligne.pu, qte_exec: ligne.qte_exec, statut: ligne.statut, seuilPct: ligne.seuilPct,
  });

  const champs = [
    { key: "designation", label: "Désignation", type: "text" },
    { key: "unite", label: "Unité", type: "select", opts: DQE_UNITES },
    { key: "qte_marche", label: "Quantité marché", type: "number" },
    { key: "pu", label: "Prix unitaire (FCFA) — toutes charges incluses", type: "number" },
    { key: "qte_exec", label: "Quantité exécutée", type: "number" },
    { key: "statut", label: "Statut", type: "select", opts: ["Non démarré", "En cours", "Terminé"] },
  ];

  const budgetLigne  = (form.qte_marche || 0) * (form.pu || 0);
  const realiseLigne = (form.qte_exec   || 0) * (form.pu || 0);
  const resteLigne   = Math.max(0, budgetLigne - realiseLigne);
  const txLigne      = budgetLigne > 0 ? Math.round((realiseLigne / budgetLigne) * 100) : 0;
  const seuilPct     = form.seuilPct ?? 80;
  const seuilMontant = Math.round(budgetLigne * seuilPct / 100);
  const depasseSeuil = realiseLigne >= seuilMontant && budgetLigne > 0;

  return (
    <div style={{ position: "fixed", inset: 0, background: "rgba(15,45,74,0.6)", zIndex: 1200, display: "flex", alignItems: "center", justifyContent: "center", backdropFilter: "blur(4px)" }}
      onClick={e => e.target === e.currentTarget && onClose()}>
      <div style={{ background: "#fff", borderRadius: 16, width: 520, maxHeight: "88vh", display: "flex", flexDirection: "column", boxShadow: "0 24px 80px rgba(0,0,0,0.22)", overflow: "hidden" }}>
        <div style={{ background: COLORS.navy, padding: "16px 22px", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
          <div>
            <div style={{ color: COLORS.amber, fontSize: 10, fontWeight: 700, letterSpacing: 1.5, textTransform: "uppercase", marginBottom: 2 }}>DQE — Ligne {ligne.ref}</div>
            <div style={{ color: "#fff", fontSize: 15, fontWeight: 800 }}>✏️ Modifier la ligne</div>
          </div>
          <button onClick={onClose} style={{ background: "rgba(255,255,255,0.1)", border: "none", borderRadius: 7, color: "#fff", width: 30, height: 30, cursor: "pointer", fontSize: 14 }}>✕</button>
        </div>

        <div style={{ overflowY: "auto", flex: 1, padding: "18px 22px" }}>
          {/* Valeurs originales */}
          <div style={{ background: "#F8FAFC", borderRadius: 9, padding: "10px 14px", marginBottom: 16, fontSize: 12, color: "#64748B" }}>
            <strong style={{ color: COLORS.navy }}>Valeurs originales : </strong>
            Qté marché : {ligne.qte_marche.toLocaleString("fr-FR")} {ligne.unite} · PU : {ligne.pu.toLocaleString("fr-FR")} FCFA · Exécuté : {ligne.qte_exec.toLocaleString("fr-FR")} {ligne.unite}
          </div>

          {champs.map(({ key, label, type, opts }) => (
            <div key={key} style={{ marginBottom: 14 }}>
              <label style={{ fontSize: 12, fontWeight: 700, color: "#475569", display: "block", marginBottom: 5 }}>
                {label}
                {form[key] !== ligne[key] && <span style={{ marginLeft: 8, fontSize: 10, color: COLORS.amber, fontWeight: 700 }}>✦ modifié</span>}
              </label>
              {type === "select" ? (
                <select value={form[key]} onChange={e => setForm(f => ({ ...f, [key]: e.target.value }))}
                  style={{ width: "100%", padding: "9px 12px", border: `1px solid ${form[key] !== ligne[key] ? COLORS.amber : "#E2E8F0"}`, borderRadius: 8, fontSize: 13, outline: "none", background: "#fff" }}>
                  {opts.map(o => <option key={o}>{o}</option>)}
                </select>
              ) : (
                <input type={type} value={form[key]} onChange={e => setForm(f => ({ ...f, [key]: type === "number" ? Number(e.target.value) : e.target.value }))}
                  style={{ width: "100%", padding: "9px 12px", border: `1px solid ${form[key] !== ligne[key] ? COLORS.amber : "#E2E8F0"}`, borderRadius: 8, fontSize: 13, outline: "none", boxSizing: "border-box", background: form[key] !== ligne[key] ? COLORS.amber + "08" : "#fff" }} />
              )}
            </div>
          ))}

          {/* Aperçu impact financier en cas de modification du budget */}
          {(form.qte_marche !== ligne.qte_marche || form.pu !== ligne.pu) && (
            <div style={{ background: "#FFF8F0", border: "1px solid #F97316", borderRadius: 9, padding: "12px 16px", marginBottom: 14 }}>
              <div style={{ fontSize: 12, fontWeight: 700, color: "#92400E", marginBottom: 8 }}>⚠️ Impact sur le budget de la ligne</div>
              <div style={{ display: "flex", gap: 16 }}>
                <div><div style={{ fontSize: 10, color: "#94A3B8" }}>Avant</div><div style={{ fontSize: 14, fontWeight: 700, color: COLORS.navy }}>{((ligne.qte_marche * ligne.pu) / 1000000).toFixed(3)} M FCFA</div></div>
                <div style={{ fontSize: 18, color: "#94A3B8", alignSelf: "center" }}>→</div>
                <div><div style={{ fontSize: 10, color: "#94A3B8" }}>Après</div><div style={{ fontSize: 14, fontWeight: 700, color: "#C2410C" }}>{((form.qte_marche * form.pu) / 1000000).toFixed(3)} M FCFA</div></div>
                <div><div style={{ fontSize: 10, color: "#94A3B8" }}>Écart</div>
                  <div style={{ fontSize: 14, fontWeight: 700, color: (form.qte_marche * form.pu) > (ligne.qte_marche * ligne.pu) ? COLORS.red : COLORS.green }}>
                    {(((form.qte_marche * form.pu) - (ligne.qte_marche * ligne.pu)) / 1000000).toFixed(3)} M
                  </div>
                </div>
              </div>
              <div style={{ fontSize: 10, color: "#94A3B8", marginTop: 8 }}>
                Ce budget ligne inclut toutes les charges (matériaux, main d'œuvre, matériel). Il contribue directement au budget global du chantier.
              </div>
            </div>
          )}

          {/* Situation budgétaire de la ligne */}
          <div style={{ background: "#F0F9FF", border: "1px solid #BAE6FD", borderRadius: 9, padding: "14px 16px", marginBottom: 16 }}>
            <div style={{ fontSize: 12, fontWeight: 700, color: COLORS.navy, marginBottom: 12 }}>💰 Situation budgétaire de la ligne</div>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr 1fr", gap: 8, marginBottom: 12 }}>
              {[
                { label: "Budget ligne",     value: (budgetLigne  / 1000000).toFixed(3) + " M", sub: `${form.qte_marche} ${form.unite} × ${(form.pu||0).toLocaleString("fr-FR")} FCFA`,      color: COLORS.navy },
                { label: "Réalisé cumulé",   value: (realiseLigne / 1000000).toFixed(3) + " M", sub: `${form.qte_exec} ${form.unite} exécutés`,                                              color: progressColor(txLigne) },
                { label: "Reste à réaliser", value: (resteLigne   / 1000000).toFixed(3) + " M", sub: `${(form.qte_marche - form.qte_exec).toLocaleString("fr-FR")} ${form.unite} restants`,  color: COLORS.amber },
                { label: "Consommé",         value: txLigne + "%",                               sub: depasseSeuil ? "⚠️ Seuil atteint" : "du budget ligne",                                  color: depasseSeuil ? COLORS.red : progressColor(txLigne) },
              ].map((k, i) => (
                <div key={i} style={{ background: "#fff", borderRadius: 8, padding: "10px 12px", borderLeft: `3px solid ${k.color}` }}>
                  <div style={{ fontSize: 10, color: "#94A3B8" }}>{k.label}</div>
                  <div style={{ fontSize: 13, fontWeight: 800, color: k.color }}>{k.value}</div>
                  <div style={{ fontSize: 9, color: i === 3 && depasseSeuil ? COLORS.red : "#94A3B8", fontWeight: i === 3 && depasseSeuil ? 700 : 400 }}>{k.sub}</div>
                </div>
              ))}
            </div>
            <ProgressBar value={txLigne} height={8} />
          </div>

          {/* Seuil d'alerte — unique par ligne, en % du budget ligne */}
          <div style={{ background: "#FFF8E8", border: `1px solid ${COLORS.amber}`, borderRadius: 9, padding: "14px 16px", marginBottom: 16 }}>
            <div style={{ fontSize: 12, fontWeight: 700, color: COLORS.navy, marginBottom: 4 }}>🚨 Seuil d'alerte de la ligne</div>
            <div style={{ fontSize: 10, color: "#64748B", marginBottom: 12 }}>
              Le budget de la ligne ({(budgetLigne / 1000000).toFixed(3)} M FCFA) comprend <strong>toutes les charges</strong> — matériaux, main-d'œuvre, matériel, frais divers.
              L'alerte se déclenche quand le montant réalisé franchit ce seuil. C'est la seule alerte à configurer par ligne.
            </div>
            <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 10 }}>
              <input type="range" min={50} max={100} step={5} value={seuilPct}
                onChange={e => setForm(f => ({ ...f, seuilPct: Number(e.target.value) }))}
                style={{ flex: 1, accentColor: COLORS.amber, cursor: "pointer" }} />
              <span style={{ fontSize: 16, fontWeight: 900, color: COLORS.navy, minWidth: 42, textAlign: "right" }}>{seuilPct}%</span>
            </div>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "8px 12px", background: "#fff", borderRadius: 8, marginBottom: depasseSeuil ? 8 : 0 }}>
              <span style={{ fontSize: 11, color: "#64748B" }}>Seuil d'alerte = {seuilPct}% du budget ligne</span>
              <span style={{ fontSize: 13, fontWeight: 800, color: COLORS.amber }}>{(seuilMontant / 1000000).toFixed(3)} M FCFA</span>
            </div>
            {depasseSeuil && (
              <div style={{ padding: "8px 12px", background: COLORS.red + "12", borderRadius: 8, fontSize: 11, fontWeight: 700, color: COLORS.red }}>
                ⚠️ Seuil atteint — réalisé {(realiseLigne / 1000000).toFixed(3)} M ≥ seuil {(seuilMontant / 1000000).toFixed(3)} M FCFA
              </div>
            )}
          </div>

          {/* Motif de modification — OBLIGATOIRE si changement */}
          {hasChanged && (
            <div>
              <label style={{ fontSize: 12, fontWeight: 700, color: COLORS.red, display: "block", marginBottom: 5 }}>
                Motif de modification <span>*</span>
                <span style={{ fontSize: 10, color: "#94A3B8", fontWeight: 400, marginLeft: 6 }}>(obligatoire pour la traçabilité)</span>
              </label>
              <textarea value={motif} onChange={e => setMotif(e.target.value)} rows={3}
                placeholder="Ex : Correction suite métrés de terrain du 20/06 — validation chef de chantier Konan B."
                style={{ width: "100%", padding: "10px 12px", border: `1px solid ${motif.trim() ? COLORS.green : COLORS.red}`, borderRadius: 8, fontSize: 13, outline: "none", resize: "vertical", boxSizing: "border-box", fontFamily: "inherit" }} />
            </div>
          )}
        </div>

        <div style={{ padding: "14px 22px", borderTop: "1px solid #E2E8F0", display: "flex", justifyContent: "space-between" }}>
          <button onClick={onClose} style={{ padding: "9px 18px", border: "1px solid #E2E8F0", borderRadius: 8, background: "#fff", cursor: "pointer", fontWeight: 600, fontSize: 13, color: "#475569" }}>Annuler</button>
          <button onClick={() => hasChanged && motif.trim() && onSave({ ...form }, motif)}
            disabled={!hasChanged || !motif.trim()}
            style={{ padding: "9px 20px", background: hasChanged && motif.trim() ? COLORS.amber : "#CBD5E1", border: "none", borderRadius: 8, color: "#fff", fontWeight: 700, fontSize: 13, cursor: hasChanged && motif.trim() ? "pointer" : "not-allowed" }}>
            💾 Enregistrer la modification
          </button>
        </div>
      </div>
    </div>
  );
}

// ─── MODAL HISTORIQUE ────────────────────────────────────────────────
function HistoriqueModal({ historique, onClose }) {
  return (
    <div style={{ position: "fixed", inset: 0, background: "rgba(15,45,74,0.6)", zIndex: 1200, display: "flex", alignItems: "center", justifyContent: "center", backdropFilter: "blur(4px)" }}
      onClick={e => e.target === e.currentTarget && onClose()}>
      <div style={{ background: "#fff", borderRadius: 16, width: 700, maxHeight: "85vh", display: "flex", flexDirection: "column", boxShadow: "0 24px 80px rgba(0,0,0,0.22)", overflow: "hidden" }}>
        <div style={{ background: COLORS.navy, padding: "16px 22px", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
          <div style={{ color: "#fff", fontSize: 16, fontWeight: 800 }}>📜 Journal des modifications DQE</div>
          <button onClick={onClose} style={{ background: "rgba(255,255,255,0.1)", border: "none", borderRadius: 7, color: "#fff", width: 30, height: 30, cursor: "pointer", fontSize: 14 }}>✕</button>
        </div>
        <div style={{ overflowY: "auto", flex: 1, padding: "20px 22px" }}>
          {historique.length === 0 ? (
            <div style={{ textAlign: "center", padding: "40px 0", color: "#94A3B8", fontSize: 13 }}>Aucune modification enregistrée pour l'instant.</div>
          ) : [...historique].reverse().map((h, i) => (
            <div key={i} style={{ marginBottom: 14, padding: "14px 18px", borderRadius: 10, background: h.type === "import" ? "#F0FDF4" : "#FFFBEB", borderLeft: `4px solid ${h.type === "import" ? COLORS.green : COLORS.amber}` }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 8 }}>
                <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
                  <span style={{ fontSize: 16 }}>{h.type === "import" ? "📥" : "✏️"}</span>
                  <div>
                    <div style={{ fontSize: 13, fontWeight: 700, color: COLORS.navy }}>{h.titre}</div>
                    <div style={{ fontSize: 11, color: "#64748B" }}>par <strong>{h.user}</strong> · {h.date}</div>
                  </div>
                </div>
                <span style={{ fontSize: 10, padding: "2px 8px", borderRadius: 99, fontWeight: 700, background: h.type === "import" ? COLORS.green + "20" : COLORS.amber + "20", color: h.type === "import" ? COLORS.green : COLORS.amber }}>
                  {h.type === "import" ? "IMPORT" : "MODIFICATION"}
                </span>
              </div>
              {h.motif && <div style={{ fontSize: 12, color: "#475569", fontStyle: "italic", marginBottom: 6 }}>"{h.motif}"</div>}
              {h.details && (
                <div style={{ background: "#fff", borderRadius: 7, padding: "10px 12px", fontSize: 12, color: "#334155", lineHeight: 1.6 }}>
                  {h.details.map((d, di) => (
                    <div key={di} style={{ display: "flex", gap: 8, marginBottom: di < h.details.length - 1 ? 4 : 0 }}>
                      <span style={{ color: "#94A3B8", minWidth: 100 }}>{d.champ}</span>
                      <span style={{ color: COLORS.red, textDecoration: "line-through" }}>{String(d.avant)}</span>
                      <span style={{ color: "#94A3B8" }}>→</span>
                      <span style={{ color: COLORS.green, fontWeight: 600 }}>{String(d.apres)}</span>
                    </div>
                  ))}
                </div>
              )}
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}

// ─── DQE PAGE PRINCIPALE ─────────────────────────────────────────────
function DQEPage() {
  const { importerDQE, addNotification, state } = useAppData();
  const [chapitres, setChapitres] = useEntity('dqe');
  const [chantierFilter, setChantierFilter] = useState("Cité Pénitentiaire Korhogo");
  const [chapitreOuvert, setChapitreOuvert] = useState({});
  const [showImport, setShowImport] = useState(false);
  const [showHistorique, setShowHistorique] = useState(false);
  const [editLigne, setEditLigne] = useState(null);
  const [historique, setHistorique] = useEntity('dqeHistorique');
  const [toast, setToast] = useState(null);
  const [nouvelleChapLine, setNouvelleChapLine] = useState(false);
  const [newLine, setNewLine] = useState({ chapitre: DQE_CHAPITRES_STD[0], ref: "", designation: "", unite: "M²", qte_marche: "", pu: "", qte_exec: "0", statut: "Non démarré" });

  const showToast = (msg, color = COLORS.green) => { setToast({ msg, color }); setTimeout(() => setToast(null), 3000); };

  // Chantiers depuis le state (dynamique) avec module DQE actif
  const chantiersDispo = state.chantiers.map(c => c.nom);
  const chantierObj = state.chantiers.find(c => c.nom === chantierFilter);
  const dqeActif = chantierObj ? (chantierObj.modules?.dqe !== false) : true;

  const chapFiltres = chapitres.filter(ch => ch.chantier === chantierFilter);

  // Calculs globaux
  const allLignes = chapFiltres.flatMap(ch => ch.lignes);
  const totalMarche = allLignes.reduce((s, l) => s + l.qte_marche * l.pu, 0);
  const totalExec = allLignes.reduce((s, l) => s + l.qte_exec * l.pu, 0);
  const txGlobal = totalMarche > 0 ? Math.round((totalExec / totalMarche) * 100) : 0;
  const nbAlerte = allLignes.filter(l => l.qte_exec > l.qte_marche).length;


  // Le budget d'une ligne DQE (qte_marche × pu) comprend toutes les charges
  // (matériaux, main-d'œuvre, matériel, frais). La seule alerte pertinente
  // est le franchissement du seuil % du budget de la ligne.
  const ligneBudget = (l) => l.qte_marche * l.pu;
  const ligneRealise = (l) => l.qte_exec * l.pu;
  const ligneSeuilMontant = (l) => Math.round(ligneBudget(l) * (l.seuilPct ?? 80) / 100);
  const ligneAlerteFinanciere = (l) => ligneBudget(l) > 0 && ligneRealise(l) >= ligneSeuilMontant(l);
  const nbAlerteFinStock = allLignes.filter(ligneAlerteFinanciere).length;

  // Import
  const handleImport = (parsed, chantier, nomFichier, fileType) => {
    importerDQE({ chantier, parsed, nomFichier, fileType });
    setChantierFilter(chantier);
    showToast(`✅ DQE déployé avec succès — ${parsed.reduce((s, c) => s + c.lignes.length, 0)} lignes importées · budget & avancement du chantier mis à jour`);
  };

  // Sauvegarde modification ligne avec traçabilité — alerte uniquement sur
  // le franchissement du seuil budget de la ligne (toutes charges incluses)
  const handleSaveLigne = (updatedLigne, motif) => {
    const original = editLigne;
    const CHAMPS_LABELS = { designation: "Désignation", unite: "Unité", qte_marche: "Qté marché", pu: "Prix unitaire (FCFA)", qte_exec: "Qté exécutée", statut: "Statut", seuilPct: "Seuil d'alerte (%)" };
    const details = Object.keys(updatedLigne)
      .filter(k => updatedLigne[k] !== original[k] && k !== "id")
      .map(k => ({ champ: CHAMPS_LABELS[k] || k, avant: original[k], apres: updatedLigne[k] }));

    setChapitres(chs => chs.map(ch => ({
      ...ch, lignes: ch.lignes.map(l => l.id === updatedLigne.id ? updatedLigne : l)
    })));
    setHistorique(h => [...h, {
      type: "modification",
      titre: `${updatedLigne.ref} — ${details.map(d => d.champ).join(", ")} modifié(s)`,
      user: "Kouadio Aimé",
      date: new Date().toLocaleDateString("fr-FR") + " " + new Date().toLocaleTimeString("fr-FR", { hour: "2-digit", minute: "2-digit" }),
      motif, details,
    }]);

    // Alerte : seuil du budget de la ligne franchi lors de cette modification
    const seuilAvant  = ligneSeuilMontant(original);
    const seuilApres  = ligneSeuilMontant(updatedLigne);
    const realiseAvant = ligneRealise(original);
    const realiseApres = ligneRealise(updatedLigne);
    if (state.seuils.budgetActif !== false && realiseApres >= seuilApres && realiseAvant < seuilAvant) {
      addNotification(
        `🚨 Seuil budget atteint — ligne ${updatedLigne.ref} "${updatedLigne.designation}" (${chantierFilter}) : ${(realiseApres / 1000000).toFixed(3)} M FCFA réalisés ≥ seuil ${(seuilApres / 1000000).toFixed(3)} M FCFA (${updatedLigne.seuilPct ?? 80}% du budget ligne)`,
        "alerte"
      );
      if (state.seuils.sonActif !== false) playAlertBeep();
    }
    setEditLigne(null);
    showToast(`Ligne ${updatedLigne.ref} mise à jour avec traçabilité`);
  };

  // Ajout ligne manuelle
  const handleAddLine = () => {
    if (!newLine.ref || !newLine.designation || !newLine.qte_marche || !newLine.pu) return;
    const chapExist = chapFiltres.find(ch => ch.chapitre === newLine.chapitre);
    const newLigneObj = {
      id: `man-${Date.now()}`,
      ref: newLine.ref, designation: newLine.designation, unite: newLine.unite,
      qte_marche: Number(newLine.qte_marche), pu: Number(newLine.pu),
      qte_exec: Number(newLine.qte_exec) || 0, statut: newLine.statut,
    };
    if (chapExist) {
      setChapitres(chs => chs.map(ch => ch.id === chapExist.id ? { ...ch, lignes: [...ch.lignes, newLigneObj] } : ch));
    } else {
      setChapitres(chs => [...chs, { id: `chap-${Date.now()}`, chantier: chantierFilter, chapitre: newLine.chapitre, lignes: [newLigneObj] }]);
    }
    setHistorique(h => [...h, {
      type: "modification",
      titre: `Ajout ligne ${newLine.ref} — ${newLine.chapitre}`,
      user: "Kouadio Aimé",
      date: new Date().toLocaleDateString("fr-FR") + " " + new Date().toLocaleTimeString("fr-FR", { hour: "2-digit", minute: "2-digit" }),
      motif: "Ajout manuel d'une ligne DQE",
      details: null,
    }]);
    setNewLine({ chapitre: DQE_CHAPITRES_STD[0], ref: "", designation: "", unite: "M²", qte_marche: "", pu: "", qte_exec: "0", statut: "Non démarré" });
    setNouvelleChapLine(false);
    showToast(`Ligne ${newLine.ref} ajoutée`);
    // Vérification immédiate des seuils financier/stock pour la nouvelle ligne
    if (state.seuils.budgetActif !== false && ligneAlerteFinanciere(newLigneObj)) {
      addNotification(`💰 Seuil financier déjà atteint sur la nouvelle ligne ${newLigneObj.ref} (${newLigneObj.designation}, ${chantierFilter})`, "alerte");
      if (state.seuils.sonActif !== false) playAlertBeep();
    }
  };

  const statColor = { "Terminé": COLORS.green, "En cours": COLORS.amber, "Non démarré": "#94A3B8" };

  return (
    <div style={{ padding: "24px 28px" }}>
      {/* Toast */}
      {toast && (
        <div style={{ position: "fixed", top: 24, right: 24, background: COLORS.green, color: "#fff", padding: "12px 20px", borderRadius: 10, fontSize: 13, fontWeight: 700, zIndex: 3000, boxShadow: "0 8px 24px rgba(0,0,0,0.15)" }}>
          {toast.msg}
        </div>
      )}

      {/* Modals */}
      {showImport && <ImportDQEModal onClose={() => setShowImport(false)} onImport={handleImport} chantiers={chantiersDispo} />}
      {showHistorique && <HistoriqueModal historique={historique} onClose={() => setShowHistorique(false)} />}
      {editLigne && <EditLigneModal ligne={editLigne} onClose={() => setEditLigne(null)} onSave={handleSaveLigne} user="Kouadio Aimé" />}

      {/* Header */}
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 20 }}>
        <div>
          <h1 style={{ margin: 0, fontSize: 22, fontWeight: 800, color: COLORS.navy }}>📐 DQE — Devis Quantitatif Estimatif</h1>
          <p style={{ margin: "4px 0 0", fontSize: 12, color: "#64748B" }}>Base contractuelle · Import Excel/PDF · Édition tracée · Déploiement automatique</p>
        </div>
        <div style={{ display: "flex", gap: 8, flexWrap: "wrap", justifyContent: "flex-end" }}>
          <button onClick={() => setShowHistorique(true)} style={{ background: "#fff", border: "1px solid #E2E8F0", borderRadius: 8, padding: "8px 14px", cursor: "pointer", fontWeight: 700, fontSize: 12, color: "#475569", display: "flex", alignItems: "center", gap: 6 }}>
            📜 Journal ({historique.length})
          </button>
          <button onClick={() => setNouvelleChapLine(true)} style={{ background: "#fff", border: `1px solid ${COLORS.lightBlue}`, borderRadius: 8, padding: "8px 14px", cursor: "pointer", fontWeight: 700, fontSize: 12, color: COLORS.lightBlue }}>
            + Ligne manuelle
          </button>
          <button onClick={() => setShowImport(true)} style={{ background: COLORS.amber, color: "#fff", border: "none", borderRadius: 8, padding: "8px 18px", fontWeight: 700, cursor: "pointer", fontSize: 13, display: "flex", alignItems: "center", gap: 8 }}>
            📥 Importer Excel / PDF
          </button>
        </div>
      </div>

      {/* Sélecteur chantier */}
      <div style={{ display: "flex", gap: 8, marginBottom: !dqeActif ? 12 : 18, flexWrap: "wrap" }}>
        {chantiersDispo.map(c => {
          const hasDQE = chapitres.some(ch => ch.chantier === c);
          const cObj = state.chantiers.find(ch => ch.nom === c);
          const cDqeActif = cObj ? cObj.modules?.dqe !== false : true;
          return (
            <button key={c} onClick={() => setChantierFilter(c)} style={{
              padding: "7px 14px", borderRadius: 8, border: "1px solid",
              borderColor: chantierFilter === c ? COLORS.navy : "#E2E8F0",
              background: chantierFilter === c ? COLORS.navy : "#fff",
              color: chantierFilter === c ? "#fff" : !cDqeActif ? "#CBD5E1" : hasDQE ? "#334155" : "#94A3B8",
              fontWeight: 600, fontSize: 12, cursor: "pointer",
              display: "flex", alignItems: "center", gap: 6,
              opacity: !cDqeActif ? 0.6 : 1,
            }}>
              {c.split(" ").slice(0, 2).join(" ")}
              {!cDqeActif
                ? <span style={{ fontSize: 10, color: chantierFilter === c ? "#FBBF24" : "#CBD5E1" }}>⚙️ off</span>
                : hasDQE
                  ? <span style={{ width: 7, height: 7, borderRadius: "50%", background: chantierFilter === c ? COLORS.amber : COLORS.green }} />
                  : <span style={{ fontSize: 10, color: "#CBD5E1" }}>vide</span>}
            </button>
          );
        })}
      </div>

      {/* Bannière module DQE désactivé */}
      {!dqeActif && (
        <div style={{ display: "flex", alignItems: "center", gap: 14, background: "#FFF8E8", border: `1px solid ${COLORS.amber}`, borderRadius: 10, padding: "14px 18px", marginBottom: 18 }}>
          <span style={{ fontSize: 24 }}>⚙️</span>
          <div style={{ flex: 1 }}>
            <div style={{ fontSize: 13, fontWeight: 800, color: COLORS.amber }}>Module DQE désactivé sur {chantierFilter}</div>
            <div style={{ fontSize: 12, color: "#64748B", marginTop: 2 }}>
              Le module DQE n'a pas été activé pour ce chantier lors de sa création. Activez-le depuis la fiche du chantier (⚙️ Modules) pour pouvoir saisir et gérer le DQE.
            </div>
          </div>
          <button onClick={() => {
            const cId = state.chantiers.find(c => c.nom === chantierFilter)?.id;
            if (cId) { /* navigation vers fiche chantier */ }
          }} style={{ padding: "8px 14px", background: COLORS.amber, border: "none", borderRadius: 8, color: "#fff", fontWeight: 700, fontSize: 12, cursor: "pointer", whiteSpace: "nowrap" }}>
            Aller à la fiche →
          </button>
        </div>
      )}

      {/* KPIs */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(6, 1fr)", gap: 12, marginBottom: 18 }}>
        {[
          { l: "Montant marché", v: (totalMarche / 1000000).toFixed(1) + " M FCFA", c: COLORS.navy, icon: "📋" },
          { l: "Réalisé cumulé", v: (totalExec / 1000000).toFixed(1) + " M FCFA", c: COLORS.green, icon: "✅" },
          { l: "Reste à réaliser", v: ((totalMarche - totalExec) / 1000000).toFixed(1) + " M FCFA", c: COLORS.amber, icon: "⏳" },
          { l: "Avancement physique", v: txGlobal + "%", c: progressColor(txGlobal), icon: "📊" },
          { l: "Alertes dépassement", v: nbAlerte, c: nbAlerte > 0 ? COLORS.red : COLORS.green, icon: "⚠️" },
          { l: "Alertes financier/stock", v: nbAlerteFinStock, c: nbAlerteFinStock > 0 ? COLORS.red : COLORS.green, icon: "💰" },
        ].map((k, i) => (
          <div key={i} style={{ background: "#fff", borderRadius: 11, padding: "14px 16px", boxShadow: "0 2px 10px rgba(0,0,0,0.05)", borderLeft: `4px solid ${k.c}` }}>
            <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 4 }}>
              <span style={{ fontSize: 18 }}>{k.icon}</span>
              <span style={{ fontSize: 9, color: k.c, fontWeight: 700, background: k.c + "15", padding: "2px 6px", borderRadius: 99 }}>DQE</span>
            </div>
            <div style={{ fontSize: 16, fontWeight: 800, color: k.c, lineHeight: 1.2 }}>{k.v}</div>
            <div style={{ fontSize: 10, color: "#64748B", marginTop: 2 }}>{k.l}</div>
          </div>
        ))}
      </div>

      {/* Barre avancement globale */}
      <div style={{ background: "#fff", borderRadius: 11, padding: "14px 20px", marginBottom: 16, boxShadow: "0 2px 10px rgba(0,0,0,0.05)", display: "flex", alignItems: "center", gap: 14 }}>
        <div style={{ flex: 1 }}>
          <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 6 }}>
            <span style={{ fontSize: 12, fontWeight: 700, color: COLORS.navy }}>Avancement global — {chantierFilter}</span>
            <span style={{ fontSize: 13, fontWeight: 800, color: progressColor(txGlobal) }}>{txGlobal}%</span>
          </div>
          <ProgressBar value={txGlobal} height={12} />
        </div>
        <div style={{ fontSize: 11, color: "#64748B", whiteSpace: "nowrap" }}>
          {allLignes.filter(l => l.statut === "Terminé").length} / {allLignes.length} lignes terminées
        </div>
      </div>

      {/* Zone ajout ligne manuelle */}
      {nouvelleChapLine && (
        <div style={{ background: "#fff", borderRadius: 12, padding: "18px 20px", marginBottom: 16, boxShadow: "0 2px 10px rgba(0,0,0,0.05)", border: `2px solid ${COLORS.lightBlue}` }}>
          <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 14 }}>
            <div style={{ fontSize: 13, fontWeight: 700, color: COLORS.navy }}>+ Nouvelle ligne DQE</div>
            <button onClick={() => setNouvelleChapLine(false)} style={{ background: "none", border: "none", cursor: "pointer", color: "#64748B", fontSize: 16 }}>✕</button>
          </div>
          <div style={{ display: "grid", gridTemplateColumns: "1.5fr 0.7fr 1.8fr 0.6fr 0.8fr 1fr 0.7fr 1fr", gap: 8, alignItems: "end" }}>
            <div>
              <div style={{ fontSize: 10, color: "#64748B", marginBottom: 3, fontWeight: 600 }}>Chapitre *</div>
              <select value={newLine.chapitre} onChange={e => setNewLine(n => ({ ...n, chapitre: e.target.value }))}
                style={{ width: "100%", padding: "7px 10px", border: "1px solid #E2E8F0", borderRadius: 7, fontSize: 12, outline: "none", background: "#fff" }}>
                {DQE_CHAPITRES_STD.map(c => <option key={c}>{c}</option>)}
              </select>
            </div>
            <div>
              <div style={{ fontSize: 10, color: "#64748B", marginBottom: 3, fontWeight: 600 }}>Réf. *</div>
              <input value={newLine.ref} onChange={e => setNewLine(n => ({ ...n, ref: e.target.value }))} placeholder="G-01"
                style={{ width: "100%", padding: "7px 8px", border: "1px solid #E2E8F0", borderRadius: 7, fontSize: 12, outline: "none", boxSizing: "border-box" }} />
            </div>
            <div>
              <div style={{ fontSize: 10, color: "#64748B", marginBottom: 3, fontWeight: 600 }}>Désignation *</div>
              <input value={newLine.designation} onChange={e => setNewLine(n => ({ ...n, designation: e.target.value }))} placeholder="Béton armé poteaux..."
                style={{ width: "100%", padding: "7px 8px", border: "1px solid #E2E8F0", borderRadius: 7, fontSize: 12, outline: "none", boxSizing: "border-box" }} />
            </div>
            <div>
              <div style={{ fontSize: 10, color: "#64748B", marginBottom: 3, fontWeight: 600 }}>Unité</div>
              <select value={newLine.unite} onChange={e => setNewLine(n => ({ ...n, unite: e.target.value }))}
                style={{ width: "100%", padding: "7px 6px", border: "1px solid #E2E8F0", borderRadius: 7, fontSize: 12, outline: "none" }}>
                {DQE_UNITES.map(u => <option key={u}>{u}</option>)}
              </select>
            </div>
            <div>
              <div style={{ fontSize: 10, color: "#64748B", marginBottom: 3, fontWeight: 600 }}>Qté marché *</div>
              <input type="number" value={newLine.qte_marche} onChange={e => setNewLine(n => ({ ...n, qte_marche: e.target.value }))} placeholder="0"
                style={{ width: "100%", padding: "7px 8px", border: "1px solid #E2E8F0", borderRadius: 7, fontSize: 12, outline: "none", boxSizing: "border-box" }} />
            </div>
            <div>
              <div style={{ fontSize: 10, color: "#64748B", marginBottom: 3, fontWeight: 600 }}>PU (FCFA) *</div>
              <input type="number" value={newLine.pu} onChange={e => setNewLine(n => ({ ...n, pu: e.target.value }))} placeholder="0"
                style={{ width: "100%", padding: "7px 8px", border: "1px solid #E2E8F0", borderRadius: 7, fontSize: 12, outline: "none", boxSizing: "border-box" }} />
            </div>
            <div>
              <div style={{ fontSize: 10, color: "#64748B", marginBottom: 3, fontWeight: 600 }}>Statut</div>
              <select value={newLine.statut} onChange={e => setNewLine(n => ({ ...n, statut: e.target.value }))}
                style={{ width: "100%", padding: "7px 6px", border: "1px solid #E2E8F0", borderRadius: 7, fontSize: 12, outline: "none" }}>
                {["Non démarré", "En cours", "Terminé"].map(s => <option key={s}>{s}</option>)}
              </select>
            </div>
            <div style={{ display: "flex", alignItems: "flex-end" }}>
              <button onClick={handleAddLine} style={{ width: "100%", padding: "7px 10px", background: COLORS.amber, border: "none", borderRadius: 7, color: "#fff", fontWeight: 700, fontSize: 13, cursor: "pointer" }}>Ajouter ✓</button>
            </div>
          </div>
          {newLine.qte_marche && newLine.pu && (
            <div style={{ marginTop: 10, fontSize: 12, color: COLORS.green, fontWeight: 700 }}>
              💰 Montant calculé : {(Number(newLine.qte_marche) * Number(newLine.pu)).toLocaleString("fr-FR")} FCFA
            </div>
          )}
        </div>
      )}

      {/* Si aucun DQE pour ce chantier */}
      {chapFiltres.length === 0 && (
        <div style={{ background: "#fff", borderRadius: 14, padding: "60px 24px", textAlign: "center", boxShadow: "0 2px 10px rgba(0,0,0,0.05)" }}>
          <div style={{ fontSize: 56, marginBottom: 16 }}>📭</div>
          <div style={{ fontSize: 18, fontWeight: 800, color: COLORS.navy, marginBottom: 8 }}>Aucun DQE pour ce chantier</div>
          <div style={{ fontSize: 13, color: "#64748B", marginBottom: 24, maxWidth: 420, margin: "0 auto 24px" }}>
            Importez un fichier Excel ou PDF pour déployer automatiquement la décomposition quantitative, ou ajoutez des lignes manuellement.
          </div>
          <div style={{ display: "flex", gap: 12, justifyContent: "center" }}>
            <button onClick={() => setShowImport(true)} style={{ background: COLORS.amber, color: "#fff", border: "none", borderRadius: 9, padding: "12px 24px", fontWeight: 700, cursor: "pointer", fontSize: 14 }}>
              📥 Importer un DQE Excel / PDF
            </button>
            <button onClick={() => setNouvelleChapLine(true)} style={{ background: "#fff", border: `1px solid ${COLORS.lightBlue}`, borderRadius: 9, padding: "12px 24px", fontWeight: 700, cursor: "pointer", fontSize: 13, color: COLORS.lightBlue }}>
              + Saisie manuelle
            </button>
          </div>
        </div>
      )}

      {/* Chapitres DQE */}
      {chapFiltres.map((chap) => {
        const mntCh = chap.lignes.reduce((s, l) => s + l.qte_marche * l.pu, 0);
        const realCh = chap.lignes.reduce((s, l) => s + l.qte_exec * l.pu, 0);
        const txCh = mntCh > 0 ? Math.round((realCh / mntCh) * 100) : 0;
        const isOpen = chapitreOuvert[chap.id] !== false;

        return (
          <div key={chap.id} style={{ background: "#fff", borderRadius: 12, marginBottom: 12, overflow: "hidden", boxShadow: "0 2px 10px rgba(0,0,0,0.05)" }}>
            {/* En-tête chapitre */}
            <div onClick={() => setChapitreOuvert(prev => ({ ...prev, [chap.id]: !isOpen }))}
              style={{ padding: "12px 18px", background: "#F8FAFC", display: "flex", alignItems: "center", gap: 14, cursor: "pointer", borderBottom: isOpen ? "1px solid #E2E8F0" : "none" }}>
              <span style={{ fontSize: 13, color: "#64748B" }}>{isOpen ? "▾" : "▸"}</span>
              <div style={{ flex: 1 }}>
                <div style={{ fontSize: 13, fontWeight: 700, color: COLORS.navy, marginBottom: 5 }}>📂 {chap.chapitre}</div>
                <ProgressBar value={txCh} height={4} />
              </div>
              <div style={{ textAlign: "right", flexShrink: 0 }}>
                <div style={{ fontSize: 12, fontWeight: 800, color: COLORS.navy }}>{(realCh / 1000000).toFixed(2)} M / {(mntCh / 1000000).toFixed(2)} M FCFA</div>
                <div style={{ fontSize: 10, color: progressColor(txCh), fontWeight: 700, marginTop: 2 }}>{txCh}% réalisé · {chap.lignes.length} lignes</div>
              </div>
            </div>

            {/* Tableau lignes */}
            {isOpen && (
              <div>
                {/* En-têtes colonnes */}
                <div style={{ display: "grid", gridTemplateColumns: "0.5fr 2.2fr 0.6fr 0.9fr 1.2fr 0.9fr 1.1fr 1.1fr 0.9fr 80px", background: "#F1F5F9", padding: "8px 18px", borderBottom: "1px solid #E2E8F0" }}>
                  {["Réf.", "Désignation", "Unité", "Qté Marché", "P.U (FCFA)", "Qté Exéc.", "Mnt Marché", "Mnt Réalisé", "Avancement", "Actions"].map((h, i) => (
                    <div key={i} style={{ fontSize: 9, fontWeight: 700, color: "#94A3B8", textTransform: "uppercase", letterSpacing: 0.3 }}>{h}</div>
                  ))}
                </div>

                {chap.lignes.map((l, li) => {
                  const mntM = l.qte_marche * l.pu;
                  const mntR = l.qte_exec * l.pu;
                  const tx = l.qte_marche > 0 ? Math.round((l.qte_exec / l.qte_marche) * 100) : 0;
                  const depassement = l.qte_exec > l.qte_marche;
                  const alerteFin = ligneAlerteFinanciere(l);
                  const ligneEnAlerte = depassement || alerteFin;
                  return (
                    <div key={l.id} style={{ display: "grid", gridTemplateColumns: "0.5fr 2.2fr 0.6fr 0.9fr 1.2fr 0.9fr 1.1fr 1.1fr 0.9fr 80px", padding: "10px 18px", borderBottom: "1px solid #F8FAFC", alignItems: "center", background: ligneEnAlerte ? "#FFF5F5" : li % 2 === 0 ? "#fff" : "#FAFBFC", transition: "background 0.15s" }}>
                      <div style={{ fontSize: 10, color: "#94A3B8", fontFamily: "monospace" }}>{l.ref}</div>
                      <div>
                        <div style={{ fontSize: 12, fontWeight: 600, color: "#334155" }}>{l.designation}</div>
                        {depassement && <div style={{ fontSize: 9, color: COLORS.red, fontWeight: 700, marginTop: 1 }}>⚠ Dépassement quantité</div>}
                        {alerteFin && <div style={{ fontSize: 9, color: COLORS.red, fontWeight: 700, marginTop: 1 }}>🚨 Seuil budget atteint ({(ligneSeuilMontant(l) / 1000000).toFixed(2)} M FCFA — {l.seuilPct ?? 80}%)</div>}
                      </div>
                      <div style={{ fontSize: 11, color: "#64748B" }}>{l.unite}</div>
                      <div style={{ fontSize: 12, fontWeight: 700, color: COLORS.navy }}>{l.qte_marche.toLocaleString("fr-FR")}</div>
                      <div style={{ fontSize: 11, color: "#64748B" }}>{l.pu.toLocaleString("fr-FR")}</div>
                      <div style={{ fontSize: 12, fontWeight: 700, color: depassement ? COLORS.red : l.qte_exec > 0 ? COLORS.green : "#94A3B8" }}>
                        {l.qte_exec.toLocaleString("fr-FR")}
                      </div>
                      <div style={{ fontSize: 11, color: "#64748B" }}>{(mntM / 1000000).toFixed(3)} M</div>
                      <div style={{ fontSize: 12, fontWeight: 700, color: COLORS.navy }}>{(mntR / 1000000).toFixed(3)} M</div>
                      <div>
                        <div style={{ fontSize: 10, fontWeight: 700, color: progressColor(Math.min(tx, 100)), marginBottom: 2 }}>{tx}%</div>
                        <ProgressBar value={Math.min(tx, 100)} height={4} color={depassement ? COLORS.red : undefined} />
                      </div>
                      <div style={{ display: "flex", gap: 4 }}>
                        <button onClick={() => setEditLigne(l)} title="Modifier avec traçabilité"
                          style={{ background: COLORS.amber + "15", border: "none", borderRadius: 5, width: 26, height: 26, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 12 }}>✏️</button>
                        <button title="Voir historique de cette ligne" onClick={() => setShowHistorique(true)}
                          style={{ background: "#F1F5F9", border: "none", borderRadius: 5, width: 26, height: 26, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 12 }}>📜</button>
                      </div>
                    </div>
                  );
                })}

                {/* Sous-total chapitre */}
                <div style={{ display: "grid", gridTemplateColumns: "0.5fr 2.2fr 0.6fr 0.9fr 1.2fr 0.9fr 1.1fr 1.1fr 0.9fr 80px", padding: "10px 18px", background: "#F0F4F8", alignItems: "center" }}>
                  <div style={{ gridColumn: "1/7", fontSize: 11, fontWeight: 800, color: COLORS.navy }}>SOUS-TOTAL — {chap.chapitre}</div>
                  <div style={{ fontSize: 11, fontWeight: 700, color: COLORS.amber }}>{(mntCh / 1000000).toFixed(3)} M</div>
                  <div style={{ fontSize: 12, fontWeight: 800, color: COLORS.navy }}>{(realCh / 1000000).toFixed(3)} M</div>
                  <div style={{ fontSize: 11, fontWeight: 700, color: progressColor(txCh) }}>{txCh}%</div>
                </div>
              </div>
            )}
          </div>
        );
      })}

      {/* Total général */}
      {chapFiltres.length > 0 && (
        <div style={{ background: COLORS.navy, borderRadius: 12, padding: "16px 20px", display: "grid", gridTemplateColumns: "2fr 1fr 1fr 1fr 1fr", gap: 16, marginTop: 4 }}>
          <div>
            <div style={{ color: "rgba(255,255,255,0.6)", fontSize: 11 }}>TOTAL DQE — {chantierFilter}</div>
            <div style={{ color: "#fff", fontSize: 16, fontWeight: 800, marginTop: 2 }}>{allLignes.length} lignes · {chapFiltres.length} chapitres</div>
            <div style={{ color: "rgba(255,255,255,0.5)", fontSize: 10, marginTop: 3 }}>Budget = Σ budgets lignes · toutes charges incluses par ligne</div>
          </div>
          <div>
            <div style={{ color: "rgba(255,255,255,0.6)", fontSize: 10 }}>Budget total (Σ lignes)</div>
            <div style={{ color: COLORS.amber, fontSize: 16, fontWeight: 800 }}>{(totalMarche / 1000000).toFixed(2)} M FCFA</div>
          </div>
          <div>
            <div style={{ color: "rgba(255,255,255,0.6)", fontSize: 10 }}>Réalisé cumulé (Σ lignes)</div>
            <div style={{ color: COLORS.green, fontSize: 16, fontWeight: 800 }}>{(totalExec / 1000000).toFixed(2)} M FCFA</div>
          </div>
          <div>
            <div style={{ color: "rgba(255,255,255,0.6)", fontSize: 10 }}>Reste à réaliser</div>
            <div style={{ color: COLORS.amber, fontSize: 14, fontWeight: 800 }}>{((totalMarche - totalExec) / 1000000).toFixed(2)} M FCFA</div>
          </div>
          <div>
            <div style={{ color: "rgba(255,255,255,0.6)", fontSize: 10 }}>Avancement global</div>
            <div style={{ color: progressColor(txGlobal), fontSize: 20, fontWeight: 900 }}>{txGlobal}%</div>
          </div>
        </div>
      )}
    </div>
  );
}

// ─── LOGISTIQUE PAGE ────────────────────────────────────────────────────
const LOGISTIQUE_CATEGORIES = {
  engin: ["Bulldozer / Tractopel", "Pelle hydraulique", "Niveleuse", "Compacteur", "Chargeuse", "Grue mobile", "Nacelle", "Bétonnière", "Finisseur", "Autre engin"],
  vehicule: ["Camion benne", "Camion citerne", "Camion plateau", "Pick-up 4×4", "Minibus chantier", "Voiture de liaison", "Autre véhicule"],
};
const LOGISTIQUE_STATUTS = ["Actif", "Disponible", "En maintenance", "Immobilisé", "Hors service"];
const LOGISTIQUE_ETATS = ["Neuf", "Bon", "Moyen", "Dégradé", "Hors service"];
const CARBURANTS = ["Gasoil", "Essence", "Gas-oil + Lubrifiant"];
const STATUT_COLOR = { "Actif": COLORS.green, "Disponible": COLORS.lightBlue, "En maintenance": COLORS.amber, "Immobilisé": COLORS.red, "Hors service": "#94A3B8" };
const ETAT_COLOR = { "Neuf": "#6366F1", "Bon": COLORS.green, "Moyen": COLORS.amber, "Dégradé": COLORS.red, "Hors service": "#94A3B8" };
const TYPE_ICON = { engin: "🚜", vehicule: "🚛" };

const logistiqueData = [
  { id:"L001", nom:"Bulldozer CAT D6", type:"engin", categorie:"Bulldozer / Tractopel", immat:"CI-1832-BTP", marque:"Caterpillar", modele:"D6N", annee:2019, chantier:"Mac Azaguié", statut:"Actif", etat:"Bon", heures:3180, km:null, chauffeur:"Traoré Boubacar", mecano:"Diomandé K.", dernierEntretien:"01/06/26", prochainEntretien:"01/09/26", carburant:"Gasoil", consommation:28, suiviCarburant:[{ date:"28/06/26", litres:280, montant:364000, station:"Shell Yopougon" },{ date:"15/06/26", litres:300, montant:390000, station:"Total Adjamé" }], suiviMecanique:[{ date:"01/06/26", type:"Vidange + filtres", mecano:"Diomandé K.", pieces:["Filtre à huile","Filtre gasoil","Huile moteur 20L"], cout:185000, motif:"Entretien périodique 250h" }], suiviTechnique:[{ date:"20/06/26", nature:"Contrôle chenilles", resultat:"RAS", technicien:"Traoré B." }], journalTravail:[{ date:"30/06/26", heuresDebut:7, heuresFin:17, heures:10, chantier:"Mac Azaguié", operateur:"Traoré B.", obs:"" },{ date:"29/06/26", heuresDebut:7, heuresFin:12, heures:5, chantier:"Mac Azaguié", operateur:"Traoré B.", obs:"Arrêt pluie" }] },
  { id:"L002", nom:"Pelle hydraulique KOMATSU PC200", type:"engin", categorie:"Pelle hydraulique", immat:"CI-4401-BTP", marque:"Komatsu", modele:"PC200-8", annee:2020, chantier:"Projet INJS", statut:"Actif", etat:"Bon", heures:2450, km:null, chauffeur:"Sanogo Raoul", mecano:"Koné M.", dernierEntretien:"10/06/26", prochainEntretien:"10/09/26", carburant:"Gasoil", consommation:22, suiviCarburant:[{ date:"27/06/26", litres:220, montant:286000, station:"Total Bouaké" }], suiviMecanique:[{ date:"10/06/26", type:"Vidange complète", mecano:"Koné M.", pieces:["Filtre à huile","Huile hydraulique 30L","Joint racleur"], cout:240000, motif:"500h compteur" }], suiviTechnique:[{ date:"15/06/26", nature:"Graissage bras", resultat:"Effectué", technicien:"Sanogo R." }], journalTravail:[{ date:"30/06/26", heuresDebut:7, heuresFin:18, heures:11, chantier:"Projet INJS", operateur:"Sanogo R.", obs:"" }] },
  { id:"L003", nom:"Niveleuse KOMATSU GD555", type:"engin", categorie:"Niveleuse", immat:"CI-9901-BTP", marque:"Komatsu", modele:"GD555-3", annee:2017, chantier:"Mac Azaguié", statut:"En maintenance", etat:"Dégradé", heures:5620, km:null, chauffeur:"—", mecano:"Bamba T.", dernierEntretien:"20/06/26", prochainEntretien:"25/06/26", carburant:"Gasoil", consommation:35, suiviCarburant:[], suiviMecanique:[{ date:"20/06/26", type:"Réparation hydraulique", mecano:"Bamba T.", pieces:["Vérin hydraulique bras","Joint haute pression × 4","Durite flexible"], cout:780000, motif:"Fuite hydraulique bras de lame" }], suiviTechnique:[{ date:"20/06/26", nature:"Diagnostic hydraulique", resultat:"Fuite vérin bras droit", technicien:"Bamba T." }], journalTravail:[] },
  { id:"L004", nom:"Bétonnière 500L", type:"engin", categorie:"Bétonnière", immat:"—", marque:"ALTRAD", modele:"B500", annee:2022, chantier:"Cité Pénitentiaire Korhogo", statut:"Actif", etat:"Moyen", heures:840, km:null, chauffeur:"Gbané Lassina", mecano:"Coulibaly A.", dernierEntretien:"17/06/26", prochainEntretien:"17/07/26", carburant:"Gasoil", consommation:4, suiviCarburant:[{ date:"25/06/26", litres:40, montant:52000, station:"Portable" }], suiviMecanique:[{ date:"17/06/26", type:"Nettoyage + graissage", mecano:"Coulibaly A.", pieces:["Graisse lithium 500g"], cout:18000, motif:"Nettoyage hebdomadaire" }], suiviTechnique:[], journalTravail:[{ date:"30/06/26", heuresDebut:7, heuresFin:16, heures:9, chantier:"Cité Pénitentiaire Korhogo", operateur:"Gbané L.", obs:"" }] },
  { id:"L005", nom:"Camion benne 15T MAN", type:"vehicule", categorie:"Camion benne", immat:"CI-7743-A", marque:"MAN", modele:"TGS 33.400", annee:2018, chantier:"Multi", statut:"Actif", etat:"Bon", heures:null, km:187430, chauffeur:"Diallo Mamadou", mecano:"Yao K.", dernierEntretien:"05/06/26", prochainEntretien:"05/09/26", carburant:"Gasoil", consommation:32, suiviCarburant:[{ date:"29/06/26", litres:320, montant:416000, station:"Shell Adjamé" },{ date:"20/06/26", litres:300, montant:390000, station:"Total Port-Bouët" }], suiviMecanique:[{ date:"05/06/26", type:"Vidange + pneumatiques", mecano:"Yao K.", pieces:["Huile moteur 15L","Pneu avant droit 315/80R22.5"], cout:420000, motif:"100 000 km / 6 mois" }], suiviTechnique:[{ date:"01/06/26", nature:"Contrôle technique", resultat:"Valide jusqu'au 01/06/27", technicien:"SOTRA-CI" }], journalTravail:[{ date:"30/06/26", heuresDebut:6, heuresFin:18, heures:12, chantier:"Multi", operateur:"Diallo M.", obs:"3 rotations Adjamé→Port-Bouët" }] },
  { id:"L006", nom:"Pick-up 4×4 Toyota Hilux", type:"vehicule", categorie:"Pick-up 4×4", immat:"CI-2241-C", marque:"Toyota", modele:"Hilux 2.8 D4D", annee:2023, chantier:"Multi", statut:"Actif", etat:"Bon", heures:null, km:43200, chauffeur:"Konan Brice", mecano:"Yao K.", dernierEntretien:"25/05/26", prochainEntretien:"25/08/26", carburant:"Gasoil", consommation:10, suiviCarburant:[{ date:"28/06/26", litres:60, montant:78000, station:"Total Cocody" }], suiviMecanique:[{ date:"25/05/26", type:"Vidange 10 000 km", mecano:"Yao K.", pieces:["Huile 5W30 6L","Filtre à huile"], cout:85000, motif:"Entretien 40 000 km" }], suiviTechnique:[], journalTravail:[{ date:"30/06/26", heuresDebut:7, heuresFin:18, heures:11, chantier:"Multi", operateur:"Konan B.", obs:"Direction Technique" }] },
  { id:"L007", nom:"Grue mobile 50T TADANO", type:"engin", categorie:"Grue mobile", immat:"CI-4521-BTP", marque:"Tadano", modele:"GR-500N", annee:2016, chantier:"Gaba", statut:"Actif", etat:"Bon", heures:1240, km:null, chauffeur:"Koné Armel", mecano:"Diomandé K.", dernierEntretien:"10/06/26", prochainEntretien:"10/09/26", carburant:"Gasoil", consommation:40, suiviCarburant:[{ date:"25/06/26", litres:200, montant:260000, station:"Total Plateau" }], suiviMecanique:[{ date:"10/06/26", type:"Inspection structure + graissage", mecano:"Diomandé K.", pieces:["Graisse haute performance 2kg","Câble levage contrôle"], cout:120000, motif:"Entretien trimestriel" }], suiviTechnique:[{ date:"10/06/26", nature:"Inspection charge nominale", resultat:"OK — certicat valide", technicien:"Bureau Véritas CI" }], journalTravail:[{ date:"30/06/26", heuresDebut:7, heuresFin:17, heures:10, chantier:"Gaba", operateur:"Koné A.", obs:"Levage charpente R+4" }] },
];

// ─── FICHE LOGISTIQUE (modal de suivi complet) ─────────────────────────
function FicheLogistiqueModal({ engin, onClose, onUpdate }) {
  const [onglet, setOnglet] = useState("identite");
  const [data, setData] = useState(engin);
  const [showAddCarb, setShowAddCarb] = useState(false);
  const [showAddMeca, setShowAddMeca] = useState(false);
  const [showAddJournal, setShowAddJournal] = useState(false);
  const [showAddTech, setShowAddTech] = useState(false);

  const [formCarb, setFormCarb] = useState({ date:"", litres:"", montant:"", station:"" });
  const [formMeca, setFormMeca] = useState({ date:"", type:"", mecano:"", pieces:"", cout:"", motif:"" });
  const [formJournal, setFormJournal] = useState({ date:"", heuresDebut:"", heuresFin:"", chantier:"", operateur:"", obs:"" });
  const [formTech, setFormTech] = useState({ date:"", nature:"", resultat:"", technicien:"" });

  const totalCarburant = (data.suiviCarburant||[]).reduce((s,c)=>s+Number(c.litres||0),0);
  const coutCarburant  = (data.suiviCarburant||[]).reduce((s,c)=>s+Number(c.montant||0),0);
  const coutMeca       = (data.suiviMecanique||[]).reduce((s,m)=>s+Number(m.cout||0),0);
  const totalHeuresTravail = (data.journalTravail||[]).reduce((s,j)=>s+Number(j.heures||0),0);

  const save = (d) => { setData(d); onUpdate(d); };

  const addCarburant = () => {
    if (!formCarb.date || !formCarb.litres) return;
    save({ ...data, suiviCarburant: [{ ...formCarb, litres: Number(formCarb.litres), montant: Number(formCarb.montant) }, ...(data.suiviCarburant||[])] });
    setFormCarb({ date:"", litres:"", montant:"", station:"" }); setShowAddCarb(false);
  };
  const addMecanique = () => {
    if (!formMeca.date || !formMeca.type) return;
    const pieces = formMeca.pieces ? formMeca.pieces.split(",").map(p=>p.trim()).filter(Boolean) : [];
    save({ ...data, suiviMecanique: [{ ...formMeca, pieces, cout: Number(formMeca.cout) }, ...(data.suiviMecanique||[])] });
    setFormMeca({ date:"", type:"", mecano:"", pieces:"", cout:"", motif:"" }); setShowAddMeca(false);
  };
  const addJournal = () => {
    if (!formJournal.date) return;
    const heures = formJournal.heuresDebut && formJournal.heuresFin ? Number(formJournal.heuresFin) - Number(formJournal.heuresDebut) : 0;
    save({ ...data, journalTravail: [{ ...formJournal, heures, heuresDebut: Number(formJournal.heuresDebut), heuresFin: Number(formJournal.heuresFin) }, ...(data.journalTravail||[])] });
    setFormJournal({ date:"", heuresDebut:"", heuresFin:"", chantier:"", operateur:"", obs:"" }); setShowAddJournal(false);
  };
  const addTechnique = () => {
    if (!formTech.date || !formTech.nature) return;
    save({ ...data, suiviTechnique: [{ ...formTech }, ...(data.suiviTechnique||[])] });
    setFormTech({ date:"", nature:"", resultat:"", technicien:"" }); setShowAddTech(false);
  };

  const ONGLETS = [
    { id:"identite", label:"🪪 Identité" },
    { id:"journal", label:"📅 Journal travail" },
    { id:"carburant", label:"⛽ Carburant" },
    { id:"mecanique", label:"🔧 Mécanique" },
    { id:"technique", label:"🔍 Technique" },
  ];

  const Input = ({ label, value, onChange, type="text", placeholder="" }) => (
    <div style={{ marginBottom:10 }}>
      <label style={{ fontSize:11, fontWeight:700, color:"#475569", display:"block", marginBottom:3 }}>{label}</label>
      <input type={type} value={value} onChange={e=>onChange(e.target.value)} placeholder={placeholder}
        style={{ width:"100%", padding:"7px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12, outline:"none", boxSizing:"border-box" }} />
    </div>
  );
  const AddBtn = ({ onClick, label }) => (
    <button onClick={onClick} style={{ padding:"6px 14px", background:COLORS.amber, border:"none", borderRadius:7, color:"#fff", fontWeight:700, fontSize:11, cursor:"pointer", marginBottom:12 }}>{label}</button>
  );

  return (
    <div style={{ position:"fixed", inset:0, background:"rgba(15,45,74,0.7)", zIndex:1200, display:"flex", alignItems:"center", justifyContent:"center", backdropFilter:"blur(4px)" }}
      onClick={e=>e.target===e.currentTarget&&onClose()}>
      <div style={{ background:"#fff", borderRadius:16, width:720, maxHeight:"90vh", display:"flex", flexDirection:"column", boxShadow:"0 24px 80px rgba(0,0,0,0.25)", overflow:"hidden" }}>
        {/* Header */}
        <div style={{ background:COLORS.navy, padding:"14px 22px", display:"flex", justifyContent:"space-between", alignItems:"center" }}>
          <div>
            <div style={{ color:COLORS.amber, fontSize:10, fontWeight:700, letterSpacing:1.5, textTransform:"uppercase" }}>{data.type === "engin" ? "ENGIN" : "VÉHICULE"} · {data.id}</div>
            <div style={{ color:"#fff", fontSize:16, fontWeight:800, marginTop:2 }}>{TYPE_ICON[data.type]} {data.nom}</div>
            <div style={{ color:"rgba(255,255,255,0.6)", fontSize:11, marginTop:2 }}>{data.immat} · {data.marque} {data.modele} · {data.annee}</div>
          </div>
          <div style={{ display:"flex", flexDirection:"column", alignItems:"flex-end", gap:6 }}>
            <Badge label={data.statut} color={STATUT_COLOR[data.statut]||"#888"} />
            <Badge label={data.etat} color={ETAT_COLOR[data.etat]||"#888"} />
          </div>
        </div>

        {/* KPIs rapides */}
        <div style={{ display:"grid", gridTemplateColumns:"repeat(4,1fr)", gap:0, borderBottom:"1px solid #E2E8F0" }}>
          {[
            { l:"Heures totales", v: data.heures ? data.heures+"h" : "—", c:COLORS.navy },
            { l:"Km totaux",      v: data.km ? data.km.toLocaleString("fr-FR")+" km" : "—", c:COLORS.navy },
            { l:"Carburant (L)",  v: totalCarburant+" L", c:COLORS.amber },
            { l:"Coût mécanique", v: (coutMeca/1000).toFixed(0)+" k FCFA", c:COLORS.red },
          ].map((k,i)=>(
            <div key={i} style={{ padding:"12px 16px", background:i%2===0?"#F8FAFC":"#fff", borderRight:i<3?"1px solid #E2E8F0":"none" }}>
              <div style={{ fontSize:10, color:"#94A3B8" }}>{k.l}</div>
              <div style={{ fontSize:14, fontWeight:800, color:k.c }}>{k.v}</div>
            </div>
          ))}
        </div>

        {/* Onglets */}
        <div style={{ display:"flex", borderBottom:"1px solid #E2E8F0", background:"#F8FAFC" }}>
          {ONGLETS.map(o=>(
            <button key={o.id} onClick={()=>setOnglet(o.id)} style={{ flex:1, padding:"10px 6px", border:"none", borderBottom:`3px solid ${onglet===o.id?COLORS.amber:"transparent"}`, background:"none", fontSize:11, fontWeight:700, color:onglet===o.id?COLORS.navy:"#94A3B8", cursor:"pointer" }}>{o.label}</button>
          ))}
        </div>

        {/* Contenu onglet */}
        <div style={{ overflowY:"auto", flex:1, padding:"18px 22px" }}>

          {/* ── IDENTITÉ ── */}
          {onglet==="identite" && (
            <div>
              <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:14 }}>
                {[
                  ["Identifiant",     data.id],          ["Type",            data.type === "engin" ? "Engin" : "Véhicule"],
                  ["Catégorie",       data.categorie],   ["Marque",          data.marque],
                  ["Modèle",          data.modele],      ["Année",           data.annee],
                  ["Immatriculation", data.immat],       ["Chantier actuel", data.chantier],
                  ["Chauffeur / Opérateur", data.chauffeur], ["Mécanicien référent", data.mecano],
                  ["Carburant",       data.carburant],   ["Consommation moy.", `${data.consommation} L/h ou L/100`],
                  ["Dernier entretien", data.dernierEntretien], ["Prochain entretien", data.prochainEntretien],
                ].map(([l,v],i)=>(
                  <div key={i} style={{ padding:"10px 12px", background:"#F8FAFC", borderRadius:8 }}>
                    <div style={{ fontSize:10, color:"#94A3B8", fontWeight:600 }}>{l}</div>
                    <div style={{ fontSize:13, fontWeight:700, color:COLORS.navy, marginTop:2 }}>{v || "—"}</div>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* ── JOURNAL DE TRAVAIL ── */}
          {onglet==="journal" && (
            <div>
              <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:10 }}>
                <div>
                  <span style={{ fontSize:12, fontWeight:700, color:COLORS.navy }}>Journal de travail quotidien</span>
                  <span style={{ fontSize:11, color:"#94A3B8", marginLeft:8 }}>Total : {totalHeuresTravail}h de service enregistrées</span>
                </div>
                <AddBtn onClick={()=>setShowAddJournal(!showAddJournal)} label="+ Ajouter entrée" />
              </div>
              {showAddJournal && (
                <div style={{ background:"#F0F9FF", border:"1px solid #BAE6FD", borderRadius:9, padding:14, marginBottom:14 }}>
                  <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr 1fr", gap:8 }}>
                    <Input label="Date" value={formJournal.date} onChange={v=>setFormJournal(f=>({...f,date:v}))} type="date" />
                    <Input label="Heure début" value={formJournal.heuresDebut} onChange={v=>setFormJournal(f=>({...f,heuresDebut:v}))} type="number" placeholder="7" />
                    <Input label="Heure fin" value={formJournal.heuresFin} onChange={v=>setFormJournal(f=>({...f,heuresFin:v}))} type="number" placeholder="17" />
                  </div>
                  <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:8 }}>
                    <Input label="Chantier" value={formJournal.chantier} onChange={v=>setFormJournal(f=>({...f,chantier:v}))} placeholder="Ex: Mac Azaguié" />
                    <Input label="Opérateur" value={formJournal.operateur} onChange={v=>setFormJournal(f=>({...f,operateur:v}))} placeholder="Nom du chauffeur" />
                  </div>
                  <Input label="Observations" value={formJournal.obs} onChange={v=>setFormJournal(f=>({...f,obs:v}))} placeholder="Ex: Arrêt pluie, panne, rotation..." />
                  <button onClick={addJournal} style={{ padding:"7px 18px", background:COLORS.green, border:"none", borderRadius:7, color:"#fff", fontWeight:700, fontSize:12, cursor:"pointer" }}>Enregistrer</button>
                </div>
              )}
              <div style={{ display:"grid", gridTemplateColumns:"0.8fr 0.6fr 0.6fr 1.2fr 1fr 1.5fr", padding:"0 4px 8px", fontSize:10, fontWeight:700, color:"#94A3B8", textTransform:"uppercase" }}>
                <div>Date</div><div>Début</div><div>Fin</div><div>Durée</div><div>Opérateur</div><div>Chantier / Obs</div>
              </div>
              {(data.journalTravail||[]).length === 0 && <div style={{ fontSize:11, color:"#94A3B8", padding:"12px 0" }}>Aucune entrée de journal.</div>}
              {(data.journalTravail||[]).map((j,i)=>(
                <div key={i} style={{ display:"grid", gridTemplateColumns:"0.8fr 0.6fr 0.6fr 1.2fr 1fr 1.5fr", padding:"8px 4px", borderTop:"1px solid #F1F5F9", alignItems:"center" }}>
                  <div style={{ fontSize:12, color:"#334155" }}>{j.date}</div>
                  <div style={{ fontSize:12, color:"#64748B" }}>{j.heuresDebut}h00</div>
                  <div style={{ fontSize:12, color:"#64748B" }}>{j.heuresFin}h00</div>
                  <div style={{ fontSize:13, fontWeight:700, color:COLORS.navy }}>{j.heures}h de travail</div>
                  <div style={{ fontSize:12, color:"#334155" }}>{j.operateur||"—"}</div>
                  <div style={{ fontSize:11, color:"#64748B" }}>{j.chantier}{j.obs ? ` · ${j.obs}` : ""}</div>
                </div>
              ))}
            </div>
          )}

          {/* ── CARBURANT ── */}
          {onglet==="carburant" && (
            <div>
              <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:10 }}>
                <div>
                  <span style={{ fontSize:12, fontWeight:700, color:COLORS.navy }}>Approvisionnement carburant</span>
                  <span style={{ fontSize:11, color:"#94A3B8", marginLeft:8 }}>{totalCarburant} L · {(coutCarburant/1000).toFixed(0)} k FCFA</span>
                </div>
                <AddBtn onClick={()=>setShowAddCarb(!showAddCarb)} label="+ Approvisionnement" />
              </div>
              {showAddCarb && (
                <div style={{ background:"#FFF8E8", border:"1px solid #FCD34D", borderRadius:9, padding:14, marginBottom:14 }}>
                  <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr 1fr 1fr", gap:8 }}>
                    <Input label="Date" value={formCarb.date} onChange={v=>setFormCarb(f=>({...f,date:v}))} type="date" />
                    <Input label="Litres" value={formCarb.litres} onChange={v=>setFormCarb(f=>({...f,litres:v}))} type="number" placeholder="Ex: 200" />
                    <Input label="Montant (FCFA)" value={formCarb.montant} onChange={v=>setFormCarb(f=>({...f,montant:v}))} type="number" placeholder="Ex: 260000" />
                    <Input label="Station / Fournisseur" value={formCarb.station} onChange={v=>setFormCarb(f=>({...f,station:v}))} placeholder="Ex: Total Adjamé" />
                  </div>
                  <button onClick={addCarburant} style={{ padding:"7px 18px", background:COLORS.amber, border:"none", borderRadius:7, color:"#fff", fontWeight:700, fontSize:12, cursor:"pointer" }}>Enregistrer</button>
                </div>
              )}
              <div style={{ display:"grid", gridTemplateColumns:"0.8fr 0.6fr 1fr 1.2fr", padding:"0 4px 8px", fontSize:10, fontWeight:700, color:"#94A3B8", textTransform:"uppercase" }}>
                <div>Date</div><div>Litres</div><div>Montant FCFA</div><div>Station / Fournisseur</div>
              </div>
              {(data.suiviCarburant||[]).length === 0 && <div style={{ fontSize:11, color:"#94A3B8", padding:"12px 0" }}>Aucun approvisionnement enregistré.</div>}
              {(data.suiviCarburant||[]).map((c,i)=>(
                <div key={i} style={{ display:"grid", gridTemplateColumns:"0.8fr 0.6fr 1fr 1.2fr", padding:"8px 4px", borderTop:"1px solid #F1F5F9", alignItems:"center" }}>
                  <div style={{ fontSize:12, color:"#334155" }}>{c.date}</div>
                  <div style={{ fontSize:13, fontWeight:700, color:COLORS.amber }}>{c.litres} L</div>
                  <div style={{ fontSize:12, fontWeight:700, color:COLORS.navy }}>{Number(c.montant).toLocaleString("fr-FR")} FCFA</div>
                  <div style={{ fontSize:12, color:"#64748B" }}>{c.station}</div>
                </div>
              ))}
            </div>
          )}

          {/* ── MÉCANIQUE ── */}
          {onglet==="mecanique" && (
            <div>
              <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:10 }}>
                <div>
                  <span style={{ fontSize:12, fontWeight:700, color:COLORS.navy }}>Suivi mécanique & pièces</span>
                  <span style={{ fontSize:11, color:"#94A3B8", marginLeft:8 }}>Coût total : {(coutMeca/1000).toFixed(0)} k FCFA</span>
                </div>
                <AddBtn onClick={()=>setShowAddMeca(!showAddMeca)} label="+ Intervention" />
              </div>
              {showAddMeca && (
                <div style={{ background:"#FFF5F5", border:"1px solid #FCA5A5", borderRadius:9, padding:14, marginBottom:14 }}>
                  <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr 1fr", gap:8 }}>
                    <Input label="Date" value={formMeca.date} onChange={v=>setFormMeca(f=>({...f,date:v}))} type="date" />
                    <Input label="Type d'intervention" value={formMeca.type} onChange={v=>setFormMeca(f=>({...f,type:v}))} placeholder="Ex: Vidange, Réparation..." />
                    <Input label="Mécanicien" value={formMeca.mecano} onChange={v=>setFormMeca(f=>({...f,mecano:v}))} placeholder="Nom mécanicien" />
                  </div>
                  <Input label="Pièces remplacées (séparées par virgule)" value={formMeca.pieces} onChange={v=>setFormMeca(f=>({...f,pieces:v}))} placeholder="Ex: Filtre à huile, Courroie, Joint" />
                  <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:8 }}>
                    <Input label="Coût total (FCFA)" value={formMeca.cout} onChange={v=>setFormMeca(f=>({...f,cout:v}))} type="number" placeholder="Ex: 185000" />
                    <Input label="Motif / Contexte" value={formMeca.motif} onChange={v=>setFormMeca(f=>({...f,motif:v}))} placeholder="Ex: Fuite détectée, entretien 500h" />
                  </div>
                  <button onClick={addMecanique} style={{ padding:"7px 18px", background:COLORS.red, border:"none", borderRadius:7, color:"#fff", fontWeight:700, fontSize:12, cursor:"pointer" }}>Enregistrer</button>
                </div>
              )}
              {(data.suiviMecanique||[]).length === 0 && <div style={{ fontSize:11, color:"#94A3B8", padding:"12px 0" }}>Aucune intervention enregistrée.</div>}
              {(data.suiviMecanique||[]).map((m,i)=>(
                <div key={i} style={{ background:"#F8FAFC", borderRadius:9, padding:"12px 16px", marginBottom:10, border:"1px solid #E2E8F0" }}>
                  <div style={{ display:"flex", justifyContent:"space-between", alignItems:"flex-start", marginBottom:8 }}>
                    <div>
                      <div style={{ fontSize:13, fontWeight:700, color:COLORS.navy }}>{m.type}</div>
                      <div style={{ fontSize:11, color:"#64748B" }}>{m.date} · Mécanicien : <strong>{m.mecano}</strong></div>
                    </div>
                    <div style={{ fontSize:13, fontWeight:800, color:COLORS.red }}>{Number(m.cout).toLocaleString("fr-FR")} FCFA</div>
                  </div>
                  {m.motif && <div style={{ fontSize:11, color:"#64748B", fontStyle:"italic", marginBottom:6 }}>"{m.motif}"</div>}
                  {(m.pieces||[]).length > 0 && (
                    <div style={{ display:"flex", flexWrap:"wrap", gap:4 }}>
                      {m.pieces.map((p,pi)=>(
                        <span key={pi} style={{ background:COLORS.red+"15", color:COLORS.red, fontSize:10, fontWeight:600, padding:"3px 8px", borderRadius:99 }}>🔩 {p}</span>
                      ))}
                    </div>
                  )}
                </div>
              ))}
            </div>
          )}

          {/* ── TECHNIQUE ── */}
          {onglet==="technique" && (
            <div>
              <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:10 }}>
                <span style={{ fontSize:12, fontWeight:700, color:COLORS.navy }}>Suivi technique & contrôles</span>
                <AddBtn onClick={()=>setShowAddTech(!showAddTech)} label="+ Contrôle" />
              </div>
              {showAddTech && (
                <div style={{ background:"#F0FDF4", border:"1px solid #86EFAC", borderRadius:9, padding:14, marginBottom:14 }}>
                  <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:8 }}>
                    <Input label="Date" value={formTech.date} onChange={v=>setFormTech(f=>({...f,date:v}))} type="date" />
                    <Input label="Nature du contrôle" value={formTech.nature} onChange={v=>setFormTech(f=>({...f,nature:v}))} placeholder="Ex: Contrôle technique, Visite périodique" />
                    <Input label="Résultat / Observations" value={formTech.resultat} onChange={v=>setFormTech(f=>({...f,resultat:v}))} placeholder="Ex: RAS, Anomalie détectée" />
                    <Input label="Technicien / Organisme" value={formTech.technicien} onChange={v=>setFormTech(f=>({...f,technicien:v}))} placeholder="Ex: Bureau Véritas CI" />
                  </div>
                  <button onClick={addTechnique} style={{ padding:"7px 18px", background:COLORS.green, border:"none", borderRadius:7, color:"#fff", fontWeight:700, fontSize:12, cursor:"pointer" }}>Enregistrer</button>
                </div>
              )}
              {(data.suiviTechnique||[]).length === 0 && <div style={{ fontSize:11, color:"#94A3B8", padding:"12px 0" }}>Aucun contrôle technique enregistré.</div>}
              {(data.suiviTechnique||[]).map((t,i)=>(
                <div key={i} style={{ display:"flex", justifyContent:"space-between", alignItems:"center", padding:"10px 12px", borderRadius:8, background:"#F0FDF4", border:"1px solid #86EFAC", marginBottom:8 }}>
                  <div>
                    <div style={{ fontSize:12, fontWeight:700, color:COLORS.navy }}>{t.nature}</div>
                    <div style={{ fontSize:11, color:"#64748B" }}>{t.date} · {t.technicien}</div>
                  </div>
                  <div style={{ fontSize:12, fontWeight:600, color:COLORS.green }}>{t.resultat}</div>
                </div>
              ))}
            </div>
          )}
        </div>

        <div style={{ padding:"12px 22px", borderTop:"1px solid #E2E8F0", display:"flex", justifyContent:"flex-end" }}>
          <button onClick={onClose} style={{ padding:"9px 22px", background:COLORS.navy, border:"none", borderRadius:8, color:"#fff", fontWeight:700, fontSize:13, cursor:"pointer" }}>Fermer la fiche</button>
        </div>
      </div>
    </div>
  );
}

function LogistiquePage() {
  const { addNotification } = useAppData();
  const [logistique, setLogistique] = useEntity('logistique');
  const [chantiersOptions] = useEntity('chantiers');
  const [categorie, setCategorie] = useState("tous");      // "tous"|"engin"|"vehicule"
  const [filterStatut, setFilterStatut] = useState("Tous");
  const [fiche, setFiche] = useState(null);                // engin sélectionné pour la fiche
  const [showAdd, setShowAdd] = useState(false);
  const [form, setForm] = useState({ nom:"", type:"engin", categorie:"Bulldozer / Tractopel", immat:"", marque:"", modele:"", annee:"", chantier:"", chauffeur:"", mecano:"", carburant:"Gasoil", consommation:"" });

  const categoriesFiltrees = categorie === "tous" ? logistique : logistique.filter(e=>e.type===categorie);
  const filtered = filterStatut === "Tous" ? categoriesFiltrees : categoriesFiltrees.filter(e=>e.statut===filterStatut);

  const nbEngins    = logistique.filter(e=>e.type==="engin").length;
  const nbVehicules = logistique.filter(e=>e.type==="vehicule").length;
  const nbActif     = logistique.filter(e=>e.statut==="Actif").length;
  const nbMaintenance = logistique.filter(e=>e.statut==="En maintenance").length;
  const nbImmobilise = logistique.filter(e=>["Immobilisé","Hors service"].includes(e.statut)).length;

  const enregistrer = () => {
    if (!form.nom.trim()) return;
    const newId = `L${String(logistique.length+1).padStart(3,"0")}`;
    const nouvel = { ...form, id:newId, statut:"Disponible", etat:"Bon", heures:0, km:null, annee:Number(form.annee)||new Date().getFullYear(), consommation:Number(form.consommation)||0, dernierEntretien:new Date().toLocaleDateString("fr-FR"), prochainEntretien:"—", suiviCarburant:[], suiviMecanique:[], suiviTechnique:[], journalTravail:[] };
    setLogistique(l=>[...l, nouvel]);
    addNotification(`${form.type==="engin"?"Engin":"Véhicule"} "${form.nom}" enregistré dans la logistique`, "success");
    setForm({ nom:"", type:"engin", categorie:"Bulldozer / Tractopel", immat:"", marque:"", modele:"", annee:"", chantier:"", chauffeur:"", mecano:"", carburant:"Gasoil", consommation:"" });
    setShowAdd(false);
  };

  const updateFiche = (updated) => {
    setLogistique(l=>l.map(e=>e.id===updated.id?updated:e));
  };

  return (
    <div style={{ padding:"24px 28px" }}>

      {/* Modal ajout */}
      {showAdd && (
        <div style={{ position:"fixed", inset:0, background:"rgba(15,45,74,0.55)", zIndex:1100, display:"flex", alignItems:"center", justifyContent:"center" }}
          onClick={e=>e.target===e.currentTarget&&setShowAdd(false)}>
          <div style={{ background:"#fff", borderRadius:14, padding:28, width:520, maxHeight:"85vh", overflowY:"auto", boxShadow:"0 20px 60px rgba(0,0,0,0.22)" }}>
            <div style={{ fontSize:15, fontWeight:800, color:COLORS.navy, marginBottom:16 }}>🚜 Enregistrer un engin / véhicule</div>
            <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:10 }}>
              {[["Nom / Désignation","nom","text","Ex: Bulldozer CAT D6"],["Immatriculation","immat","text","Ex: CI-1234-BTP"],["Marque","marque","text","Ex: Caterpillar"],["Modèle","modele","text","Ex: D6N"],["Année","annee","number","Ex: 2020"],["Consommation moy. (L/h ou L/100)","consommation","number","Ex: 28"],["Chauffeur / Opérateur","chauffeur","text","Nom"],["Mécanicien référent","mecano","text","Nom"]].map(([label,key,type,ph])=>(
                <div key={key}>
                  <label style={{ fontSize:11, fontWeight:700, color:"#475569", display:"block", marginBottom:3 }}>{label}</label>
                  <input type={type} value={form[key]} onChange={e=>setForm(f=>({...f,[key]:e.target.value}))} placeholder={ph}
                    style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12, outline:"none", boxSizing:"border-box" }} />
                </div>
              ))}
            </div>
            <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr 1fr", gap:10, marginTop:10 }}>
              <div>
                <label style={{ fontSize:11, fontWeight:700, color:"#475569", display:"block", marginBottom:3 }}>Type</label>
                <select value={form.type} onChange={e=>setForm(f=>({...f,type:e.target.value,categorie:LOGISTIQUE_CATEGORIES[e.target.value][0]}))}
                  style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12 }}>
                  <option value="engin">Engin</option><option value="vehicule">Véhicule</option>
                </select>
              </div>
              <div>
                <label style={{ fontSize:11, fontWeight:700, color:"#475569", display:"block", marginBottom:3 }}>Catégorie</label>
                <select value={form.categorie} onChange={e=>setForm(f=>({...f,categorie:e.target.value}))}
                  style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12 }}>
                  {LOGISTIQUE_CATEGORIES[form.type].map(c=><option key={c}>{c}</option>)}
                </select>
              </div>
              <div>
                <label style={{ fontSize:11, fontWeight:700, color:"#475569", display:"block", marginBottom:3 }}>Carburant</label>
                <select value={form.carburant} onChange={e=>setForm(f=>({...f,carburant:e.target.value}))}
                  style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12 }}>
                  {CARBURANTS.map(c=><option key={c}>{c}</option>)}
                </select>
              </div>
            </div>
            <div style={{ marginTop:10 }}>
              <label style={{ fontSize:11, fontWeight:700, color:"#475569", display:"block", marginBottom:3 }}>Chantier affecté</label>
              <select value={form.chantier} onChange={e=>setForm(f=>({...f,chantier:e.target.value}))}
                style={{ width:"100%", padding:"8px 10px", border:"1px solid #E2E8F0", borderRadius:7, fontSize:12 }}>
                <option value="">Multi / Non affecté</option>
                {chantiersOptions.map(c=><option key={c.nom} value={c.nom}>{c.nom}</option>)}
              </select>
            </div>
            <div style={{ display:"flex", gap:10, marginTop:18 }}>
              <button onClick={()=>setShowAdd(false)} style={{ flex:1, padding:"10px", border:"1px solid #E2E8F0", borderRadius:8, background:"#fff", cursor:"pointer", fontWeight:600, color:"#64748B" }}>Annuler</button>
              <button onClick={enregistrer} style={{ flex:1, padding:"10px", background:COLORS.amber, border:"none", borderRadius:8, color:"#fff", fontWeight:700, cursor:"pointer" }}>Enregistrer</button>
            </div>
          </div>
        </div>
      )}

      {/* Fiche de suivi */}
      {fiche && <FicheLogistiqueModal engin={fiche} onClose={()=>setFiche(null)} onUpdate={updated=>{updateFiche(updated);setFiche(updated);}} />}

      <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:20 }}>
        <div>
          <h1 style={{ margin:0, fontSize:22, fontWeight:800, color:COLORS.navy }}>🚜 Logistique</h1>
          <p style={{ margin:"4px 0 0", fontSize:12, color:"#94A3B8" }}>Engins de chantier · Véhicules · Suivi complet par matériel</p>
        </div>
        <button onClick={()=>setShowAdd(true)} style={{ background:COLORS.amber, color:"#fff", border:"none", borderRadius:8, padding:"10px 20px", fontWeight:700, cursor:"pointer", fontSize:13 }}>+ Enregistrer</button>
      </div>

      {/* KPIs */}
      <div style={{ display:"grid", gridTemplateColumns:"repeat(5,1fr)", gap:12, marginBottom:18 }}>
        {[
          { l:"Total parc", v:logistique.length, c:COLORS.navy },
          { l:"Engins",     v:nbEngins, c:"#6366F1" },
          { l:"Véhicules",  v:nbVehicules, c:COLORS.lightBlue },
          { l:"En service", v:nbActif, c:COLORS.green },
          { l:"En maintenance / Immob.", v:nbMaintenance+nbImmobilise, c:COLORS.red },
        ].map((k,i)=>(
          <div key={i} style={{ background:"#fff", borderRadius:10, padding:"14px 18px", boxShadow:"0 2px 12px rgba(0,0,0,0.06)", borderLeft:`4px solid ${k.c}` }}>
            <div style={{ fontSize:22, fontWeight:800, color:k.c }}>{k.v}</div>
            <div style={{ fontSize:11, color:"#64748B", marginTop:2 }}>{k.l}</div>
          </div>
        ))}
      </div>

      {/* Filtres */}
      <div style={{ display:"flex", gap:8, marginBottom:16, flexWrap:"wrap" }}>
        <div style={{ display:"flex", gap:6, marginRight:12 }}>
          {[["tous","Tous"],["engin","🚜 Engins"],["vehicule","🚛 Véhicules"]].map(([val,lbl])=>(
            <button key={val} onClick={()=>setCategorie(val)} style={{ padding:"7px 14px", borderRadius:8, border:"1px solid", borderColor:categorie===val?COLORS.navy:"#E2E8F0", background:categorie===val?COLORS.navy:"#fff", color:categorie===val?"#fff":"#64748B", fontWeight:600, fontSize:12, cursor:"pointer" }}>{lbl}</button>
          ))}
        </div>
        {LOGISTIQUE_STATUTS.concat("Tous").reverse().map(s=>(
          <button key={s} onClick={()=>setFilterStatut(s)} style={{ padding:"7px 12px", borderRadius:8, border:"1px solid", borderColor:filterStatut===s?(STATUT_COLOR[s]||COLORS.navy):"#E2E8F0", background:filterStatut===s?(STATUT_COLOR[s]||COLORS.navy)+"15":"#fff", color:filterStatut===s?(STATUT_COLOR[s]||COLORS.navy):"#64748B", fontWeight:600, fontSize:11, cursor:"pointer" }}>{s}</button>
        ))}
      </div>

      {/* Grille des engins / véhicules */}
      <div style={{ display:"grid", gridTemplateColumns:"repeat(2,1fr)", gap:14 }}>
        {filtered.map((e,i)=>{
          const totalCarb = (e.suiviCarburant||[]).reduce((s,c)=>s+Number(c.litres||0),0);
          const coutMeca  = (e.suiviMecanique||[]).reduce((s,m)=>s+Number(m.cout||0),0);
          return (
            <div key={e.id} onClick={()=>setFiche(e)}
              style={{ background:"#fff", borderRadius:12, padding:18, boxShadow:"0 2px 12px rgba(0,0,0,0.06)", cursor:"pointer", border:`1px solid ${e.statut==="En maintenance"?COLORS.amber:e.statut==="Immobilisé"?COLORS.red:"transparent"}`, transition:"box-shadow 0.2s", position:"relative" }}>
              <div style={{ display:"flex", justifyContent:"space-between", alignItems:"flex-start", marginBottom:12 }}>
                <div style={{ display:"flex", gap:10, alignItems:"center" }}>
                  <div style={{ width:44, height:44, borderRadius:10, background:COLORS.navy+"12", display:"flex", alignItems:"center", justifyContent:"center", fontSize:22 }}>
                    {TYPE_ICON[e.type]}
                  </div>
                  <div>
                    <div style={{ fontSize:14, fontWeight:700, color:COLORS.navy }}>{e.nom}</div>
                    <div style={{ fontSize:11, color:"#94A3B8" }}>{e.id} · {e.categorie} · {e.marque} {e.annee}</div>
                    <div style={{ fontSize:10, color:"#94A3B8" }}>{e.immat !== "—" && e.immat ? e.immat+" · " : ""}{e.chauffeur}</div>
                  </div>
                </div>
                <div style={{ display:"flex", flexDirection:"column", gap:4, alignItems:"flex-end" }}>
                  <Badge label={e.statut} color={STATUT_COLOR[e.statut]||"#888"} />
                  <Badge label={e.etat} color={ETAT_COLOR[e.etat]||"#888"} />
                </div>
              </div>
              <div style={{ display:"grid", gridTemplateColumns:"repeat(4,1fr)", gap:8, marginBottom:10 }}>
                {[
                  { l:"Heures / Km",  v:e.heures?e.heures+"h":e.km?(e.km.toLocaleString("fr-FR")+" km"):"—" },
                  { l:"Carburant",    v:totalCarb+" L" },
                  { l:"Coût méca.",   v:(coutMeca/1000).toFixed(0)+" k FCFA" },
                  { l:"Chantier",     v:(e.chantier||"—").split(" ")[0] },
                ].map((item,j)=>(
                  <div key={j} style={{ background:"#F8FAFC", borderRadius:7, padding:"7px 8px" }}>
                    <div style={{ fontSize:9, color:"#94A3B8" }}>{item.l}</div>
                    <div style={{ fontSize:12, fontWeight:700, color:COLORS.navy }}>{item.v}</div>
                  </div>
                ))}
              </div>
              <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center" }}>
                <div style={{ fontSize:10, color:"#94A3B8" }}>Prochain entretien : <strong style={{ color:COLORS.navy }}>{e.prochainEntretien}</strong></div>
                <span style={{ fontSize:11, color:COLORS.lightBlue, fontWeight:700 }}>Ouvrir la fiche →</span>
              </div>
            </div>
          );
        })}
        {filtered.length === 0 && (
          <div style={{ gridColumn:"1/3", textAlign:"center", padding:"40px 0", color:"#94A3B8", fontSize:13 }}>
            Aucun élément dans cette catégorie.
          </div>
        )}
      </div>
    </div>
  );
}

// ─── FACTURATION PAGE ──────────────────────────────────────────────────
const facturesData = [
  { num:"FAC-2026-041", client:"Mairie d'Abobo", chantier:"Mac Azaguié", date:"20/06/26", echeance:"20/07/26", montant:14500000, statut:"Envoyée", avancement:15 },
  { num:"FAC-2026-040", client:"Cité Pénitentiaire Korhogo SCI", chantier:"Cité Pénitentiaire Korhogo", date:"15/06/26", echeance:"15/07/26", montant:85000000, statut:"Payée", avancement:78 },
  { num:"FAC-2026-039", client:"COCCI GROUP", chantier:"Gaba", date:"01/06/26", echeance:"01/07/26", montant:42000000, statut:"En retard", avancement:42 },
  { num:"FAC-2026-038", client:"Ministère de la Santé", chantier:"Projet INJS", date:"28/05/26", echeance:"28/06/26", montant:125000000, statut:"Payée", avancement:55 },
  { num:"FAC-2026-037", client:"AGEROUTE CI", chantier:"Mac Azaguié Phase 2", date:"15/05/26", echeance:"15/06/26", montant:62000000, statut:"Payée", avancement:91 },
  { num:"FAC-2026-036", client:"Particulier — M. Yao", chantier:"Projet INJS", date:"10/05/26", echeance:"10/06/26", montant:18500000, statut:"En retard", avancement:67 },
];

function FacturationPage() {
  const { creerFactureCascade } = useAppData();
  const [showForm, setShowForm] = useState(false);
  const [factures, setFactures] = useEntity('factures');
  const [form, setForm] = useState({ client:"", chantier:"", montant:"", echeance:"" });

  const statColor = { "Payée":COLORS.green, "Envoyée":COLORS.lightBlue, "En retard":COLORS.red, "Brouillon":"#94A3B8" };
  const totalCA = factures.reduce((a,f)=>a+f.montant,0);
  const totalPayé = factures.filter(f=>f.statut==="Payée").reduce((a,f)=>a+f.montant,0);
  const totalRetard = factures.filter(f=>f.statut==="En retard").reduce((a,f)=>a+f.montant,0);

  const creerFacture = () => {
    if (!form.client || !form.montant) return;
    const newNum = `FAC-2026-0${42+factures.length}`;
    creerFactureCascade({ num:newNum, client:form.client, chantier:form.chantier||"—", date:new Date().toLocaleDateString("fr-FR"), echeance:form.echeance||"—", montant:Number(form.montant), statut:"Brouillon", avancement:0 });
    setForm({ client:"", chantier:"", montant:"", echeance:"" });
    setShowForm(false);
  };

  return (
    <div style={{ padding:"24px 28px" }}>
      {showForm && (
        <div style={{ position:"fixed", inset:0, background:"rgba(15,45,74,0.5)", zIndex:1000, display:"flex", alignItems:"center", justifyContent:"center" }}
          onClick={e=>e.target===e.currentTarget&&setShowForm(false)}>
          <div style={{ background:"#fff", borderRadius:14, padding:28, width:440, boxShadow:"0 20px 60px rgba(0,0,0,0.2)" }}>
            <div style={{ fontSize:16, fontWeight:800, color:COLORS.navy, marginBottom:18 }}>🧾 Nouvelle facture</div>
            {[["Client / Maître d'ouvrage","client","text","Ex: Mairie de Cocody"],["Chantier concerné","chantier","text","Ex: Mac Azaguié"],["Montant HT (FCFA)","montant","number","Ex: 45000000"],["Date d'échéance","echeance","date",""]].map(([label,key,type,ph])=>(
              <div key={key} style={{ marginBottom:14 }}>
                <label style={{ fontSize:12, fontWeight:600, color:"#475569", display:"block", marginBottom:4 }}>{label}</label>
                <input type={type} value={form[key]} onChange={e=>setForm(f=>({...f,[key]:e.target.value}))} placeholder={ph}
                  style={{ width:"100%", padding:"9px 12px", border:"1px solid #E2E8F0", borderRadius:8, fontSize:13, outline:"none", boxSizing:"border-box" }} />
              </div>
            ))}
            <div style={{ display:"flex", gap:10 }}>
              <button onClick={()=>setShowForm(false)} style={{ flex:1, padding:"10px", border:"1px solid #E2E8F0", borderRadius:8, background:"#fff", cursor:"pointer", fontWeight:600, color:"#64748B" }}>Annuler</button>
              <button onClick={creerFacture} style={{ flex:1, padding:"10px", background:COLORS.green, border:"none", borderRadius:8, color:"#fff", fontWeight:700, cursor:"pointer" }}>Créer la facture</button>
            </div>
          </div>
        </div>
      )}

      <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:20 }}>
        <h1 style={{ margin:0, fontSize:22, fontWeight:800, color:COLORS.navy }}>Facturation</h1>
        <button onClick={()=>setShowForm(true)} style={{ background:COLORS.amber, color:"#fff", border:"none", borderRadius:8, padding:"10px 20px", fontWeight:700, cursor:"pointer", fontSize:13 }}>+ Nouvelle facture</button>
      </div>

      <div style={{ display:"grid", gridTemplateColumns:"repeat(4,1fr)", gap:12, marginBottom:20 }}>
        {[
          { l:"CA Total facturé", v:(totalCA/1000000).toFixed(1)+" M FCFA", c:COLORS.navy },
          { l:"Montant encaissé", v:(totalPayé/1000000).toFixed(1)+" M FCFA", c:COLORS.green },
          { l:"En attente paiement", v:((totalCA-totalPayé-totalRetard)/1000000).toFixed(1)+" M", c:COLORS.lightBlue },
          { l:"En retard de paiement", v:(totalRetard/1000000).toFixed(1)+" M FCFA", c:COLORS.red },
        ].map((k,i)=>(
          <div key={i} style={{ background:"#fff", borderRadius:10, padding:"16px 18px", boxShadow:"0 2px 12px rgba(0,0,0,0.06)", borderLeft:`4px solid ${k.c}` }}>
            <div style={{ fontSize:16, fontWeight:800, color:k.c }}>{k.v}</div>
            <div style={{ fontSize:11, color:"#64748B", marginTop:2 }}>{k.l}</div>
          </div>
        ))}
      </div>

      {/* Taux recouvrement */}
      <div style={{ background:"#fff", borderRadius:12, padding:20, boxShadow:"0 2px 12px rgba(0,0,0,0.06)", marginBottom:16 }}>
        <div style={{ display:"flex", justifyContent:"space-between", marginBottom:8 }}>
          <span style={{ fontSize:13, fontWeight:700, color:COLORS.navy }}>Taux de recouvrement</span>
          <span style={{ fontSize:16, fontWeight:800, color:COLORS.green }}>{Math.round(totalPayé/totalCA*100)}%</span>
        </div>
        <ProgressBar value={Math.round(totalPayé/totalCA*100)} color={COLORS.green} height={10} />
      </div>

      <div style={{ background:"#fff", borderRadius:12, overflow:"hidden", boxShadow:"0 2px 12px rgba(0,0,0,0.06)" }}>
        <div style={{ display:"grid", gridTemplateColumns:"1.2fr 1.5fr 1.5fr 1fr 1fr 1fr 1fr", background:"#F8FAFC", padding:"12px 16px", borderBottom:"1px solid #E2E8F0" }}>
          {["N° Facture","Client","Chantier","Date","Échéance","Montant","Statut"].map((h,i)=>(
            <div key={i} style={{ fontSize:11, fontWeight:700, color:"#94A3B8", textTransform:"uppercase", letterSpacing:0.5 }}>{h}</div>
          ))}
        </div>
        {factures.map((f,i)=>(
          <div key={i} style={{ display:"grid", gridTemplateColumns:"1.2fr 1.5fr 1.5fr 1fr 1fr 1fr 1fr", padding:"13px 16px", borderBottom:"1px solid #F1F5F9", alignItems:"center", background:f.statut==="En retard"?"#FFF5F5":"transparent" }}>
            <div style={{ fontSize:12, fontWeight:700, color:COLORS.lightBlue, cursor:"pointer" }}>{f.num}</div>
            <div style={{ fontSize:12, fontWeight:600, color:"#334155" }}>{f.client}</div>
            <div style={{ fontSize:12, color:"#64748B", overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{f.chantier}</div>
            <div style={{ fontSize:12, color:"#94A3B8" }}>{f.date}</div>
            <div style={{ fontSize:12, color: f.statut==="En retard"?COLORS.red:"#94A3B8", fontWeight:f.statut==="En retard"?700:400 }}>{f.echeance}</div>
            <div style={{ fontSize:13, fontWeight:800, color:COLORS.navy }}>{(f.montant/1000000).toFixed(1)}M</div>
            <Badge label={f.statut} color={statColor[f.statut]||"#888"} />
          </div>
        ))}
      </div>
    </div>
  );
}

// ─── DOCUMENTS PAGE ────────────────────────────────────────────────────
const docsData = [
  { nom:"Plan de masse R+3 — Résidence Palmiers", type:"Plan", format:"PDF", taille:"4.2 MB", chantier:"Cité Pénitentiaire Korhogo", date:"18/06/26", version:"v3.1", auteur:"Bureau d'études SCAT" },
  { nom:"Contrat de sous-traitance SOGEBAT", type:"Contrat", format:"DOCX", taille:"312 KB", chantier:"Gaba", date:"10/06/26", version:"v1.0", auteur:"Dir. Administrative" },
  { nom:"Rapport béton semaine 23", type:"Rapport", format:"PDF", taille:"1.8 MB", chantier:"Cité Pénitentiaire Korhogo", date:"08/06/26", version:"v1.0", auteur:"Konan B." },
  { nom:"PPSPS — Projet INJS", type:"HSE", format:"PDF", taille:"2.1 MB", chantier:"Projet INJS", date:"01/06/26", version:"v2.0", auteur:"Responsable HSE" },
  { nom:"DQE validée Gaba", type:"DQE", format:"XLSX", taille:"890 KB", chantier:"Gaba", date:"28/05/26", version:"v4.2", auteur:"Ouattara M." },
  { nom:"Permis de construire — Villa Marcory", type:"Administratif", format:"PDF", taille:"5.6 MB", chantier:"Projet INJS", date:"20/05/26", version:"v1.0", auteur:"Mairie Marcory" },
  { nom:"Planning général actualisé Juin", type:"Planning", format:"PDF", taille:"1.2 MB", chantier:"Multi-chantiers", date:"01/06/26", version:"v7.0", auteur:"Direction Projet" },
  { nom:"Facture fournisseur BCI Trade #892", type:"Facture", format:"PDF", taille:"180 KB", chantier:"Multi-chantiers", date:"22/06/26", version:"v1.0", auteur:"Comptabilité" },
];

function DocumentsPage() {
  const { addNotification } = useAppData();
  const [search, setSearch] = useState("");
  const [filterType, setFilterType] = useState("Tous");
  const [showUpload, setShowUpload] = useState(false);
  const [docs, setDocs] = useEntity('documents');
  const [newDoc, setNewDoc] = useState({ nom:"", type:"Plan", chantier:"", auteur:"" });

  const types = ["Tous", ...Array.from(new Set(docs.map(d=>d.type)))];
  const typeIcons = { Plan:"📐", Contrat:"📝", Rapport:"📋", HSE:"🦺", DQE:"📊", Administratif:"🏛️", Planning:"📅", Facture:"🧾" };
  const typeColor = { Plan:COLORS.lightBlue, Contrat:COLORS.navy, Rapport:COLORS.green, HSE:COLORS.red, DQE:"#8B5CF6", Administratif:COLORS.amber, Planning:COLORS.green, Facture:COLORS.amber };
  const formatColor = { PDF:"#C0392B", DOCX:"#2B579A", XLSX:"#217346", PNG:"#F59E0B" };

  const filtered = docs.filter(d =>
    (filterType==="Tous"||d.type===filterType) &&
    d.nom.toLowerCase().includes(search.toLowerCase())
  );

  const ajouterDoc = () => {
    if (!newDoc.nom.trim()) return;
    setDocs(ds=>[{ ...newDoc, format:"PDF", taille:"—", date:new Date().toLocaleDateString("fr-FR"), version:"v1.0" }, ...ds]);
    addNotification(`Document ajouté : ${newDoc.nom}${newDoc.chantier ? " — " + newDoc.chantier : ""}`, "info");
    setNewDoc({ nom:"", type:"Plan", chantier:"", auteur:"" });
    setShowUpload(false);
  };

  return (
    <div style={{ padding:"24px 28px" }}>
      {showUpload && (
        <div style={{ position:"fixed", inset:0, background:"rgba(15,45,74,0.5)", zIndex:1000, display:"flex", alignItems:"center", justifyContent:"center" }}
          onClick={e=>e.target===e.currentTarget&&setShowUpload(false)}>
          <div style={{ background:"#fff", borderRadius:14, padding:28, width:440, boxShadow:"0 20px 60px rgba(0,0,0,0.2)" }}>
            <div style={{ fontSize:16, fontWeight:800, color:COLORS.navy, marginBottom:6 }}>📁 Ajouter un document</div>
            <div style={{ fontSize:12, color:"#94A3B8", marginBottom:20 }}>Centralisez vos plans, contrats et rapports</div>
            {/* Drop zone */}
            <div style={{ border:`2px dashed ${COLORS.amber}`, borderRadius:10, padding:"24px", textAlign:"center", marginBottom:18, background:COLORS.amber+"08", cursor:"pointer" }}>
              <div style={{ fontSize:32, marginBottom:8 }}>📂</div>
              <div style={{ fontSize:13, fontWeight:600, color:COLORS.navy }}>Glissez votre fichier ici</div>
              <div style={{ fontSize:11, color:"#94A3B8", marginTop:4 }}>PDF, DOCX, XLSX, DWG — Max 50 MB</div>
            </div>
            {[["Nom du document","nom","text","Ex: Plan de masse R+4"],["Chantier concerné","chantier","text","Ex: Gaba"],["Auteur / Source","auteur","text","Ex: Bureau d'études"]].map(([label,key,type,ph])=>(
              <div key={key} style={{ marginBottom:12 }}>
                <label style={{ fontSize:12, fontWeight:600, color:"#475569", display:"block", marginBottom:4 }}>{label}</label>
                <input type={type} value={newDoc[key]} onChange={e=>setNewDoc(d=>({...d,[key]:e.target.value}))} placeholder={ph}
                  style={{ width:"100%", padding:"9px 12px", border:"1px solid #E2E8F0", borderRadius:8, fontSize:13, outline:"none", boxSizing:"border-box" }} />
              </div>
            ))}
            <div style={{ marginBottom:16 }}>
              <label style={{ fontSize:12, fontWeight:600, color:"#475569", display:"block", marginBottom:4 }}>Type de document</label>
              <select value={newDoc.type} onChange={e=>setNewDoc(d=>({...d,type:e.target.value}))}
                style={{ width:"100%", padding:"9px 12px", border:"1px solid #E2E8F0", borderRadius:8, fontSize:13, outline:"none" }}>
                {Object.keys(typeIcons).map(t=><option key={t}>{t}</option>)}
              </select>
            </div>
            <div style={{ display:"flex", gap:10 }}>
              <button onClick={()=>setShowUpload(false)} style={{ flex:1, padding:"10px", border:"1px solid #E2E8F0", borderRadius:8, background:"#fff", cursor:"pointer", fontWeight:600, color:"#64748B" }}>Annuler</button>
              <button onClick={ajouterDoc} style={{ flex:1, padding:"10px", background:COLORS.navy, border:"none", borderRadius:8, color:"#fff", fontWeight:700, cursor:"pointer" }}>Ajouter</button>
            </div>
          </div>
        </div>
      )}

      <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:20 }}>
        <h1 style={{ margin:0, fontSize:22, fontWeight:800, color:COLORS.navy }}>Gestion documentaire</h1>
        <button onClick={()=>setShowUpload(true)} style={{ background:COLORS.amber, color:"#fff", border:"none", borderRadius:8, padding:"10px 20px", fontWeight:700, cursor:"pointer", fontSize:13 }}>+ Ajouter document</button>
      </div>

      <div style={{ display:"grid", gridTemplateColumns:"repeat(4,1fr)", gap:12, marginBottom:18 }}>
        {[{l:"Total documents",v:docs.length,c:COLORS.navy},{l:"Plans & Études",v:docs.filter(d=>d.type==="Plan").length,c:COLORS.lightBlue},{l:"Contrats actifs",v:docs.filter(d=>d.type==="Contrat").length,c:COLORS.amber},{l:"Rapports",v:docs.filter(d=>d.type==="Rapport").length,c:COLORS.green}].map((k,i)=>(
          <div key={i} style={{ background:"#fff", borderRadius:10, padding:"16px 18px", boxShadow:"0 2px 12px rgba(0,0,0,0.06)", borderLeft:`4px solid ${k.c}` }}>
            <div style={{ fontSize:22, fontWeight:800, color:k.c }}>{k.v}</div>
            <div style={{ fontSize:11, color:"#64748B", marginTop:2 }}>{k.l}</div>
          </div>
        ))}
      </div>

      <div style={{ display:"flex", gap:10, marginBottom:16 }}>
        <input value={search} onChange={e=>setSearch(e.target.value)} placeholder="Rechercher un document..."
          style={{ flex:1, padding:"10px 14px", border:"1px solid #E2E8F0", borderRadius:8, fontSize:13, outline:"none", background:"#fff" }} />
        <div style={{ display:"flex", gap:6, flexWrap:"wrap" }}>
          {types.map(t=>(
            <button key={t} onClick={()=>setFilterType(t)} style={{ padding:"8px 12px", borderRadius:8, border:"1px solid", borderColor:filterType===t?COLORS.navy:"#E2E8F0", background:filterType===t?COLORS.navy:"#fff", color:filterType===t?"#fff":"#64748B", fontWeight:600, fontSize:11, cursor:"pointer" }}>
              {typeIcons[t]||""} {t}
            </button>
          ))}
        </div>
      </div>

      <div style={{ background:"#fff", borderRadius:12, overflow:"hidden", boxShadow:"0 2px 12px rgba(0,0,0,0.06)" }}>
        <div style={{ display:"grid", gridTemplateColumns:"2.5fr 1fr 0.7fr 1.5fr 1fr 0.8fr 0.8fr", background:"#F8FAFC", padding:"12px 16px", borderBottom:"1px solid #E2E8F0" }}>
          {["Document","Type","Format","Chantier","Auteur","Date","Version"].map((h,i)=>(
            <div key={i} style={{ fontSize:11, fontWeight:700, color:"#94A3B8", textTransform:"uppercase", letterSpacing:0.5 }}>{h}</div>
          ))}
        </div>
        {filtered.length===0 && (
          <div style={{ padding:"40px", textAlign:"center", color:"#94A3B8", fontSize:14 }}>
            <div style={{ fontSize:32, marginBottom:8 }}>📂</div>
            Aucun document trouvé
          </div>
        )}
        {filtered.map((d,i)=>(
          <div key={i} style={{ display:"grid", gridTemplateColumns:"2.5fr 1fr 0.7fr 1.5fr 1fr 0.8fr 0.8fr", padding:"12px 16px", borderBottom:"1px solid #F1F5F9", alignItems:"center", background:i%2===0?"#fff":"#FAFBFC" }}
            onMouseEnter={e=>e.currentTarget.style.background="#F8FAFC"} onMouseLeave={e=>e.currentTarget.style.background=i%2===0?"#fff":"#FAFBFC"}>
            <div style={{ display:"flex", alignItems:"center", gap:10 }}>
              <span style={{ fontSize:18 }}>{typeIcons[d.type]||"📄"}</span>
              <span style={{ fontSize:12, fontWeight:600, color:"#334155", cursor:"pointer" }}>{d.nom}</span>
            </div>
            <Badge label={d.type} color={typeColor[d.type]||"#888"} />
            <span style={{ fontSize:11, fontWeight:700, color:formatColor[d.format]||"#888", background:(formatColor[d.format]||"#888")+"15", padding:"2px 8px", borderRadius:5 }}>{d.format}</span>
            <div style={{ fontSize:11, color:"#64748B", overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{d.chantier}</div>
            <div style={{ fontSize:11, color:"#64748B" }}>{d.auteur}</div>
            <div style={{ fontSize:11, color:"#94A3B8" }}>{d.date}</div>
            <div style={{ fontSize:11, fontWeight:600, color:COLORS.lightBlue }}>{d.version}</div>
          </div>
        ))}
      </div>
    </div>
  );
}


// ─── FOURNISSEURS PAGE ────────────────────────────────────────────────
const fournisseursData = [
  { id:"F001", nom:"BCI Trade SARL", categorie:"Matériaux", contact:"Kouassi Edmond", tel:"+225 27 20 33 44 55", email:"contact@bcitrade.ci", ville:"Abidjan", statut:"Actif", commandes:12, totalAchats:48500000, delaiLivraison:"3-5 jours", note:4.5, derniereCommande:"20/06/26" },
  { id:"F002", nom:"Ivoirmet SA", categorie:"Ferraillage", contact:"Diomandé Kassoum", tel:"+225 27 20 44 55 66", email:"ventes@ivoirmet.ci", ville:"Abidjan", statut:"Actif", commandes:8, totalAchats:31200000, delaiLivraison:"2-3 jours", note:4.8, derniereCommande:"19/06/26" },
  { id:"F003", nom:"SOGEBAT CI", categorie:"Sous-traitant", contact:"Traoré Mamadou", tel:"+225 27 22 11 22 33", email:"sogebat@gmail.com", ville:"Abidjan", statut:"Actif", commandes:3, totalAchats:125000000, delaiLivraison:"Sur devis", note:4.2, derniereCommande:"15/06/26" },
  { id:"F004", nom:"Agro-Transport CI", categorie:"Transport", contact:"Yao Bernadette", tel:"+225 07 07 88 99 00", email:"agrotrans@ci.co", ville:"Bouaké", statut:"Actif", commandes:21, totalAchats:9800000, delaiLivraison:"24h", note:3.9, derniereCommande:"22/06/26" },
  { id:"F005", nom:"CimentCI Plateform", categorie:"Matériaux", contact:"Koné Adama", tel:"+225 27 20 77 88 99", email:"cimentci@platform.ci", ville:"San-Pédro", statut:"Actif", commandes:15, totalAchats:28700000, delaiLivraison:"4-6 jours", note:4.0, derniereCommande:"18/06/26" },
  { id:"F006", nom:"ENGIE Location Engins", categorie:"Location matériel", contact:"Bamba Adja", tel:"+225 27 22 55 66 77", email:"location@engie-ci.com", ville:"Abidjan", statut:"Inactif", commandes:5, totalAchats:18500000, delaiLivraison:"48h", note:3.5, derniereCommande:"02/05/26" },
  { id:"F007", nom:"GEOCI Bureau Études", categorie:"Bureau d'études", contact:"Dr. Ouédraogo Paul", tel:"+225 27 20 99 00 11", email:"info@geoci.ci", ville:"Abidjan", statut:"Actif", commandes:2, totalAchats:6200000, delaiLivraison:"Sur devis", note:5.0, derniereCommande:"01/06/26" },
  { id:"F008", nom:"Ferronnerie du Golfe", categorie:"Ferraillage", contact:"Gbané Lamine", tel:"+225 07 08 12 34 56", email:"fdgolfe@yahoo.fr", ville:"Abidjan", statut:"Actif", commandes:6, totalAchats:14300000, delaiLivraison:"2-4 jours", note:4.1, derniereCommande:"10/06/26" },
];

const commandesData = [
  { num:"CMD-2026-089", fournisseur:"BCI Trade SARL", article:"Ciment Portland CEM II 42.5", qte:500, unite:"Sacs", pu:8500, montant:4250000, chantier:"Cité Pénitentiaire Korhogo", date:"20/06/26", livraison:"23/06/26", statut:"Livré" },
  { num:"CMD-2026-088", fournisseur:"Ivoirmet SA", article:"Fer à béton Ø16 — 12m", qte:200, unite:"Barres", pu:10500, montant:2100000, chantier:"Projet INJS", date:"19/06/26", livraison:"22/06/26", statut:"En transit" },
  { num:"CMD-2026-087", fournisseur:"Agro-Transport CI", article:"Transport gravillon 20/40", qte:30, unite:"M³", pu:14000, montant:420000, chantier:"Mac Azaguié", date:"18/06/26", livraison:"18/06/26", statut:"Livré" },
  { num:"CMD-2026-086", fournisseur:"CimentCI Plateform", article:"Bloc béton 20x40x20", qte:2000, unite:"Unités", pu:650, montant:1300000, chantier:"École Abobo", date:"17/06/26", livraison:"20/06/26", statut:"Livré" },
  { num:"CMD-2026-085", fournisseur:"Ivoirmet SA", article:"Fer à béton Ø12 — 12m", qte:300, unite:"Barres", pu:7200, montant:2160000, chantier:"Gaba", date:"15/06/26", livraison:"18/06/26", statut:"Livré" },
  { num:"CMD-2026-083", fournisseur:"BCI Trade SARL", article:"Carrelage sol 60x60 gris", qte:300, unite:"M²", pu:22000, montant:6600000, chantier:"Cité Pénitentiaire Korhogo", date:"08/06/26", livraison:"29/06/26", statut:"En attente" },
];

function StarRating({ note }) {
  return (
    <div style={{ display:"flex", gap:1 }}>
      {[1,2,3,4,5].map(i => (
        <span key={i} style={{ color: i <= Math.round(note) ? "#F5A623" : "#E2E8F0", fontSize:12 }}>★</span>
      ))}
      <span style={{ fontSize:11, color:"#64748B", marginLeft:4 }}>{note.toFixed(1)}</span>
    </div>
  );
}

function FournisseursPage() {
  const { addNotification, passerCommandeFournisseur } = useAppData();
  const [view, setView] = useState("liste");
  const [selected, setSelected] = useState(null);
  const [filterCat, setFilterCat] = useState("Tous");
  const [search, setSearch] = useState("");
  const [showForm, setShowForm] = useState(false);
  const [showCmdForm, setShowCmdForm] = useState(false);
  const [fournisseurs, setFournisseurs] = useEntity('fournisseurs');
  const [commandes, setCommandes] = useEntity('commandes');
  const [form, setForm] = useState({ nom:"", categorie:"Matériaux", contact:"", tel:"", email:"", ville:"", delaiLivraison:"" });
  const [cmdForm, setCmdForm] = useState({ fournisseur:"", article:"", qte:"", unite:"", pu:"", chantier:"", livraison:"" });

  const catColor = { "Matériaux":COLORS.lightBlue, "Ferraillage":COLORS.navy, "Sous-traitant":"#8B5CF6", "Transport":COLORS.amber, "Location matériel":COLORS.red, "Bureau d'études":COLORS.green };
  const statColor = { "Actif":COLORS.green, "Inactif":"#94A3B8", "Suspendu":COLORS.red };
  const cmdStatColor = { "Livré":COLORS.green, "En transit":COLORS.lightBlue, "En attente":COLORS.amber, "Annulé":COLORS.red };
  const categories = ["Tous", ...Array.from(new Set(fournisseurs.map(f => f.categorie)))];

  const filtered = fournisseurs.filter(f =>
    (filterCat === "Tous" || f.categorie === filterCat) &&
    (f.nom.toLowerCase().includes(search.toLowerCase()) || f.contact.toLowerCase().includes(search.toLowerCase()))
  );

  const ajouterFournisseur = () => {
    if (!form.nom.trim()) return;
    setFournisseurs(fs => [...fs, { ...form, id:`F00${fs.length+1}`, statut:"Actif", commandes:0, totalAchats:0, note:0, derniereCommande:"—" }]);
    addNotification(`Nouveau fournisseur ajouté : ${form.nom}`, "success");
    setForm({ nom:"", categorie:"Matériaux", contact:"", tel:"", email:"", ville:"", delaiLivraison:"" });
    setShowForm(false);
  };

  const passerCommande = () => {
    if (!cmdForm.fournisseur || !cmdForm.article || !cmdForm.qte) return;
    const montant = Number(cmdForm.qte) * Number(cmdForm.pu || 0);
    passerCommandeFournisseur({ ...cmdForm, num:`CMD-2026-0${90+commandes.length}`, qte:Number(cmdForm.qte), pu:Number(cmdForm.pu||0), montant, date:new Date().toLocaleDateString("fr-FR"), statut:"En attente" });
    setCmdForm({ fournisseur:"", article:"", qte:"", unite:"", pu:"", chantier:"", livraison:"" });
    setShowCmdForm(false);
  };

  const modalStyle = { position:"fixed", inset:0, background:"rgba(15,45,74,0.55)", zIndex:1000, display:"flex", alignItems:"center", justifyContent:"center", backdropFilter:"blur(3px)" };
  const boxStyle = { background:"#fff", borderRadius:14, padding:28, width:460, boxShadow:"0 24px 80px rgba(0,0,0,0.2)", maxHeight:"90vh", overflowY:"auto" };
  const inpStyle = { width:"100%", padding:"9px 12px", border:"1px solid #E2E8F0", borderRadius:8, fontSize:13, outline:"none", boxSizing:"border-box" };
  const labelStyle = { fontSize:12, fontWeight:600, color:"#475569", display:"block", marginBottom:4 };

  const Field = ({ label, stateKey, type="text", ph="", cmd=false }) => {
    const val = cmd ? cmdForm[stateKey] : form[stateKey];
    const set = cmd ? v=>setCmdForm(f=>({...f,[stateKey]:v})) : v=>setForm(f=>({...f,[stateKey]:v}));
    return (
      <div style={{ marginBottom:12 }}>
        <label style={labelStyle}>{label}</label>
        <input type={type} value={val} onChange={e=>set(e.target.value)} placeholder={ph}
          style={inpStyle} onFocus={e=>e.target.style.borderColor=COLORS.amber} onBlur={e=>e.target.style.borderColor="#E2E8F0"} />
      </div>
    );
  };

  if (selected) {
    const f = selected;
    const sesCommandes = commandes.filter(c => c.fournisseur === f.nom);
    return (
      <div style={{ padding:"24px 28px" }}>
        <button onClick={()=>setSelected(null)} style={{ background:"none", border:"none", color:COLORS.lightBlue, cursor:"pointer", fontSize:14, fontWeight:600, marginBottom:16 }}>← Retour aux fournisseurs</button>
        <div style={{ display:"grid", gridTemplateColumns:"2fr 1fr", gap:20 }}>
          <div>
            <div style={{ background:"#fff", borderRadius:12, padding:24, boxShadow:"0 2px 12px rgba(0,0,0,0.06)", marginBottom:16 }}>
              <div style={{ display:"flex", justifyContent:"space-between", alignItems:"flex-start", marginBottom:20 }}>
                <div style={{ display:"flex", gap:14, alignItems:"center" }}>
                  <div style={{ width:52, height:52, borderRadius:12, background:(catColor[f.categorie]||"#888")+"20", display:"flex", alignItems:"center", justifyContent:"center", fontSize:26 }}>🏭</div>
                  <div>
                    <div style={{ fontSize:18, fontWeight:800, color:COLORS.navy }}>{f.nom}</div>
                    <div style={{ fontSize:12, color:"#64748B", marginTop:2 }}>{f.categorie} · {f.ville}</div>
                    <div style={{ marginTop:4 }}><StarRating note={f.note||0} /></div>
                  </div>
                </div>
                <Badge label={f.statut} color={statColor[f.statut]||"#888"} />
              </div>
              <div style={{ display:"grid", gridTemplateColumns:"repeat(3,1fr)", gap:10 }}>
                {[["Contact",f.contact],["Téléphone",f.tel],["Email",f.email],["Ville",f.ville],["Délai livraison",f.delaiLivraison],["Dernière commande",f.derniereCommande]].map(([l,v],i)=>(
                  <div key={i} style={{ background:"#F8FAFC", borderRadius:8, padding:"10px 12px" }}>
                    <div style={{ fontSize:10, color:"#94A3B8", marginBottom:2 }}>{l}</div>
                    <div style={{ fontSize:12, fontWeight:600, color:"#334155", overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{v||"—"}</div>
                  </div>
                ))}
              </div>
            </div>
            <div style={{ background:"#fff", borderRadius:12, padding:20, boxShadow:"0 2px 12px rgba(0,0,0,0.06)" }}>
              <div style={{ fontSize:14, fontWeight:700, color:COLORS.navy, marginBottom:14 }}>📦 Historique commandes</div>
              {sesCommandes.length===0 && <div style={{ color:"#94A3B8", fontSize:13, textAlign:"center", padding:20 }}>Aucune commande enregistrée</div>}
              {sesCommandes.map((c,i)=>(
                <div key={i} style={{ padding:"10px 0", borderBottom:i<sesCommandes.length-1?"1px solid #F1F5F9":"none" }}>
                  <div style={{ display:"flex", justifyContent:"space-between", marginBottom:3 }}>
                    <span style={{ fontSize:12, fontWeight:700, color:COLORS.lightBlue }}>{c.num}</span>
                    <Badge label={c.statut} color={cmdStatColor[c.statut]||"#888"} />
                  </div>
                  <div style={{ fontSize:12, fontWeight:600, color:"#334155" }}>{c.article}</div>
                  <div style={{ display:"flex", justifyContent:"space-between", marginTop:2 }}>
                    <span style={{ fontSize:11, color:"#94A3B8" }}>{c.qte} {c.unite} · {c.chantier}</span>
                    <span style={{ fontSize:12, fontWeight:700, color:COLORS.navy }}>{(c.montant/1000).toFixed(0)} K FCFA</span>
                  </div>
                </div>
              ))}
            </div>
          </div>
          <div style={{ display:"flex", flexDirection:"column", gap:12 }}>
            <div style={{ background:"#fff", borderRadius:12, padding:20, boxShadow:"0 2px 12px rgba(0,0,0,0.06)" }}>
              <div style={{ fontSize:13, fontWeight:700, color:COLORS.navy, marginBottom:14 }}>📊 Indicateurs</div>
              {[["Commandes totales",f.commandes,COLORS.lightBlue],["Volume d'achats",`${((f.totalAchats||0)/1000000).toFixed(1)} M FCFA`,COLORS.navy],["Note qualité",`${(f.note||0)}/5`,COLORS.amber]].map(([l,v,c],i)=>(
                <div key={i} style={{ display:"flex", justifyContent:"space-between", padding:"10px 0", borderBottom:i<2?"1px solid #F1F5F9":"none" }}>
                  <span style={{ fontSize:12, color:"#64748B" }}>{l}</span>
                  <span style={{ fontSize:15, fontWeight:800, color:c }}>{v}</span>
                </div>
              ))}
            </div>
            <button onClick={()=>{setCmdForm(cf=>({...cf,fournisseur:f.nom}));setSelected(null);setShowCmdForm(true);}} style={{ background:COLORS.amber, color:"#fff", border:"none", borderRadius:10, padding:"13px", fontWeight:700, cursor:"pointer", fontSize:13 }}>📦 Passer une commande</button>
            <button style={{ background:"#fff", color:COLORS.lightBlue, border:`1px solid ${COLORS.lightBlue}`, borderRadius:10, padding:"12px", fontWeight:700, cursor:"pointer", fontSize:13 }}>📧 Envoyer un message</button>
            <button style={{ background:"#fff", color:COLORS.red, border:`1px solid ${COLORS.red}`, borderRadius:10, padding:"12px", fontWeight:700, cursor:"pointer", fontSize:13 }}>🚫 Suspendre</button>
          </div>
        </div>
      </div>
    );
  }

  return (
    <div style={{ padding:"24px 28px" }}>
      {showForm && (
        <div style={modalStyle} onClick={e=>e.target===e.currentTarget&&setShowForm(false)}>
          <div style={boxStyle}>
            <div style={{ fontSize:16, fontWeight:800, color:COLORS.navy, marginBottom:4 }}>🏭 Nouveau fournisseur</div>
            <div style={{ fontSize:12, color:"#94A3B8", marginBottom:18 }}>Ajoutez un fournisseur à votre répertoire</div>
            <Field label="Raison sociale *" stateKey="nom" ph="Ex: BCI Trade SARL" />
            <div style={{ marginBottom:12 }}>
              <label style={labelStyle}>Catégorie</label>
              <select value={form.categorie} onChange={e=>setForm(f=>({...f,categorie:e.target.value}))} style={inpStyle}>
                {["Matériaux","Ferraillage","Sous-traitant","Transport","Location matériel","Bureau d'études","Autre"].map(c=><option key={c}>{c}</option>)}
              </select>
            </div>
            <Field label="Nom du contact" stateKey="contact" ph="Ex: Kouassi Edmond" />
            <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:10 }}>
              <Field label="Téléphone" stateKey="tel" type="tel" ph="+225 ..." />
              <Field label="Ville" stateKey="ville" ph="Ex: Abidjan" />
            </div>
            <Field label="Email" stateKey="email" type="email" ph="contact@entreprise.ci" />
            <Field label="Délai de livraison" stateKey="delaiLivraison" ph="Ex: 3-5 jours" />
            <div style={{ display:"flex", gap:10, marginTop:8 }}>
              <button onClick={()=>setShowForm(false)} style={{ flex:1, padding:"10px", border:"1px solid #E2E8F0", borderRadius:8, background:"#fff", cursor:"pointer", fontWeight:600, color:"#64748B" }}>Annuler</button>
              <button onClick={ajouterFournisseur} style={{ flex:1, padding:"10px", background:COLORS.navy, border:"none", borderRadius:8, color:"#fff", fontWeight:700, cursor:"pointer" }}>Ajouter</button>
            </div>
          </div>
        </div>
      )}

      {showCmdForm && (
        <div style={modalStyle} onClick={e=>e.target===e.currentTarget&&setShowCmdForm(false)}>
          <div style={boxStyle}>
            <div style={{ fontSize:16, fontWeight:800, color:COLORS.navy, marginBottom:4 }}>📦 Passer une commande</div>
            <div style={{ fontSize:12, color:"#94A3B8", marginBottom:18 }}>Enregistrez une commande fournisseur</div>
            <div style={{ marginBottom:12 }}>
              <label style={labelStyle}>Fournisseur *</label>
              <select value={cmdForm.fournisseur} onChange={e=>setCmdForm(f=>({...f,fournisseur:e.target.value}))} style={inpStyle}>
                <option value="">— Sélectionner —</option>
                {fournisseurs.filter(f=>f.statut==="Actif").map(f=><option key={f.id}>{f.nom}</option>)}
              </select>
            </div>
            <Field label="Article / Prestation *" stateKey="article" ph="Ex: Ciment Portland 500 sacs" cmd />
            <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:10 }}>
              <Field label="Quantité" stateKey="qte" type="number" ph="0" cmd />
              <Field label="Unité" stateKey="unite" ph="Sacs, M³, ML..." cmd />
            </div>
            <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:10 }}>
              <Field label="Prix unitaire (FCFA)" stateKey="pu" type="number" ph="0" cmd />
              <Field label="Livraison prévue" stateKey="livraison" type="date" cmd />
            </div>
            <Field label="Chantier destinataire" stateKey="chantier" ph="Ex: Cité Pénitentiaire Korhogo" cmd />
            {cmdForm.qte && cmdForm.pu && (
              <div style={{ background:COLORS.amber+"15", border:`1px solid ${COLORS.amber}40`, borderRadius:8, padding:"10px 14px", marginBottom:12, fontSize:13, fontWeight:700, color:COLORS.navy }}>
                💰 Total estimé : {(Number(cmdForm.qte)*Number(cmdForm.pu)).toLocaleString("fr-FR")} FCFA
              </div>
            )}
            <div style={{ display:"flex", gap:10 }}>
              <button onClick={()=>setShowCmdForm(false)} style={{ flex:1, padding:"10px", border:"1px solid #E2E8F0", borderRadius:8, background:"#fff", cursor:"pointer", fontWeight:600, color:"#64748B" }}>Annuler</button>
              <button onClick={passerCommande} style={{ flex:1, padding:"10px", background:COLORS.amber, border:"none", borderRadius:8, color:"#fff", fontWeight:700, cursor:"pointer" }}>Enregistrer la commande</button>
            </div>
          </div>
        </div>
      )}

      <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:20 }}>
        <h1 style={{ margin:0, fontSize:22, fontWeight:800, color:COLORS.navy }}>Fournisseurs & Partenaires</h1>
        <div style={{ display:"flex", gap:8 }}>
          <button onClick={()=>setShowCmdForm(true)} style={{ padding:"10px 16px", border:`1px solid ${COLORS.lightBlue}`, borderRadius:8, background:"#fff", color:COLORS.lightBlue, fontWeight:700, cursor:"pointer", fontSize:13 }}>📦 Nouvelle commande</button>
          <button onClick={()=>setShowForm(true)} style={{ background:COLORS.amber, color:"#fff", border:"none", borderRadius:8, padding:"10px 20px", fontWeight:700, cursor:"pointer", fontSize:13 }}>+ Ajouter fournisseur</button>
        </div>
      </div>

      <div style={{ display:"grid", gridTemplateColumns:"repeat(4,1fr)", gap:12, marginBottom:18 }}>
        {[
          { l:"Fournisseurs actifs", v:fournisseurs.filter(f=>f.statut==="Actif").length, c:COLORS.green },
          { l:"Total achats (cumul)", v:`${(fournisseurs.reduce((a,f)=>a+(f.totalAchats||0),0)/1000000).toFixed(0)} M FCFA`, c:COLORS.navy },
          { l:"Commandes ce mois", v:commandes.length, c:COLORS.lightBlue },
          { l:"En attente / transit", v:commandes.filter(c=>["En attente","En transit"].includes(c.statut)).length, c:COLORS.amber },
        ].map((k,i)=>(
          <div key={i} style={{ background:"#fff", borderRadius:10, padding:"16px 18px", boxShadow:"0 2px 12px rgba(0,0,0,0.06)", borderLeft:`4px solid ${k.c}` }}>
            <div style={{ fontSize:20, fontWeight:800, color:k.c }}>{k.v}</div>
            <div style={{ fontSize:11, color:"#64748B", marginTop:2 }}>{k.l}</div>
          </div>
        ))}
      </div>

      <div style={{ display:"flex", gap:0, marginBottom:18, borderBottom:"2px solid #E2E8F0" }}>
        {[["liste","🏭 Répertoire"],["commandes","📦 Commandes"]].map(([id,label])=>(
          <button key={id} onClick={()=>setView(id)} style={{ padding:"10px 20px", border:"none", background:"none", cursor:"pointer", fontWeight:700, fontSize:13, color:view===id?COLORS.amber:"#94A3B8", borderBottom:view===id?`2px solid ${COLORS.amber}`:"2px solid transparent", marginBottom:-2 }}>
            {label}
          </button>
        ))}
      </div>

      {view==="liste" && (
        <>
          <div style={{ display:"flex", gap:10, marginBottom:16, flexWrap:"wrap" }}>
            <input value={search} onChange={e=>setSearch(e.target.value)} placeholder="Rechercher un fournisseur..."
              style={{ flex:1, minWidth:200, padding:"9px 14px", border:"1px solid #E2E8F0", borderRadius:8, fontSize:13, outline:"none", background:"#fff" }} />
            <div style={{ display:"flex", gap:6, flexWrap:"wrap" }}>
              {categories.map(c=>(
                <button key={c} onClick={()=>setFilterCat(c)} style={{ padding:"7px 12px", borderRadius:8, border:"1px solid", borderColor:filterCat===c?COLORS.navy:"#E2E8F0", background:filterCat===c?COLORS.navy:"#fff", color:filterCat===c?"#fff":"#64748B", fontWeight:600, fontSize:11, cursor:"pointer" }}>{c}</button>
              ))}
            </div>
          </div>
          <div style={{ display:"grid", gridTemplateColumns:"repeat(2,1fr)", gap:14 }}>
            {filtered.map((f,i)=>(
              <div key={i} onClick={()=>setSelected(f)}
                style={{ background:"#fff", borderRadius:12, padding:20, boxShadow:"0 2px 12px rgba(0,0,0,0.06)", cursor:"pointer", border:"1px solid transparent", transition:"all 0.2s" }}
                onMouseEnter={e=>{e.currentTarget.style.borderColor=COLORS.amber;e.currentTarget.style.transform="translateY(-2px)";}}
                onMouseLeave={e=>{e.currentTarget.style.borderColor="transparent";e.currentTarget.style.transform="none";}}>
                <div style={{ display:"flex", justifyContent:"space-between", alignItems:"flex-start", marginBottom:12 }}>
                  <div style={{ display:"flex", gap:10, alignItems:"center" }}>
                    <div style={{ width:42, height:42, borderRadius:10, background:(catColor[f.categorie]||"#888")+"18", display:"flex", alignItems:"center", justifyContent:"center", fontSize:20 }}>🏭</div>
                    <div>
                      <div style={{ fontSize:14, fontWeight:700, color:COLORS.navy }}>{f.nom}</div>
                      <div style={{ marginTop:3 }}><StarRating note={f.note||0} /></div>
                    </div>
                  </div>
                  <div style={{ display:"flex", flexDirection:"column", gap:4, alignItems:"flex-end" }}>
                    <Badge label={f.categorie} color={catColor[f.categorie]||"#888"} />
                    <Badge label={f.statut} color={statColor[f.statut]||"#888"} />
                  </div>
                </div>
                <div style={{ display:"grid", gridTemplateColumns:"repeat(3,1fr)", gap:8, marginBottom:10 }}>
                  {[["Contact",f.contact?.split(" ")[0]],["Commandes",f.commandes],["Délai",f.delaiLivraison]].map(([l,v],j)=>(
                    <div key={j} style={{ background:"#F8FAFC", borderRadius:7, padding:"7px 10px" }}>
                      <div style={{ fontSize:10, color:"#94A3B8" }}>{l}</div>
                      <div style={{ fontSize:12, fontWeight:700, color:COLORS.navy, overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{v||"—"}</div>
                    </div>
                  ))}
                </div>
                <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", paddingTop:10, borderTop:"1px solid #F1F5F9" }}>
                  <span style={{ fontSize:11, color:"#94A3B8" }}>Dernière cmd : {f.derniereCommande}</span>
                  <span style={{ fontSize:13, fontWeight:800, color:COLORS.navy }}>{((f.totalAchats||0)/1000000).toFixed(1)} M FCFA</span>
                </div>
              </div>
            ))}
          </div>
        </>
      )}

      {view==="commandes" && (
        <div style={{ background:"#fff", borderRadius:12, overflow:"hidden", boxShadow:"0 2px 12px rgba(0,0,0,0.06)" }}>
          <div style={{ display:"grid", gridTemplateColumns:"1.2fr 1.5fr 2fr 0.7fr 0.7fr 1fr 1fr 1fr", background:"#F8FAFC", padding:"12px 16px", borderBottom:"1px solid #E2E8F0" }}>
            {["N° CMD","Fournisseur","Article","Qté","Unité","Montant","Livraison","Statut"].map((h,i)=>(
              <div key={i} style={{ fontSize:11, fontWeight:700, color:"#94A3B8", textTransform:"uppercase", letterSpacing:0.5 }}>{h}</div>
            ))}
          </div>
          {commandes.map((c,i)=>(
            <div key={i} style={{ display:"grid", gridTemplateColumns:"1.2fr 1.5fr 2fr 0.7fr 0.7fr 1fr 1fr 1fr", padding:"12px 16px", borderBottom:"1px solid #F1F5F9", alignItems:"center", background:i%2===0?"#fff":"#FAFBFC" }}>
              <div style={{ fontSize:12, fontWeight:700, color:COLORS.lightBlue }}>{c.num}</div>
              <div style={{ fontSize:12, color:"#334155", overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{c.fournisseur}</div>
              <div style={{ fontSize:12, fontWeight:600, color:"#334155", overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{c.article}</div>
              <div style={{ fontSize:12, color:"#64748B" }}>{c.qte}</div>
              <div style={{ fontSize:12, color:"#64748B" }}>{c.unite}</div>
              <div style={{ fontSize:13, fontWeight:700, color:COLORS.navy }}>{((c.montant||0)/1000).toFixed(0)}K</div>
              <div style={{ fontSize:12, color:"#64748B" }}>{c.livraison||"—"}</div>
              <Badge label={c.statut} color={cmdStatColor[c.statut]||"#888"} />
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

// ─── MAGASIN DE DONNÉES GLOBAL (TEMPS RÉEL & INTERCONNECTÉ) ───────────
// Source de vérité unique : toutes les pages lisent / écrivent ici.
// Aucune donnée n'est isolée : une action dans un module met à jour
// automatiquement les modules liés (budgets, stocks, notifications, documents...).

const AppDataContext = createContext(null);

// ─── CAISSES DE CHANTIER ─────────────────────────────────────────────
const caissesData = [
  {
    id: "caisse1", chantier: "Cité Pénitentiaire Korhogo", commis: "Soro Moussa",
    solde: 742000,
    mouvements: [
      { id:"m1", date:"01/06/2026", type:"Approvisionnement", montant:  800000, libelle:"Approvisionnement mensuel juin",      categorie:"Approvisionnement", statut:"Validé" },
      { id:"m2", date:"05/06/2026", type:"Dépense",           montant: -48000,  libelle:"Carburant groupe électrogène",         categorie:"Carburant",         statut:"Validé" },
      { id:"m3", date:"10/06/2026", type:"Dépense",           montant: -65000,  libelle:"Achat urgent ciment 3 sacs",           categorie:"Matériaux",         statut:"Validé" },
      { id:"m4", date:"15/06/2026", type:"Dépense",           montant: -45000,  libelle:"Facture eau SODECI — chantier",        categorie:"Fluides",           statut:"Validé" },
      { id:"m5", date:"20/06/2026", type:"Dépense",           montant: -55000,  libelle:"Loyer appartement chef chantier",      categorie:"Loyer",             statut:"Validé" },
      { id:"m6", date:"25/06/2026", type:"Dépense",           montant: -85000,  libelle:"Transport livraison fer à béton",      categorie:"Transport",         statut:"Validé" },
      { id:"m7", date:"28/06/2026", type:"Dépense",           montant: -40000,  libelle:"Carburant camion benne",               categorie:"Carburant",         statut:"Validé" },
      { id:"m8", date:"30/06/2026", type:"Dépense",           montant: -65000,  libelle:"Facture CIE électricité chantier",     categorie:"Fluides",           statut:"Validé" },
    ],
  },
  {
    id: "caisse2", chantier: "Projet INJS", commis: "Koné Aminata",
    solde: 315000,
    mouvements: [
      { id:"m9",  date:"01/06/2026", type:"Approvisionnement", montant:  500000, libelle:"Approvisionnement juin INJS",          categorie:"Approvisionnement", statut:"Validé" },
      { id:"m10", date:"08/06/2026", type:"Dépense",           montant: -80000,  libelle:"Carburant engins terrain",             categorie:"Carburant",         statut:"Validé" },
      { id:"m11", date:"14/06/2026", type:"Dépense",           montant: -55000,  libelle:"Loyer magasin stockage matériels",     categorie:"Loyer",             statut:"Validé" },
      { id:"m12", date:"22/06/2026", type:"Dépense",           montant: -50000,  libelle:"Pièces de rechange vibreur",           categorie:"Maintenance",       statut:"Validé" },
    ],
  },
  {
    id: "caisse3", chantier: "Gaba", commis: "Dembélé Cheick",
    solde: 428000,
    mouvements: [
      { id:"m13", date:"01/06/2026", type:"Approvisionnement", montant:  500000, libelle:"Approvisionnement juin Gaba",          categorie:"Approvisionnement", statut:"Validé" },
      { id:"m14", date:"10/06/2026", type:"Dépense",           montant: -42000,  libelle:"Carburant véhicules logistique",       categorie:"Carburant",         statut:"Validé" },
      { id:"m15", date:"20/06/2026", type:"Dépense",           montant: -30000,  libelle:"Achat outillage urgent",               categorie:"Matériaux",         statut:"Validé" },
    ],
  },
  {
    id: "caisse4", chantier: "Mac Azaguié", commis: "Bamba Issouf",
    solde: 38000,
    mouvements: [
      { id:"m16", date:"10/04/2026", type:"Approvisionnement", montant:  200000, libelle:"Approvisionnement démarrage chantier", categorie:"Approvisionnement", statut:"Validé" },
      { id:"m17", date:"20/04/2026", type:"Dépense",           montant: -85000,  libelle:"Carburant engins topographie",         categorie:"Carburant",         statut:"Validé" },
      { id:"m18", date:"05/05/2026", type:"Dépense",           montant: -47000,  libelle:"Facture eau SODECI",                   categorie:"Fluides",           statut:"Validé" },
      { id:"m19", date:"15/05/2026", type:"Dépense",           montant: -30000,  libelle:"Location bureau chantier",             categorie:"Loyer",             statut:"Validé" },
    ],
  },
];

// ─── JOURNAL DE CHANTIER (photos + observations) ─────────────────────
const journalChantierData = [
  {
    id:"j1", date:"28/06/2026 10:14", chantier:"Cité Pénitentiaire Korhogo",
    auteur:"Kouadio Aimé", role:"Conducteur de travaux",
    type:"Travaux", photos:[], observation:"Élévation murs enceinte — levée 3 terminée sur le côté nord. Hauteur atteinte : 4,20 m. Coffrage côté ouest en cours de montage. Prochain coulage prévu 02/07.",
  },
  {
    id:"j2", date:"27/06/2026 08:45", chantier:"Cité Pénitentiaire Korhogo",
    auteur:"Soro Moussa", role:"Commis",
    type:"Stock", photos:[], observation:"Réception 320 sacs ciment CEM II/B — Bon de livraison BCI Trade N°4521. Contrôle visuel : sacs en bon état, stockés zone A couverte.",
  },
  {
    id:"j3", date:"25/06/2026 15:30", chantier:"Projet INJS",
    auteur:"Koné Aminata", role:"Commis",
    type:"Incident", photos:[], observation:"Vibreur à béton V01 en panne — roulement défaillant. Mécanicien Diomandé J. prévenu, pièce commandée chez fournisseur. Travaux de dalle suspendus. Reprise estimée 28/06.",
  },
  {
    id:"j4", date:"24/06/2026 11:00", chantier:"Projet INJS",
    auteur:"Bamba A.", role:"Conducteur de travaux",
    type:"Travaux", photos:[], observation:"Tribune nord — pose des sièges commencée. 120 sièges posés sur 480 prévus. Équipe de 8 personnes. Cadence : 40 sièges/jour. Finition peinture tribune sud terminée.",
  },
  {
    id:"j5", date:"22/06/2026 09:00", chantier:"Gaba",
    auteur:"Dembélé Cheick", role:"Commis",
    type:"Logistique", photos:[], observation:"Réception camion 12T gravier 20/40 — BL N°GBA-0089. Chauffeur : Koné Y. Déversement zone stockage B. Quantité vérifiée : 12T conforme au bon de commande.",
  },
  {
    id:"j6", date:"20/06/2026 14:30", chantier:"Mac Azaguié",
    auteur:"Bamba Issouf", role:"Commis",
    type:"Stock", photos:[], observation:"Réception lot matériels outillage — 10 pelles rondes, 6 pioches, 4 brouettes. Réf. commande MAC-0012. Matériels en bon état. Stockés local gardien.",
  },
];

// ─── TRANSFERTS ENTRE CHANTIERS (historique) ─────────────────────────
const transfertsChantierData = [];

// ─── REPLIS ──────────────────────────────────────────────────────────
const replisData = [
  {
    id: "r1", date: "10/05/2026", chantier: "Cité Pénitentiaire Korhogo (Phase 1 - clôturé)",
    commis: "Soro Moussa", statut: "Clôturé",
    articles: [
      { produit: "Ciment Portland CEM II/B", quantite: 120, unite: "Sacs 50kg" },
      { produit: "Fer à béton Ø8",           quantite: 80,  unite: "Barres"    },
      { produit: "Bois coffrage 50×100",     quantite: 150, unite: "ML"        },
      { produit: "Brouette acier 80L",       quantite: 3,   unite: "Unités"    },
      { produit: "Marteau de maçon 500g",    quantite: 4,   unite: "Unités"    },
    ],
    retourCaisse: 285000,
    note: "Repli Phase 1 — béton restant coulé sur site avant fermeture. Matériels en bon état rapatriés à l'entrepôt central.",
  },
];
const commisData = [
  { id: "c1", nom: "Soro Moussa",    tel: "07 00 11 22 33", chantiers: ["Cité Pénitentiaire Korhogo", "Gaba"], actif: true },
  { id: "c2", nom: "Koné Aminata",   tel: "05 44 55 66 77", chantiers: ["Projet INJS"],                         actif: true },
  { id: "c3", nom: "Bamba Issouf",   tel: "01 88 99 00 11", chantiers: ["Mac Azaguié"],                          actif: true },
  { id: "c4", nom: "Touré Mariam",   tel: "07 22 33 44 55", chantiers: ["Cité Pénitentiaire Korhogo"],           actif: true },
  { id: "c5", nom: "Dembélé Cheick", tel: "05 66 77 88 99", chantiers: ["Gaba", "Projet INJS"],                  actif: true },
];


function buildInitialState() {
  // Calculer le stockEntrepot de chaque produit à partir des replis historiques
  const entrepotMap = {};
  replisData.filter(r => r.statut === "Clôturé").forEach(r =>
    r.articles.forEach(a => { entrepotMap[a.produit] = (entrepotMap[a.produit] || 0) + a.quantite; })
  );

  const stocks = mockData.stocks.map(s => ({
    ...s,
    stockEntrepot: entrepotMap[s.produit] || 0,
  }));

  return {
    user: mockData.user,
    // Comptes utilisateurs créés par l'administrateur : identifiant + mot de passe
    // + profil (roleId) + chantiers attribués. C'est cette liste, et non plus un
    // choix manuel de profil, qui détermine l'espace de travail après connexion.
    comptes: ROLES.map(r => ({
      id: `cpt-${r.id}`,
      nom: r.name,
      identifiant: r.id,
      motDePasse: r.password,
      roleId: r.id,
      actif: true,
      chantiersAssignes: r.chantierScope ? (r.chantiersAssignes || []) : [],
      dateCreation: "01/01/2026",
    })),
    chantiers: mockData.chantiers,
    planning: mockData.planning,
    equipes: mockData.equipes,
    stocks,
    commis: commisData,
    replis: replisData,
    caisses: caissesData,
    journalChantier: journalChantierData,
    transfertsChantier: transfertsChantierData,
    depenses: mockData.depenses,
    notifications: mockData.notifications.map((n, i) => ({
      id: `n-seed-${i}`, msg: n.msg, type: n.type, ts: Date.now() - (i + 1) * 1000 * 60 * 18,
    })),
    hse: mockData.hse,
    // Seuil global d'alerte sur la consommation du budget (%) — applicable à tout
    // chantier qui n'a pas défini son propre seuil personnalisé (champ seuilBudget).
    // budgetActif / stockActif permettent à l'utilisateur de couper les alertes
    // correspondantes sans perdre les valeurs de seuil configurées.
    // sonActif active/désactive le signal sonore (3x2 bips) joué à chaque alerte.
    seuils: { budget: 80, budgetActif: true, stockActif: true, sonActif: true, planningActif: true, planningJours: 5 },
    logistique: logistiqueData,
    factures: facturesData,
    documents: docsData,
    fournisseurs: fournisseursData,
    commandes: commandesData,
    dqe: DQE_INITIAL,
    dqeHistorique: [
      { type: "import", titre: "Import initial DQE — Cité Pénitentiaire Korhogo", user: "Kouadio Aimé", date: "15/03/2026 09:14", motif: null, details: null },
      { type: "modification", titre: "G-03 — Quantité exécutée mise à jour", user: "Konan B.", date: "18/06/2026 14:32", motif: "Avancement réel mesuré sur site le 18/06 — 38 M³ coulés au lieu de 42 prévus, retard ferraillage.", details: [{ champ: "Qté exécutée", avant: 32, apres: 38 }] },
      { type: "modification", titre: "T-03 — Quantité marché révisée (avenant n°1)", user: "Kouadio Aimé", date: "10/06/2026 11:05", motif: "Avenant n°1 MOA : extension linéaire caniveaux suite modification plan masse. Validé architecte 08/06.", details: [{ champ: "Qté marché", avant: 150, apres: 180 }, { champ: "Statut", avant: "Non démarré", apres: "En cours" }] },
    ],
  };
}

function appDataReducer(state, action) {
  switch (action.type) {
    case "SET": {
      const nextVal = action.updater(state[action.key]);
      return { ...state, [action.key]: nextVal };
    }
    case "PATCH":
      return action.updater(state);
    default:
      return state;
  }
}

function findChantierBaseName(nom) {
  // normalise "Cité Pénitentiaire Korhogo" / "Résidence Palmiers" / "Projet INJS" etc.
  return (nom || "").toLowerCase();
}

function matchChantier(chantiers, label) {
  if (!label) return null;
  const l = findChantierBaseName(label);
  return chantiers.find(c => l.includes(findChantierBaseName(c.nom.split(" ").slice(0, 2).join(" ")))
    || findChantierBaseName(c.nom).includes(l)
    || l.includes(findChantierBaseName(c.nom)));
}

function AppDataProvider({ children }) {
  const [state, dispatch] = useReducer(appDataReducer, undefined, buildInitialState);

  // ─── Helpers d'interconnexion entre modules ───
  const addNotification = (msg, type = "info") => {
    dispatch({
      type: "PATCH",
      updater: s => ({ ...s, notifications: [{ id: `n-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`, msg, type, ts: Date.now() }, ...s.notifications] }),
    });
  };

  // Création d'un chantier : impacte chantiers + notifications + planning
  const creerChantier = (form) => {
    dispatch({
      type: "PATCH",
      updater: s => {
        const budgetM = Math.round((Number(form.budget) || 0) / 1000000);
        // Modules par défaut si non fournis (cas rétrocompatibilité)
        const defaultModules = Object.fromEntries(MODULES_CHANTIER.map(m => [m.id, m.defaut]));
        const nouveau = {
          id: Date.now(),
          nom: form.nom,
          lieu: `${form.lieu}${form.ville ? ", " + form.ville : ""}`,
          avancement: 0, budget: budgetM || 0, depense: 0,
          statut: form.statut || "Démarrage",
          chef: form.chef || "—",
          client: form.client || "—",
          dateDebut: form.dateDebut || "",
          dateFin: form.dateFin || "",
          equipe: Number(form.equipeInitiale) || 0,
          risque: "Faible",
          type: form.type || "",
          description: form.description || "",
          modules: form.modules || defaultModules,
        };
        const planningExtra = form.modules?.planning !== false && form.dateDebut && form.dateFin ? [{
          tache: "Lancement chantier", chantier: form.nom,
          debut: new Date(form.dateDebut).toLocaleDateString("fr-FR", { day: "2-digit", month: "2-digit" }),
          fin: new Date(form.dateFin).toLocaleDateString("fr-FR", { day: "2-digit", month: "2-digit" }),
          avancement: 0, resp: form.chef || "—",
        }] : [];
        // Créer la caisse si le module caisse est activé
        const caisseExtra = form.modules?.caisse !== false ? [{
          id: `caisse-${Date.now()}`, chantier: form.nom, commis: "", solde: 0, mouvements: [],
        }] : [];
        return {
          ...s,
          chantiers: [nouveau, ...s.chantiers],
          planning: [...planningExtra, ...s.planning],
          caisses: [...caisseExtra, ...s.caisses],
          notifications: [{
            id: `n-${Date.now()}`,
            msg: `✅ Nouveau chantier "${form.nom}" créé — ${Object.values(form.modules || defaultModules).filter(Boolean).length} module(s) activé(s)`,
            type: "success", ts: Date.now(),
          }, ...s.notifications],
        };
      },
    });
  };

  // Import DQE : impacte DQE + budget/avancement du chantier + documents + dépenses + notifications + journal
  const importerDQE = ({ chantier, parsed, nomFichier, fileType }) => {
    dispatch({
      type: "PATCH",
      updater: s => {
        const existants = s.dqe.filter(ch => ch.chantier !== chantier);
        const nouveauxChapitres = parsed.map(ch => ({ ...ch, chantier }));
        const allLignes = parsed.flatMap(c => c.lignes);
        const totalMarche = allLignes.reduce((sum, l) => sum + l.qte_marche * l.pu, 0);
        const totalExec = allLignes.reduce((sum, l) => sum + l.qte_exec * l.pu, 0);
        const tauxExec = totalMarche > 0 ? Math.round((totalExec / totalMarche) * 100) : 0;
        const budgetM = Math.round(totalMarche / 1000000);

        const chantiers = s.chantiers.map(c => {
          if (c.nom !== chantier) return c;
          return {
            ...c,
            budget: Math.max(c.budget, budgetM),
            depense: Math.round(totalExec / 1000000),
            avancement: Math.max(c.avancement, tauxExec),
          };
        });

        const documents = [{
          nom: `${nomFichier}`, type: "DQE", format: fileType === "excel" ? "XLSX" : "PDF",
          taille: "—", chantier, date: new Date().toLocaleDateString("fr-FR"), version: "v1.0", auteur: s.user.name,
        }, ...s.documents];

        const nbLignes = allLignes.length;
        const seuilApplique = chantiers.find(c => c.nom === chantier);
        const notifications = [{
          id: `n-${Date.now()}`,
          msg: `DQE déployé pour ${chantier} — ${nbLignes} lignes, ${(totalMarche / 1000000).toFixed(1)} M FCFA. Budget et avancement du chantier mis à jour.`,
          type: "success", ts: Date.now(),
        }, ...s.notifications];
        if (seuilApplique) {
          const info = chantierSeuilDepasse(seuilApplique, s);
          if (alerteChantierActive(seuilApplique, s) && info.depasse) {
            notifications.unshift({ id: `n-${Date.now()}-seuil`, msg: `⚠️ Seuil budget atteint sur ${chantier} (seuil ${info.label}) suite à l'import DQE — ${seuilApplique.depense} M / ${seuilApplique.budget} M FCFA`, type: "alerte", ts: Date.now() });
            if (s.seuils.sonActif !== false) playAlertBeep();
          }
        }

        const dqeHistorique = [...s.dqeHistorique, {
          type: "import",
          titre: `Import DQE "${nomFichier}" — ${chantier}`,
          user: s.user.name,
          date: new Date().toLocaleDateString("fr-FR") + " " + new Date().toLocaleTimeString("fr-FR", { hour: "2-digit", minute: "2-digit" }),
          motif: `Import automatique depuis ${fileType === "excel" ? "fichier Excel" : "fichier PDF (OCR)"}. ${nbLignes} lignes déployées dans ${parsed.length} chapitres.`,
          details: null,
        }];

        return { ...s, dqe: [...existants, ...nouveauxChapitres], chantiers, documents, notifications, dqeHistorique };
      },
    });
  };

  // Enregistrement dépense : impacte dépenses + budget consommé du chantier + notifications
  // + déclenche une alerte automatique si le seuil de consommation budget est franchi
  const enregistrerDepense = (depense) => {
    dispatch({
      type: "PATCH",
      updater: s => {
        const avant = s.chantiers.find(c => c.nom === depense.chantier);
        const chantiers = s.chantiers.map(c => {
          if (c.nom !== depense.chantier) return c;
          return { ...c, depense: +(c.depense + depense.montant / 1000000).toFixed(2) };
        });
        const apres = chantiers.find(c => c.nom === depense.chantier);
        let notifications = depense.chantier && depense.chantier !== "Multi"
          ? [{ id: `n-${Date.now()}`, msg: `Nouvelle dépense (${depense.categorie}) imputée à ${depense.chantier} : ${(depense.montant / 1000000).toFixed(1)} M FCFA`, type: "info", ts: Date.now() }, ...s.notifications]
          : s.notifications;
        if (apres) {
          const avantDep = chantierSeuilDepasse(avant || apres, s).depasse;
          const apresInfo = chantierSeuilDepasse(apres, s);
          if (alerteChantierActive(apres, s) && apresInfo.depasse && !avantDep) {
            notifications = [{ id: `n-${Date.now()}-seuil`, msg: `⚠️ Seuil budget atteint sur ${apres.nom} (seuil ${apresInfo.label}) — ${apres.depense} M / ${apres.budget} M FCFA`, type: "alerte", ts: Date.now() }, ...notifications];
            if (s.seuils.sonActif !== false) playAlertBeep();
          }
        }
        return { ...s, depenses: [depense, ...s.depenses], chantiers, notifications };
      },
    });
  };

  // Mouvement de stock : impacte stocks + notifications (alerte) + dépense si entrée achetée
  const mouvementStock = (mvt, produitAvant) => {
    dispatch({
      type: "PATCH",
      updater: s => {
        const newStock = mvt.type === "Entrée" ? produitAvant.stock + mvt.quantite : Math.max(0, produitAvant.stock - mvt.quantite);
        const newStatut = newStock < produitAvant.seuil ? "Alerte" : "OK";
        const stocks = s.stocks.map(p => p.produit === mvt.produit
          ? { ...p, stock: newStock, statut: newStatut, mouvement: mvt.type === "Entrée" ? `+${mvt.quantite}` : `-${mvt.quantite}` }
          : p);
        let notifications = s.notifications;
        if (s.seuils.stockActif !== false && newStatut === "Alerte" && produitAvant.statut !== "Alerte") {
          notifications = [{ id: `n-${Date.now()}`, msg: `Stock ${mvt.produit} sous le seuil d'alerte (${newStock} ${produitAvant.unite}) — ${mvt.chantier || produitAvant.chantier}`, type: "alerte", ts: Date.now() }, ...notifications];
          if (s.seuils.sonActif !== false) playAlertBeep();
        }
        return { ...s, stocks, notifications };
      },
    });
  };

  // Repli de chantier : transfère le stock restant sur un chantier vers
  // l'entrepôt central. Chaque article du repli augmente stockEntrepot
  // du produit correspondant. Génère une notification + retour de caisse
  // enregistré comme dépense négative (recette).
  const repliChantier = (repli) => {
    dispatch({
      type: "PATCH",
      updater: s => {
        // Mise à jour stockEntrepot de chaque produit replié
        const stocks = s.stocks.map(p => {
          const art = repli.articles.find(a => a.produit === p.produit);
          if (!art) return p;
          return { ...p, stockEntrepot: (p.stockEntrepot || 0) + art.quantite };
        });
        // Notification
        const totalArticles = repli.articles.reduce((sum, a) => sum + a.quantite, 0);
        const notifications = [{
          id: `n-${Date.now()}`, type: "info", ts: Date.now(),
          msg: `📦 Repli chantier "${repli.chantier}" — ${repli.articles.length} référence(s), ${totalArticles} unités rapatriées à l'entrepôt central (commis : ${repli.commis})`,
        }, ...s.notifications];
        // Retour de caisse → dépense avec montant négatif (recette)
        let depenses = s.depenses;
        if (repli.retourCaisse > 0) {
          depenses = [{
            date: repli.date, libelle: `Retour de caisse — repli chantier ${repli.chantier}`,
            categorie: "Retour caisse", montant: -repli.retourCaisse, chantier: repli.chantier, statut: "Validé",
          }, ...depenses];
        }
        return {
          ...s, stocks, notifications, depenses,
          replis: [{ ...repli, id: `r-${Date.now()}`, statut: "Clôturé" }, ...s.replis],
        };
      },
    });
  };

  // Utilisation du stock entrepôt pour une commande : soustrait du stockEntrepot
  // la quantité prélevée (transfert entrepôt → chantier)
  const transfertEntrepot = (produit, quantite, chantier) => {
    dispatch({
      type: "PATCH",
      updater: s => {
        const stocks = s.stocks.map(p => {
          if (p.produit !== produit) return p;
          const prelevé = Math.min(p.stockEntrepot || 0, quantite);
          const newTotal = p.stock + prelevé;
          return {
            ...p,
            stockEntrepot: (p.stockEntrepot || 0) - prelevé,
            stock: newTotal,
            statut: newTotal < p.seuil ? "Alerte" : "OK",
            mouvement: `+${prelevé} (entrepôt→${chantier})`,
          };
        });
        const notifications = [{
          id: `n-${Date.now()}`, type: "info", ts: Date.now(),
          msg: `🏭 Transfert entrepôt → ${chantier} : ${quantite} × ${produit}`,
        }, ...s.notifications];
        return { ...s, stocks, notifications };
      },
    });
  };

  // Mise à jour de l'état (condition) d'un stock — commis
  const updateEtatStock = (produit, etat) => {
    dispatch({ type:"PATCH", updater: s => ({ ...s, stocks: s.stocks.map(p => p.produit === produit ? { ...p, etat } : p) }) });
  };

  // Transfert de stock inter-chantiers
  const transfertStockChantier = (transfert) => {
    dispatch({
      type: "PATCH",
      updater: s => {
        const prod = s.stocks.find(p => p.produit === transfert.produit);
        return {
          ...s,
          stocks: s.stocks.map(p => p.produit === transfert.produit ? { ...p, mouvement: `→${transfert.chantierDest.split(" ")[0]}` } : p),
          transfertsChantier: [{ ...transfert, id:`tc-${Date.now()}`, date:new Date().toLocaleDateString("fr-FR"), statut:"Effectué" }, ...s.transfertsChantier],
          notifications: [{ id:`n-${Date.now()}`, type:"info", ts:Date.now(), msg:`🔄 Transfert : ${transfert.quantite} ${prod?.unite||""} "${transfert.produit}" — ${transfert.chantierSrc} → ${transfert.chantierDest}` }, ...s.notifications],
        };
      },
    });
  };

  // Approvisionnement caisse chantier par la comptabilité
  const approvisionnerCaisse = (chantier, montant, libelle) => {
    dispatch({
      type: "PATCH",
      updater: s => {
        const mvt = { id:`m-${Date.now()}`, date:new Date().toLocaleDateString("fr-FR"), type:"Approvisionnement", montant, libelle:libelle||"Approvisionnement comptabilité", categorie:"Approvisionnement", statut:"Validé" };
        const caisses = s.caisses.some(c => c.chantier === chantier)
          ? s.caisses.map(c => c.chantier === chantier ? { ...c, solde:c.solde+montant, mouvements:[mvt,...c.mouvements] } : c)
          : [...s.caisses, { id:`caisse-${Date.now()}`, chantier, commis:"", solde:montant, mouvements:[mvt] }];
        return { ...s, caisses, notifications:[{ id:`n-${Date.now()}`, type:"info", ts:Date.now(), msg:`💰 Caisse "${chantier}" approvisionnée : +${montant.toLocaleString("fr-FR")} FCFA` }, ...s.notifications] };
      },
    });
  };

  // Dépense de caisse chantier par le commis
  const depenseCaisse = (chantier, dep) => {
    dispatch({
      type: "PATCH",
      updater: s => {
        const mvt = { id:`m-${Date.now()}`, date:dep.date||new Date().toLocaleDateString("fr-FR"), type:"Dépense", montant:-Math.abs(dep.montant), libelle:dep.libelle, categorie:dep.categorie, statut:"Validé" };
        return { ...s, caisses: s.caisses.map(c => c.chantier===chantier ? { ...c, solde:c.solde-Math.abs(dep.montant), mouvements:[mvt,...c.mouvements] } : c) };
      },
    });
  };

  // Retour de caisse à la comptabilité
  const retourCaisseCompta = (chantier, montant, note) => {
    dispatch({
      type: "PATCH",
      updater: s => {
        const mvt = { id:`m-${Date.now()}`, date:new Date().toLocaleDateString("fr-FR"), type:"Retour caisse", montant:-montant, libelle:note||"Retour caisse comptabilité", categorie:"Retour caisse", statut:"Validé" };
        return {
          ...s,
          caisses: s.caisses.map(c => c.chantier===chantier ? { ...c, solde:Math.max(0,c.solde-montant), mouvements:[mvt,...c.mouvements] } : c),
          depenses: [{ date:mvt.date, libelle:mvt.libelle, categorie:"Retour caisse", montant:-montant, chantier, statut:"Validé" }, ...s.depenses],
          notifications: [{ id:`n-${Date.now()}`, type:"info", ts:Date.now(), msg:`🏦 Retour de caisse "${chantier}" : ${montant.toLocaleString("fr-FR")} FCFA` }, ...s.notifications],
        };
      },
    });
  };

  // Publication journal chantier (photo + observation)
  const publierJournal = (pub) => {
    dispatch({
      type: "PATCH",
      updater: s => ({
        ...s,
        journalChantier: [{ ...pub, id:`j-${Date.now()}`, date:new Date().toLocaleDateString("fr-FR")+" "+new Date().toLocaleTimeString("fr-FR",{hour:"2-digit",minute:"2-digit"}) }, ...s.journalChantier],
        notifications: [{ id:`n-${Date.now()}`, type:"info", ts:Date.now(), msg:`📸 Publication "${pub.type}" sur ${pub.chantier} par ${pub.auteur}` }, ...s.notifications],
      }),
    });
  };

  // Activer / désactiver un module depuis la fiche chantier
  const toggleModuleChantier = (chantierId, moduleId) => {
    dispatch({
      type: "PATCH",
      updater: s => ({
        ...s,
        chantiers: s.chantiers.map(c => {
          if (c.id !== chantierId) return c;
          const modules = { ...(c.modules || {}), [moduleId]: !(c.modules?.[moduleId] ?? true) };
          return { ...c, modules };
        }),
      }),
    });
  };

  // Commande fournisseur : impacte fournisseurs + dépenses + notifications
  const passerCommandeFournisseur = (commande) => {
    dispatch({
      type: "PATCH",
      updater: s => {
        const fournisseurs = s.fournisseurs.map(f => f.nom === commande.fournisseur
          ? { ...f, commandes: f.commandes + 1, totalAchats: (f.totalAchats || 0) + commande.montant, derniereCommande: commande.date }
          : f);
        const depenses = commande.chantier ? [{
          date: commande.date, libelle: `Commande ${commande.fournisseur} — ${commande.article}`,
          categorie: "Matériaux", montant: commande.montant, chantier: commande.chantier, statut: "En attente",
        }, ...s.depenses] : s.depenses;
        const notifications = [{ id: `n-${Date.now()}`, msg: `Commande ${commande.num} passée chez ${commande.fournisseur} (${commande.article}) — ${(commande.montant / 1000).toFixed(0)} K FCFA`, type: "info", ts: Date.now() }, ...s.notifications];
        return { ...s, commandes: [commande, ...s.commandes], fournisseurs, depenses, notifications };
      },
    });
  };

  // Nouvelle facture : impacte factures + documents + notifications
  const creerFactureCascade = (facture) => {
    dispatch({
      type: "PATCH",
      updater: s => ({
        ...s,
        factures: [facture, ...s.factures],
        documents: [{ nom: `Facture ${facture.num} — ${facture.client}`, type: "Facture", format: "PDF", taille: "—", chantier: facture.chantier, date: facture.date, version: "v1.0", auteur: s.user.name }, ...s.documents],
        notifications: [{ id: `n-${Date.now()}`, msg: `Facture ${facture.num} émise pour ${facture.client} — ${(facture.montant / 1000000).toFixed(1)} M FCFA`, type: "info", ts: Date.now() }, ...s.notifications],
      }),
    });
  };

  // Signalement HSE : impacte hse + risque chantier + notifications
  const signalerHSE = (event) => {
    dispatch({
      type: "PATCH",
      updater: s => {
        const chantiers = event.gravite === "Élevé" || event.gravite === "Modéré"
          ? s.chantiers.map(c => c.nom === event.chantier ? { ...c, risque: event.gravite === "Élevé" ? "Élevé" : (c.risque === "Élevé" ? "Élevé" : "Moyen") } : c)
          : s.chantiers;
        return {
          ...s,
          hse: [event, ...s.hse],
          chantiers,
          notifications: [{ id: `n-${Date.now()}`, msg: `${event.type} signalé — ${event.chantier} (${event.gravite}) : ${event.description}`, type: "alerte", ts: Date.now() }, ...s.notifications],
        };
      },
    });
  };

  // Réglage du seuil global de consommation budget (%) appliqué à tous les
  // chantiers sans seuil personnalisé
  const updateSeuilGlobal = (valeur) => {
    dispatch({
      type: "PATCH",
      updater: s => ({ ...s, seuils: { ...s.seuils, budget: Math.max(1, Math.min(100, Number(valeur) || 80)) } }),
    });
  };

  // Seuil de consommation budget personnalisé pour un chantier donné (%)
  // — passer null/"" pour revenir au seuil global
  const updateSeuilChantierBudget = (chantierId, valeur) => {
    dispatch({
      type: "PATCH",
      updater: s => ({
        ...s,
        chantiers: s.chantiers.map(c => {
          if (c.id !== chantierId) return c;
          if (valeur === "" || valeur === null || valeur === undefined) {
            return { ...c, seuilBudget: undefined, seuilBudgetMontant: undefined };
          }
          const pct = Math.max(1, Math.min(100, Number(valeur)));
          const montantEquivalent = Math.round(c.budget * pct / 100);
          return { ...c, seuilBudget: pct, seuilBudgetType: "pourcentage", seuilBudgetMontant: montantEquivalent };
        }),
      }),
    });
  };

  // Seuil minimum d'un produit en stock — recalcule le statut OK/Alerte et
  // déclenche une notification si le produit se retrouve sous le nouveau seuil
  const applySeuilStock = (s, produit, seuilNum) => {
    const avant = s.stocks.find(p => p.produit === produit);
    const stocks = s.stocks.map(p => p.produit === produit
      ? { ...p, seuil: seuilNum, statut: p.stock < seuilNum ? "Alerte" : "OK" }
      : p);
    let notifications = s.notifications;
    if (s.seuils.stockActif !== false && avant && avant.stock < seuilNum && avant.statut !== "Alerte") {
      notifications = [{ id: `n-${Date.now()}`, msg: `Nouveau seuil défini pour ${produit} (${seuilNum} ${avant.unite}) — le stock actuel (${avant.stock}) est désormais sous le seuil`, type: "alerte", ts: Date.now() }, ...notifications];
      if (s.seuils.sonActif !== false) playAlertBeep();
    }
    return { ...s, stocks, notifications };
  };

  const updateSeuilStock = (produit, valeur) => {
    dispatch({
      type: "PATCH",
      updater: s => applySeuilStock(s, produit, Math.max(0, Number(valeur) || 0)),
    });
  };

  // Seuil stock saisi en % du stock actuel — converti automatiquement en
  // quantité (seuil = stock actuel × pourcentage / 100) et vis-versa via
  // updateSeuilStock ci-dessus
  const updateSeuilStockPourcentage = (produit, pctValeur) => {
    dispatch({
      type: "PATCH",
      updater: s => {
        const p = s.stocks.find(x => x.produit === produit);
        if (!p) return s;
        const pct = Math.max(0, Math.min(100, Number(pctValeur) || 0));
        const seuilNum = Math.max(0, Math.round((p.stock * pct) / 100));
        return applySeuilStock(s, produit, seuilNum);
      },
    });
  };

  // Active/désactive globalement un type d'alerte de seuil (budget ou stock)
  // sans perdre les valeurs de seuil déjà configurées
  const updateSeuilActif = (cle, valeur) => {
    dispatch({
      type: "PATCH",
      updater: s => ({ ...s, seuils: { ...s.seuils, [cle]: valeur } }),
    });
  };

  // Délai d'anticipation (en jours) avant l'échéance d'une tâche de planning
  // pour déclencher une alerte "échéance proche"
  const updateSeuilPlanningJours = (valeur) => {
    dispatch({
      type: "PATCH",
      updater: s => ({ ...s, seuils: { ...s.seuils, planningJours: Math.max(1, Math.min(30, Number(valeur) || 5)) } }),
    });
  };

  // Bascule le seuil budget d'un chantier entre "pourcentage" et "montant"
  // (saisie d'un montant FCFA fixe directement par l'utilisateur)
  const updateSeuilChantierType = (chantierId, type) => {
    dispatch({
      type: "PATCH",
      updater: s => ({
        ...s,
        chantiers: s.chantiers.map(c => c.id === chantierId ? { ...c, seuilBudgetType: type } : c),
      }),
    });
  };

  // Montant FCFA (en M FCFA, comme les champs budget/depense) déclenchant
  // l'alerte quand seuilBudgetType === "montant"
  const updateSeuilChantierMontant = (chantierId, montant) => {
    dispatch({
      type: "PATCH",
      updater: s => ({
        ...s,
        chantiers: s.chantiers.map(c => {
          if (c.id !== chantierId) return c;
          if (montant === "") return { ...c, seuilBudgetMontant: undefined };
          const m = Number(montant);
          const pctEquivalent = c.budget > 0 ? Math.max(1, Math.min(100, Math.round((m / c.budget) * 100))) : c.seuilBudget;
          return { ...c, seuilBudgetMontant: m, seuilBudgetType: "montant", seuilBudget: pctEquivalent };
        }),
      }),
    });
  };

  // Active/désactive l'alerte de seuil budget pour UN chantier précis,
  // indépendamment de l'interrupteur global et des autres chantiers
  const updateAlerteChantier = (chantierId, valeur) => {
    dispatch({
      type: "PATCH",
      updater: s => ({
        ...s,
        chantiers: s.chantiers.map(c => c.id === chantierId ? { ...c, alerteActive: valeur } : c),
      }),
    });
  };

  const value = {
    state, dispatch, addNotification, creerChantier, importerDQE,
    enregistrerDepense, mouvementStock, passerCommandeFournisseur,
    creerFactureCascade, signalerHSE,
    updateSeuilGlobal, updateSeuilChantierBudget, updateSeuilStock, updateSeuilStockPourcentage, updateSeuilActif, updateAlerteChantier, updateSeuilPlanningJours,
    repliChantier, transfertEntrepot, updateEtatStock, transfertStockChantier,
    approvisionnerCaisse, depenseCaisse, retourCaisseCompta, publierJournal,
    toggleModuleChantier,
    updateSeuilChantierType, updateSeuilChantierMontant,
  };

  return <AppDataContext.Provider value={value}>{children}</AppDataContext.Provider>;
}

function useAppData() {
  const ctx = useContext(AppDataContext);
  if (!ctx) throw new Error("useAppData doit être utilisé sous AppDataProvider");
  return ctx;
}

// Hook miroir de useState mais branché sur le magasin global : aucune
// donnée ne reste locale à une page, tout est partagé et persistant.
function useEntity(key) {
  const { state, dispatch } = useAppData();
  const setValue = (updaterOrValue) => {
    dispatch({ type: "SET", key, updater: typeof updaterOrValue === "function" ? updaterOrValue : () => updaterOrValue });
  };
  return [state[key], setValue];
}

// ─── TEMPS RÉEL ─────────────────────────────────────────────────────────
function useNow(intervalMs = 1000) {
  const [now, setNow] = useState(() => new Date());
  useEffect(() => {
    const id = setInterval(() => setNow(new Date()), intervalMs);
    return () => clearInterval(id);
  }, [intervalMs]);
  return now;
}

function timeAgo(ts) {
  const diff = Math.max(0, Date.now() - ts);
  const min = Math.floor(diff / 60000);
  if (min < 1) return "à l'instant";
  if (min < 60) return `il y a ${min} min`;
  const h = Math.floor(min / 60);
  if (h < 24) return `il y a ${h} h`;
  const d = Math.floor(h / 24);
  return `il y a ${d} j`;
}

function getWeekNumber(d) {
  const date = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
  const dayNum = date.getUTCDay() || 7;
  date.setUTCDate(date.getUTCDate() + 4 - dayNum);
  const yearStart = new Date(Date.UTC(date.getUTCFullYear(), 0, 1));
  return Math.ceil((((date - yearStart) / 86400000) + 1) / 7);
}

function LiveClock({ light = false }) {
  const now = useNow(1000);
  return (
    <div style={{ fontSize: 12, fontWeight: 600, color: light ? "rgba(255,255,255,0.85)" : "#475569", display: "flex", alignItems: "center", gap: 6 }}>
      <span style={{ width: 6, height: 6, borderRadius: "50%", background: COLORS.green, display: "inline-block", boxShadow: `0 0 0 3px ${COLORS.green}25` }} />
      {now.toLocaleDateString("fr-FR", { weekday: "long", day: "2-digit", month: "long", year: "numeric" })} — {now.toLocaleTimeString("fr-FR")}
    </div>
  );
}

// ─── KPIs & INDICATEURS CALCULÉS EN TEMPS RÉEL (aucune valeur figée) ───
function computeKpis(state) {
  const { chantiers, hse, depenses } = state;
  const actifs = chantiers.filter(c => c.statut !== "Clôture").length;
  const budgetTotal = chantiers.reduce((a, c) => a + c.budget, 0);
  const avgAvancement = chantiers.length ? Math.round(chantiers.reduce((a, c) => a + c.avancement, 0) / chantiers.length) : 0;
  const incidentsOuverts = hse.filter(h => h.type === "Incident" && h.statut !== "Résolu" && h.statut !== "Complété").length;
  return [
    { label: "Chantiers Actifs", value: String(actifs), delta: `${chantiers.length} au total`, icon: "🏗️", color: COLORS.lightBlue },
    { label: "Budget Global", value: budgetTotal >= 1000 ? `${(budgetTotal / 1000).toFixed(2)} Mds` : `${budgetTotal} M`, delta: "FCFA", icon: "💰", color: COLORS.amber },
    { label: "Taux d'Avancement", value: `${avgAvancement}%`, delta: `${chantiers.filter(c => c.statut === "En cours").length} en cours`, icon: "📈", color: COLORS.green },
    { label: "Incidents HSE", value: String(incidentsOuverts), delta: `${hse.length} au total`, icon: "⚠️", color: COLORS.red },
  ];
}

// ─── MAIN APP ─────────────────────────────────────────────────────────
const NAV = [
  { id: "dashboard", icon: "⊞", label: "Dashboard" },
  { id: "chantiers", icon: "🏗️", label: "Chantiers" },
  { id: "dqe", icon: "📐", label: "DQE" },
  { id: "planning", icon: "📅", label: "Planning" },
  { id: "equipes", icon: "👷", label: "Équipes" },
  { id: "logistique", icon: "🚜", label: "Logistique" },
  { id: "stocks", icon: "📦", label: "Stocks" },
  { id: "entrepot", icon: "🏭", label: "Entrepôt Central" },
  { id: "fournisseurs", icon: "🏬", label: "Fournisseurs" },
  { id: "depenses", icon: "💸", label: "Dépenses" },
  { id: "facturation", icon: "🧾", label: "Facturation" },
  { id: "documents", icon: "📁", label: "Documents" },
  { id: "hse", icon: "🦺", label: "Qualité & HSE" },
  { id: "rapports", icon: "📊", label: "Rapports" },
  { id: "notifications", icon: "🔔", label: "Notifications" },
  { id: "alertes-seuils", icon: "🚨", label: "Alertes & Seuils" },
  { id: "comptes", icon: "🔑", label: "Comptes utilisateurs" },
];

// ─── RÔLES & AUTORISATIONS ────────────────────────────────────────────
// Chaque rôle définit la liste des modules (pages) auxquels il a accès.
// "notifications" reste accessible à tous (cloche personnelle en haut à
// droite) même si non listé explicitement dans un rôle.
const ROLES = [
  {
    id: "dg", label: "Directeur d'Exploitation", short: "DG", avatar: "DE",
    name: "Yao Séverin", icon: "🏢",
    desc: "Vue d'ensemble stratégique de l'activité.",
    pages: ["dashboard"], password: "dg2026",
  },
  {
    id: "st", label: "Service Technique", short: "ST", avatar: "ST",
    name: "Kouadio Aimé", icon: "🏗️",
    desc: "Pilotage technique des chantiers, DQE, planning et équipes.",
    pages: ["chantiers", "dqe", "planning", "equipes", "documents", "alertes-seuils"], password: "st2026",
  },
  {
    id: "rasl", label: "Resp. Achats, Stock & Logistique", short: "RASL", avatar: "RA",
    name: "Diarra Fatoumata", icon: "🚜",
    desc: "Logistique, gestion des stocks, fournisseurs et entrepôt central.",
    pages: ["logistique", "stocks", "fournisseurs", "entrepot"], password: "rasl2026",
  },
  {
    id: "cc", label: "Chef de Chantier / Conducteur de Travaux", short: "CC", avatar: "CC",
    name: "Bamba Adama", icon: "👷‍♂️",
    desc: "Suivi terrain : planning, équipes.",
    pages: ["planning", "equipes"], password: "cc2026",
    chantierScope: true, // l'accès est limité au(x) chantier(s) attribué(s) par l'administrateur lors de son enregistrement
    chantiersAssignes: ["Gaba", "Mac Azaguié"], // attribué par l'administrateur — 2 chantiers → un sélecteur apparaîtra dans son interface
  },
  {
    id: "commis", label: "Commis", short: "CM", avatar: "CM",
    name: "Soro Moussa", icon: "🧰",
    desc: "Gestion quotidienne du stock et de la logistique du chantier.",
    pages: ["stocks", "logistique"], password: "cm2026",
    chantierScope: true, // l'accès est limité au(x) chantier(s) attribué(s) par l'administrateur lors de son enregistrement
    chantiersAssignes: ["Cité Pénitentiaire Korhogo"], // attribué par l'administrateur — 1 seul chantier → aucun sélecteur, accès direct
  },
  {
    id: "hse", label: "Responsable Qualité & HSE", short: "QHSE", avatar: "QH",
    name: "Touré Mariam", icon: "🦺",
    desc: "Suivi de la qualité, sécurité et des incidents HSE sur le(s) chantier(s).",
    pages: ["hse"], password: "hse2026",
    chantierScope: true, // l'accès est limité au(x) chantier(s) attribué(s) par l'administrateur lors de son enregistrement
    chantiersAssignes: ["Cité Pénitentiaire Korhogo", "Gaba", "Projet INJS"], // attribué par l'administrateur — plusieurs chantiers → un sélecteur apparaîtra dans son interface
  },
  {
    id: "compta", label: "Comptabilité", short: "CPT", avatar: "CT",
    name: "Konan Béatrice", icon: "🧾",
    desc: "Suivi des dépenses et de la facturation.",
    pages: ["depenses", "facturation", "stocks"], password: "cpt2026",
  },
  {
    id: "admin", label: "Administrateur (accès complet)", short: "ADM", avatar: "AD",
    name: "Admin Système", icon: "🛡️",
    desc: "Accès à l'ensemble des modules — pour supervision et démonstration.",
    pages: null, password: "admin2026", // null = accès total
  },
];

function roleCanAccess(role, pageId) {
  if (!role) return false;
  if (pageId === "notifications") return true; // cloche personnelle, toujours accessible
  if (role.pages === null) return true; // admin
  return role.pages.includes(pageId);
}

function UnifiedLoginScreen({ onLoginSuccess }) {
  const { state } = useAppData();
  const [identifiant, setIdentifiant] = useState("");
  const [password, setPassword] = useState("");
  const [showPwd, setShowPwd] = useState(false);
  const [error, setError] = useState("");
  const [loading, setLoading] = useState(false);
  const inputRef = useRef(null);

  useEffect(() => { inputRef.current?.focus(); }, []);

  // Authentification unique : l'utilisateur saisit uniquement son identifiant
  // et son mot de passe. Le profil (et donc l'espace de travail, les modules
  // accessibles et le/les chantier(s) attribué(s)) est déterminé automatiquement
  // à partir du compte créé par l'administrateur — aucun choix de profil n'est
  // demandé à l'utilisateur.
  const handleSubmit = (e) => {
    e?.preventDefault?.();
    if (!identifiant.trim() || !password.trim()) {
      setError("Veuillez saisir votre identifiant et votre mot de passe.");
      return;
    }
    setLoading(true);
    setError("");
    setTimeout(() => {
      setLoading(false);
      const comptes = state.comptes || [];
      const compte = comptes.find(c => c.identifiant.toLowerCase() === identifiant.trim().toLowerCase());
      if (!compte) {
        setError("Identifiant ou mot de passe incorrect.");
        return;
      }
      if (!compte.actif) {
        setError("Ce compte a été désactivé. Contactez votre administrateur.");
        return;
      }
      if (compte.motDePasse !== password) {
        setError("Identifiant ou mot de passe incorrect.");
        return;
      }
      onLoginSuccess(compte);
    }, 400);
  };

  return (
    <div style={{
      minHeight: "100vh", background: `linear-gradient(160deg, ${COLORS.navy} 0%, #16324F 55%, #0F2D4A 100%)`,
      display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center",
      padding: "40px 20px", fontFamily: "'Inter', -apple-system, sans-serif"
    }}>
      <div style={{ display: "flex", justifyContent: "center", marginBottom: 32 }}>
        <SigicLogo height={92} variant="light" showTagline />
      </div>

      <div style={{
        background: "rgba(255,255,255,0.06)", border: "1px solid rgba(255,255,255,0.12)",
        borderRadius: 16, padding: "28px 26px", width: "100%", maxWidth: 380, backdropFilter: "blur(4px)"
      }}>
        <div style={{ fontSize: 15, fontWeight: 800, color: "#fff", marginBottom: 20 }}>Connexion</div>

        <label style={{ fontSize: 11, fontWeight: 700, color: "rgba(255,255,255,0.75)", textTransform: "uppercase", letterSpacing: 0.5, marginBottom: 6, display: "block" }}>
          Identifiant
        </label>
        <div style={{ marginBottom: 14 }}>
          <input
            ref={inputRef}
            type="text"
            value={identifiant}
            onChange={e => { setIdentifiant(e.target.value); setError(""); }}
            onKeyDown={e => { if (e.key === "Enter") handleSubmit(); }}
            placeholder="Ex : votre identifiant"
            autoCapitalize="none"
            style={{
              width: "100%", boxSizing: "border-box", padding: "11px 12px", borderRadius: 8,
              border: `1px solid ${error ? COLORS.red : "rgba(255,255,255,0.2)"}`, background: "rgba(255,255,255,0.08)",
              color: "#fff", fontSize: 13, outline: "none"
            }}
          />
        </div>

        <label style={{ fontSize: 11, fontWeight: 700, color: "rgba(255,255,255,0.75)", textTransform: "uppercase", letterSpacing: 0.5, marginBottom: 6, display: "block" }}>
          Mot de passe
        </label>
        <div style={{ position: "relative", marginBottom: error ? 8 : 20 }}>
          <input
            type={showPwd ? "text" : "password"}
            value={password}
            onChange={e => { setPassword(e.target.value); setError(""); }}
            onKeyDown={e => { if (e.key === "Enter") handleSubmit(); }}
            placeholder="••••••••"
            style={{
              width: "100%", boxSizing: "border-box", padding: "11px 40px 11px 12px", borderRadius: 8,
              border: `1px solid ${error ? COLORS.red : "rgba(255,255,255,0.2)"}`, background: "rgba(255,255,255,0.08)",
              color: "#fff", fontSize: 13, outline: "none"
            }}
          />
          <button type="button" onClick={() => setShowPwd(s => !s)} style={{
            position: "absolute", right: 8, top: "50%", transform: "translateY(-50%)",
            background: "none", border: "none", cursor: "pointer", fontSize: 14, color: "rgba(255,255,255,0.6)"
          }}>{showPwd ? "🙈" : "👁️"}</button>
        </div>

        {error && (
          <div style={{ fontSize: 11.5, color: "#FCA5A5", marginBottom: 16, display: "flex", alignItems: "center", gap: 6 }}>
            ⚠️ {error}
          </div>
        )}

        <button type="button" onClick={handleSubmit} disabled={loading} style={{
          width: "100%", padding: "12px", background: COLORS.amber, border: "none", borderRadius: 8,
          color: "#fff", fontWeight: 700, fontSize: 13, cursor: loading ? "default" : "pointer", opacity: loading ? 0.7 : 1,
        }}>
          {loading ? "Vérification..." : "Se connecter →"}
        </button>
      </div>
    </div>
  );
}


function ChantierSelectScreen({ role, chantiers, onSelect, onBack }) {
  const [search, setSearch] = useState("");
  const filtres = chantiers.filter(c =>
    !search.trim() || c.nom.toLowerCase().includes(search.toLowerCase()) || c.lieu.toLowerCase().includes(search.toLowerCase())
  );

  return (
    <div style={{
      minHeight: "100vh", background: `linear-gradient(160deg, ${COLORS.navy} 0%, #16324F 55%, #0F2D4A 100%)`,
      display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center",
      padding: "40px 20px", fontFamily: "'Inter', -apple-system, sans-serif"
    }}>
      <div style={{ display: "flex", justifyContent: "center", marginBottom: 14 }}>
        <SigicLogo height={54} variant="light" />
      </div>

      <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 6 }}>
        <div style={{ width: 30, height: 30, borderRadius: "50%", background: COLORS.amber, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 15, flexShrink: 0 }}>{role.icon}</div>
        <div style={{ color: "#fff", fontSize: 13, fontWeight: 700 }}>{role.name} · {role.label}</div>
      </div>
      <div style={{ color: "rgba(255,255,255,0.7)", fontSize: 13, marginBottom: 26, textAlign: "center", maxWidth: 420 }}>
        {chantiers.length === 0
          ? "Aucun chantier ne vous a été attribué pour l'instant. Contactez votre administrateur."
          : "Choisissez le chantier sur lequel vous souhaitez travailler. Votre espace de travail sera limité à ce chantier."}
      </div>

      {chantiers.length > 4 && (
        <div style={{ width: "100%", maxWidth: 640, marginBottom: 14 }}>
          <input
            value={search}
            onChange={e => setSearch(e.target.value)}
            placeholder="🔍 Rechercher parmi vos chantiers attribués (nom, lieu)…"
            style={{
              width: "100%", boxSizing: "border-box", padding: "11px 14px", borderRadius: 10,
              border: "1px solid rgba(255,255,255,0.2)", background: "rgba(255,255,255,0.08)",
              color: "#fff", fontSize: 13, outline: "none"
            }}
          />
        </div>
      )}

      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(260px, 1fr))", gap: 14, maxWidth: 640, width: "100%", maxHeight: "48vh", overflowY: "auto", paddingRight: 2 }}>
        {filtres.length === 0 && chantiers.length > 0 && (
          <div style={{ color: "rgba(255,255,255,0.55)", fontSize: 13, gridColumn: "1 / -1", textAlign: "center", padding: "20px 0" }}>Aucun de vos chantiers attribués ne correspond à votre recherche.</div>
        )}
        {filtres.map(c => (
          <div key={c.id} onClick={() => onSelect(c)}
            style={{
              background: "rgba(255,255,255,0.06)", border: "1px solid rgba(255,255,255,0.12)",
              borderRadius: 14, padding: "16px 16px", cursor: "pointer", transition: "all 0.15s",
              backdropFilter: "blur(4px)"
            }}
            onMouseEnter={ev => { ev.currentTarget.style.background = "rgba(245,166,35,0.14)"; ev.currentTarget.style.borderColor = COLORS.amber; }}
            onMouseLeave={ev => { ev.currentTarget.style.background = "rgba(255,255,255,0.06)"; ev.currentTarget.style.borderColor = "rgba(255,255,255,0.12)"; }}>
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 6 }}>
              <div style={{ fontSize: 14, fontWeight: 800, color: "#fff" }}>{c.nom}</div>
              <span style={{ fontSize: 9.5, fontWeight: 700, color: c.statut === "En cours" ? COLORS.green : COLORS.amber, background: "rgba(255,255,255,0.1)", borderRadius: 99, padding: "2px 8px" }}>{c.statut}</span>
            </div>
            <div style={{ fontSize: 11.5, color: "rgba(255,255,255,0.65)", marginBottom: 10 }}>📍 {c.lieu} · Chef : {c.chef}</div>
            <div style={{ background: "rgba(255,255,255,0.1)", borderRadius: 99, height: 5, overflow: "hidden", marginBottom: 6 }}>
              <div style={{ width: `${c.avancement}%`, height: "100%", background: COLORS.amber }} />
            </div>
            <div style={{ fontSize: 10.5, color: "rgba(255,255,255,0.5)" }}>{c.avancement}% d'avancement</div>
          </div>
        ))}
      </div>

      <button type="button" onClick={onBack} style={{
        marginTop: 22, padding: "10px 18px", background: "none", border: "none",
        color: "rgba(255,255,255,0.6)", fontSize: 12, cursor: "pointer"
      }}>
        ← Changer de profil
      </button>
    </div>
  );
}

function AccessDenied({ role, pageId, onBack }) {
  const item = NAV.find(n => n.id === pageId);
  return (
    <div style={{ padding: "24px 28px", display: "flex", alignItems: "center", justifyContent: "center", minHeight: "70vh" }}>
      <div style={{ textAlign: "center", maxWidth: 420 }}>
        <div style={{ fontSize: 44, marginBottom: 12 }}>🔒</div>
        <h2 style={{ margin: "0 0 8px", fontSize: 18, fontWeight: 800, color: COLORS.navy }}>Accès non autorisé</h2>
        <p style={{ fontSize: 13, color: "#64748B", marginBottom: 20 }}>
          Votre profil « {role?.label} » n'a pas accès au module « {item?.label || pageId} ».
        </p>
        <button onClick={onBack} style={{ padding: "10px 20px", background: COLORS.amber, border: "none", borderRadius: 8, color: "#fff", fontWeight: 700, fontSize: 13, cursor: "pointer" }}>← Retour à mon espace</button>
      </div>
    </div>
  );
}

// ─── GESTION DES COMPTES UTILISATEURS (réservé à l'Administrateur) ───────
// L'administrateur crée ici un compte par utilisateur : identifiant, mot de
// passe, profil (rôle) et, pour les profils terrain (chantierScope), le ou les
// chantiers attribués. C'est ce compte — et non un choix laissé à l'utilisateur —
// qui détermine automatiquement l'espace de travail affiché après connexion.
function ComptesPage() {
  const { addNotification } = useAppData();
  const [comptes, setComptes] = useEntity('comptes');
  const [chantiers] = useEntity('chantiers');
  const [showForm, setShowForm] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [confirmDeleteId, setConfirmDeleteId] = useState(null);
  const [search, setSearch] = useState("");
  const [formError, setFormError] = useState("");

  const emptyForm = { nom: "", identifiant: "", motDePasse: "", roleId: ROLES[0].id, chantiersAssignes: [] };
  const [form, setForm] = useState(emptyForm);

  const roleById = (id) => ROLES.find(r => r.id === id);
  const chantierScopeSelected = roleById(form.roleId)?.chantierScope;

  const filtres = comptes.filter(c => {
    const q = search.toLowerCase();
    const role = roleById(c.roleId);
    return !q || c.nom.toLowerCase().includes(q) || c.identifiant.toLowerCase().includes(q) || (role?.label || "").toLowerCase().includes(q);
  });

  const openCreate = () => {
    setForm(emptyForm);
    setEditingId(null);
    setFormError("");
    setShowForm(true);
  };

  const openEdit = (compte) => {
    setForm({
      nom: compte.nom, identifiant: compte.identifiant, motDePasse: "",
      roleId: compte.roleId, chantiersAssignes: compte.chantiersAssignes || [],
    });
    setEditingId(compte.id);
    setFormError("");
    setShowForm(true);
  };

  const toggleChantier = (nom) => {
    setForm(f => ({
      ...f,
      chantiersAssignes: f.chantiersAssignes.includes(nom)
        ? f.chantiersAssignes.filter(c => c !== nom)
        : [...f.chantiersAssignes, nom],
    }));
  };

  const handleSave = () => {
    if (!form.nom.trim() || !form.identifiant.trim()) {
      setFormError("Le nom et l'identifiant sont obligatoires.");
      return;
    }
    if (!editingId && !form.motDePasse.trim()) {
      setFormError("Un mot de passe est requis pour un nouveau compte.");
      return;
    }
    const doublon = comptes.find(c =>
      c.identifiant.toLowerCase() === form.identifiant.trim().toLowerCase() && c.id !== editingId
    );
    if (doublon) {
      setFormError("Cet identifiant est déjà utilisé par un autre compte.");
      return;
    }

    if (editingId) {
      setComptes(cs => cs.map(c => c.id === editingId ? {
        ...c,
        nom: form.nom.trim(),
        identifiant: form.identifiant.trim(),
        motDePasse: form.motDePasse.trim() ? form.motDePasse.trim() : c.motDePasse,
        roleId: form.roleId,
        chantiersAssignes: roleById(form.roleId)?.chantierScope ? form.chantiersAssignes : [],
      } : c));
      addNotification(`Compte "${form.nom}" mis à jour.`, "success");
    } else {
      const nouveau = {
        id: `cpt-${Date.now()}`,
        nom: form.nom.trim(),
        identifiant: form.identifiant.trim(),
        motDePasse: form.motDePasse.trim(),
        roleId: form.roleId,
        actif: true,
        chantiersAssignes: roleById(form.roleId)?.chantierScope ? form.chantiersAssignes : [],
        dateCreation: new Date().toLocaleDateString("fr-FR"),
      };
      setComptes(cs => [...cs, nouveau]);
      addNotification(`Nouveau compte créé pour ${form.nom} (${roleById(form.roleId)?.label}).`, "success");
    }
    setShowForm(false);
  };

  const toggleActif = (compte) => {
    setComptes(cs => cs.map(c => c.id === compte.id ? { ...c, actif: !c.actif } : c));
    addNotification(`Compte "${compte.nom}" ${compte.actif ? "désactivé" : "réactivé"}.`, compte.actif ? "alerte" : "success");
  };

  const handleDelete = (compte) => {
    setComptes(cs => cs.filter(c => c.id !== compte.id));
    addNotification(`Compte "${compte.nom}" supprimé.`, "info");
    setConfirmDeleteId(null);
  };

  const modalStyle = { position: "fixed", inset: 0, background: "rgba(15,45,74,0.55)", zIndex: 1000, display: "flex", alignItems: "center", justifyContent: "center", backdropFilter: "blur(3px)" };
  const boxStyle = { background: "#fff", borderRadius: 14, padding: 28, width: 460, boxShadow: "0 24px 80px rgba(0,0,0,0.2)", maxHeight: "90vh", overflowY: "auto" };
  const inpStyle = { width: "100%", padding: "9px 12px", border: "1px solid #E2E8F0", borderRadius: 8, fontSize: 13, outline: "none", boxSizing: "border-box" };
  const labelStyle = { fontSize: 12, fontWeight: 600, color: "#475569", display: "block", marginBottom: 4 };

  return (
    <div style={{ padding: "24px 28px" }}>
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 20, flexWrap: "wrap", gap: 12 }}>
        <div>
          <div style={{ fontSize: 20, fontWeight: 800, color: COLORS.navy }}>🔑 Comptes utilisateurs</div>
          <div style={{ fontSize: 12.5, color: "#64748B", marginTop: 2 }}>
            Créez un compte par utilisateur, attribuez-lui un profil et, si besoin, un ou plusieurs chantiers. Il se connectera avec cet identifiant et sera automatiquement dirigé vers son espace de travail.
          </div>
        </div>
        <button onClick={openCreate} style={{ background: COLORS.amber, color: "#fff", border: "none", borderRadius: 10, padding: "11px 18px", fontWeight: 700, fontSize: 13, cursor: "pointer", whiteSpace: "nowrap" }}>
          + Nouveau compte
        </button>
      </div>

      <input
        value={search}
        onChange={e => setSearch(e.target.value)}
        placeholder="🔍 Rechercher un compte (nom, identifiant, profil)…"
        style={{ ...inpStyle, maxWidth: 360, marginBottom: 16 }}
      />

      <div style={{ background: "#fff", borderRadius: 12, boxShadow: "0 2px 12px rgba(0,0,0,0.06)", overflow: "hidden" }}>
        <div style={{ display: "grid", gridTemplateColumns: "1.4fr 1fr 1.4fr 1.6fr 0.8fr 1.6fr", gap: 8, padding: "12px 18px", background: "#F8FAFC", fontSize: 10.5, fontWeight: 700, color: "#94A3B8", textTransform: "uppercase", letterSpacing: 0.4 }}>
          <div>Nom</div><div>Identifiant</div><div>Profil</div><div>Chantier(s) attribué(s)</div><div>Statut</div><div style={{ textAlign: "right" }}>Actions</div>
        </div>
        {filtres.length === 0 && (
          <div style={{ padding: "28px 18px", textAlign: "center", color: "#94A3B8", fontSize: 13 }}>Aucun compte ne correspond à votre recherche.</div>
        )}
        {filtres.map((c, i) => {
          const role = roleById(c.roleId);
          return (
            <div key={c.id} style={{ display: "grid", gridTemplateColumns: "1.4fr 1fr 1.4fr 1.6fr 0.8fr 1.6fr", gap: 8, padding: "13px 18px", alignItems: "center", borderTop: i === 0 ? "none" : "1px solid #F1F5F9", fontSize: 12.5 }}>
              <div style={{ fontWeight: 700, color: COLORS.navy }}>{c.nom}</div>
              <div style={{ color: "#475569", fontFamily: "monospace" }}>{c.identifiant}</div>
              <div style={{ color: "#334155" }}>{role ? `${role.icon} ${role.label}` : "—"}</div>
              <div style={{ color: "#64748B", fontSize: 11.5 }}>
                {role?.chantierScope ? ((c.chantiersAssignes || []).length ? c.chantiersAssignes.join(", ") : "Aucun chantier attribué") : "Tous modules (hors scope chantier)"}
              </div>
              <div><Badge label={c.actif ? "Actif" : "Inactif"} color={c.actif ? COLORS.green : "#94A3B8"} /></div>
              <div style={{ display: "flex", gap: 6, justifyContent: "flex-end", flexWrap: "wrap" }}>
                {confirmDeleteId === c.id ? (
                  <>
                    <span style={{ fontSize: 11, color: COLORS.red, alignSelf: "center" }}>Confirmer ?</span>
                    <button onClick={() => handleDelete(c)} style={{ background: COLORS.red, color: "#fff", border: "none", borderRadius: 6, padding: "6px 10px", fontSize: 11, fontWeight: 700, cursor: "pointer" }}>Oui</button>
                    <button onClick={() => setConfirmDeleteId(null)} style={{ background: "#F1F5F9", color: "#475569", border: "none", borderRadius: 6, padding: "6px 10px", fontSize: 11, fontWeight: 700, cursor: "pointer" }}>Non</button>
                  </>
                ) : (
                  <>
                    <button onClick={() => openEdit(c)} style={{ background: "#F1F5F9", color: COLORS.lightBlue, border: "none", borderRadius: 6, padding: "6px 10px", fontSize: 11, fontWeight: 700, cursor: "pointer" }}>Modifier</button>
                    <button onClick={() => toggleActif(c)} style={{ background: "#F1F5F9", color: c.actif ? COLORS.red : COLORS.green, border: "none", borderRadius: 6, padding: "6px 10px", fontSize: 11, fontWeight: 700, cursor: "pointer" }}>
                      {c.actif ? "Désactiver" : "Réactiver"}
                    </button>
                    <button onClick={() => setConfirmDeleteId(c.id)} style={{ background: "#F1F5F9", color: "#94A3B8", border: "none", borderRadius: 6, padding: "6px 10px", fontSize: 11, fontWeight: 700, cursor: "pointer" }}>Supprimer</button>
                  </>
                )}
              </div>
            </div>
          );
        })}
      </div>

      {showForm && (
        <div style={modalStyle} onClick={e => e.target === e.currentTarget && setShowForm(false)}>
          <div style={boxStyle}>
            <div style={{ fontSize: 16, fontWeight: 800, color: COLORS.navy, marginBottom: 4 }}>
              {editingId ? "✏️ Modifier le compte" : "🔑 Nouveau compte utilisateur"}
            </div>
            <div style={{ fontSize: 12, color: "#94A3B8", marginBottom: 18 }}>
              Le profil sélectionné détermine les modules accessibles à cet utilisateur.
            </div>

            <div style={{ marginBottom: 12 }}>
              <label style={labelStyle}>Nom complet *</label>
              <input value={form.nom} onChange={e => setForm(f => ({ ...f, nom: e.target.value }))} placeholder="Ex : Konan Béatrice" style={inpStyle} />
            </div>

            <div style={{ marginBottom: 12 }}>
              <label style={labelStyle}>Identifiant de connexion *</label>
              <input value={form.identifiant} onChange={e => setForm(f => ({ ...f, identifiant: e.target.value }))} placeholder="Ex : kbeatrice" style={inpStyle} autoCapitalize="none" />
            </div>

            <div style={{ marginBottom: 12 }}>
              <label style={labelStyle}>{editingId ? "Nouveau mot de passe (laisser vide pour ne pas changer)" : "Mot de passe *"}</label>
              <input type="text" value={form.motDePasse} onChange={e => setForm(f => ({ ...f, motDePasse: e.target.value }))} placeholder="••••••••" style={inpStyle} />
            </div>

            <div style={{ marginBottom: 12 }}>
              <label style={labelStyle}>Profil *</label>
              <select value={form.roleId} onChange={e => setForm(f => ({ ...f, roleId: e.target.value }))} style={inpStyle}>
                {ROLES.map(r => <option key={r.id} value={r.id}>{r.icon} {r.label}</option>)}
              </select>
            </div>

            {chantierScopeSelected && (
              <div style={{ marginBottom: 12 }}>
                <label style={labelStyle}>Chantier(s) attribué(s)</label>
                <div style={{ fontSize: 11, color: "#94A3B8", marginBottom: 8 }}>
                  1 chantier coché → accès direct. 2 chantiers ou plus → un sélecteur apparaîtra pour l'utilisateur.
                </div>
                <div style={{ display: "flex", flexDirection: "column", gap: 6, maxHeight: 180, overflowY: "auto", border: "1px solid #E2E8F0", borderRadius: 8, padding: 10 }}>
                  {(chantiers || []).map(ch => (
                    <label key={ch.id} style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 12.5, color: "#334155", cursor: "pointer" }}>
                      <input type="checkbox" checked={form.chantiersAssignes.includes(ch.nom)} onChange={() => toggleChantier(ch.nom)} />
                      {ch.nom}
                    </label>
                  ))}
                </div>
              </div>
            )}

            {formError && (
              <div style={{ fontSize: 11.5, color: COLORS.red, marginBottom: 12, display: "flex", alignItems: "center", gap: 6 }}>⚠️ {formError}</div>
            )}

            <div style={{ display: "flex", gap: 10, marginTop: 18 }}>
              <button onClick={() => setShowForm(false)} style={{ flex: 1, padding: "11px", background: "#F1F5F9", border: "none", borderRadius: 8, color: "#475569", fontWeight: 700, fontSize: 13, cursor: "pointer" }}>Annuler</button>
              <button onClick={handleSave} style={{ flex: 1, padding: "11px", background: COLORS.amber, border: "none", borderRadius: 8, color: "#fff", fontWeight: 700, fontSize: 13, cursor: "pointer" }}>
                {editingId ? "Enregistrer" : "Créer le compte"}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

function AppShell({ role, onLogout, chantierActif, onChangeChantier }) {
  const { state } = useAppData();
  const [showModal, setShowModal] = useState(false);
  const openModal = () => setShowModal(true);
  const closeModal = () => setShowModal(false);
  const defaultPage = (role.pages && role.pages[0]) || "dashboard";
  const [page, setPage] = useState(defaultPage);
  const [pageParams, setPageParams] = useState(null);
  const navigateTo = (id, params = null) => { setPage(id); setPageParams(params); };
  const [sidebarOpen, setSidebarOpen] = useState(true);

  const alertesCount = state.notifications.filter(n => n.type === "alerte").length;
  const navItems = NAV
    .filter(item => roleCanAccess(role, item.id))
    .map(item => item.id === "notifications" ? { ...item, badge: alertesCount > 0 ? String(alertesCount) : null } : item);

  const pageMap = {
    dashboard: <Dashboard onNavigate={navigateTo} onNewChantier={openModal} />,
    chantiers: <ChantiersPage onNavigate={navigateTo} onNewChantier={openModal} />,
    dqe: <DQEPage />,
    planning: <PlanningPage />,
    equipes: <EquipesPage params={page === "equipes" ? pageParams : null} />,
    logistique: <LogistiquePage />,
    stocks: <StocksPage params={page === "stocks" ? pageParams : null} />,
    entrepot: <EntrepotPage />,
    fournisseurs: <FournisseursPage />,
    depenses: <DepensesPage />,
    facturation: <FacturationPage />,
    documents: <DocumentsPage />,
    hse: <HSEPage />,
    rapports: <RapportsPage />,
    notifications: <NotificationsPage />,
    "alertes-seuils": <AlertesSeuilsPage />,
    comptes: <ComptesPage />,
  };

  const autorise = roleCanAccess(role, page);

  return (
    <div style={{ display: "flex", height: "100vh", background: COLORS.bg, fontFamily: "'Inter', -apple-system, sans-serif", overflow: "hidden" }}>
      {/* Sidebar */}
      <div style={{
        width: sidebarOpen ? 220 : 56, minWidth: sidebarOpen ? 220 : 56,
        background: COLORS.darkSurface, display: "flex", flexDirection: "column",
        transition: "width 0.25s ease, min-width 0.25s ease", overflow: "hidden"
      }}>
        {/* Logo */}
        <div style={{ padding: "18px 16px 12px", borderBottom: "1px solid rgba(255,255,255,0.06)" }}>
          <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
            {sidebarOpen ? (
              <SigicLogo height={34} variant="light" />
            ) : (
              <div style={{ width: 32, height: 32, background: COLORS.amber, borderRadius: 8, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 13, fontWeight: 900, color: COLORS.navy, flexShrink: 0 }}>BTP</div>
            )}
          </div>
        </div>

        {/* Nav */}
        <nav style={{ flex: 1, padding: "10px 8px", overflowY: "auto" }}>
          {navItems.map((item) => (
            sidebarOpen ? (
              <SidebarItem key={item.id} icon={item.icon} label={item.label}
                active={page === item.id} onClick={() => navigateTo(item.id)} badge={item.badge} />
            ) : (
              <div key={item.id} onClick={() => navigateTo(item.id)} title={item.label} style={{
                display: "flex", alignItems: "center", justifyContent: "center",
                padding: "10px 0", cursor: "pointer", fontSize: 18,
                color: page === item.id ? COLORS.amber : "#94A3B8", position: "relative"
              }}>
                {item.icon}
                {item.badge && <span style={{ position: "absolute", top: 6, right: 6, background: COLORS.red, color: "#fff", borderRadius: 99, fontSize: 8, width: 14, height: 14, display: "flex", alignItems: "center", justifyContent: "center", fontWeight: 700 }}>{item.badge}</span>}
              </div>
            )
          ))}
        </nav>

        {/* Chantier actif (profils terrain) */}
        {chantierActif && sidebarOpen && (
          <div style={{ padding: "0 10px 10px" }}>
            <div style={{ background: "rgba(245,166,35,0.12)", border: `1px solid rgba(245,166,35,0.35)`, borderRadius: 8, padding: "8px 10px" }}>
              <div style={{ color: COLORS.amber, fontSize: 9, fontWeight: 700, letterSpacing: 0.5, marginBottom: 2 }}>🏗️ CHANTIER ACTIF</div>
              <div style={{ color: "#fff", fontSize: 12, fontWeight: 700, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", marginBottom: onChangeChantier ? 6 : 0 }}>{chantierActif.nom}</div>
              {onChangeChantier && (
                <button onClick={onChangeChantier} style={{ background: "none", border: "none", padding: 0, color: "rgba(255,255,255,0.6)", fontSize: 10, cursor: "pointer", textDecoration: "underline" }}>
                  Changer de chantier
                </button>
              )}
            </div>
          </div>
        )}

        {/* User + toggle */}
        <div style={{ padding: "12px 10px", borderTop: "1px solid rgba(255,255,255,0.06)" }}>
          <div style={{ display: "flex", alignItems: "center", gap: 8, padding: "8px", borderRadius: 8, background: "rgba(255,255,255,0.05)" }}>
            <div style={{ width: 30, height: 30, borderRadius: "50%", background: COLORS.amber, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 11, fontWeight: 800, color: COLORS.navy, flexShrink: 0 }}>
              {state.user.avatar}
            </div>
            {sidebarOpen && (
              <div style={{ flex: 1, overflow: "hidden" }}>
                <div style={{ color: "#fff", fontSize: 12, fontWeight: 600, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{state.user.name}</div>
                <div style={{ color: "#94A3B8", fontSize: 10, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{state.user.role}</div>
              </div>
            )}
            {sidebarOpen && onLogout && (
              <button onClick={onLogout} title="Changer de profil" style={{ background: "none", border: "none", color: "#94A3B8", cursor: "pointer", fontSize: 13, flexShrink: 0 }}>⏻</button>
            )}
            <button onClick={() => setSidebarOpen(!sidebarOpen)} style={{ background: "none", border: "none", color: "#94A3B8", cursor: "pointer", fontSize: 14, flexShrink: 0 }}>
              {sidebarOpen ? "◀" : "▶"}
            </button>
          </div>
        </div>
      </div>

      {/* Main content */}
      <div style={{ flex: 1, overflow: "auto" }}>
        {/* Top bar */}
        <div style={{ background: "#fff", borderBottom: "1px solid #E2E8F0", padding: "12px 24px", display: "flex", justifyContent: "space-between", alignItems: "center", position: "sticky", top: 0, zIndex: 10 }}>
          <div style={{ fontSize: 13, color: "#64748B", display: "flex", flexDirection: "column", gap: 2 }}>
            <div>
              <span style={{ color: COLORS.amber, fontWeight: 700 }}>SIGIC BTP</span>
              <span style={{ margin: "0 6px" }}>›</span>
              <span style={{ fontWeight: 600, color: COLORS.navy, textTransform: "capitalize" }}>{NAV.find(n => n.id === page)?.label || page}</span>
              {chantierActif && (
                <>
                  <span style={{ margin: "0 6px" }}>›</span>
                  <span style={{ fontWeight: 600, color: COLORS.amber }}>🏗️ {chantierActif.nom}</span>
                </>
              )}
            </div>
            <LiveClock />
          </div>
          <div style={{ display: "flex", gap: 10, alignItems: "center" }}>
            <button onClick={() => navigateTo("notifications")} style={{ background: "#F1F5F9", border: "none", borderRadius: 8, padding: "8px 12px", cursor: "pointer", fontSize: 13, position: "relative" }}>
              🔔
              {alertesCount > 0 && <span style={{ position: "absolute", top: 4, right: 4, width: 8, height: 8, background: COLORS.red, borderRadius: "50%", border: "2px solid #fff" }} />}
            </button>
            <div style={{ width: 34, height: 34, borderRadius: "50%", background: COLORS.navy, display: "flex", alignItems: "center", justifyContent: "center", color: "#fff", fontSize: 12, fontWeight: 700, cursor: "pointer" }}
              title={onLogout ? "Changer de profil" : undefined} onClick={onLogout}>{state.user.avatar}</div>
          </div>
        </div>

        {/* Page content */}
        {autorise ? (pageMap[page] || <Dashboard onNavigate={navigateTo} onNewChantier={openModal} />) : <AccessDenied role={role} pageId={page} onBack={() => navigateTo(defaultPage)} />}
      </div>

      {/* Modal */}
      {showModal && <NouveauChantierModal onClose={closeModal} onSave={() => { closeModal(); navigateTo("chantiers"); }} />}
    </div>
  );
}

export default function App() {
  return (
    <AppDataProvider>
      <AuthGate />
    </AppDataProvider>
  );
}

function AuthGate() {
  const { state } = useAppData();
  const [user, setUser] = useEntity('user');
  // Rôle authentifié = définition ROLES fusionnée avec les attributions propres
  // au compte connecté (nom, chantiers assignés). Tant qu'il vaut null, aucune
  // session n'est ouverte.
  const [activeRole, setActiveRole] = useState(null);
  const [chantierActif, setChantierActif] = useState(null); // chantier choisi par un profil terrain (CC / Commis)

  // Le(s) chantier(s) d'un profil terrain (Chef de chantier / Conducteur de travaux,
  // Commis, Responsable HSE) ne sont jamais choisis librement par l'utilisateur : ils
  // sont attribués par l'administrateur au moment de la création du compte
  // (compte.chantiersAssignes).
  // - 1 seul chantier attribué → accès direct, sans écran de sélection.
  // - 2 chantiers ou plus attribués → un sélecteur de chantier apparaît dans son interface,
  //   restreint uniquement aux chantiers qui lui ont été attribués.
  const getChantiersAttribues = (role) =>
    (state.chantiers || []).filter(c => (role.chantiersAssignes || []).includes(c.nom));

  // Authentification unique : une seule page de connexion pour tous les profils.
  // L'administrateur crée les comptes et attribue le profil (et, le cas échéant,
  // le(s) chantier(s)) ; l'utilisateur se connecte avec son identifiant et son mot
  // de passe et est automatiquement aiguillé vers la plateforme qui lui est destinée.
  const handleLoginSuccess = (compte) => {
    const roleDef = ROLES.find(r => r.id === compte.roleId);
    if (!roleDef) return;
    const role = {
      ...roleDef,
      compteId: compte.id,
      name: compte.nom || roleDef.name,
      chantiersAssignes: roleDef.chantierScope ? (compte.chantiersAssignes || []) : undefined,
    };
    const attribues = role.chantierScope ? getChantiersAttribues(role) : [];
    const chantierUnique = attribues.length === 1 ? attribues[0] : null;

    setUser({ name: role.name, role: role.label, roleId: role.id, avatar: role.avatar, chantierActif: chantierUnique ? chantierUnique.nom : null });
    setActiveRole(role);
    if (chantierUnique) setChantierActif(chantierUnique); // attribution automatique, aucun choix à faire
  };

  const handleSelectChantier = (chantier) => {
    setChantierActif(chantier);
    setUser(u => ({ ...u, chantierActif: chantier.nom }));
  };

  const handleChangeChantier = () => {
    setChantierActif(null);
    setUser(u => ({ ...u, chantierActif: null }));
  };

  const handleLogout = () => {
    setActiveRole(null);
    setChantierActif(null);
  };

  if (!activeRole) return <UnifiedLoginScreen onLoginSuccess={handleLoginSuccess} />;

  const role = activeRole;
  const chantiersAttribues = role.chantierScope ? getChantiersAttribues(role) : [];

  // N'apparaît que si l'administrateur a attribué 2 chantiers ou plus à ce compte.
  if (role.chantierScope && !chantierActif) {
    return (
      <ChantierSelectScreen
        role={role}
        chantiers={chantiersAttribues}
        onSelect={handleSelectChantier}
        onBack={handleLogout}
      />
    );
  }

  return (
    <AppShell
      role={role}
      chantierActif={chantierActif}
      onLogout={handleLogout}
      onChangeChantier={role.chantierScope && chantiersAttribues.length > 1 ? handleChangeChantier : null}
    />
  );
}
