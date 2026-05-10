const {
    Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
    Header, Footer, AlignmentType, HeadingLevel, BorderStyle, WidthType,
    ShadingType, VerticalAlign, PageNumber, LevelFormat,
} = require('docx');
const fs = require('fs');

const C = {
    darkBlue:"0D2137",midBlue:"1565C0",lightBlue:"E3F0FB",
    accentTeal:"00838F",tealBg:"E0F7FA",
    green:"2E7D32",greenBg:"E8F5E9",
    orange:"E65100",orangeBg:"FFF3E0",
    red:"C62828",redBg:"FFEBEE",
    purple:"6A1B9A",purpleBg:"F3E5F5",
    gray:"546E7A",lightGray:"F4F6F8",
    white:"FFFFFF",black:"212121",
    gold:"F9A825",goldBg:"FFFDE7",
};

const noBorder={style:BorderStyle.NONE,size:0,color:"FFFFFF"};
const thinBorder={style:BorderStyle.SINGLE,size:4,color:"CFD8DC"};
const allNoBorders={top:noBorder,bottom:noBorder,left:noBorder,right:noBorder,insideH:noBorder,insideV:noBorder};
const allThin={top:thinBorder,bottom:thinBorder,left:thinBorder,right:thinBorder};

const sp=(s=120)=>new Paragraph({children:[new TextRun("")],spacing:{before:s,after:0}});

function sectionBanner(label,bg=C.midBlue){
    return new Paragraph({
        children:[new TextRun({text:label,font:"Calibri",size:26,bold:true,color:C.white})],
        shading:{fill:bg,type:ShadingType.CLEAR},
        spacing:{before:280,after:140},indent:{left:240,right:240},
    });
}
function subBanner(label){
    return new Paragraph({
        children:[new TextRun({text:label,font:"Calibri",size:22,bold:true,color:C.midBlue})],
        shading:{fill:C.lightBlue,type:ShadingType.CLEAR},
        spacing:{before:200,after:100},indent:{left:180,right:180},
    });
}
function bodyPara(text,opts={}){
    return new Paragraph({children:[new TextRun({text,font:"Calibri",size:20,color:C.black,...opts})],spacing:{before:60,after:60}});
}
function bullet(text,color=C.black){
    return new Paragraph({
        numbering:{reference:"bullets",level:0},
        children:[new TextRun({text,font:"Calibri",size:20,color})],
        spacing:{before:40,after:40},
    });
}
function complexityBadge(level){
    const map={
        "Faible":{bg:C.greenBg,color:C.green},"Faible-Moyenne":{bg:C.tealBg,color:C.accentTeal},
        "Moyenne":{bg:C.lightBlue,color:C.midBlue},"Moyenne-Haute":{bg:C.orangeBg,color:C.orange},
        "Haute":{bg:C.redBg,color:C.red},"Très Haute":{bg:C.purpleBg,color:C.purple},
    };
    const{bg,color}=map[level]||{bg:C.lightGray,color:C.gray};
    return new Table({
        width:{size:2200,type:WidthType.DXA},columnWidths:[2200],
        borders:{...allNoBorders},
        rows:[new TableRow({children:[new TableCell({
                borders:allNoBorders,shading:{fill:bg,type:ShadingType.CLEAR},
                margins:{top:60,bottom:60,left:120,right:120},
                children:[new Paragraph({children:[new TextRun({text:`Complexité : ${level}`,font:"Calibri",size:18,bold:true,color})],alignment:AlignmentType.CENTER})],
            })]})],
    });
}
function mkCell(text,width,bg,color,bold,align=AlignmentType.LEFT){
    return new TableCell({
        width:{size:width,type:WidthType.DXA},borders:allThin,
        shading:{fill:bg,type:ShadingType.CLEAR},
        margins:{top:80,bottom:80,left:120,right:120},
        children:[new Paragraph({children:[new TextRun({text,font:"Calibri",size:19,bold,color})],alignment:align})],
    });
}
function taskTable(rows){
    const hdr=new TableRow({tableHeader:true,children:[
            mkCell("Tâche",3400,C.darkBlue,C.white,true),
            mkCell("Détail",4560,C.darkBlue,C.white,true),
            mkCell("Estimation",1400,C.darkBlue,C.white,true,AlignmentType.CENTER),
        ]});
    return new Table({
        width:{size:9360,type:WidthType.DXA},columnWidths:[3400,4560,1400],
        borders:{top:thinBorder,bottom:thinBorder,left:thinBorder,right:thinBorder,insideH:thinBorder,insideV:thinBorder},
        rows:[hdr,...rows.map(([t,d,e],i)=>{
            const bg=i%2===0?C.white:C.lightGray;
            return new TableRow({children:[mkCell(t,3400,bg,C.darkBlue,true),mkCell(d,4560,bg,C.gray,false),mkCell(e,1400,bg,C.midBlue,true,AlignmentType.CENTER)]});
        })],
    });
}
function subtotal(label,val){
    return new Table({
        width:{size:9360,type:WidthType.DXA},columnWidths:[7960,1400],borders:{...allNoBorders},
        rows:[new TableRow({children:[
                new TableCell({width:{size:7960,type:WidthType.DXA},borders:allNoBorders,shading:{fill:C.tealBg,type:ShadingType.CLEAR},margins:{top:80,bottom:80,left:120,right:120},children:[new Paragraph({children:[new TextRun({text:label,font:"Calibri",size:20,bold:true,color:C.accentTeal})],alignment:AlignmentType.RIGHT})]}),
                new TableCell({width:{size:1400,type:WidthType.DXA},borders:allNoBorders,shading:{fill:C.accentTeal,type:ShadingType.CLEAR},margins:{top:80,bottom:80,left:120,right:120},children:[new Paragraph({children:[new TextRun({text:val,font:"Calibri",size:20,bold:true,color:C.white})],alignment:AlignmentType.CENTER})]}),
            ]})],
    });
}

const doc=new Document({
    numbering:{config:[{reference:"bullets",levels:[{level:0,format:LevelFormat.BULLET,text:"\u2022",alignment:AlignmentType.LEFT,style:{paragraph:{indent:{left:560,hanging:280}}}}]}]},
    sections:[{
        properties:{page:{size:{width:11906,height:16838},margin:{top:1000,right:1000,bottom:1000,left:1000}}},
        headers:{default:new Header({children:[new Table({
                    width:{size:9760,type:WidthType.DXA},columnWidths:[5760,4000],borders:{...allNoBorders},
                    rows:[new TableRow({children:[
                            new TableCell({width:{size:5760,type:WidthType.DXA},borders:allNoBorders,shading:{fill:C.darkBlue,type:ShadingType.CLEAR},margins:{top:80,bottom:80,left:200,right:120},children:[new Paragraph({children:[new TextRun({text:"ÉVALUATION TECHNIQUE — WAFA CASH CAMEROUN",font:"Calibri",size:16,bold:true,color:C.white})]})]}),
                            new TableCell({width:{size:4000,type:WidthType.DXA},borders:allNoBorders,shading:{fill:C.accentTeal,type:ShadingType.CLEAR},margins:{top:80,bottom:80,left:120,right:200},children:[new Paragraph({children:[new TextRun({text:"Outil Rapprochement Comptable — Mai 2026",font:"Calibri",size:16,italics:true,color:C.white})],alignment:AlignmentType.RIGHT})]}),
                        ]})],
                })]}),},
        footers:{default:new Footer({children:[new Paragraph({
                    children:[new TextRun({text:"Usage Interne — Sprint Planning  |  Page ",font:"Calibri",size:16,color:C.gray}),new TextRun({children:[PageNumber.CURRENT],font:"Calibri",size:16,color:C.gray}),new TextRun({text:" / ",font:"Calibri",size:16,color:C.gray}),new TextRun({children:[PageNumber.TOTAL_PAGES],font:"Calibri",size:16,color:C.gray})],
                    alignment:AlignmentType.CENTER,border:{top:{style:BorderStyle.SINGLE,size:4,color:C.accentTeal,space:1}},spacing:{before:80},
                })]})},

        children:[
            // COVER
            new Table({width:{size:9360,type:WidthType.DXA},columnWidths:[9360],borders:{...allNoBorders},rows:[new TableRow({children:[new TableCell({borders:allNoBorders,shading:{fill:C.darkBlue,type:ShadingType.CLEAR},margins:{top:640,bottom:640,left:400,right:400},children:[
                            new Paragraph({children:[new TextRun({text:"ÉVALUATION TECHNIQUE",font:"Calibri",size:48,bold:true,color:C.white})],alignment:AlignmentType.CENTER}),
                            new Paragraph({children:[new TextRun({text:"Outil de Rapprochement Comptable",font:"Calibri",size:32,color:C.gold})],alignment:AlignmentType.CENTER,spacing:{before:120}}),
                            new Paragraph({children:[new TextRun({text:"Wafa Cash Cameroun",font:"Calibri",size:26,italics:true,color:C.white})],alignment:AlignmentType.CENTER,spacing:{before:80}}),
                        ]})]})]}),
            sp(280),
            // Meta 3 colonnes
            new Table({width:{size:9360,type:WidthType.DXA},columnWidths:[3120,3120,3120],borders:{...allNoBorders},rows:[new TableRow({children:[
                        new TableCell({width:{size:3120,type:WidthType.DXA},borders:{...allNoBorders,right:{style:BorderStyle.SINGLE,size:2,color:C.midBlue}},shading:{fill:C.lightGray,type:ShadingType.CLEAR},margins:{top:160,bottom:160,left:240,right:240},children:[
                                new Paragraph({children:[new TextRun({text:"PROFIL CIBLÉ",font:"Calibri",size:16,bold:true,color:C.midBlue})],spacing:{after:60}}),
                                new Paragraph({children:[new TextRun({text:"Ingénieur Frontend Mid-Level",font:"Calibri",size:20,bold:true,color:C.black})]}),
                                new Paragraph({children:[new TextRun({text:"2–5 ans d'expérience",font:"Calibri",size:19,color:C.gray})]}),
                            ]}),
                        new TableCell({width:{size:3120,type:WidthType.DXA},borders:{...allNoBorders,right:{style:BorderStyle.SINGLE,size:2,color:C.midBlue}},shading:{fill:C.lightGray,type:ShadingType.CLEAR},margins:{top:160,bottom:160,left:240,right:240},children:[
                                new Paragraph({children:[new TextRun({text:"STACK SUPPOSÉE",font:"Calibri",size:16,bold:true,color:C.midBlue})],spacing:{after:60}}),
                                new Paragraph({children:[new TextRun({text:"React + TypeScript",font:"Calibri",size:20,bold:true,color:C.black})]}),
                                new Paragraph({children:[new TextRun({text:"Shadcn/MUI · Zustand · Axios",font:"Calibri",size:19,color:C.gray})]}),
                            ]}),
                        new TableCell({width:{size:3120,type:WidthType.DXA},borders:allNoBorders,shading:{fill:C.lightGray,type:ShadingType.CLEAR},margins:{top:160,bottom:160,left:240,right:240},children:[
                                new Paragraph({children:[new TextRun({text:"ESTIMATION TOTALE",font:"Calibri",size:16,bold:true,color:C.midBlue})],spacing:{after:60}}),
                                new Paragraph({children:[new TextRun({text:"24,25 jours (base)",font:"Calibri",size:20,bold:true,color:C.black})]}),
                                new Paragraph({children:[new TextRun({text:"~29 jours avec marge (20%)",font:"Calibri",size:19,color:C.orange})]}),
                            ]}),
                    ]})}),
            sp(160),

            // HYPOTHESES
            sectionBanner("HYPOTHÈSES DE TRAVAIL",C.accentTeal),sp(80),
            bullet("Les maquettes Stitch sont figées et validées côté design."),
            bullet("Le backend/API est développé en parallèle — l'ingénieur travaille avec des données mockées."),
            bullet("Estimations couvrent : implémentation UI, gestion d'état local, intégration API, validations de base, et tests unitaires légers."),
            bullet("Hors périmètre : architecture backend, DevOps, authentification avancée, tests E2E."),
            bullet("Journée de travail effective : 6 h productives."),

            // S1 — INFRA
            sectionBanner("1.  INFRASTRUCTURE PARTAGÉE (PRÉREQUIS)",C.darkBlue),sp(80),
            taskTable([
                ["Layout & Navigation","Sidebar avec 5 entrées, topbar (search, notifs, historique, profil), routing React Router","1,5 j"],
                ["Design System / Composants de base","Button, Badge de statut, Table générique, Modal, Pagination, Stepper, Toggle switch, Breadcrumb","2,0 j"],
                ["Couche service API","Axios instance, intercepteurs, types TypeScript partagés, mock data (MSW ou JSON)","1,0 j"],
            ]),sp(80),subtotal("Sous-total infrastructure :","4,5 j"),

            // S2
            sectionBanner("2.  ÉCRAN PAR ÉCRAN",C.darkBlue),

            sp(120),subBanner("2.1 — Tableau de bord (Vue d'ensemble)"),sp(60),complexityBadge("Moyenne"),sp(80),
            taskTable([
                ["KPI Cards","3 cartes : Total rapprochements (+12%), Erreurs en attente (+5), Statut Synchro Sage 1000","0,5 j"],
                ["Table Activité Récente","Colonnes : Date, Référence, Système, Montant XAF, Statut, Actions — badge coloré et icône œil","0,75 j"],
                ["Actions globales","Boutons « Exporter CSV » et « + Nouveau Rapprochement », barre de recherche","0,25 j"],
            ]),sp(60),subtotal("Sous-total 2.1 :","1,5 j"),

            sp(120),subBanner("2.2 — Paramétrage — Services"),sp(60),complexityBadge("Moyenne-Haute"),sp(80),
            taskTable([
                ["Liste des services","Table : Code Integra, Code Sage, Nom, Position de change, Contrevaleur, Actions (éditer/supprimer)","0,75 j"],
                ["Modale « Ajouter un service »","2 codes, nom, Compte TVA, TVA/COM, TTA, Commission (%), Commission Trans (%), Position de change, Contrevaleur — validation (*)","1,0 j"],
                ["Modale édition / suppression","Réutilisation de la modale, confirmation suppression","0,25 j"],
            ]),sp(60),subtotal("Sous-total 2.2 :","2,0 j"),

            sp(120),subBanner("2.3 — Paramétrage — Agences"),sp(60),complexityBadge("Faible-Moyenne"),sp(80),
            taskTable([
                ["Table agences","Colonnes : Code Agence, Compte Agence, Statut (ACTIF/INACTIF), Date de création, Actions","0,5 j"],
                ["Recherche + Filtre","Barre de recherche locale, bouton Filtrer","0,25 j"],
                ["Boutons d'action","Import Excel, + Ajouter une agence, éditer/supprimer inline","0,25 j"],
            ]),sp(60),subtotal("Sous-total 2.3 :","1,0 j"),

            sp(120),subBanner("2.4 — Paramétrage — Structure colonnes Integra"),sp(60),complexityBadge("Moyenne"),sp(80),
            taskTable([
                ["Table de structure","Colonnes masquées + Type de données (badge Date/Texte/Numérique) + Toggle « Utilisée dans les formules »","0,75 j"],
                ["Actions inline","Éditer/supprimer par ligne, bouton « Ajouter une colonne »","0,25 j"],
                ["Bouton « Enregistrer » + warning","Bandeau d'avertissement jaune sur modification post-chargement","0,5 j"],
            ]),sp(60),subtotal("Sous-total 2.4 :","1,5 j"),

            sp(120),subBanner("2.5 — Paramétrage — Règles comptables (WU Emission)"),sp(60),complexityBadge("Haute"),sp(80),
            taskTable([
                ["Panneau gauche (liste services)","Liste des services avec badge ACTIF/INACTIF, sélection active","0,5 j"],
                ["Table de règles","Colonnes : #, Compte comptable, Type, Libellé, Débit (formule), Crédit (formule) — badges violets pour formules","0,75 j"],
                ["Onglets WU Emission / Annulation / Distribution","Navigation par tabs, contenu dynamique par tab","0,25 j"],
                ["Bouton « + Ajouter une règle »","Formulaire inline ou modale d'ajout de règle","0,5 j"],
            ]),sp(60),subtotal("Sous-total 2.5 :","2,0 j"),

            sp(120),subBanner("2.6 — Module M1 — Étape 1 : Chargement du fichier Integra"),sp(60),complexityBadge("Haute"),sp(80),
            taskTable([
                ["Stepper 6 étapes","État actif/validé/désactivé : Chargement → Traitement → Résultat → Interface → Rapprochement → Simulation","0,5 j"],
                ["Sélection période","Dropdowns Exercice et Période (ex. Avril — P04)","0,25 j"],
                ["Zone Drag & Drop (.csv/.xlsx)","Aperçu du fichier chargé (nom, nb lignes, colonnes), bouton suppression","0,75 j"],
                ["Table vérification de structure","Statut (✅/⚠️), Colonne Attendue, Colonne Détectée, Type — warning si mapping approximatif","0,5 j"],
            ]),sp(60),subtotal("Sous-total 2.6 :","2,0 j"),

            sp(120),subBanner("2.7 — Module M1 — Étape 2 : Traitement en cours"),sp(60),complexityBadge("Haute"),sp(80),
            taskTable([
                ["KPI mini-cards","Services identifiés, Agences groupées, Erreurs — mise à jour dynamique","0,5 j"],
                ["Barre de progression","Progress bar avec % et nb lignes traitées/restantes — polling API ou WebSocket","0,5 j"],
                ["Terminal de log live","Fenêtre scrollable avec logs colorés (vert=OK, rouge=erreur, orange=avertissement) — auto-scroll","0,5 j"],
            ]),sp(60),subtotal("Sous-total 2.7 :","1,5 j"),

            sp(120),subBanner("2.8 — Module M1 — Étape 3 : Résultat (Écritures comptables)"),sp(60),complexityBadge("Moyenne"),sp(80),
            taskTable([
                ["KPI résultat","Lignes d'écriture, Lignes en erreur (rouge), Total Débit XAF","0,25 j"],
                ["Table des écritures","Colonnes : Agence, Compte comptable, Libellé, Débit, Crédit, Statut (Générée/Erreur)","0,5 j"],
                ["Filtres et export","Filtre par agence/statut, bouton Exporter, pagination","0,25 j"],
            ]),sp(60),subtotal("Sous-total 2.8 :","1,0 j"),

            sp(120),subBanner("2.9 — Module M1 — Étape 4 : Chargement Fichier Interface Sage 1000"),sp(60),complexityBadge("Moyenne"),sp(80),
            taskTable([
                ["Panneau récapitulatif","Fichier Integra, Période, nb pièces comptables générées","0,25 j"],
                ["Zone de dépôt fichier (.csv)","Drop zone avec validation période (alerte orange si écart de période)","0,5 j"],
                ["Bouton « Lancer le rapprochement »","Action déclencheur avec navigation vers étape 5","0,25 j"],
            ]),sp(60),subtotal("Sous-total 2.9 :","1,0 j"),

            sp(120),subBanner("2.10 — Module M2 — Rapprochement Integra-Integra"),sp(60),complexityBadge("Haute"),sp(80),
            taskTable([
                ["KPI bar","Lignes comparées, Écarts identifiés, Déjà rapprochés, Période active","0,25 j"],
                ["Onglets de filtrage","Tous / Avec écarts / Déjà rapprochés / Sans écarts","0,25 j"],
                ["Table avec checkboxes","☑, Service, Agence, Nature écart, Valeur Integra, Valeur Back-office, Delta coloré (+/-), Statut","1,0 j"],
                ["Barre de validation","Compteur « N lignes sélectionnées », bouton « Valider les écarts sélectionnés »","0,25 j"],
                ["Stepper contextualisé","Période → Rapprochement → Validation → Historique","0,25 j"],
            ]),sp(60),subtotal("Sous-total 2.10 :","2,0 j"),

            sp(120),subBanner("2.11 — Module M2 — Historique des Régularisations"),sp(60),complexityBadge("Très Haute"),sp(80),
            taskTable([
                ["Filtres","Exercice, Période, Statut, Plage de dates (date picker range)","0,5 j"],
                ["KPI globaux","Volume total, Écarts traités, Succès Sage, Incidents — couleurs sémantiques","0,5 j"],
                ["Table principale avec expand","Date, Exercice, Période, Fichier, Lignes, Écarts, Statut (Comptabilisé / Erreur partielle) — expansible","0,75 j"],
                ["Sous-table des écarts","Date, Service, Agence, Nature, Delta XAF, Statut Sage — expandable par ligne parent","0,5 j"],
                ["Notes de réconciliation + rapport","Encart notes + widget téléchargement rapport de performance M2","0,25 j"],
                ["Bouton Export .xlsx","Export de l'historique filtré","0,25 j"],
            ]),sp(60),subtotal("Sous-total 2.11 :","2,75 j"),

            sp(120),subBanner("2.12 — Centre de Rapports"),sp(60),complexityBadge("Moyenne"),sp(80),
            taskTable([
                ["Filtres","Type de rapport, Exercice, Période, Date de génération + bouton Rechercher","0,5 j"],
                ["Grille de cartes rapports","Icône, titre, tags M1/M2, période, date génération, pages/lignes, boutons Aperçu + Télécharger (PDF/XLSX)","0,75 j"],
                ["Pagination","Navigation multi-pages (12 pages affichées)","0,25 j"],
            ]),sp(60),subtotal("Sous-total 2.12 :","1,5 j"),

            // S3 — RECAP TABLE
            sectionBanner("3.  RÉCAPITULATIF GLOBAL",C.darkBlue),sp(100),
            (()=>{
                const d=[
                    ["Infrastructure partagée","4,5 j",false],["Tableau de bord","1,5 j",false],
                    ["Paramétrage — Services","2,0 j",false],["Paramétrage — Agences","1,0 j",false],
                    ["Paramétrage — Structure colonnes","1,5 j",false],["Paramétrage — Règles comptables","2,0 j",false],
                    ["Module M1 — Chargement Integra","2,0 j",false],["Module M1 — Traitement","1,5 j",false],
                    ["Module M1 — Résultat","1,0 j",false],["Module M1 — Interface Sage","1,0 j",false],
                    ["Module M2 — Rapprochement","2,0 j",false],["Module M2 — Historique Régularisations","2,75 j",false],
                    ["Centre de Rapports","1,5 j",false],["TOTAL (base)","24,25 j",true],
                ];
                const hdr=new TableRow({tableHeader:true,children:[
                        new TableCell({width:{size:7960,type:WidthType.DXA},borders:allThin,shading:{fill:C.darkBlue,type:ShadingType.CLEAR},margins:{top:80,bottom:80,left:140,right:140},children:[new Paragraph({children:[new TextRun({text:"Catégorie",font:"Calibri",size:20,bold:true,color:C.white})]})] }),
                        new TableCell({width:{size:1400,type:WidthType.DXA},borders:allThin,shading:{fill:C.darkBlue,type:ShadingType.CLEAR},margins:{top:80,bottom:80,left:140,right:140},children:[new Paragraph({children:[new TextRun({text:"Jours",font:"Calibri",size:20,bold:true,color:C.white})],alignment:AlignmentType.CENTER})]}),
                    ]});
                const rows=d.map(([cat,j,tot],i)=>{
                    const bg=tot?C.accentTeal:i%2===0?C.white:C.lightGray;
                    const tc=tot?C.white:C.black; const jc=tot?C.white:C.midBlue;
                    return new TableRow({children:[
                            new TableCell({width:{size:7960,type:WidthType.DXA},borders:allThin,shading:{fill:bg,type:ShadingType.CLEAR},margins:{top:80,bottom:80,left:140,right:140},children:[new Paragraph({children:[new TextRun({text:cat,font:"Calibri",size:20,bold:tot,color:tc})]})] }),
                            new TableCell({width:{size:1400,type:WidthType.DXA},borders:allThin,shading:{fill:bg,type:ShadingType.CLEAR},margins:{top:80,bottom:80,left:140,right:140},children:[new Paragraph({children:[new TextRun({text:j,font:"Calibri",size:20,bold:tot,color:jc})],alignment:AlignmentType.CENTER})]}),
                        ]});
                });
                return new Table({width:{size:9360,type:WidthType.DXA},columnWidths:[7960,1400],rows:[hdr,...rows]});
            })(),
            sp(120),
            new Table({width:{size:9360,type:WidthType.DXA},columnWidths:[7960,1400],borders:{...allNoBorders},rows:[new TableRow({children:[
                        new TableCell({width:{size:7960,type:WidthType.DXA},borders:allNoBorders,shading:{fill:C.goldBg,type:ShadingType.CLEAR},margins:{top:100,bottom:100,left:180,right:120},children:[new Paragraph({children:[new TextRun({text:"Total avec marge recommandée (20%) :",font:"Calibri",size:22,bold:true,color:C.orange})],alignment:AlignmentType.RIGHT})]}),
                        new TableCell({width:{size:1400,type:WidthType.DXA},borders:allNoBorders,shading:{fill:C.gold,type:ShadingType.CLEAR},margins:{top:100,bottom:100,left:120,right:120},children:[new Paragraph({children:[new TextRun({text:"~29 j",font:"Calibri",size:22,bold:true,color:C.white})],alignment:AlignmentType.CENTER})]}),
                    ]})}),

            // S4 — RISQUES
            sectionBanner("4.  MARGE ET RISQUES",C.darkBlue),sp(100),
            (()=>{
                const risks=[
                    ["Intégration API réelle (vs mock) — délais de contrat","+2 à 3 j",C.orangeBg,C.orange],
                    ["Gestion des cas limites (erreurs réseau, fichiers malformés)","+1 j",C.orangeBg,C.orange],
                    ["Responsive / adaptation mobile (si requis)","+2 j",C.redBg,C.red],
                    ["Revues de code et allers-retours design","+1 à 2 j",C.orangeBg,C.orange],
                    ["Mise en place de tests unitaires (coverage ~60%)","+2 j",C.orangeBg,C.orange],
                ];
                const hdr=new TableRow({tableHeader:true,children:[
                        new TableCell({width:{size:7960,type:WidthType.DXA},borders:allThin,shading:{fill:C.darkBlue,type:ShadingType.CLEAR},margins:{top:80,bottom:80,left:140,right:140},children:[new Paragraph({children:[new TextRun({text:"Facteur de risque",font:"Calibri",size:20,bold:true,color:C.white})]})]}),
                        new TableCell({width:{size:1400,type:WidthType.DXA},borders:allThin,shading:{fill:C.darkBlue,type:ShadingType.CLEAR},margins:{top:80,bottom:80,left:140,right:140},children:[new Paragraph({children:[new TextRun({text:"Impact",font:"Calibri",size:20,bold:true,color:C.white})],alignment:AlignmentType.CENTER})]}),
                    ]});
                const rows=risks.map(([r,imp,bg,color],i)=>new TableRow({children:[
                        new TableCell({width:{size:7960,type:WidthType.DXA},borders:allThin,shading:{fill:i%2===0?C.white:C.lightGray,type:ShadingType.CLEAR},margins:{top:80,bottom:80,left:140,right:140},children:[new Paragraph({children:[new TextRun({text:r,font:"Calibri",size:19,color:C.black})]})]}),
                        new TableCell({width:{size:1400,type:WidthType.DXA},borders:allThin,shading:{fill:bg,type:ShadingType.CLEAR},margins:{top:80,bottom:80,left:140,right:140},children:[new Paragraph({children:[new TextRun({text:imp,font:"Calibri",size:19,bold:true,color})],alignment:AlignmentType.CENTER})]}),
                    ]}));
                return new Table({width:{size:9360,type:WidthType.DXA},columnWidths:[7960,1400],rows:[hdr,...rows]});
            })(),

            // S5 — CRITERES
            sectionBanner("5.  CRITÈRES D'ÉVALUATION MID-LEVEL",C.darkBlue),sp(100),
            bodyPara("Un ingénieur mid-level validé devrait être capable de :",{bold:true,color:C.darkBlue}),sp(60),
            bullet("Livrer l'infrastructure et les écrans simples (Dashboard, Agences, Rapports) sans assistance."),
            bullet("Implémenter la logique de stepper M1 et le terminal de log avec orientations techniques légères."),
            bullet("Structurer correctement l'état global (Zustand/Redux) pour les flux M1 et M2 sans sur-engineering."),
            bullet("Identifier proactivement les cas d'erreur UI (lignes rouges, badges d'erreur, warnings) dès la lecture des maquettes."),
            bullet("Poser des questions pertinentes sur les formules comptables (ex. Montant × (-1), Frais × 0,1925) avant d'implémenter."),
            sp(120),
            new Paragraph({children:[new TextRun({text:"Points de vigilance spécifiques à ce projet :",font:"Calibri",size:20,bold:true,color:C.red})],spacing:{before:80,after:80}}),
            ...[
                ["⚠","Logique de mapping de colonnes (Étape 1 M1)","Non-triviale — mérite une revue dédiée avant implémentation.",C.orangeBg,C.orange],
                ["⚠","Terminal de log live (M1 — Étape 2)","Nécessite une décision d'architecture (polling vs WebSocket) à valider avec le tech lead.",C.orangeBg,C.orange],
                ["🔴","Composant d'historique avec expand (Module M2)","Le plus complexe de l'application — à anticiper dans le sprint planning.",C.redBg,C.red],
            ].flatMap(([icon,title,detail,bg,color])=>[
                new Table({width:{size:9360,type:WidthType.DXA},columnWidths:[480,8880],borders:{...allNoBorders},rows:[new TableRow({children:[
                            new TableCell({width:{size:480,type:WidthType.DXA},borders:allNoBorders,shading:{fill:bg,type:ShadingType.CLEAR},margins:{top:100,bottom:100,left:100,right:80},verticalAlign:VerticalAlign.TOP,children:[new Paragraph({children:[new TextRun({text:icon,font:"Calibri",size:22,bold:true,color})],alignment:AlignmentType.CENTER})]}),
                            new TableCell({width:{size:8880,type:WidthType.DXA},borders:allNoBorders,shading:{fill:bg,type:ShadingType.CLEAR},margins:{top:100,bottom:100,left:140,right:140},children:[
                                    new Paragraph({children:[new TextRun({text:title,font:"Calibri",size:20,bold:true,color})],spacing:{after:40}}),
                                    new Paragraph({children:[new TextRun({text:detail,font:"Calibri",size:19,color:C.black,italics:true})]}),
                                ]}),
                        ]})]}),
                sp(80),
            ]),

            sp(160),
            new Paragraph({
                children:[new TextRun({text:"Document généré pour usage interne — évaluation sprint planning.",font:"Calibri",size:18,italics:true,color:C.gray})],
                alignment:AlignmentType.CENTER,
                border:{top:{style:BorderStyle.SINGLE,size:4,color:C.accentTeal,space:1}},
                spacing:{before:80},
            }),
        ],
    }],
});

Packer.toBuffer(doc).then(buf=>{
    fs.writeFileSync("/mnt/user-data/outputs/Evaluation_Technique_WafaCash.docx",buf);
    console.log("Done.");
});


class Job{

}