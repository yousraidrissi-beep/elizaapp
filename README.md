# Générateur de rapports de sérologie — Cabinet Vétérinaire EL KASTALI

Outil web qui transforme le reçu brut de l'automate ELISA en rapport de sérologie
au format **Word**, prêt à être signé et remis au client.

---

## Le principe en trois étapes

1. **Import.** Vous déposez le PDF produit par la machine ELISA.
2. **Vérification et saisie.** Les données sont extraites automatiquement et
   affichées dans un formulaire modifiable. Vous complétez les informations que la
   machine ne fournit pas — date, élevage, éleveur, production, effectif, lot, âge —
   et vous rédigez l'interprétation.
3. **Export.** Un clic produit le fichier `.docx`, avec en-tête, logo, tableaux,
   histogramme et pied de page. Le document reste entièrement modifiable dans Word.

---

## Ce qui est extrait automatiquement

| Donnée | Origine dans le reçu |
|---|---|
| Référence, type d'analyse, bâtiment | Identifiant composé `F1110526-AI-B4-…` |
| Nombre de sérums, moyenne des titres, %CV, écart type | Bloc statistique |
| Moyenne géométrique, minimum, maximum, technicien | Bloc statistique |
| Date d'analyse | Proposée en aide sous le champ Date |
| Tableau des puits | Contrôles et échantillons, avec O.D., S/P, titre, groupe et résultat |
| Histogramme des groupes de titres | Image découpée dans le reçu à environ 290 ppp |

L'histogramme n'est pas redessiné : il est **repéré dans le PDF par sa position
exacte, puis découpé dans un rendu haute résolution**, ce qui conserve le graphique
d'origine de l'automate.

---

## L'interprétation

Le système renseigne **uniquement l'homogénéité du lot**, à partir du coefficient
de variation :

- **CV supérieur à 50 %** → population hétérogène ;
- **CV inférieur ou égal à 50 %** → population homogène.

Le jugement sur le **niveau de la moyenne des titres** n'est jamais produit
automatiquement. Le champ correspondant reste vide et doit être rédigé par le
vétérinaire, au regard de l'âge du lot, du programme vaccinal et de la pression
d'infection attendue.

---

## Structure du dépôt

```
.
├── index.html              page unique de l'application
├── .nojekyll               fichier technique, à conserver
├── README.md
└── assets/
    ├── style.css           mise en forme
    ├── app.js              lecture du reçu, extraction, génération Word
    ├── logo.png            logo du cabinet
    └── lib/
        ├── pdf.min.js          lecture des PDF (pdf.js 3.11.174)
        ├── pdf.worker.min.js
        └── docx.umd.js         génération des .docx (docx 8.5.0)
```

Les bibliothèques sont **hébergées dans le dépôt** et non appelées depuis internet :
l'outil fonctionne donc sans connexion une fois la page chargée, et ne dépend
d'aucun service extérieur.

---

## Mise en ligne sur GitHub Pages

1. Créer un dépôt **public**.
2. Envoyer **le contenu** de ce dossier, pas le dossier lui-même.
3. Onglet **Settings → Pages** → Source : *Deploy from a branch* → Branch : `main`
   → `/ (root)` → **Save**.
4. L'adresse s'affiche au bout d'une à cinq minutes.

---

## Confidentialité

Tout le traitement se fait dans le navigateur. **Aucun fichier n'est envoyé sur
internet, aucune donnée n'est enregistrée sur un serveur.** Le reçu est lu
localement et le rapport est produit sur le poste de l'utilisateur.

---

## Limites connues

L'extraction s'appuie sur la mise en page du reçu de l'automate. Si le modèle de
rapport de la machine change, certains champs peuvent ne plus être reconnus : un
bandeau d'avertissement le signale alors, et tous les champs restent modifiables à
la main. Le tableau des puits accepte l'ajout et la suppression de lignes.
