# Planificateur d’activités mensuelles

Logiciel open source simple pour importer un document Excel, CSV ou Word contenant des activités, filtrer les activités par mois, détecter ce qui est urgent, puis créer une planification détaillée avec jour planifié et responsable.

## Fonctionnalités

- Import de fichiers `.xlsx`, `.xls`, `.csv`, `.docx`
- Filtrage des activités par mois et année
- Détection automatique :
  - urgent
  - en retard
  - à faire ce mois
  - normal
- Modification directe dans l’interface :
  - jour planifié
  - responsable planifié
  - statut
  - notes
- Export Excel de la planification
- Projet open source sous licence MIT

## Format recommandé du fichier d’entrée

Le fichier doit idéalement contenir ces colonnes :

| Colonne | Description |
|---|---|
| Activité | Nom de l’activité ou tâche |
| Description | Détails de l’activité |
| Date début | Date de début si disponible |
| Date limite | Échéance ou deadline |
| Mois | Mois concerné si aucune date précise |
| Priorité | Haute, Moyenne, Basse, Urgent, etc. |
| Responsable | Personne ou équipe responsable |
| Statut | À faire, En cours, Terminé, etc. |

Le logiciel reconnaît aussi plusieurs synonymes comme `Tâche`, `Échéance`, `Deadline`, `Owner`, `Priority`, etc.

## Installation

### 1. Installer Python

Installez Python 3.10 ou plus récent.

### 2. Ouvrir le dossier du projet

```bash
cd logiciel_planification_activites
```

### 3. Installer les dépendances

```bash
pip install -r requirements.txt
```

### 4. Lancer le logiciel

```bash
streamlit run app.py
```

Le logiciel s’ouvrira dans votre navigateur.

## Utilisation

1. Importez un fichier Excel, CSV ou Word.
2. Choisissez le mois et l’année dans le menu de gauche.
3. Consultez les activités du mois.
4. Repérez les tâches urgentes ou en retard.
5. Ajoutez le jour planifié, le responsable planifié, le statut et les notes.
6. Téléchargez la planification Excel.

## Exemple de fichier

Un modèle Excel est fourni :

`modele_activites.xlsx`

Vous pouvez le remplir avec vos propres activités.

## Licence

MIT — vous pouvez utiliser, modifier et redistribuer ce logiciel librement.
