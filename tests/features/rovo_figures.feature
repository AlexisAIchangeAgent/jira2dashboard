# language: fr
Fonctionnalité: Le bouton « Figures for Rovo » écrit tous les tableaux des graphiques dans un seul fichier texte
  Le code du classeur faisait un fichier d'environ 505 000 caractères, trop gros pour Rovo (AL, 2026-11-29) : le bouton écrit figures.txt
  dans le dossier rovo-debug à côté du classeur, avec chaque table dont les graphiques sont tirés et les tables qui recomptent chaque
  métrique, pour que Rovo explique un chiffre. Le fichier attendu est rovo_figures.file_text, calculé en Python depuis les valeurs des mêmes
  tables lues dans le classeur. Il remplace le bouton VBA code for Rovo.

  @excel
  Scénario: Le bouton écrit chaque table des graphiques et des contrôles, sans rien de la connexion
    Soit le faux Jira du scénario art-metrics
    Et le classeur à livrer rempli pour ce scénario
    Et un ancien fichier vba-code.txt et une réponse de Rovo enregistrée dans le dossier rovo-debug
    Quand j'extrais et calcule
    Et je clique sur le bouton Figures for Rovo
    Alors le fichier figures.txt du dossier rovo-debug reproduit chaque table du classeur, caractère par caractère
    Et le fichier tient en moins de 100000 caractères
    Et l'ancien fichier vba-code.txt est effacé et la réponse de Rovo est gardée
    Et l'état du tableau de bord donne le fichier, ses tables, ses lignes et le dossier
    Et le journal local décrit le run du bouton "Figures for Rovo", sans aucun chemin
