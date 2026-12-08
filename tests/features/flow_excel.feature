# language: fr
Fonctionnalité: Le classeur livré extrait Jira et calcule les mêmes chiffres que la référence Python
  Chemin réel sur le classeur à livrer (sans Python) : faux Jira, macro Extraire et calculer (extraction VBA, tables
  et formules Excel construites par le VBA depuis les feuilles FlowFormulas et ChartSpec, graphiques), puis
  comparaison cellule par cellule avec le calcul de référence en Python sur les mêmes données. Les paramètres (mode,
  date de référence, PIs) sont lus dans le classeur ; chaque métrique est par PI.

  @excel
  Scénario: Mêmes résultats en mode A puis en mode B après changement du paramètre dans Config
    Soit un faux Jira avec 250 tickets générés avec les projets des paramètres
    Et le classeur à livrer dont la feuille Config pointe sur ce faux Jira avec FlowLoadMode "A"
    Et les PIs du faux Jira sont dans la feuille PIs
    Quand j'exécute la macro Extraire et calculer du classeur
    Alors aucune cellule des feuilles de flux ne montre une erreur Excel
    Et la feuille StatusIntervals reproduit les intervalles de la référence Python
    Et la table ItemFlow reproduit les calculs de la référence Python
    Et la table DailyLoad reproduit la référence Python en mode "A"
    Et la table Metrics reproduit la référence Python en mode "A"
    Et la feuille ChartData reproduit les métriques de la référence Python en mode "A", avec #N/A pour « not computable »
    Et chaque graphique a une série par équipe ou par type de travail avec les valeurs de ChartData
    Et le graphique Flow Time compte par tranche de 5 jours les Features de la référence Python, et sa note donne leur moyenne et leur médiane
    Et le graphique Flow Distribution suit l'équipe choisie dans la cellule B2
    Et le graphique Cumulative Flow suit l'équipe choisie dans la cellule B2 : Done en bas, une bande par statut en cours, Backlog en haut, comme la référence Python
    Et les graphiques sont exportés en PNG
    Et la feuille Changelog a une ligne par changement du faux Jira, sans auteur
    Et chaque recherche du faux Jira a pour JQL le Filter de la feuille Config seul, trié par clé
    Et chaque feuille du classeur porte le suffixe de sa source
    Quand je passe FlowLoadMode à "B" dans la feuille Config
    Alors la table DailyLoad reproduit la référence Python en mode "B"
    Et la table Metrics reproduit la référence Python en mode "B"
    Et la feuille ChartData reproduit les métriques de la référence Python en mode "B", avec #N/A pour « not computable »
    Et la liste des tickets en cours à la fin des PIs reproduit la référence Python en mode "B"

  @excel
  Scénario: La date d'un changelog est trouvée par sa valeur, même sous une autre clé et dans un autre format
    Soit un faux Jira avec 60 tickets générés dont les dates de changelog sont sous la clé "createdAt" au format "iso"
    Et le classeur à livrer dont la feuille Config pointe sur ce faux Jira avec FlowLoadMode "A"
    Et les PIs du faux Jira sont dans la feuille PIs
    Quand j'exécute la macro Extraire et calculer du classeur
    Alors aucune cellule des feuilles de flux ne montre une erreur Excel
    Et la feuille StatusIntervals reproduit les intervalles de la référence Python
    Et la feuille Changelog a toutes ses dates lues et chaque date de statut égale à celle du faux Jira

  @excel
  Scénario: Les contrôles de données trouvent les anomalies connues et rien d'autre
    Soit un faux Jira avec 150 tickets générés et les anomalies de données connues
    Et le classeur à livrer dont la feuille Config pointe sur ce faux Jira avec FlowLoadMode "A"
    Et les champs Jira des contrôles, la fenêtre du PI et un PI sans dates sont renseignés dans les feuilles Config et PIs
    Quand j'exécute la macro Extraire et calculer du classeur
    Alors aucune cellule des feuilles de flux ne montre une erreur Excel
    Et la table ItemFlow reproduit les calculs de la référence Python
    Et la table FillRates reproduit les taux de remplissage de la référence Python
    Et la table DataChecks et les colonnes DC de ItemFlow reproduisent les contrôles de la référence Python
    Et chaque anomalie connue est trouvée par les contrôles qui lui correspondent et seulement par eux
    Et la table PIMetrics et le graphique Feature Predictability donnent pour chaque PI les Features faites avant sa fin sur les Features planifiées
    Et le PI sans dates n'arrête pas le calcul : il est laissé de côté, DC18 ne juge pas ses Features et l'état le nomme
    Et la table PIStatusTime reproduit la référence Python sur les données générées
    Et le graphique Flow Time compte par tranche de 5 jours les Features de la référence Python, et sa note donne leur moyenne et leur médiane
    Et la table VelocityCheck reproduit la référence Python sur les données générées
    Et la table FlowTimeCheck reproduit la référence Python sur les données générées
    Et la table FlowEfficiencyCheck reproduit la référence Python sur les données générées
    Et la table FlowLoadCheck reproduit la référence Python sur les données générées
    Et la table FlowDistCheck reproduit la référence Python sur les données générées
    Et les colonnes de trace de ItemFlow reproduisent la référence Python sur les données générées
    Et les listes de la feuille MetricItems reproduisent la référence Python sur les données générées
    Et la table Reconciliation reproduit la référence Python sur les données générées
    Et compute --check sur une copie enregistrée du classeur retrouve chaque chiffre

  @excel
  Scénario: Un contrôle dont le champ Jira n'est pas configuré est « not computable » et ne signale personne
    Soit un faux Jira avec 150 tickets générés et les anomalies de données connues
    Et le classeur à livrer dont la feuille Config pointe sur ce faux Jira avec FlowLoadMode "A"
    Et les champs Jira des contrôles et la feuille PIs sont vides, et le faux Jira refuse la liste de ses champs
    Quand j'exécute la macro Extraire et calculer du classeur
    Alors aucune cellule des feuilles de flux ne montre une erreur Excel
    Et la table FillRates reproduit les taux de remplissage de la référence Python
    Et la table DataChecks et les colonnes DC de ItemFlow reproduisent les contrôles de la référence Python
    Et les contrôles qui lisent un champ non configuré ne signalent aucun ticket

  @excel
  Scénario: Un second calcul avec moins de données remplace le premier sans rien laisser
    Soit un faux Jira avec 120 tickets générés avec les projets des paramètres
    Et le classeur à livrer dont la feuille Config pointe sur ce faux Jira avec FlowLoadMode "A"
    Et les PIs du faux Jira sont dans la feuille PIs
    Et un premier calcul sur un faux Jira de 250 tickets a déjà rempli le classeur
    Quand j'exécute la macro Extraire et calculer du classeur
    Alors aucune cellule des feuilles de flux ne montre une erreur Excel
    Et les feuilles de flux ont exactement la taille des nouvelles données
    Et la feuille StatusIntervals reproduit les intervalles de la référence Python
    Et la table ItemFlow reproduit les calculs de la référence Python
    Et la table DailyLoad reproduit la référence Python en mode "A"
    Et la table Metrics reproduit la référence Python en mode "A"
    Et la feuille ChartData reproduit les métriques de la référence Python en mode "A", avec #N/A pour « not computable »
    Et chaque graphique a une série par équipe ou par type de travail avec les valeurs de ChartData
    Et le graphique Flow Distribution suit l'équipe choisie dans la cellule B2

  @excel
  Scénario: Le bouton 1 extrait par tranches : la barre avance, Excel répond entre deux tranches, puis les boutons 2 et 3 donnent des résultats complets
    Soit un faux Jira lent avec 150 tickets générés avec les projets des paramètres
    Et le classeur à livrer dont la feuille Config pointe sur ce faux Jira avec FlowLoadMode "A"
    Et les PIs du faux Jira sont dans la feuille PIs
    Quand je clique sur le bouton « 1. Extract from Jira » sans attendre la fin
    Alors la barre de progression avance sans reculer, le classeur répond entre deux tranches et l'extraction se termine
    Et la feuille Steps montre chaque étape avec son statut et son temps
    Quand je clique sur « 2. Compute the metrics » puis sur « 3. Draw the charts »
    Alors le calcul puis le dessin se terminent et les résultats sont complets
    Et le journal local décrit l'exécution étape par étape, avec ses paramètres et le temps de chaque étape, sans jeton, adresse ni réponse de Jira
    Et le journal local dit ce que Jira a envoyé et que chaque colonne écrite a le type de son étiquette
    Et aucune cellule des feuilles de flux ne montre une erreur Excel
    Et la table ItemFlow reproduit les calculs de la référence Python
    Et la table Metrics reproduit la référence Python en mode "A"
    Et l'état du tableau de bord ne signale ni ticket sans équipe, ni statut inconnu, ni cellule en erreur

  @excel
  Scénario: Une colonne qui n'a pas le type de son étiquette est signalée avec le code de son type, sans rien arrêter
    Soit un faux Jira avec 60 tickets générés avec les projets des paramètres
    Et le classeur à livrer dont la feuille Config pointe sur ce faux Jira avec FlowLoadMode "A"
    Et les PIs du faux Jira sont dans la feuille PIs
    Quand j'exécute la macro Extraire et calculer du classeur
    Et je remplace la première date de création de la feuille Issues par un nombre de millisecondes
    Et je remplace la première date de la feuille Changelog par un nombre de millisecondes
    Alors la vérification des types nomme les colonnes Issues.CreatedUtc et Changelog.CreatedUtc avec le code J2D-DATA-004 et sa cause

  @excel
  Scénario: Annuler pendant l'extraction garde les résultats du calcul précédent
    Soit un faux Jira lent avec 150 tickets générés avec les projets des paramètres
    Et le classeur à livrer dont la feuille Config pointe sur ce faux Jira avec FlowLoadMode "A"
    Et les PIs du faux Jira sont dans la feuille PIs
    Quand j'exécute la macro Extraire et calculer du classeur
    Et je clique sur le bouton « 1. Extract from Jira » sans attendre la fin
    Et j'annule dès que la barre a avancé
    Alors les résultats du premier calcul sont conservés et l'état dit « Cancelled »

  @excel
  Scénario: L'état de l'extraction dit pourquoi les graphiques sont vides quand les PIs ne couvrent pas les tickets terminés
    Soit un faux Jira avec 120 tickets générés avec les projets des paramètres
    Et le classeur à livrer dont la feuille Config pointe sur ce faux Jira avec FlowLoadMode "A"
    Et les PIs du faux Jira sont dans la feuille PIs
    Et seul le premier PI reste dans la feuille PIs
    Quand je clique sur le bouton « 1. Extract from Jira » sans attendre la fin
    Et j'attends la fin de l'extraction du bouton, puis je calcule et je dessine
    Alors l'état du tableau de bord dit combien de tickets terminés sont hors des PIs

  @excel
  Plan du Scénario: Des PIs absents ou mal saisis n'arrêtent ni l'extraction ni le calcul : les chiffres par PI sont des trous et l'état dit pourquoi
    Soit un faux Jira avec 120 tickets générés avec les projets des paramètres
    Et le classeur à livrer dont la feuille Config pointe sur ce faux Jira avec FlowLoadMode "A"
    Et la feuille PIs <contenu>
    Quand j'exécute la macro Extraire et calculer du classeur
    Alors la feuille Issues a une ligne par ticket du faux Jira
    Et aucune cellule des feuilles de flux ne montre une erreur Excel
    Et la table Metrics a une seule ligne par équipe, pour le PI « (no PI in the sheet PIs) », et chacune de ses mesures est un trou
    Et les champs de santé disent "<champ>"
    # PI#01-2026 et PI#02-2026 : les PIs des Features du faux Jira, ajoutés sans dates par l'extraction (AL, 2026-12-07)

    Exemples:
      | contenu                                                          | champ                                                                        |
      | est vide                                                         | No PI with dates in PIs_from_user                                            |
      | a la ligne "PI-1" avec Start "05/10/2026" et End "06/12/2026" en texte | PIs left out: 3 (PI-1: not a date such as 2026-10-05, PI#01-2026: no dates, PI#02-2026: no dates)                  |
      | a la ligne "PI-1" avec Start "2026-10-05" et End "" en texte     | PIs left out: 3 (PI-1: one date only, PI#01-2026: no dates, PI#02-2026: no dates)                                        |
      | a la ligne "PI-1" avec Start "2026-10-05" et End "2026-09-01" en texte | PIs left out: 3 (PI-1: End not after Start, PI#01-2026: no dates, PI#02-2026: no dates)                            |
      | a "Name" pour en-tête de sa colonne PI                           | No PI read: the first row of PIs_from_user must hold PI, Start, End          |
