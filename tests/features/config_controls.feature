# language: fr
Fonctionnalité: La feuille Config évite les fautes de frappe, et AsOf vide prend l'heure de Jira
  AL, 2026-11-29. Les paramètres oui/non ont une case à cocher dans leur cellule, les listes fermées une liste déroulante, AsOf une
  validation de date et trois flèches (année, jour, heure) ; les dates des feuilles Iterations et PIs sont validées aussi. AsOf vide :
  l'extraction prend l'horloge de Jira (l'en-tête Date de sa réponse à myself) et le classeur la garde pour 2. Compute the metrics.

  @excel
  Scénario: Cases à cocher, listes et dates dans les feuilles de paramètres
    Soit le classeur à livrer
    Alors ProxyWindowsAuth, IsUserProjectAdmin et OpenLogOnError sont des cases cochées
    Et FlowLoadMode et PredictabilityMode ont la liste "A, B", LogLevel la liste "Steps, Errors"
    Et AsOf et les colonnes Start et End des feuilles Iterations et PIs n'acceptent qu'une date de 2000 à 2099
    Et AsOf a trois flèches : année, jour, heure

  @excel
  Scénario: Les flèches d'AsOf changent la date d'un an, d'un jour, d'une heure
    Soit le classeur à livrer
    Quand je tape "2026-11-03 18:00" dans AsOf
    Et je clique sur la flèche "spinAsOfYear" vers le haut
    Et je clique sur la flèche "spinAsOfDay" vers le bas
    Et je clique sur la flèche "spinAsOfHour" vers le haut
    Alors AsOf vaut "2027-11-02 19:00"

  @excel
  Scénario: Load settings CSV coche ou décoche une case sans la remplacer par un texte
    Soit le classeur à livrer
    Quand je charge un CSV qui donne "No" à OpenLogOnError
    Alors OpenLogOnError est une case décochée

  @excel
  Scénario: AsOf vide : l'extraction prend l'heure de Jira, le classeur la garde et les chiffres sont ceux de la référence
    Soit un faux Jira avec 60 tickets générés dont l'horloge marque la date de référence
    Et le classeur à livrer dont la feuille Config pointe sur ce faux Jira avec FlowLoadMode "A"
    Et les itérations de 14 jours depuis le "2026-06-01" jusqu'à la date de référence dans la feuille Iterations
    Quand je vide le paramètre "AsOf" de la feuille Config
    Et j'exécute la macro Extraire et calculer du classeur
    Alors aucune cellule des feuilles de flux ne montre une erreur Excel
    Et le classeur garde la date de référence comme AsOf de l'extraction
    Et la feuille StatusIntervals reproduit les intervalles de la référence Python
    Et la table DailyLoad reproduit la référence Python en mode "A"
    Et la table Metrics reproduit la référence Python en mode "A"
    Et le journal local dit que l'AsOf vient de l'horloge de Jira
    Quand je clique sur « 2. Compute the metrics » puis sur « 3. Draw the charts »
    Alors la table Metrics reproduit la référence Python en mode "A"
