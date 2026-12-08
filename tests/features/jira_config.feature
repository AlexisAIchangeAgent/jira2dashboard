# language: fr
Fonctionnalité: « 1. Extract from Jira » prend dans Jira ce que la feuille Config ne dit pas
  AL, 2026-12-07 : plus de bouton « Propose values from Jira » ni « Read the Jira configuration ». L'extraction lit Jira en
  lecture seule et remplit les identifiants de champs vides de Config et BlocksLinkType, en jaune avec la note « To confirm ».
  Deux champs qui conviennent : aucune valeur, la note les nomme (T_ConfigProposals, test_config_from_jira). Une valeur saisie
  ne change jamais. Elle lit aussi les workflows des projets des tickets (JiraIssueTypes, JiraWorkflows, JiraTransitions) et
  les écrit avec les feuilles brutes : une extraction annulée ne change rien. Rien ne sort du poste.
  Les types de tickets ont un rôle dans la feuille IssueTypes (Feature, Team ou Sub-task : une liste à choisir), qui remplace
  FeatureTypes et SubTaskTypes de Config. L'extraction y ajoute les types de Jira qui manquent, avec un rôle proposé en jaune :
  Sub-task pour un sous-type de Jira, Feature au plus haut niveau de la hiérarchie, Team sinon (test_config_from_jira). Un rôle
  déjà là n'est jamais changé.
  Jira n'a pas d'objet PI avec des dates : l'extraction ajoute à la feuille PIs les PIs que les Features portent ou ont portés et
  qui lui manquent (casse ignorée), sans dates, en jaune avec une note ; la personne tape Start et End. Une ligne déjà là ne
  change jamais ; le PI d'un ticket qui n'est pas une Feature n'est jamais ajouté (test_config_from_jira).

  @excel
  Scénario: L'extraction remplit les identifiants de champs vides et BlocksLinkType, en jaune, et écrit les workflows de Jira
    Soit un faux Jira avec 120 tickets générés avec les projets des paramètres
    Et le classeur à livrer dont la feuille Config pointe sur ce faux Jira avec FlowLoadMode "A"
    Et la feuille Config n'a pas BlocksLinkType ni d'identifiant de champ, sauf celui du champ Team saisi à la main
    Quand je clique sur le bouton « 1. Extract from Jira » sans attendre la fin
    Et j'attends la fin de l'extraction du bouton
    Alors l'état du tableau de bord dit combien de cellules de Config viennent de Jira
    Et les identifiants de champs vides sont ceux du faux Jira, en jaune avec la note à confirmer
    Et l'identifiant saisi à la main n'a pas changé
    Et BlocksLinkType vaut Blocks, en jaune avec la note à confirmer
    Et la feuille JiraIssueTypes donne le workflow de chaque type de ticket de chaque projet des tickets du Filter
    Et la feuille JiraWorkflows redonne les statuts de la feuille Workflows, avec une catégorie proposée et les statuts libres
    Et la feuille JiraTransitions redonne les passages de la feuille Transitions
    Et les feuilles JiraWorkflows et JiraTransitions disent quels projets utilisent chaque workflow
    Et le journal local dit combien de champs Jira a donnés et de cellules de Config il a remplies, sans jeton, adresse ni réponse de Jira
    Et la feuille IssueTypes garde ses rôles et ajoute les autres types des tickets, avec un rôle proposé, en jaune avec la note à confirmer
    Et la feuille PIs reçoit les PIs des Features, sans dates, en jaune avec la note, dans l'ordre naturel des noms

  @excel
  Scénario: Un PI déjà tapé dans la feuille PIs n'est pas touché, les autres PIs des Features s'ajoutent dessous
    Soit un faux Jira avec 120 tickets générés avec les projets des paramètres
    Et le classeur à livrer dont la feuille Config pointe sur ce faux Jira avec FlowLoadMode "A"
    Et la feuille PIs a le premier PI des Features, écrit en minuscules, avec ses dates
    Quand je clique sur le bouton « 1. Extract from Jira » sans attendre la fin
    Et j'attends la fin de l'extraction du bouton
    Alors la feuille PIs garde la ligne tapée sans jaune
    Et la feuille PIs reçoit les PIs des Features, sans dates, en jaune avec la note, dans l'ordre naturel des noms
    Et l'état du tableau de bord dit combien de PIs des Features sont à dater

  @excel
  Scénario: Un rôle choisi dans IssueTypes compte au calcul suivant, et une nouvelle extraction le garde
    Soit un faux Jira avec 120 tickets générés avec les projets des paramètres
    Et le classeur à livrer dont la feuille Config pointe sur ce faux Jira avec FlowLoadMode "A"
    Quand je clique sur le bouton « 1. Extract from Jira » sans attendre la fin
    Et j'attends la fin de l'extraction du bouton
    Et je donne le rôle "Team" au type "Feature" dans la feuille IssueTypes
    Et je clique sur le bouton « 2. Compute the metrics »
    Alors la table ItemFlow met chaque ticket de type Feature dans l'équipe de son projet
    Et les champs de santé disent "FeatureTypes "" matches no ticket"
    Quand je clique sur le bouton « 1. Extract from Jira » sans attendre la fin
    Et j'attends la fin de l'extraction du bouton
    Alors le type "Feature" a toujours le rôle "Team" dans la feuille IssueTypes, sans jaune

  @excel
  Scénario: Sans droit de lire les workflows, l'extraction se termine et les feuilles des workflows restent vides
    Soit un faux Jira avec 120 tickets générés avec les projets des paramètres
    Et le faux Jira refuse l'aperçu des workflows avec 401
    Et le classeur à livrer dont la feuille Config pointe sur ce faux Jira avec FlowLoadMode "A"
    Quand je clique sur le bouton « 1. Extract from Jira » sans attendre la fin
    Et j'attends la fin de l'extraction du bouton
    Alors les feuilles JiraWorkflows et JiraTransitions n'ont que leurs en-têtes
    Et le journal local dit que les workflows de Jira n'ont pas pu être lus, avec le code J2D-JIRA-030

  @excel
  Scénario: Avec IsUserProjectAdmin à False, l'extraction ne demande pas les workflows
    Soit un faux Jira avec 120 tickets générés avec les projets des paramètres
    Et le classeur à livrer dont la feuille Config pointe sur ce faux Jira avec FlowLoadMode "A"
    Et IsUserProjectAdmin vaut "False" dans la feuille Config
    Quand je clique sur le bouton « 1. Extract from Jira » sans attendre la fin
    Et j'attends la fin de l'extraction du bouton
    Alors le faux Jira n'a reçu aucun appel à l'aperçu des workflows
    Et le journal local dit que les workflows de Jira ne sont pas lus faute d'être administrateur
