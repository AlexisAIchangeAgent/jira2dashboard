# language: fr
Fonctionnalité: « 1. Extract from Jira » prend dans Jira ce que la feuille Config ne dit pas
  AL, 2026-12-07 : plus de bouton « Propose values from Jira » ni « Read the Jira configuration ». L'extraction lit Jira en
  lecture seule et remplit les identifiants de champs vides de Config et BlocksLinkType, en jaune avec la note « To confirm ».
  Deux champs qui conviennent : aucune valeur, la note les nomme (T_ConfigProposals, test_config_from_jira). Une valeur saisie
  ne change jamais. Elle lit aussi les workflows des projets des tickets (JiraIssueTypes, JiraWorkflows, JiraTransitions) et
  les écrit avec les feuilles brutes : une extraction annulée ne change rien. Rien ne sort du poste.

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
