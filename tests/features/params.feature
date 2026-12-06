# language: fr
Fonctionnalité: Paramètres écrits dans le classeur
  Les statuts, les transitions et les champs ne sont jamais du code : ils sont lus dans params/*.md,
  écrits dans les feuilles du classeur, et le VBA les lit.

  Scénario: Les fichiers de paramètres décrivent deux workflows complets
    Soit les fichiers de paramètres du dépôt
    Quand je les charge
    Alors la feuille "Workflows" a 20 lignes
    Et la feuille "Transitions" a 26 lignes

  Scénario: Une catégorie inconnue est refusée avec un message clair
    Soit les fichiers de paramètres du dépôt
    Quand je remplace "| Prêt | Wait |" par "| Prêt | Attente |" dans "workflows.md"
    Et je les charge
    Alors le chargement est refusé avec "Category 'Attente'"

  Scénario: Le token d'API ne peut pas être gardé dans le dépôt
    Soit les fichiers de paramètres du dépôt
    Quand je remplace "| ApiToken |  |" par "| ApiToken | abc123 |" dans "config.md"
    Et je les charge
    Alors le chargement est refusé avec "ApiToken must stay empty"

  Scénario: Les paramètres de connexion, de proxy et de filtre sont dans la feuille Config
    Soit les fichiers de paramètres du dépôt
    Quand je les charge
    Alors la feuille "Config" a 31 lignes

  Scénario: La feuille Config dit quels paramètres sont obligatoires
    Soit les fichiers de paramètres du dépôt
    Quand je les charge
    Alors les paramètres obligatoires de la feuille Config sont "BaseUrl, Email, ApiToken, Filter, FlowLoadMode, PredictabilityMode, FeatureTypes, BlocksLinkType, FillRateThreshold"

  Scénario: Une valeur de Mandatory autre que True ou False est refusée
    Soit les fichiers de paramètres du dépôt
    Quand je remplace "| Filter |  | project in (ABC, DEF) AND updated >= -90d | True |" par "| Filter |  | project in (ABC, DEF) AND updated >= -90d | Maybe |" dans "config.md"
    Et je les charge
    Alors le chargement est refusé avec "Config_from_user: Mandatory of Filter must be True or False, got 'Maybe'"

  Scénario: La feuille Config donne un exemple de chaque valeur, à côté de la valeur
    Soit les fichiers de paramètres du dépôt
    Quand je les charge
    Alors les colonnes de la feuille Config sont "Parameter, Value, Example, Mandatory, Description"
    Et chaque paramètre de la feuille Config a un exemple

  Scénario: Un paramètre sans exemple est refusé
    Soit les fichiers de paramètres du dépôt
    Quand je remplace "| Filter |  | project in (ABC, DEF) AND updated >= -90d |" par "| Filter |  |  |" dans "config.md"
    Et je les charge
    Alors le chargement est refusé avec "Config_from_user: give Filter an example"

  Scénario: Un paramètre obligatoire qui n'est pas une valeur du client a une valeur dans le dépôt
    Soit les fichiers de paramètres du dépôt
    Quand je remplace "| BlocksLinkType | Blocks |" par "| BlocksLinkType |  |" dans "config.md"
    Et je les charge
    Alors le chargement est refusé avec "Config_from_user: BlocksLinkType is mandatory: give it a value"

  # AL, 2026-12-06: le Filter seul dit ce qui est lu; un ticket d'un type de FeatureTypes est une Feature de l'ART, tout autre ticket est
  # de l'équipe de son projet.
  Scénario: Il n'y a pas de feuille Projects, le Filter est le JQL et il est obligatoire
    Soit les fichiers de paramètres du dépôt
    Quand je les charge
    Alors il n'y a pas de feuille "Projects"
    Et le paramètre "Filter" est obligatoire et vide dans le dépôt

  @excel
  Plan du scénario: Le classeur contient les paramètres du dépôt
    Soit le classeur construit avec les paramètres du dépôt
    Alors la feuille Excel "<feuille>" reproduit le fichier "<fichier>"

    Exemples:
      | feuille      | fichier          |
      | Config       | config.md        |
      | Iterations      | iterations.md       |
      | PIs          | pis.md           |
      | Workflows    | workflows.md     |
      | Transitions  | transitions.md   |

  @excel
  Plan du scénario: Le VBA lit la catégorie d'un statut dans la feuille Workflows
    Soit le classeur construit avec les paramètres du dépôt
    Quand le VBA donne la catégorie du statut "<statut>" du workflow "<workflow>"
    Alors la catégorie est "<categorie>"

    Exemples:
      | workflow | statut            | categorie    |
      | Team     | En analyse        | Active       |
      | Team     | Prêt              | Wait         |
      | Team     | Terminé           | Done         |
      | Team     | Annulé            | Removed      |
      | Team     | Dépriorisé        | Backlog      |
      | Feature  | En test / recette | Active       |
      | Team     | En test / recette | Unclassified |
      | Team     | Statut inconnu    | Unclassified |

  @excel
  Plan du scénario: Le VBA applique les transitions de la feuille Transitions
    Soit le classeur construit avec les paramètres du dépôt
    Quand le VBA teste la transition de "<depuis>" vers "<vers>" dans le workflow "<workflow>"
    Alors la transition est <verdict>

    Exemples:
      | workflow | depuis           | vers              | verdict   |
      | Team     | Nouveau          | En analyse        | autorisée |
      | Team     | Prêt             | En analyse        | autorisée |
      | Team     | Nouveau          | Prêt              | refusée   |
      | Team     | Nouveau          | Dépriorisé        | autorisée |
      | Team     | Dépriorisé       | Annulé            | autorisée |
      | Team     | Terminé          | Nouveau           | refusée   |
      | Feature  | En test / recette | À déployer       | autorisée |
      | Feature  | En test          | À déployer        | refusée   |
