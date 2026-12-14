# AgentCaPilotReadiness

Script PowerShell en lecture seule qui prépare un pilote d'accès conditionnel pour un agent Microsoft Entra. Il vérifie les paramètres de sécurité par défaut, dresse l'inventaire des stratégies d'accès conditionnel et affiche les stratégies évaluées pour une connexion de test.

Ce dépôt accompagne l'article [Accès conditionnel et agents Entra : trouver quel principal a demandé le jeton](https://trivium365.com/blog/acces-conditionnel-agents-entra-principal-jeton/) de Cédric Périon.

## À quoi sert l'outil

Un même agent de soutien technique peut obtenir un jeton de trois façons : au nom d'un employé connecté (on-behalf-of), avec sa propre identité d'agent autonome ou par un compte utilisateur d'agent. Chaque chemin relève d'une cible d'accès conditionnel distincte. Avant d'ouvrir l'assistant de stratégie, il faut donc savoir ce que contient déjà le locataire et ce qui a réellement été évalué lors d'une connexion.

L'outil répond à trois questions :

- Les paramètres de sécurité par défaut sont-ils actifs ? Microsoft les indique comme incompatibles avec les stratégies d'accès conditionnel pour les agents.
- Quelles stratégies existent, dans quel état (dont le mode Report-only) et lesquelles incluent Tous les utilisateurs ? Une affectation Tous les utilisateurs ne couvre pas automatiquement un compte utilisateur d'agent.
- Pour une connexion de test, quelles stratégies ont été évaluées et quel résultat a produit la stratégie pilote ?

L'outil ne crée, ne modifie et ne supprime rien dans le locataire. Il n'a donc pas de paramètre -Apply. Les exports CSV et HTML sont écrits sur le disque local seulement.

## Pourquoi maintenant

Dans l'assistant d'accès conditionnel, la section Agents propose deux choix séparés : les identités d'agent et les utilisateurs d'agent. Jannik Reinhard a décrit ces options dans un guide publié le 26 novembre 2026, à partir de ce qu'il a vu dans son locataire le 13 novembre. La condition Agent execution environments est en préversion et la source ne précise pas le statut de disponibilité de chaque option de ciblage des agents. Un inventaire en lecture seule permet de préparer un premier pilote sans rien changer.

## Prérequis

- PowerShell 7 recommandé.
- Microsoft Graph PowerShell SDK version 2 avec les modules suivants :
  - Microsoft.Graph.Authentication
  - Microsoft.Graph.Identity.SignIns
  - Microsoft.Graph.Reports
- Portées déléguées Microsoft Graph :
  - Policy.Read.All pour les paramètres de sécurité par défaut et les stratégies ;
  - AuditLog.Read.All seulement si vous utilisez -CorrelationId.
- Rôle : un rôle en lecture comme Lecteur de sécurité ou Lecteur général suffit généralement pour consulter ces données.
- Pour le pilote lui-même (création de la stratégie dans le portail), Microsoft indique le rôle Administrateur de l'accès conditionnel ainsi que les droits Agent 365 et accès conditionnel applicables. Agent 365 est décrit avec au minimum Entra ID P1 ou Microsoft 365 E3 ou encore avec le forfait Microsoft 365 E7. Vérifiez quelle entente couvre votre locataire. L'outil n'a pas besoin de ce rôle puisqu'il ne crée rien.

## Installation

1. Installez les modules Microsoft Graph si ce n'est pas déjà fait :

```powershell
Install-Module -Name Microsoft.Graph.Authentication, Microsoft.Graph.Identity.SignIns, Microsoft.Graph.Reports -Scope CurrentUser
```

2. Téléchargez ou clonez ce dépôt.
3. Si le fichier provient d'Internet, débloquez-le :

```powershell
Unblock-File -Path .\Get-AgentCaPilotReadiness.ps1
```

4. Consultez l'aide intégrée :

```powershell
Get-Help .\Get-AgentCaPilotReadiness.ps1 -Full
```

## Exemples d'utilisation

Inventaire de base (paramètres de sécurité par défaut et stratégies) :

```powershell
.\Get-AgentCaPilotReadiness.ps1
```

Inventaire avec export CSV et rapport HTML locaux :

```powershell
.\Get-AgentCaPilotReadiness.ps1 -ExportPath .\strategies-ac.csv -HtmlReportPath .\rapport-ac.html
```

Évaluation d'une connexion de test filtrée sur la stratégie pilote :

```powershell
.\Get-AgentCaPilotReadiness.ps1 -CorrelationId '00000000-0000-0000-0000-000000000000' -PolicyId '11111111-1111-1111-1111-111111111111'
```

Stratégies qui incluent Tous les utilisateurs :

```powershell
$resultat = .\Get-AgentCaPilotReadiness.ps1
$resultat.Policies | Where-Object { $_.TargetsAllUsers } | Format-Table -Property DisplayName, State, IsReportOnly
```

Réutilisation d'une session Microsoft Graph existante :

```powershell
Connect-MgGraph -Scopes 'Policy.Read.All' -NoWelcome
.\Get-AgentCaPilotReadiness.ps1 -SkipConnect -Verbose
```

## Objets retournés

Le script retourne un seul objet AgentCaPilot.Readiness :

| Propriété | Contenu |
| --- | --- |
| GeneratedAt | Date et heure de l'inventaire |
| SecurityDefaultsEnabled | Vrai si les paramètres de sécurité par défaut sont actifs |
| PolicyCount | Nombre de stratégies d'accès conditionnel |
| ReportOnlyPolicyCount | Nombre de stratégies en mode Report-only |
| AllUsersPolicyCount | Nombre de stratégies qui incluent Tous les utilisateurs (valeur All) |
| PilotPolicyId | Identifiant de la stratégie pilote fourni |
| PilotPolicyFound | Vrai si la stratégie pilote figure dans l'inventaire |
| CorrelationId | Identifiant de corrélation fourni |
| Policies | Objets AgentCaPilot.Policy |
| SignIns | Objets AgentCaPilot.SignIn |

Chaque objet AgentCaPilot.Policy contient DisplayName, Id, State, IsReportOnly, TargetsAllUsers, IncludeUsers, ExcludeUsers, IncludeGroups, IncludeRoles, IncludeApplications, ClientApplications (condition sérialisée en JSON), BuiltInControls et GrantOperator.

Chaque objet AgentCaPilot.SignIn contient CreatedDateTime, UserPrincipalName, AppDisplayName, ResourceDisplayName, ConditionalAccessStatus, ErrorCode, PilotPolicyEvaluated et AppliedPolicies (paires nom=résultat).

## Exemple de sortie (fictif)

La sortie ci-dessous est fictive. Elle illustre la forme des objets et ne provient d'aucun locataire réel.

```text
AVERTISSEMENT : Security defaults are enabled. Microsoft lists them as incompatible with Conditional Access policies for agents. ...
AVERTISSEMENT : 2 policy(ies) include All users. An All users assignment does not automatically cover an agent-user account: use the dedicated agent-user assignment.

GeneratedAt             : 2026-11-26 09:15:42
SecurityDefaultsEnabled : True
PolicyCount             : 3
ReportOnlyPolicyCount   : 3
AllUsersPolicyCount     : 2
PilotPolicyId           : 11111111-1111-1111-1111-111111111111
PilotPolicyFound        : True
CorrelationId           :
Policies                : {@{DisplayName=Exemple pilote file de soutien; ...}, ...}
SignIns                 : {}
```

```text
DisplayName                     State                             IsReportOnly TargetsAllUsers
-----------                     -----                             ------------ ---------------
Exemple pilote file de soutien  enabledForReportingButNotEnforced         True           False
Exemple strategie employes A    enabledForReportingButNotEnforced         True            True
Exemple strategie employes B    enabledForReportingButNotEnforced         True            True
```

## Démarche de pilote suggérée

1. Exécutez l'inventaire pour savoir si les paramètres de sécurité par défaut sont actifs. Les remplacer est un changement majeur : préparez ensemble les stratégies de remplacement, l'accès d'urgence et le plan de retour arrière puis faites approuver le changement.
2. Pour chaque exécution de l'agent, notez l'application et son environnement d'exécution, l'identifiant du principal, la ressource nommée dans la demande de jeton, la manière dont l'application obtient son jeton, le type de permissions (déléguées ou d'application) et le propriétaire des informations d'identification.
3. Créez la stratégie pilote dans le portail pour une seule identité et une seule ressource, en mode Report-only.
4. Demandez au client de s'authentifier de nouveau après chaque changement de condition puis relancez le script avec -CorrelationId et -PolicyId.
5. En mode Report-only, consignez à la fois ce que l'application a permis et ce que la stratégie aurait décidé.
6. Dressez la liste des clés de modèle, des secrets applicatifs et des informations d'identification d'utilisateur que la tâche peut aussi utiliser. Une clé d'API n'obtient pas de jeton Entra : l'accès conditionnel ne voit pas cet appel.

Ne consignez jamais de jetons porteurs (bearer tokens) dans les journaux ni dans les fichiers exportés.

## Limites connues

- Le script n'a pas été validé dans un locataire réel. Testez-le d'abord dans un locataire de test.
- La colonne ClientApplications sérialise la condition telle que le module la renvoie. Selon la version du SDK, les propriétés propres aux agents peuvent figurer dans les propriétés supplémentaires ou ne pas apparaître du tout. Relisez la stratégie pilote dans le portail.
- TargetsAllUsers repose uniquement sur la valeur All dans IncludeUsers. Les groupes et les rôles inclus sont listés sans être résolus.
- La recherche par identifiant de corrélation peut ne pas retourner certaines connexions non interactives ou de principal de service. Si rien ne revient, reprenez la recherche dans les journaux de connexion du centre d'administration Microsoft Entra.
- Le script n'analyse pas la condition Agent execution environments (préversion) ni les exigences d'appareil ou de réseau conforme.
- Les appels faits avec une clé d'API ne produisent aucune connexion Entra : ils n'apparaissent pas dans ce rapport.
- L'accès conditionnel décide si une authentification peut se poursuivre. L'autorisation au niveau des ressources (billets, fichiers, opérations) reste à vérifier dans l'application.
- Les exports locaux peuvent contenir des noms de stratégies et des noms d'utilisateur. Protégez-les et ne les versionnez pas.

## Sources

- Article : [Accès conditionnel et agents Entra : trouver quel principal a demandé le jeton](https://trivium365.com/blog/acces-conditionnel-agents-entra-principal-jeton/)
- Guide de Jannik Reinhard : [How to apply Conditional Access to a helpdesk agent in Entra](https://jannikreinhard.com/entra-agent-conditional-access-subjects/)
- Documentation Microsoft : le guide cité renvoie aux pages Microsoft sur l'authentification des agents, le ciblage des agents, les utilisateurs d'agent et la compatibilité avec les paramètres de sécurité par défaut. Leurs adresses ne figurent pas dans les données utilisées pour ce dépôt. Consultez-les à partir du guide pour confirmer le statut de disponibilité de chaque option.

## Licence

Distribué sous licence MIT. Voir le fichier LICENSE.
