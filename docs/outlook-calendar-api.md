# API du calendrier Outlook (création, liste, suppression)

Outils concernés : `teams_create_event`, `teams_delete_event`, `teams_list_calendar_events`.
Code : `src/api/outlook-calendar-api.ts`. Outil de capture : `scripts/capture-owa-request.mjs`.

## Principe

L'API de calendrier de Teams (`calendar-api.ts`, `teams_get_meetings`) est en lecture seule et cache les rendez-vous personnels. Les nouveaux outils passent par l'API d'**Outlook Web (OWA)**, qui n'est ni documentée ni stable :

1. Un navigateur headless ouvre `https://outlook.office.com/calendar/view/day` avec le profil persistant du MCP (`~/.teams-mcp-server/browser-profile`).
2. Le code lit l'en-tête `Authorization: Bearer …` d'un appel `…/owa/service.svc` que la page fait elle-même.
3. Il rejoue ensuite des actions OWA depuis la page (`fetch('/owa/service.svc?action=<Action>&app=Calendar')`). La requête JSON est passée dans l'en-tête `x-owa-urlpostdata` (encodée en URL), avec l'en-tête `action`.

Aucun consentement administrateur ni enregistrement d'application n'est nécessaire. Les droits sont ceux de l'utilisateur connecté.

| Outil | Action OWA | Type de requête |
|---|---|---|
| `teams_create_event` | `CreateCalendarEvent` | `CreateItemJsonRequest:#Exchange` |
| `teams_delete_event` | `DeleteItem` | `DeleteItemJsonRequest:#Exchange` |
| `teams_list_calendar_events` | `GetCalendarView` | `GetCalendarViewJsonRequest:#Exchange` |

## Symptômes d'un changement d'API

- `AUTH_REQUIRED` « Could not obtain an Outlook Web token » : aucune requête `service.svc` avec un Bearer en 45 s. Cas probables : session expirée (lancer `teams_login`), URL de l'agenda changée (`OUTLOOK_CALENDAR_URL`), ou nouveau domaine (déjà arrivé : `outlook.office.com` redirige vers `outlook.cloud.microsoft`).
- `API_ERROR` avec `ErrorInternalServerError`, `ErrorInvalidRequest` ou `OwaMethodArgumentException` : le corps de la requête n'est plus accepté (champ obligatoire ajouté, type renommé, version `RequestServerVersion` trop ancienne).
- `API_ERROR` « HTTP 400/401/403/404 » : action renommée, en-tête manquant, jeton refusé.
- Création qui retourne `NoError` mais événement absent : mauvais dossier ou mauvais fuseau. Relire avec `teams_list_calendar_events`.

## Procédure de mise à jour

1. **Arrêter** les autres usages du MCP (le profil Chrome n'accepte qu'un processus). Se reconnecter si besoin : `teams_login`.
2. **Capturer la requête réelle** de l'interface, sans créer d'événement :

   ```bash
   npm run build
   node scripts/capture-owa-request.mjs CreateCalendarEvent
   ```

   Le script ouvre le lien de composition d'Outlook Web, clique sur « Enregistrer », abandonne la requête et écrit `/tmp/owa-CreateCalendarEvent-body.json` et `…-headers.json` (jeton masqué). `HEADED=1` ouvre une vraie fenêtre pour voir ce qui se passe. Si le bouton est introuvable (libellé changé), ajuster le nom dans le script.
3. **Comparer** `/tmp/owa-CreateCalendarEvent-body.json` avec l'objet construit dans `createCalendarEvent()` : `__type`, `SavedItemFolderId`, `ItemShape`, champs de `CalendarItem`, `Header.RequestServerVersion`. Le plus souvent, il faut ajouter un champ, changer un type ou une version.
4. **Pour les autres actions** (`DeleteItem`, `GetCalendarView`) : dans Outlook Web, ouvrir les outils de développement (onglet Réseau, filtre `service.svc`), faire l'action à la main (supprimer un événement test, changer de jour) et lire l'en-tête `action` et le corps (en-tête `x-owa-urlpostdata` ou corps de la requête). Mettre à jour la fonction correspondante. `capture-owa-request.mjs <Action>` fonctionne pour toute action déclenchée par le clic sur « Enregistrer ».
5. **Recompiler et tester** avec le CLI, sur un événement jetable dans le futur :

   ```bash
   npm run build
   node dist/cli.js teams_create_event --subject "Test (à supprimer)" --start "2030-01-01T10:00:00-05:00" --end "2030-01-01T10:15:00-05:00"
   node dist/cli.js teams_list_calendar_events --start "2030-01-01T00:00:00-05:00" --end "2030-01-02T00:00:00-05:00"
   node dist/cli.js teams_delete_event --id "<id>" --changeKey "<changeKey>"
   ```

   Vérifier que la liste montre l'événement, puis ne le montre plus après la suppression (il va dans « Éléments supprimés »).
6. **Redémarrer** le client MCP (Kiro) pour charger le nouveau `dist/`, et noter la date et la cause dans la section « Historique » ci-dessous.

## Points d'attention

- Les heures sont envoyées en heure locale (`America/Toronto` par défaut, variable `MSTEAMS_OUTLOOK_TIMEZONE`) avec l'identifiant Windows du fuseau (`Eastern Standard Time`). Pour un autre fuseau, ajouter l'équivalent dans `WINDOWS_TIMEZONES`.
- `SavedItemFolderId` utilise le dossier spécial `calendar` (`DistinguishedFolderId`) : pas d'identifiant propre à l'utilisateur à maintenir.
- `GetCalendarView` honore ses dates (`RangeStart` / `RangeEnd`) ; `FindItem` avec `CalendarView` ne les honore pas et renvoie tout l'agenda. Ne pas l'utiliser pour lister.
- La suppression est volontairement limitée à un identifiant exact. Aucune suppression « par motif ».
- Chaque appel lance un navigateur : 10 à 20 secondes. Si ça devient un problème, mettre le jeton en cache (il vit environ une heure).

## Historique

- 2026-11-27 : première version. Actions validées : `CreateCalendarEvent` (`V2018_01_08`), `DeleteItem`, `GetCalendarView`.
