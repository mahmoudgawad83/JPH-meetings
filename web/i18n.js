// UI text in English and French. Language choice is remembered on the device
// and, once signed in, taken from the user's profile.
const T = {
  en: {
    appName: 'JPH Meetings', tagline: 'Maintenance meetings and action follow-up',
    signIn: 'Sign in', username: 'Username', password: 'Password',
    signInHelp: 'Use the username and password given by your administrator.',
    badLogin: 'Wrong username or password.', signOut: 'Sign out',
    notConfigured: 'The app is not connected to its database yet.',
    notConfiguredHelp: 'Add the Supabase Project URL and publishable key to web/config.js (see docs/SETUP.md).',
    // navigation
    dashboard: 'Dashboard', meetings: 'Meetings', actions: 'Actions', myActions: 'My actions',
    admin: 'Admin', more: 'More', menu: 'Menu', myAccount: 'My account', mainNav: 'Main navigation',
    // dashboard
    hello: 'Hello {n}', openActions: 'Open actions', overdue: 'Overdue', dueThisWeek: 'Due in the next 7 days',
    closedThisMonth: 'Closed this month', sapQueue: 'SAP queue', myOpen: 'My open actions',
    allProjects: 'All my projects', project: 'Project', projects: 'Projects',
    noProjects: 'You are not a member of any project yet. Ask your administrator.',
    comingNext: 'Coming in the next build', comingMeetings: 'Meeting series, agenda, meeting mode and minutes.',
    comingActions: 'Action list with filters and export to Excel, CSV, PDF and Word.',
    // admin
    users: 'Users', settings: 'Settings', add: 'Add', save: 'Save', saving: 'Saving…', cancel: 'Cancel',
    edit: 'Edit', remove: 'Remove', name: 'Name', code: 'Code', codeHint: '2–12 capital letters, digits or dash. Used in action numbers, e.g. {c}-0042.',
    active: 'Active', inactive: 'Inactive', members: 'Members', role: 'Role', email: 'E-mail', optional: 'optional',
    fullName: 'Full name', language: 'Language', globalRole: 'Access',
    roleAdmin: 'Administrator', roleUser: 'User',
    roleChair: 'Chair', rolePlanner: 'Planner', roleMember: 'Member', notMember: '—',
    roleHelp: 'Chair: runs meetings and manages actions. Planner: same, plus SAP hand-off. Member: sees the project and updates own actions.',
    newProject: 'New project', newUser: 'New user', projectCreated: 'Project created', userCreated: 'User created',
    saved: 'Saved', newPassword: 'New password', setPassword: 'Set password', passwordSet: 'Password updated',
    passwordHint: 'At least 8 characters.', emailHint: 'Used for minutes and reminders.',
    projectMembership: 'Project roles', search: 'Search', noResults: 'No results.',
    // settings
    emailSection: 'E-mails', senderName: 'Sender name', emailMinutes: 'Send minutes when a meeting is closed',
    emailReminders: 'Daily reminder of overdue and upcoming actions (one e-mail per person)',
    reminderTime: 'Reminder time', reminderDays: 'Include actions due within (days)',
    emailWeekly: 'Weekly summary', weeklyDay: 'Weekly summary day', weeklyTime: 'Weekly summary time',
    weeklyRecipients: 'Weekly summary recipients', commaSeparated: 'Comma-separated e-mail addresses',
    timezone: 'Time zone',
    days: ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'],
    // my account
    remindersMe: 'Send me the daily reminder e-mail', prefsSaved: 'Preferences saved',
    // errors
    error: 'Something went wrong: {m}', offline: 'You are offline. Changes will work again when the connection returns.',
    NOT_ALLOWED: 'You are not allowed to do this.', BAD_USERNAME: 'Username: 3–30 letters, digits, dot, dash or underscore.',
    SHORT_PASSWORD: 'Password must be at least 8 characters.', USERNAME_TAKEN: 'This username already exists.',
    OWN_ADMIN: 'You cannot remove your own administrator access.', LAST_ADMIN: 'At least one active administrator must remain.',
    OWNER_STATUS_ONLY: 'You can only change the status of your own actions.',
    DUPLICATE: 'This already exists.', required: 'Required', badCode: 'Use 2–12 capital letters, digits or dash.',
    badEmail: 'Enter a valid e-mail address.',
  },
  fr: {
    appName: 'JPH Réunions', tagline: 'Réunions de maintenance et suivi des actions',
    signIn: 'Se connecter', username: "Nom d'utilisateur", password: 'Mot de passe',
    signInHelp: "Utilisez le nom d'utilisateur et le mot de passe fournis par votre administrateur.",
    badLogin: "Nom d'utilisateur ou mot de passe incorrect.", signOut: 'Se déconnecter',
    notConfigured: "L'application n'est pas encore reliée à sa base de données.",
    notConfiguredHelp: "Ajoutez l'URL du projet Supabase et la clé publique dans web/config.js (voir docs/SETUP.md).",
    dashboard: 'Tableau de bord', meetings: 'Réunions', actions: 'Actions', myActions: 'Mes actions',
    admin: 'Admin', more: 'Plus', menu: 'Menu', myAccount: 'Mon compte', mainNav: 'Navigation principale',
    hello: 'Bonjour {n}', openActions: 'Actions ouvertes', overdue: 'En retard', dueThisWeek: 'Échéance sous 7 jours',
    closedThisMonth: 'Clôturées ce mois-ci', sapQueue: 'File SAP', myOpen: 'Mes actions ouvertes',
    allProjects: 'Tous mes projets', project: 'Projet', projects: 'Projets',
    noProjects: "Vous n'êtes membre d'aucun projet pour le moment. Contactez votre administrateur.",
    comingNext: 'Dans la prochaine version', comingMeetings: 'Séries de réunions, ordre du jour, mode réunion et comptes rendus.',
    comingActions: 'Liste des actions avec filtres et export Excel, CSV, PDF et Word.',
    users: 'Utilisateurs', settings: 'Paramètres', add: 'Ajouter', save: 'Enregistrer', saving: 'Enregistrement…', cancel: 'Annuler',
    edit: 'Modifier', remove: 'Supprimer', name: 'Nom', code: 'Code', codeHint: "2 à 12 majuscules, chiffres ou tiret. Utilisé dans les numéros d'action, ex. {c}-0042.",
    active: 'Actif', inactive: 'Inactif', members: 'Membres', role: 'Rôle', email: 'E-mail', optional: 'facultatif',
    fullName: 'Nom complet', language: 'Langue', globalRole: 'Accès',
    roleAdmin: 'Administrateur', roleUser: 'Utilisateur',
    roleChair: 'Animateur', rolePlanner: 'Planificateur', roleMember: 'Membre', notMember: '—',
    roleHelp: "Animateur : anime les réunions et gère les actions. Planificateur : idem, plus le transfert SAP. Membre : voit le projet et met à jour ses actions.",
    newProject: 'Nouveau projet', newUser: 'Nouvel utilisateur', projectCreated: 'Projet créé', userCreated: 'Utilisateur créé',
    saved: 'Enregistré', newPassword: 'Nouveau mot de passe', setPassword: 'Définir le mot de passe', passwordSet: 'Mot de passe modifié',
    passwordHint: 'Au moins 8 caractères.', emailHint: 'Utilisé pour les comptes rendus et les rappels.',
    projectMembership: 'Rôles par projet', search: 'Rechercher', noResults: 'Aucun résultat.',
    emailSection: 'E-mails', senderName: "Nom de l'expéditeur", emailMinutes: "Envoyer le compte rendu à la clôture d'une réunion",
    emailReminders: 'Rappel quotidien des actions en retard et à venir (un e-mail par personne)',
    reminderTime: 'Heure du rappel', reminderDays: 'Inclure les actions dues sous (jours)',
    emailWeekly: 'Synthèse hebdomadaire', weeklyDay: 'Jour de la synthèse', weeklyTime: 'Heure de la synthèse',
    weeklyRecipients: 'Destinataires de la synthèse', commaSeparated: 'Adresses e-mail séparées par des virgules',
    timezone: 'Fuseau horaire',
    days: ['Lundi', 'Mardi', 'Mercredi', 'Jeudi', 'Vendredi', 'Samedi', 'Dimanche'],
    remindersMe: "M'envoyer l'e-mail de rappel quotidien", prefsSaved: 'Préférences enregistrées',
    error: 'Une erreur est survenue : {m}', offline: 'Vous êtes hors ligne. Les modifications fonctionneront au retour de la connexion.',
    NOT_ALLOWED: "Vous n'êtes pas autorisé à faire ceci.", BAD_USERNAME: "Nom d'utilisateur : 3 à 30 lettres, chiffres, point, tiret ou tiret bas.",
    SHORT_PASSWORD: 'Le mot de passe doit contenir au moins 8 caractères.', USERNAME_TAKEN: "Ce nom d'utilisateur existe déjà.",
    OWN_ADMIN: 'Vous ne pouvez pas retirer votre propre accès administrateur.', LAST_ADMIN: 'Au moins un administrateur actif doit rester.',
    OWNER_STATUS_ONLY: 'Vous pouvez seulement changer le statut de vos propres actions.',
    DUPLICATE: 'Cet élément existe déjà.', required: 'Obligatoire', badCode: '2 à 12 majuscules, chiffres ou tiret.',
    badEmail: 'Saisissez une adresse e-mail valide.',
  },
};

// ───────── Build 2: meetings, meeting mode, actions, exports ─────────
Object.assign(T.en, {
  linkedAction: 'New linked action', followOn: 'Follow-on to {r}:',
  // timekeeper
  itemElapsed: '{t} elapsed', timeLeft: '{t} left', timeLeftWarn: 'Last minute · {t} left', timeOver: '+{t} over time',
  sayWarn: 'One minute left for {item}.', sayOver: 'Time is up for {item}.',
  plannedTotal: '{p} min planned', expectedEnd: 'expected end {t}', vsPlan: '+{n} min vs plan',
  plannedActual: '{p} min planned · {a} actual', actualShort: '{t} actual',
  skip: 'Skip to content', signingIn: 'Signing in…', keyFigures: 'Key figures', seeAll: 'See all',
  upcomingMeetings: 'Upcoming meetings', noUpcoming: 'No upcoming meetings.', noPast: 'No past meetings.', noOpenMine: 'You have no open actions. Well done!',
  close: 'Close', confirm: 'Confirm', pleaseConfirm: 'Please confirm', delete: 'Delete', deleted: 'Deleted', done: 'Done',
  all: 'All', me: 'Me', unassigned: 'Unassigned', previous: 'Previous', next: 'Next', exit: 'Exit', preparing: 'Preparing…',
  // statuses & priorities
  st_open: 'Open', st_in_progress: 'In progress', st_done: 'Done', st_cancelled: 'Cancelled', lateBy: 'Overdue · {n} d',
  pr_low: 'Low', pr_medium: 'Medium', pr_high: 'High', pr_critical: 'Critical', prl_low: 'L', prl_medium: 'M', prl_high: 'H', prl_critical: 'C',
  sap_pending: 'To create', sap_exported: 'Exported', sap_created: 'Created in SAP', sap_rejected: 'Rejected',
  mtg_planned: 'Planned', mtg_in_progress: 'In progress', mtg_closed: 'Closed',
  att_present: 'Present', att_absent: 'Absent', att_excused: 'Excused',
  rec_daily: 'Daily', rec_weekly: 'Weekly', rec_adhoc: 'Ad hoc',
  // actions
  newAction: 'New action', createAction: 'Create action', actionCreated: 'Action {r} created', ref: 'Ref.', description: 'Description',
  owner: 'Owner', due: 'Due', priority: 'Priority', status: 'Status', type: 'Type', typeInternal: 'Internal',
  equipment: 'Equipment / location', equipmentHint: 'e.g. Pump P-101, Conveyor C3', sapDetails: 'SAP details for the planner',
  sapObject: 'Create as', sapNotification: 'Notification', sapWorkOrder: 'Work order', sapNotifType: 'Notification type',
  sapPriority: 'SAP priority', sapShortText: 'Short text', sapLongText: 'Long text', sapState: 'SAP status', sapNumber: 'SAP number',
  statusUpdate: 'Status update', comment: 'Comment', commentPh: 'What is blocking? What was agreed?', history: 'History',
  reviewedNoChange: 'Reviewed, no change', raisedIn: 'Raised in', confirmDeleteAction: 'Delete action {r} and its history? This cannot be undone.',
  search: 'Search', searchActions: 'Description, ref., equipment, SAP no.', dueFrom: 'Due from', dueTo: 'Due to',
  clearFilters: 'Clear filters', filtersOn: 'Filters', noFilters: 'No filters (all actions)', nActions: '{n} actions',
  noActionsMatch: 'No actions match these filters.', closedSince: 'Closed since', export: 'Export', exported: '{n} actions exported',
  actionPlan: 'Action plan', generatedOn: 'Generated on', createdOn: 'Created', closedOn: 'Closed', outcome: 'Outcome',
  // meetings
  series: 'Meeting series', seriesOne: 'Series', newSeries: 'New series', noSeries: 'No series (one-off meeting)',
  seriesHint: 'Fills in title, time, agenda and attendees.', seriesIntro: 'A series is a recurring meeting (e.g. daily coordination) with its own agenda template and attendees. Open actions carry over between its meetings.',
  noSeriesYet: 'No series yet.', seriesNameHint: 'e.g. Daily maintenance coordination', recurrence: 'Recurrence', defaultTime: 'Usual time',
  minutesLanguage: 'Minutes language', agendaTemplate: 'Agenda template', agendaTemplatePh: 'Safety moment | 5\nProduction status | 10\nPlanned shutdowns',
  agendaTemplateHint: 'One item per line. Optional duration in minutes after a |. "Follow-up of open actions" is always added first.',
  defaultAttendees: 'Usual attendees', externalRecipients: 'Minutes also sent to', externalHint: 'E-mail addresses of people without a login, comma-separated.',
  noMembers: 'This project has no members yet (Admin › Users).', attendees: 'Attendees',
  newMeeting: 'New meeting', createMeeting: 'Create meeting', meetingCreated: 'Meeting created', editMeeting: 'Edit meeting',
  title: 'Title', dateTime: 'Date and time', location: 'Location', locationHint: 'Room, or "Teams"', chair: 'Chair',
  tplInfo: 'The agenda gets {n} items from the series, and {a} usual attendees are added.',
  upcomingTab: 'Upcoming', pastTab: 'Past', agenda: 'Agenda', agendaItem: 'Agenda item', totalMin: '{n} min in total', auto: 'automatic',
  moveUp: 'Move up', moveDown: 'Move down', newItem: 'New agenda item', newItemPh: 'Add an agenda item…', durationMin: 'Duration (min)',
  presenter: 'Presenter', notes: 'Notes', generalNotes: 'General notes', attendance: 'Attendance', presentOf: '{n} present of {total}',
  actionsRaised: 'Actions raised', decisions: 'Decisions', followupDone: 'Follow-up of previous actions',
  followupDoneHint: 'Actions from earlier meetings that were reviewed in this meeting (see the minutes).',
  followupItem: 'Follow-up of open actions', startMeeting: 'Start meeting', resumeMeeting: 'Resume meeting mode', minutes: 'Minutes', draft: 'draft',
  confirmDeleteMeeting: 'Delete this meeting with its agenda, attendance and decisions? Actions raised in it are kept.',
  confirmDeleteItem: 'Delete this agenda item?', meetingIsClosed: 'This meeting is closed.',
  // meeting mode
  elapsed: 'Time since start', closeMeeting: 'Close meeting', noAgenda: 'This meeting has no agenda.',
  noFollowup: 'No open actions to follow up. 🎉', followupProgress: '{n} of {total} reviewed',
  kbdHint: 'Keys: ↑ ↓ select · D done · O still open · X cancel', reviewed: 'Reviewed',
  btnDone: 'Done', btnStillOpen: 'Still open', btnCancel: 'Cancel action', newDue: 'New due date', days_short: 'days',
  notesPh: 'Type the notes for this item. They are saved automatically.', newDecision: 'New decision', newDecisionPh: 'Record a decision…',
  notSaved: 'Not saved!', confirmClose: 'Close the meeting? The minutes will be final.',
  confirmCloseLeft: '{n} open actions were not reviewed. Close the meeting anyway?', meetingClosed: 'Meeting closed. Minutes are ready to download.',
});
Object.assign(T.fr, {
  linkedAction: 'Nouvelle action liée', followOn: 'Suite de {r} :',
  itemElapsed: '{t} écoulées', timeLeft: '{t} restantes', timeLeftWarn: 'Dernière minute · {t}', timeOver: '+{t} de dépassement',
  sayWarn: 'Plus qu’une minute pour {item}.', sayOver: 'Temps écoulé pour {item}.',
  plannedTotal: '{p} min prévues', expectedEnd: 'fin estimée {t}', vsPlan: '+{n} min sur le plan',
  plannedActual: '{p} min prévues · {a} réel', actualShort: '{t} réel',
  skip: 'Aller au contenu', signingIn: 'Connexion…', keyFigures: 'Chiffres clés', seeAll: 'Tout voir',
  upcomingMeetings: 'Prochaines réunions', noUpcoming: 'Aucune réunion à venir.', noPast: 'Aucune réunion passée.', noOpenMine: "Vous n'avez aucune action ouverte. Bravo !",
  close: 'Fermer', confirm: 'Confirmer', pleaseConfirm: 'Confirmation', delete: 'Supprimer', deleted: 'Supprimé', done: 'Terminé',
  all: 'Tous', me: 'Moi', unassigned: 'Non attribuée', previous: 'Précédent', next: 'Suivant', exit: 'Quitter', preparing: 'Préparation…',
  st_open: 'Ouverte', st_in_progress: 'En cours', st_done: 'Réalisée', st_cancelled: 'Annulée', lateBy: 'En retard · {n} j',
  pr_low: 'Faible', pr_medium: 'Moyenne', pr_high: 'Élevée', pr_critical: 'Critique', prl_low: 'F', prl_medium: 'M', prl_high: 'É', prl_critical: 'C',
  sap_pending: 'À créer', sap_exported: 'Exportée', sap_created: 'Créée dans SAP', sap_rejected: 'Refusée',
  mtg_planned: 'Planifiée', mtg_in_progress: 'En cours', mtg_closed: 'Clôturée',
  att_present: 'Présent', att_absent: 'Absent', att_excused: 'Excusé',
  rec_daily: 'Quotidienne', rec_weekly: 'Hebdomadaire', rec_adhoc: 'Ponctuelle',
  newAction: 'Nouvelle action', createAction: "Créer l'action", actionCreated: 'Action {r} créée', ref: 'Réf.', description: 'Description',
  owner: 'Responsable', due: 'Échéance', priority: 'Priorité', status: 'Statut', type: 'Type', typeInternal: 'Interne',
  equipment: 'Équipement / emplacement', equipmentHint: 'ex. Pompe P-101, Convoyeur C3', sapDetails: 'Détails SAP pour le planificateur',
  sapObject: 'Créer comme', sapNotification: 'Avis', sapWorkOrder: 'Ordre de travail', sapNotifType: "Type d'avis",
  sapPriority: 'Priorité SAP', sapShortText: 'Texte court', sapLongText: 'Texte long', sapState: 'Statut SAP', sapNumber: 'Numéro SAP',
  statusUpdate: 'Mise à jour du statut', comment: 'Commentaire', commentPh: "Qu'est-ce qui bloque ? Qu'a-t-on convenu ?", history: 'Historique',
  reviewedNoChange: 'Revue, sans changement', raisedIn: 'Issue de', confirmDeleteAction: "Supprimer l'action {r} et son historique ? Action irréversible.",
  search: 'Rechercher', searchActions: 'Description, réf., équipement, n° SAP', dueFrom: 'Échéance du', dueTo: 'Échéance au',
  clearFilters: 'Effacer les filtres', filtersOn: 'Filtres', noFilters: 'Aucun filtre (toutes les actions)', nActions: '{n} actions',
  noActionsMatch: 'Aucune action ne correspond à ces filtres.', closedSince: 'Clôturées depuis le', export: 'Exporter', exported: '{n} actions exportées',
  actionPlan: "Plan d'actions", generatedOn: 'Généré le', createdOn: 'Créée le', closedOn: 'Clôturée le', outcome: 'Résultat',
  series: 'Séries de réunions', seriesOne: 'Série', newSeries: 'Nouvelle série', noSeries: 'Aucune série (réunion ponctuelle)',
  seriesHint: "Remplit le titre, l'heure, l'ordre du jour et les participants.", seriesIntro: "Une série est une réunion récurrente (ex. coordination quotidienne) avec son modèle d'ordre du jour et ses participants. Les actions ouvertes sont reprises d'une réunion à l'autre.",
  noSeriesYet: 'Aucune série pour le moment.', seriesNameHint: 'ex. Coordination maintenance quotidienne', recurrence: 'Récurrence', defaultTime: 'Heure habituelle',
  minutesLanguage: 'Langue du compte rendu', agendaTemplate: "Modèle d'ordre du jour", agendaTemplatePh: 'Minute sécurité | 5\nÉtat de la production | 10\nArrêts planifiés',
  agendaTemplateHint: "Un point par ligne. Durée facultative en minutes après un |. « Suivi des actions ouvertes » est toujours ajouté en premier.",
  defaultAttendees: 'Participants habituels', externalRecipients: 'Compte rendu envoyé aussi à', externalHint: 'Adresses e-mail de personnes sans compte, séparées par des virgules.',
  noMembers: "Ce projet n'a pas encore de membres (Admin › Utilisateurs).", attendees: 'Participants',
  newMeeting: 'Nouvelle réunion', createMeeting: 'Créer la réunion', meetingCreated: 'Réunion créée', editMeeting: 'Modifier la réunion',
  title: 'Titre', dateTime: 'Date et heure', location: 'Lieu', locationHint: 'Salle, ou « Teams »', chair: 'Animateur',
  tplInfo: "L'ordre du jour reprend {n} points de la série et {a} participants habituels sont ajoutés.",
  upcomingTab: 'À venir', pastTab: 'Passées', agenda: 'Ordre du jour', agendaItem: "Point de l'ordre du jour", totalMin: '{n} min au total', auto: 'automatique',
  moveUp: 'Monter', moveDown: 'Descendre', newItem: 'Nouveau point', newItemPh: 'Ajouter un point…', durationMin: 'Durée (min)',
  presenter: 'Présentateur', notes: 'Notes', generalNotes: 'Notes générales', attendance: 'Présences', presentOf: '{n} présents sur {total}',
  actionsRaised: 'Actions décidées', decisions: 'Décisions', followupDone: 'Suivi des actions précédentes',
  followupDoneHint: 'Actions des réunions précédentes revues lors de cette réunion (voir le compte rendu).',
  followupItem: 'Suivi des actions ouvertes', startMeeting: 'Démarrer la réunion', resumeMeeting: 'Reprendre le mode réunion', minutes: 'Compte rendu', draft: 'brouillon',
  confirmDeleteMeeting: "Supprimer cette réunion avec son ordre du jour, ses présences et ses décisions ? Les actions qui en sont issues sont conservées.",
  confirmDeleteItem: 'Supprimer ce point ?', meetingIsClosed: 'Cette réunion est clôturée.',
  elapsed: 'Temps écoulé', closeMeeting: 'Clôturer la réunion', noAgenda: "Cette réunion n'a pas d'ordre du jour.",
  noFollowup: 'Aucune action ouverte à suivre. 🎉', followupProgress: '{n} sur {total} revues',
  kbdHint: 'Touches : ↑ ↓ choisir · D réalisée · O reste ouverte · X annuler', reviewed: 'Revue',
  btnDone: 'Réalisée', btnStillOpen: 'Reste ouverte', btnCancel: "Annuler l'action", newDue: 'Nouvelle échéance', days_short: 'jours',
  notesPh: 'Saisissez les notes de ce point. Elles sont enregistrées automatiquement.', newDecision: 'Nouvelle décision', newDecisionPh: 'Noter une décision…',
  notSaved: 'Non enregistré !', confirmClose: 'Clôturer la réunion ? Le compte rendu sera définitif.',
  confirmCloseLeft: "{n} actions ouvertes n'ont pas été revues. Clôturer quand même ?", meetingClosed: 'Réunion clôturée. Le compte rendu est prêt à télécharger.',
});

export const LANGS = ['fr', 'en'];
export const LANG_NAMES = { fr: 'Français', en: 'English' };

let lang = 'fr';
try {
  lang = localStorage.getItem('lang') || ((navigator.language || '').startsWith('en') ? 'en' : 'fr');
} catch { /* storage unavailable: keep French */ }
if (!LANGS.includes(lang)) lang = 'fr';

export function getLang() { return lang; }
export function setLang(l) {
  lang = LANGS.includes(l) ? l : 'fr';
  try { localStorage.setItem('lang', lang); } catch { /* ignore */ }
  document.documentElement.lang = lang;
}
export const locale = () => (lang === 'fr' ? 'fr-FR' : 'en-GB');
export function t(key, vars = {}, lng = lang) {
  let s = T[lng]?.[key] ?? T.en[key] ?? key;
  if (typeof s === 'string') for (const [k, v] of Object.entries(vars)) s = s.replaceAll(`{${k}}`, v);
  return s;
}
export function hasKey(key) { return key in T.en; }
