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
export function t(key, vars = {}) {
  let s = T[lang]?.[key] ?? T.en[key] ?? key;
  if (typeof s === 'string') for (const [k, v] of Object.entries(vars)) s = s.replaceAll(`{${k}}`, v);
  return s;
}
export function hasKey(key) { return key in T.en; }
