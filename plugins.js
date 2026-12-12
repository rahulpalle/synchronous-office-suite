const pluginGroups = {
  Productivity: [
    ['Notion', 'notion.so', 'Pages, databases, and team wikis'],
    ['Google Docs', 'docs.google.com', 'Documents', 'https://docs.google.com/document/'],
    ['Google Sheets', 'sheets.google.com', 'Spreadsheets', 'https://docs.google.com/spreadsheets/'],
    ['Google Slides', 'slides.google.com', 'Presentations', 'https://docs.google.com/presentation/'],
    ['Google Keep', 'keep.google.com', 'Notes and checklists'],
    ['Microsoft Word', 'word.cloud.microsoft', 'Documents'],
    ['Microsoft Excel', 'excel.cloud.microsoft', 'Workbooks'],
    ['Microsoft PowerPoint', 'powerpoint.cloud.microsoft', 'Presentations'],
    ['Microsoft OneNote', 'onenote.com', 'Notebooks'],
    ['Microsoft Loop', 'loop.cloud.microsoft', 'Collaborative pages'],
    ['Microsoft Lists', 'lists.live.com', 'Lists and work tracking'],
    ['Coda', 'coda.io', 'Collaborative docs and tables'],
    ['Airtable', 'airtable.com', 'Tables and databases'],
    ['Miro', 'miro.com', 'Collaborative whiteboards'],
    ['Evernote', 'evernote.com', 'Notes and reference material'],
  ],
  Communication: [
    ['Gmail', 'mail.google.com', 'Email and follow-ups', 'https://mail.google.com/mail/'],
    ['Google Chat', 'chat.google.com', 'Team conversations'],
    ['Microsoft Outlook', 'outlook.cloud.microsoft', 'Email and calendar'],
    ['Microsoft Teams', 'teams.microsoft.com', 'Team conversations and meetings'],
    ['Slack', 'slack.com', 'Channels and team messaging'],
    ['Discord', 'discord.com', 'Community chat and voice'],
    ['Twist', 'twist.com', 'Threaded team conversations'],
    ['Intercom', 'intercom.com', 'Customer messaging'],
    ['Zendesk', 'zendesk.com', 'Customer support and tickets'],
  ],
  Meetings: [
    ['Google Meet', 'meet.google.com', 'Video meetings'],
    ['Zoom', 'zoom.us', 'Video meetings and webinars'],
    ['Webex', 'webex.com', 'Video meetings and calling'],
    ['Loom', 'loom.com', 'Screen and video recordings'],
    ['Whereby', 'whereby.com', 'Browser video rooms'],
  ],
  Scheduling: [
    ['Google Calendar', 'calendar.google.com', 'Events and schedules'],
    ['Calendly', 'calendly.com', 'Booking and schedules'],
    ['Cal.com', 'cal.com', 'Shared scheduling links'],
    ['Doodle', 'doodle.com', 'Group scheduling polls'],
  ],
  Files: [
    ['Google Drive', 'drive.google.com', 'Files and shared drives'],
    ['Microsoft OneDrive', 'onedrive.live.com', 'Personal and shared files'],
    ['Microsoft SharePoint', 'sharepoint.com', 'Team sites and shared libraries', 'https://m365.cloud.microsoft/apps/'],
    ['Dropbox', 'dropbox.com', 'File storage and sharing'],
    ['Box', 'box.com', 'Content storage and sharing'],
    ['WeTransfer', 'wetransfer.com', 'Large file transfers'],
    ['Egnyte', 'egnyte.com', 'Business file storage'],
  ],
  Design: [
    ['Figma', 'figma.com', 'Design files and prototypes', 'https://www.figma.com/files/'],
    ['Canva', 'canva.com', 'Designs, graphics, and templates'],
    ['Google Vids', 'vids.google.com', 'Video creation'],
    ['Google Drawings', 'drawings.google.com', 'Diagrams and drawings', 'https://docs.google.com/drawings/'],
    ['Microsoft Whiteboard', 'whiteboard.microsoft.com', 'Shared whiteboards'],
    ['Microsoft Visio', 'visio.cloud.microsoft', 'Diagrams'],
    ['Microsoft Clipchamp', 'clipchamp.com', 'Video editing'],
    ['Adobe Express', 'express.adobe.com', 'Graphics and creative templates'],
    ['Framer', 'framer.com', 'Site design and publishing'],
    ['Webflow', 'webflow.com', 'Visual site building'],
    ['Penpot', 'penpot.app', 'Design and prototyping'],
    ['Unsplash', 'unsplash.com', 'Photography library'],
  ],
  Projects: [
    ['Google Tasks', 'tasks.google.com', 'Personal tasks'],
    ['Microsoft Planner', 'planner.cloud.microsoft', 'Team plans and tasks'],
    ['Microsoft To Do', 'to-do.live.com', 'Personal task lists'],
    ['Asana', 'asana.com', 'Projects and work planning'],
    ['Trello', 'trello.com', 'Boards and tasks'],
    ['Linear', 'linear.app', 'Issues and product planning'],
    ['Jira', 'atlassian.com', 'Issue tracking and work planning', 'https://www.atlassian.com/software/jira'],
    ['ClickUp', 'clickup.com', 'Tasks, docs, and work planning'],
    ['Monday.com', 'monday.com', 'Projects and workflows'],
    ['Basecamp', 'basecamp.com', 'Projects and team coordination'],
    ['Todoist', 'todoist.com', 'Tasks and to-do lists'],
  ],
  Forms: [
    ['Google Forms', 'forms.google.com', 'Forms and surveys', 'https://docs.google.com/forms/'],
    ['Microsoft Forms', 'forms.office.com', 'Forms and surveys'],
    ['Typeform', 'typeform.com', 'Forms and surveys'],
    ['Tally', 'tally.so', 'Online forms'],
    ['Jotform', 'jotform.com', 'Forms and submissions'],
    ['SurveyMonkey', 'surveymonkey.com', 'Surveys and feedback'],
  ],
  Commerce: [
    ['Shopify', 'shopify.com', 'Storefront, products, and orders', 'https://admin.shopify.com/'],
    ['Stripe', 'stripe.com', 'Payments and billing'],
    ['Square', 'squareup.com', 'Payments and point of sale'],
    ['WooCommerce', 'woocommerce.com', 'Online storefronts'],
    ['BigCommerce', 'bigcommerce.com', 'Online commerce'],
  ],
  Development: [
    ['Google Sites', 'sites.google.com', 'Team sites'],
    ['Microsoft Power Apps', 'make.powerapps.com', 'Business apps'],
    ['GitHub', 'github.com', 'Code repositories and issues'],
    ['GitLab', 'gitlab.com', 'Repositories and delivery pipelines'],
    ['Bitbucket', 'bitbucket.org', 'Git repositories'],
    ['Postman', 'postman.com', 'API collaboration and testing'],
    ['Vercel', 'vercel.com', 'Web deployments'],
  ],
  Automation: [
    ['Microsoft Power Automate', 'make.powerautomate.com', 'Workflow automation'],
    ['Zapier', 'zapier.com', 'App automation'],
    ['Make', 'make.com', 'Visual workflows'],
    ['n8n', 'n8n.io', 'Workflow automation'],
  ],
  Analytics: [
    ['Microsoft Power BI', 'app.powerbi.com', 'Reports and dashboards'],
    ['Tableau', 'tableau.com', 'Data visualization and dashboards'],
  ],
};

const directoryPluginUrls = new Set(Object.values(additionalPluginGroups).flat().map(([, , , url]) => url));
for (const [group, apps] of Object.entries(additionalPluginGroups)) {
  (pluginGroups[group] ??= []).push(...apps);
}

const pluginApps = Object.entries(pluginGroups).flatMap(([group, apps]) =>
  apps.map(([name, domain, description, url]) => ({
    group, name, domain, description, url: url || 'https://' + domain
  }))).filter(app => pluginLogo(app));
const pluginStorageKey = 'synchronous.addedApps';
let addedPlugins;
try {
  addedPlugins = new Set(JSON.parse(workspaceStorage.getItem(pluginStorageKey) ?? '[]'));
} catch {
  addedPlugins = new Set();
}
let pluginCategory = 'All apps';
let selectedPlugin;
let pluginSort = 'By category';
const pluginPageSize = 96;
let pluginPageLimit = pluginPageSize;
let pluginResultsKey = '';
const pluginAccountKeys = new Map([
  ['Google Drive', 'drive'], ['Microsoft OneDrive', 'onedrive'],
  ['Gmail', 'gmail'], ['Microsoft Outlook', 'outlook'],
  ['Google Calendar', 'google'], ['Microsoft OneNote', 'onenote']
]);
let pluginAccounts = {};
let pluginAccountsRequest = 0;

async function refreshPluginAccounts() {
  if (!workspaceHasProviderAPI) return;
  const request = ++pluginAccountsRequest;
  try {
    const response = await fetch('/api/accounts/status', {cache:'no-store', signal:AbortSignal.timeout(10000)});
    const accounts = response.ok ? await response.json() : {};
    if (request !== pluginAccountsRequest) return;
    const changed = [...pluginAccountKeys.values()].some(key =>
      accounts[key]?.connected !== pluginAccounts[key]?.connected ||
      accounts[key]?.configured !== pluginAccounts[key]?.configured);
    pluginAccounts = accounts;
    if(changed && !$('plugin-catalog').hidden)renderPluginCatalog();
  } catch {
    // Shortcut management is still available if account status cannot load.
  }
}

function pluginLogo(app) {
  return directoryPluginUrls.has(app.url) ? workspaceDirectoryIcons[app.name] : workspaceAppIcons[app.domain];
}

function pluginIcon(app) {
  const icon = element('span', '', 'plugin-icon');
  icon.setAttribute('aria-hidden', 'true');
  const image = element('img');
  image.alt = '';
  image.loading = 'lazy';
  image.decoding = 'async';
  image.width = image.height = 36;
  image.src = pluginLogo(app);
  icon.append(image);
  return icon;
}

function pluginIdentity(app) {
  const identity = element('span', '', 'plugin-identity');
  identity.append(element('strong', app.name), element('span', app.description));
  return identity;
}

function setPluginAdded(app, add) {
  const next = new Set(addedPlugins);
  if (add) next.add(app.name);
  else next.delete(app.name);
  try {
    workspaceStorage.setItem(pluginStorageKey, JSON.stringify([...next]));
  } catch {
    workspaceAlert('The browser could not save your apps.');
    return;
  }
  addedPlugins = next;
  renderPluginCatalog();
  if(selectedPlugin?.name===app.name)renderPluginDetail(app);
}

const pluginScoutExamples = {
  Gmail: [
    'Read the last five messages in this thread and tell me what we decided, what is still open, and who I owe a reply.',
    'Draft a reply to this audit request. Confirm which documents we can share and ask when the rest are due.',
    'Turn this customer escalation into an action tracker. Include the owner, deadline, and source message for each item.'
  ],
  Krayin: [
    'Review this sales pipeline. Flag deals that have stalled and suggest one next action for each account owner.',
    'Turn these discovery call notes into a personal follow-up email with the buyer’s priorities and an agreed next step.',
    'Use this deal history to brief the new account owner on contacts, commitments, and risks before their first call.'
  ],
  'Google Meet': [
    'Turn the Google Meet notes I paste below into a short recap with decisions, owners, and due dates.',
    'Draft an agenda from the open questions in the meeting notes I paste below. Allocate time and list who should prepare each item.',
    'Draft a follow-up email from the meeting notes I paste below. Include confirmed next steps and questions that need an answer.'
  ],
  'Google Drive': ['Compare the documents I attach from Google Drive. List agreements, conflicting details, and open questions.'],
  'Google Calendar': ['Use the events I paste below to flag conflicts, group meetings by project, and find two focus blocks.'],
  Slack: ['Turn the Slack notes I paste below into a handoff with decisions, owners, and follow-ups.'],
  GitHub: ['Turn the pull request summaries I paste below into release notes grouped by features, fixes, and breaking changes.'],
  Figma: ['Turn the Figma review notes I paste below into an implementation checklist with states and acceptance criteria.'],
  Notion: ['Turn the Notion project notes I paste below into a brief with decisions, owners, and next steps.']
};

const pluginCategoryPrompts = {
  Analytics: ['Explain the biggest change in this report and show which figures support it.', 'Check these metric definitions for inconsistent dates, units, or denominators.', 'Turn these results into a weekly brief with the three questions we should investigate next.'],
  Automation: ['Map this process into a trigger, steps, and expected output.', 'Look through this run log and identify which step needs a retry.', 'Write a test plan for this workflow, including missing inputs and duplicate events.'],
  Business: ['Group these account notes by customer need and next action.', 'Review these records and list what is missing before we can close each item.', 'Turn these updates into a handoff for the next account owner.'],
  Commerce: ['Compare these orders and identify the products driving repeat purchases.', 'Draft a customer reply about this delayed order using the timeline I share.', 'Turn these sales and return figures into a weekly store summary.'],
  Communication: ['Summarize this conversation and list the decisions that still need an owner.', 'Draft a reply that answers the customer’s questions in the order they asked them.', 'Extract the commitments from these messages and organize them by due date.'],
  Design: ['Turn this design feedback into a revision plan grouped by screen.', 'Compare these two concepts against the brief and explain the trade-offs.', 'Write acceptance criteria for the empty, loading, and error states in this design.'],
  Development: ['Turn these changes into release notes grouped by user-facing impact.', 'Use this error log to outline a debugging checklist for the maintainer.', 'Review this implementation plan and suggest test cases for its edge conditions.'],
  Files: ['Compare these two documents and summarize where their instructions differ.', 'Use this file list to propose a folder structure and consistent names.', 'Build an index of these documents with a one-line summary and owner for each.'],
  Forms: ['Turn this research brief into a survey with a mix of rating and free-text questions.', 'Review these questions for leading language and suggest clearer alternatives.', 'Group these responses by theme and include a representative answer for each.'],
  Learning: ['Turn this lesson into a practice exercise with a worked example.', 'Write five questions that check understanding of this material and include an answer key.', 'Build a study plan from this syllabus with milestones before the exam.'],
  Meetings: ['Summarize these meeting notes and list the decisions the group reached.', 'Build the next agenda around the open questions and suggest a time for each item.', 'Write a follow-up assigning each action to the owner named in the notes.'],
  Productivity: ['Turn these notes into a one-page brief with the decision we need to make.', 'Compare these drafts and flag conflicting commitments or missing details.', 'Create a checklist from this plan with an owner and due date for each step.'],
  Projects: ['Turn this project brief into milestones with dependencies and owners.', 'Review these tasks and flag blockers that could move the delivery date.', 'Write a status update from these notes with completed work and decisions needed.'],
  Publishing: ['Turn this outline into a first draft for the audience in the brief.', 'Edit this article for clarity and show which claims still need a source.', 'Build a publishing checklist from these editorial notes and target dates.'],
  Scheduling: ['Compare these proposed times and find a slot that works across time zones.', 'Group these calendar events by project and find two uninterrupted focus blocks.', 'Draft a rescheduling message that offers two alternatives from the availability I share.']
};

function pluginExamples(app) {
  const examples = pluginScoutExamples[app.name] || [];
  const defaults = pluginCategoryPrompts[app.group] || pluginCategoryPrompts.Productivity;
  return examples.concat(defaults.slice(examples.length));
}

// Version of the Synchronous shortcut and Scout workflow integration.
const pluginIntegrationVersion = '1.0';
const pluginPolicyLinks = {
  Google: ['https://policies.google.com/privacy','https://policies.google.com/terms'],
  Microsoft: ['https://www.microsoft.com/privacy/privacystatement','https://www.microsoft.com/servicesagreement'],
  Krayin: ['https://webkul.com/privacy-policy/','https://webkul.com/terms/'],
  Notion: ['https://www.notion.com/help/privacy','https://app.notion.com/terms'],
  Slack: ['https://slack.com/trust/privacy/privacy-policy','https://slack.com/terms-of-service/user'],
  GitHub: ['https://docs.github.com/en/site-policy/privacy-policies/github-general-privacy-statement','https://docs.github.com/en/site-policy/github-terms/github-terms-of-service'],
  Figma: ['https://www.figma.com/legal/privacy/','https://www.figma.com/legal/tos/'],
  Zoom: ['https://www.zoom.com/en/trust/privacy/privacy-statement/','https://www.zoom.com/en/trust/terms/'],
  Dropbox: ['https://www.dropbox.com/privacy','https://www.dropbox.com/terms'],
  Canva: ['https://www.canva.com/policies/privacy-policy/','https://www.canva.com/policies/terms-of-use/'],
  Airtable: ['https://www.airtable.com/company/privacy','https://www.airtable.com/company/terms-of-service'],
  Miro: ['https://miro.com/legal/privacy-policy/','https://miro.com/legal/terms-of-service/']
};

function pluginProfile(app) {
  const google = app.name === 'Gmail' || app.name.startsWith('Google ');
  const provider = google ? 'Google' : app.name.startsWith('Microsoft ') ? 'Microsoft' : app.name;
  const [privacy, terms] = pluginPolicyLinks[provider] || [];
  const gmail = app.name === 'Gmail';
  const krayin = app.name === 'Krayin';
  return {
    website: gmail ? 'https://workspace.google.com/products/gmail/' : app.url,
    privacy, terms,
    tagline: gmail ? 'Email summaries and reply drafts' : app.description,
    appDescription: gmail ? 'Read, organize, and reply to email in your inbox.' : app.description,
    overview: gmail ? 'Use Scout to summarize email threads, draft replies, and track follow-ups from the Gmail messages you share.'
      : krayin ? 'Use Scout to review sales opportunities, draft follow-ups, and hand accounts over using the Krayin records you share.'
      : 'Bring material from ' + app.name + ' into Scout and use one of the workflows above to start a draft.'
  };
}

function managePluginAccount(app) {
  const routes = {
    'Google Drive': () => browseCloudFiles('drive'), 'Microsoft OneDrive': () => browseCloudFiles('onedrive'),
    'Gmail': () => {activeMailbox='gmail';navigate('Email');},
    'Microsoft Outlook': () => {activeMailbox='outlook';navigate('Email');},
    'Google Calendar': () => {navigate('Calendar');calendarAccounts();},
    'Microsoft OneNote': () => {navigate('Notes');oneNoteDialog();}
  };
  if (!workspaceHasProviderAPI || !routes[app.name]) return;
  routes[app.name]();
}

function openPluginDetail(app) {
  navigate('Plugins',null,app);
  $('plugin-detail-title')?.focus();
}

function attachScoutPlugin(app) {
  addAssistantAttachment(app.name,app.name+' · '+app.description+'. App reference only. Private account data is available only through an authorized tool or material the user supplies.',{plugin:true});
}

function startPluginScout(app,prompt) {
  openAssistantThread(null);
  attachScoutPlugin(app);
  const composer=$('assistant-prompt');
  composer.value=prompt;
  composer.focus();
}

function pluginLink(label, url, className) {
  const link = element('a', label, className);
  link.href = url;
  link.target = '_blank';
  link.rel = 'noopener noreferrer';
  return link;
}

function pluginDetailActions(app, added, infoHeading) {
  const actions = element('div', '', 'plugin-detail-actions');
  const options = [
    ['View app information', () => infoHeading.focus()]
  ];
  if (workspaceHasProviderAPI && pluginAccountKeys.has(app.name)) {
    options.push(['Account settings', () => managePluginAccount(app)]);
  }
  if (added) options.push(['Remove from workspace', () => {
    setPluginAdded(app, false);
    $('plugin-primary-action')?.focus();
  }]);
  const {trigger, panel} = libraryPopup(app.name + ' options', 'more');
  for (const [label, run] of options) {
    panel.append(button(label, () => {
      panel.hidePopover();
      run();
    }));
  }
  const primary = button(added ? 'Try' : '', () => {
    if (added) startPluginScout(app,'Help me with ' + app.name + '. ');
    else {
      setPluginAdded(app, true);
      $('plugin-primary-action')?.focus();
    }
  }, added ? 'plugin-primary-action plugin-try' : 'plugin-primary-action');
  primary.id = 'plugin-primary-action';
  primary.title = added ? 'Try ' + app.name + ' in Scout' : 'Add ' + app.name + ' to workspace';
  primary.setAttribute('aria-label', primary.title);
  primary.prepend(outlineIcon(added ? 'chat' : 'plus'));
  actions.append(trigger, panel, primary);
  return actions;
}

function pluginWorkflowPreview(app) {
  const preview = element('section', '', 'plugin-use-cases');
  preview.setAttribute('aria-label', app.name + ' workflow examples');
  const list = element('div', '', 'plugin-example-list');
  for (const prompt of pluginExamples(app)) {
    const option = button('', () => startPluginScout(app,app.name + ' — ' + prompt), 'plugin-example');
    const copy = element('span', '', 'plugin-example-prompt');
    const mention = element('span', '', 'plugin-example-mention');
    mention.append(pluginIcon(app), app.name);
    copy.append(mention, ' ' + prompt);
    const arrow = element('span', '→', 'plugin-example-arrow');
    arrow.setAttribute('aria-hidden', 'true');
    option.append(copy, arrow);
    list.append(option);
  }
  preview.append(list);
  return preview;
}

function pluginInformation(app, profile, heading) {
  const section = element('section', '', 'plugin-detail-section plugin-detail-info');
  const fields = element('dl');
  function field(label, value) {
    const entry = element('dd');
    entry.append(value);
    fields.append(element('dt', label), entry);
  }
  field('Capabilities', 'Open app, draft in Scout');
  field('Developer', 'Synchronous');
  field('Category', app.group);
  field('Version', pluginIntegrationVersion);
  for (const [label, url] of [
    ['Website', profile.website], ['Privacy Policy', profile.privacy], ['Terms of Service', profile.terms]
  ]) {
    const link = pluginLink('', url || profile.website, 'plugin-info-link');
    const destination = url ? label : label + ' · Visit provider website';
    link.setAttribute('aria-label', app.name + ' ' + destination);
    link.title = destination;
    link.append(outlineIcon('externalLink'));
    field(label, link);
  }
  const note = element('p', '', 'plugin-data-note');
  note.append('Adding ' + app.name + ' saves a shortcut in your workspace. Workflow examples open as editable drafts in Scout. You choose what to share before sending a message.');
  if (profile.terms && profile.privacy) {
    note.append(' For details about using ' + app.name + ', see the provider’s ',
      pluginLink('terms of service', profile.terms), ' and ', pluginLink('privacy policy', profile.privacy), '.');
  } else {
    note.append(' You can find details about the service on the ', pluginLink('provider’s website', profile.website), '.');
  }
  section.append(heading, fields, note);
  return section;
}

function renderPluginDetail(app) {
  const detail = $('plugin-detail');
  const profile = pluginProfile(app);
  const infoHeading = element('h2', 'Information');
  infoHeading.tabIndex = -1;
  const back = button('‹ All plugins', () => {
    if (!workspaceNavigation.backToList('Plugins')) navigate('Plugins');
    $('plugin-search-toggle').focus({preventScroll:true});
  }, 'plugin-detail-back');
  const intro = element('div', '', 'plugin-detail-intro');
  const identity = element('div', '', 'plugin-detail-identity');
  const titleBlock = element('div', '', 'plugin-identity');
  const title = element('h1', app.name);
  title.id = 'plugin-detail-title';
  title.tabIndex = -1;
  titleBlock.append(title, element('p', 'By Synchronous · ' + profile.tagline));
  identity.append(pluginIcon(app), titleBlock);
  intro.append(identity, pluginDetailActions(app, addedPlugins.has(app.name), infoHeading));

  const apps = element('section', '', 'plugin-detail-section');
  const appsHeading = element('h2', 'Apps');
  appsHeading.append(element('span', '1', 'plugin-app-count'));
  const row = element('div', '', 'plugin-detail-app');
  const description = element('div', '', 'plugin-identity');
  description.append(element('strong', app.name), element('span', profile.appDescription));
  const launch = pluginLink('Open app', app.url, 'plugin-launch');
  launch.append(outlineIcon('externalLink'));
  row.append(pluginIcon(app), description, launch);
  apps.append(appsHeading, row);
  detail.replaceChildren(back, intro, pluginWorkflowPreview(app), element('p', profile.overview, 'plugin-overview'),
    apps, pluginInformation(app, profile, infoHeading));
}

function catalogOptions(target, menuId, options, selected, update) {
  const menu = $(menuId);
  menu.querySelector('summary').classList.toggle('catalog-option-active', selected !== options[0]);
  $(target).replaceChildren(...options.map(option => {
    const item = button(option, () => {
      update(option);
      renderPluginCatalog();
      menu.open = false;
      menu.querySelector('summary').focus();
    });
    item.setAttribute('aria-pressed', String(option === selected));
    return item;
  }));
}

function renderPluginCatalog() {
  const toolbar = document.querySelector('#plugin-catalog .catalog-toolbar');
  if (!toolbar.querySelector('.library-button')) {
    toolbar.append(...toolbarMore('More plugin actions', [
      ['Settings',()=>openWorkspaceSettings('plugins')],
      ['Export added apps',()=>chartExportCsv('Added apps',[['App','Category'],...pluginApps.filter(app=>addedPlugins.has(app.name)).map(app=>[app.name,app.group])])]
    ]));
  }
  catalogOptions('plugin-filters', 'plugin-filter-menu', ['All apps', 'Added', ...Object.keys(pluginGroups)],
    pluginCategory, option => { pluginCategory = option; });
  catalogOptions('plugin-sorts', 'plugin-sort-menu', ['By category', 'Name A–Z', 'Name Z–A'],
    pluginSort, option => { pluginSort = option; });

  const results = $('plugin-results');
  const query = $('plugin-search').value.trim().toLowerCase();
  const key = JSON.stringify([query, pluginCategory, pluginSort]);
  if (key !== pluginResultsKey) {
    pluginResultsKey = key;
    pluginPageLimit = pluginPageSize;
  }
  const matches = pluginApps.filter(app =>
    (pluginCategory === 'All apps' || (pluginCategory === 'Added' ? addedPlugins.has(app.name) : pluginCategory === app.group)) &&
    (app.name + ' ' + app.group + ' ' + app.description).toLowerCase().includes(query));
  const grouped = pluginSort === 'By category';
  if (!grouped) {
    const order = pluginSort === 'Name Z–A' ? -1 : 1;
    matches.sort((a, b) => order * a.name.localeCompare(b.name));
  }
  const previewCategories = grouped && !query && pluginCategory === 'All apps';
  const visible = previewCategories ? matches : matches.slice(0, pluginPageLimit);
  const sections = grouped ? Object.keys(pluginGroups).map(group => [group, visible.filter(app => app.group === group)]) : [['', visible]];
  results.replaceChildren();
  for (const [group, apps] of sections) {
    if (!apps.length) continue;
    const section = element('section', '', 'plugin-section');
    const grid = element('div', '', 'plugin-grid');
    if (group) {
      const heading=element('h2');
      if (previewCategories && apps.length > 6) {
        const category=button(group,()=>{
          pluginCategory=group;
          renderPluginCatalog();
          results.querySelector('.plugin-entry').focus();
        },'plugin-category-link');
        const arrow = element('span', '›');
        arrow.setAttribute('aria-hidden', 'true');
        category.append(arrow);
        heading.append(category);
      } else heading.textContent=group;
      section.append(heading);
    }
    section.append(grid);
    for (const app of previewCategories ? apps.slice(0, 6) : apps) {
      const row = element('div','','plugin-row');
      const showDetails = () => openPluginDetail(app);
      const entry = button('', showDetails, 'plugin-entry');
      entry.append(pluginIcon(app), pluginIdentity(app));
      const account = pluginAccounts[pluginAccountKeys.get(app.name)];
      const managed = account?.configured || account?.connected ? account.connected : addedPlugins.has(app.name);
      const action = button('', managed ? showDetails : account?.configured ? () => managePluginAccount(app) : () => {
        setPluginAdded(app,true);
        results.querySelectorAll('.plugin-row-action').forEach(control=>{
          if(control.getAttribute('aria-label')==='Manage '+app.name)control.focus();
        });
      }, 'icon-button plugin-row-action');
      const label = (managed ? 'Manage ' : account?.configured ? 'Connect ' : 'Add ') + app.name;
      action.setAttribute('aria-label',label);
      action.title=label;
      action.append(outlineIcon(managed ? 'more' : 'plus'));
      row.append(entry,action);
      grid.append(row);
    }
    results.append(section);
  }
  if (!results.children.length) results.append(element('p', !query && pluginCategory === 'Added' ? 'No apps added yet.' : 'No apps match your search.', 'catalog-empty'));
  if (!previewCategories && visible.length < matches.length) {
    const next = button('Show more apps (' + visible.length + ' of ' + matches.length + ')', () => {
      pluginPageLimit += pluginPageSize;
      renderPluginCatalog();
      results.querySelectorAll('.plugin-entry')[visible.length]?.focus();
    });
    results.append(next);
  }
}

document.getElementById('plugin-search').addEventListener('input', renderPluginCatalog);
const catalogMenus = [...document.querySelectorAll('.catalog-options')];
document.addEventListener('click', event => {
  for (const menu of catalogMenus) if (!menu.contains(event.target)) menu.open = false;
});
document.addEventListener('keydown', event => {
  if (event.key !== 'Escape') return;
  for (const menu of catalogMenus) {
    if (!menu.open) continue;
    menu.open = false;
    menu.querySelector('summary').focus();
  }
});
