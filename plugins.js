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
  if (!workspaceHasServer) return;
  const request = ++pluginAccountsRequest;
  try {
    const response = await fetch('/api/accounts/status', {cache:'no-store', signal:AbortSignal.timeout(10000)});
    const accounts = response.ok ? await response.json() : {};
    if (request !== pluginAccountsRequest) return;
    const changed = [...pluginAccountKeys.values()].some(key =>
      accounts[key]?.connected !== pluginAccounts[key]?.connected ||
      accounts[key]?.configured !== pluginAccounts[key]?.configured);
    pluginAccounts = accounts;
    if(changed && selectedPlugin)renderPluginDetail(selectedPlugin);
    else if(changed && !$('plugin-catalog').hidden)renderPluginCatalog();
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
    ['Summarize a thread','Summarize the Gmail thread I paste below. List decisions, open questions, and the next follow-up.'],
    ['Draft an email reply','Draft a concise reply to the Gmail message I paste below. Acknowledge the request and give a clear next step.'],
    ['Track follow-ups','Turn the email thread I paste below into a table with action, owner, due date, and source message.']
  ],
  'Google Meet': [
    ['Write a meeting recap','Turn the Google Meet notes I paste below into a short recap with decisions, owners, and due dates.'],
    ['Plan the next meeting','Draft an agenda from the open questions in the meeting notes I paste below. Allocate time and list who should prepare each item.'],
    ['Draft a follow-up','Draft a follow-up email from the meeting notes I paste below. Include confirmed next steps and questions that need an answer.']
  ],
  'Google Drive': [['Compare documents','Compare the documents I attach from Google Drive. List agreements, conflicting details, and open questions.']],
  'Google Calendar': [['Plan the week','Use the events I paste below to flag conflicts, group meetings by project, and find two focus blocks.']],
  Slack: [['Write a handoff','Turn the Slack notes I paste below into a handoff with decisions, owners, and follow-ups.']],
  GitHub: [['Prepare release notes','Turn the pull request summaries I paste below into release notes grouped by features, fixes, and breaking changes.']],
  Figma: [['Write a design handoff','Turn the Figma review notes I paste below into an implementation checklist with states and acceptance criteria.']],
  Notion: [['Summarize project notes','Turn the Notion project notes I paste below into a brief with decisions, owners, and next steps.']]
};

function pluginExamples(app) {
  const defaults=[
    ['Prepare a handoff','Turn the '+app.name+' notes I paste below into a handoff with decisions, owners, and next steps.'],
    ['Make a checklist','Turn the '+app.name+' material I share into a checklist. Separate confirmed tasks from items that need clarification.'],
    ['Draft an update','Use the '+app.name+' material I share to draft a short team update with progress, blockers, and next steps.']
  ];
  const examples=pluginScoutExamples[app.name] || [];
  return [...examples,...defaults.slice(examples.length)];
}

function managePluginAccount(app) {
  const routes = {
    'Google Drive': () => browseCloudFiles('drive'), 'Microsoft OneDrive': () => browseCloudFiles('onedrive'),
    'Gmail': () => {activeMailbox='gmail';navigate('Email');},
    'Microsoft Outlook': () => {activeMailbox='outlook';navigate('Email');},
    'Google Calendar': () => {navigate('Calendar');calendarAccounts();},
    'Microsoft OneNote': () => {navigate('Notes');oneNoteDialog();}
  };
  if (!workspaceHasServer || !routes[app.name]) return;
  routes[app.name]();
}

function openPluginDetail(app) {
  navigate('Plugins',null,app);
  $('plugin-detail-title')?.focus();
}

function startPluginScout(prompt) {
  openAssistantThread(null);
  const composer=$('assistant-prompt');
  composer.value=prompt;
  composer.focus();
}

function renderPluginDetail(app) {
  const detail=$('plugin-detail');
  const added=addedPlugins.has(app.name);
  const accountKey=pluginAccountKeys.get(app.name);
  const account=pluginAccounts[accountKey];
  const hasAccountTools=Boolean(workspaceHasServer && accountKey);
  const identity=element('div','','plugin-detail-identity');
  const description=element('div');
  const title=element('h1',app.name);
  title.id='plugin-detail-title';
  title.tabIndex=-1;
  description.append(title,element('p',app.description));
  identity.append(pluginIcon(app),description);
  const actions=element('div','','plugin-detail-actions');
  actions.append(button('Try in Scout',()=>startPluginScout('Help me with '+app.name+'. '),'primary'),
    button(added?'Remove shortcut':'Add to workspace',()=>setPluginAdded(app,!added)));
  if(hasAccountTools)actions.append(button('Account settings',()=>managePluginAccount(app)));

  const examples=element('section','','plugin-use-cases');
  examples.append(element('h2','Try an example'));
  const rows=element('div','','plugin-example-list');
  for(const [title,prompt] of pluginExamples(app)){
    const option=button('',()=>startPluginScout(prompt),'plugin-example');
    option.setAttribute('aria-label',title+' in Scout');
    const copy=element('span',prompt,'plugin-example-prompt');
    const arrow=element('span','→','plugin-example-arrow');
    arrow.setAttribute('aria-hidden','true');
    option.append(pluginIcon(app),copy,arrow);
    rows.append(option);
  }
  examples.append(rows,element('p','Choose a prompt to edit it in Scout.'));

  const appSection=element('section','','plugin-detail-section');
  const info=element('section','','plugin-detail-section plugin-detail-info');
  const launch=element('a','Open app ↗','plugin-launch');
  launch.href=app.url;
  launch.target='_blank';
  launch.rel='noopener noreferrer';
  const appRow=element('div','','plugin-detail-app');
  appRow.append(pluginIcon(app),pluginIdentity(app),launch);
  const information=element('dl');
  for(const [label,value] of [
    ['Category',app.group],
    ['Workspace shortcut',added?'Added':'Available'],
    ['Account',account?.connected?'Connected':hasAccountTools?'Account setup available':'Opens on the provider’s site']
  ])information.append(element('dt',label),element('dd',value));
  if(app.name==='Gmail'){
    information.append(element('dt','Provider'),element('dd','Google'));
    for(const [label,url] of [['Privacy','https://policies.google.com/privacy'],['Terms','https://policies.google.com/terms']]){
      const link=element('a',label+' ↗');
      link.href=url;
      link.target='_blank';
      link.rel='noopener noreferrer';
      const value=element('dd');
      value.append(link);
      information.append(element('dt',label),value);
    }
  }
  appSection.append(element('h2','Apps'),appRow);
  info.append(element('h2','Information'),information);
  const intro=element('div','','plugin-detail-intro');
  intro.append(identity,actions);
  const back=button('‹ All plugins',()=>{
    navigate('Plugins');
    $('plugin-search').focus();
  },'plugin-detail-back');
  detail.replaceChildren(back,intro,examples,appSection,info);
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
