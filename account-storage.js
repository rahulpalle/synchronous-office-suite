// Local workspaces use browser storage. Hosted pages receive a private per-account store before this script.
const workspaceStorage = window.betaStore || window.localStorage;
const workspaceStaticPreview = window.synchronousStaticPreview === true;
const workspaceHasServer = !workspaceStaticPreview && location.protocol !== 'file:';
