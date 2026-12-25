/**
 * Outlook Ad Blocker - Manifest V3 Background Service Worker
 * Manages settings synchronization, DNR ruleset toggle, and per-tab/total blocking stats.
 */

const RULESET_ID = 'outlook_ad_rules';

const DEFAULT_SETTINGS = {
  enabled: true,
  blockInlineAds: true,
  blockSidebarAds: true,
  blockUpsellBanners: true,
  blockNetworkRequests: true,
  debugMode: false,
  customSelectors: ''
};

const DEFAULT_STATS = {
  totalBlocked: 0,
  byCategory: {
    inline: 0,
    sidebar: 0,
    upsell: 0,
    custom: 0,
    network: 0
  }
};

// Keep lightweight per-tab counts in session storage so MV3 worker restarts preserve them.
async function getTabStats(tabId) {
  if (typeof tabId !== 'number' || tabId < 0) {
    return { total: 0, inline: 0, sidebar: 0, upsell: 0, custom: 0, network: 0 };
  }
  const key = `tab_${tabId}`;
  const data = await chrome.storage.session.get(key);
  return data[key] || { total: 0, inline: 0, sidebar: 0, upsell: 0, custom: 0, network: 0 };
}

async function setTabStats(tabId, stats) {
  if (typeof tabId !== 'number' || tabId < 0) return;
  await chrome.storage.session.set({ [`tab_${tabId}`]: stats });
}

async function clearTabStats(tabId) {
  if (typeof tabId !== 'number' || tabId < 0) return;
  await chrome.storage.session.remove(`tab_${tabId}`);
}

async function getSettings() {
  const stored = await chrome.storage.sync.get(DEFAULT_SETTINGS);
  return { ...DEFAULT_SETTINGS, ...stored };
}

async function getGlobalStats() {
  const { oabStats } = await chrome.storage.local.get('oabStats');
  if (!oabStats) {
    return structuredClone(DEFAULT_STATS);
  }
  return {
    totalBlocked: oabStats.totalBlocked || 0,
    byCategory: {
      ...DEFAULT_STATS.byCategory,
      ...(oabStats.byCategory || {})
    }
  };
}

async function syncNetworkRuleset(settings) {
  if (!chrome.declarativeNetRequest?.updateEnabledRulesets) return;
  const shouldEnable = Boolean(settings.enabled && settings.blockNetworkRequests);
  try {
    await chrome.declarativeNetRequest.updateEnabledRulesets({
      enableRulesetIds: shouldEnable ? [RULESET_ID] : [],
      disableRulesetIds: shouldEnable ? [] : [RULESET_ID]
    });
  } catch (err) {
    console.warn('[OAB] Failed to update DNR ruleset:', err);
  }
}

async function updateBadgeForTab(tabId, count, enabled) {
  if (typeof tabId !== 'number' || tabId < 0) return;
  try {
    if (!enabled) {
      await chrome.action.setBadgeText({ tabId, text: 'OFF' });
      await chrome.action.setBadgeBackgroundColor({ tabId, color: '#64748B' });
      return;
    }
    const text = count > 0 ? (count > 99 ? '99+' : String(count)) : '';
    await chrome.action.setBadgeText({ tabId, text });
    await chrome.action.setBadgeBackgroundColor({ tabId, color: '#0078D4' });
  } catch {
    // Tab might have closed while updating badge.
  }
}

async function incrementStats(tabId, deltas) {
  const categories = ['inline', 'sidebar', 'upsell', 'custom', 'network'];
  let addedTotal = 0;

  const tabStats = await getTabStats(tabId);
  const globalStats = await getGlobalStats();

  for (const cat of categories) {
    const inc = Number(deltas[cat]) || 0;
    if (inc > 0) {
      tabStats[cat] = (tabStats[cat] || 0) + inc;
      globalStats.byCategory[cat] = (globalStats.byCategory[cat] || 0) + inc;
      addedTotal += inc;
    }
  }

  if (addedTotal === 0) return;

  tabStats.total = (tabStats.total || 0) + addedTotal;
  globalStats.totalBlocked = (globalStats.totalBlocked || 0) + addedTotal;

  await Promise.all([
    setTabStats(tabId, tabStats),
    chrome.storage.local.set({ oabStats: globalStats })
  ]);

  const settings = await getSettings();
  await updateBadgeForTab(tabId, tabStats.total, settings.enabled);
}

// Initialize settings and rulesets on install/update/startup
chrome.runtime.onInstalled.addListener(async () => {
  const settings = await getSettings();
  await chrome.storage.sync.set(settings);
  await syncNetworkRuleset(settings);
});

chrome.runtime.onStartup.addListener(async () => {
  const settings = await getSettings();
  await syncNetworkRuleset(settings);
});

// React to setting changes from popup or sync
chrome.storage.onChanged.addListener(async (changes, area) => {
  if (area !== 'sync') return;
  const settings = await getSettings();
  await syncNetworkRuleset(settings);

  // Refresh badges on all matching Outlook tabs
  try {
    const tabs = await chrome.tabs.query({
      url: [
        'https://outlook.live.com/*',
        'https://outlook.office.com/*',
        'https://outlook.office365.com/*',
        'https://outlook.cloud.microsoft/*'
      ]
    });
    for (const tab of tabs) {
      if (typeof tab.id === 'number') {
        const tabStats = await getTabStats(tab.id);
        await updateBadgeForTab(tab.id, tabStats.total, settings.enabled);
      }
    }
  } catch {
    // Ignore tab query issues
  }
});

// Reset per-tab stats on page navigation or tab close
chrome.tabs.onRemoved.addListener((tabId) => {
  clearTabStats(tabId);
});

chrome.tabs.onUpdated.addListener(async (tabId, changeInfo) => {
  if (changeInfo.status === 'loading') {
    await clearTabStats(tabId);
    const settings = await getSettings();
    await updateBadgeForTab(tabId, 0, settings.enabled);
  }
});

// Track network-level ad blocks when available (unpacked / feedback permission)
if (chrome.declarativeNetRequest?.onRuleMatchedDebug) {
  chrome.declarativeNetRequest.onRuleMatchedDebug.addListener((info) => {
    if (info?.rule?.rulesetId !== RULESET_ID) return;
    const tabId = info?.request?.tabId;
    incrementStats(tabId, { network: 1 });
  });
}

// Message API for content.js and popup.js
chrome.runtime.onMessage.addListener((message, sender, sendResponse) => {
  if (!message || !message.type) return false;

  if (message.type === 'OAB_REPORT_BLOCKED') {
    const tabId = sender?.tab?.id;
    const deltas = message.deltas || {};
    incrementStats(tabId, deltas).then(() => sendResponse({ ok: true }));
    return true;
  }

  if (message.type === 'OAB_SYNC_TAB_BADGE') {
    const tabId = sender?.tab?.id;
    Promise.all([getTabStats(tabId), getSettings()]).then(([tabStats, settings]) => {
      updateBadgeForTab(tabId, tabStats.total, settings.enabled);
      sendResponse({ ok: true, tabStats });
    });
    return true;
  }

  if (message.type === 'OAB_GET_STATS') {
    const tabId = message.tabId;
    Promise.all([getGlobalStats(), getTabStats(tabId), getSettings()]).then(
      ([globalStats, tabStats, settings]) => {
        sendResponse({ ok: true, globalStats, tabStats, settings });
      }
    );
    return true;
  }

  if (message.type === 'OAB_RESET_STATS') {
    const tabId = message.tabId;
    Promise.all([
      chrome.storage.local.set({ oabStats: structuredClone(DEFAULT_STATS) }),
      clearTabStats(tabId),
      getSettings()
    ]).then(async ([, , settings]) => {
      if (typeof tabId === 'number') {
        await updateBadgeForTab(tabId, 0, settings.enabled);
      }
      sendResponse({ ok: true });
    });
    return true;
  }

  return false;
});
