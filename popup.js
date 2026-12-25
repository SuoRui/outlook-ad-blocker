(() => {
  'use strict';

  const OUTLOOK_HOST_REGEX =
    /^https:\/\/outlook\.(live\.com|office\.com|office365\.com|cloud\.microsoft)\//i;

  const els = {
    toggleEnabled: document.getElementById('toggleEnabled'),
    toggleInline: document.getElementById('toggleInline'),
    toggleSidebar: document.getElementById('toggleSidebar'),
    toggleUpsell: document.getElementById('toggleUpsell'),
    toggleNetwork: document.getElementById('toggleNetwork'),
    toggleDebug: document.getElementById('toggleDebug'),
    customSelectors: document.getElementById('customSelectors'),
    btnSaveCustom: document.getElementById('btnSaveCustom'),
    btnRescan: document.getElementById('btnRescan'),
    btnResetStats: document.getElementById('btnResetStats'),
    saveHint: document.getElementById('saveHint'),
    statusText: document.getElementById('statusText'),
    optionList: document.getElementById('optionList'),
    tabBlockedCount: document.getElementById('tabBlockedCount'),
    totalBlockedCount: document.getElementById('totalBlockedCount'),
    pageIndicator: document.getElementById('pageIndicator')
  };

  let activeTabId = null;
  let isOutlookTab = false;

  function renderUI(settings, tabStats, globalStats) {
    els.toggleEnabled.checked = Boolean(settings.enabled);
    els.toggleInline.checked = Boolean(settings.blockInlineAds);
    els.toggleSidebar.checked = Boolean(settings.blockSidebarAds);
    els.toggleUpsell.checked = Boolean(settings.blockUpsellBanners);
    els.toggleNetwork.checked = Boolean(settings.blockNetworkRequests);
    els.toggleDebug.checked = Boolean(settings.debugMode);
    els.customSelectors.value = settings.customSelectors || '';

    if (settings.enabled) {
      els.statusText.textContent = settings.debugMode ? '调试高亮模式运行中' : '已开启防护';
      els.statusText.classList.remove('is-off');
      els.optionList.classList.remove('is-disabled');
    } else {
      els.statusText.textContent = '已暂停屏蔽';
      els.statusText.classList.add('is-off');
      els.optionList.classList.add('is-disabled');
    }

    els.tabBlockedCount.textContent = String(tabStats?.total || 0);
    els.totalBlockedCount.textContent = String(globalStats?.totalBlocked || 0);

    if (isOutlookTab) {
      els.pageIndicator.textContent = '● 当前位于 Outlook 页面';
      els.pageIndicator.classList.add('is-outlook');
      els.btnRescan.disabled = false;
    } else {
      els.pageIndicator.textContent = '○ 当前非 Outlook 页面';
      els.pageIndicator.classList.remove('is-outlook');
      els.btnRescan.disabled = true;
    }
  }

  async function refresh() {
    const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
    activeTabId = tab?.id ?? null;
    isOutlookTab = Boolean(tab?.url && OUTLOOK_HOST_REGEX.test(tab.url));

    const resp = await chrome.runtime.sendMessage({
      type: 'OAB_GET_STATS',
      tabId: activeTabId
    });

    if (resp?.ok) {
      renderUI(resp.settings, resp.tabStats, resp.globalStats);
    }
  }

  async function updateSetting(patch) {
    await chrome.storage.sync.set(patch);
    await refresh();
  }

  els.toggleEnabled.addEventListener('change', (e) => {
    updateSetting({ enabled: e.target.checked });
  });

  els.toggleInline.addEventListener('change', (e) => {
    updateSetting({ blockInlineAds: e.target.checked });
  });

  els.toggleSidebar.addEventListener('change', (e) => {
    updateSetting({ blockSidebarAds: e.target.checked });
  });

  els.toggleUpsell.addEventListener('change', (e) => {
    updateSetting({ blockUpsellBanners: e.target.checked });
  });

  els.toggleNetwork.addEventListener('change', (e) => {
    updateSetting({ blockNetworkRequests: e.target.checked });
  });

  els.toggleDebug.addEventListener('change', (e) => {
    updateSetting({ debugMode: e.target.checked });
  });

  els.btnSaveCustom.addEventListener('click', async () => {
    await updateSetting({ customSelectors: els.customSelectors.value });
    els.saveHint.textContent = '已保存并应用';
    setTimeout(() => {
      els.saveHint.textContent = '';
    }, 1800);
  });

  els.btnRescan.addEventListener('click', async () => {
    if (!isOutlookTab || activeTabId === null) return;
    try {
      await chrome.tabs.sendMessage(activeTabId, { type: 'OAB_RESCAN' });
      setTimeout(refresh, 300);
    } catch {
      // Content script might not be attached yet (e.g. tab loaded before extension install)
      els.pageIndicator.textContent = '请刷新 Outlook 页面使插件生效';
      els.pageIndicator.classList.remove('is-outlook');
    }
  });

  els.btnResetStats.addEventListener('click', async () => {
    await chrome.runtime.sendMessage({
      type: 'OAB_RESET_STATS',
      tabId: activeTabId
    });
    await refresh();
  });

  refresh();
})();
