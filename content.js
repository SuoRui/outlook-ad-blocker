/**
 * Outlook Ad Blocker - Content Script
 * Runs at document_start on Outlook Web domains.
 * Uses non-destructive CSS attribute hiding (safe for React Virtual DOM)
 * combined with multi-signal heuristics to eliminate sidebar ads, inline mail ads,
 * and Microsoft 365 ad-free upsell banners without false positives.
 */

(() => {
  'use strict';

  const DEFAULT_SETTINGS = {
    enabled: true,
    blockInlineAds: true,
    blockSidebarAds: true,
    blockUpsellBanners: true,
    blockNetworkRequests: true,
    debugMode: false,
    customSelectors: ''
  };

  let settings = { ...DEFAULT_SETTINGS };
  let observer = null;
  let scanTimer = null;
  let periodicTimer = null;
  let pendingReport = { inline: 0, sidebar: 0, upsell: 0, custom: 0 };
  let reportTimer = null;

  // Track elements already counted in this page session so we don't double-count
  const countedElements = new WeakSet();

  // =========================================================================
  // Patterns & Dictionaries
  // =========================================================================

  const AD_BADGE_EXACT = new Set([
    'ad',
    'ads',
    '广告',
    '廣告',
    '推广',
    '推廣',
    '赞助',
    '贊助',
    'sponsored',
    'advertisement',
    'anzeige',
    'anuncio',
    'publicité',
    'annuncio',
    '広告',
    '광고',
    'reklama',
    'advertentie',
    'patrocinado'
  ]);

  const AD_DISCLOSURE_REGEX = new RegExp(
    [
      'why am i seeing this ad',
      'why this ad',
      'hide ad',
      'hide this ad',
      'report ad',
      'remove ads',
      'upgrade to remove ads',
      'go ad-free',
      'ad-free outlook',
      'microsoft advertising',
      'adchoices',
      'ad choices',
      '为什么会看到此广告',
      '为何看到此广告',
      '隐藏广告',
      '隐藏此广告',
      '去除广告',
      '移除广告',
      '关闭广告',
      '不想看到此广告',
      '广告选项',
      '了解广告'
    ].join('|'),
    'i'
  );

  const AD_URL_REGEX = new RegExp(
    [
      'doubleclick\\.net',
      'googlesyndication\\.com',
      'googleadservices\\.com',
      'adnxs\\.com',
      'bingads\\.microsoft\\.com',
      'bing\\.com/aclick',
      'bat\\.bing\\.com',
      'ads\\.microsoft\\.com',
      'ads\\.msn\\.com',
      'r\\.msn\\.com',
      'criteo\\.com',
      'pubmatic\\.com',
      'rubiconproject\\.com',
      'openx\\.net',
      'taboola\\.com',
      'outbrain\\.com',
      'amazon-adsystem\\.com',
      'adsrvr\\.org',
      'clickserve\\.dartsearch\\.net',
      '/adclick',
      'ad_provider='
    ].join('|'),
    'i'
  );

  const AD_IFRAME_REGEX = new RegExp(
    [
      'google_ads_iframe',
      'doubleclick',
      'googlesyndication',
      'adnxs',
      'bingads',
      'safeframe',
      'criteo',
      'pubmatic',
      'rubiconproject',
      'adsrvr',
      'amazon-adsystem',
      'adcontainer',
      '\\badvertisement\\b',
      '广告'
    ].join('|'),
    'i'
  );

  const AD_ATTR_TOKEN_REGEX =
    /(?:^|[\s_-])(ad|ads|adrail|adbar|owaadbar|rightrailad|nativead|admessageitem|advert|advertisement|sponsored)(?:$|[\s_-])/i;

  const UPSELL_TEXT_REGEX = new RegExp(
    [
      'upgrade to microsoft 365',
      'upgrade to remove ads',
      'upgrade account',
      'go ad-free',
      'ad-free outlook',
      'get ad-free',
      'remove ads with microsoft 365',
      'try microsoft 365',
      'get the latest premium outlook features',
      '升级到\\s*microsoft\\s*365',
      '升级\\s*microsoft\\s*365',
      '升级以去除广告',
      '升级去广告',
      '升级帐户',
      '升级账户',
      '获取\\s*outlook\\s*最新高级功能',
      '无广告\\s*outlook',
      '畅享无广告',
      '去除广告'
    ].join('|'),
    'i'
  );

  const UPSELL_HREF_REGEX = new RegExp(
    [
      'outlook\\.com/owa/\\?path=/options/premium',
      'microsoft\\.com/.*/microsoft-365/buy',
      'microsoft\\.com/.*/microsoft-365/outlook',
      'microsoft\\.com/.*/outlook-com/premium',
      'go\\.microsoft\\.com/fwlink/.*premium',
      'ocid=.*outlook.*ad',
      'adfree',
      'ad-free'
    ].join('|'),
    'i'
  );

  // =========================================================================
  // Root HTML Attribute Sync (Immediate Anti-Flicker + Instant Toggle)
  // =========================================================================

  function applyRootFlags() {
    const root = document.documentElement;
    if (!root) return;
    root.setAttribute('data-oab-enabled', String(Boolean(settings.enabled)));
    root.setAttribute('data-oab-inline', String(Boolean(settings.blockInlineAds)));
    root.setAttribute('data-oab-sidebar', String(Boolean(settings.blockSidebarAds)));
    root.setAttribute('data-oab-upsell', String(Boolean(settings.blockUpsellBanners)));
    root.setAttribute('data-oab-debug', String(Boolean(settings.debugMode)));
  }

  // Apply defaults right away at document_start to prevent flash of ads
  applyRootFlags();

  // =========================================================================
  // Safety Guards (Never hide core Outlook layout or real email panes)
  // =========================================================================

  function isProtectedElement(el) {
    if (!el || el.nodeType !== Node.ELEMENT_NODE) return true;
    const tag = el.tagName;
    if (
      tag === 'HTML' ||
      tag === 'BODY' ||
      tag === 'HEAD' ||
      tag === 'MAIN' ||
      tag === 'HEADER' ||
      tag === 'NAV' ||
      tag === 'SCRIPT' ||
      tag === 'STYLE'
    ) {
      return true;
    }

    const id = el.id || '';
    if (id === 'app' || id === 'MainModule' || id === 'owaBranding' || id === 'O365_NavHeader') {
      return true;
    }

    const role = (el.getAttribute('role') || '').toLowerCase();
    if (
      role === 'main' ||
      role === 'banner' ||
      role === 'navigation' ||
      role === 'listbox' ||
      role === 'dialog' ||
      role === 'alertdialog' ||
      role === 'menubar' ||
      role === 'toolbar'
    ) {
      return true;
    }

    const ariaLabel = (el.getAttribute('aria-label') || '').toLowerCase();
    if (
      ariaLabel.includes('reading pane') ||
      ariaLabel.includes('阅读窗格') ||
      ariaLabel.includes('message body') ||
      ariaLabel.includes('邮件正文') ||
      ariaLabel.includes('navigation pane') ||
      ariaLabel.includes('导航窗格') ||
      ariaLabel.includes('folder pane') ||
      ariaLabel.includes('文件夹窗格') ||
      ariaLabel.includes('message list') ||
      ariaLabel.includes('邮件列表') ||
      ariaLabel.includes('消息列表')
    ) {
      return true;
    }

    // Never hide any container holding an active mail composer or multiple real conversations
    if (el.querySelector('[contenteditable="true"], [role="main"], [role="listbox"], [role="navigation"]')) {
      return true;
    }

    const realConversations = el.querySelectorAll('[data-convid]');
    if (realConversations.length >= 2) {
      return true;
    }

    return false;
  }

  // =========================================================================
  // Tagging & Reporting Helpers
  // =========================================================================

  function queueReport(category) {
    if (!pendingReport[category] && pendingReport[category] !== 0) return;
    pendingReport[category] += 1;
    if (reportTimer) return;
    reportTimer = setTimeout(() => {
      const deltas = { ...pendingReport };
      pendingReport = { inline: 0, sidebar: 0, upsell: 0, custom: 0 };
      reportTimer = null;
      try {
        chrome.runtime.sendMessage({ type: 'OAB_REPORT_BLOCKED', deltas });
      } catch {
        // Extension context might be invalidated after reload
      }
    }, 400);
  }

  function hideElement(el, category, reason) {
    if (!el || isProtectedElement(el)) return false;

    // Avoid double-marking if an ancestor is already hidden by us
    if (el.parentElement && el.parentElement.closest('[data-oab-hidden="true"]')) {
      return false;
    }

    const alreadyHidden = el.getAttribute('data-oab-hidden') === 'true';
    el.setAttribute('data-oab-hidden', 'true');
    el.setAttribute('data-oab-category', category);
    el.setAttribute('data-oab-reason', reason);

    if (!countedElements.has(el)) {
      countedElements.add(el);
      queueReport(category);
    }

    return !alreadyHidden;
  }

  function clearHiddenByCategory(category) {
    const selector = category
      ? `[data-oab-hidden="true"][data-oab-category="${category}"]`
      : '[data-oab-hidden="true"]';
    const nodes = document.querySelectorAll(selector);
    for (const node of nodes) {
      node.removeAttribute('data-oab-hidden');
      node.removeAttribute('data-oab-category');
      node.removeAttribute('data-oab-reason');
    }
  }

  // =========================================================================
  // 1. Sidebar & Right-Rail Ad Detection
  // =========================================================================

  function findAdRailContainer(startEl) {
    let target = startEl;
    let current = startEl.parentElement;
    const viewportWidth = window.innerWidth || 1280;

    for (let depth = 0; depth < 7 && current; depth++) {
      if (isProtectedElement(current)) break;

      const rect = current.getBoundingClientRect();
      // Stop climbing if the container becomes too wide (likely the whole app layout)
      if (rect.width > Math.min(400, viewportWidth * 0.45)) {
        break;
      }

      // Stop if climbing encounters real email items or interactive search/composer inputs
      if (current.querySelector('[data-convid], input[type="search"], [role="textbox"]')) {
        break;
      }

      // Check sibling structure: if parent is a flex row hosting the main pane + right rail,
      // then `current` itself is likely the right rail wrapper.
      const parent = current.parentElement;
      if (parent && parent.children.length >= 2) {
        const parentRect = parent.getBoundingClientRect();
        if (parentRect.width > viewportWidth * 0.6 && rect.width <= 380 && rect.width >= 40) {
          target = current;
          // If this container sits at the right edge of the viewport, we found the exact rail!
          if (rect.right >= viewportWidth - 28) {
            return target;
          }
        }
      }

      // If parent only wraps this single visible child, climb safely
      const visibleSiblings = Array.from(current.children).filter((child) => {
        const style = window.getComputedStyle(child);
        return style.display !== 'none' && style.visibility !== 'hidden';
      });
      if (visibleSiblings.length <= 2 && rect.width <= 380) {
        target = current;
      }

      current = current.parentElement;
    }

    return target;
  }

  function scanSidebarAds() {
    if (!settings.blockSidebarAds) return;

    // A. Known ad iframes
    const iframes = document.querySelectorAll('iframe');
    for (const iframe of iframes) {
      if (iframe.closest('[data-oab-hidden="true"]')) continue;
      const meta = [
        iframe.src || '',
        iframe.id || '',
        iframe.name || '',
        iframe.title || '',
        iframe.getAttribute('aria-label') || ''
      ].join(' ');

      if (AD_IFRAME_REGEX.test(meta)) {
        const container = findAdRailContainer(iframe);
        hideElement(container, 'sidebar', '侧栏广告 iframe');
      }
    }

    // B. Explicit ad container selectors
    const explicitSelectors = [
      '[aria-label="Advertisement"]',
      '[aria-label="广告"]',
      '[aria-label*="AdChoices" i]',
      '[data-app-section="AdRail"]',
      '[data-app-section="RightRailAd"]',
      '[id^="owaadbar"]',
      '.owa-ad-container'
    ];
    const explicitNodes = document.querySelectorAll(explicitSelectors.join(','));
    for (const node of explicitNodes) {
      if (node.closest('[data-oab-hidden="true"]')) continue;
      // Don't misclassify an inline message ad as sidebar if it's inside listbox
      if (node.closest('[role="listbox"]')) continue;
      const container = findAdRailContainer(node);
      hideElement(container, 'sidebar', '右侧广告栏');
    }

    // C. Heuristic: right-edge narrow rail containing ad disclosure or upgrade-to-remove-ads links
    const viewportWidth = window.innerWidth || 1280;
    if (viewportWidth >= 800) {
      const candidates = document.querySelectorAll('aside, [role="complementary"], div');
      for (const el of candidates) {
        if (el.getAttribute('data-oab-hidden') === 'true') continue;
        if (el.closest('[data-oab-hidden="true"]')) continue;
        if (el.children.length === 0 || el.children.length > 8) continue;

        const rect = el.getBoundingClientRect();
        if (
          rect.width < 120 ||
          rect.width > 360 ||
          rect.height < 220 ||
          rect.right < viewportWidth - 24
        ) {
          continue;
        }

        if (isProtectedElement(el)) continue;

        // Check if this right-edge panel has clear ad signals
        const hasAdLink = Boolean(
          Array.from(el.querySelectorAll('a[href]')).some(
            (a) => AD_URL_REGEX.test(a.href) || UPSELL_HREF_REGEX.test(a.href)
          )
        );
        const text = (el.innerText || '').trim();
        const hasDisclosure = text.length > 0 && text.length < 600 && AD_DISCLOSURE_REGEX.test(text);
        const hasDataAdAttr =
          AD_ATTR_TOKEN_REGEX.test(el.getAttribute('data-app-section') || '') ||
          AD_ATTR_TOKEN_REGEX.test(el.getAttribute('data-testid') || '') ||
          AD_ATTR_TOKEN_REGEX.test(el.getAttribute('aria-label') || '');

        if (hasDataAdAttr || (hasAdLink && hasDisclosure)) {
          const container = findAdRailContainer(el);
          hideElement(container, 'sidebar', '右侧广告容器');
        }
      }
    }
  }

  // =========================================================================
  // 2. Inline Native Mail Ad Detection (Top-of-Inbox Fake Emails)
  // =========================================================================

  function isInsideReadingPane(el) {
    return Boolean(
      el.closest(
        [
          '[aria-label*="Reading Pane" i]',
          '[aria-label*="阅读窗格"]',
          '[aria-label*="Message body" i]',
          '[aria-label*="邮件正文"]',
          '[aria-label*="邮件内容"]',
          '[role="document"]',
          '[contenteditable="true"]'
        ].join(',')
      )
    );
  }

  function findAdBadgeNode(container) {
    const candidates = container.querySelectorAll('span, div, i, label, p, b, strong');
    for (const node of candidates) {
      if (node.childElementCount > 1) continue;
      const text = (node.textContent || '').trim();
      if (!text || text.length > 16) continue;

      if (AD_BADGE_EXACT.has(text.toLowerCase())) {
        return node;
      }
    }
    return null;
  }

  function isSingleNodeStyledAsBadge(el) {
    try {
      const rect = el.getBoundingClientRect();
      if (rect.width <= 0 || rect.height <= 0 || rect.width > 110 || rect.height > 36) {
        return false;
      }
      const style = window.getComputedStyle(el);
      const borderWidth =
        (parseFloat(style.borderTopWidth) || 0) +
        (parseFloat(style.borderRightWidth) || 0) +
        (parseFloat(style.borderBottomWidth) || 0) +
        (parseFloat(style.borderLeftWidth) || 0);
      const hasBorder = borderWidth > 0 && style.borderTopStyle !== 'none';
      const hasOutline = (parseFloat(style.outlineWidth) || 0) > 0 && style.outlineStyle !== 'none';
      const hasShadow = Boolean(style.boxShadow && style.boxShadow !== 'none');
      const bg = style.backgroundColor || '';
      const hasBg = bg !== '' && bg !== 'rgba(0, 0, 0, 0)' && bg !== 'transparent';
      const radius = parseFloat(style.borderTopLeftRadius) || 0;
      const fontSize = parseFloat(style.fontSize) || 14;

      return (hasBorder || hasOutline || hasShadow || (hasBg && radius > 0)) && fontSize <= 14;
    } catch {
      return false;
    }
  }

  // Check both the text node itself and up to 2 tight wrapper ancestors
  // (Fluent UI often puts the rounded border on the wrapper div around the span)
  function hasVisualBadgeStyle(node) {
    let cur = node;
    for (let depth = 0; depth < 3 && cur; depth++) {
      if (isSingleNodeStyledAsBadge(cur)) {
        return true;
      }
      // Stop climbing if wrapper gets wider than a badge
      const rect = cur.getBoundingClientRect();
      if (rect.width > 120 || rect.height > 40) break;
      cur = cur.parentElement;
    }
    return false;
  }

  function hasVerticallyStackedSiblings(container) {
    const blocks = [];
    for (const child of container.children) {
      const style = window.getComputedStyle(child);
      if (style.display === 'none' || style.visibility === 'hidden') continue;
      const r = child.getBoundingClientRect();
      if (r.width >= 80 && r.height >= 24) {
        blocks.push(r);
      }
    }
    if (blocks.length < 2) return false;

    // Check if any two substantial children are stacked vertically (e.g. ad row + next email row,
    // or folder header + ad row) rather than side-by-side (e.g. avatar + text column).
    for (let i = 0; i < blocks.length; i++) {
      for (let j = i + 1; j < blocks.length; j++) {
        const a = blocks[i];
        const b = blocks[j];
        if (b.top >= a.bottom - 4 || a.top >= b.bottom - 4) {
          return true;
        }
      }
    }
    return false;
  }

  function findInlineAdRowContainer(badgeEl) {
    let bestRow = null;
    let cur = badgeEl.parentElement;
    const viewportWidth = window.innerWidth || 1280;
    const maxRowWidth = Math.min(820, viewportWidth * 0.72);

    for (let depth = 0; depth < 16 && cur; depth++) {
      if (isProtectedElement(cur)) break;

      const rect = cur.getBoundingClientRect();
      // Stop if we climbed into a tall list container or full-width page wrapper
      if (rect.height > 200 || rect.width > maxRowWidth) break;

      const convCount = cur.querySelectorAll('[data-convid]').length;
      const optionCount = cur.querySelectorAll('[role="option"], [role="listitem"]').length;
      if (convCount > 1 || optionCount > 1) break;

      const textLen = (cur.innerText || '').trim().length;
      if (textLen > 400) break;

      const role = (cur.getAttribute('role') || '').toLowerCase();
      const isRowSized = rect.width >= 160 && rect.height >= 44 && rect.height <= 195;
      const isSemanticRow =
        role === 'option' ||
        role === 'listitem' ||
        role === 'row' ||
        cur.hasAttribute('data-convid') ||
        cur.hasAttribute('data-animatable') ||
        cur.getAttribute('data-testid') === 'AdMessageItem';

      if (isRowSized) {
        if (!bestRow) {
          bestRow = cur;
        } else {
          // Once we already have a row-sized element, stop climbing if this parent stacks
          // multiple rows vertically (like [header] + [adRow] or [adRow] + [nextEmail]).
          if (hasVerticallyStackedSiblings(cur)) {
            break;
          }

          const bestRect = bestRow.getBoundingClientRect();
          const heightGrow = rect.height - bestRect.height;

          // Allow widening horizontally to absorb left avatar column + unread bar,
          // and allow thin single-row wrappers whose height stays within a single row.
          if (isSemanticRow || (heightGrow <= 40 && rect.height <= 195)) {
            bestRow = cur;
          }
        }
      }

      cur = cur.parentElement;
    }

    if (!bestRow) return null;
    const textLen = (bestRow.innerText || '').trim().length;
    if (textLen > 400) return null;
    return bestRow;
  }

  function isInlineMailAd(item) {
    if (!item || isProtectedElement(item)) return null;

    // Signal 1: Explicit native ad attributes
    const testId = item.getAttribute('data-testid') || '';
    const appSection = item.getAttribute('data-app-section') || '';
    const ariaLabel = (item.getAttribute('aria-label') || '').trim();

    if (
      testId === 'AdMessageItem' ||
      appSection === 'NativeAd' ||
      /^(ad|广告|sponsored)\b/i.test(ariaLabel) ||
      AD_DISCLOSURE_REGEX.test(ariaLabel)
    ) {
      return '邮件列表原生广告';
    }

    // Signal 2: Direct ad disclosure/action controls inside the item
    const interactiveEls = item.querySelectorAll('button, a, [role="button"]');
    for (const ctrl of interactiveEls) {
      const label = [
        ctrl.getAttribute('aria-label') || '',
        ctrl.getAttribute('title') || '',
        (ctrl.textContent || '').trim()
      ].join(' ');
      if (AD_DISCLOSURE_REGEX.test(label)) {
        return '原生广告操作栏';
      }
      if (ctrl.tagName === 'A' && ctrl.href && AD_URL_REGEX.test(ctrl.href)) {
        return '原生广告外链';
      }
    }

    // Signal 3: Embedded ad iframe inside a list row
    const iframe = item.querySelector('iframe');
    if (iframe) {
      const meta = `${iframe.src || ''} ${iframe.id || ''} ${iframe.title || ''}`;
      if (AD_IFRAME_REGEX.test(meta)) {
        return '列表内嵌广告';
      }
    }

    // Signal 4: Dedicated "Ad / 广告 / Sponsored" badge + structural corroboration
    // (Prevents false positives on legitimate emails whose subject/body mentions "Ad" or "广告")
    const badgeNode = findAdBadgeNode(item);
    if (badgeNode) {
      const badgeLooksLikePill = hasVisualBadgeStyle(badgeNode);
      // A bordered/pill-styled standalone "广告" / "Ad" badge in a mail row is definitive
      if (badgeLooksLikePill) {
        return '邮件列表广告徽章';
      }

      const convId = item.getAttribute('data-convid');
      const hasRealConvId = Boolean(convId && !AD_ATTR_TOKEN_REGEX.test(convId));
      const itemText = (item.innerText || '').trim();
      const hasDisclosureText = AD_DISCLOSURE_REGEX.test(itemText) || UPSELL_TEXT_REGEX.test(itemText);

      if (!hasRealConvId || hasDisclosureText) {
        return '伪装邮件广告';
      }
    }

    return null;
  }

  // Bottom-up scan: find standalone styled "广告" / "Ad" badges anywhere outside the reading pane,
  // independent of Outlook's changing container roles or localized aria-labels.
  function scanInlineAdsByBadge() {
    const nodes = document.body.querySelectorAll('span, div, i, label, p');
    for (const node of nodes) {
      // Ultra-fast text pre-filter before any DOM geometry or style calls
      if (node.childElementCount > 1) continue;
      const rawText = node.textContent;
      const aria = (node.getAttribute('aria-label') || '').trim();
      const text = rawText && rawText.length <= 24 ? rawText.trim() : '';

      const isBadgeText = Boolean(text && text.length <= 16 && AD_BADGE_EXACT.has(text.toLowerCase()));
      const isBadgeAria = Boolean(aria && aria.length <= 16 && AD_BADGE_EXACT.has(aria.toLowerCase()));
      const isOutlookUpsellSubtitle = Boolean(
        text &&
          text.length <= 40 &&
          /^(升级帐户|升级账户|upgrade account|获取\s*outlook\s*最新高级功能|get the latest premium outlook features)$/i.test(
            text
          )
      );

      if (!isBadgeText && !isBadgeAria && !isOutlookUpsellSubtitle) continue;

      if (node.closest('[data-oab-hidden="true"]')) continue;
      if (isInsideReadingPane(node)) continue;

      const row = findInlineAdRowContainer(node);
      if (!row) continue;

      if (isOutlookUpsellSubtitle) {
        const rowText = (row.innerText || '').trim();
        if (/microsoft\s*outlook|广告|\bad\b/i.test(rowText)) {
          hideElement(row, 'inline', 'Outlook 升级广告');
        }
        continue;
      }

      const styledBadge = hasVisualBadgeStyle(node);
      if (styledBadge) {
        hideElement(row, 'inline', '邮件列表广告徽章');
        continue;
      }

      // Fallback when badge border isn't detected (e.g. theme override): corroborate with row text
      const rowText = (row.innerText || '').trim();
      if (AD_DISCLOSURE_REGEX.test(rowText) || UPSELL_TEXT_REGEX.test(rowText)) {
        hideElement(row, 'inline', 'Outlook 推广邮件广告');
      }
    }
  }

  function scanInlineAds() {
    if (!settings.blockInlineAds) return;

    // 1. Explicit native ad elements anywhere in the message list
    const explicitAds = document.querySelectorAll(
      '[data-testid="AdMessageItem"], [data-app-section="NativeAd"], .native-ad-container'
    );
    for (const el of explicitAds) {
      hideElement(el, 'inline', '原生广告节点');
    }

    // 2. Bottom-up visual badge scan (works regardless of localized aria-label / role changes)
    scanInlineAdsByBadge();

    // 3. Top-down scan inside known mail list containers
    const listRoots = document.querySelectorAll(
      [
        '[role="listbox"]',
        '[role="list"]',
        '[data-app-section="MessageList"]',
        '[aria-label*="Message list" i]',
        '[aria-label*="邮件列表"]',
        '[aria-label*="消息列表"]'
      ].join(',')
    );

    const visited = new Set();

    for (const root of listRoots) {
      if (isInsideReadingPane(root)) continue;

      const items = root.querySelectorAll(
        '[role="option"], [role="listitem"], [role="row"], [data-animatable="true"], [tabindex="-1"], [tabindex="0"]'
      );
      for (const item of items) {
        if (visited.has(item)) continue;
        visited.add(item);

        if (item.getAttribute('data-oab-hidden') === 'true') continue;
        if (item.closest('[data-oab-hidden="true"]')) continue;

        const rect = item.getBoundingClientRect();
        if (rect.width < 160 || rect.height < 36 || rect.height > 260) continue;

        const reason = isInlineMailAd(item);
        if (reason) {
          hideElement(item, 'inline', reason);
        }
      }

      // Also inspect direct top-level non-option cards rendered right above the message list
      const directCards = root.querySelectorAll(':scope > div');
      for (let i = 0; i < Math.min(directCards.length, 6); i++) {
        const card = directCards[i];
        if (card.getAttribute('data-oab-hidden') === 'true') continue;
        if (card.querySelector('[data-convid]')) continue;

        const rect = card.getBoundingClientRect();
        if (rect.width < 160 || rect.height < 36 || rect.height > 220) continue;

        const reason = isInlineMailAd(card);
        if (reason) {
          hideElement(card, 'inline', reason);
        }
      }
    }
  }

  // =========================================================================
  // 3. Microsoft 365 / Ad-Free Upsell Banner Detection
  // =========================================================================

  function findUpsellContainer(el) {
    let target = el;
    let current = el.parentElement;

    for (let depth = 0; depth < 5 && current; depth++) {
      if (isProtectedElement(current)) break;
      const rect = current.getBoundingClientRect();
      // Keep within reasonable banner/card dimensions so we never hide whole sidebars or headers
      if (rect.height > 220 || rect.height === 0) break;
      if (current.querySelector('[role="tree"], [role="listbox"], [data-convid], input[type="search"]')) {
        break;
      }

      // If parent only has the upsell text and a dismiss/upgrade button, climb to hide the full card
      const textLen = (current.innerText || '').trim().length;
      if (textLen > 0 && textLen <= 220) {
        target = current;
      } else {
        break;
      }

      current = current.parentElement;
    }

    return target;
  }

  function scanUpsellBanners() {
    if (!settings.blockUpsellBanners) return;

    // A. Explicit upsell elements
    const explicitUpsells = document.querySelectorAll(
      '[data-app-section="UpsellBanner"], [data-testid="UpsellBanner"], [aria-label*="Ad-free Outlook" i]'
    );
    for (const el of explicitUpsells) {
      hideElement(el, 'upsell', '推广横幅');
    }

    // B. Links & buttons advertising Microsoft 365 / Go Ad-Free
    const triggers = document.querySelectorAll('a[href], button, [role="button"]');
    for (const el of triggers) {
      if (el.closest('[data-oab-hidden="true"]')) continue;
      // Do not hide links inside an actual email body the user is reading
      if (el.closest('[aria-label*="Message body" i], [aria-label*="邮件正文"], [role="document"]')) {
        continue;
      }

      const href = el.tagName === 'A' ? el.href || '' : '';
      const label = [
        el.getAttribute('aria-label') || '',
        el.getAttribute('title') || '',
        (el.textContent || '').trim()
      ].join(' ');

      const matchesHref = href && UPSELL_HREF_REGEX.test(href);
      const matchesText = label.length <= 160 && UPSELL_TEXT_REGEX.test(label);

      if (matchesHref || matchesText) {
        const container = findUpsellContainer(el);
        hideElement(container, 'upsell', 'Microsoft 365 推广');
      }
    }
  }

  // =========================================================================
  // 4. User Custom CSS Selectors
  // =========================================================================

  function scanCustomSelectors() {
    const raw = (settings.customSelectors || '').trim();
    if (!raw) return;

    const lines = raw
      .split(/\r?\n/)
      .map((line) => line.trim())
      .filter((line) => line && !line.startsWith('#') && !line.startsWith('//'));

    for (const selector of lines) {
      try {
        const matches = document.querySelectorAll(selector);
        for (const el of matches) {
          hideElement(el, 'custom', '自定义规则');
        }
      } catch {
        // Ignore invalid user selector syntax
      }
    }
  }

  // =========================================================================
  // Orchestrator & MutationObserver
  // =========================================================================

  function runScan() {
    if (!settings.enabled || !document.body) return;
    scanSidebarAds();
    scanInlineAds();
    scanUpsellBanners();
    scanCustomSelectors();
  }

  function scheduleScan() {
    if (!settings.enabled) return;
    if (scanTimer) return;
    scanTimer = setTimeout(() => {
      scanTimer = null;
      requestAnimationFrame(runScan);
    }, 120);
  }

  function startObserver() {
    if (observer) return;
    observer = new MutationObserver((mutations) => {
      if (!settings.enabled) return;
      for (const m of mutations) {
        if (m.addedNodes && m.addedNodes.length > 0) {
          scheduleScan();
          return;
        }
      }
    });
    observer.observe(document.documentElement, {
      childList: true,
      subtree: true
    });

    // Low-frequency fallback scan for virtualized list updates & SPA transitions
    if (!periodicTimer) {
      periodicTimer = setInterval(() => {
        if (settings.enabled && document.visibilityState === 'visible') {
          runScan();
        }
      }, 2500);
    }
  }

  function reconcileSettings(newSettings) {
    const prev = settings;
    settings = { ...DEFAULT_SETTINGS, ...newSettings };
    applyRootFlags();

    if (!settings.enabled) {
      clearHiddenByCategory(null);
      return;
    }

    if (prev.blockInlineAds && !settings.blockInlineAds) clearHiddenByCategory('inline');
    if (prev.blockSidebarAds && !settings.blockSidebarAds) clearHiddenByCategory('sidebar');
    if (prev.blockUpsellBanners && !settings.blockUpsellBanners) clearHiddenByCategory('upsell');
    if (prev.customSelectors !== settings.customSelectors) clearHiddenByCategory('custom');

    runScan();
  }

  // Load saved settings from chrome.storage.sync
  chrome.storage.sync.get(DEFAULT_SETTINGS, (stored) => {
    reconcileSettings(stored || DEFAULT_SETTINGS);
    try {
      chrome.runtime.sendMessage({ type: 'OAB_SYNC_TAB_BADGE' });
    } catch {
      // Ignore if worker isn't ready
    }
  });

  // React immediately when user toggles options in popup
  chrome.storage.onChanged.addListener((changes, area) => {
    if (area !== 'sync') return;
    const updated = { ...settings };
    for (const [key, change] of Object.entries(changes)) {
      updated[key] = change.newValue;
    }
    reconcileSettings(updated);
  });

  // Also respond to explicit rescan commands from popup
  chrome.runtime.onMessage.addListener((message, _sender, sendResponse) => {
    if (message?.type === 'OAB_RESCAN') {
      runScan();
      sendResponse({ ok: true });
      return true;
    }
    return false;
  });

  // Boot observer once DOM is ready
  if (document.readyState === 'loading') {
    document.addEventListener(
      'DOMContentLoaded',
      () => {
        startObserver();
        runScan();
      },
      { once: true }
    );
  } else {
    startObserver();
    runScan();
  }

  window.addEventListener('resize', scheduleScan, { passive: true });
})();
