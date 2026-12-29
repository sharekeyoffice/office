// wrapper-mount.js — constructs the editor via DocsAPI.DocEditor and bridges
// the host main app to the editor via wrapper-postmessage.js.
//
// Lifecycle:
//   1. boot() runs on DOMContentLoaded.
//   2. Always constructs the editor with editorConfig.mode='edit' and
//      permissions.edit=true. Security is enforced dynamically: until the
//      main app sends `set-mode: edit` (which it does only AFTER acquiring
//      the server-side lock), we apply `asc_setRestriction(View)` to keep
//      the document read-only. URL fiddling can't grant edit privileges
//      because the main app remains the sole source of truth for mode.
//   3. After DocsAPI's `onAppReady`, we cache the iframe's internal api
//      reference (DE/SSE/PE.getController('Viewport').getApi()) and apply
//      the pending restriction.
//   4. Mode toggles after open use `asc_setRestriction(None|View)` directly —
//      NO destroy, NO reconstruct, NO host re-send of bytes. Scroll/cursor/
//      undo are preserved across the toggle.
//   5. The native "Editing/Viewing" dropdown is hidden permanently in
//      favor of our own Edit button, which we INJECT INTO the iframe header
//      after onAppReady (mountHeaderControls; approach B), since the native
//      dropdown only exists for the word editor. Our button posts
//      `request-edit-mode` / `mode-changed` to the host so the main app can
//      acquire/release its lock — uniform across word/cell/slide. The
//      `asc_onChangeRestrictions` callback stays wired as a safety net for
//      any other code path that might flip restrictions on us.
//   6. Host sends `{type:'load', bytes, fileName}` → WrapperPostMessage runs
//      x2t-bridge → Editor.bin → editor.openDocument(buffer).
//   7. On DocsAPI's `onDocumentReady`, we send `opened` to the host.
//
// State machine:
//   currentMode: 'view' | 'edit' — last mode that was applied/confirmed.
//   lockHolder:  null | { userId?, userName, isSelf? } — when set, the edit
//                lock is held; `isSelf` true ⇒ held by the current user (e.g.
//                from another tab). Drives the in-header "editing" label.
/* jshint -W106 */
/* jshint -W003 */
/* jshint -W104 */
/* jshint -W119 */
(function () {
  'use strict';

  function getQueryParam(name) {
    var match = new RegExp('[?&]' + name + '=([^&]*)').exec(window.location.search);
    return match ? decodeURIComponent(match[1]) : null;
  }

  function log() {
    if (window.console) {
      console.log.apply(console, ['[wrapper-mount]'].concat([].slice.call(arguments)));
    }
  }

  function boot() {
    var type = getQueryParam('type') || 'word';

    if (typeof window.DocsAPI === 'undefined' || typeof window.DocsAPI.DocEditor !== 'function') {
      document.body.innerHTML = '<p class="wrapper-startup-message">' +
        'DocsAPI not loaded.</p>';
      return;
    }
    if (typeof window.WrapperPostMessage !== 'function') {
      document.body.innerHTML = '<p class="wrapper-startup-message">' +
        'wrapper-postmessage.js not loaded.</p>';
      return;
    }

    // Standalone mode: when edit.html is opened directly (no window.opener
    // from a host page), there's nobody to send us a `load` postMessage.
    // Detect that and auto-load a test fixture so the user sees the editor
    // working immediately. This is the dev-friendly path; production hosts
    // will always have an opener.
    // "Standalone" = the wrapper page was visited directly with no host on
    // either side (no `window.open` opener AND no parent iframe wrapping
    // us). Embed-via-iframe hosts have `window.parent !== window` even
    // though `window.opener` is null, so checking opener alone wrongly
    // pulls a test fixture in when the host is just a few ms slow to send
    // its `load` postMessage.
    var hasOpener = !!(window.opener && window.opener !== window);
    var hasParent = !!(window.parent && window.parent !== window);
    // A reloaded bridge editor must await its real document, never a demo fixture
    var isStandalone = !hasOpener && !hasParent && !window.SK_DESKTOP_TRANSPORT && !window.officeEditorContext;
    // Pick the fixture matching the editor type so the standalone smoke test
    // exercises the cascade for the right document family.
    var fixtureExt = type === 'cell' ? 'xlsx' : (type === 'slide' ? 'pptx' : 'docx');
    var fixtureUrl = '/test-fixtures/sample.' + fixtureExt;

    // ── State ───────────────────────────────────────────────────────────
    var currentMode    = 'view';   // host promotes via set-mode after acquiring lock
    var lockHolder     = null;     // { userId?, userName } when held by someone else
    var editorInstance = null;
    var pm             = null;     // WrapperPostMessage — lives for the page lifetime
    var events;                    // declared below; closed over by constructEditor
    var headerLogoTooltip = null;
    var headerEditTooltip = null;
    var headerDownloadTooltip = null;
    var headerSaveTooltip = null;
    var headerPrintTooltip = null;
    var headerEditBtn  = null;     // our Edit button injected into the iframe header
                                   // (approach B); null until mountHeaderControls runs
    var headerSaveBtn  = null;     // our Save (diskette) button, same approach
    var headerDownloadBtn = null;
    var headerPrintBtn = null;
    var isPreparingPrint = false;
    var isPrintReady = false;
    var printDocumentVersion = 0;
    var headerMainAppBtn = null;   // "Main App" button in the header-right area
    var editorLayoutState = null;
    var headerEditingLabel = null; // our "<who> is editing the document…" label,
                                   // injected into the tab row right of the Edit button
    var currentSaveState = 'idle'; // 'idle'|'dirty'|'saving'|'saved'|'error' — drives
                                   // the diskette icon; updated via window.skSetSaveState
    var conflictState = null; // null | { updatedBy?: string, userId?: string|null }
    var editorNameRequestedFor = null;
    // Last "X is editing…" name we were told about. The conflict label derives
    // its name from the lock holder, but a save-and-exit releases the lock at the
    // SAME moment its save lands — so the set-mode:view (which clears lockHolder)
    // can be processed just before the conflict arrives, losing the name. We
    // remember it here so handleConflict still knows who edited.
    var lastLockHolderName = null;
    var lastLockHolderId = null;
    var canDownload = false;
    var isViewer = false;
    var watermarkText = null;
    let isInitialWatermarkReady = false;
    var isLargeFile = false;
    var isDownloading = false;
    var editModeTransition = null; // null | 'opening' | 'exiting'
    var isDownloadStarting = false;
    var downloadStartingTooltipTimer = null;
    var downloadingTooltipTimer = null;
    var isDownloadStartingTooltipVisible = false;
    var isDownloadingTooltipVisible = false;
    var canEdit        = true;     // role-gated edit capability, set by the main app's
                                   // `permissions` message (EDIT_CONTENT right). false ⇒ the
                                   // Edit button + "editing" label are never shown and
                                   // edit-mode requests are refused. Default true (standalone
                                   // dev + backward-compat). UX/defense-in-depth only — the
                                   // server (acquireEditLock + appendDiffChunk EDIT_CONTENT
                                   // checks) is the real gate against a tampering client.
    var isEditorRoleKnown = isStandalone;
    var isDocumentReady = false;
    var lastPresentationPointerDownAt = 0;
    var lastPresentationEditModalAt = 0;
    var lastBlockedEditAttemptFocus = null;
    var isDesktopClosing = false;
    var isDesktopLoggingOut = false;

    // ── Restriction-API state (hot view↔edit toggle, no destroy) ────────
    var editorApi      = null;     // iframe-internal api, cached after onAppReady
    var editorApiNs    = null;     // iframe-internal Asc namespace (for constants)
    var pendingRestrict = 'view';  // restriction to apply once api is cached; default view
    var lastAppliedRestriction = null;  // last value WE programmatically passed to
                                        // asc_setRestriction; used to suppress the
                                        // feedback loop in asc_onChangeRestrictions
    var initialRestrictionApplied = false; // tracks whether the full editing:disable
                                           // notification has been dispatched. For
                                           // all three editor types we defer the
                                           // notification to onDocumentReady because
                                           // the Toolbar controller's setApi runs in
                                           // onDocumentContentReady (AFTER appReady)
                                           // and the toolbar DOM (.toolbar / mask
                                           // attach point) isn't rendered until
                                           // app:face fires. Triggering
                                           // editing:disable from onAppReady would
                                           // run before the toolbar view has DOM —
                                           // the mask append target is empty and
                                           // the disable side-effects are lost.
      var protectedWatermarkDraw = null;

    // ── Overlay / header UI ─────────────────────────────────────────────
    // Both the mode-switch affordance (Edit button) AND the "<who> is editing"
    // label now live INSIDE the iframe header (approach B — see
    // mountHeaderControls), replacing the old absolutely-positioned outer-page
    // #mode-button and #lock-held-banner overlays. updateOverlayUI drives both
    // in-header controls: the Edit button (renderEditButton) and the editing
    // label (renderEditingLabel).
    function updateOverlayUI() {
      renderEditButton();
      renderEditingLabel();
      renderDownloadButton();
      renderPrintButton();
      applyEditorLayout();
    }

      // Determines the relevant DOM element for an edit attempt event.
      function getEditAttemptTarget(e) {
          if (!e || !e.target) {
              return null;
          }

          if (e.target.nodeType === 1) {
              return e.target;
          }

          return e.target.parentElement || null;
      }

      // Checks if an element is a native editable element (input, textarea, select, or contentEditable).
      function isNativeEditableElement(element) {
          if (!element) {
              return false;
          }

          var tagName = element.tagName ? element.tagName.toLowerCase() : '';

          return tagName === 'input' ||
              tagName === 'textarea' ||
              tagName === 'select' ||
              element.isContentEditable;
      }

      function handleBlockedContentCopy(e) {
          if (canDownload) {
              return;
          }

          e.preventDefault();
          e.stopPropagation();

          if (typeof e.stopImmediatePropagation === 'function') {
              e.stopImmediatePropagation();
          }

          if (e.clipboardData && typeof e.clipboardData.setData === 'function') {
              e.clipboardData.setData('text/plain', '');
          }
      }

      function handleBlockedContentCopyEvent(e) {
          if (canDownload) {
              return;
          }

          const shouldBlockContentCopy = e.type !== 'pointerdown' &&
              e.type !== 'mousedown' &&
              e.type !== 'mouseup' ||
              e.button === 2;

          if (shouldBlockContentCopy) {
              handleBlockedContentCopy(e);
          }
      }

      function handleBlockedContentCopyKeyDown(e) {
          if (canDownload) {
              return;
          }

          const key = e.key ? e.key.toLowerCase() : '';
          const isCopyShortcut = (e.metaKey || e.ctrlKey) && (key === 'c' || key === 'x');
          const isContextMenuShortcut = e.key === 'ContextMenu' || (e.shiftKey && e.key === 'F10');

          if (isCopyShortcut || isContextMenuShortcut) {
              handleBlockedContentCopy(e);
          }
      }

      function bindBlockedContentCopyListeners(targetDocument) {
          if (!targetDocument || targetDocument.__blockedContentCopyListenersBound) {
              return;
          }

          targetDocument.__blockedContentCopyListenersBound = true;

          ['copy', 'cut', 'contextmenu', 'dragstart', 'pointerdown', 'mousedown', 'mouseup', 'auxclick'].forEach(function (eventName) {
              targetDocument.addEventListener(eventName, handleBlockedContentCopyEvent, true);
          });
          targetDocument.addEventListener('keydown', handleBlockedContentCopyKeyDown, true);
      }

      function updatePrintProtectionForDocument(targetDocument) {
          if (!targetDocument || !targetDocument.documentElement) {
              return;
          }

          var style = targetDocument.getElementById('custom-print-protection');

          if (!style) {
              style = targetDocument.createElement('style');
              style.id = 'custom-print-protection';
              style.textContent =
                  '@media print {' +
                  'html.custom-print-disabled, ' +
                  'html.custom-print-disabled body {' +
                  'width: 100% !important;' +
                  'height: 100% !important;' +
                  'margin: 0 !important;' +
                  'padding: 0 !important;' +
                  'overflow: hidden !important;' +
                  'background: white !important;' +
                  '}' +
                  'html.custom-print-disabled body > * {' +
                  'display: none !important;' +
                  '}' +
                  '}';

              if (targetDocument.head) {
                  targetDocument.head.appendChild(style);
              }
          }

          targetDocument.documentElement.classList.toggle(
              'custom-print-disabled',
              !canDownload
          );
      }

      function updatePrintProtection() {
          updatePrintProtectionForDocument(document);

          var iframe = document.querySelector('iframe[name="frameEditor"]');

          if (iframe && iframe.contentDocument) {
              updatePrintProtectionForDocument(iframe.contentDocument);
          }
      }

      function showNeedEditModeModalFromCellEditor() {
          if (currentMode === 'edit' || !canEdit) {
              return false;
          }

          showNeedEditModeModal();

          log('blocked cell editor edit attempt: user is not in edit mode');

          return true;
      }

      function bindCellEditorEditAttemptListener() {
          if (type !== 'cell') {
              return;
          }

          var iframe = document.querySelector('iframe[name="frameEditor"]');

          if (!iframe || !iframe.contentDocument) {
              return;
          }

          if (iframe.contentDocument.__cellEditorEditAttemptListenerBound) {
              return;
          }

          iframe.contentDocument.__cellEditorEditAttemptListenerBound = true;

          iframe.contentDocument.addEventListener('beforeinput', function (e) {
              const target = getEditAttemptTarget(e);
              const isCellEditorInput = !!(target && target.id === 'ce-cell-content');

              if (!isCellEditorInput || !showNeedEditModeModalFromCellEditor()) {
                  return;
              }

              e.preventDefault();
              e.stopPropagation();
          }, true);
      }

      function bindSheetTabEditAttemptListener() {
          if (type !== 'cell') {
              return;
          }

          var iframe = document.querySelector('iframe[name="frameEditor"]');

          if (!iframe || !iframe.contentDocument) {
              return;
          }

          if (iframe.contentDocument.__sheetTabEditAttemptListenerBound) {
              return;
          }

          iframe.contentDocument.__sheetTabEditAttemptListenerBound = true;

          iframe.contentDocument.addEventListener('dblclick', function (e) {
              var target = getEditAttemptTarget(e);

              if (!target || !target.closest || !target.closest('.statusbar .list-item')) {
                  return;
              }

              if (!showBlockedEditAttempt('SheetTab.rename')) {
                  return;
              }

              e.preventDefault();
              e.stopPropagation();

              if (typeof e.stopImmediatePropagation === 'function') {
                  e.stopImmediatePropagation();
              }
          }, true);
      }

      function getPresentationController(name, editorWindow) {
          try {
              if (!editorWindow || !editorWindow.PE || typeof editorWindow.PE.getController !== 'function') {
                  return null;
              }

              return editorWindow.PE.getController(name);
          } catch (e) {
              return null;
          }
      }

      function handlePresentationCanvasClick(e) {
          if (type !== 'slide' || !isPresentationCanvasElement(getEditAttemptTarget(e))) {
              return;
          }

          if (hasRecentPresentationPointerDown() && isPresentationEmptySlidePlaceholderFocused()) {
              showBlockedPresentationEditAttemptOnce('Canvas.emptySlidePlaceholder');
          }
      }

      function showBlockedEditAttempt(label) {
          if (currentMode === 'edit') {
              return false;
          }

          if (!canEdit) {
              showViewOnlyModeModal(false);
          } else if (lockHolder && !lockHolder.isSelf) {
              showViewerModeModal(false);

              log('blocked edit attempt: ' + label + ', lock held by ' + (lockHolder.userName || 'Someone'));
          } else {
              showNeedEditModeModal();

              log('blocked edit attempt: ' + label + ', user is not in edit mode');
          }

          return true;
      }

      function wrapPresentationEditAttemptMethod(object, methodName, label) {
          if (!object || typeof object[methodName] !== 'function') {
              return false;
          }

          if (object[methodName].__sharekeyBlockedEditAttemptWrapped) {
              return true;
          }

          var originalMethod = object[methodName];

          object[methodName] = function () {
              if (showBlockedEditAttempt(label + '.' + methodName)) {
                  return;
              }

              return originalMethod.apply(this, arguments);
          };

          object[methodName].__sharekeyBlockedEditAttemptWrapped = true;

          return true;
      }

      function focusTurnOnEditModeModal() {
          var modal = document.getElementById('turn-on-edit-mode');

          if (!modal) {
              return;
          }

          modal.setAttribute('tabindex', '-1');
          modal.focus();
      }

      function handleTurnOnEditModeModalKeyDown(e) {
          const shouldIgnoreKeyDown = !window.modalManager.isActive('turn-on-edit-mode') ||
              window.modalManager.isActive('main-app-closed-modal');

          if (shouldIgnoreKeyDown) {
              return;
          }

          if (!e || e.key !== 'Enter') {
              return;
          }

          e.preventDefault();
          e.stopPropagation();

          if (typeof e.stopImmediatePropagation === 'function') {
              e.stopImmediatePropagation();
          }

          var editButton = document.getElementById('toem-edit-btn');

          if (editButton) {
              editButton.click();
          }
      }

      function wrapPresentationFocusObjectMethod(object) {
          if (!object || typeof object.onFocusObject !== 'function') {
              return false;
          }

          if (object.onFocusObject.__sharekeyFocusObjectEditAttemptWrapped) {
              return true;
          }

          var originalMethod = object.onFocusObject;

          object.onFocusObject = function () {
              var result = originalMethod.apply(this, arguments);

              if (hasRecentPresentationPointerDown() && isPresentationObjectOrPlaceholderFocused()) {
                  showBlockedPresentationEditAttemptOnce('Main.onFocusObject');
              }

              return result;
          };

          object.onFocusObject.__sharekeyFocusObjectEditAttemptWrapped = true;

          return true;
      }

      function bindPresentationEditAttemptMethods() {
          if (type !== 'slide') {
              return;
          }

          var iframe = document.querySelector('iframe[name="frameEditor"]');
          var editorWindow = iframe && iframe.contentWindow;
          var documentHolder = getPresentationController('DocumentHolder', editorWindow);
          var toolbar = getPresentationController('Toolbar', editorWindow);
          var main = getPresentationController('Main', editorWindow);
          var wrappedCount = 0;

          [
              'onClickPlaceholder',
              'onClickPlaceholderChart',
              'onClickPlaceholderSmartArt',
              'onClickPlaceholderTable',
              'onEditObject',
              'onNewSlide',
              'onDuplicateSlide',
              'onDeleteSlide'
          ].forEach(function (methodName) {
              if (wrapPresentationEditAttemptMethod(documentHolder, methodName, 'DocumentHolder')) {
                  wrappedCount += 1;
              }
          });

          [
              'onAddSlide',
              'onDuplicateSlide',
              'onBtnInsertTextClick',
              'onMenuInsertTextClick',
              'onInsertImageClick',
              'onInsertShape',
              'onInsertTableClick',
              'onSelectChart',
              'onInsertEquationClick',
              'onInsertSymbolClick'
          ].forEach(function (methodName) {
              if (wrapPresentationEditAttemptMethod(toolbar, methodName, 'Toolbar')) {
                  wrappedCount += 1;
              }
          });

          if (wrapPresentationFocusObjectMethod(main)) {
              wrappedCount += 1;
          }
      }

      function rememberBlockedEditAttemptFocus() {
          var iframe = document.querySelector('iframe[name="frameEditor"]');
          var iframeDocument = iframe && iframe.contentDocument;

          lastBlockedEditAttemptFocus = {
              wrapperElement: document.activeElement || null,
              iframe: iframe || null,
              iframeElement: iframeDocument ? iframeDocument.activeElement : null
          };
      }

      function restoreBlockedEditAttemptFocus() {
          var focusState = lastBlockedEditAttemptFocus;

          if (!focusState) {
              return;
          }

          setTimeout(function () {
              var iframe = focusState.iframe;
              var iframeElement = focusState.iframeElement;

              try {
                  if (iframe && iframe.contentWindow) {
                      iframe.contentWindow.focus();
                  }
              } catch (e) {}

              try {
                  if (iframeElement && typeof iframeElement.focus === 'function') {
                      iframeElement.focus();
                  }
              } catch (e) {}

              try {
                  if (editorApi && typeof editorApi.asc_enableKeyEvents === 'function') {
                      editorApi.asc_enableKeyEvents(true, true);
                  }
              } catch (e) {}

              if (!iframe && focusState.wrapperElement && typeof focusState.wrapperElement.focus === 'function') {
                  try {
                      focusState.wrapperElement.focus();
                  } catch (e) {}
              }
          }, 0);
      }

      function isPresentationCanvasElement(element) {
          return type === 'slide' &&
              element &&
              element.tagName &&
              element.tagName.toLowerCase() === 'canvas' &&
              element.id === 'id_viewer_overlay';
      }

      function markPresentationPointerDown(e) {
          const isNotPresentationCanvasClick = type !== 'slide' ||
              !e ||
              e.button !== 0 ||
              e.metaKey ||
              e.ctrlKey ||
              e.altKey ||
              !isPresentationCanvasElement(getEditAttemptTarget(e));

          if (isNotPresentationCanvasClick) {
              return;
          }

          lastPresentationPointerDownAt = Date.now();
      }

      function hasRecentPresentationPointerDown() {
          return Date.now() - lastPresentationPointerDownAt < 1000;
      }

      function hasRecentPresentationEditModal() {
          return Date.now() - lastPresentationEditModalAt < 800;
      }

      function getPresentationSelectedElementsCount() {
          if (!editorApi || typeof editorApi.getSelectedElements !== 'function') {
              return 0;
          }

          try {
              var selectedElements = editorApi.getSelectedElements();

              if (!selectedElements || typeof selectedElements.length !== 'number') {
                  return 0;
              }

              return selectedElements.length;
          } catch (e) {
              return 0;
          }
      }

      function isPresentationObjectOrPlaceholderFocused() {
          return getPresentationSelectedElementsCount() > 1;
      }

      function isPresentationEmptySlidePlaceholderFocused() {
          return getPresentationSelectedElementsCount() === 0;
      }

      function showBlockedPresentationEditAttemptOnce(methodName) {
          if (hasRecentPresentationEditModal() || !showBlockedEditAttempt(methodName)) {
              return false;
          }

          lastPresentationEditModalAt = Date.now();

          return true;
      }

    // Returns true when the user action looks like an attempt to change document
    // content while the wrapper is still in view mode. We intentionally ignore
    // common navigation / system shortcuts so simple scrolling, copying, finding
    // or selecting text doesn't show a modal.
    function isEditAttemptEvent(e) {
        if (!e) {
            return false;
        }

        var target = getEditAttemptTarget(e);
        var isOnlyOfficeDocumentInput = !!(target && target.id === 'area_id');
        var isViewerFilter = !!(target && target.closest &&
            target.closest('[data-sk-view-filter]'));

        if (isViewerFilter) {
            return false;
        }

        if (isNativeEditableElement(target) && !isOnlyOfficeDocumentInput) {
            return false;
        }

        if (e.type === 'paste' || e.type === 'cut' || e.type === 'drop') {
            return true;
        }

        if (e.type !== 'keydown') {
            return false;
        }

        var key = e.key;
        var cellEditor = type === 'cell' && editorApi && editorApi.wb && editorApi.wb.cellEditor;

        if (key === 'Enter' && cellEditor && cellEditor.isOpened && typeof cellEditor.isReadOnly === 'function' && cellEditor.isReadOnly()) {
            return false;
        }

        if (!key) {
            return false;
        }

        if (e.metaKey || e.ctrlKey) {
            return key.toLowerCase() === 'b' ||
                key.toLowerCase() === 'i' ||
                key.toLowerCase() === 'u';
        }

        if (e.altKey) {
            return false;
        }

      return key.length === 1 ||
          key === 'Backspace' ||
          key === 'Delete' ||
          key === 'Enter';
    }

      function isSaveShortcut(e) {
          if (!e || e.code !== 'KeyS') {
              return false;
          }

          return e.metaKey || e.ctrlKey;
      }

      function handleSaveShortcut(e) {
          if (!isSaveShortcut(e)) {
              return;
          }

          e.preventDefault();
          e.stopPropagation();

          if (window.modalManager.isActive('main-app-closed-modal')) {
              return;
          }

          log('save shortcut pressed → requestManualSave');

          onSaveButtonClick();
      }

      function bindSaveShortcutListeners() {
          document.addEventListener('keydown', handleSaveShortcut, true);
          document.addEventListener('keydown', handlePrintShortcut, true);

          log('save shortcut listener bound on wrapper document');
      }

      function handlePrintShortcut(event) {
          const isPrintKey = event.code === 'KeyP' ||
              (event.key && event.key.toLowerCase() === 'p');
          const isPrintShortcut = isPrintKey && (event.ctrlKey || event.metaKey) &&
              !event.altKey && !event.shiftKey;

          if (!isPrintShortcut) {
              return;
          }

          event.preventDefault();
          event.stopImmediatePropagation();

          if (!event.repeat) {
              onPrintButtonClick();
          }
      }

    // Shows the turn-on-edit-mode modal only when the user tries to edit while
    // the document is in view mode and nobody else holds the edit lock.
    //
    // If another user already holds the edit lock, we do nothing here: the header
    // already explains that someone is editing, and the Edit button is disabled.
    function handleBlockedEditAttempt(e) {
        if (
            !isEditAttemptEvent(e) ||
            (currentMode === 'edit' && !isDesktopClosing && !isDesktopLoggingOut)
        ) {
            return;
        }

        e.preventDefault();
        e.stopPropagation();

        if (typeof e.stopImmediatePropagation === 'function') {
            e.stopImmediatePropagation();
        }

        if (isDesktopClosing || isDesktopLoggingOut) {
            showDesktopClosingModal(false);

            log('blocked edit attempt: desktop closing');

            return;
        }

        if (!canEdit) {
            showViewOnlyModeModal(false);

            return;
        }

      if (lockHolder && !lockHolder.isSelf) {
        showViewerModeModal(false);

        log('blocked edit attempt: lock held by ' + (lockHolder.userName || 'Someone'));

        return;
      }

      showNeedEditModeModal();

      log('blocked edit attempt: user is not in edit mode');
    }

    // Listen for edit-like actions inside the editor iframe while the document is
    // view-restricted. The restriction API still does the real blocking; this only
    // shows the correct outer-page modal explaining why editing is unavailable.
    //
    // The listener is bound to iframe.contentDocument, but the callback itself
    // belongs to the wrapper page, so showNeedEditModeModal / showLockedEditModal
    // can safely open modals that live outside the iframe.
    function bindBlockedEditAttemptListeners() {
      var iframe = document.querySelector('iframe[name="frameEditor"]');

      if (!iframe || !iframe.contentDocument) {
          return false;
      }

      if (iframe.contentDocument.__blockedEditAttemptListenersBound) {
          return true;
      }

      iframe.contentDocument.__blockedEditAttemptListenersBound = true;
      bindBlockedContentCopyListeners(iframe.contentDocument);

      ['keydown', 'paste', 'cut', 'drop'].forEach(function (eventName) {
        iframe.contentDocument.addEventListener(eventName, handleBlockedEditAttempt, true);
      });
      bindCellEditorEditAttemptListener();
      bindSheetTabEditAttemptListener();
      iframe.contentDocument.addEventListener('pointerdown', markPresentationPointerDown, true);
      iframe.contentDocument.addEventListener('mousedown', markPresentationPointerDown, true);
      iframe.contentDocument.addEventListener('click', handlePresentationCanvasClick, true);
      bindPresentationEditAttemptMethods();

      log('blocked edit attempt listeners bound');

      iframe.contentDocument.addEventListener('keydown', handleSaveShortcut, true);
      iframe.contentDocument.addEventListener('keydown', handlePrintShortcut, true);
      iframe.contentDocument.addEventListener('keydown', handleTurnOnEditModeModalKeyDown, true);

      log('save shortcut listener bound on editor iframe document');

      return true;
    }

    // Shows the outer-page modal for the case where the user tries to edit while
    // the document is in view mode and nobody else holds the edit lock. The modal
    // lives outside the editor iframe, so `document` here intentionally refers to
    // the wrapper page, not iframe.contentDocument.
    function showNeedEditModeModal() {
      var modal = document.getElementById('turn-on-edit-mode');

      rememberBlockedEditAttemptFocus();

      if (!modal) {
        log('showNeedEditModeModal: modal element not found');
        return;
      }

      window.modalManager.show('turn-on-edit-mode');

      focusTurnOnEditModeModal();

      log('showNeedEditModeModal');
    }

      function showDesktopClosingModal(shouldHideFirstLine) {
          var modal = document.getElementById('cannot-start-edit-mode');
          var descriptions = modal.querySelectorAll('.cm-description');

          if (descriptions[0] && shouldHideFirstLine) {
              descriptions[0].style.display = 'none';
          } else if (descriptions[0]) {
              descriptions[0].style.display = 'block';
          }

          if (descriptions[1] && isDesktopLoggingOut) {
              descriptions[1].innerHTML = 'The <strong>Log Out of Sharekey Main App</strong> window is open.';
          } else if (descriptions[1]) {
              descriptions[1].innerHTML = 'The <strong>Close Sharekey Main App</strong> window is open.';
          }

          if (descriptions[2] && isDesktopLoggingOut) {
              descriptions[2].innerText = 'To edit this document, go to the Main App and cancel logging out.';
          } else if (descriptions[2]) {
              descriptions[2].innerText = 'To edit this document, go to the Main App and cancel closing.';
          }

          if (!modal) {
              log('showDesktopClosingModal: modal element not found');
              return;
          }

          rememberBlockedEditAttemptFocus();

          window.modalManager.show('cannot-start-edit-mode');

          log('showDesktopClosingModal');
      }

      function bindDesktopClosingModal() {
          var modal = document.getElementById('cannot-start-edit-mode');
          var closeButton = document.getElementById('csem-close-btn');
          var confirmButton = document.getElementById('csem-сonfirm-btn');

          if (!modal || !closeButton || !confirmButton) {
              log('bindDesktopClosingModal: modal or close button not found');

              return;
          }

          if (modal.__desktopClosingBound) {
              return;
          }

          modal.__desktopClosingBound = true;

          closeButton.onclick = function () {
              window.modalManager.hide('cannot-start-edit-mode');
              restoreBlockedEditAttemptFocus();
          };

          confirmButton.onclick = function () {
              window.modalManager.hide('cannot-start-edit-mode');
              restoreBlockedEditAttemptFocus();

              if (pm) {
                  pm.toHost({ type: 'focus' });
              }
          };
      }

      function showViewOnlyModeModal(hideFirstLine) {
          var modal = document.getElementById('view-only-mode');

          if (!modal) {
              log('showViewOnlyModeModal: modal element not found');

              return;
          }

          var descriptions = modal.querySelectorAll('.cm-description');
          var illustration = modal.querySelector('.cm-icon');

          if (illustration && isLargeFile) {
              illustration.innerHTML = '<rect width="250" height="150" fill="white"/>\n' +
                  '<path d="M138.284 13.7021C139.638 13.7022 140.941 14.2071 141.939 15.1123L142.136 15.2988L174.908 48.1064C175.928 49.127 176.5 50.5107 176.5 51.9531V64.0869C176.398 64.086 176.295 64.085 176.192 64.085C163.323 64.0851 152.12 71.1935 146.284 81.6768C144.751 84.4314 144.751 87.7824 146.284 90.5371C152.12 101.02 163.323 108.129 176.192 108.129C176.295 108.129 176.398 108.127 176.5 108.126V114.107C176.5 126.171 166.873 135.987 154.882 136.291C154.692 136.296 154.501 136.298 154.31 136.298H95.6914L95.1182 136.291C94.1665 136.267 93.2298 136.182 92.3115 136.042C91.9442 135.986 91.5799 135.921 91.2188 135.847C88.8714 135.366 86.6591 134.515 84.6455 133.357C84.0258 133.001 83.4249 132.616 82.8447 132.203C82.4744 131.94 82.1137 131.664 81.7607 131.379C81.2845 130.994 80.8234 130.592 80.3809 130.17C79.4816 129.313 78.6537 128.381 77.9082 127.384C77.7502 127.173 77.5978 126.957 77.4473 126.74C76.4817 125.349 75.6693 123.842 75.0391 122.244C74.774 121.572 74.5412 120.884 74.3418 120.182C74.292 120.006 74.2438 119.83 74.1982 119.653C74.149 119.462 74.1028 119.269 74.0586 119.076C73.6931 117.479 73.5001 115.816 73.5 114.107V35.8936C73.5 34.3614 73.6555 32.8656 73.9512 31.4209C74.099 30.6985 74.2819 29.9889 74.498 29.2939C74.7141 28.5993 74.9635 27.9194 75.2441 27.2559C75.8056 25.9284 76.4925 24.6669 77.29 23.4863C78.3868 21.8629 79.6925 20.3922 81.1689 19.1133C81.4373 18.8808 81.7108 18.6541 81.9902 18.4346C82.4094 18.1051 82.8414 17.7913 83.2842 17.4922C84.1695 16.8941 85.1003 16.3581 86.0703 15.8906C86.3939 15.7347 86.7216 15.5858 87.0537 15.4453C87.3855 15.305 87.7217 15.1732 88.0615 15.0488C88.4015 14.9243 88.7452 14.8073 89.0928 14.6992C89.4401 14.5912 89.7911 14.4916 90.1455 14.4004C91.0319 14.1723 91.9397 13.9975 92.8652 13.8799C93.4206 13.8093 93.9824 13.7592 94.5498 13.7305C94.7386 13.7209 94.9281 13.7138 95.1182 13.709C95.3086 13.7042 95.4998 13.7021 95.6914 13.7021H138.284ZM166.809 85.6221C166.816 85.4782 166.828 85.3354 166.842 85.1934C166.828 85.3354 166.816 85.4783 166.809 85.6221ZM167.074 83.8359C167.081 83.81 167.085 83.7836 167.092 83.7578L167.107 83.7021C167.096 83.7465 167.085 83.7913 167.074 83.8359ZM167.483 82.5781C167.497 82.5453 167.509 82.5121 167.522 82.4795C167.509 82.5121 167.497 82.5453 167.483 82.5781ZM172.208 77.5977C172.276 77.566 172.344 77.5349 172.412 77.5049C172.344 77.535 172.276 77.566 172.208 77.5977ZM138.206 35.2197C138.206 44.4691 145.705 51.9678 154.954 51.9678H169.298L138.206 20.8438V35.2197Z" fill="#D5ECEF"/>' +
                  '<path d="M176.193 68.3369C187.458 68.3371 197.27 74.5548 202.386 83.7451C203.204 85.214 203.204 86.9999 202.386 88.4688C197.27 97.6591 187.458 103.877 176.193 103.877C164.928 103.877 155.115 97.6592 149.999 88.4688C149.181 86.9999 149.181 85.2139 149.999 83.7451C155.115 74.5546 164.928 68.3369 176.193 68.3369ZM176.189 76.7119C171.001 76.7123 166.796 80.9177 166.796 86.1055C166.796 91.293 171.002 95.4996 176.189 95.5C181.377 95.5 185.582 91.2932 185.583 86.1055C185.583 80.9175 181.377 76.7119 176.189 76.7119ZM176.189 81.7119C178.616 81.7119 180.583 83.6789 180.583 86.1055C180.582 88.533 178.614 90.5 176.189 90.5C173.764 90.4996 171.796 88.5328 171.796 86.1055C171.796 83.6791 173.763 81.7123 176.189 81.7119Z" fill="url(#paint0_linear_18074_38991)"/>\n' +
                  '<path d="M8.6 91V84.019L6.455 84.89V82.797L10.524 81.211H10.68V91H8.6ZM16.7852 83.031C15.7452 83.031 14.9262 84.175 14.9262 86.164C14.9262 88.127 15.7452 89.271 16.7852 89.271C17.8252 89.271 18.6962 88.127 18.6962 86.164C18.6962 84.175 17.8252 83.031 16.7852 83.031ZM12.8202 86.164C12.8202 83.031 14.5752 81.081 16.7852 81.081C18.9822 81.081 20.7632 83.031 20.7632 86.164C20.7632 89.271 18.9822 91.221 16.7852 91.221C14.5752 91.221 12.8202 89.271 12.8202 86.164ZM28.0031 84.24L27.1581 91H25.1431L26.5341 81.302H29.0431L31.0841 87.789H31.1101L33.1121 81.302H35.5561L36.9471 91H34.9191L34.1001 84.214H34.0481L31.9421 91H30.1351L28.0421 84.24H28.0031ZM38.4993 91V81.302H42.1263C44.3233 81.302 45.4803 82.459 45.4803 83.902C45.4803 84.981 44.8693 85.67 44.0633 86.021C45.1553 86.385 45.7403 87.217 45.7403 88.283C45.7403 89.739 44.6223 91 42.2823 91H38.4993ZM40.6053 89.206H42.1263C43.1403 89.206 43.6733 88.699 43.6733 88.01C43.6733 87.295 43.0753 86.827 42.1653 86.827H40.6053V89.206ZM40.6053 85.332H42.0483C42.9973 85.332 43.4783 84.825 43.4783 84.201C43.4783 83.564 42.9843 83.096 42.0873 83.096H40.6053V85.332Z" fill="#2FA0AF"/>' +
                  '<path d="M62.592 84.344L57.964 86.164L62.592 87.971V89.947L55.559 87.126V85.202L62.592 82.368V84.344Z" fill="#2FA0AF"/>' +
                  '<path opacity="0.55" d="M91.4275 82V72.302H93.5465V80.076H97.5635V82H91.4275ZM101.404 82.182C99.7791 82.182 98.2061 80.674 98.2061 78.425C98.2061 76.124 99.7791 74.616 101.404 74.616C102.483 74.616 103.289 75.162 103.757 75.903H103.77L103.978 74.798H105.733V82H103.978L103.77 80.895H103.757C103.289 81.649 102.483 82.182 101.404 82.182ZM100.299 78.399C100.299 79.504 101.027 80.31 102.015 80.31C102.977 80.31 103.692 79.517 103.692 78.399C103.692 77.281 102.977 76.488 102.015 76.488C101.027 76.488 100.299 77.307 100.299 78.399ZM107.457 82V74.798H109.108L109.316 75.877H109.342C109.823 75.006 110.655 74.72 111.292 74.72C111.513 74.72 111.682 74.733 111.838 74.772V76.722C111.643 76.67 111.435 76.657 111.24 76.657C110.369 76.657 109.537 77.125 109.537 78.477V82H107.457ZM115.598 74.629C116.625 74.629 117.444 75.175 117.899 75.877L118.107 74.798H119.862V81.09C119.862 83.521 118.172 84.912 115.819 84.912C114.818 84.912 113.843 84.613 113.089 84.093V82.117C113.804 82.715 114.792 83.105 115.624 83.105C116.898 83.105 117.782 82.377 117.782 81.324V80.661C117.34 81.324 116.573 81.857 115.572 81.857C113.895 81.857 112.374 80.388 112.374 78.23C112.374 76.137 113.934 74.629 115.598 74.629ZM114.467 78.243C114.467 79.244 115.182 80.024 116.144 80.024C117.106 80.024 117.808 79.231 117.808 78.23C117.808 77.242 117.106 76.462 116.144 76.462C115.182 76.462 114.467 77.268 114.467 78.243ZM125.188 82.182C122.653 82.182 121.197 80.609 121.197 78.425C121.197 76.137 122.809 74.616 124.811 74.616C126.644 74.616 128.139 75.877 128.139 78.282C128.139 78.542 128.126 78.776 128.087 78.984H123.186C123.459 80.011 124.356 80.544 125.448 80.544C126.241 80.544 127.008 80.271 127.697 79.829V81.532C126.956 81.961 126.111 82.182 125.188 82.182ZM123.147 77.736H126.163C126.15 76.8 125.565 76.254 124.798 76.254C124.018 76.254 123.342 76.826 123.147 77.736ZM98.9685 100V90.302H104.91V92.239H101.088V94.67H104.676V96.49H101.088V100H98.9685ZM106.391 100V92.798H108.471V100H106.391ZM106.287 90.679C106.287 90.055 106.781 89.561 107.431 89.561C108.055 89.561 108.562 90.055 108.562 90.679C108.562 91.316 108.055 91.81 107.431 91.81C106.781 91.81 106.287 91.316 106.287 90.679ZM110.225 100V89.561H112.305V100H110.225ZM117.647 100.182C115.112 100.182 113.656 98.609 113.656 96.425C113.656 94.137 115.268 92.616 117.27 92.616C119.103 92.616 120.598 93.877 120.598 96.282C120.598 96.542 120.585 96.776 120.546 96.984H115.645C115.918 98.011 116.815 98.544 117.907 98.544C118.7 98.544 119.467 98.271 120.156 97.829V99.532C119.415 99.961 118.57 100.182 117.647 100.182ZM115.606 95.736H118.622C118.609 94.8 118.024 94.254 117.257 94.254C116.477 94.254 115.801 94.826 115.606 95.736Z" fill="#2FA0AF"/>' +
                  '<defs>' +
                  '<linearGradient id="paint0_linear_18074_38991" x1="206.808" y1="118.241" x2="184.771" y2="61.9463" gradientUnits="userSpaceOnUse">' +
                  '<stop stop-color="#125E99"/>' +
                  '<stop offset="1" stop-color="#64E1D8"/>' +
                  '</linearGradient>' +
                  '</defs>';
          }

          if (descriptions[0]) {
              descriptions[0].style.display = hideFirstLine ? 'none' : '';
          }

          if (descriptions[1] && isLargeFile) {
              descriptions[1].innerHTML = 'Currently, this document <strong>cannot be edited</strong> (over the 10 MB limit).';
          } else if (descriptions[1] && pm.isExternal) {
              descriptions[1].innerText = 'Editing is restricted for this document.';
          }

          if (descriptions[2] && isLargeFile) {
              descriptions[2].innerHTML = 'Large documents will be supported soon.';
              descriptions[2].classList.add('cm-description--accent');
          } else if (descriptions[2] && pm.isExternal) {
              descriptions[2].innerHTML = 'To get <strong>Editing Access</strong>, contact the person who shared this link.';
          }

          var roleLabel = modal.querySelector('.cm-role-label');

          if (roleLabel && isViewer) {
              roleLabel.innerHTML = 'Viewer';
          }

          window.modalManager.show('view-only-mode');
      }

      // Shows the outer-page modal for the case where the user tries to edit while
      // another user already holds the edit lock. The header already shows who is
      // editing, but this modal gives immediate feedback after a typing attempt.
      function showViewerModeModal(hideFirstDescription) {
          var modal = document.getElementById('viewer-mode');

          if (!modal) {
              log('showViewerModeModal: modal element not found');

              return;
          }

          var userName = (lockHolder && lockHolder.userName) || 'Someone';
          var userNameElement = document.getElementById('vm-username');
          var firstDescription = modal.querySelector('.cm-description');

          if (userNameElement) {
              userNameElement.textContent = userName;
          }

          if (firstDescription) {
              firstDescription.style.display = hideFirstDescription ? 'none' : '';
          }

          window.modalManager.show('viewer-mode');

          log('showViewerModeModal: lock held by ' + userName);
      }

    // Binds actions inside the outer turn-on-edit-mode modal.
    //   - Edit repeats the same behaviour as the iframe-header Edit button
    //   - Close only hides the modal and does not request edit mode
    function bindTurnOnEditModeModal() {
      var modal = document.getElementById('turn-on-edit-mode');
      var editButton = document.getElementById('toem-edit-btn');
      var closeButton = document.getElementById('toem-close-btn');

      if (!modal || !editButton || !closeButton) {
        log('bindTurnOnEditModeModal: modal, edit button or close button not found');
        return;
      }

      if (modal.__turnOnEditModeBound) {
          return;
      }

      modal.__turnOnEditModeBound = true;

      document.addEventListener('keydown', handleTurnOnEditModeModalKeyDown, true);

      editButton.onclick = function () {
          window.modalManager.hide('turn-on-edit-mode');

        restoreBlockedEditAttemptFocus();

        log('user clicked Edit in turn-on-edit-mode modal');

        onEditButtonClick();
      };

      closeButton.onclick = function () {
        window.modalManager.hide('turn-on-edit-mode');

        restoreBlockedEditAttemptFocus();

        log('user closed turn-on-edit-mode modal');
      };
    }

    function bindViewOnlyModeModal() {
        var modal = document.getElementById('view-only-mode');
        var closeButton = document.getElementById('vom-close-btn');
        var confirmButton = document.getElementById('vom-сonfirm-btn');

        if (!modal || !closeButton || !confirmButton) {
            log('bindViewOnlyModeModal: modal or close button not found');

            return;
        }

        if (modal.__viewOnlyModeBound) {
            return;
        }

        modal.__viewOnlyModeBound = true;

        closeButton.onclick = function () {
            window.modalManager.hide('view-only-mode');

            log('user closed view-only-mode modal');
        };

        confirmButton.onclick = function () {
            window.modalManager.hide('view-only-mode');

            log('user closed view-only-mode modal');
        };
    }

      function bindViewerModeModal() {
          var modal = document.getElementById('viewer-mode');
          var closeButton = document.getElementById('vm-close-btn');
          var confirmButton = document.getElementById('vm-сonfirm-btn');

          if (!modal || !closeButton || !confirmButton) {
              log('bindViewerModeModal: modal or close button not found');

              return;
          }

          if (modal.__viewerModeBound) {
              return;
          }

          modal.__viewerModeBound = true;

          closeButton.onclick = function () {
              window.modalManager.hide('viewer-mode');

              log('user closed viewer-mode modal');
          };

          confirmButton.onclick = function () {
              window.modalManager.hide('viewer-mode');

              log('user closed viewer-mode modal');
          };
      }

    function createDotLoader(doc) {
      var dotLoader = doc.createElement('span');

      dotLoader.className = 'sk-dot-loader';

      new Array(3)
          .fill('.')
          .forEach(function (dot, index) {
            var dotElement = doc.createElement('span');

            dotElement.className = 'sk-dot-loader__dot';
            dotElement.textContent = dot;

            dotLoader.appendChild(dotElement);
          });

      return dotLoader;
    }

      // Drive the in-header status label from conflictState + currentMode + lockHolder.
      // Priority:
      //   1. conflictState       → "<user> edited the document"
      //   2. editing here        → "You are editing the document..."
      //   3. someone holds lock  → "<userName> is editing the document..."
      //   4. no lock in view     → hidden
      //
      // Conflict wins over the normal editing label because once another user saved
      // a newer version, the important action is reload/refresh, not edit-lock status.
      // In this state the label explains who changed the document.
      function renderEditingLabel() {
          if (!headerEditingLabel) {
              return;
          }

          var li = headerEditingLabel.parentNode;
          var doc = headerEditingLabel.ownerDocument;

          // Conflict label is useful even for viewers without edit rights, because it
          // explains why the document may need a refresh. Normal edit-lock labels stay
          // hidden for viewers below.
          if (conflictState) {
              var updatedBy = conflictState.updatedBy || 'Someone';
              const b = doc.createElement('span');

              b.className = 'sk-editing-label__who';
              b.textContent = updatedBy;

              headerEditingLabel.textContent = '';
              headerEditingLabel.appendChild(b);
              headerEditingLabel.appendChild(doc.createTextNode('\u00A0edited the document'));

              headerEditingLabel.classList.remove('sk-editing-label--self', 'sk-editing-label--other');
              headerEditingLabel.classList.add('sk-editing-label--conflict');

              if (li) {
                  li.style.display = '';
              }

              return;
          }

          // No edit right ⇒ never surface normal "who is editing" status.
          if (!canEdit || isDesktopClosing || isDesktopLoggingOut) {
              headerEditingLabel.classList.remove('sk-editing-label--conflict', 'sk-editing-label--self', 'sk-editing-label--other');
              headerEditingLabel.textContent = '';

              if (li) {
                  li.style.display = 'none';
              }

              return;
          }

          var isSelf = (currentMode === 'edit') || !!(lockHolder && lockHolder.isSelf);
          var show = isSelf || !!lockHolder;

          if (show) {
              // Lead token is bold (.sk-editing-label__who): "You" / the user's name.
              // Built from DOM nodes (not innerHTML) so a hostile userName can't inject.
              var who  = isSelf ? 'You' : ((lockHolder && lockHolder.userName) || 'Someone');
              // \u00A0 (non-breaking space) joins the bold name to the verb — a normal
              // leading space collapses at the inline-flex item boundary, gluing them.
              var rest = isSelf ? '\u00A0are editing the document' : '\u00A0is editing the document';
              const b = doc.createElement('span');

              b.className = 'sk-editing-label__who';
              b.textContent = who;

              headerEditingLabel.textContent = '';
              headerEditingLabel.appendChild(b);
              headerEditingLabel.appendChild(doc.createTextNode(rest));
              headerEditingLabel.appendChild(createDotLoader(doc));
          }

          headerEditingLabel.classList.remove('sk-editing-label--conflict');
          headerEditingLabel.classList.toggle('sk-editing-label--self', isSelf);
          headerEditingLabel.classList.toggle('sk-editing-label--other', show && !isSelf);

          if (li) {
              li.style.display = show ? '' : 'none';
          }
      }

      // Reflect currentMode/lockHolder/conflictState onto the in-header Edit button.
      // Normal states:
      //   view + lock-free + canEdit → free    (solid marine, enabled)  → request-edit-mode
      //   edit                       → editing (white + marine border)  → release (mode-changed:view)
      //   view + lock-held           → locked  (translucent, disabled)  → no-op
      //   !canEdit                   → hidden
      //
      // Conflict state:
      //   conflictState + lock-free  → refresh (blue, enabled) → reload-request
      //   conflictState + lock-held  → locked until the edit lock is released
      //
      // We intentionally reuse the same button/slot instead of mounting a second
      // control: layout stays stable, and the only visual differences from Edit are
      // icon, text and background colour.
      function renderEditButton() {
          if (!headerEditBtn) {
              return;
          }

          var li = headerEditBtn.parentNode;   // the .sk-edit-tab <li>
          var icon = headerEditBtn.querySelector('.sk-edit-btn__icon');
          var label = headerEditBtn.querySelector('.sk-edit-btn__label');

          headerEditBtn.classList.remove('is-editing', 'is-locked', 'is-refresh', 'is-refreshing');

          hideEditTooltip();

          // Conflict refresh is allowed even when the user has no edit rights,
          // because it only reloads the document and does not request edit mode.
          // It becomes available only after the edit lock is released.
          if (conflictState) {
              if (li) {
                  li.style.display = '';
              }

              headerEditBtn.classList.add('is-refresh');
              headerEditBtn.disabled = false;

              if (icon) {
                  icon.innerHTML = SK_REFRESH_ICON_SVG;
              }

              if (label) {
                  label.textContent = 'Refresh';
              }

              return;
          }

          if (pm.isExternal) {
              if (li) {
                  li.style.display = 'none';
              }

              headerEditBtn.disabled = true;

              return;
          }

          if (!canEdit) {
              headerEditBtn.classList.add('is-locked');
              headerEditBtn.disabled = false;
          }

          if (isDesktopClosing || isDesktopLoggingOut) {
              if (li) {
                  li.style.display = '';
              }

              headerEditBtn.classList.add('is-locked');
              headerEditBtn.disabled = false;

              if (label) {
                  label.textContent = 'Edit';
              }

              return;
          }

          if (li) {
              li.style.display = '';
          }

          if (icon) {
              icon.innerHTML = SK_EDIT_ICON_SVG;
          }

          if (label) {
              label.textContent = 'Edit';
          }

          if (editModeTransition !== null) {
              headerEditBtn.classList.add('is-locked');
              headerEditBtn.disabled = true;
          } else if (currentMode === 'view' && lockHolder) {
              headerEditBtn.classList.add('is-locked');
              headerEditBtn.disabled = true;
          } else if (currentMode === 'edit') {
              headerEditBtn.classList.add('is-editing');
              headerEditBtn.disabled = false;
          } else {
              headerEditBtn.disabled = false;
          }

          if (headerEditTooltip) {
              headerEditTooltip.textContent = getEditTooltipText();

              if (headerEditTooltip.style.display === 'block') {
                  positionTooltip(headerEditTooltip, headerEditBtn);
              }
          }
      }

      // Switch the conflict Refresh button into an in-flight state after click.
      // The page should reload shortly after `reload-request`, but if the host is
      // slow, the user still gets immediate feedback in the header: the button stays
      // in a disabled visual state, the spinner icon rotates, and the text shows
      // animated dots.
      function renderRefreshingButton() {
          if (!headerEditBtn) {
              return;
          }

          var icon = headerEditBtn.querySelector('.sk-edit-btn__icon');
          var label = headerEditBtn.querySelector('.sk-edit-btn__label');
          var doc = headerEditBtn.ownerDocument;

          headerEditBtn.classList.remove('is-editing', 'is-locked', 'is-refresh');
          headerEditBtn.classList.add('is-refreshing');
          headerEditBtn.disabled = true;

          if (icon) {
              icon.innerHTML = SK_REFRESHING_ICON_SVG;
          }

          if (label) {
              label.textContent = '';
              label.appendChild(doc.createTextNode('Refreshing'));
              label.appendChild(createDotLoader(doc));
          }
      }

    // Reflect the save lifecycle onto the diskette button. States:
    //   idle    — nothing to save (initial)        (NOT clickable)
    //   dirty   — unsaved changes pending          (clickable → save now)
    //   saving  — capture/convert/send in flight   (NOT clickable)
    //   saved   — host ack'd the save (success)    (NOT clickable — nothing to save)
    //   error   — save failed                      (clickable → retry)
    // The button is only clickable when there's something to do: 'dirty' (save
    // now) or 'error' (retry). 'idle'/'saving'/'saved' are disabled — nothing to
    // save, or a save is already in flight. No-op until the button is injected.
    function renderSaveButton() {
      if (!headerSaveBtn) {
          return;
      }

      var s = currentSaveState;
      var clickable = (s === 'dirty' || s === 'error');
      headerSaveBtn.className = 'sk-save-btn sk-save-btn--' + s;
      headerSaveBtn.disabled = !clickable;
      headerSaveBtn.setAttribute('aria-busy', s === 'saving' ? 'true' : 'false');
      // saved/error are distinct icons (diskette + badge); the rest share the
      // bare diskette and differ only by currentColor (grey idle / black dirty).
      var iconEl = headerSaveBtn.querySelector('.sk-save-btn__icon');
      if (iconEl) {
        iconEl.innerHTML = s === 'saved' ? SK_SAVE_ICON_SAVED
                         : s === 'error' ? SK_SAVE_ICON_ERROR
                         : SK_SAVE_ICON_SVG;
      }
      if (headerSaveTooltip) {
          headerSaveTooltip.textContent = getSaveTooltipText();

          if (headerSaveTooltip.style.display === 'block') {
              positionTooltip(headerSaveTooltip, headerSaveBtn);
          }
      }
    }

    // Called by wrapper-postmessage.js (via window.skSetSaveState) whenever the
    // save lifecycle advances. Single funnel so the diskette always mirrors the
    // real save state — including saves triggered by edit-mode-off / page-leave.
    window.skSetSaveState = function (state) {
      currentSaveState = state || 'idle';
      renderSaveButton();
    };

    function renderPrintButton() {
      if (!headerPrintBtn) {
        return;
      }

      headerPrintBtn.disabled = !canDownload || !isPrintReady || isPreparingPrint;
      headerPrintBtn.setAttribute('aria-busy', String(isPreparingPrint));

      if (headerPrintTooltip) {
        headerPrintTooltip.textContent = getPrintTooltipText();
      }
    }

    window.skSetPrintReady = function (ready) {
      isPrintReady = ready;

      if (!ready) {
        printDocumentVersion++;
      }

      renderPrintButton();
    };

    async function authorizePrint(win, requestedType) {
      const documentVersion = printDocumentVersion;
      const isAllowed = function () {
        const iframe = document.querySelector('iframe[name="frameEditor"]');
        const isCurrentEditor = iframe && iframe.contentWindow === win && requestedType === type;

        return canDownload && isPrintReady && !!editorApi && !!isCurrentEditor &&
          documentVersion === printDocumentVersion;
      };

      if (!pm || !isAllowed()) {
        return null;
      }

      const permissionGranted = await pm.requestDownloadPermission();

      return permissionGranted ? isAllowed : null;
    }

    async function onPrintButtonClick() {
      if (!canDownload || !isPrintReady || isPreparingPrint || !editorApi) {
        return;
      }

      const iframe = document.querySelector('iframe[name="frameEditor"]');
      isPreparingPrint = true;
      renderPrintButton();

      try {
        await window.OfficePrinting.print(iframe.contentWindow, type, {
          title: pm && pm._lastFileName
        });
      } catch (error) {
        if (error.name !== 'AbortError') {
          console.warn('[office-print] Could not prepare document', error);
          const isDocumentChanged = error.name === 'DocumentChangedError';
          const message = isDocumentChanged
            ? 'The document changed while preparing to print. Please try again.'
            : 'Could not prepare the document for printing. Please try again.';

          iframe.contentWindow.Common.UI.alert({
            title: 'Print',
            msg: message,
            iconCls: 'warn',
            buttons: ['ok']
          });
        }
      } finally {
        isPreparingPrint = false;
        renderPrintButton();
      }
    }

    function renderDownloadButton() {
      if (!headerDownloadBtn) {
          return;
      }

      headerDownloadBtn.disabled = !canDownload || isDownloadStarting || isDownloading;

      if (headerDownloadTooltip) {
          headerDownloadTooltip.textContent = getDownloadTooltipText();

          if (headerDownloadTooltip.style.display === 'block') {
              positionTooltip(headerDownloadTooltip, headerDownloadBtn);
          }
      }
    }

    // Pencil icon — Figma "Icons 20px / Stroke set" (node 15802:85791),
    // exported as a 20×20 path and recoloured via currentColor so one markup
    // serves all three button states. Don't hand-edit the path; re-export
    // from Figma if the icon changes.
    var SK_EDIT_ICON_SVG =
      '<svg viewBox="0 0 20 20" fill="none" xmlns="http://www.w3.org/2000/svg" ' +
      'width="20" height="20" aria-hidden="true" focusable="false">' +
      '<path fill="currentColor" d="M3.96541 16.0566C3.83119 15.9234 3.76217 15.7378 3.77552 15.5491L3.96679 12.865L3.98544 12.7497C4.01415 12.6379 4.07279 12.5355 4.15531 12.4528L12.4369 4.17118C12.4778 4.13023 12.524 4.09422 12.5743 4.06553L12.8968 4.62969C12.6079 4.12332 12.5785 4.07104 12.5757 4.06553L12.575 4.06484L12.5764 4.06484C12.5772 4.06439 12.5782 4.06259 12.5791 4.06208C12.5812 4.06097 12.5842 4.06001 12.5867 4.05862C12.592 4.05574 12.5986 4.05155 12.6061 4.04757C12.6214 4.03947 12.6418 4.02961 12.6661 4.01788C12.715 3.99432 12.7821 3.96414 12.8643 3.93295C13.0273 3.87114 13.259 3.80141 13.5341 3.77136C14.0993 3.70964 14.8477 3.82007 15.5042 4.4764C16.1516 5.12386 16.2642 5.87621 16.2155 6.43751C16.1915 6.7131 16.1291 6.94758 16.0732 7.11285C16.0453 7.19554 16.0186 7.2637 15.9973 7.31311C15.9866 7.33772 15.9763 7.35907 15.969 7.37457C15.9654 7.38215 15.9626 7.38935 15.96 7.39459C15.9587 7.39721 15.9569 7.39948 15.9558 7.4015L15.9545 7.40426L15.9538 7.40495L15.9538 7.40633L15.9531 7.40702C15.9223 7.4668 15.8825 7.52174 15.835 7.5693L7.56171 15.8426C7.4524 15.9517 7.30693 16.0182 7.15292 16.0304L4.47503 16.2431C4.28645 16.2579 4.09971 16.1899 3.96541 16.0566ZM14.195 7.36973L14.8254 6.73928C14.8303 6.72626 14.8367 6.71225 14.842 6.69646C14.8734 6.60354 14.9079 6.47306 14.9207 6.32496C14.9456 6.03865 14.8926 5.70456 14.5851 5.39688C14.2663 5.07805 13.9394 5.0344 13.6743 5.06335C13.5349 5.07868 13.4128 5.11524 13.3256 5.14829C13.307 5.15534 13.2903 5.16286 13.2759 5.169L12.6351 5.80982L14.195 7.36973ZM13.2151 5.19662L13.2165 5.19662L13.2179 5.19524L13.2172 5.19455C13.2154 5.19549 13.2139 5.19681 13.213 5.19731L13.213 5.19869C13.2135 5.19846 13.2142 5.19714 13.2151 5.19662ZM6.81179 14.7529L13.2752 8.28952L11.7153 6.72961L5.24635 13.1985L5.12551 14.8869L6.81179 14.7529Z"/></svg>';

    // Refresh icon — used only in conflict state, when another user has saved a
    // newer version of the document. The button keeps the same DOM slot as Edit,
    // but its icon/text/background switch to Refresh.
    var SK_REFRESH_ICON_SVG =
        '<svg width="16" height="16" viewBox="0 0 16 16" fill="none" xmlns="http://www.w3.org/2000/svg" ' +
        'aria-hidden="true" focusable="false">' +
        '<path d="M11.6651 11.2441C11.8633 11.4518 11.8551 11.7812 11.6476 11.9795C10.6796 12.903 9.3669 13.4706 7.92296 13.4707C4.97121 13.4706 2.5758 11.1011 2.53038 8.16016L1.75109 8.93848C1.54811 9.14146 1.21981 9.14127 1.01671 8.93848C0.81377 8.73539 0.812706 8.40615 1.01573 8.20312L2.67394 6.5459C2.88022 6.33961 3.21472 6.33963 3.42101 6.5459L5.07921 8.20312C5.28218 8.40609 5.28197 8.73538 5.07921 8.93848C4.87613 9.14147 4.54691 9.14152 4.34386 8.93848L3.56945 8.16309C3.61629 10.5283 5.54659 12.4315 7.92296 12.4316C9.08912 12.4316 10.1475 11.9731 10.9298 11.2266C11.1376 11.0286 11.467 11.0365 11.6651 11.2441ZM14.9835 7.06055C15.1865 7.26357 15.1874 7.59281 14.9845 7.7959L13.3263 9.4541C13.12 9.6603 12.7855 9.66034 12.5792 9.4541L10.921 7.7959C10.7185 7.59298 10.7186 7.26452 10.921 7.06152C11.124 6.85857 11.4533 6.85782 11.6564 7.06055L12.4318 7.83496C12.3841 5.47057 10.453 3.56764 8.07726 3.56738C6.91116 3.56738 5.85272 4.0261 5.07042 4.77246C4.86267 4.97063 4.53332 4.96256 4.33507 4.75488C4.13687 4.54711 4.1449 4.21778 4.35265 4.01953C5.32062 3.09613 6.63338 2.52832 8.07726 2.52832C11.0287 2.52858 13.4251 4.89827 13.4708 7.83887L14.2491 7.06055C14.452 6.8578 14.7804 6.85807 14.9835 7.06055Z" fill="white"/>' +
        '</svg>';
    // Refreshing spinner icon — used only while the Refresh request is already sent
    // and we are waiting for the host to reload the document.
    var SK_REFRESHING_ICON_SVG =
        '<svg class="sk-refreshing-icon" xmlns="http://www.w3.org/2000/svg" ' +
        'width="12" height="12" viewBox="0 0 12 12" fill="none" ' +
        'aria-hidden="true" focusable="false">' +
        '<circle cx="6" cy="6" r="5.35" stroke="#355069" stroke-opacity="0.1" stroke-width="1.3"/>' +
        '<path d="M6 0.65C7.4189 0.65 8.77968 1.21365 9.783 2.21696C10.7863 3.22027 11.35 4.58105 11.35 5.99995" ' +
        'stroke="#355069" stroke-opacity="0.55" stroke-width="1.3" stroke-linecap="round"/>' +
        '</svg>';

    const SK_PRINT_ICON_SVG =
      '<svg width="24" height="24" viewBox="0 0 24 24" fill="none" ' +
      'xmlns="http://www.w3.org/2000/svg" aria-hidden="true" focusable="false">' +
      '<path fill="currentColor" d="' + [
        'M14.3994 4C15.5867 4 16.5496 4.96311 16.5498 6.15039V8.00293H17.8486C19.3122',
        '8.00293 20.499 9.18977 20.499 10.6533V15.0537C20.4985 16.5169 19.3119 17.7031',
        '17.8486 17.7031H16.5498V17.8506C16.5498 19.038 15.5868 20.001 14.3994',
        '20.001H9.60059C8.41317 20.001 7.4502 19.038 7.4502',
        '17.8506V17.7031H6.15137C4.68794 17.7031 3.50119 16.5161 3.50098',
        '15.0527V10.6523C3.50124 9.18901 4.68798 8.00293 6.15137',
        '8.00293H7.4502V6.15039C7.45035 4.96311 8.41327 4 9.60059 4H14.3994ZM8.75098',
        '17.8506C8.75098 18.32 9.13115 18.7002 9.60059 18.7002H14.3994C14.8689 18.7002',
        '15.249 18.32 15.249 17.8506V15.4004H8.75098V17.8506ZM6.15137 9.30371C5.40578',
        '9.30371 4.80176 9.90774 4.80176 10.6533V15.0537C4.80223 15.7989 5.40608 16.4033',
        '6.15137 16.4033H7.4502V14.751C7.4502 14.4368 7.67351 14.1748 7.96973',
        '14.1143L8.10059 14.1006H15.8994C16.2584 14.1006 16.5498 14.392 16.5498',
        '14.751V16.4033H17.8486C18.5939 16.4033 19.1987 15.7989 19.1992',
        '15.0537V10.6533C19.1992 9.90774 18.5942 9.30371 17.8486 9.30371H6.15137ZM9.60059',
        '5.30078C9.13124 5.30078 8.75113 5.68108 8.75098 6.15039V8H15.249V6.15039C15.2489',
        '5.68108 14.8688 5.30078 14.3994 5.30078H9.60059Z'
      ].join(' ') + '"/></svg>';

    var DOWNLOAD_ICON_SVG = '<svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">' +
        '<path d="M19.3506 14.4995C19.7095 14.4996 20 14.791 20 15.1499V17.3071C20 18.7943 18.7948 19.9995 17.3076 19.9995H6.69336C5.20616 19.9995 4.00005 18.7943 4 17.3071V15.1499C4 14.7909 4.29141 14.4995 4.65039 14.4995C5.00938 14.4995 5.30078 14.7909 5.30078 15.1499V17.3071C5.30083 18.0763 5.92413 18.6997 6.69336 18.6997H17.3076C18.0768 18.6997 18.7001 18.0763 18.7002 17.3071V15.1499C18.7002 14.7909 18.9916 14.4995 19.3506 14.4995ZM12.001 4.00049C12.3594 4.00094 12.6502 4.29137 12.6504 4.6499V12.1519L15.0039 9.78467C15.2762 9.511 15.7192 9.50973 15.9932 9.78174C16.2668 10.054 16.2681 10.497 15.9961 10.771L12.4961 14.2935C12.3649 14.4254 12.1851 14.4994 11.999 14.4995C11.8131 14.4993 11.634 14.4253 11.5029 14.2935L8.00391 10.771C7.73196 10.497 7.73321 10.054 8.00684 9.78174C8.28083 9.50979 8.72382 9.51104 8.99609 9.78467L11.3506 12.1538V4.6499C11.3508 4.2911 11.6421 4.00049 12.001 4.00049Z" fill="currentColor"/>' +
        '</svg>';

    // Save (diskette) icon — Figma "Frame 3205" (node 15904:12420), 20×20.
    // The diskette is ONE path recoloured via currentColor: per design it has
    // only TWO colours — grey (#A8A8A8, idle/saved/rest) and black (#363636,
    // unsaved/dirty) — set per-state by the CSS class on the button. saved &
    // error are DISTINCT icons (the same diskette + a coloured corner badge),
    // NOT a recolour of the whole glyph; renderSaveButton() swaps them in.
    // Don't hand-edit the diskette path; re-export from Figma.
    //   TODO(icons): the saved/error badges below are PLACEHOLDERS built from
    //   the diskette + a check / cross badge (Figma MCP rate-limited; real
    //   nodes 15904:12441 / :12453 pending). Drop in the exact SVGs when
    //   available — nothing else changes.
    var SK_DISKETTE_PATH =
      'M14.3 5.25H8.2M14.3 5.25V9.2H8.2V5.25M14.3 5.25L14.8 5.25L18.749 9.2V16.75C18.749 17.8546 17.8536 18.75 16.749 18.75H15.8M15.8 18.75H8.2M15.8 18.75V13.15H8.2V18.75M8.2 5.25H7.25098C6.14641 5.25 5.25098 6.14543 5.25098 7.25V16.75C5.25098 17.8546 6.14641 18.75 7.25098 18.75H8.2';

    function skSvg(inner) {
      return '<svg viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg" ' +
        'width="24" height="24" aria-hidden="true" focusable="false">' + inner + '</svg>';
    }
    // idle / dirty / saving — bare diskette, colour from currentColor.
    var SK_SAVE_ICON_SVG = '<svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">' +
        '<path d="M15.1768 4.01123C15.3019 4.03616 15.4182 4.09742 15.5098 4.18896L19.8105 8.49072C19.9324 8.61261 20 8.77835 20 8.95068V17.3511C20 18.8145 18.814 20.0014 17.3506 20.0015H6.65039C5.18685 20.0015 4.00002 18.8146 4 17.3511V6.64893C4 5.18537 5.18684 3.99854 6.65039 3.99854H15.0498L15.1768 4.01123ZM6.65039 5.29932C5.90481 5.29932 5.30078 5.90334 5.30078 6.64893V17.3511C5.3008 18.0966 5.90482 18.7007 6.65039 18.7007H7.21191V13.2524C7.21191 12.8935 7.50332 12.6021 7.8623 12.6021H16.1387C16.4977 12.6021 16.7891 12.8935 16.7891 13.2524V18.7007H17.3506C18.0961 18.7006 18.7002 18.0966 18.7002 17.3511V9.21924L15.1768 5.6958V8.95068C15.1767 9.30956 14.8862 9.60092 14.5273 9.60107H7.8623C7.50333 9.60107 7.21193 9.30966 7.21191 8.95068V5.29932H6.65039ZM8.51172 18.7007H15.4883V13.9028H8.51172V18.7007ZM8.51172 8.30029H13.877V5.29932H8.51172V8.30029Z" fill="currentColor"/>' +
        '</svg>';
    // saved — diskette + teal check badge (#3FC0C4, matches the Edit button;
    // bottom-right, white halo cuts it out of the diskette).
    var SK_SAVE_ICON_ERROR = '<svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">' +
        '<path d="M19.3496 15.0991C21.6969 15.0991 23.5996 17.0021 23.5996 19.3491C23.5996 21.6961 21.6969 23.5991 19.3496 23.5991C17.0024 23.5991 15.0996 21.6961 15.0996 19.3491C15.0996 17.0022 17.0024 15.0992 19.3496 15.0991ZM21.1914 17.5093C20.9376 17.2554 20.5253 17.2554 20.2715 17.5093L19.3506 18.4302L18.4297 17.5093C18.1758 17.2554 17.7636 17.2554 17.5098 17.5093C17.256 17.7631 17.2559 18.1754 17.5098 18.4292L18.4307 19.3501L17.5098 20.272C17.2561 20.5258 17.256 20.9371 17.5098 21.1909C17.7635 21.4446 18.1749 21.4445 18.4287 21.1909L19.3506 20.269L20.2725 21.1909C20.5263 21.4445 20.9376 21.4446 21.1914 21.1909C21.4452 20.9371 21.445 20.5258 21.1914 20.272L20.2695 19.3501L21.1914 18.4292C21.4452 18.1754 21.4452 17.7631 21.1914 17.5093Z" fill="#FF274B"/>' +
        '<path fill-rule="evenodd" clip-rule="evenodd" d="M15.1768 4.01172C15.3018 4.03666 15.4183 4.09793 15.5098 4.18945L19.8105 8.49121C19.9322 8.61308 20 8.77895 20 8.95117V13.1499C20 13.5088 19.709 13.7998 19.3501 13.7998C18.9912 13.7998 18.7002 13.5088 18.7002 13.1499V9.21973L15.1768 5.69629V8.95117C15.1765 9.30982 14.886 9.60141 14.5273 9.60156H7.8623C7.50349 9.60156 7.21219 9.30992 7.21191 8.95117V5.2998H6.65039C5.90481 5.29981 5.30078 5.90383 5.30078 6.64941V17.3516C5.30106 18.0969 5.90498 18.7012 6.65039 18.7012H7.21191V13.2529C7.21191 12.8939 7.50332 12.6025 7.8623 12.6025H16.1387C16.4977 12.6025 16.7891 12.8939 16.7891 13.2529V14.0098C16.7891 14.369 16.4979 14.6602 16.1387 14.6602C15.7795 14.6602 15.4883 14.369 15.4883 14.0098V13.9033H8.51172V18.7012H13.145C13.504 18.7012 13.7951 18.9921 13.7954 19.3511C13.7957 19.7105 13.5044 20.002 13.145 20.002H6.65039C5.18701 20.002 4.00028 18.8149 4 17.3516V6.64941C4 5.18586 5.18684 3.99902 6.65039 3.99902H15.0498L15.1768 4.01172ZM8.51172 8.30078H13.877V5.2998H8.51172V8.30078Z" fill="currentColor"/>' +
        '</svg>';
    // error — diskette + red cross badge (bottom-right).
    var SK_SAVE_ICON_SAVED = '<svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">' +
        '<path d="M19.3506 15.0981C21.6977 15.0983 23.6006 17.0017 23.6006 19.3491C23.6004 21.6964 21.6976 23.5989 19.3506 23.5991C17.0034 23.5991 15.1008 21.6965 15.1006 19.3491C15.1006 17.0016 17.0033 15.0981 19.3506 15.0981ZM21.8818 17.5073C21.628 17.254 21.2166 17.2539 20.9629 17.5073L18.6592 19.8101L17.7383 18.8892C17.4844 18.6355 17.0721 18.6354 16.8184 18.8892C16.5651 19.1429 16.5651 19.5544 16.8184 19.8081L18.2002 21.1899C18.322 21.3116 18.488 21.3803 18.6602 21.3804C18.8322 21.3802 18.9974 21.3115 19.1191 21.1899L21.8818 18.4272C22.1357 18.1734 22.1357 17.7612 21.8818 17.5073Z" fill="#2FA0AF"/>' +
        '<path fill-rule="evenodd" clip-rule="evenodd" d="M15.1768 4.01172C15.3018 4.03666 15.4183 4.09793 15.5098 4.18945L19.8105 8.49121C19.9322 8.61308 20 8.77895 20 8.95117V13.1499C20 13.5088 19.709 13.7998 19.3501 13.7998C18.9912 13.7998 18.7002 13.5088 18.7002 13.1499V9.21973L15.1768 5.69629V8.95117C15.1765 9.30982 14.886 9.60141 14.5273 9.60156H7.8623C7.50349 9.60156 7.21219 9.30992 7.21191 8.95117V5.2998H6.65039C5.90481 5.29981 5.30078 5.90383 5.30078 6.64941V17.3516C5.30106 18.0969 5.90498 18.7012 6.65039 18.7012H7.21191V13.2529C7.21191 12.8939 7.50332 12.6025 7.8623 12.6025H16.1387C16.4977 12.6025 16.7891 12.8939 16.7891 13.2529V14.0098C16.7891 14.369 16.4979 14.6602 16.1387 14.6602C15.7795 14.6602 15.4883 14.369 15.4883 14.0098V13.9033H8.51172V18.7012H13.145C13.504 18.7012 13.7951 18.9921 13.7954 19.3511C13.7957 19.7105 13.5044 20.002 13.145 20.002H6.65039C5.18701 20.002 4.00028 18.8149 4 17.3516V6.64941C4 5.18586 5.18684 3.99902 6.65039 3.99902H15.0498L15.1768 4.01172ZM8.51172 8.30078H13.877V5.2998H8.51172V8.30078Z" fill="currentColor"/>' +
        '</svg>';

    // Main App — arrow-into-box icon (16×16), recoloured via currentColor.
    var SK_MAIN_APP_ICON_SVG =
      `<svg width="16" height="16" viewBox="0 0 16 16" fill="none" xmlns="http://www.w3.org/2000/svg">
        <path d="M11.5967 2.15039C12.8387 2.15039 13.8457 3.15742 13.8457 4.39941V11.6006C13.8457 12.8426 12.8387 13.8496 11.5967 13.8496H4.39551C3.15361 13.8495 2.14648 12.8425 2.14648 11.6006V10.3389C2.14648 9.98081 2.43689 9.69054 2.79492 9.69043C3.15304 9.69043 3.44336 9.98074 3.44336 10.3389V11.6006C3.44336 12.1261 3.87 12.5526 4.39551 12.5527H11.5967C12.1223 12.5527 12.5488 12.1262 12.5488 11.6006V4.39941C12.5488 3.87382 12.1223 3.44727 11.5967 3.44727H4.39551C3.87003 3.44742 3.44341 3.87391 3.44336 4.39941V5.66504C3.44336 6.02316 3.15304 6.31348 2.79492 6.31348C2.43689 6.31337 2.14648 6.0231 2.14648 5.66504V4.39941C2.14653 3.15752 3.15364 2.15054 4.39551 2.15039H11.5967ZM6.52539 5.54297C6.77775 5.28919 7.18838 5.28795 7.44238 5.54004L9.45703 7.54199C9.57946 7.66372 9.64845 7.83028 9.64844 8.00293C9.64824 8.17539 9.57939 8.34133 9.45703 8.46289L7.44238 10.4639C7.18835 10.716 6.77774 10.7148 6.52539 10.4609C6.27316 10.2069 6.27454 9.79634 6.52832 9.54395L7.42773 8.65039H0.698242C0.340375 8.65016 0.0499313 8.35984 0.0498047 8.00195C0.0498204 7.64397 0.340307 7.35374 0.698242 7.35352H7.42773L6.52832 6.45996C6.2746 6.20756 6.27324 5.79694 6.52539 5.54297Z" fill="currentColor"/>
      </svg>`;

    function pinInnerViewportScroll(doc) {
      if (!document.documentElement.hasAttribute('data-sk-ipad')) {
        return true;   // not an iPad — nothing to guard, never retry
      }

      if (doc.__skViewportScrollPinned) {
        return true;
      }

      var viewport = doc.getElementById('viewport');

      if (!viewport) {
        return false;  // editor DOM not up yet; the poller calls us again
      }

      doc.__skViewportScrollPinned = true;

      doc.documentElement.classList.add('sk-viewport-scroll-pinned');

      viewport.addEventListener('scroll', function () {
        if (viewport.scrollTop !== 0) {
            viewport.scrollTop = 0;
        }

        if (viewport.scrollLeft !== 0) {
            viewport.scrollLeft = 0;
        }
      });

      log('pinInnerViewportScroll: #viewport scroll pinned');

      return true;
    }

    function ensureEditorStyles(doc) {
      if (!doc.head) {
        return false;
      }

      let stylesheet = doc.getElementById('sk-editor-ui-styles');

      if (!stylesheet) {
        stylesheet = doc.createElement('link');
        stylesheet.id = 'sk-editor-ui-styles';
        stylesheet.rel = 'stylesheet';
        stylesheet.href = '/editor-ui.css';
        doc.head.appendChild(stylesheet);
      }

      // the bootstrap may have added this link before the header polling started
      // retry mounting even if css finishes after the polling window expires
      stylesheet.onload = function () {
        mountHeaderControls();
      };

      stylesheet.onerror = function () {
        log('Failed to load editor-ui.css');
      };

      return !!stylesheet.sheet;
    }

      function bindHeaderLogoClick(doc) {
          var headerLogo = doc.getElementById('header-logo');

          if (!headerLogo) {
              return false;
          }

          if (headerLogo.__welcomeScreenClickBound) {
              return true;
          }

          headerLogo.__welcomeScreenClickBound = true;

          headerLogo.onclick = function () {
              showOnlyOfficeWelcomeScreen();

              log('user clicked header logo → show welcome screen');
          };

          headerLogo.onmouseenter = function () {
              showTooltip('logo', headerLogo);
          };

          headerLogo.onmouseleave = hideHeaderLogoTooltip;

          return true;
      }

      function getEditTooltipText() {
          if (editModeTransition === 'opening') {
              return 'Opening Edit Mode...';
          }

          if (editModeTransition === 'exiting') {
              return 'Exiting Edit Mode...';
          }

          if (isLargeFile) {
              return 'Documents over 10 MB cannot currently be edited';
          }

          if (!canEdit) {
              return 'You need the Editor + role or higher to edit this document';
          }

          if (isDesktopClosing) {
              return 'Cancel closing the Main App to start editing';
          }

          if (isDesktopLoggingOut) {
              return 'Cancel logging out of the Main App to start editing';
          }

          return 'Only one Member can edit at a time';
      }

      function ensureEditTooltip(doc) {
          if (headerEditTooltip && headerEditTooltip.ownerDocument === doc) {
              headerEditTooltip.textContent = getEditTooltipText();

              return headerEditTooltip;
          }

          headerEditTooltip = doc.createElement('div');
          headerEditTooltip.className = 'sk-tooltip';
          headerEditTooltip.textContent = getEditTooltipText();

          if (doc.body) {
              doc.body.appendChild(headerEditTooltip);
          }

          return headerEditTooltip;
      }

      function ensureHeaderLogoTooltip(doc) {
          if (headerLogoTooltip && headerLogoTooltip.ownerDocument === doc) {
              return headerLogoTooltip;
          }

          headerLogoTooltip = doc.createElement('div');
          headerLogoTooltip.className = 'sk-tooltip';
          headerLogoTooltip.textContent = 'Discover Sharekey Office';

          if (doc.body) {
              doc.body.appendChild(headerLogoTooltip);
          }

          return headerLogoTooltip;
      }

      function hideHeaderLogoTooltip() {
          if (headerLogoTooltip) {
              headerLogoTooltip.style.display = 'none';
          }
      }

      function bindOnlyOfficeWelcomeScreen() {
          var modal = document.getElementById('welcome-screen');
          var closeButton = document.getElementById('ws-close-btn');

          if (!modal || !closeButton) {
              log('bindOnlyOfficeWelcomeScreen: modal or close button not found');
              return;
          }

          if (modal.__onlyOfficeWelcomeScreenBound) {
              return;
          }

          modal.__onlyOfficeWelcomeScreenBound = true;

          closeButton.onclick = function () {
              window.modalManager.hide('welcome-screen');

              log('user closed onlyoffice welcome screen');
          };
      }

      function showOnlyOfficeWelcomeScreen() {
          var modal = document.getElementById('welcome-screen');

          if (!modal) {
              log('showOnlyOfficeWelcomeScreen: modal element not found');
              return;
          }

          window.modalManager.show('welcome-screen');

          log('showOnlyOfficeWelcomeScreen');
      }

      function hideEditTooltip() {
          if (!headerEditTooltip) {
              return;
          }

          headerEditTooltip.style.display = 'none';
      }

      function getDownloadTooltipText() {
          if (isDownloadStartingTooltipVisible) {
              return 'Starting download...';
          }

          if (isDownloadingTooltipVisible) {
              return 'Please wait until the current download is finished';
          }

          if (!canDownload) {
              return 'Download is disabled';
          }

          return 'Download';
      }

      function ensureDownloadTooltip(doc) {
          if (headerDownloadTooltip && headerDownloadTooltip.ownerDocument === doc) {
              headerDownloadTooltip.textContent = getDownloadTooltipText();

              return headerDownloadTooltip;
          }

          headerDownloadTooltip = doc.createElement('div');
          headerDownloadTooltip.className = 'sk-tooltip';
          headerDownloadTooltip.textContent = getDownloadTooltipText();

          if (doc.body) {
              doc.body.appendChild(headerDownloadTooltip);
          }

          return headerDownloadTooltip;
      }

      function hideDownloadTooltip() {
          if (!headerDownloadTooltip) {
              return;
          }

          headerDownloadTooltip.style.display = 'none';
      }

      function getSaveTooltipText() {
          switch (currentSaveState) {
              case 'idle':
                  return 'No unsaved changes';
              case 'dirty':
                  return 'Save';
              case 'saving':
                  return 'Saving…';
              case 'saved':
                  return 'All changes saved';
              case 'error':
                  return 'Couldn’t save — click to retry';
              default:
                  return 'Save';
          }
      }

      function ensureSaveTooltip(doc) {
          if (headerSaveTooltip && headerSaveTooltip.ownerDocument === doc) {
              headerSaveTooltip.textContent = getSaveTooltipText();

              return headerSaveTooltip;
          }

          headerSaveTooltip = doc.createElement('div');
          headerSaveTooltip.className = 'sk-tooltip';
          headerSaveTooltip.textContent = getSaveTooltipText();

          if (doc.body) {
              doc.body.appendChild(headerSaveTooltip);
          }

          return headerSaveTooltip;
      }

      function getPrintTooltipText() {
          if (!canDownload) {
              return 'Print is disabled';
          }

          if (!isPrintReady) {
              return 'Document is loading';
          }

          return isPreparingPrint ? 'Preparing to print...' : 'Print';
      }

      function ensurePrintTooltip(doc) {
          if (!headerPrintTooltip || headerPrintTooltip.ownerDocument !== doc) {
              headerPrintTooltip = doc.createElement('div');
              headerPrintTooltip.className = 'sk-tooltip';
              doc.body.appendChild(headerPrintTooltip);
          }

          headerPrintTooltip.textContent = getPrintTooltipText();

          return headerPrintTooltip;
      }

      function positionTooltip(tooltip, button) {
          var doc = button.ownerDocument;
          var TOOLTIP_SCREEN_PADDING = 8;
          var TOOLTIP_OFFSET = 6;
          var rect = button.getBoundingClientRect();
          var tooltipRect = tooltip.getBoundingClientRect();
          var left = rect.left + rect.width / 2 - tooltipRect.width / 2;
          var top = rect.bottom + TOOLTIP_OFFSET;
          var maxLeft = doc.documentElement.clientWidth - tooltipRect.width - TOOLTIP_SCREEN_PADDING;

          if (left < TOOLTIP_SCREEN_PADDING) {
              left = TOOLTIP_SCREEN_PADDING;
          }

          if (left > maxLeft) {
              left = maxLeft;
          }

          tooltip.style.left = left + 'px';
          tooltip.style.top = top + 'px';
      }

      function showTooltip(type, button) {
          if (document.documentElement.hasAttribute('data-sk-ipad')) {
              return;
          }

          var doc = button.ownerDocument;
          var tooltip;

          if (type === 'save') {
              tooltip = ensureSaveTooltip(doc);
          } else if (type === 'print') {
              tooltip = ensurePrintTooltip(doc);
          } else if (type === 'edit') {
              tooltip = ensureEditTooltip(doc);
          } else if (type === 'download') {
              tooltip = ensureDownloadTooltip(doc);
          } else if (type === 'logo') {
              tooltip = ensureHeaderLogoTooltip(doc);
          }

          if (!tooltip) {
              return;
          }

          tooltip.style.display = 'block';

          positionTooltip(tooltip, button);
      }

      function hideSaveTooltip() {
          if (!headerSaveTooltip) {
              return;
          }

          headerSaveTooltip.style.display = 'none';
      }

      function onEditTabClick() {
          if (!headerEditBtn) {
              return;
          }

          if (!canEdit) {
              showViewOnlyModeModal(true);

              return;
          }

          if (lockHolder && !lockHolder.isSelf) {
              showViewerModeModal(true);

              log('user clicked disabled Edit button: lock held by ' + (lockHolder.userName || 'Someone'));
          }
      }

      // Edit-button click — reuses the existing host postMessage flow that the
      // old outer-page #mode-button used (request-edit-mode / mode-changed). The
      // host drives the actual mode flip back via set-mode → handleSetMode, which
      // re-renders the button.
      async function onEditButtonClick() {
          if (!pm || !headerEditBtn || headerEditBtn.disabled) {
              return;
          }

          // Refresh is not an edit-right action: it only asks the host to reload the
          // fresh document bytes. Allow it even when canEdit=false, but only once the
          // conflicting editor released the lock.
          if (conflictState) {
              log('user clicked Refresh after conflict → reload-request');
              pm.toHost({ type: 'reload-request' });
              renderRefreshingButton();
              return;
          }

          if (!canEdit) {
              showViewOnlyModeModal(true);

              return;   // role has no edit right — refuse (button shouldn't exist anyway)
          }

          if (isDesktopClosing || isDesktopLoggingOut) {
              showDesktopClosingModal(true);

              return;
          }

          if (currentMode === 'view') {
              log('user clicked Edit → request-edit-mode');
              editModeTransition = 'opening';
              renderEditButton();
              window.dispatchEvent(new CustomEvent('host-response-start', {
                  detail: {
                      key: 'edit-mode'
                  }
              }));
              pm.toHost({ type: 'request-edit-mode' });
          } else if (currentMode === 'edit') {
              // The host releases the edit lock as soon as it receives mode-changed
              log('user clicked Edit (editing) → save before exiting Edit Mode');
              editModeTransition = 'exiting';
              renderEditButton();

              const canExitEditMode = await pm.saveBeforeExitingEditMode();

              if (editModeTransition !== 'exiting') {
                  return;
              }

              if (!canExitEditMode) {
                  editModeTransition = null;
                  renderEditButton();

                  return;
              }

              window.dispatchEvent(new CustomEvent('host-response-start', {
                  detail: {
                      key: 'edit-mode'
                  }
              }));
              pm.toHost({ type: 'mode-changed', mode: 'view' });
          }
      }

    // Diskette click → save now. Only meaningful when there's something to do:
    // 'dirty' (save) or 'error' (retry). 'idle'/'saving'/'saved' are no-ops (the
    // button is also `disabled` in those states, but guard defensively).
    // Delegates to wrapper-postmessage's requestManualSave, which runs the same
    // capture → x2t → `saved` path as autosave and drives the state back via
    // skSetSaveState.
    function onSaveButtonClick() {
      if (!pm || (currentSaveState !== 'dirty' && currentSaveState !== 'error')) {
          return;
      }

      log('user clicked Save (' + currentSaveState + ') → requestManualSave');
      pm.requestManualSave();
    }

    let reopenedMainAppWindow;

    function focusMainAppWindow() {
      // Tab focus MUST run synchronously inside the click turn — browsers do
      // not grant cross-tab focus from async postMessage handlers (so the
      // host calling window.focus() on `focus-request` is a no-op).
      // window.open('', name) is the reliable primitive when the host tab was
      // given window.name before opening the editor (PROTOCOL.md).
      //
      // Never read cross-origin opener properties (name, closed, location …)
      // — the editor (office.origin) and host (app.origin) are different
      // origins; use the agreed window name directly.
      var MAIN_APP_WINDOW_NAME = 'main-app';

        if (!window.opener || window.opener.closed) {
            if (reopenedMainAppWindow && !reopenedMainAppWindow.closed) {
                reopenedMainAppWindow.focus();
            } else if (!window.recoveredOfficeTransport) {
                const appOrigin = window.officeEditorContext?.appOrigin ?? window.HOST_ORIGIN;
                reopenedMainAppWindow = window.open(appOrigin, '_blank');
            }

            return;
        }

      try {
        var target = window.open('', MAIN_APP_WINDOW_NAME);

        if (target && target !== window) {
          log('Main App → window.open("", "' + MAIN_APP_WINDOW_NAME + '")');
        }
      } catch (e) {
        log('Main App window.open failed: ' + e.message);
      }
    }

    function skGoToMainApp() {
      log('user clicked Main App');
      focusMainAppWindow();
    }

    window.skGoToMainApp = skGoToMainApp;

      function mountDownloadButton(doc) {
          var existing = doc.getElementById('download-btn');

          if (existing) {
              headerDownloadBtn = existing;

              if (existing.parentNode) {
                  existing.parentNode.onmouseenter = function () {
                      if (headerDownloadBtn) {
                          showTooltip('download', headerDownloadBtn);
                      }
                  };
                  existing.parentNode.onmouseleave = hideDownloadTooltip;
              }

              renderDownloadButton();

              return true;
          }

          var nativeSaveSlot = doc.getElementById('slot-btn-dt-save');
          var parent = nativeSaveSlot && nativeSaveSlot.parentNode;

          if (!parent) {
              return false;
          }

          var slot = doc.createElement('div');
          slot.className = 'download-slot';
          slot.onmouseenter = function () {
              if (headerDownloadBtn) {
                  showTooltip('download', headerDownloadBtn);
              }
          };
          slot.onmouseleave = hideDownloadTooltip;

          var btn = doc.createElement('button');

          btn.id = 'download-btn';
          btn.className = 'download-btn';
          btn.type = 'button';
          btn.disabled = !canDownload;
          btn.innerHTML =
              '<span class="download-btn__icon">' +
              DOWNLOAD_ICON_SVG +
              '</span>';

          btn.onclick = function () {
              if (!pm || !canDownload || isDownloadStarting || isDownloading) {
                  return;
              }

              log('user clicked Download');

              isDownloadStarting = true;
              isDownloadStartingTooltipVisible = false;
              isDownloadingTooltipVisible = false;

              headerDownloadBtn.disabled = true;

              downloadStartingTooltipTimer = setTimeout(function () {
                  downloadStartingTooltipTimer = null;

                  if (!isDownloadStarting) {
                      return;
                  }

                  isDownloadStartingTooltipVisible = true;
                  renderDownloadButton();
              }, 300);

              pm.downloadCurrentFile(function () {
                  if (downloadStartingTooltipTimer) {
                      clearTimeout(downloadStartingTooltipTimer);
                      downloadStartingTooltipTimer = null;
                  }

                  isDownloadStarting = false;
                  isDownloading = true;

                  downloadingTooltipTimer = setTimeout(function () {
                      downloadingTooltipTimer = null;

                      if (!isDownloading) {
                          return;
                      }

                      isDownloadStartingTooltipVisible = false;
                      isDownloadingTooltipVisible = true;
                      renderDownloadButton();
                  }, 300);
              })
                  .catch(function (e) {
                      log('download failed: ' + (e && e.message ? e.message : e));
                  })
                  .then(function () {
                      if (downloadStartingTooltipTimer) {
                          clearTimeout(downloadStartingTooltipTimer);
                          downloadStartingTooltipTimer = null;
                      }

                      if (downloadingTooltipTimer) {
                          clearTimeout(downloadingTooltipTimer);
                          downloadingTooltipTimer = null;
                      }

                      isDownloadStarting = false;
                      isDownloading = false;
                      isDownloadStartingTooltipVisible = false;
                      isDownloadingTooltipVisible = false;

                      renderDownloadButton();
                  });
          };

          slot.appendChild(btn);

          // Put Download at the end of the quick-access controls
          parent.appendChild(slot);

          headerDownloadBtn = btn;

          renderDownloadButton();

          log('mountHeaderControls: Download button injected into quick-access toolbar');

          return true;
      }

    // Edit button → trailing <li> in the toolbar tab strip
    // (section.tabs > ul[role="tablist"], Mixtbar.js:113), right after "View".
    function mountEditButton(doc) {
      // Always mount; renderEditButton hides it (display:none) when canEdit is
      // false — visibility-based, not DOM removal, so a permissions/iframe
      // timing race can never leave a "visible-but-dead" button.
      var existing = doc.getElementById('sk-edit-btn');

      if (existing) {
          headerEditBtn = existing;

          if (existing.parentNode) {
            existing.parentNode.onclick = onEditTabClick;
            existing.parentNode.onmouseenter = function() {
                if (headerEditBtn && headerEditBtn.classList.contains('is-locked')) {
                    showTooltip('edit', headerEditBtn);
                }
            };
            existing.parentNode.onmouseleave = hideEditTooltip;
          }

          renderEditButton();

          return true;
        }
      var anchor = doc.querySelector('.tabs ul[role="tablist"]') ||
                   doc.querySelector('ul[role="tablist"]');

      if (!anchor) {
          return false;
      }

      var slot = doc.createElement('li');
      slot.className = 'sk-edit-tab';
      slot.onclick = onEditTabClick;
      slot.onmouseenter = function() {
          if (headerEditBtn && headerEditBtn.classList.contains('is-locked')) {
              showTooltip('edit', headerEditBtn);
          }
      };
      slot.onmouseleave = hideEditTooltip;
      var btn = doc.createElement('button');
      btn.id = 'sk-edit-btn';
      btn.className = 'sk-edit-btn';
      btn.type = 'button';
      btn.innerHTML =
        '<span class="sk-edit-btn__icon">' + SK_EDIT_ICON_SVG + '</span>' +
        '<span class="sk-edit-btn__label">Edit</span>';
      btn.onclick = function (e) {
          e.stopPropagation();

          onEditButtonClick();
      };
      slot.appendChild(btn);
      anchor.appendChild(slot);

      headerEditBtn = btn;
      renderEditButton();
      log('mountHeaderControls: Edit button injected into toolbar tab strip');

      return true;
    }

    // "<who> is editing the document…" label → a trailing <li> in the tab strip,
    // immediately right of the Edit button. Visibility + text driven by
    // renderEditingLabel (hidden when the lock is free in view mode). Anchored
    // off the Edit <li>, so it returns false until that exists.
    function mountEditingLabel(doc) {
      // Always mount; renderEditingLabel keeps it hidden when canEdit is false.
      var existing = doc.getElementById('sk-editing-label');

      if (existing) {
          headerEditingLabel = existing;
          renderEditingLabel();
          return true;
      }

      if (!headerEditBtn) {
          return false;                 // mount the Edit button first
      }

      var editLi = headerEditBtn.parentNode;            // the .sk-edit-tab <li>

      if (!editLi || !editLi.parentNode) {
          return false;
      }

      var slot = doc.createElement('li');
      slot.className = 'sk-editing-tab';
      var span = doc.createElement('span');
      span.id = 'sk-editing-label';
      span.className = 'sk-editing-label';
      slot.appendChild(span);
      // Insert right after the Edit <li> so it flows to its right in the tab row.
      editLi.parentNode.insertBefore(slot, editLi.nextSibling);

      headerEditingLabel = span;
      renderEditingLabel();
      log('mountHeaderControls: editing label injected into toolbar tab strip');

      return true;
    }

    // Save (diskette) button → injected in place of the native quick-access
    // Save slot (#slot-btn-dt-save, Header.js:149), which we hide via CSS.
    function mountSaveButton(doc) {
      var existing = doc.getElementById('sk-save-btn');

        if (existing) {
            headerSaveBtn = existing;
            existing.onmouseenter = function() {
                if (headerSaveBtn) {
                    showTooltip('save', headerSaveBtn);
                }
            };
            existing.onmouseleave = hideSaveTooltip;

            renderSaveButton();

            return true;
        }

      var nativeSlot = doc.getElementById('slot-btn-dt-save');

      if (!nativeSlot || !nativeSlot.parentNode) {
          return false;
      }

      var slot = doc.createElement('div');
      slot.className = 'sk-save-slot';
      var btn = doc.createElement('button');
      btn.id = 'sk-save-btn';
      btn.className = 'sk-save-btn sk-save-btn--idle';
      btn.type = 'button';
      btn.innerHTML = '<span class="sk-save-btn__icon">' + SK_SAVE_ICON_SVG + '</span>';
      btn.onclick = onSaveButtonClick;
      btn.onmouseenter = function() {
          if (headerSaveBtn) {
              showTooltip('save', headerSaveBtn);
          }
      };
      btn.onmouseleave = hideSaveTooltip;
      slot.appendChild(btn);
      // Insert where the diskette was (before the now-hidden native slot).
      nativeSlot.parentNode.insertBefore(slot, nativeSlot);

      headerSaveBtn = btn;
      renderSaveButton();
      log('mountHeaderControls: Save button injected into quick-access toolbar');

      return true;
    }

    function mountPrintButton(doc) {
      const nativeSaveSlot = doc.getElementById('slot-btn-dt-save');
      const saveSlot = headerSaveBtn && headerSaveBtn.parentNode;
      const anchor = saveSlot || nativeSaveSlot;

      if (!anchor || !anchor.parentNode) {
        return false;
      }

      let button = doc.getElementById('sk-print-btn');
      let slot = button && button.parentNode;

      if (!button) {
        slot = doc.createElement('div');
        slot.className = 'sk-print-slot';
        button = doc.createElement('button');
        button.id = 'sk-print-btn';
        button.className = 'sk-print-btn';
        button.type = 'button';
        button.setAttribute('aria-label', 'Print');
        button.setAttribute('aria-keyshortcuts', /Mac/.test(navigator.platform)
          ? 'Meta+P' : 'Control+P');
        button.innerHTML = SK_PRINT_ICON_SVG;
        button.onclick = onPrintButtonClick;
        slot.appendChild(button);
        slot.onmouseenter = function () { showTooltip('print', button); };
        slot.onmouseleave = function () {
          if (headerPrintTooltip) {
            headerPrintTooltip.style.display = 'none';
          }
        };
      }

      if (saveSlot) {
        if (slot.previousSibling !== saveSlot) {
          saveSlot.parentNode.insertBefore(slot, saveSlot.nextSibling);
        }
      } else if (slot.nextSibling !== nativeSaveSlot) {
        nativeSaveSlot.parentNode.insertBefore(slot, nativeSaveSlot);
      }

      headerPrintBtn = button;
      renderPrintButton();

      return true;
    }

    // Main App button → header-right, immediately before the search slot
    // (#slot-btn-search, Header.js). Skipped in standalone mode (no opener).
    function mountMainAppButton(doc) {
      var existing = doc.getElementById('sk-main-app-btn');

      if (existing) {
        headerMainAppBtn = existing;
        return true;
      }

      var searchSlot = doc.getElementById('slot-btn-search') ||
        doc.querySelector('[data-layout-name="header-search"]');
      var parent = searchSlot && searchSlot.parentNode;

      if (!parent) {
        parent = doc.querySelector('#box-tools') ||
          doc.querySelector('.extra-right') ||
          doc.querySelector('.box-tools');
      }

      if (!parent) {
          return false;
      }

      var slot = doc.createElement('div');
      slot.className = 'sk-main-app-slot';
      var btn = doc.createElement('button');
      btn.id = 'sk-main-app-btn';
      btn.className = 'sk-main-app-btn';
      btn.type = 'button';
      var mainAppTitle = window.SK_DESKTOP_TRANSPORT ? 'Main App' : 'Main Tab';
      btn.innerHTML =
        '<span class="sk-main-app-btn__icon">' + SK_MAIN_APP_ICON_SVG + '</span>' +
        '<span class="sk-main-app-btn__label">' + mainAppTitle + '</span>';

      btn.onclick = function (e) {
        e.stopPropagation();

          if (window.SK_DESKTOP_TRANSPORT) {
              if (pm) {
                  pm.toHost({ type: 'focus' });
              }

              return;
          }

        // Click lands in the OnlyOffice iframe — call the editor root
        // (edit.html) synchronously so user activation reaches window.open().
        var topWin = doc.defaultView && doc.defaultView.top;

        if (topWin && typeof topWin.skGoToMainApp === 'function') {
          topWin.skGoToMainApp();
        }
      };

      slot.appendChild(btn);

      if (searchSlot && searchSlot.parentNode) {
          searchSlot.parentNode.insertBefore(slot, searchSlot);
      } else {
          parent.appendChild(slot);
      }

      headerMainAppBtn = btn;
      log('mountHeaderControls: Main App button injected into header-right');

      return true;
    }

      // Mount controls inside the editor iframe after CSS and toolbar anchors
      // are ready. Callers retry until all controls are in place.
      function mountHeaderControls() {
          var iframe = document.querySelector('iframe[name="frameEditor"]');

          if (!iframe || !iframe.contentDocument) {
              return false;
          }
          var doc = iframe.contentDocument;

          // Wait for CSS before measuring or positioning header controls.
          if (!ensureEditorStyles(doc)) {
              return false;
          }

          bindHeaderLogoClick(doc);
          pinInnerViewportScroll(doc);
          bindBlockedEditAttemptListeners();

          // Mount both controls; each is idempotent and anchored independently
          // (tab strip vs quick-access toolbar render at different times), so we
          // only report "done" once BOTH are in place — the poller keeps trying
          // until then.

          var isIPad = document.documentElement.hasAttribute('data-sk-ipad');
          var isFirefox = navigator.userAgent.indexOf('Firefox/') !== -1;
          var shouldMountMainAppButton = !isIPad && !isFirefox && (window.SK_DESKTOP_TRANSPORT || hasOpener);
          var undoButton = doc.getElementById('slot-btn-dt-undo');
          var redoButton = doc.getElementById('slot-btn-dt-redo');
          var slideshowButton = doc.getElementById('slot-btn-dt-start-over');
          var slideshowInnerButton = slideshowButton.querySelector('button');

          if (pm.isExternal) {
              undoButton.style.display = 'none';
              redoButton.style.display = 'none';
              slideshowButton.style.display = 'none';

              var externalEditDone = mountEditButton(doc);

              mountEditingLabel(doc);

              var externalDownloadDone = mountDownloadButton(doc);
              var externalPrintDone = mountPrintButton(doc);
              var externalMainAppDone = !shouldMountMainAppButton || mountMainAppButton(doc);

              applyEditorLayout();

              return externalEditDone && externalDownloadDone && externalMainAppDone &&
                  externalPrintDone;
          }

          undoButton.querySelector('button').innerHTML = '<svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">' +
              '<path d="M7.71484 4.67893C7.96945 4.42621 8.38083 4.4275 8.63379 4.68186C8.88671 4.93644 8.88528 5.34777 8.63086 5.6008L6.21582 8.00021H13.75C16.6494 8.00021 18.9998 10.3509 19 13.2502C18.9999 16.1496 16.6495 18.5002 13.75 18.5002H11.5C11.1413 18.5 10.8508 18.2095 10.8506 17.8508C10.8506 17.4919 11.1412 17.2006 11.5 17.2004H13.75C15.9315 17.2004 17.7001 15.4317 17.7002 13.2502C17.7 11.0689 15.9314 9.301 13.75 9.301H6.23926L8.63086 11.6789C8.88541 11.9319 8.8866 12.3432 8.63379 12.5979C8.38075 12.8525 7.96948 12.8538 7.71484 12.6008L4.25684 9.16428C4.1019 9.04538 4.00004 8.86082 4 8.65061V8.63889C4.00023 8.46607 4.06977 8.29976 4.19238 8.17795L7.71484 4.67893Z" fill="currentColor"/>' +
              '</svg>';
          redoButton.querySelector('button').innerHTML = '<svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">' +
              '<path d="M15.3662 4.68145C15.6192 4.42699 16.0305 4.42569 16.2852 4.67852L19.8076 8.17754C19.9303 8.29939 19.9998 8.4656 20 8.63848C20 8.64035 19.999 8.64247 19.999 8.64434C19.999 8.64621 20 8.64832 20 8.6502C19.9999 8.86067 19.8975 9.04502 19.7422 9.16387L16.2852 12.6004C16.0305 12.8534 15.6192 12.8521 15.3662 12.5975C15.1133 12.3428 15.1146 11.9315 15.3691 11.6785L17.7607 9.30059H10.25C8.06861 9.30059 6.30002 11.0685 6.2998 13.2498C6.29993 15.4312 8.06855 17.2 10.25 17.2H12.5C12.8588 17.2002 13.1494 17.4915 13.1494 17.8504C13.1492 18.209 12.8587 18.4996 12.5 18.4998H10.25C7.35058 18.4998 5.00013 16.1492 5 13.2498C5.00021 10.3505 7.35063 7.99981 10.25 7.99981H17.7842L15.3691 5.60039C15.1146 5.34737 15.1133 4.93606 15.3662 4.68145Z" fill="currentColor"/>' +
              '</svg>';
          if (slideshowInnerButton) {
              slideshowInnerButton.innerHTML = '<svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">' +
                  '<path d="M17.8506 4.99951C19.3141 4.99962 20.5 6.18739 20.5 7.65088V16.3511C20.4996 17.8143 19.3138 19.0004 17.8506 19.0005H6.15039C4.68706 19.0005 3.50037 17.8143 3.5 16.3511V7.65088C3.5 6.18732 4.68684 4.99951 6.15039 4.99951H17.8506ZM6.15039 6.30127C5.40481 6.30127 4.80078 6.9053 4.80078 7.65088V16.3511C4.80115 17.0963 5.40504 17.7007 6.15039 17.7007H17.8506C18.5959 17.7006 19.1998 17.0963 19.2002 16.3511V7.65088C19.2002 6.90536 18.5961 6.30137 17.8506 6.30127H6.15039Z" fill="currentColor"/>' +
                  '<path class="slideshow-play-icon" d="M14.7587 11.5704C15.0843 11.7642 15.0843 12.2358 14.7587 12.4296L10.7762 14.8002C10.4429 14.9985 10.0205 14.7584 10.0205 14.3705L10.0205 9.62949C10.0205 9.24163 10.4429 9.00146 10.7762 9.19985L14.7587 11.5704Z" fill="#0F8CC9"/>' +
                  '</svg>';
          }
          var editDone = mountEditButton(doc);
          mountEditingLabel(doc);              // anchored off the Edit <li>; no-op if edit not mounted yet
          var saveDone = mountSaveButton(doc);
          var printDone = mountPrintButton(doc);
          var downloadDone = mountDownloadButton(doc);
          var mainAppDone = !shouldMountMainAppButton || mountMainAppButton(doc);

          applyEditorLayout();

          return editDone && saveDone && printDone && mainAppDone && downloadDone;
      }

    function updateEditorLayoutRole() {
      const role = { type: type, canEdit: isEditorRoleKnown ? canEdit : null };
      window.editorLayoutRole = role;

      const iframe = document.querySelector('iframe[name="frameEditor"]');
      const editorWindow = iframe && iframe.contentWindow;

      if (editorWindow && typeof editorWindow.setEditorLayoutRole === 'function') {
        editorWindow.setEditorLayoutRole(role);
      }
    }

    function applyEditorLayout() {
      updateEditorLayoutRole();

      const iframe = document.querySelector('iframe[name="frameEditor"]');
      const editorWindow = iframe && iframe.contentWindow;
      const doc = iframe && iframe.contentDocument;
      const namespace = editorWindow && (editorWindow.DE || editorWindow.SSE || editorWindow.PE);
      const controllers = namespace && namespace.controllers;
      const viewportController = controllers && controllers.Viewport;
      const viewport = viewportController && viewportController.viewport;
      const notifications = editorWindow && editorWindow.Common && editorWindow.Common.NotificationCenter;
      const title = doc && doc.getElementById('box-document-title');
      const downloadSlot = headerDownloadBtn && headerDownloadBtn.parentNode;
      const isReady = viewport && notifications && title && downloadSlot && headerEditBtn && headerEditingLabel;

      if (!viewport || !notifications || !doc) {
        return;
      }

      if (!editorLayoutState || editorLayoutState.document !== doc) {
        editorLayoutState = {
          document: doc,
          updating: false,
          isViewer: null
        };
        notifications.on('app:face layout:changed tab:active', applyEditorLayout);
      }

      const state = editorLayoutState;

      if (state.updating) {
        return;
      }

      state.updating = true;

      try {
        let layoutChanged = false;

        if (isReady) {
          doc.body.classList.add('sk-header-top');
        }

        if (title) {
          const titlePanel = viewport.vlayout.getItem('title');
          const headerHeight = title.getBoundingClientRect().height;

          if (headerHeight > 0 && headerHeight !== titlePanel.height) {
            titlePanel.height = headerHeight;
            layoutChanged = true;
          }
        }

        if (!isReady) {
          if (layoutChanged) {
            viewportController.onLayoutChanged('window');
          }

          // keep the loading screen until the header is ready; a later mount or
          // layout notification retries this function and finishes loading below
          return;
        }

        const isViewer = !canEdit;
        layoutChanged = layoutChanged || state.isViewer !== isViewer;
        let actions = doc.getElementById('sk-header-actions');

        if (!actions) {
          actions = doc.createElement('div');
          actions.id = 'sk-header-actions';
          downloadSlot.parentNode.insertBefore(actions, downloadSlot.nextSibling);
        }

        function moveControl(element, parent) {
          if (element && element.parentNode !== parent) {
            parent.appendChild(element);
            layoutChanged = true;
          }
        }

        moveControl(headerEditBtn.parentNode, actions);
        moveControl(headerEditingLabel.parentNode, actions);
        moveControl(doc.getElementById('box-right-btn-group'), title);

        doc.body.classList.toggle('sk-role-viewer', isViewer);
        doc.body.classList.toggle('sk-viewer-compact', isViewer && type !== 'cell');
        doc.body.classList.toggle('sk-viewer-sheet', isViewer && type === 'cell');

        const rightPanel = viewport.hlayout.getItem('right');
        const rightResizer = rightPanel && rightPanel.resize && rightPanel.resize.el;

        if (rightResizer) {
          rightResizer.addClass('sk-viewer-right-resizer');
        }

        state.isViewer = isViewer;

        const toolbarController = controllers.Toolbar;
        const toolbar = toolbarController && toolbarController.toolbar;
        const needsHomeTab = isViewer && type === 'cell' && toolbar && toolbar.$tabs && !toolbar.isTabActive('home') && !toolbar.isTabActive('data');

        if (needsHomeTab) {
          toolbar.setTab('home');
        }

        if (layoutChanged) {
          viewportController.onLayoutChanged('window');

          if (viewportController.searchBar) {
            viewportController.searchBar.onLayoutChanged();
          }
        }
      } finally {
        state.updating = false;
      }

      const canFinishEditorLoading = isDocumentReady && (!watermarkText || isInitialWatermarkReady);

      if (canFinishEditorLoading && typeof editorWindow.finishEditorLoading === 'function') {
        editorWindow.finishEditorLoading();
      }
    }

    function autoLoadFixture() {
      log('standalone mode — auto-loading ' + fixtureUrl);
      fetch(fixtureUrl).then(function (r) {
        if (!r.ok) {
            throw new Error('fixture fetch ' + r.status);
        }

        return r.arrayBuffer();
      }).then(function (buf) {
        if (!window.X2TBridge) {
            throw new Error('X2TBridge not available');
        }

        return window.X2TBridge.convertToBin(new Uint8Array(buf), 'sample.' + fixtureExt);
      }).then(function (bin) {
        log('fixture converted, bin=' + bin.length + ' bytes — calling editor.openDocument');
        // Register x2t-extracted media into the editor iframe before
        // openDocument so image references resolve. Same logic as
        // wrapper-postmessage.js — duplicated rather than shared because
        // standalone mode skips the postmessage path entirely.
        if (pm && typeof pm.registerExtractedMedia === 'function') {
          pm.registerExtractedMedia();
        }
        editorInstance.openDocument(bin);
      }).catch(function (err) {
        log('auto-load failed: ' + err.message);
      });
    }

      var WATERMARK_WIDTH = 1200;
      var WATERMARK_ROTATION_ANGLE = 30;
      var FORM_WATERMARK_COLOR = opacity => `rgba(146, 149, 151, ${opacity || 1})`;
      var WATERMARK_NORMAL_OPACITY = 0.45;
      var WATERMARK_ROTATED_OPACITY = 0.85;
      var WATERMARK_FONT_FAMILY = 'Arial';

      function getSlideWatermarkSize() {
          var presentation = editorApi && editorApi.WordControl && editorApi.WordControl.m_oLogicDocument;
          var hasPresentationSize = !!(presentation && typeof presentation.GetWidthMM === 'function' && typeof presentation.GetHeightMM === 'function');

          if (!hasPresentationSize) {
              return null;
          }

          var width = presentation.GetWidthMM();
          var height = presentation.GetHeightMM();

          return {
              svgWidth: WATERMARK_WIDTH,
              svgHeight: Math.round(WATERMARK_WIDTH * height / width),
              width: width,
              height: height
          };
      }

      function getCellWatermarkSize() {
          var iframe = document.querySelector('iframe[name="frameEditor"]');

          if (!iframe) {
              return null;
          }

          var PIXELS_PER_INCH = 96;
          var MILLIMETERS_PER_INCH = 25.4;

          return {
              svgWidth: iframe.clientWidth,
              svgHeight: iframe.clientHeight,
              width: iframe.clientWidth / PIXELS_PER_INCH * MILLIMETERS_PER_INCH,
              height: iframe.clientHeight / PIXELS_PER_INCH * MILLIMETERS_PER_INCH
          };
      }

      function getWatermarkTextWidth(text, fontSize) {
          var canvas = document.createElement('canvas');
          var context = canvas.getContext('2d');

          context.font = `${fontSize}px${WATERMARK_FONT_FAMILY}`;

          return context.measureText(text).width;
      }

      function createWatermarkSvg(width, height) {
          var normalColor = {
              color: FORM_WATERMARK_COLOR(),
              opacity: WATERMARK_NORMAL_OPACITY
          };
          var rotatedColor = {
              color: FORM_WATERMARK_COLOR(),
              opacity: WATERMARK_ROTATED_OPACITY
          };

          var WATERMARK_ADDITIONAL_TEXT_HEIGHT = 5;
          var WATERMARK_LINES_GAP = 145;
          var WATERMARK_ROTATED_FONT_SIZE = 18;
          var WATERMARK_NORMAL_FONT_SIZE = 12;

          var normalTextHeight = WATERMARK_NORMAL_FONT_SIZE + WATERMARK_ADDITIONAL_TEXT_HEIGHT;
          var rotatedTextHeight = WATERMARK_ROTATED_FONT_SIZE + WATERMARK_ADDITIONAL_TEXT_HEIGHT;
          var normalMargin = WATERMARK_LINES_GAP + normalTextHeight;
          var rotatedMargin = WATERMARK_LINES_GAP + rotatedTextHeight;

          var normalTextWidth = getWatermarkTextWidth(watermarkText, WATERMARK_NORMAL_FONT_SIZE);
          var rotatedTextWidth = getWatermarkTextWidth(watermarkText, WATERMARK_ROTATED_FONT_SIZE);

          var MAX_STRING_LENGTH_TO_ADAPT = 30;
          var adaptedRotatedTextWidth = watermarkText.length <= MAX_STRING_LENGTH_TO_ADAPT ? rotatedTextWidth / 1.3 : rotatedTextWidth;

          var normalLinesCount = Math.ceil(height / normalMargin);
          var rotatedLinesCount = Math.ceil((height + width) / rotatedMargin);
          var normalRepeats = Math.ceil(width / normalTextWidth) + 1;
          var rotationAngleSin = Math.sin(WATERMARK_ROTATION_ANGLE * Math.PI / 180);

          var svg = '<svg xmlns="http://www.w3.org/2000/svg" ' +
              'width="' + width + '" ' +
              'height="' + height + '" ' +
              'viewBox="0 0 ' + width + ' ' + height + '">';

          for (var normalLine = 1; normalLine <= normalLinesCount; normalLine++) {
              svg += '<text ' +
                  'x="0" ' +
                  'y="' + normalLine * normalMargin + '" ' +
                  'font-family="' + WATERMARK_FONT_FAMILY + '" ' +
                  'font-size="' + WATERMARK_NORMAL_FONT_SIZE + '" ' +
                  'fill="' + normalColor.color + '" ' +
                  'fill-opacity="' + normalColor.opacity + '">' +
                  watermarkText.repeat(normalRepeats) +
                  '</text>';
          }

          svg += '<g transform="rotate(-' +
              WATERMARK_ROTATION_ANGLE +
              ')">';

          for (var rotatedLine = 1; rotatedLine <= rotatedLinesCount; rotatedLine++) {
              var currentMarginTop = rotatedLine * rotatedMargin;
              var rotatedRepeats = Math.ceil((currentMarginTop * (1 / rotationAngleSin)) / adaptedRotatedTextWidth) + 1;

              svg += '<text ' +
                  'x="' + (-rotatedLine * rotatedMargin) + '" ' +
                  'y="' + currentMarginTop + '" ' +
                  'font-family="' + WATERMARK_FONT_FAMILY + '" ' +
                  'font-size="' + WATERMARK_ROTATED_FONT_SIZE + '" ' +
                  'font-weight="500" ' +
                  'fill="' + rotatedColor.color + '" ' +
                  'fill-opacity="' + rotatedColor.opacity + '">' +
                  watermarkText.repeat(rotatedRepeats) +
                  '</text>';
          }

          svg += '</g>';
          svg += '</svg>';

          return svg;
      }

      function drawPresentationThumbnailWatermark(context, pagePosition) {
          var centerX = pagePosition.X + pagePosition.W / 2;
          var centerY = pagePosition.Y + pagePosition.H / 2;

          context.save();
          context.beginPath();
          context.rect(
              pagePosition.X,
              pagePosition.Y,
              pagePosition.W,
              pagePosition.H
          );
          context.clip();

          context.font = '8px ' +
              WATERMARK_FONT_FAMILY;
          context.fillStyle = FORM_WATERMARK_COLOR(WATERMARK_NORMAL_OPACITY);

          var THUMBNAIL_WATERMARK_TEXT_GAP = 12;
          var THUMBNAIL_WATERMARK_LINES_GAP = 35;

          var normalTextWidth = context.measureText(watermarkText).width;
          var normalTextStep = normalTextWidth + THUMBNAIL_WATERMARK_TEXT_GAP;

          for (var normalY = pagePosition.Y + THUMBNAIL_WATERMARK_LINES_GAP; normalY < pagePosition.Y + pagePosition.H; normalY += THUMBNAIL_WATERMARK_LINES_GAP) {
              for (var normalX = pagePosition.X; normalX < pagePosition.X + pagePosition.W; normalX += normalTextStep) {
                  context.fillText(watermarkText, normalX, normalY);
              }
          }

          context.translate(centerX, centerY);
          context.rotate(-WATERMARK_ROTATION_ANGLE * Math.PI / 180);
          context.font = '500 ' +
              12 +
              'px ' +
              WATERMARK_FONT_FAMILY;
          context.fillStyle = context.fillStyle = FORM_WATERMARK_COLOR(WATERMARK_ROTATED_OPACITY);

          var rotatedTextWidth = context.measureText(watermarkText).width;
          var rotatedTextStep = rotatedTextWidth + THUMBNAIL_WATERMARK_TEXT_GAP;

          for (var rotatedY = -pagePosition.H; rotatedY < pagePosition.H; rotatedY += THUMBNAIL_WATERMARK_LINES_GAP) {
              for (var rotatedX = -pagePosition.W * 2; rotatedX < pagePosition.W * 2; rotatedX += rotatedTextStep) {
                  context.fillText(watermarkText, rotatedX, rotatedY);
              }
          }

          context.restore();
      }

      function drawPresentationThumbnailWatermarks(thumbnails) {
          if (!watermarkText || !thumbnails || !thumbnails.m_arrPages || typeof thumbnails.GetThumbnailPagePosition !== 'function') {
              return;
          }

          var thumbnailsControl = thumbnails.m_oWordControl && thumbnails.m_oWordControl.m_oThumbnails;
          var canvas = thumbnailsControl && thumbnailsControl.HtmlElement;

          if (!canvas || typeof canvas.getContext !== 'function') {
              return;
          }

          var canvasRect = canvas.getBoundingClientRect();

          if (!canvasRect.width || !canvasRect.height) {
              return;
          }

          var context = canvas.getContext('2d');

          if (!context) {
              return;
          }

          var scaleX = canvas.width / canvasRect.width;
          var scaleY = canvas.height / canvasRect.height;

          context.save();
          context.setTransform(scaleX, 0, 0, scaleY, 0, 0);

          for (var index = 0; index < thumbnails.m_arrPages.length; index++) {
              var pagePosition = thumbnails.GetThumbnailPagePosition(index);

              if (!pagePosition) {
                  continue;
              }

              drawPresentationThumbnailWatermark(
                  context,
                  pagePosition
              );
          }

          context.restore();
      }

      function bindPresentationThumbnailWatermark(pluginApi) {
          if (type !== 'slide' || !watermarkText || !pluginApi || !pluginApi.WordControl || !pluginApi.WordControl.Thumbnails) {
              return;
          }

          var thumbnails = pluginApi.WordControl.Thumbnails;

          if (thumbnails.hasCustomWatermarkPaintWrapped) {
              drawPresentationThumbnailWatermarks(thumbnails);

              return;
          }

          if (typeof thumbnails.OnPaint !== 'function') {
              return;
          }

          var originalOnPaint = thumbnails.OnPaint;

          thumbnails.OnPaint = function () {
              var result = originalOnPaint.apply(this, arguments);

              drawPresentationThumbnailWatermarks(this);

              return result;
          };

          thumbnails.hasCustomWatermarkPaintWrapped = true;

          drawPresentationThumbnailWatermarks(thumbnails);

          log('presentation thumbnail watermark bound');
      }

      function checkIsWatermarkImageReadyToDraw(watermark) {
          return !!(watermark.isFontsLoaded &&
              watermark.image &&
              watermark.image.width > 0 &&
              watermark.image.height > 0 &&
              watermark.imageBackground &&
              watermark.imageBackground.complete &&
              watermark.imageBackground.naturalWidth > 0);
      }

      function protectWatermark(pluginApi) {
          if (!pluginApi) {
              return;
          }

          if (!pluginApi.watermarkDraw) {
              requestAnimationFrame(() => protectWatermark(pluginApi));

              return;
          }

          const descriptor = Object.getOwnPropertyDescriptor(
              pluginApi,
              'watermarkDraw'
          );

          if (descriptor && descriptor.configurable === false) {
              return;
          }

          protectedWatermarkDraw = pluginApi.watermarkDraw;
          const presentation = type === 'slide' && pluginApi.WordControl?.m_oLogicDocument;
          let needsFirstSlideWatermark = presentation?.Slides?.length === 0;

          if (needsFirstSlideWatermark) {
              const onReady = protectedWatermarkDraw.onReady;

              // the SDK skips watermark
              // draw when it paints the empty presentation placeholder
              protectedWatermarkDraw.onReady = function () {
                  onReady.call(this);

                  if (!isInitialWatermarkReady && presentation.Slides.length === 0 && checkIsWatermarkImageReadyToDraw(this)) {
                      isInitialWatermarkReady = true;
                      applyEditorLayout();
                  }
              };
          }

          const drawWatermark = protectedWatermarkDraw.Draw;

          protectedWatermarkDraw.Draw = function () {
              const shouldRegenerateForFirstSlide = needsFirstSlideWatermark && presentation.GetCurrentSlide();

              if (shouldRegenerateForFirstSlide) {
                  // generate caches by zoom, but the bitmap built without a slide is empty
                  this.calculatezoom = -1;
                  needsFirstSlideWatermark = false;
              }

              if (type === 'word' || shouldRegenerateForFirstSlide) {
                  this.zoom = pluginApi.WordControl.m_nZoomValue / 100;
                  this.Generate();
              }

              const shouldFinishLoading = !isInitialWatermarkReady && checkIsWatermarkImageReadyToDraw(this);
              const result = drawWatermark.apply(this, arguments);

              if (shouldFinishLoading) {
                  isInitialWatermarkReady = true;
                  applyEditorLayout();
              }

              return result;
          };

          Object.defineProperty(pluginApi, 'watermarkDraw', {
              configurable: false,
              enumerable: true,
              get: function () {
                  return protectedWatermarkDraw;
              },
              set: function () {
                  log('watermarkDraw modification blocked');
              }
          });

          if (checkIsWatermarkImageReadyToDraw(protectedWatermarkDraw)) {
              protectedWatermarkDraw.onReady();
          }

          log('watermark protected');
      }

      function applyWatermark() {
          if (!watermarkText) {
              return;
          }

          var iframe = document.querySelector('iframe[name="frameEditor"]');
          var editorWindow = iframe && iframe.contentWindow;
          var pluginApi = editorWindow && editorWindow.g_asc_plugins && editorWindow.g_asc_plugins.api;

          if (!pluginApi || typeof pluginApi.pluginMethod_SetProperties !== 'function') {
              log('applyWordWatermark: plugin api not available');

              return;
          }

          var watermarkSize;

          if (type === 'cell') {
              watermarkSize = getCellWatermarkSize();
          } else if (type === 'slide') {
              watermarkSize = getSlideWatermarkSize();
          } else {
              watermarkSize = {
                  svgWidth: WATERMARK_WIDTH,
                  svgHeight: 1700,
                  width: 210,
                  height: 297
              };
          }

          if (!watermarkSize) {
              return;
          }

          var svg = createWatermarkSvg(watermarkSize.svgWidth, watermarkSize.svgHeight);

          var watermarkImage = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg);

          pluginApi.pluginMethod_SetProperties({
              watermark_on_draw: JSON.stringify({
                  transparent: 1,
                  type: 'rect',
                  width: watermarkSize.width,
                  height: watermarkSize.height ,
                  rotate: 0,
                  margins: [0, 0, 0, 0],
                  fill: watermarkImage,
                  'stroke-width': 0.001,
                  stroke: [255, 255, 255],
                  align: 1,
                  paragraphs: []
              })
          });

          protectWatermark(pluginApi);

          if (type === 'slide') {
              bindPresentationThumbnailWatermark(pluginApi);
          }

          log('watermark applied for ' + type);
      }

    // ── Construct the DocsAPI editor (called exactly once at boot) ──────
    // No mode parameter — we always build with edit mode + edit permissions;
    // view-only is achieved later via asc_setRestriction.
    function constructEditor() {
      window.isOfficeDocumentReady = false;
      log('constructing editor type=' + type);
      var built = window.buildEditorConfig(type, window.__skHostUser || {});

      var docsApiConfig = {
        documentType: type,           // 'word' | 'cell' | 'slide'
        width:  '100%',
        height: '100%',
        type:   'desktop',
        // Document is omitted intentionally: the editor sits at splash until
        // the host sends `{type:'load', bytes, fileName}` over postMessage,
        // at which point WrapperPostMessage drives the load via DocsAPI's
        // `editor.openDocument(buffer)` method.
        editorConfig: built.editorConfig,
        events: events
      };

      updateEditorLayoutRole();

      editorInstance = new window.DocsAPI.DocEditor('placeholder', docsApiConfig);
      window.editor  = editorInstance;
      updateOverlayUI();
    }

    function bindPresentationSlideVisibilityMenu() {
      if (type !== 'slide') {
        return;
      }

      var MAX_BIND_ATTEMPTS = 60;
      var BIND_RETRY_DELAY_MS = 50;

      var attempts = 0;
      (function tryBind() {
        var iframe = document.querySelector('iframe[name="frameEditor"]');
        var controller = getPresentationController('DocumentHolder', iframe && iframe.contentWindow);
        var view = controller && controller.documentHolder;

        if (view) {
          if (!view.__skSlideVisibilityMenuBound) {
            function bindHideMenuItem() {
              var menuItem = view.mnuSlideHide;

              if (!menuItem || menuItem.__slideVisibilityGuard) {
                return;
              }

              var setDisabled = menuItem.setDisabled;

              menuItem.setDisabled = function (disabled) {
                var presentation = editorApi && editorApi.WordControl && editorApi.WordControl.m_oLogicDocument;
                var blocksHide = !this.checked && presentation && typeof presentation.canHideSlides === 'function' && !presentation.canHideSlides();

                return setDisabled.call(this, !!disabled || !!blocksHide);
              };

              menuItem.__slideVisibilityGuard = true;
            }

            // editing menus may be created after the document is ready
            view.on('createdelayedelements', bindHideMenuItem);
            view.__skSlideVisibilityMenuBound = true;
            bindHideMenuItem();
          }

          return;
        }

        if (++attempts < MAX_BIND_ATTEMPTS) {
          setTimeout(tryBind, BIND_RETRY_DELAY_MS);
        }
      })();
    }

    // ── Cache the iframe-internal api ref so we can hot-toggle restrictions
    // without destroying the editor. Returns true on success. Safe to call
    // repeatedly — internal state shapes up asynchronously after onAppReady.
    function cacheEditorApi() {
      try {
        var iframe = document.querySelector('iframe[name="frameEditor"]');

        if (!iframe || !iframe.contentWindow) {
          log('cacheEditorApi: iframe not yet present');
          return false;
        }

        var w = iframe.contentWindow;
        var ns = w.DE || w.SSE || w.PE;

        if (!ns || typeof ns.getController !== 'function') {
          log('cacheEditorApi: editor namespace not yet exposed');
          return false;
        }

        var vp = ns.getController('Viewport');

        if (!vp || typeof vp.getApi !== 'function') {
          log('cacheEditorApi: Viewport controller not yet available');
          return false;
        }

        editorApi   = vp.getApi();
        editorApiNs = w.Asc;
        log('cacheEditorApi: editor api cached');
        installMacControlClickContextMenu(w);
        // Hook the user-initiated restriction-change callback so dropdown
        // clicks (Editing↔Viewing) get bridged to the host.
        if (editorApi && typeof editorApi.asc_registerCallback === 'function') {
          editorApi.asc_registerCallback('asc_onChangeRestrictions', onRestrictionsChanged);
        }
        // ── Word-only: listen for the iframe-internal `document:ready` NC
        // notification. Word's Main controller fires this from INSIDE a
        // setInterval(50ms)-polled block (controller/Main.js ~L1518) that
        // also runs `toolbarController.createDelayedElements()`,
        // `activateControls()`, and `api.UpdateInterfaceState()`. That whole
        // block is async — it fires AFTER `Common.Gateway.documentReady()`
        // (which is what reaches our DocsAPI `onDocumentReady` event). So our
        // `onDocumentReady`-time `editing:disable` can land BEFORE word's
        // toolbar is fully wired (controllers attached, state activated),
        // and some piece of the view-mode chrome (mask/dropdown/header) ends
        // up not painted on initial .docx boot.
        //
        // Cell/slide have the same setInterval pattern but happen not to need
        // this — observed empirically that their initial-boot mask sticks on
        // the first `editing:disable`. Word does not; hence the word-only
        // gate. Re-applying the restriction inside `document:ready` (which
        // fires AFTER all the polled setup) lets DisableToolbar run against
        // a fully-prepared toolbar and the mask is painted correctly. The
        // user-initiated dropdown toggle has always worked because by then
        // the polled block long since finished.
        try {
          var nc = w.Common && w.Common.NotificationCenter;

          if (type === 'word' && nc && typeof nc.on === 'function' && !nc.__wrapperDocReadyBound) {
            nc.__wrapperDocReadyBound = true;
            nc.on('document:ready', function () {
              log('iframe NC document:ready (word) — re-applying full restriction post-polled-setup');
              // Re-run the full apply with whatever the latest pendingRestrict is.
              // applyRestriction is idempotent for the disable=true→true case
              // (DisableToolbar's early-return on existing mask makes the editing:disable
              // a no-op visually, but it refreshes the stackDisableActions entry).
              applyRestriction(pendingRestrict);
              initialRestrictionApplied = true;
            });
          }
        } catch (e) {
          log('cacheEditorApi: document:ready bind error: ' + (e && e.message ? e.message : e));
        }

        return true;
      } catch (e) {
        log('cacheEditorApi error:', e && e.message ? e.message : e);

        return false;
      }
    }

    // ── Flag objects for editing:disable dispatched on cell/slide ──────
    // Modeled on the editor controllers' `disableEditing` methods
    // (disconnect path), but constructed *dynamically* per call because
    // some sub-handlers ignore the outer `disable` arg and key off the
    // flag-object instead. Most notably, Toolbar.DisableToolbar reads
    // `options.viewMode` to set `this.editMode = !viewMode`. With a
    // statically-hardcoded `viewMode: true`, the re-enable call leaves
    // `editMode=false`, and the function then computes
    // `disable = false || !editMode = true` → the toolbar mask stays
    // forever. The fix: have `viewMode` (and the conceptually similar
    // `clear` sub-flags) mirror the `disable` arg, just like the editor's
    // own `disableEditing` does (`viewMode: disable`).
    //   CELL  ← spreadsheeteditor/main/app/controller/Main.js (~L1313,
    //           Toolbar.DisableToolbar at Toolbar.js:4896 is the culprit)
    //   SLIDE ← presentationeditor/main/app/controller/Main.js (~L1223,
    //           Toolbar.DisableToolbar at Toolbar.js:2722 is the culprit)
    // Caveat: a few flags (e.g. `chat`) come from the disconnect path
    // and are irrelevant to a plain view/edit toggle but harmless.
    function buildCellDisableFlags(disable) {
      return {
        viewMode:        disable,                            // ← was hardcoded true; must mirror `disable`
        allowSignature:  false,
        allowProtect:    false,
        rightMenu:       { clear: disable, disable: true },  // clear selection only on disable side
        statusBar:       true,
        leftMenu:        { disable: true, previewMode: true },
        fileMenu:        { protect: true, history: false },
        comments:        { disable: true, previewMode: true },
        chat:            true,
        review:          true,
        viewport:        true,
        documentHolder:  { clear: disable, disable: true },
        toolbar:         true,
        celleditor:      { previewMode: true },
        header:          { search: false },
        shortcuts:       false
      };
    }

    function buildSlideDisableFlags(disable) {
      return {
        viewMode:        disable,                            // ← was hardcoded true; must mirror `disable`
        allowSignature:  false,
        rightMenu:       { clear: disable, disable: true },
        statusBar:       true,
        leftMenu:        { disable: true, previewMode: true },
        fileMenu:        { protect: true, history: false },
        comments:        { disable: true, previewMode: true },
        chat:            true,
        review:          true,
        viewport:        true,
        documentHolder:  { clear: disable, disable: true },
        toolbar:         true,
        header:          { search: false },
        shortcuts:       false,
        documentPreview: { draw: false }
      };
    }

      function ensurePresentationEditContextMenus(iframeWin) {
          if (!iframeWin.PE || typeof iframeWin.PE.getController !== 'function') {
              return;
          }

          var documentHolderController = iframeWin.PE.getController('DocumentHolder');
          var documentHolderView = documentHolderController && documentHolderController.getView();

          if (!documentHolderView || typeof documentHolderView.createDelayedElements !== 'function') {
              return;
          }

          documentHolderView.createDelayedElements();

          log('presentation edit context menus initialized');
      }

      function installMacControlClickContextMenu(iframeWin) {
          var isUnsupportedEditorType = type === 'cell';
          var isMacOS = !!(
              iframeWin &&
              iframeWin.navigator &&
              iframeWin.navigator.platform.indexOf('Mac') === 0
          );

          if (isUnsupportedEditorType || !isMacOS) {
              return;
          }

          var ascCommon = iframeWin.AscCommon;
          var hasMouseEventHandlers = !!(
              ascCommon &&
              typeof ascCommon.check_MouseDownEvent === 'function' &&
              typeof ascCommon.check_MouseUpEvent === 'function'
          );

          if (!hasMouseEventHandlers) {
              return;
          }

          if (ascCommon.__customControlClickContextMenuInstalled) {
              return;
          }

          ascCommon.__customControlClickContextMenuInstalled = true;

          var originalCheckMouseDownEvent = ascCommon.check_MouseDownEvent;
          var originalCheckMouseUpEvent = ascCommon.check_MouseUpEvent;

          function normalizeControlClick(e) {
              var isControlClick = !!(
                  e &&
                  e.ctrlKey &&
                  e.button === 0 &&
                  ascCommon.global_mouseEvent
              );

              if (!isControlClick) {
                  return;
              }

              ascCommon.global_mouseEvent.Button = 2;
              ascCommon.global_mouseEvent.CtrlKey = false;
              ascCommon.global_mouseEvent.ctrlKey = false;
          }

          ascCommon.check_MouseDownEvent = function () {
              var result = originalCheckMouseDownEvent.apply(this, arguments);

              normalizeControlClick(arguments[0]);

              return result;
          };

          ascCommon.check_MouseUpEvent = function () {
              var result = originalCheckMouseUpEvent.apply(this, arguments);

              normalizeControlClick(arguments[0]);

              return result;
          };

          log('macOS Control + click context menu normalization installed');
      }

    // Modelled on word's `disableEditing` (documenteditor/main/app/controller/
    // Main.js ~L865), with the same dynamic-per-call rationale as the cell/
    // slide builders: `viewMode` and `clear` sub-flags MUST mirror `disable`
    // so the Toolbar/RightMenu/DocumentHolder masks lift correctly on the
    // re-enable side. We omit `plugins` and `protect` (both `false` in word's
    // disconnect path, so onEditingDisable's `if (options.plugins)` /
    // `if (options.protect)` branches no-op anyway — and we don't ship those
    // controllers). `temp` (the reconnect/refresh-file branch in word) is
    // collapsed to its default-false value because a view/edit toggle is
    // neither a reconnect nor a refresh.
    function buildWordDisableFlags(disable) {
      return {
        viewMode:        disable,                            // ← must mirror `disable`
        reviewMode:      false,
        fillFormMode:    false,
        viewDocMode:     false,
        allowMerge:      false,
        allowSignature:  false,
        allowProtect:    false,
        rightMenu:       { clear: disable, disable: true },  // clear selection only on disable side
        statusBar:       true,
        leftMenu:        { disable: true, previewMode: true },
        fileMenu:        { protect: true, history: false },
        navigation:      { disable: true, previewMode: true },
        comments:        { disable: true, previewMode: true },
        chat:            true,
        review:          true,
        viewport:        true,
        documentHolder:  { clear: disable, disable: true },
        toolbar:         true,
        plugins:         false,
        protect:         false,
        header:          { docmode: true, search: false, startfill: false },
        shortcuts:       false
      };
    }

    // ── Hot-apply the given mode via the proper per-editor API path. ────
    // All three editor types (word/cell/slide) use the same shape: fire
    // `editing:disable` with a type-specific flag-object, then call
    // asc_setRestriction directly. The stack-key (third positional arg to
    // editing:disable) MUST match between disable and re-enable; we use
    // 'view' consistently. If the api isn't cached yet (we're in the
    // window between mount and onAppReady), queue the request and the
    // tryCacheApi poll will apply it once ready.
    //
    // Word originally went through the docmode-apply NotificationCenter
    // handler instead, which worked for the user-toggle case but not the
    // initial-boot case (the .docx briefly showed edit-mode chrome before
    // the mask appeared). Switching to the editing:disable + asc_setRestriction
    // path makes initial boot uniform with cell/slide, which were already
    // robust on both code paths.
    function applyRestriction(mode) {
      // mode is 'view' | 'edit'
      // Keep pendingRestrict in sync with the latest requested mode so that
      // the deferred phase-2 application in onDocumentReady picks up any
      // host-driven set-mode that arrived during the appReady→documentReady
      // window.
      pendingRestrict = mode;

      if (!editorApi || !editorApiNs) {
        log('applyRestriction: api not yet cached, queuing ' + mode);

        return;
      }

      var iframe = document.querySelector('iframe[name="frameEditor"]');

      if (!iframe || !iframe.contentWindow) {
        log('applyRestriction: iframe gone, queuing ' + mode);
        pendingRestrict = mode;

        return;
      }

      var iframeWin = iframe.contentWindow;
      var nc        = iframeWin.Common && iframeWin.Common.NotificationCenter;

      if (!nc || typeof nc.trigger !== 'function') {
        log('applyRestriction: NotificationCenter not ready, falling back to bare asc_setRestriction');
        bareSetRestriction(mode);

        return;
      }

      var R = editorApiNs.c_oAscRestrictionType;
      var disable = (mode === 'view');

      // Suppress the asc_onChangeRestrictions callback that will fire as a
      // side-effect of asc_setRestriction. We know the target restriction
      // value and stash it; the callback compares and bails on match.
      lastAppliedRestriction = disable ? R.View : R.None;

      try {
        if (type === 'word') {
          // Build flags per-call so `viewMode` (and `clear` sub-flags) track
          // `disable`. Required for Toolbar.DisableToolbar to actually un-mask
          // on re-enable. See buildWordDisableFlags comment above.
          nc.trigger('editing:disable', disable, buildWordDisableFlags(disable), 'view');
          // Mirror onDocModeApply: when entering view mode (disable=true), the
          // native dropdown also fires `reviewchanges:turn` so the review-mode
          // chrome aligns with view state; on re-enable (disable=false) it
          // would have been the 'edit' branch which fires `reviewchanges:turn`
          // false. Without this, word's review controller can hold stale
          // review-mode state across our toggle and leave subtle toolbar
          // chrome in the wrong place. Safe to fire for all transitions —
          // it only affects review-related buttons.
          nc.trigger('reviewchanges:turn', false);
          editorApi.asc_setRestriction(disable ? R.View : R.None);

          nc.trigger('doc:mode-changed', mode);

          if (!disable) {
              var documentHolderController = iframeWin.DE && iframeWin.DE.getController('DocumentHolder');
              var documentHolderView = documentHolderController && documentHolderController.getView();
              var shouldCreateDelayedElements = documentHolderView &&
                  !documentHolderView.tableMenu &&
                  typeof documentHolderView.createDelayedElements === 'function';

              if (shouldCreateDelayedElements) {
                  documentHolderView.createDelayedElements();
              }
          }
          log('applyRestriction(word): editing:disable ' + disable + ' + reviewchanges:turn false + asc_setRestriction(' + (disable ? 'View' : 'None') + ')');
        } else if (type === 'cell') {
          // Build flags per-call so `viewMode` (and `clear` sub-flags) track
          // `disable`. Required for Toolbar.DisableToolbar to actually un-mask
          // on re-enable — it ignores its `disable` arg when viewMode forces
          // editMode=false. See buildCellDisableFlags comment above.
          nc.trigger('editing:disable', disable, buildCellDisableFlags(disable), 'view');
          editorApi.asc_setRestriction(disable ? R.View : R.None);
          log('applyRestriction(cell): editing:disable ' + disable + ' + asc_setRestriction(' + (disable ? 'View' : 'None') + ')');
        } else if (type === 'slide') {
            nc.trigger('editing:disable', disable, buildSlideDisableFlags(disable), 'view');
            editorApi.asc_setRestriction(disable ? R.View : R.None);

            if (!disable) {
                ensurePresentationEditContextMenus(iframeWin);
            }

            log('applyRestriction(slide): editing:disable ' + disable + ' + asc_setRestriction(' + (disable ? 'View' : 'None') + ')');
        } else {
          // Unknown type — fall back to the bare path.
          log('applyRestriction: unknown editor type "' + type + '" — falling back to bare asc_setRestriction');
          bareSetRestriction(mode);
        }
      } catch (e) {
        log('applyRestriction error: ' + (e && e.message ? e.message : e));
        // On any failure, fall back to the bare path so editing-block is at least correct
        bareSetRestriction(mode);
      }
    }

    function bareSetRestriction(mode) {
      if (!editorApi || !editorApiNs) {
          return;
      }

      var R = editorApiNs.c_oAscRestrictionType;
      var target = (mode === 'view') ? R.View : R.None;
      lastAppliedRestriction = target;

      try {
        editorApi.asc_setRestriction(target);
      } catch (e) {
        log('bareSetRestriction error: ' + (e && e.message ? e.message : e));
      }
    }

    // ── asc_onChangeRestrictions handler ────────────────────────────────
    // Two sources fire this callback:
    //   1. Our own programmatic asc_setRestriction (from bareSetRestriction /
    //      applyRestriction). Matched by lastAppliedRestriction; clear + bail.
    //   2. SDK-internal asc_setRestriction. For word specifically, the
    //      DocProtection controller's onAppReady (web-apps/.../controller/
    //      DocProtection.js:175) fires a Promise.resolve().then microtask
    //      after the `app:ready` NC notification, and that microtask calls
    //      applyRestrictions(None) → asc_setRestriction(R.None) for any
    //      unprotected .docx (DocProtection.js:301). Cell/slide have no
    //      equivalent path (WBProtection.onAppReady doesn't touch
    //      restrictions), which is why this bug was word-specific.
    //
    // We can treat all unmatched callbacks as SDK-internal intrusions
    // because the native Editing/Viewing dropdown — the only user-facing
    // affordance that would call asc_setRestriction directly — is hidden
    // permanently by editor-ui.css. The user's only
    // mode-toggle path is our injected header Edit button, which routes through
    // the host postMessage protocol (request-edit-mode / mode-changed) and
    // bypasses asc_setRestriction entirely. So: silently re-assert our
    // intended restriction; never post mode-changed to the host (that path
    // is what was causing the initial-boot edit-chrome flash on .docx —
    // DocProtection's R.None looked like a user dropdown click, the
    // harness echoed set-mode: edit, the wrapper applied edit, and the
    // view-mode mask we'd just painted was torn back down).
    function onRestrictionsChanged(r) {
      if (r === lastAppliedRestriction) {
        lastAppliedRestriction = null;

        return;
      }

      if (!editorApi || !editorApiNs) {
          return;
      }

      log('asc_onChangeRestrictions: SDK-internal change (raw=' + r + ') — re-asserting ' + pendingRestrict);
      bareSetRestriction(pendingRestrict);
    }

    // ── Mode change handler — dispatched from wrapper-postmessage.js ────
    // No more destroy+reconstruct. We just call asc_setRestriction.
    // Scroll position, cursor, undo history all survive the toggle.
    function handleSetMode(newMode, newLockHolder) {
      if (newMode !== 'view' && newMode !== 'edit') {
        log('handleSetMode: invalid mode "' + newMode + '" — ignoring');

        return;
      }

      window.dispatchEvent(new CustomEvent('host-response-end', {
          detail: {
              key: 'edit-mode'
          }
      }));
      editModeTransition = null;
      // NOTE: we intentionally do NOT gate edit on canEdit here. set-mode is only
      // sent by the origin-pinned main app AFTER a rights-checked acquireEditLock,
      // so a set-mode:edit is authoritative; gating it here risked blocking a
      // legitimate editor if canEdit were briefly stale. Viewer UX is handled by
      // hiding the Edit button (renderEditButton); security is enforced server-side
      // (acquireEditLock + appendDiffChunk EDIT_CONTENT).
      lockHolder = newLockHolder || null;
      // Remember the OTHER user's name while we have it, so a conflict that
      // arrives right after the lock is released (cleared above) can still name
      // who edited. Not cleared on release — it's always overwritten by the next
      // real holder before another conflict can occur.
      if (newLockHolder && newLockHolder.userName) {
          lastLockHolderName = newLockHolder.isSelf ? 'You' : newLockHolder.userName;
      }
      // Remember the OTHER user's id too (not our own — isSelf never needs a
      // lookup). Survives the lock release the same way lastLockHolderName does,
      // so a post-release conflict can still ask the host to name who edited by
      // id — even after the host's editLock (and its reactive watcher) forgot them.
      if (newLockHolder && newLockHolder.userId) {
          lastLockHolderId = newLockHolder.userId;
      }
      // Live "Someone is editing…" (lock held, name unresolved) — ask the host to
      // resolve it by id too, same path as the conflict banner below.
      if (newLockHolder && (!newLockHolder.userName || newLockHolder.userName === 'Someone')) {
          maybeRequestEditorName('Someone', newLockHolder.userId);
      }

      currentMode = newMode;
      updateOverlayUI();
      applyRestriction(newMode);
      log('handleSetMode: applied ' + newMode +
          (lockHolder ? ' (lockHolder=' + lockHolder.userName + ')' : ''));
    }
    window.handleSetMode = handleSetMode;

    // ── Conflict handler — dispatched from wrapper-postmessage.js ───────────
    // The conflict payload itself does not carry `updatedBy`. The user who saved
    // the newer version is the edit-lock holder, so we name them from
    // `lockHolder.userName`. BUT a save-and-exit releases the lock in the same
    // beat as its save: the set-mode:view that clears `lockHolder` can be
    // processed just before this conflict, so we fall back to the last holder
    // name we remembered (lastLockHolderName) before finally landing on "Someone".
      function handleConflict(userId, userName) {
          conflictState = {
              updatedBy: userName || 'Someone',
              userId: userId || null
          };

          updateOverlayUI();

          log('handleConflict: document updated by ' + conflictState.updatedBy);

          maybeRequestEditorName(conflictState.updatedBy, conflictState.userId);
      }
    window.handleConflict = handleConflict;

    function maybeRequestEditorName(displayName, userId) {
      if (displayName !== 'Someone' || !pm) {
          return;
      }

      if (editorNameRequestedFor === userId) {
          return;
      }

      editorNameRequestedFor = userId;
      log('holder name unresolved → request-editor-name for ' + userId);
      pm.toHost({ type: 'request-editor-name', userId: userId });
    }

    function handleEditorName(userId, userName) {
      log('Handle editor name: ');
      log(userId);
      log(userName);

      if (!userId || !userName || userName === 'Someone') {
          return;
      }

      let changed = false;

      if (lastLockHolderId === userId) {
          lastLockHolderName = userName;
      }

      if (conflictState && conflictState.userId === userId && conflictState.updatedBy === 'Someone') {
        conflictState.updatedBy = userName;
        changed = true;
      }

      if (lockHolder && lockHolder.userId === userId && lockHolder.userName === 'Someone') {
        lockHolder.userName = userName;
        changed = true;
      }

      if (changed) {
        updateOverlayUI();
        log('handleEditorName: resolved ' + userId + ' → ' + userName);
      }
    }
    window.handleEditorName = handleEditorName;

    // ── Conflict-clear handler — dispatched from wrapper-postmessage.js ─────
    // Reserved for the future flow where the host decides the conflict is no
    // longer relevant without forcing a full page reload. We restore the normal
    // header state: Refresh turns back into Edit, and the "Updated by <user>"
    // label goes back to the usual editing-status label or hides completely.
    function handleConflictCleared() {
      conflictState = null;
      editorNameRequestedFor = null;   // allow a fresh lookup on the next conflict

      updateOverlayUI();

      log('handleConflictCleared: conflict state cleared');
    }
    window.handleConflictCleared = handleConflictCleared;

    // Role-gated edit capability — dispatched from wrapper-postmessage.js on the
    // `permissions` postMessage (the main app derives canEdit from the user's
    // Role / EDIT_CONTENT right). Sent before `load`, so it lands before the
    // toolbar tab-strip exists → no Edit-button flash for viewers.
    function handlePermissions(perms) {
        var nextCanEdit = !(perms && perms.canEdit === false);
        var nextCanDownload = !(perms && perms.canDownload === false);
        var nextIsViewer = !(perms && perms.isViewer === false);
        var nextIsLargeFile = !(perms && perms.isLargeFile === false);
        var nextDesktopClosing = !!(perms && perms.isDesktopClosing);
        var nextDesktopLoggingOut = !!(perms && perms.isDesktopLoggingOut);

        var isPermissionsSame = nextCanEdit === canEdit &&
            nextDesktopClosing === isDesktopClosing &&
            nextDesktopLoggingOut === isDesktopLoggingOut &&
            nextCanDownload === canDownload &&
            nextIsViewer === isViewer &&
            nextIsLargeFile === isLargeFile &&
            watermarkText === (perms.watermarkText || null);

        if (isEditorRoleKnown && isPermissionsSame) {
            return;
        }

        isEditorRoleKnown = true;
        canEdit = nextCanEdit;
        isDesktopClosing = nextDesktopClosing;
        isDesktopLoggingOut = nextDesktopLoggingOut;
        canDownload = nextCanDownload;
        isViewer = nextIsViewer;
        isLargeFile = nextIsLargeFile;
        watermarkText = perms.watermarkText;
        log('handlePermissions: canEdit = ' + canEdit);
        log('handlePermissions: isDesktopClosing = ' + isDesktopClosing);
        log('handlePermissions: isDesktopLoggingOut = ' + isDesktopLoggingOut);
        log('handlePermissions: canDownload = ' + canDownload);
        log('handlePermissions: isViewer = ' + isViewer);
        log('handlePermissions: isLargeFile = ' + isLargeFile);
        log('handlePermissions: watermarkText = ' + watermarkText);
        updatePrintProtection();
        // Re-render the Edit button + editing label to reflect the new capability
        // (edit button hides when pm.isExternal === true).
        // The controls are mounted pm.isExternal === false, otherwise only download button.
        updateOverlayUI();
    }
    window.handlePermissions = handlePermissions;

    // ── Events block (closed over by constructEditor) ──────────────────
    events = {
      onAppReady: function () {
        log('onAppReady — initialising postmessage bridge mode=' + currentMode);
        pm = new window.WrapperPostMessage({ editor: editorInstance, editorType: type });
        window.officeEditorMessenger = pm;
        pm.signalReady();

        if (isStandalone) {
            autoLoadFixture();
        }

        updateOverlayUI();
        bindTurnOnEditModeModal();
        bindDesktopClosingModal();
        bindViewerModeModal();
        bindViewOnlyModeModal();
        bindOnlyOfficeWelcomeScreen();
        bindSaveShortcutListeners();
        bindBlockedContentCopyListeners(document);
        updatePrintProtection();

        // Cache the iframe's internal api so we can hot-toggle restriction
        // without destroy/reconstruct. The Viewport controller may not be
        // wired up the instant onAppReady fires (especially for cell/slide),
        // so we try immediately and poll briefly if it isn't ready yet.
        var attempts = 0;
        function tryCacheApi() {
          if (cacheEditorApi()) {
            // ── Two-phase initial mode application (all editor types) ────
            // Phase 1 (here, at onAppReady): apply ONLY the bare
            // asc_setRestriction so editing is blocked from the instant the
            // document opens. We deliberately skip the full per-type
            // editing:disable dispatch because:
            //   • SSE/PE Toolbar controller's setApi runs inside
            //     onDocumentContentReady (Main.js ~L1717 SSE / ~L1567 PE),
            //     which fires AFTER Common.Gateway.appReady().
            //   • The toolbar view's DOM (the `.toolbar` element that
            //     DisableToolbar appends the `.toolbar-mask` child to) is
            //     not rendered until `app:face` triggers `toolbar.render()`
            //     in onAppShowed (~L4943 SSE / ~L2754 PE).
            //   • Triggering editing:disable before the toolbar renders
            //     means the mask gets appended to an empty selector — no
            //     visible mask, even though restriction blocks editing.
            //   • Word has the same problem: dispatching too early on word
            //     also misses the toolbar render, producing the edit-chrome
            //     flash on initial .docx boot. Word is now handled identically
            //     to cell/slide here (full apply deferred to onDocumentReady).
            // Phase 2 (in onDocumentReady): fire the full applyRestriction
            // path so the per-type UI gets fully painted (toolbar mask, etc.).
            bareSetRestriction(pendingRestrict);
            log('onAppReady: phase-1 bare restriction applied (' + pendingRestrict + '); full applyRestriction deferred to onDocumentReady');
            return;
          }
          if (++attempts < 20) {
              setTimeout(tryCacheApi, 50);   // up to ~1 s of polling
          } else {
              log('tryCacheApi: gave up after ' + attempts + ' attempts');
          }
        }
        tryCacheApi();

        // Inject our Edit button into the header (approach B). The header
        // renders late and independently of the Viewport api, so poll on its
        // own clock (~3 s). Idempotent, so a later onDocumentReady call is safe.
        var mountAttempts = 0;

        (function tryMountHeader() {
          if (mountHeaderControls()) {
              return;
          }

          if (++mountAttempts < 60) {
              setTimeout(tryMountHeader, 50);
          } else {
              log('tryMountHeader: header anchor never appeared');
          }
        })();
      },
      onDocumentReady: function () {
        log('onDocumentReady');
        isDocumentReady = true;
        window.isOfficeDocumentReady = true;

        if (pm) {
            pm.notifyEditorStateChanged();
        }

        if (!isEditorRoleKnown) {
          isEditorRoleKnown = true;
          updateEditorLayoutRole();
        }

        window.skSetPrintReady(true);
        bindPresentationSlideVisibilityMenu();
        // Phase 2 of the initial-mode setup — uniform across word/cell/slide.
        // By the time the SDK fires onDocumentReady, the editor's Main
        // controller has finished onDocumentContentReady — toolbar.setApi
        // has run, app:face has triggered toolbar.render(), and the
        // `.toolbar` DOM exists to accept the mask child. Now the full
        // applyRestriction dispatch (editing:disable + asc_setRestriction,
        // with the type-specific flag-object) actually repaints the toolbar
        // with a usable mask / mode chrome.
        if (!initialRestrictionApplied) {
          // Bounded retry: in case onDocumentReady fires before the
          // iframe's internal NotificationCenter is wired (unlikely here
          // because we're firing AFTER documentReady from the editor's
          // own Main, but defensive). Cap at ~2 s.
          var startedAt = Date.now();
          (function tryFullApply() {
            if (editorApi && editorApiNs) {
              applyRestriction(pendingRestrict);
              initialRestrictionApplied = true;
              log('onDocumentReady: phase-2 full applyRestriction applied (' + pendingRestrict + ')');
              return;
            }
            if (Date.now() - startedAt > 2000) {
              log('onDocumentReady: phase-2 gave up after 2 s — api never cached');
              return;
            }
            setTimeout(tryFullApply, 50);
          })();
        }
        // Header is fully rendered by now — mount our Edit button if the
        // onAppReady poller hasn't already (idempotent).
        mountHeaderControls();

        if (window.installRepeatLastActionManager) {
            window.installRepeatLastActionManager({
                editorApi: editorApi,
                editorWindow: document.querySelector('iframe[name="frameEditor"]').contentWindow,
                type,
                isRepeatAllowed: () => currentMode === 'edit' && !isDesktopClosing && !isDesktopLoggingOut
            });
        }

        applyWatermark();

        if (pm) {
          pm.toHost({ type: 'opened', requestId: pm.requestId });
          if (pm.shouldShowOnlyOfficeWelcomeScreen) {
            showOnlyOfficeWelcomeScreen();
            pm.shouldShowOnlyOfficeWelcomeScreen = false;
          }
          // Ask the host for the CURRENT lock/mode state. On a fresh boot this
          // is mostly redundant with the host's reactive push, but after a
          // freshness reload the editor has no in-memory mode and the host's
          // lock watcher won't re-fire (editLock unchanged) — so without this
          // the Edit button would wrongly show enabled while another user is
          // still editing. The host replies with `set-mode` → handleSetMode.
          // Controls are mounted (above), so the response can render.
          pm.toHost({ type: 'request-edit-state' });
        }
      },
      onError: function (e) {
        log('onError', e && e.data);
        const iframe = document.querySelector('iframe[name="frameEditor"]');
        const editorWindow = iframe && iframe.contentWindow;

        if (editorWindow && typeof editorWindow.finishEditorLoading === 'function') {
          editorWindow.finishEditorLoading();
        }

        if (pm) {
            pm.error('SDK_ERROR', JSON.stringify(e && e.data || {}), pm.requestId);
        }
      },
      onWarning: function (e) {
        log('onWarning', e && e.data);
      },
      onDocumentStateChange: function (e) {
        // DocsAPI surfaces this when the editor's Main controller calls
        // `Common.Gateway.setDocumentModified(bool)`. Word's Main fires it
        // from `onDocumentModifiedChanged`, which the SDK fires via the
        // `asc_onDocumentModifiedChanged` callback whenever the model's
        // modified flag flips (post-edit, post-undo-to-clean, post-save).
        var dirty = !!(e && e.data);
        log('onDocumentStateChange dirty=' + dirty);
        // Track so beforeunload can decide whether to warn.
        if (window.__editorDirty !== dirty) {
            window.__editorDirty = dirty;

            if (pm) {
                pm.notifyEditorStateChanged();
            }
        }
        // pm.onDirtyChanged relays to host (`dirty` postMessage) AND drives
        // the editor-side autosave debounce.
        if (pm) {
            pm.onDirtyChanged(dirty);
        }
      },
      onRequestClose: function () {
        log('onRequestClose');

        if (pm) {
            pm.toHost({type: 'close-request'});
        }
      }
    };

      function notifyHostAboutPageClosing() {
          if (!pm || window.__skPageClosingNotified) {
              return;
          }

          window.__skPageClosingNotified = true;

          if (window.__editorDirty) {
              pm.triggerAutosave(true);
          }

          pm.toHost({
              type: 'page-closing',
              dirty: !!window.__editorDirty,
          });
      }

    // Browser-level guard: if the user closes the editor tab with unsaved
    // edits, prompt before discarding. The host main app should ALSO show
    // a confirmation in its own UI on `close-request`, but this is the
    // last line of defence for direct tab-close (Cmd-W, X button) where no
    // host event ever fires.
      window.addEventListener('beforeunload', function (e) {
          if (window.SK_DESKTOP_TRANSPORT && pm) {
              if (!window.__editorDirty) {
                  return;
              }

              e.preventDefault();
              log('desktop beforeunload + dirty → saveAndClose');
              pm.saveAndClose();

              return;
          }

          var isNativeCloseConfirmationNeeded =
              window.__editorDirty &&
              !window.modalManager.isActive('cannot-reconnect-modal') &&
              !window.modalManager.isActive('main-app-logged-out-modal') &&
              !window.modalManager.isActive('main-app-closed-modal');

          if (isNativeCloseConfirmationNeeded) {
              e.preventDefault();
          }
      });

    // Autosave: also fire when the tab is backgrounded. visibilitychange
    // fires while the page is still alive (unlike beforeunload), so the
    // async x2t + postMessage chain has time to complete. This catches the
    // common "user Cmd-Tab'd away mid-edit" case.
    document.addEventListener('visibilitychange', function () {
      if (document.visibilityState === 'hidden' && window.__editorDirty && pm) {
        log('tab hidden + dirty → fire immediate autosave');
        pm.triggerAutosave();
      }
    });

    window.addEventListener('pagehide', notifyHostAboutPageClosing);

    // The Edit button is injected into the iframe header after onAppReady
    // (mountHeaderControls); its click handler is wired there. Nothing to
    // wire on the outer page anymore.

    // Ensure overlay state is consistent before the editor mounts (the banner
    // is an outer-page element; renderEditButton no-ops until the header
    // button exists).
    updateOverlayUI();

    if (window.OfficePrinting) {
      window.OfficePrinting.setAuthorizationHandler(authorizePrint);
    }

    // ── Boot: construct the editor in edit mode. We immediately queue a
    // pending view restriction so the document opens read-only by default;
    // the main app will send `set-mode: edit` after acquiring the lock to
    // promote it. ───────────────────────────────────────────────────────
    constructEditor();

    if (window.officeEditorContext) {
      import('./wrapper-editor-recovery.js')
        .then(({ initializeEditorRecovery }) => initializeEditorRecovery(window.officeEditorContext, () => currentMode))
        .catch(error => {
          console.error('[office-bridge] connection failed', error);
        });
    }
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', boot);
  } else {
    boot();
  }
    /* jshint +W003 */
    /* jshint +W106 */
    /* jshint +W104 */
    /* jshint +W119 */
})();
