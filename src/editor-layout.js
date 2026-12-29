// Prepares the look of the editor before OnlyOffice starts: it hides what a viewer may not
// use and keeps the loading screen until the document is ready.
//
// The build puts this code into the <head> of each editor page (build/site/editor-pages.mjs).
// It runs there before the page is drawn, without waiting for one more file.
(function () {
  'use strict';

  let loadingScreen = null;
  let isDocumentReady = false;
  const editorTypes = new Set(['word', 'cell', 'slide']);

  function updateLoadingScreen(role) {
    const shouldPreserveLoadingScreen = role && editorTypes.has(role.type);

    if (!shouldPreserveLoadingScreen) {
      removeLoadingScreen();

      return;
    }

    if (isDocumentReady || loadingScreen) {
      return;
    }

    const mask = document.getElementById('loading-mask');

    if (!mask) {
      return;
    }

    loadingScreen = mask.cloneNode(true);
    loadingScreen.id = 'editor-loading-screen';
    loadingScreen.setAttribute('aria-hidden', 'true');

    // Sheets keep their ribbon in both roles; Word and Slides use a compact loader
    if (role.type !== 'cell') {
      loadingScreen.querySelectorAll('.sktoolbar, .brendpanel > :nth-child(2)').forEach(element => element.remove());
    }

    loadingScreen.querySelectorAll('[id]').forEach(element => element.removeAttribute('id'));
    document.body.appendChild(loadingScreen);
  }

  function removeLoadingScreen() {
    if (loadingScreen) {
      loadingScreen.remove();
      loadingScreen = null;
    }
  }

  window.finishEditorLoading = function () {
    if (isDocumentReady) {
      return;
    }

    isDocumentReady = true;
    requestAnimationFrame(() => requestAnimationFrame(removeLoadingScreen));
  };

  function setEditorLayoutRole(role) {
    const classes = document.documentElement.classList;
    const isKnown = role && typeof role.canEdit === 'boolean';
    const isViewer = isKnown && !role.canEdit;

    classes.toggle('editor-fixed-header', editorTypes.has(role.type));
    classes.toggle('editor-sheet-skeleton', role.type === 'cell');
    classes.toggle('editor-role-pending', !isKnown);
    classes.toggle('sk-role-viewer', !!isViewer);
    classes.toggle('sk-viewer-compact', !!isViewer && role.type !== 'cell');
    classes.toggle('sk-viewer-sheet', !!isViewer && role.type === 'cell');
    updateLoadingScreen(role);
  }

  function applyHostEditorLayoutRole() {
    let role;

    try {
      role = window.parent.editorLayoutRole;
    } catch (error) {}

    setEditorLayoutRole(role || { canEdit: true });
  }

  window.setEditorLayoutRole = setEditorLayoutRole;
  document.addEventListener('DOMContentLoaded', applyHostEditorLayoutRole, { once: true });
  applyHostEditorLayoutRole();
})();
