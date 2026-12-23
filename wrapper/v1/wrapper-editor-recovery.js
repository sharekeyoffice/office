'use strict';

// Limit unfinished claims to the app's recovery preparation window.
const RECOVERY_PREPARATION_TIMEOUT_MS = 180_000;

export async function initializeEditorRecovery(officeEditorContext, getEditorMode) {
    const { launchParams, sessionStorageKey, appOrigin, bridgeUrl, bridgeClientUrl } = officeEditorContext;
    const { createOfficeBridgeClient, createOfficeBridgeDiscovery } = await import(bridgeClientUrl);

    const bridgeClient = createOfficeBridgeClient({
        bridgeUrl,
        scope: { appOrigin, sessionId: launchParams.sessionId }
    });

    let recoverySession = null;
    let recoveryPreparationTimer = null;
    let editorModeToRestore = null;
    let registrationId = '';
    let openerConnectionId = null;
    let hasDocumentReloadStarted = false;
    let isStaleDocumentReloadRequested = false;

    function storeEditorSessionForReload(mode, hostSessionId) {
        sessionStorage.setItem(
            sessionStorageKey,
            JSON.stringify({
                mode,
                lockHostId: hostSessionId
            })
        );
    }

    // Capture before the transport's pagehide handlers change the mode or clear the recovery session.
    window.addEventListener(
        'pagehide',
        function () {
            if (launchParams.isExternal || isStaleDocumentReloadRequested) {
                return;
            }

            const state = getEditorSnapshot();

            if (!state.loaded || (!window.isOfficeHostManagedByBridge && state.hostConnected)) {
                return;
            }

            try {
                storeEditorSessionForReload(state.mode, state.lockHostId);
            } catch (_) {}
        },
        true
    );

    function hasLiveOpener() {
        return !!window.opener && !window.opener.closed;
    }

    function checkInitialHostSessionStatus() {
        const editorMessenger = window.officeEditorMessenger;

        if (!editorMessenger || editorMessenger._destroyed || launchParams.isExternal) {
            return;
        }

        if (!officeEditorContext.savedSession && !window.isOfficeHostManagedByBridge && !hasLiveOpener()) {
            editorMessenger.markInitialHostSessionClosed();
        }
    }

    window.addEventListener('focus', checkInitialHostSessionStatus);
    document.addEventListener('visibilitychange', checkInitialHostSessionStatus);

    function getEditorSnapshot() {
        const editorMessenger = window.officeEditorMessenger;
        const isRecoveredHostConnected = !!(recoverySession && recoverySession.isHostAttached);
        const savedEditorSession = officeEditorContext.savedSession;
        let mode;

        if (savedEditorSession) {
            mode = savedEditorSession.mode;
        } else if (!isRecoveredHostConnected && editorModeToRestore) {
            mode = editorModeToRestore;
        } else {
            mode = getEditorMode();
        }

        const isInitialHostSessionConnected =
            !savedEditorSession &&
            !window.isOfficeHostManagedByBridge &&
            hasLiveOpener() &&
            (!editorMessenger || !editorMessenger.isInitialHostSessionClosed);

        return {
            editorId: launchParams.editorId,
            fileId: launchParams.fileId,
            ownerId: launchParams.ownerId,
            editorType: launchParams.editorType,
            isExternal: launchParams.isExternal,
            sessionId: launchParams.sessionId,
            loaded: window.isOfficeDocumentReady === true,
            dirty: window.__editorDirty === true,
            awaitingLoad: !!savedEditorSession &&
                !hasDocumentReloadStarted &&
                !!editorMessenger &&
                window.isOfficeDocumentReady !== true,
            baseSeq: window.isOfficeDocumentReady && editorMessenger && !editorMessenger._destroyed ?
                    editorMessenger.bridgeBaseSeq :
                    null,
            savePending: !editorMessenger || editorMessenger.pendingSaveId !== null,
            hostConnected: isRecoveredHostConnected || isInitialHostSessionConnected,
            mode,
            lockHostId: (editorMessenger && editorMessenger.lockHostId) ||
                (savedEditorSession && savedEditorSession.lockHostId) ||
                null
        };
    }

    function matchesCurrentDocument(data, state = getEditorSnapshot()) {
        const isSameDocument = data.editorId === launchParams.editorId &&
            data.fileId === launchParams.fileId &&
            data.ownerId === launchParams.ownerId;

        if (!isSameDocument || state.savePending || state.isExternal) {
            return false;
        }

        if (data.awaitingLoad) {
            return state.awaitingLoad && !state.dirty;
        }

        return state.baseSeq !== null && data.baseSeq === state.baseSeq;
    }

    function clearRecoverySession(reason) {
        clearTimeout(recoveryPreparationTimer);

        if (!recoverySession) {
            return;
        }

        const isHostAttached = recoverySession.isHostAttached;
        let isSaveInterrupted = false;
        recoverySession = null;

        if (isHostAttached) {
            editorModeToRestore = getEditorMode();
            window.recoveredOfficeTransport = null;
            const editorMessenger = window.officeEditorMessenger;

            if (editorMessenger && !editorMessenger._destroyed) {
                if (editorMessenger.pendingSaveId !== null) {
                    isSaveInterrupted = true;
                    editorMessenger.onSaveAck({
                        saveId: editorMessenger.pendingSaveId,
                        ok: false,
                        reason: 'Save transport disconnected'
                    });
                }

                editorMessenger.showHostCloseModal();
            }
        }

        console.log('[office-bridge] recovery reservation released', reason);

        // onSaveAck already notified the bridge when the save was interrupted
        if (!isSaveInterrupted) {
            discovery.discover();
        }
    }

    function handleRecoverySessionTimeout() {
        if (!recoverySession) {
            return;
        }

        // Let a suspended app discard its session when it resumes
        try {
            sendBridgeReply(recoverySession.appConnectionId, 'editor:recovery-lease-expired', {
                leaseId: recoverySession.id
            });
        } finally {
            clearRecoverySession('expired');
        }
    }

    function sendBridgeReply(recipientId, name, data) {
        bridgeClient.send({ name, payload: Object.assign({ recipientId }, data) });
    }

    function matchesRecoverySession(senderId, leaseId) {
        return recoverySession && recoverySession.appConnectionId === senderId && recoverySession.id === leaseId;
    }

    function handleRecoveryRequest(event, data) {
        if (data.action === 'reload-clean') {
            const state = getEditorSnapshot();
            const editorMessenger = window.officeEditorMessenger;
            let isDocumentReloadAllowed =
                !recoverySession &&
                !isStaleDocumentReloadRequested &&
                matchesCurrentDocument(data, state) &&
                state.loaded &&
                !state.hostConnected &&
                !state.dirty &&
                editorMessenger &&
                !editorMessenger._destroyed &&
                data.reloadToSeq > state.baseSeq;

            if (isDocumentReloadAllowed) {
                try {
                    storeEditorSessionForReload('view', null);
                } catch (_) {
                    isDocumentReloadAllowed = false;
                }
            }

            sendBridgeReply(event.senderId, 'editor:recovery-lease-result', {
                requestId: data.requestId,
                leaseId: data.leaseId,
                ok: !!isDocumentReloadAllowed
            });

            if (isDocumentReloadAllowed) {
                isStaleDocumentReloadRequested = true;
                window.location.reload();
            }

            return;
        }

        if (isStaleDocumentReloadRequested) {
            return;
        }

        const isCurrentRecoverySession = matchesRecoverySession(event.senderId, data.leaseId);

        if (data.action === 'release') {
            if (isCurrentRecoverySession) {
                clearRecoverySession('released-by-app');
            }

            return;
        }

        let rejectionReason = null;

        if (recoverySession && !isCurrentRecoverySession) {
            rejectionReason = 'busy';
        } else if (!recoverySession && !matchesCurrentDocument(data)) {
            rejectionReason = 'editor-state-changed';
        } else if (!recoverySession) {
            recoverySession = {
                appConnectionId: event.senderId,
                id: data.leaseId,
                isHostAttached: false,
                documentState: {
                    editorId: launchParams.editorId,
                    fileId: launchParams.fileId,
                    ownerId: launchParams.ownerId,
                    baseSeq: data.baseSeq,
                    awaitingLoad: data.awaitingLoad
                }
            };
            recoveryPreparationTimer = setTimeout(handleRecoverySessionTimeout, RECOVERY_PREPARATION_TIMEOUT_MS);
        }

        sendBridgeReply(event.senderId, 'editor:recovery-lease-result', {
            requestId: data.requestId,
            leaseId: data.leaseId,
            ok: rejectionReason === null,
            reason: rejectionReason
        });
    }

    function sendToRecoveredHost(message) {
        if (!recoverySession || !recoverySession.isHostAttached || bridgeClient.state !== 'connected') {
            throw new Error('Recovered host is unavailable');
        }

        if (message.type === 'saved') {
            const baseSeq = getEditorSnapshot().baseSeq;

            if (baseSeq === null) {
                throw new Error('Recovered save has no confirmed baseline');
            }

            return bridgeClient.sendBinary(
                recoverySession.appConnectionId,
                {
                    name: 'editor:recovered-saved',
                    payload: {
                        leaseId: recoverySession.id,
                        fileId: launchParams.fileId,
                        saveId: message.saveId,
                        fileName: message.fileName,
                        baseSeq
                    }
                },
                message.bytes
            );
        }

        bridgeClient.send({
            name: 'editor:recovery-event',
            payload: {
                recipientId: recoverySession.appConnectionId,
                leaseId: recoverySession.id,
                data: JSON.parse(JSON.stringify(message))
            }
        });

        return null;
    }

    function handleRecoveryCommand(event, data) {
        if (!matchesRecoverySession(event.senderId, data.leaseId)) {
            return;
        }

        const editorMessenger = window.officeEditorMessenger;

        if (!editorMessenger || editorMessenger._destroyed) {
            return;
        }

        if (event.name === 'editor:recovery-attach') {
            const state = getEditorSnapshot();
            const isAttachmentAccepted = recoverySession.isHostAttached ||
                (matchesCurrentDocument(data.data, state) && data.data.dirty === state.dirty && !state.hostConnected);

            if (isAttachmentAccepted && !recoverySession.isHostAttached) {
                recoverySession.isHostAttached = true;
                recoverySession.isOwnedByOpener = recoverySession.appConnectionId === openerConnectionId;
                editorModeToRestore = null;
                window.isOfficeHostManagedByBridge = true;
                window.recoveredOfficeTransport = { send: sendToRecoveredHost };
                recoverySession.isAwaitingEditorMode = !state.awaitingLoad;

                if (state.loaded) {
                    editorMessenger.showHostCloseModal();
                }
            }

            sendBridgeReply(event.senderId, 'editor:recovery-attached', {
                leaseId: data.leaseId,
                ok: !!isAttachmentAccepted
            });

            return;
        }

        if (!recoverySession.isHostAttached) {
            return;
        }

        if (event.name === 'editor:recovery-ready') {
            if (recoverySession.isTransportReady) {
                return;
            }

            clearTimeout(recoveryPreparationTimer);
            recoverySession.isTransportReady = true;
            window.recoveredOfficeTransport.onHeartbeatTimeout = handleRecoverySessionTimeout;
            window.dispatchEvent(new Event('host-ping'));

            if (!recoverySession.isAwaitingEditorMode) {
                editorMessenger.hideHostCloseModal();
            }

            console.log('[office-bridge] recovered session connected');
        } else if (event.name === 'editor:recovery-focus') {
            window.focus();
        } else if (event.name === 'editor:recovery-command') {
            const message = data.data;

            if (message.type === 'host-close') {
                clearRecoverySession('host-closed');

                return;
            }

            if (message.type === 'set-mode') {
                recoverySession.isReadyToSave = message.mode === 'edit';
            }

            editorMessenger.handleInbound(message);

            if (message.type === 'set-mode' && recoverySession.isAwaitingEditorMode) {
                recoverySession.isAwaitingEditorMode = false;

                if (recoverySession.isTransportReady) {
                    editorMessenger.hideHostCloseModal();
                }
            }
        }
    }

    function registerEditorSession() {
        if (!hasLiveOpener() || launchParams.isExternal) {
            return;
        }

        registrationId = crypto.randomUUID();
        window.opener.postMessage(
            {
                type: 'register',
                requestId: registrationId,
                connectionId: bridgeClient.connection.connectionId,
                editorId: launchParams.editorId,
                fileId: launchParams.fileId,
                ownerId: launchParams.ownerId
            },
            appOrigin
        );
    }

    window.addEventListener('message', function (event) {
        const data = event.data;
        const isUnrelatedRegistration =
            !window.opener ||
            event.source !== window.opener ||
            event.origin !== appOrigin ||
            !registrationId ||
            data?.requestId !== registrationId ||
            data.editorConnectionId !== bridgeClient.connection.connectionId;

        if (isUnrelatedRegistration) {
            return;
        }

        const editorMessenger = window.officeEditorMessenger;

        if (data.type === 'session-missing') {
            openerConnectionId = data.appConnectionId;

            // Only the exact opener can prove that its previous app instance was replaced.
            // Another app tab discovering this editor must not end its recovery session.
            if (recoverySession && recoverySession.isHostAttached) {
                if (recoverySession.appConnectionId === openerConnectionId) {
                    recoverySession.isOwnedByOpener = true;
                } else if (recoverySession.isOwnedByOpener) {
                    clearRecoverySession('opener-reloaded');
                }
            }

            if (!window.isOfficeHostManagedByBridge && editorMessenger && !editorMessenger._destroyed) {
                editorMessenger.markInitialHostSessionClosed();
                console.log('[office-bridge] opener confirmed editor session missing');
            }

            return;
        }

        if (data.type === 'registered') {
            openerConnectionId = data.appConnectionId;
        }
    });

    // Do not start a save while no host can accept it
    // Keep the known baseline and local edits
    window.canSaveOfficeDocument = function () {
        if (launchParams.isExternal) {
            return true;
        }

        if (window.isOfficeHostManagedByBridge) {
            return !!(
                recoverySession &&
                recoverySession.isHostAttached &&
                recoverySession.isReadyToSave &&
                bridgeClient.state === 'connected'
            );
        }

        return getEditorSnapshot().hostConnected;
    };

    bridgeClient.onBinary(function ({ name, senderId, payload, buffer }) {
        const editorMessenger = window.officeEditorMessenger;
        const message = payload.data;
        const isExpectedDocument = name === 'host:recovery-load' &&
            payload.editorId === launchParams.editorId &&
            payload.fileId === launchParams.fileId &&
            message?.userId === launchParams.ownerId;
        const state = getEditorSnapshot();
        const isWaitingForDocument = recoverySession?.isHostAttached &&
            recoverySession.documentState.awaitingLoad &&
            state.awaitingLoad &&
            !state.dirty &&
            !editorMessenger._destroyed;

        if (!isExpectedDocument || !isWaitingForDocument || !matchesRecoverySession(senderId, payload.leaseId)) {
            throw new Error('Recovery document does not match the waiting editor');
        }

        hasDocumentReloadStarted = true;
        editorMessenger.handleInbound({ ...message, bytes: new Uint8Array(buffer) });
        console.log('[office-bridge] reloaded editor document received', { currentSeq: message.currentSeq });
    });

    bridgeClient.onStateChange(function (state) {
        console.log('[office-bridge] state', state);

        if (state.state !== 'connected') {
            registrationId = '';
            clearRecoverySession('disconnected');
        } else {
            registerEditorSession();
        }
    });

    bridgeClient.subscribe(function (event) {
        const data = event.payload;

        if (data?.recipientId !== bridgeClient.connection.connectionId) {
            return;
        }

        if (event.name === 'bridge:peer-disconnected') {
            if (recoverySession && recoverySession.appConnectionId === event.senderId) {
                clearRecoverySession('host-disconnected');
            } else if (!window.isOfficeHostManagedByBridge && openerConnectionId === event.senderId) {
                openerConnectionId = null;
                registrationId = '';
                // The app can lose its worker connection while direct postMessage still works
                checkInitialHostSessionStatus();
            }

            return;
        }

        if (event.name === 'editor:recovery-lease') {
            handleRecoveryRequest(event, data);

            return;
        }

        if (event.name === 'editor:state-request') {
            sendBridgeReply(event.senderId, 'editor:state', {
                requestId: data.requestId,
                snapshot: getEditorSnapshot()
            });

            return;
        }

        handleRecoveryCommand(event, data);
    });

    const discovery = createOfficeBridgeDiscovery(bridgeClient, 'office', registerEditorSession);

    window.addEventListener('office-bridge:editor-state-changed', function () {
        // A second reload before the document opens still needs the same session
        if (officeEditorContext.savedSession && window.isOfficeDocumentReady === true) {
            officeEditorContext.savedSession = null;

            try {
                sessionStorage.removeItem(sessionStorageKey);
            } catch (_) {}
        }

        if (
            recoverySession &&
            !recoverySession.isHostAttached &&
            !matchesCurrentDocument(recoverySession.documentState)
        ) {
            clearRecoverySession('editor-state-changed');

            return;
        }

        discovery.discover();
    });

    window.addEventListener('pagehide', function () {
        clearRecoverySession('page-hidden');
    });

    return bridgeClient.connect();
}
