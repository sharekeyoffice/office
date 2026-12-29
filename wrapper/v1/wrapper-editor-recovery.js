'use strict';

export async function initializeEditorRecovery(officeEditorContext, getEditorMode) {
    const { launchParams, sessionStorageKey, appOrigin, bridgeUrl, bridgeClientUrl } = officeEditorContext;
    const { createOfficeBridgeClient, createOfficeBridgeDiscovery } = await import(bridgeClientUrl);

    const bridgeClient = createOfficeBridgeClient({
        bridgeUrl,
        scope: { appOrigin, sessionId: launchParams.sessionId }
    });

    let recoverySession = null;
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

    // Capture before the transport's pagehide handlers change the mode or clear the recovery session
    window.addEventListener(
        'pagehide',
        function () {
            if (isStaleDocumentReloadRequested) {
                return;
            }

            const state = getEditorSnapshot();

            const isConnectedToOpener = !window.isOfficeHostManagedByBridge && state.hostConnected;

            if (!state.loaded || isConnectedToOpener) {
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

        if (!editorMessenger || editorMessenger._destroyed) {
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
        const isRecoveredHostConnected = !!recoverySession?.isHostAttached;
        const savedEditorSession = officeEditorContext.savedSession;
        let mode;

        if (savedEditorSession) {
            mode = savedEditorSession.mode;
        } else if (!isRecoveredHostConnected && editorModeToRestore) {
            mode = editorModeToRestore;
        } else {
            mode = getEditorMode();
        }

        const isInitialHostSessionConnected = !savedEditorSession &&
            !window.isOfficeHostManagedByBridge &&
            hasLiveOpener() &&
            (!editorMessenger || !editorMessenger.isInitialHostSessionClosed);

        return {
            editorId: launchParams.editorId,
            fileId: launchParams.fileId,
            ownerId: launchParams.ownerId,
            editorType: launchParams.editorType,
            isExternal: launchParams.isExternal,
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
            lockHostId: editorMessenger?.lockHostId ?? savedEditorSession?.lockHostId ?? null
        };
    }

    function matchesCurrentDocument(data, state = getEditorSnapshot()) {
        const isSameDocument = data.editorId === launchParams.editorId &&
            data.fileId === launchParams.fileId &&
            data.ownerId === launchParams.ownerId;

        if (!isSameDocument || state.savePending) {
            return false;
        }

        if (data.awaitingLoad) {
            return state.awaitingLoad && !state.dirty;
        }

        return state.baseSeq !== null && data.baseSeq === state.baseSeq;
    }

    function clearRecoverySession() {
        if (!recoverySession) {
            return;
        }

        const { isHostAttached } = recoverySession;

        recoverySession = null;

        if (!isHostAttached) {
            discovery.discover();

            return;
        }

        editorModeToRestore = getEditorMode();
        window.recoveredOfficeTransport = null;

        const editorMessenger = window.officeEditorMessenger;
        const hasActiveEditor = editorMessenger && !editorMessenger._destroyed;
        const isSaveInterrupted = hasActiveEditor && editorMessenger.pendingSaveId !== null;

        if (isSaveInterrupted) {
            editorMessenger.onSaveAck({
                saveId: editorMessenger.pendingSaveId,
                ok: false,
                reason: 'Save transport disconnected'
            });
        }

        if (hasActiveEditor) {
            editorMessenger.showHostCloseModal();
        }

        // onSaveAck already notified the bridge when the save was interrupted
        if (!isSaveInterrupted) {
            discovery.discover();
        }
    }

    function handleHostHeartbeatTimeout() {
        if (!recoverySession) {
            return;
        }

        // Let a suspended app discard its session when it resumes
        try {
            sendBridgeReply(recoverySession.appConnectionId, 'editor:recovery-lease-expired', {
                leaseId: recoverySession.id
            });
        } finally {
            clearRecoverySession();
        }
    }

    function sendBridgeReply(recipientId, name, data) {
        bridgeClient.send({ name, payload: Object.assign({ recipientId }, data) });
    }

    function matchesRecoverySession(senderId, leaseId) {
        return recoverySession?.appConnectionId === senderId && recoverySession.id === leaseId;
    }

    function requestCleanReload(data) {
        const state = getEditorSnapshot();
        const canReloadDocument = !recoverySession &&
            matchesCurrentDocument(data, state) &&
            state.loaded &&
            !state.hostConnected &&
            !state.dirty &&
            data.reloadToSeq > state.baseSeq;

        if (!canReloadDocument) {
            return false;
        }

        try {
            storeEditorSessionForReload('view', null);

            return true;
        } catch (_) {
            return false;
        }
    }

    function handleRecoveryRequest({ senderId }, data) {
        if (isStaleDocumentReloadRequested) {
            return;
        }

        const isCurrentSession = matchesRecoverySession(senderId, data.leaseId);

        if (data.action === 'release') {
            if (isCurrentSession) {
                clearRecoverySession();
            }

            return;
        }

        const isReloadRequest = data.action === 'reload-clean';
        const canClaimEditor = !isReloadRequest && !recoverySession && matchesCurrentDocument(data);
        const isAccepted = isReloadRequest ? requestCleanReload(data) : isCurrentSession || canClaimEditor;

        if (canClaimEditor) {
            recoverySession = {
                appConnectionId: senderId,
                id: data.leaseId,
                isHostAttached: false,
                documentState: data
            };
        }

        sendBridgeReply(senderId, 'editor:recovery-lease-result', {
            requestId: data.requestId,
            leaseId: data.leaseId,
            ok: isAccepted
        });

        if (isReloadRequest && isAccepted) {
            isStaleDocumentReloadRequested = true;
            window.location.reload();
        }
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

            return bridgeClient.sendBinary({
                recipientId: recoverySession.appConnectionId,
                event: {
                    name: 'editor:recovered-saved',
                    payload: {
                        leaseId: recoverySession.id,
                        fileId: launchParams.fileId,
                        saveId: message.saveId,
                        fileName: message.fileName,
                        baseSeq
                    }
                },
                buffer: message.bytes
            });
        }

        bridgeClient.send({
            name: 'editor:recovery-event',
            payload: {
                recipientId: recoverySession.appConnectionId,
                leaseId: recoverySession.id,
                data: message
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
            const canAttachHost = !recoverySession.isHostAttached &&
                matchesCurrentDocument(data.data, state) &&
                data.data.dirty === state.dirty &&
                !state.hostConnected;

            if (canAttachHost) {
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
                ok: recoverySession.isHostAttached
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

            recoverySession.isTransportReady = true;
            window.recoveredOfficeTransport.onHeartbeatTimeout = handleHostHeartbeatTimeout;
            window.dispatchEvent(new Event('host-ping'));

            if (!recoverySession.isAwaitingEditorMode) {
                editorMessenger.hideHostCloseModal();
            }
        } else if (event.name === 'editor:recovery-focus') {
            window.focus();
        } else if (event.name === 'editor:recovery-command') {
            handleHostCommand(editorMessenger, data.data);
        }
    }

    function handleHostCommand(editorMessenger, message) {
        if (message.type === 'host-close') {
            clearRecoverySession();

            return;
        }

        const isModeChange = message.type === 'set-mode';

        if (isModeChange) {
            recoverySession.isReadyToSave = message.mode === 'edit';
        }

        editorMessenger.handleInbound(message);

        if (!isModeChange || !recoverySession?.isAwaitingEditorMode) {
            return;
        }

        recoverySession.isAwaitingEditorMode = false;

        if (recoverySession.isTransportReady) {
            editorMessenger.hideHostCloseModal();
        }
    }

    function registerEditorSession() {
        if (!hasLiveOpener()) {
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
        const isUnrelatedRegistration = !window.opener ||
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

            // Only the exact opener can prove that its previous app instance was replaced
            // Another app tab discovering this editor must not end its recovery session
            if (recoverySession?.isHostAttached) {
                if (recoverySession.appConnectionId === openerConnectionId) {
                    recoverySession.isOwnedByOpener = true;
                } else if (recoverySession.isOwnedByOpener) {
                    clearRecoverySession();
                }
            }

            if (!window.isOfficeHostManagedByBridge && editorMessenger && !editorMessenger._destroyed) {
                editorMessenger.markInitialHostSessionClosed();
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
        if (window.isOfficeHostManagedByBridge) {
            return !!recoverySession?.isReadyToSave && bridgeClient.state === 'connected';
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

        const isCurrentSession = matchesRecoverySession(senderId, payload.leaseId);

        if (!isExpectedDocument || !isWaitingForDocument || !isCurrentSession) {
            throw new Error('Recovery document does not match the waiting editor');
        }

        hasDocumentReloadStarted = true;
        editorMessenger.handleInbound({ ...message, bytes: new Uint8Array(buffer) });
    });

    bridgeClient.onStateChange(function (state) {
        if (state.state !== 'connected') {
            registrationId = '';
            clearRecoverySession();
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
            if (recoverySession?.appConnectionId === event.senderId) {
                clearRecoverySession();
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

        const hasPendingDocumentChanged = !!recoverySession &&
            !recoverySession.isHostAttached &&
            !matchesCurrentDocument(recoverySession.documentState);

        if (hasPendingDocumentChanged) {
            clearRecoverySession();

            return;
        }

        discovery.discover();
    });

    window.addEventListener('pagehide', clearRecoverySession);

    return bridgeClient.connect();
}
