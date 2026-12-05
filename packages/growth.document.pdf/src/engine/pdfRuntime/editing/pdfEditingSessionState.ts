// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/editing/pdfEditingSessionState.mjs
export function pdfEditingSessionState(session) {
    return Object.freeze({
        id: session.sessionId,
        filePath: session.filePath,
        format: 'pdf',
        standard: 'ISO 32000-2:2020',
        sourceHash: session.sourceDigest,
        revision: session.documentAst.revision,
        dirty: session.cursor !== session.cleanCursor,
        canUndo: session.cursor > 0,
        canRedo: session.cursor < session.history.length,
        nativeAst: true,
        encrypted: session.model.security.encrypted,
        signatureCount: session.signatureCount,
    });
}
