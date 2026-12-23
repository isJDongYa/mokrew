type EditingState = {
    sessionId: string;
    filePath: string;
    sourceDigest: string;
    documentAst: {revision: number} | undefined;
    cursor: number;
    cleanCursor: number;
    history: readonly unknown[];
    model: {security: {encrypted: boolean}} | undefined;
    signatureCount: number;
};

export function pdfEditingSessionState(session: EditingState) {
    if (!session.model || !session.documentAst) throw new Error('PDF document session is closed');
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
        encrypted: session.model.security.encrypted,
        signatureCount: session.signatureCount,
    });
}
