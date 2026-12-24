/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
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
