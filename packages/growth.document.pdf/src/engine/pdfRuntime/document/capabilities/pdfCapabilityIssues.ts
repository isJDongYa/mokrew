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
import type { PdfCapabilityFeature, PdfCapabilityIssue } from '../../pdfTypes.js';
export function addUniqueCapabilityIssue(issues: PdfCapabilityIssue[], issue: PdfCapabilityIssue): void {
    if (issues.some((entry) => entry.feature === issue.feature && entry.objectNumber === issue.objectNumber && entry.pageNumber === issue.pageNumber)) {
        return;
    }
    issues.push(issue);
}
export function featureFromCapabilityIssues(issues: PdfCapabilityIssue[], featurePrefix: string, supportedDetail: string, issueDetail: string): PdfCapabilityFeature {
    const featureIssues = issues.filter((issue) => issue.feature === featurePrefix || issue.feature.startsWith(`${featurePrefix}:`));
    if (featureIssues.some((issue) => issue.status === 'unsupported')) {
        return { status: 'unsupported', detail: issueDetail };
    }
    if (featureIssues.length > 0) {
        return { status: 'partial', detail: issueDetail };
    }
    return { status: 'supported', detail: supportedDetail };
}
