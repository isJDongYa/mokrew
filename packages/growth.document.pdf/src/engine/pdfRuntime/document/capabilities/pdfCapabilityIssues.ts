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
