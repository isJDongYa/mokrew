// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/document/capabilities/pdfCapabilityIssues.mjs
export function addUniqueCapabilityIssue(issues, issue) {
    if (issues.some((entry) => entry.feature === issue.feature && entry.objectNumber === issue.objectNumber && entry.pageNumber === issue.pageNumber)) {
        return;
    }
    issues.push(issue);
}
export function featureFromCapabilityIssues(issues, featurePrefix, supportedDetail, issueDetail) {
    const featureIssues = issues.filter((issue) => issue.feature === featurePrefix || issue.feature.startsWith(`${featurePrefix}:`));
    if (featureIssues.some((issue) => issue.status === 'unsupported')) {
        return { status: 'unsupported', detail: issueDetail };
    }
    if (featureIssues.length > 0) {
        return { status: 'partial', detail: issueDetail };
    }
    return { status: 'supported', detail: supportedDetail };
}
