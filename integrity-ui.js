
export function displayIntegrityReport(report, container) {
    if (!container) return;

    const escapeHTML = value =>
        String(value).replace(/[&<>"']/g, char => ({
            "&": "&amp;",
            "<": "&lt;",
            ">": "&gt;",
            '"': "&quot;",
            "'": "&#39;"
        })[char]);

    const statusLabels = {
        passed: "Inspection passed",
        needs_attention: "Needs attention",
        failed: "Inspection failed"
    };

    const issueHTML = report.issues.map(issue => `
        <article class="integrity-issue ${escapeHTML(issue.severity)}">
            <strong>${escapeHTML(issue.code)}</strong>
            <p>${escapeHTML(issue.message)}</p>
            <small>${escapeHTML(issue.recommendation)}</small>
        </article>
    `).join("");

    container.innerHTML = `
        <section class="integrity-report">
            <h2>Document Integrity Report</h2>

            <p>${escapeHTML(report.filename)}</p>

            <h3>${escapeHTML(
                statusLabels[report.status] || "Inspection complete"
            )}</h3>

            <div class="integrity-statistics">
                <p>Package files: ${report.statistics.packageFiles}</p>
                <p>XML files: ${report.statistics.xmlFiles}</p>
                <p>Images: ${report.statistics.images}</p>
                <p>Tables: ${report.statistics.tables}</p>
                <p>Paragraphs: ${report.statistics.paragraphs}</p>
            </div>

            <div class="integrity-counts">
                <span>Errors: ${report.summary.error}</span>
                <span>Warnings: ${report.summary.warning}</span>
                <span>Information: ${report.summary.info}</span>
            </div>

            <div class="integrity-issues">
                ${issueHTML || "<p>No issues detected.</p>"}
            </div>

            <small>
                Inspection time:
                ${escapeHTML(report.checkedAt)}
            </small>
        </section>
    `;
}
