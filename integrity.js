
const REQUIRED_PARTS = [
    "[Content_Types].xml",
    "_rels/.rels",
    "word/document.xml"
];

function addIssue(report, severity, code, message, recommendation) {
    report.issues.push({
        severity,
        code,
        message,
        recommendation
    });
}

function parseXML(xml, filename, report) {
    const parser = new DOMParser();
    const document = parser.parseFromString(xml, "application/xml");

    if (
        document.getElementsByTagName("parsererror").length > 0
    ) {
        addIssue(
            report,
            "error",
            "INVALID_XML",
            `${filename} contains unreadable XML.`,
            "Repair or recreate this document part before editing."
        );

        return null;
    }

    return document;
}

function normalizePackagePath(base, target) {
    if (!target || target.startsWith("/")) {
        return target?.replace(/^\/+/, "") || "";
    }

    const parts = base.split("/");
    parts.pop();

    for (const part of target.split("/")) {
        if (!part || part === ".") continue;

        if (part === "..") {
            if (parts.length === 0) {
                throw new Error("Relationship escapes package root.");
            }

            parts.pop();
        } else {
            parts.push(part);
        }
    }

    return parts.join("/");
}

function getReportSummary(report) {
    const counts = {
        error: 0,
        warning: 0,
        info: 0
    };

    for (const issue of report.issues) {
        counts[issue.severity]++;
    }

    report.summary = counts;

    if (counts.error > 0) {
        report.status = "failed";
    } else if (counts.warning > 0) {
        report.status = "needs_attention";
    } else {
        report.status = "passed";
    }

    return report;
}

export async function inspectDOCX(file) {
    const report = {
        filename: file?.name || "Unknown document",
        format: "DOCX",
        checkedAt: new Date().toISOString(),
        status: "checking",
        summary: {},
        statistics: {
            packageFiles: 0,
            xmlFiles: 0,
            images: 0,
            tables: 0,
            paragraphs: 0,
            floatingImages: 0
        },
        issues: []
    };

    if (!(file instanceof File)) {
        addIssue(
            report,
            "error",
            "INVALID_FILE",
            "The supplied object is not a file.",
            "Select a DOCX file."
        );

        return getReportSummary(report);
    }

    if (!file.name.toLowerCase().endsWith(".docx")) {
        addIssue(
            report,
            "error",
            "WRONG_FORMAT",
            "This file does not have a DOCX extension.",
            "Select a DOCX document."
        );

        return getReportSummary(report);
    }

    if (!window.JSZip) {
        addIssue(
            report,
            "error",
            "ZIP_LIBRARY_MISSING",
            "The DOCX inspection library could not be loaded.",
            "Check your internet connection and reload Emekel Writer."
        );

        return getReportSummary(report);
    }

    let zip;

    try {
        zip = await window.JSZip.loadAsync(file, {
            checkCRC32: true
        });
    } catch (error) {
        addIssue(
            report,
            "error",
            "INVALID_PACKAGE",
            "The file could not be opened as a valid DOCX package.",
            "Try opening the original in a compatible office application and saving a fresh DOCX copy."
        );

        return getReportSummary(report);
    }

    const files = Object.keys(zip.files).filter(
        name => !zip.files[name].dir
    );

    report.statistics.packageFiles = files.length;

    for (const required of REQUIRED_PARTS) {
        if (!zip.file(required)) {
            addIssue(
                report,
                "error",
                "MISSING_REQUIRED_PART",
                `Required package part is missing: ${required}`,
                "Restore the missing DOCX package component."
            );
        }
    }

    if (report.issues.some(issue => issue.severity === "error")) {
        return getReportSummary(report);
    }

    const xmlDocuments = new Map();

    for (const filename of files) {
        if (!filename.toLowerCase().endsWith(".xml") &&
            !filename.toLowerCase().endsWith(".rels")) {
            continue;
        }

        report.statistics.xmlFiles++;

        try {
            const xml = await zip.file(filename).async("string");
            const parsed = parseXML(xml, filename, report);

            if (parsed) {
                xmlDocuments.set(filename, parsed);
            }
        } catch {
            addIssue(
                report,
                "error",
                "XML_READ_FAILURE",
                `Could not read ${filename}.`,
                "Recreate this package part."
            );
        }
    }

    // Inspect content types.
    const contentTypes = xmlDocuments.get("[Content_Types].xml");

    if (contentTypes) {
        const overrides = [
            ...contentTypes.getElementsByTagName("Override")
        ];

        const defaults = [
            ...contentTypes.getElementsByTagName("Default")
        ];

        const declaredParts = new Set(
            overrides.map(item =>
                item.getAttribute("PartName")?.replace(/^\/+/, "")
            )
        );

        const declaredExtensions = new Set(
            defaults.map(item =>
                item.getAttribute("Extension")?.toLowerCase()
            )
        );

        for (const filename of files) {
            if (filename === "[Content_Types].xml") continue;

            const extension = filename.split(".").pop()?.toLowerCase();

            if (
                extension &&
                !declaredExtensions.has(extension) &&
                !declaredParts.has(filename)
            ) {
                addIssue(
                    report,
                    "warning",
                    "UNDECLARED_CONTENT_TYPE",
                    `${filename} has no explicit content type declaration.`,
                    "Check the package content-type declarations."
                );
            }
        }
    }

    // Inspect internal relationships.
    for (const [filename, xml] of xmlDocuments) {
        if (!filename.endsWith(".rels")) continue;

        const relationships = [
            ...xml.getElementsByTagName("Relationship")
        ];

        const sourcePath = filename === "_rels/.rels"
            ? ""
            : filename.replace(/_rels\/([^/]+)\.rels$/, "$1");

        for (const relationship of relationships) {
            const target = relationship.getAttribute("Target");
            const mode = relationship.getAttribute("TargetMode");

            if (mode === "External") continue;

            try {
                const resolved = normalizePackagePath(
                    sourcePath,
                    target
                );

                if (!zip.file(resolved)) {
                    addIssue(
                        report,
                        "warning",
                        "BROKEN_RELATIONSHIP",
                        `A relationship in ${filename} points to missing file ${resolved}.`,
                        "Restore the missing target or repair the relationship."
                    );
                }
            } catch {
                addIssue(
                    report,
                    "error",
                    "INVALID_RELATIONSHIP",
                    `An invalid relationship was found in ${filename}.`,
                    "Repair the package relationship."
                );
            }
        }
    }

    // Inspect the main document.
    const documentXML = xmlDocuments.get("word/document.xml");

    if (documentXML) {
        const wordNS =
            "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        const drawingNS =
            "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";

        report.statistics.paragraphs =
            documentXML.getElementsByTagNameNS(wordNS, "p").length;

        report.statistics.tables =
            documentXML.getElementsByTagNameNS(wordNS, "tbl").length;

        report.statistics.images =
            documentXML.getElementsByTagNameNS(
                "http://schemas.openxmlformats.org/drawingml/2006/main",
                "blip"
            ).length;

        report.statistics.floatingImages =
            documentXML.getElementsByTagNameNS(
                drawingNS,
                "anchor"
            ).length;

        if (report.statistics.floatingImages > 0) {
            addIssue(
                report,
                "warning",
                "FLOATING_IMAGES",
                `${report.statistics.floatingImages} floating image anchor(s) were found.`,
                "Review image positioning across different office applications."
            );
        }

        if (report.statistics.tables > 0) {
            addIssue(
                report,
                "info",
                "TABLES_FOUND",
                `${report.statistics.tables} table(s) were found.`,
                "Review column widths, row splitting and table positioning."
            );
        }

        if (report.statistics.images > 0) {
            addIssue(
                report,
                "info",
                "IMAGES_FOUND",
                `${report.statistics.images} image reference(s) were found.`,
                "Check image dimensions, relationships and display positions."
            );
        }
    }

    // Check for styles and numbering.
    if (!zip.file("word/styles.xml")) {
        addIssue(
            report,
            "warning",
            "MISSING_STYLES",
            "The document has no styles.xml part.",
            "Check paragraph and character style consistency."
        );
    }

    if (!zip.file("word/numbering.xml")) {
        addIssue(
            report,
            "info",
            "NO_NUMBERING_PART",
            "No numbering.xml part was found.",
            "This is normal if the document does not use numbered lists."
        );
    }

    // Check document media.
    report.statistics.images = Math.max(
        report.statistics.images,
        files.filter(name => name.startsWith("word/media/")).length
    );

    if (report.statistics.packageFiles === 0) {
        addIssue(
            report,
            "error",
            "EMPTY_PACKAGE",
            "The DOCX package contains no files.",
            "Use a valid DOCX document."
        );
    }

    return getReportSummary(report);
}
