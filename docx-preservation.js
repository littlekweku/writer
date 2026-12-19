
export const DOCXPreservation = (() => {
    const sessions = new Map();

    function requireJSZip() {
        if (!window.JSZip) {
            throw new Error("JSZip is required for DOCX preservation.");
        }

        return window.JSZip;
    }

    function detectFeatures(zip) {
        const files = Object.keys(zip.files);

        const has = path => Boolean(zip.file(path));

        return {
            headers: files.some(path =>
                /^word\/header\d+\.xml$/i.test(path)
            ),

            footers: files.some(path =>
                /^word\/footer\d+\.xml$/i.test(path)
            ),

            comments: has("word/comments.xml"),

            footnotes: has("word/footnotes.xml"),

            endnotes: has("word/endnotes.xml"),

            numbering: has("word/numbering.xml"),

            styles: has("word/styles.xml"),

            settings: has("word/settings.xml"),

            theme: has("word/theme/theme1.xml"),

            embeddedFonts: files.some(path =>
                /^word\/fonts\//i.test(path)
            ),

            media: files.filter(path =>
                /^word\/media\//i.test(path)
            ).length,

            customXml: files.some(path =>
                /^customXml\//i.test(path)
            ),

            macros: files.some(path =>
                /\.bin$/i.test(path)
            ),

            trackedChanges: false
        };
    }

    async function inspectTrackedChanges(zip) {
        const documentPart = zip.file("word/document.xml");

        if (!documentPart) return false;

        const xml = await documentPart.async("string");

        return /<w:(ins|del|moveFrom|moveTo)(\s|>)/.test(xml);
    }

    async function open(file) {
        const JSZip = requireJSZip();

        if (!(file instanceof File)) {
            throw new Error("A DOCX file is required.");
        }

        if (!file.name.toLowerCase().endsWith(".docx")) {
            throw new Error("Only DOCX files are supported.");
        }

        const zip = await JSZip.loadAsync(file, {
            checkCRC32: true
        });

        const requiredParts = [
            "[Content_Types].xml",
            "_rels/.rels",
            "word/document.xml"
        ];

        const missingParts = requiredParts.filter(
            path => !zip.file(path)
        );

        if (missingParts.length) {
            throw new Error(
                "Invalid DOCX package. Missing: " +
                missingParts.join(", ")
            );
        }

        const id = crypto.randomUUID
            ? crypto.randomUUID()
            : `${Date.now()}-${Math.random()}`;

        const features = detectFeatures(zip);

        features.trackedChanges =
            await inspectTrackedChanges(zip);

        const inventory = Object.keys(zip.files)
            .filter(path => !zip.files[path].dir)
            .map(path => ({
                path,
                size: zip.files[path]._data?.uncompressedSize ?? null
            }));

        const session = {
            id,
            filename: file.name,
            originalFile: file,
            zip,
            openedAt: new Date().toISOString(),
            features,
            inventory,
            modified: false
        };

        sessions.set(id, session);

        return {
            id,
            filename: session.filename,
            features,
            inventory,
            modified: false
        };
    }

    function getSession(id) {
        const session = sessions.get(id);

        if (!session) {
            throw new Error("DOCX preservation session not found.");
        }

        return session;
    }

    function getFeatureWarnings(id) {
        const session = getSession(id);
        const warnings = [];

        const features = session.features;

        if (features.headers) warnings.push("Headers detected.");
        if (features.footers) warnings.push("Footers detected.");
        if (features.comments) warnings.push("Comments detected.");
        if (features.footnotes) warnings.push("Footnotes detected.");
        if (features.endnotes) warnings.push("Endnotes detected.");
        if (features.embeddedFonts) warnings.push("Embedded fonts detected.");
        if (features.customXml) warnings.push("Custom XML detected.");
        if (features.macros) warnings.push("Binary package components detected.");
        if (features.trackedChanges) warnings.push("Tracked changes detected.");

        return warnings;
    }

    function exportOriginal(id) {
        const session = getSession(id);

        // Return the original bytes, not a reconstructed DOCX.
        return {
            blob: session.originalFile.slice(
                0,
                session.originalFile.size,
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            ),
            filename: session.filename
        };
    }

    function downloadOriginal(id) {
        const result = exportOriginal(id);
        const url = URL.createObjectURL(result.blob);

        const link = document.createElement("a");
        link.href = url;
        link.download = result.filename;

        document.body.appendChild(link);
        link.click();
        link.remove();

        setTimeout(() => URL.revokeObjectURL(url), 1000);
    }

    function markModified(id) {
        const session = getSession(id);
        session.modified = true;
    }

    function getSessionStatus(id) {
        const session = getSession(id);

        return {
            filename: session.filename,
            openedAt: session.openedAt,
            modified: session.modified,
            originalPreserved: true,
            features: session.features
        };
    }

    function close(id) {
        return sessions.delete(id);
    }

    return {
        open,
        getSessionStatus,
        getFeatureWarnings,
        exportOriginal,
        downloadOriginal,
        markModified,
        close
    };
})();
