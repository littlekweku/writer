
export const DOCXEngine = (() => {
    const getLibraries = () => {
        if (!window.mammoth) {
            throw new Error("Mammoth DOCX importer is not loaded.");
        }

        if (!window.docx) {
            throw new Error("DOCX exporter is not loaded.");
        }

        return {
            mammoth: window.mammoth,
            docx: window.docx
        };
    };

    const ATTRIBUTES = {
        A: ["href", "title"],
        IMG: ["src", "alt", "width", "height"],
        TD: ["colspan", "rowspan"],
        TH: ["colspan", "rowspan"],
        FONT: ["size"]
    };

    // Toolbar sizes 3-7 (12, 14, 18, 24, 32 pt) in Word half-points.
    const FONT_HALF_POINTS = { 3: 24, 4: 28, 5: 36, 6: 48, 7: 64 };

    // Only allow safe document markup in the editable area.
    function sanitizeHTML(html) {
        const parsed = new DOMParser().parseFromString(
            html,
            "text/html"
        );

        const allowed = new Set([
            "P", "DIV", "H1", "H2", "H3", "H4",
            "STRONG", "B", "EM", "I", "U", "S",
            "UL", "OL", "LI", "BR",
            "BLOCKQUOTE", "TABLE", "THEAD", "TBODY",
            "TR", "TH", "TD", "A", "SPAN", "IMG", "HR", "FONT"
        ]);

        function clean(parent) {
            [...parent.childNodes].forEach(node => {
                if (node.nodeType === Node.COMMENT_NODE) {
                    node.remove();
                    return;
                }

                if (node.nodeType !== Node.ELEMENT_NODE) return;

                if (!allowed.has(node.tagName)) {
                    const replacement = document.createDocumentFragment();

                    while (node.firstChild) {
                        replacement.appendChild(node.firstChild);
                    }

                    node.replaceWith(replacement);
                    return;
                }

                const align = node.style && node.style.textAlign;
                const keep = ATTRIBUTES[node.tagName] || [];

                [...node.attributes].forEach(attribute => {
                    if (!keep.includes(attribute.name.toLowerCase())) {
                        node.removeAttribute(attribute.name);
                    }
                });

                if (/^(left|center|right|justify)$/.test(align || "")) {
                    node.style.textAlign = align;
                }

                if (
                    node.tagName === "IMG" &&
                    !/^data:image\/(png|jpe?g|gif|bmp|webp);base64,/i.test(
                        node.getAttribute("src") || ""
                    )
                ) {
                    node.remove();
                    return;
                }

                if (node.tagName === "A") {
                    const href = node.getAttribute("href") || "";

                    if (!/^https?:\/\//i.test(href)) {
                        node.removeAttribute("href");
                    }

                    node.setAttribute("rel", "noopener noreferrer");
                }

                clean(node);
            });
        }

        clean(parsed.body);

        return parsed.body.innerHTML;
    }

    // Import a DOCX file into safe editable HTML.
    async function importDOCX(file) {
        const { mammoth } = getLibraries();

        if (!(file instanceof File)) {
            throw new Error("Please select a DOCX file.");
        }

        if (!file.name.toLowerCase().endsWith(".docx")) {
            throw new Error("Only .docx files are supported.");
        }

        const arrayBuffer = await file.arrayBuffer();

        const result = await mammoth.convertToHtml(
            { arrayBuffer },
            {
                includeDefaultStyleMap: true,
                ignoreEmptyParagraphs: false
            }
        );

        const safeHTML = sanitizeHTML(result.value);

        return {
            title: file.name.replace(/\.docx$/i, ""),
            html: safeHTML || "<p></p>",
            warnings: result.messages || [],
            sourceName: file.name,
            importedAt: new Date().toISOString()
        };
    }

    function extractText(element) {
        return element.textContent || "";
    }

    function makeTextRuns(element, docx) {
        const runs = [];

        function walk(node, fmt, out) {
            if (node.nodeType === Node.TEXT_NODE) {
                if (node.textContent) {
                    out.push(new docx.TextRun({
                        text: node.textContent,
                        bold: fmt.bold,
                        italics: fmt.italics,
                        underline: fmt.underline ? { type: "single" } : undefined,
                        strike: fmt.strike,
                        size: fmt.size,
                        color: fmt.color
                    }));
                }

                return;
            }

            if (node.nodeType !== Node.ELEMENT_NODE) return;

            const tag = node.tagName.toLowerCase();

            // Nested lists are exported as their own paragraphs.
            if (tag === "ul" || tag === "ol") return;

            if (tag === "br") {
                out.push(new docx.TextRun({ break: 1 }));
                return;
            }

            if (tag === "img") {
                const match = /^data:image\/(png|jpe?g|gif|bmp);base64,(.+)$/i.exec(
                    node.getAttribute("src") || ""
                );

                if (match) {
                    const naturalW = Number(node.getAttribute("width")) || 300;
                    const naturalH = Number(node.getAttribute("height")) || 200;
                    const width = Math.min(naturalW, 600);

                    out.push(new docx.ImageRun({
                        data: Uint8Array.from(atob(match[2]), c => c.charCodeAt(0)),
                        type: match[1].toLowerCase().replace("jpeg", "jpg"),
                        transformation: {
                            width,
                            height: Math.round(width * naturalH / naturalW)
                        }
                    }));
                }

                return;
            }

            const next = {
                bold: fmt.bold || tag === "b" || tag === "strong",
                italics: fmt.italics || tag === "i" || tag === "em",
                underline: fmt.underline || tag === "u",
                strike: fmt.strike || tag === "s",
                size: (tag === "font" && FONT_HALF_POINTS[node.getAttribute("size")]) || fmt.size,
                color: fmt.color
            };

            const href = node.getAttribute("href") || "";

            if (tag === "a" && /^https?:\/\//i.test(href)) {
                const inner = [];

                [...node.childNodes].forEach(child =>
                    walk(child, { ...next, underline: true, color: "0563C1" }, inner)
                );

                out.push(new docx.ExternalHyperlink({ children: inner, link: href }));
                return;
            }

            [...node.childNodes].forEach(child => walk(child, next, out));
        }

        [...element.childNodes].forEach(node => walk(node, {}, runs));

        return runs.length ? runs : [new docx.TextRun("")];
    }

    function htmlToBlocks(html, docx) {
        const parsed = new DOMParser().parseFromString(
            sanitizeHTML(html),
            "text/html"
        );

        const blocks = [];
        const warnings = [];
        let listCounter = 0;
        let currentInstance = 0;

        function paragraphFrom(element, options = {}) {
            const headingLevels = {
                h1: "Heading1",
                h2: "Heading2",
                h3: "Heading3",
                h4: "Heading4"
            };

            const tag = element.tagName.toLowerCase();

            const paragraphOptions = {
                children: makeTextRuns(element, docx)
            };

            if (headingLevels[tag]) {
                paragraphOptions.heading = headingLevels[tag];
            }

            const align = element.style && element.style.textAlign;

            if (align) {
                paragraphOptions.alignment = {
                    left: "left",
                    center: "center",
                    right: "right",
                    justify: "both"
                }[align];
            }

            if (tag === "blockquote") {
                paragraphOptions.indent = { left: 720 };
            }

            if (options.bullet) {
                paragraphOptions.bullet = { level: 0 };
            }

            if (options.numbered) {
                paragraphOptions.numbering = {
                    reference: "emekel-numbering",
                    level: 0,
                    instance: currentInstance
                };
            }

            return new docx.Paragraph(paragraphOptions);
        }

        function processList(list, numbered = false) {
            [...list.children].forEach(item => {
                if (item.tagName.toLowerCase() !== "li") return;

                const paragraph = paragraphFrom(item, {
                    bullet: !numbered,
                    numbered
                });

                blocks.push(paragraph);

                [...item.children].forEach(child => {
                    if (["UL", "OL"].includes(child.tagName)) {
                        processList(
                            child,
                            child.tagName === "OL"
                        );
                    }
                });
            });
        }

        function processTable(table) {
            const rows = [...table.querySelectorAll(":scope > tbody > tr, :scope > thead > tr, :scope > tr")];

            if (!rows.length) {
                warnings.push("An empty table was skipped.");
                return;
            }

            const cols = Math.max(...rows.map(row => row.children.length), 1);
            const cellWidth = Math.floor(9360 / cols);

            const tableRows = rows.map(row => {
                const cells = [...row.children]
                    .filter(cell => ["TD", "TH"].includes(cell.tagName))
                    .map(cell => {
                        const paragraph = new docx.Paragraph({
                            children: makeTextRuns(cell, docx)
                        });

                        return new docx.TableCell({
                            children: [paragraph],
                            width: { size: cellWidth, type: docx.WidthType.DXA }
                        });
                    });

                return new docx.TableRow({
                    children: cells.length
                        ? cells
                        : [new docx.TableCell({
                            children: [new docx.Paragraph("")]
                        })]
                });
            });

            blocks.push(new docx.Table({
                rows: tableRows,
                width: { size: cellWidth * cols, type: docx.WidthType.DXA },
                columnWidths: Array(cols).fill(cellWidth),
                layout: docx.TableLayoutType.FIXED
            }));
        }

        function processNode(node) {
            if (node.nodeType !== Node.ELEMENT_NODE) return;

            const tag = node.tagName.toLowerCase();

            if (["p", "div", "h1", "h2", "h3", "h4", "blockquote"].includes(tag)) {
                if (tag === "div" && node.querySelector("p, table, ul, ol")) {
                    [...node.children].forEach(processNode);
                } else {
                    blocks.push(paragraphFrom(node));
                }

                return;
            }

            if (tag === "hr") {
                blocks.push(new docx.Paragraph({
                    children: [new docx.PageBreak()]
                }));
                return;
            }

            if (tag === "ul" || tag === "ol") {
                if (tag === "ol") currentInstance = ++listCounter;
                processList(node, tag === "ol");
                return;
            }

            if (tag === "table") {
                processTable(node);
                return;
            }

            if (tag === "img") {
                blocks.push(new docx.Paragraph({
                    children: makeTextRuns({ childNodes: [node] }, docx)
                }));
                return;
            }

            if (tag === "br") {
                blocks.push(new docx.Paragraph(""));
                return;
            }

            [...node.children].forEach(processNode);
        }

        [...parsed.body.childNodes].forEach(node => {
            if (node.nodeType === Node.TEXT_NODE) {
                if (node.textContent.trim()) {
                    blocks.push(new docx.Paragraph(node.textContent));
                }
            } else {
                processNode(node);
            }
        });

        if (!blocks.length) {
            blocks.push(new docx.Paragraph(""));
        }

        return { blocks, warnings };
    }

    // Read each image's real size, and convert WebP/BMP to PNG, before export.
    async function prepareImages(html) {
        const parsed = new DOMParser().parseFromString(
            sanitizeHTML(html),
            "text/html"
        );

        for (const img of parsed.body.querySelectorAll("img")) {
            try {
                const probe = new Image();
                probe.src = img.getAttribute("src");
                await probe.decode();

                if (!/^data:image\/(png|jpe?g|gif);/i.test(probe.src)) {
                    const canvas = document.createElement("canvas");
                    canvas.width = probe.naturalWidth;
                    canvas.height = probe.naturalHeight;
                    canvas.getContext("2d").drawImage(probe, 0, 0);
                    img.setAttribute("src", canvas.toDataURL("image/png"));
                }

                img.setAttribute("width", probe.naturalWidth);
                img.setAttribute("height", probe.naturalHeight);
            } catch {
                img.remove();
            }
        }

        return parsed.body.innerHTML;
    }

    // Export the editor's HTML into a new DOCX file.
    async function exportDOCX(html, title = "Emekel Document") {
        const { docx } = getLibraries();

        const { blocks, warnings } = htmlToBlocks(await prepareImages(html), docx);

        const documentFile = new docx.Document({
            numbering: {
                config: [{
                    reference: "emekel-numbering",
                    levels: [{
                        level: 0,
                        format: docx.LevelFormat.DECIMAL,
                        text: "%1.",
                        alignment: docx.AlignmentType.LEFT,
                        style: { paragraph: { indent: { left: 720, hanging: 360 } } }
                    }]
                }]
            },
            creator: "Emekel Office",
            title,
            description: "Created with Emekel Writer",
            sections: [{
                properties: {
                    page: {
                        margin: {
                            top: 1440,
                            right: 1440,
                            bottom: 1440,
                            left: 1440
                        }
                    }
                },
                children: blocks
            }]
        });

        const blob = await docx.Packer.toBlob(documentFile);

        return {
            blob,
            warnings,
            filename: `${safeFilename(title)}.docx`
        };
    }

    function safeFilename(value) {
        return String(value || "Emekel Document")
            .replace(/[\\/:*?"<>|]/g, "_")
            .trim()
            .slice(0, 100) || "Emekel Document";
    }

    function download(blob, filename) {
        const url = URL.createObjectURL(blob);
        const link = document.createElement("a");

        link.href = url;
        link.download = filename;

        document.body.appendChild(link);
        link.click();
        link.remove();

        setTimeout(() => URL.revokeObjectURL(url), 1000);
    }

    return {
        importDOCX,
        exportDOCX,
        download,
        sanitizeHTML
    };
})();
