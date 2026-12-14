/**
 * dewordify.js - Production Ready Reverse-Parser for Wordify.js
 * Features: Zero-dependency setup (Auto-injects JSZip), Smart Table Recognition,
 * Dynamic Grid Mapping, Image Base64 Extraction, Hierarchy Reconstruction.
 * V6: Fixed "Images as Tables" bug. Word uses invisible tables for image grids;
 * now correctly intercepts these and extracts them as image_rows!
 * V7: Section headings are recognised by their own (whole) text / heading style instead of
 * "any paragraph that contains info/villkor/terms/bilder", which swallowed terms and turned the
 * rest of the terms into info text. Terms keep line breaks, bold and italics; bold runs are no
 * longer glued together with extra spaces; page breaks, centering and image sizes are imported;
 * image rows become normal image items; terms inside a table are imported.
 */

(function () {
    const TAG = "[Dewordify]";
    console.log(`${TAG} 🚀 Script loaded. Waiting for UI...`);

    let zipObj = null;
    let relsMap = {};
    let mediaFiles = {};

    // --- Utility: Auto-Load JSZip ---
    async function ensureJSZip() {
        if (typeof window.JSZip !== 'undefined') return window.JSZip;
        console.log(`${TAG} 📦 Injecting JSZip...`);
        return new Promise((resolve, reject) => {
            const script = document.createElement('script');
            script.src = 'vendor/jszip.min.js';
            script.onload = () => resolve(window.JSZip);
            script.onerror = () => reject(new Error("Kunde inte ladda JSZip-biblioteket."));
            document.head.appendChild(script);
        });
    }

    // --- Utility: Setup UI Binding ---
    function attachUI() {
        let fileInput = document.getElementById('docxUploadInput');
        let btn = document.getElementById('uploadDocxBtn');

        if (!fileInput || !btn) {
            const footer = document.querySelector('.footer');
            if (!footer) {
                setTimeout(attachUI, 500);
                return;
            }

            fileInput = document.createElement('input');
            fileInput.type = 'file';
            fileInput.id = 'docxUploadInput';
            fileInput.accept = '.docx';
            fileInput.style.display = 'none';

            btn = document.createElement('button');
            btn.className = 'footer-button';
            btn.id = 'uploadDocxBtn';
            btn.style.cssText = 'background-color: #2b579a; color: white;';
            btn.textContent = 'Ladda Word-offert (.docx)';

            const pdfBtn = document.getElementById('uploadPdfBtn');
            if (pdfBtn) {
                footer.insertBefore(fileInput, pdfBtn);
                footer.insertBefore(btn, pdfBtn);
            } else {
                footer.appendChild(fileInput);
                footer.appendChild(btn);
            }
            console.log(`${TAG} 🎛️ UI Injected dynamically.`);
        } else {
            console.log(`${TAG} 🎛️ Bound to existing HTML elements.`);
        }

        btn.removeEventListener('click', triggerInput);
        btn.addEventListener('click', triggerInput);

        fileInput.removeEventListener('change', handleFileSelect);
        fileInput.addEventListener('change', handleFileSelect);

        function triggerInput() { fileInput.click(); }
    }

    // --- XML Parsing Helpers (Robust & Strict) ---
    function getDirect(parent, nodeName) {
        if (!parent) return [];
        return Array.from(parent.childNodes).filter(n => n.localName === nodeName);
    }

    function directChild(parent, name) {
        return parent ? Array.from(parent.childNodes).find(n => n.localName === name) : null;
    }

    // w:val="0"/"false" switches a property off; anything else (including no value) means on
    function flagOn(el) {
        if (!el) return false;
        const v = el.getAttribute("w:val");
        return v !== "0" && v !== "false" && v !== "off";
    }

    // Characters inside a w:r run that become text
    function runChildText(child) {
        if (child.localName === "t") return child.textContent;
        if (child.localName === "tab") return " ";
        if (child.localName === "noBreakHyphen") return "-";
        if (child.localName === "br" || child.localName === "cr") {
            return child.getAttribute("w:type") === "page" ? "" : "\n"; // page breaks are handled separately
        }
        return "";
    }

    // Standard text extractor
    function extractTextRobust(node) {
        if (!node) return "";
        let text = "";
        const paragraphs = node.getElementsByTagName("w:p");

        if (paragraphs.length === 0) {
            const runs = node.getElementsByTagName("w:t");
            for (let i = 0; i < runs.length; i++) text += runs[i].textContent;
            return text.trim();
        }

        for (let i = 0; i < paragraphs.length; i++) {
            const p = paragraphs[i];
            let pText = "";
            const runs = p.getElementsByTagName("w:r");
            for (let j = 0; j < runs.length; j++) {
                const children = runs[j].childNodes;
                for (let k = 0; k < children.length; k++) pText += runChildText(children[k]);
            }
            if (pText.trim() !== "") text += pText.trim() + "\n";
        }
        return text.trim();
    }

    // Specialized text extractor that converts bold/italic runs into HTML <b>/<i> tags.
    // The result is HTML (the app stores terms and info text as HTML), so text is escaped.
    function extractTextWithFormatting(node) {
        if (!node) return "";
        let text = "";
        const paragraphs = node.getElementsByTagName("w:p");

        const parseRuns = (parent) => {
            let pText = "";
            const runs = parent.getElementsByTagName("w:r");
            for (let j = 0; j < runs.length; j++) {
                const r = runs[j];
                const rPr = directChild(r, "rPr");
                const isBold = flagOn(directChild(rPr, "b"));
                const isItalic = flagOn(directChild(rPr, "i"));

                let runText = "";
                const children = r.childNodes;
                for (let k = 0; k < children.length; k++) runText += runChildText(children[k]);

                if (runText) {
                    let html = runText.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
                    if (isItalic) html = `<i>${html}</i>`;
                    pText += isBold ? `<b>${html}</b>` : html;
                }
            }
            // Word splits one formatted word into several runs: merge neighbours WITHOUT adding anything between them
            return pText.replace(/<\/b><b>/g, '').replace(/<\/i><i>/g, '');
        };

        if (paragraphs.length === 0) return parseRuns(node);

        for (let i = 0; i < paragraphs.length; i++) {
            let pText = parseRuns(paragraphs[i]);
            if (pText.trim() !== "") text += pText.trim() + "\n";
        }
        return text.trim();
    }

    // --- Paragraph properties ---
    function paraProps(p) {
        const pPr = directChild(p, "pPr");
        const style = directChild(pPr, "pStyle");
        const jc = directChild(pPr, "jc");
        return {
            style: style ? (style.getAttribute("w:val") || "") : "",
            align: jc ? (jc.getAttribute("w:val") || "") : "",
            isList: !!directChild(pPr, "numPr"),
            pageBreakBefore: flagOn(directChild(pPr, "pageBreakBefore"))
        };
    }

    function hasPageBreak(p) {
        const brs = p.getElementsByTagName("w:br");
        for (let i = 0; i < brs.length; i++) if (brs[i].getAttribute("w:type") === "page") return true;
        return false;
    }

    const HEADING_STYLE_RE = /^(heading|rubrik)\s*\d/i;

    // Decides whether a paragraph is the heading of a section. Only the paragraph's WHOLE text counts
    // (a term like "Betalningsvillkor: 30 dagar" or "För mer information ..." is not a heading).
    // A real heading style (Heading 2 etc., which this app's Word export uses) is matched more loosely.
    function classifyHeading(text, isHeadingStyle) {
        const t = (text || "").trim().replace(/[:：]\s*$/, "").replace(/\s+/g, " ").toLowerCase();
        if (!t || t.length > 60) return null;

        const termsStrict = /^(?:(?:allmänna|generella|övriga|våra|gällande|general|our|standard)\s+)?(?:villkor|terms|conditions|(?:terms|villkor)\s*(?:and|&|och)\s*(?:conditions|bestämmelser)|terms of (?:sale|delivery|payment|business|service))$/;
        const optionalStrict = /^(?:alternativ|alternative|alternatives|options?|optional items?|tillval)(?:\s*[\/&-]\s*.+)?$/;
        const infoStrict = /^(?:info|information|bilder|images?|pictures?|bilagor|bifogat)(?:\s*[\/&-]\s*.+)?$/;

        if (termsStrict.test(t)) return "terms";
        if (optionalStrict.test(t)) return "optional";
        if (infoStrict.test(t)) return "info";

        if (isHeadingStyle) {
            if (/\b(villkor|terms|conditions)\b/.test(t) || /villkor$/.test(t)) return "terms";
            if (/\b(alternativ|alternative|alternatives|options?|tillval)\b/.test(t)) return "optional";
            if (/\b(info|information|bilder|images?|pictures?)\b/.test(t)) return "info";
        }
        return null;
    }

    function parseRobustNumber(str) {
        if (!str) return 0;
        if (/ingår|included/i.test(str)) return 0;

        let s = str.replace(/[\s\xA0]/g, '');
        s = s.replace(/[^\d,\.-]/g, '');
        if (!s) return 0;

        const lastComma = s.lastIndexOf(',');
        const lastDot = s.lastIndexOf('.');

        if (lastComma > -1 && lastDot > -1) {
            if (lastComma > lastDot) s = s.replace(/\./g, '').replace(',', '.');
            else s = s.replace(/,/g, '');
        } else if (lastComma > -1) {
            s = s.replace(',', '.');
        }

        return parseFloat(s) || 0;
    }

    // --- Extractor Logic ---
    async function extractImageBase64(rId) {
        try {
            const targetPath = relsMap[rId];
            if (!targetPath || !mediaFiles[targetPath]) return null;

            const fileData = mediaFiles[targetPath];
            const base64 = await fileData.async("base64");

            const ext = targetPath.split('.').pop().toLowerCase();
            let mime = "image/png";
            if (ext === "jpg" || ext === "jpeg") mime = "image/jpeg";
            if (ext === "gif") mime = "image/gif";
            if (ext === "svg") mime = "image/svg+xml";

            return `data:${mime};base64,${base64}`;
        } catch (e) {
            console.warn(`${TAG} Bildextraktion misslyckades för ID: ${rId}`, e);
            return null;
        }
    }

    // Returns [{ src, width }] where width (px) comes from the size the image has in the Word file
    async function extractImagesFromNode(node) {
        if (!node) return [];
        const blips = node.getElementsByTagName("a:blip");
        const results = [];
        for (let i = 0; i < blips.length; i++) {
            const rId = blips[i].getAttribute("r:embed");
            if (rId) {
                const b64 = await extractImageBase64(rId);
                if (b64) {
                    let width = null;
                    let drawing = blips[i];
                    while (drawing && drawing.localName !== "drawing") drawing = drawing.parentNode;
                    const extent = drawing ? drawing.getElementsByTagName("wp:extent")[0] : null;
                    const cx = extent ? parseInt(extent.getAttribute("cx"), 10) : NaN;
                    if (cx > 0) width = Math.round(cx / 9525); // EMU -> px
                    results.push({ src: b64, width });
                }
            }
        }
        return results;
    }

    // Analyzes a table dynamically returning node references to preserve metadata
    function analyzeTable(tblNode) {
        const rows = getDirect(tblNode, "tr");
        const grid = rows.map(tr => getDirect(tr, "tc").map(tc => ({
            text: extractTextRobust(tc),
            node: tc
        })));

        const flatTop = grid.slice(0, 2).map(r => r.map(c => c.text).join(" ").toLowerCase()).join(" ");

        let type = 'unknown';
        if (flatTop.includes("datum") || flatTop.includes("date") || flatTop.includes("offert nr")) type = 'header';
        else if (flatTop.includes("till:") || flatTop.includes("to:") || flatTop.includes("från:")) type = 'address';
        else if (flatTop.includes("antal") || flatTop.includes("quantity")) type = 'items';

        return { type, grid, tblNode };
    }

    // Processes item grids mapping standard & subitems dynamically
    function processItemsGrid(grid, targetArray, extractedData) {
        let colMap = { nr: 0, name: 1, qty: 2, price: 3 };
        let headerRowIdx = -1;

        for (let i = 0; i < grid.length; i++) {
            const rowText = grid[i].map(c => c.text).join(" ").toLowerCase();
            if (rowText.includes("antal") || rowText.includes("quantity")) {
                headerRowIdx = i;
                const headerCells = grid[i].map(c => c.text.toLowerCase());
                headerCells.forEach((cText, idx) => {
                    if (cText.includes("nr") || cText.includes("no")) colMap.nr = idx;
                    if (cText.includes("artikel") || cText.includes("name")) colMap.name = idx;
                    if (cText.includes("antal") || cText.includes("quantity")) colMap.qty = idx;
                    if (cText.includes("pris") || cText.includes("price")) colMap.price = idx;
                });
                break;
            }
        }

        let lastMainItem = null;

        for (let i = headerRowIdx + 1; i < grid.length; i++) {
            const rowCells = grid[i];
            if (!rowCells || rowCells.length === 0) continue;

            const fullRowText = rowCells.map(c => c.text).join(" ").toLowerCase();

            if (fullRowText.includes("total:") || (fullRowText.includes("total") && rowCells.length <= 2)) {
                const match = fullRowText.match(/([a-z]{3})$/i);
                if (match && match[1].toLowerCase() !== 'sek') {
                    extractedData.quote.useCustomCurrency = true;
                    extractedData.quote.customCurrency = match[1].toUpperCase();
                }
                break;
            }

            const nrCell = rowCells[colMap.nr];
            const nameDescRaw = rowCells[colMap.name] ? rowCells[colMap.name].text : "";
            const qtyText = rowCells[colMap.qty] ? rowCells[colMap.qty].text : "";
            const priceText = rowCells[colMap.price] ? rowCells[colMap.price].text : "";

            const nrText = nrCell ? nrCell.text.trim() : "";

            const lines = nameDescRaw.split('\n');
            const name = lines[0] ? lines[0].trim() : "";
            const desc = lines.length > 1 ? lines.slice(1).join('\n').trim() : "";

            const qty = parseRobustNumber(qtyText);
            const price = parseRobustNumber(priceText);

            if (!name && !desc && !nrText && price === 0) continue;

            const isPriceBakedIn = (price === 0 && (priceText.trim() === "" || priceText.trim() === "-" || priceText.toLowerCase().includes("ingår") || priceText.toLowerCase().includes("included")));

            // Detect True SubItems using Spaces, Italics, and Fallbacks
            let isSubItem = false;
            if (nrCell && nrCell.node) {
                const italics = nrCell.node.getElementsByTagName("w:i");
                for (let x = 0; x < italics.length; x++) {
                    const val = italics[x].getAttribute("w:val");
                    if (val !== "0" && val !== "false") {
                        isSubItem = true;
                        break;
                    }
                }
                if (!isSubItem) {
                    const ts = nrCell.node.getElementsByTagName("w:t");
                    if (ts.length > 0 && (ts[0].textContent.startsWith(" ") || ts[0].textContent.startsWith("\xA0"))) {
                        isSubItem = true;
                    }
                }
            }

            if (!isSubItem && lastMainItem && nrText && nrText.includes('.') && nrText.startsWith(lastMainItem.itemNumber.split('.')[0] + '.')) isSubItem = true;
            if (!isSubItem && !nrText && lastMainItem && qty === 0 && price === 0) isSubItem = true;

            const itemObj = {
                type: 'item',
                itemNumber: nrText,
                name: name,
                itemDescription: desc,
                quantity: qty,
                targetPrice: price,
                originalPrice: qty ? price / qty : 0,
                isPriceBakedIn: isPriceBakedIn,
                isHiddenFromPrint: false,
                vendorNotes: "",
                subItems: []
            };

            if (isSubItem && lastMainItem) {
                lastMainItem.subItems.push({
                    subItemNumber: itemObj.itemNumber,
                    subItemName: itemObj.name,
                    subItemDescription: itemObj.itemDescription,
                    subItemQuantity: itemObj.quantity,
                    subItemTargetPrice: itemObj.targetPrice,
                    subItemOriginalPrice: itemObj.originalPrice,
                    isPriceBakedIn: itemObj.isPriceBakedIn,
                    isHiddenFromPrint: false,
                    vendorNotes: ""
                });
            } else {
                targetArray.push(itemObj);
                lastMainItem = itemObj;
            }
        }
    }

    // Plain text of a paragraph/line as the app stores it (HTML with <br>)
    function toAppHtml(formattedText) {
        return formattedText.replace(/\n/g, '<br>');
    }

    // --- Core: Word file -> quote data (no side effects on the page) ---
    // Returns { data, logo } where logo is a data URL or null.
    async function docxToQuoteData(fileOrBlob) {
        await ensureJSZip();
        zipObj = await window.JSZip.loadAsync(fileOrBlob);

        relsMap = {};
        mediaFiles = {};
        let logo = null;

        const relsFile = zipObj.file("word/_rels/document.xml.rels");
        if (relsFile) {
            const relsXml = await relsFile.async("text");
            const relsDoc = new DOMParser().parseFromString(relsXml, "application/xml");
            Array.from(relsDoc.getElementsByTagName("Relationship")).forEach(rel => {
                relsMap[rel.getAttribute("Id")] = rel.getAttribute("Target");
            });
        }

        zipObj.folder("word/media").forEach((relativePath, fileObj) => {
            mediaFiles[`media/${relativePath}`] = fileObj;
        });

        // Read Document Body
        const docFile = zipObj.file("word/document.xml");
        if (!docFile) throw new Error("Ogiltig Word-fil: word/document.xml saknas.");
        const docXml = await docFile.async("text");
        const doc = new DOMParser().parseFromString(docXml, "application/xml");
        const body = doc.getElementsByTagName("w:body")[0];

        // Extracted Data Template
        const extractedData = {
            quote: { language: 'sv', visibility: { optional: false, info: false, terms: false } },
            companyA: {},
            companyB: {},
            items: [],
            optionalItems: [],
            infoImages: [],
            terms: []
        };

        let currentMode = 'pre-items';
        const pushImage = (img, centering) => {
            extractedData.infoImages.push({ type: 'image', src: img.src, width: img.width || 340, centering: centering, compressionImmune: false });
        };

        // Sequential Execution Flow
        const nodes = Array.from(body.childNodes);
        for (let i = 0; i < nodes.length; i++) {
            const node = nodes[i];
            const nodeName = node.localName;

            if (nodeName === "tbl") {
                const tblData = analyzeTable(node);

                if (tblData.type === 'header') {
                    const firstCellNode = getDirect(getDirect(node, "tr")[0], "tc")[0];
                    if (firstCellNode) {
                        const imgs = await extractImagesFromNode(firstCellNode);
                        if (imgs.length > 0) logo = imgs[0].src;
                    }

                    const text = tblData.grid.flat().map(c => c.text).join(" ");
                    const nrMatch = text.match(/(?:Nr|No):\s*(\S+)/i);
                    const dateMatch = text.match(/(?:Datum|Date):\s*([\d-]+)/i);
                    if (nrMatch) extractedData.quote.quoteNumber = nrMatch[1];
                    if (dateMatch) extractedData.quote.date = dateMatch[1];

                } else if (tblData.type === 'address') {
                    const row0 = tblData.grid[0] || [];
                    extractedData.quote.language = row0.map(c => c.text).join(" ").toLowerCase().includes("to:") ? 'en' : 'sv';

                    let colA = 0, colB = 1;
                    row0.forEach((cell, cIdx) => {
                        if (/till:|to:/i.test(cell.text)) colA = cIdx;
                        if (/från:|from:/i.test(cell.text)) colB = cIdx;
                    });

                    const parseAddress = (textBlock, targetObj) => {
                        textBlock.split('\n').map(l => l.replace(/Till:|To:|Från:|From:/gi, '').trim()).filter(Boolean)
                                 .forEach((l, idx) => targetObj[`line${idx + 1}`] = l);
                    };

                    if (row0[colA]) parseAddress(row0[colA].text, extractedData.companyA);
                    if (row0[colB]) parseAddress(row0[colB].text, extractedData.companyB);

                } else if (tblData.type === 'items') {
                    if (currentMode === 'optional') {
                        processItemsGrid(tblData.grid, extractedData.optionalItems, extractedData);
                        extractedData.quote.visibility.optional = true;
                        currentMode = 'post-optional';
                    } else {
                        processItemsGrid(tblData.grid, extractedData.items, extractedData);
                        currentMode = 'post-items';
                    }
                } else if (currentMode === 'terms') {
                    // Terms written as a table (e.g. number | text): one term per row
                    tblData.grid.forEach(row => {
                        const line = row.map(c => c.text.replace(/\n/g, ' ').trim()).filter(Boolean).join(' ');
                        if (line) extractedData.terms.push(line.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'));
                    });
                    extractedData.quote.visibility.terms = true;
                } else {
                    // Unrecognized tables go to Info section
                    if (currentMode === 'info' || currentMode === 'post-items' || currentMode === 'post-optional') {
                        // Is this table actually a hidden image layout?
                        const imagesInTable = await extractImagesFromNode(node);

                        if (imagesInTable.length > 0) {
                            // Images row by row, left to right: they are normal image items that sit side by side
                            const rows = getDirect(node, "tr");
                            for (let r = 0; r < rows.length; r++) {
                                const rowImages = await extractImagesFromNode(rows[r]);
                                rowImages.forEach(img => pushImage(img, 'left'));
                            }

                            // If the image grid also contains text captions, extract the text too
                            const textData = tblData.grid.map(row => row.map(cell => cell.text));
                            if (textData.flat().some(text => text.trim() !== "")) {
                                extractedData.infoImages.push({
                                    type: 'table',
                                    rows: tblData.grid.length,
                                    cols: tblData.grid[0].length,
                                    data: textData,
                                    centering: 'left'
                                });
                            }

                        } else {
                            // Normal Text Table
                            const textData = tblData.grid.map(row => row.map(cell => cell.text));
                            if (textData.flat().some(text => text.trim() !== "")) {
                                extractedData.infoImages.push({
                                    type: 'table',
                                    rows: tblData.grid.length,
                                    cols: tblData.grid[0].length,
                                    data: textData,
                                    centering: 'left'
                                });
                            }
                        }

                        extractedData.quote.visibility.info = true;
                        currentMode = 'info';
                    }
                }

            } else if (nodeName === "p") {
                const plainText = extractTextRobust(node);
                const props = paraProps(node);
                const isHeadingStyle = HEADING_STYLE_RE.test(props.style);
                const heading = classifyHeading(plainText, isHeadingStyle);

                if (heading === 'optional' && ['items', 'post-items', 'pre-items'].includes(currentMode)) {
                    currentMode = 'optional';
                    extractedData.quote.visibility.optional = true;
                    continue;
                } else if (heading === 'info') {
                    currentMode = 'info';
                    extractedData.quote.visibility.info = true;
                    continue;
                } else if (heading === 'terms') {
                    currentMode = 'terms';
                    extractedData.quote.visibility.terms = true;
                    continue;
                }

                const centering = props.align === 'center' ? 'center' : 'left';

                // Images that sit directly in a paragraph, in order
                const images = await extractImagesFromNode(node);
                if (images.length > 0) {
                    images.forEach(img => pushImage(img, centering));
                    extractedData.quote.visibility.info = true;
                    if (['pre-items', 'items', 'post-items', 'optional', 'post-optional'].includes(currentMode)) currentMode = 'info';
                    continue;
                }

                // Page break paragraph inside the info section
                if (currentMode === 'info' && (hasPageBreak(node) || props.pageBreakBefore) && !plainText) {
                    extractedData.infoImages.push({ type: 'page-break' });
                    continue;
                }

                // Text keeps inline <b>/<i> and line breaks
                let formattedText = extractTextWithFormatting(node);
                if (formattedText) {
                    if (props.isList && !/^\s*(<[bi]>)*\s*([•\-–*]|\d+[.)])/.test(formattedText)) formattedText = '• ' + formattedText;
                    if (currentMode === 'terms') {
                        extractedData.terms.push(toAppHtml(formattedText));
                    } else if (currentMode === 'info') {
                        extractedData.infoImages.push({ type: 'text', content: toAppHtml(formattedText), centering: centering });
                    }
                }
            }
        }

        return { data: extractedData, logo };
    }

    // --- Main Processor Hook ---
    async function handleFileSelect(event) {
        const file = event.target.files[0];
        if (!file) return;

        const msgEl = document.getElementById('statusMessage');
        if (msgEl) {
            msgEl.textContent = "Analyserar Word-dokument...";
            msgEl.style.color = "#2b579a";
        }

        try {
            const { data: extractedData, logo } = await docxToQuoteData(file);
            if (logo) localStorage.setItem('companyLogo', logo);

            // Integration
            if (typeof window.processIncomingJson === 'function') {
                window.processIncomingJson(JSON.stringify(extractedData), file.name);
            } else {
                window.jsonData = extractedData;
                if (typeof window.loadQuoteData === 'function') window.loadQuoteData(extractedData, file.name);
                if (typeof window.reRenderAll === 'function') window.reRenderAll();
                if (typeof window.saveToLocal === 'function') window.saveToLocal();
            }

            if (msgEl) {
                msgEl.textContent = `Word-offert laddades framgångsrikt! (${extractedData.items.length} artiklar, ${extractedData.optionalItems.length} alternativ, ${extractedData.terms.length} villkor, ${extractedData.infoImages.length} info-delar)`;
                msgEl.style.color = "green";
                setTimeout(() => { if (msgEl.textContent.includes("Word-offert")) msgEl.textContent = ''; }, 6000);
            }

        } catch (err) {
            console.error(`${TAG} ❌ Kritiskt Fel:`, err);
            if (msgEl) {
                msgEl.textContent = "Kunde inte tolka Word-filen. Fel: " + err.message;
                msgEl.style.color = "red";
            }
            alert("Ett fel uppstod vid inläsning av Word-filen.");
        } finally {
            event.target.value = '';
            zipObj = null;
            relsMap = {};
            mediaFiles = {};
        }
    }

    // Exposed for tests.html only (no effect on the app)
    window.__dewordifyInternals = { docxToQuoteData, classifyHeading, extractTextWithFormatting };

    // --- Init ---
    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', attachUI);
    } else {
        attachUI();
    }

})();
