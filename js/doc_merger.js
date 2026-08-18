/**
 * Pure Frontend Unified Document Merge Engine (DOCX & PPTX)
 * Handles high-fidelity XML placeholder replacement and batch generation for:
 * 1. Microsoft Word (.docx)
 * 2. Microsoft PowerPoint (.pptx)
 * Works 100% client-side without any server dependencies.
 */

(function (window) {
    'use strict';

    // Regex to match placeholders: <<TAG>> or {{TAG}}
    const PLACEHOLDER_REGEX = /<<([^<>]+)>>|\{\{([^{}]+)\}\}/g;

    function escapeRegExp(string) {
        return string.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }

    function sanitizeFilename(filename, defaultExt = '.docx') {
        if (!filename) return `document${defaultExt}`;
        let cleaned = filename.replace(/[<>:"/\\|?*\x00-\x1f]/g, '_').trim().replace(/\.+$/, '');
        return cleaned || `document${defaultExt}`;
    }

    /**
     * Detects document format: 'docx', 'pptx', or 'unknown'
     */
    function detectDocType(zip, filename = '') {
        const fn = (filename || '').toLowerCase();
        if (fn.endsWith('.docx')) return 'docx';
        if (fn.endsWith('.pptx')) return 'pptx';

        if (zip.file('word/document.xml')) return 'docx';
        if (zip.file('ppt/presentation.xml')) return 'pptx';
        return 'unknown';
    }

    // =========================================================================
    // PLACEHOLDER SCANNER (Unified DOCX & PPTX)
    // =========================================================================
    async function scanPlaceholders(arrayBuffer, filename = '') {
        if (typeof JSZip === 'undefined') {
            throw new Error('JSZip library is not loaded');
        }

        const zip = await JSZip.loadAsync(arrayBuffer);
        const docType = detectDocType(zip, filename);
        const tags = new Set();
        const parser = new DOMParser();

        if (docType === 'docx') {
            // Scan Word files: document.xml, headers, footers, footnotes
            const wordXmlFiles = Object.keys(zip.files).filter(name => 
                /^word\/(document|header\d+|footer\d+|footnotes|endnotes)\.xml$/i.test(name)
            );

            for (const path of wordXmlFiles) {
                const xmlStr = await zip.file(path).async('string');
                const xmlDoc = parser.parseFromString(xmlStr, 'text/xml');
                const paragraphs = xmlDoc.getElementsByTagNameNS('*', 'p');

                for (let i = 0; i < paragraphs.length; i++) {
                    const p = paragraphs[i];
                    const tElements = p.getElementsByTagNameNS('*', 't');
                    let fullText = '';
                    for (let j = 0; j < tElements.length; j++) {
                        fullText += tElements[j].textContent || '';
                    }

                    let match;
                    while ((match = PLACEHOLDER_REGEX.exec(fullText)) !== null) {
                        const tag = (match[1] || match[2] || '').trim();
                        if (tag) tags.add(tag);
                    }
                }
            }
        } else {
            // Scan PowerPoint slides
            const slideFiles = Object.keys(zip.files).filter(name => /^ppt\/slides\/slide\d+\.xml$/i.test(name));

            for (const slidePath of slideFiles) {
                const slideXml = await zip.file(slidePath).async('string');
                const xmlDoc = parser.parseFromString(slideXml, 'text/xml');
                const paragraphs = xmlDoc.getElementsByTagNameNS('*', 'p');

                for (let i = 0; i < paragraphs.length; i++) {
                    const p = paragraphs[i];
                    const tElements = p.getElementsByTagNameNS('*', 't');
                    let fullText = '';
                    for (let j = 0; j < tElements.length; j++) {
                        fullText += tElements[j].textContent || '';
                    }

                    let match;
                    while ((match = PLACEHOLDER_REGEX.exec(fullText)) !== null) {
                        const tag = (match[1] || match[2] || '').trim();
                        if (tag) tags.add(tag);
                    }
                }
            }
        }

        return {
            docType: docType === 'unknown' ? 'docx' : docType,
            placeholders: Array.from(tags).sort()
        };
    }

    // =========================================================================
    // XML SPLIT-RUN REPLACEMENT (WORD & PPTX)
    // =========================================================================
    function replacePlaceholdersInXml(xmlString, rowMapping) {
        const parser = new DOMParser();
        const xmlDoc = parser.parseFromString(xmlString, 'text/xml');

        const parseError = xmlDoc.querySelector('parsererror');
        if (parseError) {
            console.warn('DOMParser error, fallback to regex:', parseError.textContent);
            let replaced = xmlString;
            for (const tag in rowMapping) {
                const val = rowMapping[tag] !== undefined && rowMapping[tag] !== null ? String(rowMapping[tag]) : '';
                const regex1 = new RegExp(`<<\\s*${escapeRegExp(tag)}\\s*>>`, 'g');
                const regex2 = new RegExp(`\\{\\{\\s*${escapeRegExp(tag)}\\s*\\}\\}`, 'g');
                replaced = replaced.replace(regex1, val).replace(regex2, val);
            }
            return replaced;
        }

        const paragraphs = xmlDoc.getElementsByTagNameNS('*', 'p');

        for (let i = 0; i < paragraphs.length; i++) {
            const p = paragraphs[i];
            const tElements = p.getElementsByTagNameNS('*', 't');
            if (!tElements || tElements.length === 0) continue;

            // Concatenate full paragraph text
            let fullText = '';
            for (let j = 0; j < tElements.length; j++) {
                fullText += tElements[j].textContent || '';
            }

            // Check if any placeholder exists
            let hasMatch = false;
            for (const tag in rowMapping) {
                if (fullText.includes(`<<${tag}>>`) || fullText.includes(`{{${tag}}}`)) {
                    hasMatch = true;
                    break;
                }
            }

            if (!hasMatch) continue;

            // Perform replacements
            let replacedText = fullText;
            for (const tag in rowMapping) {
                const val = rowMapping[tag] !== undefined && rowMapping[tag] !== null ? String(rowMapping[tag]) : '';
                const regex1 = new RegExp(`<<\\s*${escapeRegExp(tag)}\\s*>>`, 'g');
                const regex2 = new RegExp(`\\{\\{\\s*${escapeRegExp(tag)}\\s*\\}\\}`, 'g');
                replacedText = replacedText.replace(regex1, val).replace(regex2, val);
            }

            // Put replaced text in first t element, preserve whitespace, empty the rest
            let firstSet = false;
            for (let j = 0; j < tElements.length; j++) {
                if (!firstSet) {
                    tElements[j].textContent = replacedText;
                    tElements[j].setAttribute('xml:space', 'preserve');
                    firstSet = true;
                } else {
                    tElements[j].textContent = '';
                }
            }
        }

        const serializer = new XMLSerializer();
        return serializer.serializeToString(xmlDoc);
    }

    // =========================================================================
    // ROW MAPPING & FILENAME GENERATOR
    // =========================================================================
    function buildRowMapping(rowObject, columnMapping) {
        const mapping = {};
        for (const tag in columnMapping) {
            const colName = columnMapping[tag];
            if (colName && rowObject[colName] !== undefined) {
                let val = rowObject[colName];
                if (val instanceof Date) {
                    val = val.toISOString().split('T')[0];
                }
                mapping[tag] = String(val);
            } else {
                mapping[tag] = '';
            }
        }
        return mapping;
    }

    function generateFilename(pattern, rowMapping, rowIndex, defaultExt = '.docx') {
        if (!pattern || !pattern.trim()) {
            pattern = `Dokumen_<<NO>>_<<NAMA>>${defaultExt}`;
        }

        let name = pattern;
        for (const tag in rowMapping) {
            const val = rowMapping[tag] || '';
            const regex1 = new RegExp(`<<\\s*${escapeRegExp(tag)}\\s*>>`, 'g');
            const regex2 = new RegExp(`\\{\\{\\s*${escapeRegExp(tag)}\\s*\\}\\}`, 'g');
            name = name.replace(regex1, val).replace(regex2, val);
        }

        name = name.replace(/<<[^<>]+>>|\{\{[^{}]+\}\}/g, String(rowIndex + 1));

        if (!name.toLowerCase().endsWith(defaultExt)) {
            name += defaultExt;
        }

        return sanitizeFilename(name, defaultExt);
    }

    // =========================================================================
    // INDIVIDUAL FILES GENERATION (ZIP) - WORD & PPTX
    // =========================================================================
    async function generateIndividualZip(arrayBuffer, docType, datasetRows, columnMapping, filenamePattern, onProgress) {
        const masterZip = new JSZip();
        const totalRows = datasetRows.length;
        const usedFilenames = new Set();
        const ext = docType === 'docx' ? '.docx' : '.pptx';

        for (let i = 0; i < totalRows; i++) {
            const row = datasetRows[i];
            const rowMap = buildRowMapping(row, columnMapping);
            let filename = generateFilename(filenamePattern, rowMap, i, ext);

            if (usedFilenames.has(filename)) {
                let counter = 1;
                const baseName = filename.replace(new RegExp(`\\${ext}$`, 'i'), '');
                while (usedFilenames.has(`${baseName}_${counter}${ext}`)) {
                    counter++;
                }
                filename = `${baseName}_${counter}${ext}`;
            }
            usedFilenames.add(filename);

            const rowZip = await JSZip.loadAsync(arrayBuffer.slice(0));

            if (docType === 'docx') {
                const wordXmlFiles = Object.keys(rowZip.files).filter(name => 
                    /^word\/(document|header\d+|footer\d+|footnotes|endnotes)\.xml$/i.test(name)
                );
                for (const p of wordXmlFiles) {
                    const origXml = await rowZip.file(p).async('string');
                    const modXml = replacePlaceholdersInXml(origXml, rowMap);
                    rowZip.file(p, modXml);
                }
            } else {
                const slideFiles = Object.keys(rowZip.files).filter(name => /^ppt\/slides\/slide\d+\.xml$/i.test(name));
                for (const slidePath of slideFiles) {
                    const origXml = await rowZip.file(slidePath).async('string');
                    const modXml = replacePlaceholdersInXml(origXml, rowMap);
                    rowZip.file(slidePath, modXml);
                }
            }

            const fileBlob = await rowZip.generateAsync({
                type: 'uint8array',
                compression: 'DEFLATE',
                compressionOptions: { level: 6 }
            });

            masterZip.file(filename, fileBlob);

            if (onProgress) {
                onProgress(i + 1, totalRows, filename);
            }
        }

        const zipBlob = await masterZip.generateAsync({
            type: 'blob',
            mimeType: 'application/zip',
            compression: 'DEFLATE',
            compressionOptions: { level: 5 }
        });

        return {
            blob: zipBlob,
            filename: `${docType}_merged_${totalRows}_files.zip`
        };
    }

    // =========================================================================
    // SINGLE MERGED DOCUMENT - WORD (.docx)
    // =========================================================================
    async function generateMergedDocx(docxArrayBuffer, datasetRows, columnMapping, onProgress) {
        const totalRows = datasetRows.length;
        const zip = await JSZip.loadAsync(docxArrayBuffer.slice(0));

        const parser = new DOMParser();
        const serializer = new XMLSerializer();

        const docXmlStr = await zip.file('word/document.xml').async('string');
        const docXml = parser.parseFromString(docXmlStr, 'text/xml');
        const body = docXml.getElementsByTagNameNS('*', 'body')[0];

        // Find sectPr (section properties at the end of body)
        const sectPrElements = body.getElementsByTagNameNS('*', 'sectPr');
        const lastSectPr = sectPrElements.length > 0 ? sectPrElements[sectPrElements.length - 1] : null;

        // Extract original body children (excluding the last sectPr)
        const originalBodyNodes = [];
        for (let i = 0; i < body.childNodes.length; i++) {
            const node = body.childNodes[i];
            if (node !== lastSectPr) {
                originalBodyNodes.push(node);
            }
        }

        // Row 0: Replace in original document
        const firstRowMap = buildRowMapping(datasetRows[0], columnMapping);
        const replacedFirstDocXml = replacePlaceholdersInXml(docXmlStr, firstRowMap);
        const firstDocParsed = parser.parseFromString(replacedFirstDocXml, 'text/xml');
        const firstBody = firstDocParsed.getElementsByTagNameNS('*', 'body')[0];

        // Reset main doc body with first row content
        body.innerHTML = '';
        const firstLastSectPr = firstBody.getElementsByTagNameNS('*', 'sectPr');
        const finalSectPr = firstLastSectPr.length > 0 ? firstLastSectPr[firstLastSectPr.length - 1].cloneNode(true) : null;

        for (let i = 0; i < firstBody.childNodes.length; i++) {
            const node = firstBody.childNodes[i];
            if (node.nodeName !== 'w:sectPr' && node.localName !== 'sectPr') {
                body.appendChild(docXml.importNode(node, true));
            }
        }

        if (onProgress) onProgress(1, totalRows, 'Dokumen 1 selesai');

        // Rows 1 to N-1: Append page break + duplicated body content
        for (let r = 1; r < totalRows; r++) {
            const rowMap = buildRowMapping(datasetRows[r], columnMapping);

            // Create page break paragraph: <w:p><w:r><w:br w:type="page"/></w:r></w:p>
            const pageBreakP = docXml.createElementNS('http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'w:p');
            const pageBreakR = docXml.createElementNS('http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'w:r');
            const pageBreakBr = docXml.createElementNS('http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'w:br');
            pageBreakBr.setAttributeNS('http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'w:type', 'page');
            pageBreakR.appendChild(pageBreakBr);
            pageBreakP.appendChild(pageBreakR);
            body.appendChild(pageBreakP);

            // Clone and apply placeholders to original template nodes
            const tempDoc = parser.parseFromString(docXmlStr, 'text/xml');
            const replacedTempStr = replacePlaceholdersInXml(serializer.serializeToString(tempDoc), rowMap);
            const replacedTempDoc = parser.parseFromString(replacedTempStr, 'text/xml');
            const tempBody = replacedTempDoc.getElementsByTagNameNS('*', 'body')[0];

            for (let j = 0; j < tempBody.childNodes.length; j++) {
                const child = tempBody.childNodes[j];
                if (child.nodeName !== 'w:sectPr' && child.localName !== 'sectPr') {
                    body.appendChild(docXml.importNode(child, true));
                }
            }

            if (onProgress) onProgress(r + 1, totalRows, `Dokumen ${r + 1} digabungkan`);
        }

        // Re-append final sectPr
        if (finalSectPr) {
            body.appendChild(docXml.importNode(finalSectPr, true));
        }

        // Save updated document.xml
        zip.file('word/document.xml', serializer.serializeToString(docXml));

        const mergedBlob = await zip.generateAsync({
            type: 'blob',
            mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            compression: 'DEFLATE',
            compressionOptions: { level: 6 }
        });

        return {
            blob: mergedBlob,
            filename: `merged_document_${totalRows}_records.docx`
        };
    }

    // =========================================================================
    // SINGLE MERGED PRESENTATION - POWERPOINT (.pptx)
    // =========================================================================
    async function generateMergedPresentation(pptxArrayBuffer, datasetRows, columnMapping, onProgress) {
        const totalRows = datasetRows.length;
        const zip = await JSZip.loadAsync(pptxArrayBuffer.slice(0));

        const originalSlideFiles = Object.keys(zip.files)
            .filter(name => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
            .sort((a, b) => {
                const numA = parseInt(a.match(/\d+/)[0], 10);
                const numB = parseInt(b.match(/\d+/)[0], 10);
                return numA - numB;
            });

        const slidesPerTemplate = originalSlideFiles.length;

        const templateSlidesData = [];
        for (const slidePath of originalSlideFiles) {
            const xml = await zip.file(slidePath).async('string');
            const relsPath = slidePath.replace('ppt/slides/slide', 'ppt/slides/_rels/slide') + '.rels';
            let relsXml = null;
            if (zip.file(relsPath)) {
                relsXml = await zip.file(relsPath).async('string');
            }
            templateSlidesData.push({ path: slidePath, xml, relsPath, relsXml });
        }

        const parser = new DOMParser();
        const serializer = new XMLSerializer();

        const presXmlStr = await zip.file('ppt/presentation.xml').async('string');
        const presDoc = parser.parseFromString(presXmlStr, 'text/xml');

        const presRelsStr = await zip.file('ppt/_rels/presentation.xml.rels').async('string');
        const presRelsDoc = parser.parseFromString(presRelsStr, 'text/xml');

        const contentTypesStr = await zip.file('[Content_Types].xml').async('string');
        const contentTypesDoc = parser.parseFromString(contentTypesStr, 'text/xml');

        const sldIdLst = presDoc.getElementsByTagNameNS('*', 'sldIdLst')[0];
        const relsRoot = presRelsDoc.getElementsByTagNameNS('*', 'Relationships')[0];
        const typesRoot = contentTypesDoc.getElementsByTagNameNS('*', 'Types')[0];

        let nextSlideNum = slidesPerTemplate + 1;
        let nextRIdNum = 100;

        const existingRels = presRelsDoc.getElementsByTagNameNS('*', 'Relationship');
        for (let r = 0; r < existingRels.length; r++) {
            const idAttr = existingRels[r].getAttribute('Id') || '';
            const match = idAttr.match(/rId(\d+)/i);
            if (match) {
                const num = parseInt(match[1], 10);
                if (num >= nextRIdNum) nextRIdNum = num + 1;
            }
        }

        // Row 0
        const firstRowMap = buildRowMapping(datasetRows[0], columnMapping);
        for (let s = 0; s < slidesPerTemplate; s++) {
            const origPath = templateSlidesData[s].path;
            const modifiedXml = replacePlaceholdersInXml(templateSlidesData[s].xml, firstRowMap);
            zip.file(origPath, modifiedXml);
        }
        if (onProgress) onProgress(1, totalRows, 'Slide 1 applied');

        // Rows 1 to N-1
        for (let i = 1; i < totalRows; i++) {
            const rowMap = buildRowMapping(datasetRows[i], columnMapping);

            for (let s = 0; s < slidesPerTemplate; s++) {
                const currentSlideNum = nextSlideNum++;
                const newSlidePath = `ppt/slides/slide${currentSlideNum}.xml`;
                const newRelsPath = `ppt/slides/_rels/slide${currentSlideNum}.xml.rels`;
                const newRId = `rId${nextRIdNum++}`;
                const newSlideId = 255 + currentSlideNum;

                const modifiedXml = replacePlaceholdersInXml(templateSlidesData[s].xml, rowMap);
                zip.file(newSlidePath, modifiedXml);

                if (templateSlidesData[s].relsXml) {
                    zip.file(newRelsPath, templateSlidesData[s].relsXml);
                }

                const newSldIdElem = presDoc.createElementNS('http://schemas.openxmlformats.org/presentationml/2006/main', 'p:sldId');
                newSldIdElem.setAttribute('id', String(newSlideId));
                newSldIdElem.setAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'r:id', newRId);
                sldIdLst.appendChild(newSldIdElem);

                const newRelElem = presRelsDoc.createElementNS('http://schemas.openxmlformats.org/package/2006/relationships', 'Relationship');
                newRelElem.setAttribute('Id', newRId);
                newRelElem.setAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide');
                newRelElem.setAttribute('Target', `slides/slide${currentSlideNum}.xml`);
                relsRoot.appendChild(newRelElem);

                const newOverrideElem = contentTypesDoc.createElementNS('http://schemas.openxmlformats.org/package/2006/content-types', 'Override');
                newOverrideElem.setAttribute('PartName', `/ppt/slides/slide${currentSlideNum}.xml`);
                newOverrideElem.setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml');
                typesRoot.appendChild(newOverrideElem);
            }

            if (onProgress) {
                onProgress(i + 1, totalRows, `Merged slide ${i + 1}`);
            }
        }

        zip.file('ppt/presentation.xml', serializer.serializeToString(presDoc));
        zip.file('ppt/_rels/presentation.xml.rels', serializer.serializeToString(presRelsDoc));
        zip.file('[Content_Types].xml', serializer.serializeToString(contentTypesDoc));

        const mergedBlob = await zip.generateAsync({
            type: 'blob',
            mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
            compression: 'DEFLATE',
            compressionOptions: { level: 6 }
        });

        return {
            blob: mergedBlob,
            filename: `merged_presentation_${totalRows}_slides.pptx`
        };
    }

    // Export Unified API
    window.DocMerger = {
        detectDocType,
        scanPlaceholders,
        replacePlaceholdersInXml,
        buildRowMapping,
        generateFilename,
        generateIndividualZip,
        generateMergedDocx,
        generateMergedPresentation
    };

    // Backward compatibility alias
    window.PPTMerger = window.DocMerger;

})(window);
