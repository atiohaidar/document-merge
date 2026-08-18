/**
 * Pure Frontend PPT Merge Engine
 * Handles high-fidelity XML placeholder replacement and PPTX batch generation in the browser.
 * Works 100% client-side without any server dependencies.
 */

(function (window) {
    'use strict';

    // Regex to match placeholders: <<TAG>> or {{TAG}}
    const PLACEHOLDER_REGEX = /<<([^<>]+)>>|\{\{([^{}]+)\}\}/g;

    function escapeRegExp(string) {
        return string.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }

    function sanitizeFilename(filename) {
        if (!filename) return 'document.pptx';
        // Remove characters not allowed in filenames
        let cleaned = filename.replace(/[<>:"/\\|?*\x00-\x1f]/g, '_').trim().replace(/\.+$/, '');
        return cleaned || 'document.pptx';
    }

    /**
     * Scans a PPTX file (ArrayBuffer) and returns a list of unique placeholder tag names.
     */
    async function scanPlaceholders(pptxArrayBuffer) {
        if (typeof JSZip === 'undefined') {
            throw new Error('JSZip library is not loaded');
        }

        const zip = await JSZip.loadAsync(pptxArrayBuffer);
        const tags = new Set();

        // Scan all slide XML files
        const slideFiles = Object.keys(zip.files).filter(name => /^ppt\/slides\/slide\d+\.xml$/i.test(name));

        const parser = new DOMParser();

        for (const slidePath of slideFiles) {
            const slideXml = await zip.file(slidePath).async('string');
            const xmlDoc = parser.parseFromString(slideXml, 'text/xml');

            // Find all paragraphs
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

            // Also check raw string as fallback
            let rawMatch;
            while ((rawMatch = PLACEHOLDER_REGEX.exec(slideXml)) !== null) {
                const tag = (rawMatch[1] || rawMatch[2] || '').trim();
                if (tag) tags.add(tag);
            }
        }

        return Array.from(tags).sort();
    }

    /**
     * Replaces placeholders within a slide XML string while preserving formatting.
     */
    function replacePlaceholdersInSlideXml(slideXml, rowMapping) {
        const parser = new DOMParser();
        const xmlDoc = parser.parseFromString(slideXml, 'text/xml');

        const parseError = xmlDoc.querySelector('parsererror');
        if (parseError) {
            console.warn('DOMParser error, using regex fallback:', parseError.textContent);
            let replaced = slideXml;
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

            // Extract concatenated text from all runs in this paragraph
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

            // Perform placeholder replacement on the full paragraph text
            let replacedText = fullText;
            for (const tag in rowMapping) {
                const val = rowMapping[tag] !== undefined && rowMapping[tag] !== null ? String(rowMapping[tag]) : '';
                const regex1 = new RegExp(`<<\\s*${escapeRegExp(tag)}\\s*>>`, 'g');
                const regex2 = new RegExp(`\\{\\{\\s*${escapeRegExp(tag)}\\s*\\}\\}`, 'g');
                replacedText = replacedText.replace(regex1, val).replace(regex2, val);
            }

            // Place replacedText into the first text run, and clear remaining runs
            let firstSet = false;
            for (let j = 0; j < tElements.length; j++) {
                if (!firstSet) {
                    tElements[j].textContent = replacedText;
                    firstSet = true;
                } else {
                    tElements[j].textContent = '';
                }
            }
        }

        const serializer = new XMLSerializer();
        return serializer.serializeToString(xmlDoc);
    }

    /**
     * Builds a dictionary mapping tag names to formatted cell values for a given row object.
     */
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

    /**
     * Generates a custom filename for a row based on user pattern.
     */
    function generateFilename(pattern, rowMapping, rowIndex) {
        if (!pattern || !pattern.trim()) {
            pattern = 'Document_<<NO>>_<<NAMA>>.pptx';
        }

        let name = pattern;
        for (const tag in rowMapping) {
            const val = rowMapping[tag] || '';
            const regex1 = new RegExp(`<<\\s*${escapeRegExp(tag)}\\s*>>`, 'g');
            const regex2 = new RegExp(`\\{\\{\\s*${escapeRegExp(tag)}\\s*\\}\\}`, 'g');
            name = name.replace(regex1, val).replace(regex2, val);
        }

        // Replace any lingering placeholders with row index
        name = name.replace(/<<[^<>]+>>|\{\{[^{}]+\}\}/g, String(rowIndex + 1));

        if (!name.toLowerCase().endsWith('.pptx')) {
            name += '.pptx';
        }

        return sanitizeFilename(name);
    }

    /**
     * Generates individual PPTX files bundled into a ZIP archive.
     */
    async function generateIndividualZip(pptxArrayBuffer, datasetRows, columnMapping, filenamePattern, onProgress) {
        const masterZip = new JSZip();
        const totalRows = datasetRows.length;
        const usedFilenames = new Set();

        for (let i = 0; i < totalRows; i++) {
            const row = datasetRows[i];
            const rowMap = buildRowMapping(row, columnMapping);
            let filename = generateFilename(filenamePattern, rowMap, i);

            // Avoid duplicate filenames in zip
            if (usedFilenames.has(filename)) {
                let counter = 1;
                const baseName = filename.replace(/\.pptx$/i, '');
                while (usedFilenames.has(`${baseName}_${counter}.pptx`)) {
                    counter++;
                }
                filename = `${baseName}_${counter}.pptx`;
            }
            usedFilenames.add(filename);

            // Load a fresh copy of the presentation zip
            const rowZip = await JSZip.loadAsync(pptxArrayBuffer.slice(0));

            // Replace in all slide files
            const slideFiles = Object.keys(rowZip.files).filter(name => /^ppt\/slides\/slide\d+\.xml$/i.test(name));
            for (const slidePath of slideFiles) {
                const originalXml = await rowZip.file(slidePath).async('string');
                const modifiedXml = replacePlaceholdersInSlideXml(originalXml, rowMap);
                rowZip.file(slidePath, modifiedXml);
            }

            // Generate row pptx blob/buffer
            const rowPptxBlob = await rowZip.generateAsync({
                type: 'uint8array',
                compression: 'DEFLATE',
                compressionOptions: { level: 6 }
            });

            masterZip.file(filename, rowPptxBlob);

            if (onProgress) {
                onProgress(i + 1, totalRows, filename);
            }
        }

        // Generate master ZIP
        const zipBlob = await masterZip.generateAsync({
            type: 'blob',
            mimeType: 'application/zip',
            compression: 'DEFLATE',
            compressionOptions: { level: 5 }
        });

        return {
            blob: zipBlob,
            filename: `ppt_merged_${totalRows}_files.zip`
        };
    }

    /**
     * Generates a single merged presentation deck with duplicated slides for each row.
     */
    async function generateMergedPresentation(pptxArrayBuffer, datasetRows, columnMapping, onProgress) {
        const totalRows = datasetRows.length;
        const zip = await JSZip.loadAsync(pptxArrayBuffer.slice(0));

        // Detect all slide files in original template
        const originalSlideFiles = Object.keys(zip.files)
            .filter(name => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
            .sort((a, b) => {
                const numA = parseInt(a.match(/\d+/)[0], 10);
                const numB = parseInt(b.match(/\d+/)[0], 10);
                return numA - numB;
            });

        const slidesPerTemplate = originalSlideFiles.length;

        // Cache original slide XMLs and their rels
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

        // Parse presentation.xml, presentation.xml.rels, and [Content_Types].xml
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

        // Find existing max rId
        const existingRels = presRelsDoc.getElementsByTagNameNS('*', 'Relationship');
        for (let r = 0; r < existingRels.length; r++) {
            const idAttr = existingRels[r].getAttribute('Id') || '';
            const match = idAttr.match(/rId(\d+)/i);
            if (match) {
                const num = parseInt(match[1], 10);
                if (num >= nextRIdNum) nextRIdNum = num + 1;
            }
        }

        // Row 0: Apply to original slides
        const firstRowMap = buildRowMapping(datasetRows[0], columnMapping);
        for (let s = 0; s < slidesPerTemplate; s++) {
            const origPath = templateSlidesData[s].path;
            const modifiedXml = replacePlaceholdersInSlideXml(templateSlidesData[s].xml, firstRowMap);
            zip.file(origPath, modifiedXml);
        }
        if (onProgress) onProgress(1, totalRows, 'Slide 1 applied');

        // Rows 1 to N-1: Duplicate slides and update relationships
        for (let i = 1; i < totalRows; i++) {
            const rowMap = buildRowMapping(datasetRows[i], columnMapping);

            for (let s = 0; s < slidesPerTemplate; s++) {
                const currentSlideNum = nextSlideNum++;
                const newSlidePath = `ppt/slides/slide${currentSlideNum}.xml`;
                const newRelsPath = `ppt/slides/_rels/slide${currentSlideNum}.xml.rels`;
                const newRId = `rId${nextRIdNum++}`;
                const newSlideId = 255 + currentSlideNum;

                // 1. Modify and add new slide XML
                const modifiedXml = replacePlaceholdersInSlideXml(templateSlidesData[s].xml, rowMap);
                zip.file(newSlidePath, modifiedXml);

                // 2. Add slide rels if exists in template
                if (templateSlidesData[s].relsXml) {
                    zip.file(newRelsPath, templateSlidesData[s].relsXml);
                }

                // 3. Add to presentation.xml <p:sldIdLst>
                const newSldIdElem = presDoc.createElementNS('http://schemas.openxmlformats.org/presentationml/2006/main', 'p:sldId');
                newSldIdElem.setAttribute('id', String(newSlideId));
                newSldIdElem.setAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'r:id', newRId);
                sldIdLst.appendChild(newSldIdElem);

                // 4. Add to presentation.xml.rels
                const newRelElem = presRelsDoc.createElementNS('http://schemas.openxmlformats.org/package/2006/relationships', 'Relationship');
                newRelElem.setAttribute('Id', newRId);
                newRelElem.setAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide');
                newRelElem.setAttribute('Target', `slides/slide${currentSlideNum}.xml`);
                relsRoot.appendChild(newRelElem);

                // 5. Add to [Content_Types].xml
                const newOverrideElem = contentTypesDoc.createElementNS('http://schemas.openxmlformats.org/package/2006/content-types', 'Override');
                newOverrideElem.setAttribute('PartName', `/ppt/slides/slide${currentSlideNum}.xml`);
                newOverrideElem.setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml');
                typesRoot.appendChild(newOverrideElem);
            }

            if (onProgress) {
                onProgress(i + 1, totalRows, `Merged slide ${i + 1}`);
            }
        }

        // Save updated manifests
        zip.file('ppt/presentation.xml', serializer.serializeToString(presDoc));
        zip.file('ppt/_rels/presentation.xml.rels', serializer.serializeToString(presRelsDoc));
        zip.file('[Content_Types].xml', serializer.serializeToString(contentTypesDoc));

        // Generate merged PPTX blob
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

    // Export public API
    window.PPTMerger = {
        scanPlaceholders,
        replacePlaceholdersInSlideXml,
        buildRowMapping,
        generateFilename,
        generateIndividualZip,
        generateMergedPresentation
    };

})(window);
