// CUP Editorial Validator (R1–R25, CL1–CL8)
// Version: 1.6.5.27 (externalised, waits for DOMContentLoaded)

(function() {
    document.addEventListener('DOMContentLoaded', () => {
        // ---------- Helper functions ----------
        const normalize = (s) => (s || '').replace(/\s+/g, '').replace(/\//g, '').toLowerCase();
        
        const STYLE_DEFINITIONS = [
            "07-Frontmatter section marker","07-Endmatter section marker","00-Book title","00-Book subtitle","00-Book edition","00-Book blurb",
            "00-Elements title","00-Elements subtitle","00-Book author bio","00-Book author name","00-Book author affiliation","00-TOC Prelims/Endmatter",
            "00-TOC Part title","00-TOC Chapter title","00-TOC Contributor name","02-Signature","00-TOC A head","00-TOC B head","00-TOC C head","00-TOC D head",
            "01-Heading prelims endmatter","03-Label","01-Part no/title","01-Part subtitle","01-Chapter no/title","01-Chapter subtitle","01-Heading-non hierarchical",
            "01-A+ head","01-A head","01-B head","01-C head","01-D head","01-E head","01-F head","01-A head 0","01-B head 0","01-C head 0","01-D head 0","01-E head 0","01-F head 0",
            "02-Para indent","02-Para no-indent","02-Chapter author","02-Note","02-Break","02-Extract","02-Extract indent","02-Extract within extract","02-Extract begin","02-Extract end",
            "02-Extract trans","05-Law extract begin","05-Law extract end","02-Source","02-Source in text","02-Margin text","02-Margin definition","02-List Unnumbered","02-List Numbered",
            "02-List Bulleted","02-List sublist1","02-List sublist2","02-List sublist3","02-List Multicolumn","02-List Definition","03-Link internal","03-Link URL","03-Dedication","Strong",
            "edited by","Footnote Reference","Comment Reference","03-Epigraph begin","03-Epigraph end","03-Epigraph","03-Code","03-Code string","03-Speaker","03-Dialogue","03-Linguistics example",
            "03-Dialogue begin","03-Dialogue end","03-Poetry begin","03-Poetry end","03-Poetry trans begin","03-Poetry trans end","03-Poetry line","03-Poetry trans","03-Play begin","03-Play end",
            "03-Stage direction","03-Stage dir inline","03-Exercise begin","03-Exercise end","03-Question","03-Sub question","03-Answer","03-Statement","03-Chemistry","03-Keyword section begin",
            "03-Keyword section end","03-Abstract section begin","03-Abstract section end","05-Book part TOC begin","05-Book part TOC end","05-Dictionary begin","05-Dictionary end","05-Digital only begin",
            "05-Digital only end","05-Document begin","05-Document end","05-Document group begin","05-Document group end","05-Document trans begin","05-Document trans end","05-Media Audio begin","05-Media Audio end",
            "05-Media Video begin","05-Media Video end","07-Message para","04-Caption","04-Table number","04-Table title","04-Figure/table note","04-Figure begin","04-Figure end","04-Figure group begin",
            "04-Figure group end","04-Box begin","04-Box end","04-Box title","06-Reference","06-Author surname","06-Author first name","06-Author organisation","06-Date","06-Chapter title","06-Book title",
            "06-Article title","06-Journal title","06-Publisher","06-Publisher location","06-Volume no","06-Issue no","06-Page extent","06-Vol editor surname","06-Vol editor first name","Default Paragraph Font","Normal"
        ];
        const ALLOWED_STYLES = new Set(STYLE_DEFINITIONS.map(s=>normalize(s)));
        const XML_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
        const HEADING_STYLES = new Set([normalize('01-A+ head'), normalize('01-A head'), normalize('01-B head'), normalize('01-C head'), normalize('01-D head'), normalize('01-E head'), normalize('01-F head')]);
        const TABLE_TITLE_STYLES = new Set([normalize('04-Table title'), normalize('04-Caption')]);
        const INTERNAL_LINK_STYLE = normalize('03-Link internal');
        const URL_LINK_STYLE = normalize('03-Link URL');
        const REFERENCE_STYLE = normalize('06-Reference');
        const FRONTMATTER_ALLOWED = ['table-of-contents','title-page','half-title-page','imprint-page','copyright-page','acknowledgements','introduction','abstract-page'];
        const ENDMATTER_ALLOWED = ['series-list','contributors','bibliography','references','glossary','appendix','index'];
        const IGNORE_CONTAINER_BASE = new Set([normalize('07-Frontmatter section marker'), normalize('01-Heading prelims endmatter'), normalize('07-Endmatter section marker'), normalize('00-TOC Prelims/Endmatter')]);
        const MONTH_NAMES = /(January|February|March|April|May|June|July|August|September|October|November|December)/i;
        const TABLE_FIGURE_STYLES = new Set([normalize('04-Table number'), normalize('04-Table title'), normalize('04-Caption'), normalize('04-Figure/table note')]);
        const CITATION_STOP_WORDS = new Set(['thus','hence','therefore','however','moreover','furthermore','nevertheless','consequently','accordingly','indeed','additionally','alternatively','meanwhile','subsequently','nonetheless','regardless','incidentally','according','following','preceding','previous','next','first','second','third','finally','last','also','besides','still','yet','though','although','despite','since','because','given','provided','while','when','after','before','whereas','unless','until','once','notably','importantly','interestingly','remarkably','surprisingly']);
        const NAV_PHRASE_PATTERNS = [/\bprevious section\b(?!s)/i, /\bnext section\b(?!s)/i, /\bprevious subsection\b(?!s)/i, /\bnext subsection\b(?!s)/i, /\bfinal section\b(?!s)/i, /\blast section\b(?!s)/i, /\bpreceding section\b(?!s)/i, /\bfollowing section\b(?!s)/i, /\bopening section\b(?!s)/i];
        const CHAR_STYLE_PERIOD_OK = new Set([normalize('06-Author first name'), normalize('06-Vol editor first name')]);

        function extractYearFromText(t) { const m = t.match(/\b(1[89]\d{2}|20\d{2})[a-z]?\b/); if (m) { const f = m[0]; const y = f.match(/\d{4}/)[0]; return { year: y, suffix: f.replace(y, ''), full: f }; } return null; }
        function getSurroundingText(t, p, w=150) { if(!t) return ''; const i = t.indexOf(p); if (i === -1) return t.substring(0, Math.min(w, t.length)); const s = Math.max(0, i - w); return t.substring(s, Math.min(t.length, i + p.length + w)); }
        function isDateLike(t, y) { const i = t.indexOf(y); if (i === -1) return false; const w = t.substring(Math.max(0, i - 30), i); return MONTH_NAMES.test(w); }

        // ---------- DOCX Parser ----------
        class DOCXParser {
            constructor(fileName) { this.fileName = fileName; this.paragraphs = []; this.referenceObjects = []; this.allBookmarks = new Map(); this.allHyperlinks = []; this.usedStyles = new Set(); }
            async parse(file) {
                const zip = await JSZip.loadAsync(file);
                const mainXml = await zip.file('word/document.xml')?.async('string');
                if (!mainXml) throw new Error(`document.xml missing in ${this.fileName}`);
                const mainDoc = new DOMParser().parseFromString(mainXml, 'text/xml');
                this._parsePart(mainDoc, false);
                const footnotes = await zip.file('word/footnotes.xml')?.async('string');
                if (footnotes) this._parsePart(new DOMParser().parseFromString(footnotes, 'text/xml'), true);
                const endnotes = await zip.file('word/endnotes.xml')?.async('string');
                if (endnotes) this._parsePart(new DOMParser().parseFromString(endnotes, 'text/xml'), true);
                this._buildReferences();
                return this;
            }
            _parsePart(xmlDoc, isFootnote) {
                const paras = xmlDoc.getElementsByTagNameNS(XML_NS, 'p');
                const bmStarts = xmlDoc.getElementsByTagNameNS(XML_NS, 'bookmarkStart');
                for (const bm of bmStarts) {
                    const name = bm.getAttributeNS(XML_NS, 'name') || '';
                    this.allBookmarks.set(name, { id: bm.getAttributeNS(XML_NS, 'id') || '', paraIndex: -1, name, sourceFile: this.fileName });
                }
                const baseIdx = this.paragraphs.length;
                for (let i = 0; i < paras.length; i++) {
                    const pData = this._parsePara(paras[i], baseIdx + i);
                    pData.sourceFile = this.fileName;
                    this.paragraphs.push(pData);
                    this.usedStyles.add(pData.paraStyle);
                    const bms = paras[i].getElementsByTagNameNS(XML_NS, 'bookmarkStart');
                    for (const bm of bms) {
                        const nm = bm.getAttributeNS(XML_NS, 'name') || '';
                        if (this.allBookmarks.has(nm)) this.allBookmarks.get(nm).paraIndex = baseIdx + i;
                    }
                    for (const hl of pData.hyperlinks) this.allHyperlinks.push({ ...hl, paraIndex: baseIdx + i, surroundingText: this._getSurroundingText(pData.rawText, hl.text, 200), sourceFile: this.fileName });
                }
            }
            _getSurroundingText(t, p, w=150) { return getSurroundingText(t,p,w); }
            _parsePara(paraEl, idx) {
                const styleName = this._getParaStyle(paraEl);
                const data = { paraEl, index: idx, paraStyle: styleName, paraStyleNorm: normalize(styleName), rawText: '', runs: [], hyperlinks: [], bookmarkNames: [], sourceFile: this.fileName };
                this._extractChildren(paraEl, data);
                data.rawText = data.runs.map(r=>r.text).join('');
                const bms = paraEl.getElementsByTagNameNS(XML_NS, 'bookmarkStart');
                for (const bm of bms) data.bookmarkNames.push(bm.getAttributeNS(XML_NS, 'name') || '');
                return data;
            }
            _getParaStyle(e) { const s = e.getElementsByTagNameNS(XML_NS, 'pStyle'); return s.length ? (s[0].getAttributeNS(XML_NS, 'val') || '') : ''; }
            _getRunStyle(e) { const s = e.getElementsByTagNameNS(XML_NS, 'rStyle'); return s.length ? (s[0].getAttributeNS(XML_NS, 'val') || '') : ''; }
            _extractChildren(parent, data) {
                for (const child of parent.childNodes) {
                    if (child.nodeType !== 1) continue;
                    const tag = child.localName || child.nodeName.split(':').pop();
                    if (tag === 'del') continue;
                    if (tag === 'ins' || tag === 'smartTag' || tag === 'sdt') { this._extractChildren(child, data); continue; }
                    if (tag === 'r') {
                        const runStyle = this._getRunStyle(child);
                        const isSuperscript = child.querySelector('w\\:vertAlign[val="superscript"], vertAlign[val="superscript"]') !== null;
                        data.runs.push({ text: this._extractTextFromRun(child), charStyle: runStyle, charStyleNorm: normalize(runStyle), isHyperlink: false, isSuperscript, hasBorder: false });
                    } else if (tag === 'hyperlink') {
                        const anchor = child.getAttributeNS(XML_NS, 'anchor') || '';
                        const subRuns = []; this._extractHyperlinkRuns(child, subRuns);
                        const hlText = subRuns.map(r=>r.text).join('');
                        for (const r of subRuns) { r.isHyperlink = true; r.hyperlinkAnchor = anchor; data.runs.push(r); }
                        if (anchor && hlText.trim()) data.hyperlinks.push({ anchor, text: hlText.trim(), tooltip: child.getAttributeNS(XML_NS, 'tooltip') || '' });
                    } else this._extractChildren(child, data);
                }
            }
            _extractTextFromRun(e) { const t = e.getElementsByTagNameNS(XML_NS, 't'); let r=''; for (const n of t) r += (n.textContent||''); return r; }
            _extractHyperlinkRuns(parent, out) {
                for (const child of parent.childNodes) {
                    if (child.nodeType !== 1) continue;
                    const tag = child.localName || child.nodeName.split(':').pop();
                    if (tag === 'del') continue;
                    if (tag === 'r') out.push({ text: this._extractTextFromRun(child), charStyle: this._getRunStyle(child), charStyleNorm: normalize(this._getRunStyle(child)), isHyperlink: true });
                    else this._extractHyperlinkRuns(child, out);
                }
            }
            _buildReferences() {
                this.referenceObjects = [];
                for (const p of this.paragraphs) {
                    if (p.paraStyleNorm !== REFERENCE_STYLE) continue;
                    const obj = this._createRefObj(p);
                    this.referenceObjects.push(obj);
                }
                for (const [name, data] of this.allBookmarks) {
                    if (/^ref_[A-Z]\d{2,3}_\d+$/.test(name) && !this.referenceObjects.some(r=>r.bookmark===name) && data.paraIndex>=0) {
                        const p = this.paragraphs[data.paraIndex];
                        const obj = this._createRefObj(p);
                        obj.bookmark = name;
                        this.referenceObjects.push(obj);
                    }
                }
            }
            _createRefObj(p) {
                const obj = { raw: p.rawText?.trim() || '', bookmark: null, authors: [], year: null, title: '', source: '', components: [], type: 'other', paraIndex: p.index, sourceFile: p.sourceFile };
                for (const bn of p.bookmarkNames) if (/^ref_[A-Z]\d{2,3}_\d+$/.test(bn)) obj.bookmark = bn;
                let yearMatch = extractYearFromText(p.rawText);
                if (yearMatch) obj.year = yearMatch;
                const surnameMatches = p.rawText.match(/\b([A-Z][a-z]+)\s+([A-Z][a-z]+)\b/g);
                if (surnameMatches) obj.authors = surnameMatches.map(s=> ({ surname: s.split(' ')[1], firstname: s.split(' ')[0] }));
                return obj;
            }
        }

        // ---------- Validation Engine ----------
        class ValidationEngine {
            constructor(chaptersData, referenceFileObj = null) {
                this.referenceFile = referenceFileObj;
                this.chapters = chaptersData;
                if (referenceFileObj) {
                    let globalParas = [], globalRefs = [], globalBookmarks = new Map(), globalHyperlinks = [];
                    let offset = 0;
                    const allSources = [...chaptersData, referenceFileObj];
                    for (const src of allSources) {
                        for (const p of src.paragraphs) { p.globalIdx = offset + p.index; p.sourceFile = src.fileName; globalParas.push(p); }
                        for (const ref of src.referenceObjects) { ref.globalParaIdx = (ref.paraIndex>=0 ? offset+ref.paraIndex : -1); ref.sourceFile = src.fileName; globalRefs.push(ref); }
                        for (const [k,v] of src.allBookmarks.entries()) { if (!globalBookmarks.has(k)) globalBookmarks.set(k, {...v, globalParaIdx: (v.paraIndex>=0? offset+v.paraIndex : -1)}); }
                        for (const hl of src.allHyperlinks) { hl.globalParaIdx = offset + hl.paraIndex; globalHyperlinks.push(hl); }
                        offset += src.paragraphs.length;
                    }
                    this.paragraphs = globalParas; this.refs = globalRefs; this.bookmarks = globalBookmarks; this.hyperlinks = globalHyperlinks;
                    this.mode = 'merged';
                } else {
                    let allParas = [];
                    for (const chap of chaptersData) {
                        for (const p of chap.paragraphs) { p.globalIdx = allParas.length; p.sourceFile = chap.fileName; allParas.push(p); }
                    }
                    this.paragraphs = allParas;
                    this.bookmarks = new Map();
                    for (const chap of chaptersData) for (const [k,v] of chap.allBookmarks) this.bookmarks.set(k, v);
                    this.hyperlinks = [];
                    for (const chap of chaptersData) for (const hl of chap.allHyperlinks) this.hyperlinks.push({...hl, globalParaIdx: hl.paraIndex, sourceFile: chap.fileName});
                    this.perChapter = chaptersData;
                    this.mode = 'isolated';
                }
                this.errors = {};
                const allRuleKeys = ['R1','R2','R3','R4','R5','R6','R7','R8','R10','R11','R12','R14','R15','R16','R17','R18','R19','R20','R21','R22','R23','R24','R25','CL1','CL2','CL3','CL4','CL5','CL6','CL7','CL8'];
                allRuleKeys.forEach(k=>this.errors[k]=[]);
            }
            _add(rule, idx, msg, hl, ctx, extra={}) {
                const para = (idx>=0 && idx<this.paragraphs.length) ? this.paragraphs[idx] : null;
                const src = para ? para.sourceFile : (extra.sourceFile || 'unknown');
                this.errors[rule].push({ ruleKey: rule, paraIndex: idx, message: msg, highlightText: hl||'', contextText: ctx||'', extra: { ...extra, sourceFile: src }, fullMatchText: extra.fullMatchText || '' });
            }
            runAll() {
                this.r1(); this.r2(); this.r3(); this.r4(); this.r5(); this.r6(); this.r7(); this.r8(); this.r10();
                this.r11(); this.r12(); this.r14(); this.r15(); this.r16(); this.r17(); this.r18(); this.r19(); this.r20();
                this.r21(); this.r22(); this.r23(); this.r24(); this.r25();
                if (this.mode === 'merged') {
                    this.cl1_merged(); this.cl2_merged(); this.cl3(); this.cl4_merged(); this.cl5(); this.cl6_merged(); this.cl7();
                } else {
                    this.cl1_isolated(); this.cl2_isolated(); this.cl3(); this.cl4_isolated(); this.cl5(); this.cl6_isolated(); this.cl7();
                    this.cl8();
                }
                return this.errors;
            }
            // R1: URL punctuation
            r1() { for (const p of this.paragraphs) if (p && p.paraStyleNorm === URL_LINK_STYLE && p.rawText && /[.,]$/.test(p.rawText.trim())) this._add('R1',p.globalIdx,`URL ends with prohibited punctuation`, p.rawText.slice(-1), p.rawText); }
            // R2+R14: container stack
            r2() { this._stackCheck(false); }
            r14() { this._stackCheck(true); }
            _stackCheck(strict) {
                const stack = [];
                for (const p of this.paragraphs) {
                    if (!p || !p.paraStyle) continue;
                    const style = p.paraStyle.trim();
                    const isBegin = style.endsWith(' begin'), isEnd = style.endsWith(' end');
                    if (!isBegin && !isEnd) continue;
                    const baseStyle = style.replace(/\sbegin$/, '').replace(/\send$/, '');
                    if (IGNORE_CONTAINER_BASE.has(normalize(baseStyle))) continue;
                    if (isBegin) stack.push({ base: normalize(baseStyle), idx: p.globalIdx, style: p.paraStyle });
                    else {
                        if (stack.length === 0) { this._add(strict?'R14':'R2', p.globalIdx, `Orphan end container: "${p.paraStyle}"`, p.paraStyle, p.rawText||''); continue; }
                        if (strict) {
                            const top = stack[stack.length-1];
                            if (top.base === normalize(baseStyle)) stack.pop();
                            else { this._add('R14', p.globalIdx, `Misnested container: expected "${top.style}" end but found "${p.paraStyle}"`, p.paraStyle, p.rawText||'');
                                  let found = false;
                                  for (let s=stack.length-1; s>=0; s--) if (stack[s].base === normalize(baseStyle)) { stack.splice(s); found=true; break; }
                                  if (!found && stack.length>0) stack.pop(); }
                        } else {
                            let found = false;
                            for (let s=stack.length-1; s>=0; s--) if (stack[s].base === normalize(baseStyle)) { stack.splice(s); found=true; break; }
                            if (!found) this._add('R2', p.globalIdx, `End without matching begin: "${p.paraStyle}"`, p.paraStyle, p.rawText||'');
                        }
                    }
                }
                for (const item of stack) { const para = this.paragraphs[item.idx]; this._add(strict?'R14':'R2', item.idx, `Unclosed container: "${item.style}"`, item.style, para ? para.rawText : ''); }
            }
            // R3: heading punctuation
            r3() { for (const p of this.paragraphs) if (p && HEADING_STYLES.has(p.paraStyleNorm) && p.rawText && /[.,;:]$/.test(p.rawText.trim())) this._add('R3',p.globalIdx,`Heading ends with prohibited punctuation`, p.rawText.trim().slice(-1), p.rawText); }
            // R4: internal link missing
            r4() { const sectionPatterns = /\b(final|last|preceding|following|opening)\s+section\b|section\s+(\d+(\.\d+)*)|\§\s*(\d+(\.\d+)*)/i;
                for (const p of this.paragraphs) if (p && p.paraStyleNorm===INTERNAL_LINK_STYLE && p.rawText && sectionPatterns.test(p.rawText) && (!p.hyperlinks || p.hyperlinks.length===0)) this._add('R4',p.globalIdx,'Text suggests internal reference but no hyperlink', (p.rawText.match(sectionPatterns)||[])[0]||'section', p.rawText); }
            // R5: hyperlink format
            r5() { const validFmt = /^(sec|ref|tab|fig)_[A-Z]\d+_\d+$/;
                for (const hl of this.hyperlinks) {
                    if (!hl || !hl.anchor) continue;
                    let anchor = hl.anchor; if (anchor.includes('#')) anchor = anchor.split('#').pop();
                    if (/[<>"]/.test(anchor)) this._add('R5', hl.globalParaIdx, `Invalid characters in hyperlink anchor: "${hl.anchor}"`, hl.anchor, hl.surroundingText||'');
                    else if (!validFmt.test(anchor) && !this.bookmarks.has(anchor)) this._add('R5', hl.globalParaIdx, `Invalid or broken anchor: "${hl.anchor}"`, hl.anchor, hl.surroundingText||'');
                }
            }
            // R6: footnote punctuation
            r6() { for (const p of this.paragraphs) if (p && p.runs) {
                const superscripts = p.runs.filter(r => r && r.isSuperscript && r.text && r.text.trim().length > 0);
                const done = new Set();
                for (const r of superscripts) {
                    const cue = r.text.trim(); const idx = p.rawText.indexOf(cue);
                    if (idx === -1 || done.has(idx)) continue; done.add(idx);
                    if (idx + cue.length < p.rawText.length) { const after = p.rawText[idx+cue.length]; if (after==='.'||after===',') this._add('R6',p.globalIdx,`Period/comma AFTER footnote cue "${cue}"`, cue+after, getSurroundingText(p.rawText, cue+after, 80)); }
                    if (idx > 0) { const before = p.rawText[idx-1]; if (before===';'||before===':') this._add('R6',p.globalIdx,`Semicolon/colon BEFORE footnote cue "${cue}"`, before+cue, getSurroundingText(p.rawText, before+cue, 80)); }
                }
            }}
            // R7: navigation phrase (any paragraph)
            r7() { for (const p of this.paragraphs) if (p && p.rawText) {
                const lower = p.rawText.toLowerCase();
                for (const pattern of NAV_PHRASE_PATTERNS) { const match = lower.match(pattern); if (match && (!p.hyperlinks || p.hyperlinks.length===0)) { this._add('R7', p.globalIdx, `Navigation phrase "${match[0]}" without internal link`, match[0], p.rawText); break; } }
            }}
            // R8: year-like reference without link
            r8() { const yp = /\b(20\d{2}|19\d{2}|n\.d\.|nd|forthcoming|in press)\b/i;
                for (const p of this.paragraphs) if (p && p.paraStyleNorm===INTERNAL_LINK_STYLE && p.rawText && yp.test(p.rawText) && (!p.hyperlinks || !p.hyperlinks.some(hl=>/^ref_[A-Z]\d{2,3}_\d+$/.test(hl.anchor)))) this._add('R8',p.globalIdx,`Year-like reference but no ref_ link`, (p.rawText.match(yp)||[])[0], p.rawText); }
            // R10: unknown style
            r10() { for (const p of this.paragraphs) if (p) {
                if (p.paraStyleNorm && !ALLOWED_STYLES.has(p.paraStyleNorm)) this._add('R10',p.globalIdx,`Unknown paragraph style: "${p.paraStyle}"`, p.paraStyle, p.rawText||'');
                if (p.runs) for (const r of p.runs) if (r && r.charStyleNorm && r.charStyleNorm!=='plain' && !ALLOWED_STYLES.has(r.charStyleNorm)) this._add('R10',p.globalIdx,`Unknown char style: "${r.charStyle}"`, r.charStyle, r.text||'');
            }}
            // R11: char style punctuation
            r11() { for (const p of this.paragraphs) if (p && p.runs) {
                const groups = []; let curG = null;
                for (const r of p.runs) {
                    if (!r) continue;
                    const cs = r.charStyleNorm;
                    if (cs && cs.startsWith('06-')) {
                        if (curG && curG.style === cs) curG.text += r.text;
                        else { if (curG) groups.push(curG); curG = { style: cs, styleName: r.charStyle, text: r.text }; }
                    } else { if (curG) { groups.push(curG); curG = null; } }
                } if (curG) groups.push(curG);
                for (const g of groups) {
                    const combined = (g.text || '').trim(); if (!combined) continue;
                    const lastChar = combined.slice(-1);
                    const allowed = CHAR_STYLE_PERIOD_OK.has(g.style);
                    if (g.style === normalize('06-Date') && combined === 'n.d.') continue;
                    if (allowed) { if (/[!,;:?]$/.test(combined)) this._add('R11', p.globalIdx, `Char style "${g.styleName}" ends with "${lastChar}" (only . allowed)`, lastChar, getSurroundingText(p.rawText, combined, 120)); }
                    else { if (/[.,;:]$/.test(combined)) this._add('R11', p.globalIdx, `Char style "${g.styleName}" must NOT end with punctuation ("${lastChar}")`, lastChar, getSurroundingText(p.rawText, combined, 120)); }
                }
            }}
            // R12: reference period
            r12() { const quotes = /[’”'"]$/; let inSeries = false;
                for (const p of this.paragraphs) if (p && p.rawText) {
                    if (p.rawText.toLowerCase().includes('series-page')) inSeries = true;
                    if (p.rawText.toLowerCase().includes('a full series listing is available')) { inSeries = false; continue; }
                    if (p.paraStyleNorm !== REFERENCE_STYLE) continue;
                    const raw = p.rawText.trim();
                    if (!raw) continue;
                    const withoutQuotes = raw.replace(quotes, '');
                    if (!inSeries && withoutQuotes && !withoutQuotes.endsWith('.')) this._add('R12',p.globalIdx,'Reference does not end with a period', raw.slice(-10), raw);
                }
            }
            // R15: citation without hyperlink
            r15() { const patterns = [ { regex: /([\w-]+)\s*\(\s*(\d{4}[a-z]?)\s*\)/i, groups: [1] }, { regex: /\(\s*([\w-]+)\s+(\d{4}[a-z]?)\s*\)/i, groups: [1] }, { regex: /([\w-]+)\s+et\s+al\.?\s*\(\s*(\d{4}[a-z]?)\s*\)/i, groups: [1] } ];
                for (const p of this.paragraphs) if (p && p.rawText && !(p.paraStyleNorm && (p.paraStyleNorm.startsWith('01-') || p.paraStyleNorm.startsWith('04-') || p.paraStyleNorm===REFERENCE_STYLE))) {
                    const text = p.rawText; const yearMatch = text.match(/\(?\b(20\d{2}|19\d{2})[a-z]?\b\)?/);
                    if (!yearMatch) continue; const yearText = yearMatch[0]; const windowText = getSurroundingText(text, yearText, 100);
                    if (isDateLike(windowText, yearText)) continue;
                    let found = false;
                    for (const pat of patterns) { const m = windowText.match(pat.regex); if (m) { let valid = true; for (const g of pat.groups) if (CITATION_STOP_WORDS.has(m[g].toLowerCase())) { valid=false; break; } if (valid) { found=true; break; } } }
                    if (found && (!p.hyperlinks || p.hyperlinks.length===0)) this._add('R15', p.globalIdx, `Citation without hyperlink: "${yearText}"`, yearText, windowText);
                }
            }
            // R16/R17: markers
            r16() { const fm = normalize('07-Frontmatter section marker'); for (const p of this.paragraphs) if (p && p.paraStyleNorm===fm && p.rawText && !FRONTMATTER_ALLOWED.includes(p.rawText.toLowerCase().trim())) this._add('R16',p.globalIdx,`Invalid frontmatter marker text: "${p.rawText.trim()}"`, p.rawText.trim(), p.rawText); }
            r17() { const em = normalize('07-Endmatter section marker'); for (const p of this.paragraphs) if (p && p.paraStyleNorm===em && p.rawText && !ENDMATTER_ALLOWED.includes(p.rawText.toLowerCase().trim())) this._add('R17',p.globalIdx,`Invalid endmatter marker text: "${p.rawText.trim()}"`, p.rawText.trim(), p.rawText); }
            r18() {}
            // R19: straight quotes
            r19() { const q = /[\u0022\u0027]/g; for (const p of this.paragraphs) if (p && p.rawText) { const ms = [...p.rawText.matchAll(q)]; for (const m of ms) this._add('R19', p.globalIdx, `Straight quote "${m[0]}"`, m[0], getSurroundingText(p.rawText, m[0], 60)); } }
            // R20: double spaces
            r20() { const d = /\s{2,}|,,|\.\./g; for (const p of this.paragraphs) if (p && p.rawText) { const ms = [...p.rawText.matchAll(d)]; for (const m of ms) this._add('R20', p.globalIdx, `Double space/comma/period: "${m[0]}"`, m[0], getSurroundingText(p.rawText, m[0], 60)); } }
            // R21: bracket spaces
            r21() { const ps = /\( |\[ |\{ | \) | \] | \} /g; for (const p of this.paragraphs) if (p && p.rawText) { const ms = [...p.rawText.matchAll(ps)]; for (const m of ms) this._add('R21', p.globalIdx, `Space after opening/closing: "${m[0]}"`, m[0], getSurroundingText(p.rawText, m[0], 60)); } }
            r22() {}
            // R23: missing caption
            r23() { for (const p of this.paragraphs) if (p && p.rawText && !TABLE_FIGURE_STYLES.has(p.paraStyleNorm)) { const t = p.rawText.trim(); if (/^Figure\s+\d+/i.test(t) && !t.match(/Figure\s+\d+[\.:]?\s+.+/i)) this._add('R23',p.globalIdx,'Figure likely missing caption',t,t); if (/^Table\s+\d+/i.test(t) && !t.match(/Table\s+\d+[\.:]?\s+.+/i)) this._add('R23',p.globalIdx,'Table likely missing caption',t,t); } }
            // R24: DOI format
            r24() { const doiPat = /10\.\d{4,}\/[^\s]+/g; for (const p of this.paragraphs) if (p && p.rawText) { const ms = [...p.rawText.matchAll(doiPat)]; for (const m of ms) { const doi = m[0]; let err = null; if (/^https?:\/\/doi:10\.\d+/.test(doi)) err = `DOI uses "http[s]://doi:" should be "https://doi.org/"`; else if (/^http:\/\/dx\.doi\.org\//.test(doi)) err = `DOI uses "http://dx.doi.org/" should be "https://doi.org/"`; else if (/[\s\u2013\u2014]/.test(doi)) err = `DOI contains illegal characters`; if (err) this._add('R24', p.globalIdx, err, doi, p.rawText); } } }
            // R25: TOC vs section heading mismatch
            r25() {
                const getTocLevel = (styleNorm) => { if (styleNorm === normalize('00-TOC Prelims/Endmatter')) return 'prelims'; if (styleNorm === normalize('00-TOC Section H1')) return 'h1'; if (styleNorm === normalize('00-TOC Section H2')) return 'h2'; return null; };
                const getHeadingLevel = (styleNorm) => { if (styleNorm === normalize('01-Heading prelims endmatter')) return 'prelims'; if (styleNorm === normalize('01-Section H1')) return 'h1'; if (styleNorm === normalize('01-Section H2')) return 'h2'; return null; };
                const tocByLevel = { prelims: [], h1: [], h2: [] };
                const secByLevel = { prelims: [], h1: [], h2: [] };
                for (const p of this.paragraphs) {
                    const tocLevel = getTocLevel(p.paraStyleNorm);
                    if (tocLevel) { let cleaned = (p.rawText?.trim() || '').replace(/[\s\u00A0.]*\d+[\s\u00A0.]*$/, '').trim().replace(/[.\s]+$/, ''); if (cleaned && cleaned.toLowerCase() !== 'contents') tocByLevel[tocLevel].push({ cleanedText: cleaned }); }
                    const headingLevel = getHeadingLevel(p.paraStyleNorm);
                    if (headingLevel) { const text = p.rawText?.trim() || ''; if (text && text.toLowerCase() !== 'contents') secByLevel[headingLevel].push({ text }); }
                }
                for (const level of ['prelims','h1','h2']) {
                    const tocs = tocByLevel[level], secs = secByLevel[level];
                    const minLen = Math.min(tocs.length, secs.length);
                    for (let i = 0; i < minLen; i++) if (tocs[i].cleanedText.toLowerCase() !== secs[i].text.toLowerCase()) this._add('R25', 0, `TOC entry "${tocs[i].cleanedText}" does not match section heading "${secs[i].text}"`, tocs[i].cleanedText, secs[i].text);
                }
            }
            // Cross-link rules merged
            cl1_merged() { const refSet = new Set(this.refs.map(r=>r.bookmark).filter(Boolean)); for (const hl of this.hyperlinks) if (hl && /^ref_[A-Z]\d{2,3}_\d+$/.test(hl.anchor) && !refSet.has(hl.anchor)) this._add('CL1',hl.globalParaIdx,`Cited reference missing: ${hl.anchor}`, hl.anchor, hl.surroundingText||'', {sourceFile:hl.sourceFile}); }
            cl2_merged() { const cited = new Set(this.hyperlinks.filter(h=>h && /^ref_[A-Z]\d{2,3}_\d+$/.test(h.anchor)).map(h=>h.anchor)); for (const ref of this.refs) if (ref && ref.bookmark && !cited.has(ref.bookmark)) this._add('CL2',ref.globalParaIdx||0,`Uncited reference: ${ref.bookmark}`, ref.bookmark, ref.raw||'', {sourceFile:ref.sourceFile}); }
            cl3() { const valid = /^(ref|sec|tab|fig)_[A-Z]\d+_\d+$/; for (const [name,data] of this.bookmarks) if (/^(ref|sec|tab|fig)_/.test(name) && !valid.test(name)) this._add('CL3', data.globalParaIdx>=0?data.globalParaIdx:0, `Invalid bookmark format: "${name}"`, name, ''); }
            cl4_merged() { for (const hl of this.hyperlinks) if (hl && /^ref_[A-Z]\d{2,3}_\d+$/.test(hl.anchor)) { const ref = this.refs.find(r=>r.bookmark===hl.anchor); if (ref && ref.year && hl.text && !hl.text.includes(ref.year.year)) this._add('CL4', hl.globalParaIdx, `Year mismatch: citation "${hl.text}" vs ref year ${ref.year.year}`, hl.text, hl.surroundingText||'', {sourceFile:hl.sourceFile}); } }
            cl5() { for (const hl of this.hyperlinks) if (hl && hl.tooltip && (/[\u25A0-\u25FF\u2610\u2611\u2612]$/.test(hl.tooltip) || hl.tooltip.endsWith('\\'))) this._add('CL5', hl.globalParaIdx, `Hyperlink tooltip ends with box/backslash`, hl.tooltip, hl.surroundingText||''); }
            cl6_merged() { for (const ref of this.refs) if (ref) { if (!ref.year && !ref.raw.includes('n.d.')) this._add('CL6', ref.globalParaIdx||0, 'Reference missing year', ref.raw.slice(0,50), ref.raw, {sourceFile:ref.sourceFile}); if ((!ref.authors || ref.authors.length===0) && !ref.raw.match(/\(n\.d\.\)/i)) this._add('CL6', ref.globalParaIdx||0, 'Reference missing author', ref.raw.slice(0,50), ref.raw); } }
            cl7() { for (const hl of this.hyperlinks) if (hl && hl.anchor && /^(sec|ref|tab|fig)_[A-Z]\d+_\d+$/.test(hl.anchor)) { const bm = this.bookmarks.get(hl.anchor); if (bm && bm.globalParaIdx>=0) { const targetPara = this.paragraphs[bm.globalParaIdx]; if (targetPara) { const label = this._getTargetLabel(targetPara); const linkText = hl.text.trim(); const numInLink = linkText.match(/\b(\d+(\.\d+)*)\b/); if (numInLink && label && numInLink[1] !== label) this._add('CL7', hl.globalParaIdx, `Link text "${linkText}" mismatch with target label "${label}"`, linkText, hl.surroundingText||''); } } } }
            _getTargetLabel(para) { if (!para || !para.rawText) return ''; const text = para.rawText.trim(); if (HEADING_STYLES.has(para.paraStyleNorm)) { const m = text.match(/^(\d+(\.\d+)*)\b/); return m ? m[1] : ''; } if (para.paraStyleNorm === normalize('04-Table number')) { const m = text.match(/\bTable\s+(\d+(\.\d+)*)/i); return m ? m[1] : ''; } if (para.paraStyleNorm === normalize('04-Caption')) { const m = text.match(/\b(?:Figure|Plate|Map)\s+(\d+(\.\d+)*)/i); return m ? m[1] : ''; } return ''; }
            // Isolated mode versions
            cl1_isolated() { for (const chap of this.perChapter) { const refSet = new Set(chap.referenceObjects.map(r=>r.bookmark).filter(Boolean)); for (const hl of chap.allHyperlinks) if (hl && /^ref_[A-Z]\d{2,3}_\d+$/.test(hl.anchor) && !refSet.has(hl.anchor)) this._add('CL1', hl.paraIndex, `Cited reference missing in same file: ${hl.anchor}`, hl.anchor, hl.surroundingText||'', {sourceFile:chap.fileName}); } }
            cl2_isolated() { for (const chap of this.perChapter) { const cited = new Set(chap.allHyperlinks.filter(h=>h && /^ref_[A-Z]\d{2,3}_\d+$/.test(h.anchor)).map(h=>h.anchor)); for (const ref of chap.referenceObjects) if (ref && ref.bookmark && !cited.has(ref.bookmark)) this._add('CL2', ref.paraIndex||0, `Uncited reference (within same chapter): ${ref.bookmark}`, ref.bookmark, ref.raw||'', {sourceFile:chap.fileName}); } }
            cl4_isolated() { for (const chap of this.perChapter) { for (const hl of chap.allHyperlinks) if (hl && /^ref_[A-Z]\d{2,3}_\d+$/.test(hl.anchor)) { const ref = chap.referenceObjects.find(r=>r.bookmark===hl.anchor); if (ref && ref.year && hl.text && !hl.text.includes(ref.year.year)) this._add('CL4', hl.paraIndex, `Year mismatch in file ${chap.fileName}: "${hl.text}" vs ${ref.year.year}`, hl.text, hl.surroundingText||'', {sourceFile:chap.fileName}); } } }
            cl6_isolated() { for (const chap of this.perChapter) { for (const ref of chap.referenceObjects) if (ref) { if (!ref.year && !ref.raw.includes('n.d.')) this._add('CL6', ref.paraIndex||0, 'Reference missing year', ref.raw.slice(0,50), ref.raw, {sourceFile:chap.fileName}); if ((!ref.authors || ref.authors.length===0) && !ref.raw.match(/\(n\.d\.\)/i)) this._add('CL6', ref.paraIndex||0, 'Reference missing author', ref.raw.slice(0,50), ref.raw); } } }
            cl8() { for (const chap of this.perChapter) { const refsInThis = new Set(chap.referenceObjects.map(r=>r.bookmark).filter(Boolean)); for (const hl of chap.allHyperlinks) if (hl && /^ref_[A-Z]\d{2,3}_\d+$/.test(hl.anchor) && !refsInThis.has(hl.anchor)) { let existsElsewhere = false; for (const other of this.perChapter) if (other !== chap && other.referenceObjects.some(r=>r.bookmark===hl.anchor)) { existsElsewhere = true; break; } if (existsElsewhere) this._add('CL8', hl.paraIndex, `Cross‑chapter citation not allowed (no global reference file): ${hl.anchor}`, hl.anchor, hl.surroundingText||'', {sourceFile:chap.fileName}); } } }
        }

        // ---------- UI Controller ----------
        class MultiFileController {
            constructor() {
                this.files = [];
                this.referenceFileIndex = -1;
                this.initUI();
            }
            initUI() {
                this.dropZone = document.getElementById('dropZone');
                this.fileInput = document.getElementById('fileInput');
                this.filesPanel = document.getElementById('selectedFilesPanel');
                this.filesContainer = document.getElementById('filesListContainer');
                this.validateBtn = document.getElementById('validateAllBtn');
                this.clearBtn = document.getElementById('clearAllFilesBtn');
                this.modeIndicator = document.getElementById('modeIndicator');
                this.statusSpan = document.getElementById('fileStatusBadge');
                this.resultsArea = document.getElementById('resultsArea');
                this.processingDiv = document.getElementById('processingIndicator');
                this.setupEvents();
                this.buildSidebar();
                document.getElementById('themeToggle')?.addEventListener('click',()=>this.toggleTheme());
                document.getElementById('goTopBtn')?.addEventListener('click',()=>window.scrollTo({top:0,behavior:'smooth'}));
                window.addEventListener('scroll',()=>{document.getElementById('goTopBtn')?.classList.toggle('visible',window.scrollY>400);});
            }
            setupEvents() {
                this.dropZone.addEventListener('click',() => this.fileInput.click());
                this.dropZone.addEventListener('dragover',e=>{e.preventDefault();this.dropZone.classList.add('drag-over');});
                this.dropZone.addEventListener('dragleave',()=>this.dropZone.classList.remove('drag-over'));
                this.dropZone.addEventListener('drop',e=>{e.preventDefault();this.dropZone.classList.remove('drag-over'); const items=e.dataTransfer.files; if(items.length) this.addFiles(Array.from(items));});
                this.fileInput.addEventListener('change',e=>{if(e.target.files.length) this.addFiles(Array.from(e.target.files)); e.target.value='';});
                this.validateBtn?.addEventListener('click',()=>this.validateAll());
                this.clearBtn?.addEventListener('click',()=>this.clearAll());
            }
            addFiles(files) {
                for(const f of files) if(f.name.endsWith('.docx') && !this.files.some(sf=>sf.name===f.name)) this.files.push({ file: f, name: f.name, isReference: false });
                this.renderFileList();
                this.updateModeIndicator();
                this.statusSpan.textContent = `${this.files.length} file(s) loaded`;
                this.statusSpan.className = 'file-status-badge status-upload';
            }
            renderFileList() {
                if(this.files.length===0) { this.filesPanel.style.display='none'; return; }
                this.filesPanel.style.display='block';
                this.filesContainer.innerHTML = this.files.map((sf,i)=>`<div class="selected-file-item"><div><i class="bi bi-file-earmark-word"></i> ${sf.name} ${sf.isReference ? '<span class="ref-badge"><i class="bi bi-bookmark-star-fill"></i> Reference file</span>' : ''}</div><div>${!sf.isReference ? `<button class="btn btn-sm btn-outline-primary btn-set-ref" data-idx="${i}">Set as reference</button>` : ''}<button class="btn btn-sm btn-outline-danger ms-1 remove-chapter" data-idx="${i}"><i class="bi bi-x"></i></button></div></div>`).join('');
                document.querySelectorAll('.remove-chapter').forEach(btn=>btn.addEventListener('click',(e)=>{ const idx=parseInt(btn.dataset.idx); this.files.splice(idx,1); if(this.referenceFileIndex>=idx) this.referenceFileIndex--; if(this.referenceFileIndex>=this.files.length) this.referenceFileIndex=-1; this.renderFileList(); this.updateModeIndicator(); }));
                document.querySelectorAll('.btn-set-ref').forEach(btn=>btn.addEventListener('click',(e)=>{ const idx=parseInt(btn.dataset.idx); if(this.referenceFileIndex !== -1) this.files[this.referenceFileIndex].isReference = false; this.files[idx].isReference = true; this.referenceFileIndex = idx; this.renderFileList(); this.updateModeIndicator(); }));
            }
            updateModeIndicator() {
                const hasRef = this.files.some(f=>f.isReference);
                if(hasRef) { this.modeIndicator.innerHTML = 'Mode: <strong>📚 Book‑end (merged)</strong>'; this.modeIndicator.className = 'badge bg-success ms-2'; }
                else { this.modeIndicator.innerHTML = 'Mode: <strong>📖 Isolated chapters</strong> (cross‑chapter citations = error CL8)'; this.modeIndicator.className = 'badge bg-secondary ms-2'; }
            }
            clearAll() { this.files = []; this.referenceFileIndex = -1; this.renderFileList(); this.resultsArea.innerHTML='<div class="empty-state"><i class="bi bi-files"></i><h5>No files selected</h5></div>'; this.statusSpan.textContent='No files loaded'; this.statusSpan.className='file-status-badge status-idle'; this.updateModeIndicator(); }
            async validateAll() {
                if(this.files.length===0) { alert('Add at least one .docx file'); return; }
                this.processingDiv.style.display='block'; this.resultsArea.innerHTML='';
                const referenceFileObj = this.files.find(f=>f.isReference);
                const chapters = this.files.filter(f=>!f.isReference);
                if(referenceFileObj && chapters.length===0) { alert('Reference file requires at least one chapter.'); this.processingDiv.style.display='none'; return; }
                const parsedChapters = [];
                for (const chap of chapters) { try { const parser = new DOCXParser(chap.name); await parser.parse(chap.file); parsedChapters.push(parser); } catch(e) { this.showError(`Error parsing ${chap.name}: ${e.message}`); return; } }
                let referenceData = null;
                if(referenceFileObj) { try { const refParser = new DOCXParser(referenceFileObj.name); await refParser.parse(referenceFileObj.file); referenceData = refParser; } catch(e) { this.showError(`Error parsing reference file ${referenceFileObj.name}: ${e.message}`); return; } }
                const engine = new ValidationEngine(parsedChapters, referenceData);
                const errors = engine.runAll();
                this.renderErrors(errors);
                const total = Object.values(errors).reduce((a,b)=>a+b.length,0);
                const modeText = referenceData ? 'book‑end' : 'isolated';
                this.statusSpan.textContent = `${chapters.length} chapter(s) | ${modeText} mode | ${total} issues`;
                this.statusSpan.className = 'file-status-badge status-done';
                this.processingDiv.style.display='none';
            }
            showError(msg) { this.resultsArea.innerHTML=`<div class="alert alert-danger">${msg}</div>`; this.processingDiv.style.display='none'; }
            renderErrors(errors) {
                const labels = { R1:'URL punctuation', R2:'Begin/End stack', R3:'Heading punctuation', R4:'Internal link missing', R5:'Link format', R6:'Footnote punctuation', R7:'Navigation phrase (any para)', R8:'Year-like reference', R10:'Unknown style', R11:'Char style punct', R12:'Reference period', R14:'Container structure (strict)', R15:'Citation w/o link', R16:'Frontmatter marker', R17:'Endmatter marker', R18:'(unused)', R19:'Straight quotes', R20:'Double spaces', R21:'Bracket spaces', R22:'(unused)', R23:'Missing caption', R24:'DOI format', R25:'TOC mismatch', CL1:'Cited missing', CL2:'Uncited ref', CL3:'Invalid bookmark', CL4:'Year mismatch', CL5:'Hyperlink tooltip', CL6:'Ref incomplete', CL7:'Link text mismatch', CL8:'Cross-chapter citation' };
                let html = '';
                for(const [key, arr] of Object.entries(errors)) {
                    const expanded = arr.length>0 && arr.length<5;
                    html += `<div class="error-group-card ${expanded?'expanded':''}" id="rule-group-${key}"><div class="error-group-header"><span class="error-group-title">${key} · ${labels[key]||key}</span><span class="error-group-count ${arr.length===0?'clean':''}">${arr.length}</span><span class="error-group-chevron"><i class="bi bi-chevron-down"></i></span></div><div class="error-list">`;
                    if(arr.length===0) html += `<div class="text-success px-2 py-1">✓ OK</div>`;
                    else arr.forEach(e=>{ const fileBadge = e.extra?.sourceFile ? `<div class="file-source-badge"><i class="bi bi-file-earmark"></i> ${e.extra.sourceFile}</div>` : ''; html += `<div class="error-item">${fileBadge}<strong>${this.esc(e.message)}</strong>${e.contextText?`<div class="error-context">${this.esc(e.contextText)}</div>`:''}</div>`; });
                    html += `</div></div>`;
                }
                if(Object.values(errors).flat().length===0) html = `<div class="empty-state"><i class="bi bi-check-circle-fill text-success" style="font-size:3rem;"></i><h5>All rules passed!</h5></div>` + html;
                this.resultsArea.innerHTML = html;
                document.querySelectorAll('.error-group-header').forEach(h=>h.addEventListener('click',function(){this.closest('.error-group-card').classList.toggle('expanded');}));
                for (const [rule, arr] of Object.entries(errors)) {
                    const badge = document.querySelector(`.rule-item[data-rule="${rule}"] .rule-badge`);
                    if (badge) { badge.textContent = arr.length; badge.classList.toggle('has-errors', arr.length>0); badge.classList.toggle('clean', arr.length===0); }
                }
            }
            esc(s) { const d=document.createElement('div'); d.textContent=s; return d.innerHTML; }
            buildSidebar() {
                const mainDiv = document.getElementById('ruleList');
                const crossDiv = document.getElementById('crossLinkRuleList');
                const mainRules = [
                    { key:'R1', desc:'URL punctuation' }, { key:'R2', desc:'Begin/End stack' }, { key:'R3', desc:'Heading punctuation' },
                    { key:'R4', desc:'Internal link missing' }, { key:'R5', desc:'Link format' }, { key:'R6', desc:'Footnote punctuation' },
                    { key:'R7', desc:'Navigation phrase (any para)' }, { key:'R8', desc:'Year-like reference' }, { key:'R10', desc:'Unknown style' },
                    { key:'R11', desc:'Char style punct' }, { key:'R12', desc:'Reference period' }, { key:'R14', desc:'Container structure (strict)' },
                    { key:'R15', desc:'Citation w/o link' }, { key:'R16', desc:'Frontmatter marker' }, { key:'R17', desc:'Endmatter marker' },
                    { key:'R19', desc:'Straight quotes' }, { key:'R20', desc:'Double spaces' }, { key:'R21', desc:'Bracket spaces' },
                    { key:'R23', desc:'Missing caption' }, { key:'R24', desc:'DOI format' }, { key:'R25', desc:'TOC mismatch' }
                ];
                const crossRules = [
                    { key:'CL1', desc:'Cited missing' }, { key:'CL2', desc:'Uncited ref' }, { key:'CL3', desc:'Invalid bookmark' },
                    { key:'CL4', desc:'Year mismatch' }, { key:'CL5', desc:'Hyperlink tooltip' }, { key:'CL6', desc:'Ref incomplete' },
                    { key:'CL7', desc:'Link text mismatch' }, { key:'CL8', desc:'Cross-chapter citation' }
                ];
                mainDiv.innerHTML = crossDiv.innerHTML = '';
                mainRules.forEach(r=>{const div=document.createElement('div'); div.className='rule-item'; div.setAttribute('data-rule',r.key); div.innerHTML=`<span>${r.key} · ${r.desc}</span><span class="rule-badge">—</span>`; div.onclick=()=>document.getElementById(`rule-group-${r.key}`)?.scrollIntoView({behavior:'smooth'}); mainDiv.appendChild(div);});
                crossRules.forEach(r=>{const div=document.createElement('div'); div.className='rule-item'; div.setAttribute('data-rule',r.key); div.innerHTML=`<span>${r.key} · ${r.desc}</span><span class="rule-badge">—</span>`; div.onclick=()=>document.getElementById(`rule-group-${r.key}`)?.scrollIntoView({behavior:'smooth'}); crossDiv.appendChild(div);});
            }
            toggleTheme() { const html=document.documentElement; const cur=html.getAttribute('data-bs-theme'); const next=cur==='dark'?'light':'dark'; html.setAttribute('data-bs-theme',next); localStorage.setItem('docx-validator-theme',next); document.getElementById('themeIcon').className=next==='dark'?'bi bi-sun-fill':'bi bi-moon-fill';}
        }
        new MultiFileController();
    });
})();
