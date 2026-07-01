const $ = (selector) => document.querySelector(selector);
const panels = { input: $('#inputPanel'), editor: $('#editorPanel'), output: $('#outputPanel') };
let selectedPhoto = null;
let photoAssetName = '';
const isLocalApp = ['127.0.0.1', 'localhost'].includes(window.location.hostname);
if (isLocalApp) {
  $('#fileInput').accept = '.doc,.docx,.pdf,application/msword,application/pdf,application/vnd.openxmlformats-officedocument.wordprocessingml.document';
  $('#fileTypesHelp').innerHTML = 'or <u>choose a .doc, .docx, or .pdf file</u> from your computer';
}

function showPanel(name, step) {
  Object.entries(panels).forEach(([key, panel]) => panel.classList.toggle('hidden', key !== name));
  document.querySelectorAll('.step').forEach((el) => el.classList.toggle('active', Number(el.dataset.step) <= step));
  panels[name].scrollIntoView({ behavior: 'smooth', block: 'center' });
}

function normaliseText(text) {
  return text.replace(/\r/g, '').replace(/[ \t]+\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
}

async function readDocx(file) {
  if (!window.mammoth) throw new Error('The Word reader could not load. Check your internet connection and try again.');
  if (!file.name.toLowerCase().endsWith('.docx')) throw new Error('Please choose a .docx Word document.');
  const arrayBuffer = await file.arrayBuffer();
  const result = await mammoth.convertToHtml({ arrayBuffer }, {
    styleMap: [
      "p[style-name='Title'] => h1:fresh",
      "p[style-name='Heading 1'] => h2:fresh",
      "p[style-name='Heading 2'] => h3:fresh",
    ],
  });
  const documentNode = new DOMParser().parseFromString(result.value, 'text/html');
  const inlineText = (node) => {
    if (node.nodeType === Node.TEXT_NODE) return node.textContent;
    const content = Array.from(node.childNodes).map(inlineText).join('');
    if (['STRONG', 'B'].includes(node.tagName) && content.trim()) return `**${content.trim()}**`;
    if (node.tagName === 'BR') return '\n';
    return content;
  };
  const blocks = [];
  const visit = (node) => {
    const tag = node.tagName;
    if (/^H[1-6]$/.test(tag)) blocks.push('', node.textContent.trim().toUpperCase(), '');
    else if (tag === 'P') blocks.push(inlineText(node).trim(), '');
    else if (tag === 'LI') blocks.push(`• ${inlineText(node).trim()}`);
    else if (tag === 'TR') {
      const cells = Array.from(node.children).filter((cell) => ['TD', 'TH'].includes(cell.tagName)).map((cell) => inlineText(cell).trim()).filter(Boolean);
      if (cells.length) blocks.push(cells.join(' | '), '');
    } else if (!['UL', 'OL', 'TABLE', 'TBODY', 'THEAD'].includes(tag)) Array.from(node.children).forEach(visit);
    else Array.from(node.children).forEach(visit);
  };
  Array.from(documentNode.body.children).forEach(visit);
  return normaliseText(blocks.join('\n'));
}

async function readPdf(file) {
  if (!window.pdfjsLib) {
    const pdfjs = await import('https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/pdf.min.mjs');
    window.pdfjsLib = pdfjs;
  }
  window.pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/pdf.worker.min.mjs';
  const data = new Uint8Array(await file.arrayBuffer());
  const pdf = await window.pdfjsLib.getDocument({ data }).promise;
  const pages = [];
  for (let pageNumber = 1; pageNumber <= pdf.numPages; pageNumber += 1) {
    const page = await pdf.getPage(pageNumber);
    const content = await page.getTextContent();
    let previousY = null;
    const lines = [];
    content.items.forEach((item) => {
      const y = Math.round(item.transform[5]);
      if (previousY !== null && Math.abs(y - previousY) > 3) lines.push('\n');
      else if (lines.length && !String(lines.at(-1)).endsWith('\n')) lines.push(' ');
      lines.push(item.str);
      previousY = y;
    });
    pages.push(lines.join(''));
  }
  return normaliseText(pages.join('\n\n'));
}

async function readLegacyDoc(file) {
  if (!isLocalApp) throw new Error('Older .doc files need the local Mac version. Save this file as .docx, then upload it again.');
  let response;
  try {
    response = await fetch('/extract-doc', {
      method: 'POST',
      headers: { 'Content-Type': 'application/msword' },
      body: file,
    });
  } catch {
    throw new Error('Legacy .doc conversion needs the CVtype launcher. Double-click “Start CVtype.command” and try again.');
  }
  const result = await response.json();
  if (!response.ok) throw new Error(result.error || 'This .doc file could not be read. Try saving it as .docx.');
  return normaliseText(result.text);
}

async function readCVFile(file) {
  const extension = file.name.toLowerCase().split('.').pop();
  if (extension === 'docx') return readDocx(file);
  if (extension === 'pdf') return readPdf(file);
  if (extension === 'doc') return readLegacyDoc(file);
  throw new Error('Please choose a .doc, .docx, or .pdf CV.');
}

async function handleFile(file) {
  if (!file) return;
  $('#inputStatus').textContent = `Reading ${file.name}…`;
  try {
    const text = await readCVFile(file);
    if (!text) throw new Error('No readable text was found in that document.');
    $('#extractedText').value = text;
    $('#inputStatus').textContent = '';
    showPanel('editor', 2);
  } catch (error) {
    $('#inputStatus').textContent = error.message;
  }
}

function latexEscape(value) {
  const replacements = { '\\': '\\textbackslash{}', '&': '\\&', '%': '\\%', '$': '\\$', '#': '\\#', '_': '\\_', '{': '\\{', '}': '\\}', '~': '\\textasciitilde{}', '^': '\\textasciicircum{}' };
  return value.replace(/[\\&%$#_{}~^]/g, (char) => replacements[char]);
}

function latexInline(value) {
  const parts = value.split(/(\*\*.*?\*\*)/g);
  return parts.map((part) => part.startsWith('**') && part.endsWith('**')
    ? `\\textbf{${latexEscape(part.slice(2, -2))}}`
    : latexEscape(part)).join('');
}

const sectionNames = /^(profile|summary|professional summary|personal profile|experience|work experience|employment|employment history|education|qualifications|skills|technical skills|projects|selected projects|certifications|certificates|awards|publications|languages|interests|volunteering|volunteer experience|references)$/i;
const contactPattern = /(?:@|\+?\d[\d\s().-]{6,}|linkedin\.com|github\.com|https?:\/\/|www\.)/i;
const bulletPattern = /^(?:[•●▪◦‣⁃]\s?|[*-]\s|[–—]\s)/;

function parseCV(text) {
  const lines = normaliseText(text).split('\n').map((line) => line.trim());
  const firstContent = lines.findIndex(Boolean);
  const name = firstContent >= 0 ? lines[firstContent] : 'Your Name';
  const beforeFirstSection = [];
  const sections = [];
  let current = null;

  lines.slice(firstContent + 1).forEach((line) => {
    if (!line) {
      if (current && current.items.at(-1) !== '') current.items.push('');
      return;
    }
    const heading = line.replace(/:$/, '');
    if (sectionNames.test(heading) || (/^[A-Z][A-Z &/]{2,25}$/.test(heading) && !contactPattern.test(heading))) {
      current = { title: heading, items: [] };
      sections.push(current);
    } else if (current) current.items.push(line);
    else beforeFirstSection.push(line);
  });
  return { name, header: beforeFirstSection, sections };
}

function linesToLatex(lines) {
  const output = [];
  let inList = false;
  const closeList = () => { if (inList) { output.push('\\end{itemize}'); inList = false; } };
  lines.forEach((line) => {
    if (!line) { closeList(); output.push(''); return; }
    if (bulletPattern.test(line)) {
      if (!inList) { output.push('\\begin{itemize}'); inList = true; }
      output.push(`  \\item ${latexInline(line.replace(bulletPattern, '').trim())}`);
    } else {
      closeList();
      const looksLikeRole = /\b(19|20)\d{2}\b/.test(line) || /\s[|–—]\s/.test(line);
      output.push(looksLikeRole && !line.includes('**') ? `\\textbf{${latexEscape(line)}}\\par` : `${latexInline(line)}\\par`);
    }
  });
  closeList();
  return output.join('\n');
}

function generateLatex(text, options) {
  const cv = parseCV(text);
  const compact = options.pageTarget === 'onepage';
  const margins = { narrow: '1.25cm', balanced: '1.7cm', generous: '2.2cm' };
  const margin = options.pageTarget === 'onepage' ? '1.05cm' : margins[options.margin];
  const fontSetup = {
    lmodern: '\\usepackage{lmodern}',
    helvetica: '\\usepackage[scaled=0.95]{helvet}\n\\renewcommand{\\familydefault}{\\sfdefault}',
    palatino: '\\usepackage{mathpazo}',
    termes: '\\usepackage{tgtermes}',
  }[options.font];
  const sectionFormats = {
    rule: '\\titleformat{\\section}{\\large\\bfseries\\color{accent}}{}{0pt}{}[\\vspace{-4pt}\\rule{\\textwidth}{0.5pt}]',
    minimal: '\\titleformat{\\section}{\\large\\bfseries\\color{accent}}{}{0pt}{}',
    block: '\\titleformat{\\section}{\\Large\\bfseries\\color{accent}}{}{0pt}{}',
  };
  const sectionRule = sectionFormats[options.section];
  const contacts = cv.header.filter((line) => contactPattern.test(line));
  const subtitle = cv.header.filter((line) => !contactPattern.test(line));
  const headerLatex = contacts.length ? contacts.map(latexEscape).join(' \\enspace\\textbullet\\enspace ') : '';
  const sectionsLatex = cv.sections.length
    ? cv.sections.map((section) => `\\section{${latexEscape(section.title)}}\n${linesToLatex(section.items)}`).join('\n\n')
    : `\\section{Profile}\n${linesToLatex(cv.header)}`;
  const identity = `{${compact ? '\\LARGE' : '\\Huge'}\\bfseries ${latexEscape(cv.name)}}\\\\[${compact ? '2pt' : '4pt'}]
${subtitle.length ? `{\\large\\color{accent} ${subtitle.map(latexEscape).join(' \\textbar{} ')}}\\\\[4pt]` : ''}
${headerLatex ? `\\small ${headerLatex}` : ''}`;
  const photo = options.photoName ? `\\includegraphics[width=2.7cm,height=2.7cm,keepaspectratio]{${latexEscape(options.photoName)}}` : '';
  let header = `\\begin{center}\n${identity}\n\\end{center}`;
  if (photo) {
    const photoColumn = `\\begin{minipage}[c]{0.18\\textwidth}\n${photo}\n\\end{minipage}`;
    const textColumn = `\\begin{minipage}[c]{0.78\\textwidth}\n${options.photoPosition === 'left' ? '\\raggedright' : '\\raggedleft'}\n${identity}\n\\end{minipage}`;
    header = options.photoPosition === 'left' ? `${photoColumn}\\hfill${textColumn}` : `${textColumn}\\hfill${photoColumn}`;
  }
  return `\\documentclass[${options.fontSize}pt,${options.paper}]{extarticle}

% ---------- Page and typography ----------
\\usepackage[margin=${margin}]{geometry}
\\usepackage[T1]{fontenc}
\\usepackage[utf8]{inputenc}
${fontSetup}
\\usepackage{xcolor}
\\usepackage{titlesec}
\\usepackage{enumitem}
\\usepackage[hidelinks]{hyperref}
\\usepackage{parskip}
\\usepackage{graphicx}

\\definecolor{accent}{HTML}{${options.accent}}
\\pagestyle{empty}
\\setlength{\\parindent}{0pt}
\\setlength{\\parskip}{${compact ? '0.5pt' : '4pt'}}
\\setlist[itemize]{leftmargin=1.25em,nosep,topsep=${compact ? '0pt' : '2pt'}}
${options.pageTarget === 'onepage' ? '\\linespread{0.91}\n\\enlargethispage{2\\baselineskip}' : ''}
${sectionRule}
\\titlespacing*{\\section}{0pt}{${compact ? '5pt' : '13pt'}}{${compact ? '2pt' : '6pt'}}

\\begin{document}

${header}

${sectionsLatex}

\\end{document}
`;
}

function usePastedText() {
  const text = normaliseText($('#pasteInput').value);
  if (!text) { $('#inputStatus').textContent = 'Paste your CV text or choose a Word file first.'; return; }
  $('#extractedText').value = text;
  showPanel('editor', 2);
}

async function copyLatex() {
  try {
    await navigator.clipboard.writeText($('#latexOutput').value);
    $('#outputStatus').textContent = 'Copied to your clipboard.';
    $('#copyBtn').textContent = 'Copied ✓';
    setTimeout(() => { $('#copyBtn').textContent = 'Copy code'; }, 1800);
  } catch {
    $('#latexOutput').select();
    document.execCommand('copy');
    $('#outputStatus').textContent = 'Copied to your clipboard.';
  }
}

$('#fileInput').addEventListener('change', (event) => handleFile(event.target.files[0]));
$('#useTextBtn').addEventListener('click', usePastedText);
$('#generateBtn').addEventListener('click', () => {
  const text = normaliseText($('#extractedText').value);
  if (!text) return;
  const options = {
    style: $('#styleSelect').value,
    pageTarget: $('#pageTargetSelect').value,
    font: $('#styleSelect').value === 'modern' ? 'helvetica' : 'lmodern',
    fontSize: $('#pageTargetSelect').value === 'onepage' ? '9' : '10',
    paper: $('#paperSelect').value,
    margin: 'balanced',
    section: 'rule',
    accent: '315C45',
    photoName: selectedPhoto ? photoAssetName : '',
    photoPosition: $('#photoPositionSelect').value,
  };
  $('#latexOutput').value = generateLatex(text, options);
  $('#downloadPhotoBtn').classList.toggle('hidden', !selectedPhoto);
  showPanel('output', 3);
});
$('#startOverBtn').addEventListener('click', () => { $('#pasteInput').value = ''; $('#fileInput').value = ''; showPanel('input', 1); });
$('#backBtn').addEventListener('click', () => showPanel('editor', 2));
$('#copyBtn').addEventListener('click', copyLatex);
$('#copyMainBtn').addEventListener('click', copyLatex);
$('#downloadBtn').addEventListener('click', () => {
  const blob = new Blob([$('#latexOutput').value], { type: 'application/x-tex' });
  const url = URL.createObjectURL(blob);
  const link = Object.assign(document.createElement('a'), { href: url, download: 'cv.tex' });
  link.click(); URL.revokeObjectURL(url);
  $('#outputStatus').textContent = 'Downloaded cv.tex.';
});

$('#photoInput').addEventListener('change', (event) => {
  selectedPhoto = event.target.files[0] || null;
  if (!selectedPhoto) return;
  const extension = selectedPhoto.name.toLowerCase().endsWith('.png') ? 'png' : 'jpg';
  photoAssetName = `profile-photo.${extension}`;
  $('#photoPreview').src = URL.createObjectURL(selectedPhoto);
  $('#photoName').textContent = `${selectedPhoto.name} → ${photoAssetName}`;
  $('#photoLabel').textContent = 'Change photo';
  $('#photoPreviewRow').classList.remove('hidden');
});
$('#removePhotoBtn').addEventListener('click', () => {
  selectedPhoto = null; photoAssetName = ''; $('#photoInput').value = '';
  $('#photoPreviewRow').classList.add('hidden'); $('#photoLabel').textContent = 'Choose photo';
});
$('#downloadPhotoBtn').addEventListener('click', () => {
  if (!selectedPhoto) return;
  const url = URL.createObjectURL(selectedPhoto);
  const link = Object.assign(document.createElement('a'), { href: url, download: photoAssetName });
  link.click(); URL.revokeObjectURL(url);
  $('#outputStatus').textContent = `Downloaded ${photoAssetName}. Keep it beside cv.tex.`;
});

const dropZone = $('#dropZone');
['dragenter', 'dragover'].forEach((type) => dropZone.addEventListener(type, (event) => { event.preventDefault(); dropZone.classList.add('dragging'); }));
['dragleave', 'drop'].forEach((type) => dropZone.addEventListener(type, (event) => { event.preventDefault(); dropZone.classList.remove('dragging'); }));
dropZone.addEventListener('drop', (event) => handleFile(event.dataTransfer.files[0]));
