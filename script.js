const menuToggle = document.querySelector(".menu-toggle");
const navLinks = document.querySelector(".nav-links");
const downloadStatus = document.querySelector("#download-status");
const resumeDialog = document.querySelector(".resume-dialog");
const resumeForm = document.querySelector("#resume-form");

menuToggle.addEventListener("click", () => {
  const isOpen = menuToggle.getAttribute("aria-expanded") === "true";
  menuToggle.setAttribute("aria-expanded", String(!isOpen));
  menuToggle.setAttribute("aria-label", isOpen ? "Open navigation menu" : "Close navigation menu");
  navLinks.classList.toggle("is-open", !isOpen);
});

navLinks.querySelectorAll("a").forEach((link) => {
  link.addEventListener("click", () => {
    menuToggle.setAttribute("aria-expanded", "false");
    menuToggle.setAttribute("aria-label", "Open navigation menu");
    navLinks.classList.remove("is-open");
  });
});

const resumeText = `Jovigha K C
Aspiring VLSI Engineer

CONTACT
Email: jovigha.kc2025ece@sece.ac.in
LinkedIn: https://www.linkedin.com/in/jovigha-k-c-107140388
LeetCode: https://leetcode.com/u/JOVIGHA_K_C/

PROFILE
Second-year ECE student at Sri Eshwar College of Engineering, learning to turn classroom concepts into practical RTL and chip-design workflows. Seeking a beginner-level internship to apply digital logic design, electronic devices, circuit analysis and semiconductor fundamentals, with discipline and attention to detail.

EDUCATION
B.E. ECE, Sri Eshwar College of Engineering, 2025–2029
SGPA 9.43 and 9.22
HSC, SPK Matriculation Higher Secondary School, Namakkal, 2025 — 94.83%
SSLC, SPK Matriculation Higher Secondary School, Namakkal, 2023 — 98.2%
CGPA 9.31 (up to Sem 2)

SKILLS
Hardware and RTL: Verilog (RTL), Digital Logic Design, Combinational and Sequential Circuits
Programming: C, Python (Basics)
Simulation and Tools: MATLAB/Simulink, Xilinx ISE, Cadence (Basics)
Web: HTML, CSS, JavaScript

EXPERIENCE
C Programming Intern, SkillBit Technologies, 5 Dec 2025 to 15 Jan 2026
Built a calculator and a temperature conversion program and practised basic debugging.

PROJECT
Smart Agro System
An AI-powered farming platform that monitors crop health, detects diseases, analyses soil conditions and gives real-time recommendations, using machine learning for disease prediction and automated decisions.
Tools: Python, Machine Learning, Django, HTML, CSS, JavaScript

CERTIFICATIONS
The Joy of Computing Using Python, NPTEL, Jan to Apr 2026 (12 weeks)
System Design Through Verilog, NPTEL, Jul to Sep 2026 (8 weeks)
Circuit Simulation Onramp, MATLAB, 9 Aug 2026
Digital IC Design and RTL Engineering with EDA Tools, Sri Eshwar College of Engineering with Chip2startup Programme and Entuple Technologies, 60 hours

PROBLEM SOLVING
500+ LeetCode problems
100+ HDLBits problems
`;

document.querySelectorAll(".resume-download").forEach((button) => {
  button.addEventListener("click", () => {
    if (navLinks.classList.contains("is-open")) {
      navLinks.classList.remove("is-open");
      menuToggle.setAttribute("aria-expanded", "false");
      menuToggle.setAttribute("aria-label", "Open navigation menu");
    }
    resumeDialog.showModal();
  });
});

resumeDialog.querySelector(".dialog-close").addEventListener("click", () => resumeDialog.close());
resumeDialog.querySelector(".dialog-cancel").addEventListener("click", () => resumeDialog.close());

const xmlEscape = (text) => text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

function createDocx() {
  const sectionNames = new Set(["CONTACT", "PROFILE", "EDUCATION", "SKILLS", "EXPERIENCE", "PROJECT", "CERTIFICATIONS", "PROBLEM SOLVING"]);
  const paragraphs = resumeText.trim().split("\n").map((line, index) => {
    const isTitle = index === 0;
    const isHeading = sectionNames.has(line);
    const style = isTitle
      ? '<w:rPr><w:b/><w:color w:val="10233F"/><w:sz w:val="36"/></w:rPr>'
      : isHeading
        ? '<w:rPr><w:b/><w:color w:val="087C76"/><w:sz w:val="24"/></w:rPr>'
        : "";
    const spacing = isHeading ? ' w:before="180" w:after="70"' : ' w:after="55"';
    return `<w:p><w:pPr><w:spacing${spacing}/></w:pPr><w:r>${style}<w:t xml:space="preserve">${xmlEscape(line)}</w:t></w:r></w:p>`;
  }).join("");
  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${paragraphs}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1080" w:right="1080" w:bottom="1080" w:left="1080"/></w:sectPr></w:body></w:document>`;
  const files = [
    ["[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'],
    ["_rels/.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'],
    ["word/document.xml", documentXml]
  ];
  const encoder = new TextEncoder();
  const crc32 = (bytes) => {
    let crc = 0xffffffff;
    bytes.forEach((byte) => {
      crc ^= byte;
      for (let bit = 0; bit < 8; bit += 1) crc = (crc >>> 1) ^ (crc & 1 ? 0xedb88320 : 0);
    });
    return (crc ^ 0xffffffff) >>> 0;
  };
  const u16 = (value) => [value & 255, (value >>> 8) & 255];
  const u32 = (value) => [...u16(value & 0xffff), ...u16(value >>> 16)];
  const localParts = [];
  const centralParts = [];
  let offset = 0;
  files.forEach(([name, contents]) => {
    const nameBytes = encoder.encode(name);
    const data = encoder.encode(contents);
    const checksum = crc32(data);
    const localHeader = new Uint8Array([
      ...u32(0x04034b50), ...u16(20), ...u16(0x0800), ...u16(0), ...u16(0), ...u16(0),
      ...u32(checksum), ...u32(data.length), ...u32(data.length), ...u16(nameBytes.length), ...u16(0)
    ]);
    localParts.push(localHeader, nameBytes, data);
    centralParts.push(new Uint8Array([
      ...u32(0x02014b50), ...u16(20), ...u16(20), ...u16(0x0800), ...u16(0), ...u16(0), ...u16(0),
      ...u32(checksum), ...u32(data.length), ...u32(data.length), ...u16(nameBytes.length), ...u16(0),
      ...u16(0), ...u16(0), ...u16(0), ...u32(0), ...u32(offset)
    ]), nameBytes);
    offset += localHeader.length + nameBytes.length + data.length;
  });
  const centralSize = centralParts.reduce((size, part) => size + part.length, 0);
  const endRecord = new Uint8Array([
    ...u32(0x06054b50), ...u16(0), ...u16(0), ...u16(files.length), ...u16(files.length),
    ...u32(centralSize), ...u32(offset), ...u16(0)
  ]);
  return new Blob([...localParts, ...centralParts, endRecord], {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
  });
}

function createPdf() {
  const lines = resumeText.trim().split("\n").flatMap((line) => {
    const safeLine = line.normalize("NFKD").replace(/[^\x20-\x7e]/g, "-");
    if (safeLine.length <= 84) return [safeLine];
    const wrapped = [];
    let remaining = safeLine;
    while (remaining.length > 84) {
      let breakAt = remaining.lastIndexOf(" ", 84);
      if (breakAt < 1) breakAt = 84;
      wrapped.push(remaining.slice(0, breakAt));
      remaining = remaining.slice(breakAt).trimStart();
    }
    if (remaining) wrapped.push(remaining);
    return wrapped;
  });
  const pages = [];
  for (let index = 0; index < lines.length; index += 49) pages.push(lines.slice(index, index + 49));
  const escapePdf = (line) => line.replace(/\\/g, "\\\\").replace(/\(/g, "\\(").replace(/\)/g, "\\)");
  const objects = [
    "<< /Type /Catalog /Pages 2 0 R >>",
    "",
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>"
  ];
  const pageIds = pages.map((_, index) => 5 + index * 2);
  objects[1] = `<< /Type /Pages /Kids [${pageIds.map((id) => `${id} 0 R`).join(" ")}] /Count ${pages.length} >>`;
  pages.forEach((pageLines, pageIndex) => {
    const pageId = pageIds[pageIndex];
    const contentId = pageId + 1;
    objects[pageId - 1] = `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents ${contentId} 0 R >>`;
    const commands = pageLines.map((line, lineIndex) => {
      const isTitle = pageIndex === 0 && lineIndex === 0;
      const isHeading = /^[A-Z][A-Z ]+$/.test(line);
      const font = isTitle || isHeading ? "F2" : "F1";
      const size = isTitle ? 18 : isHeading ? 11 : 9;
      const color = isTitle ? "0.06 0.14 0.25" : isHeading ? "0.03 0.49 0.46" : "0.18 0.22 0.29";
      const y = 748 - lineIndex * 14;
      return `${color} rg BT /${font} ${size} Tf 52 ${y} Td (${escapePdf(line)}) Tj ET`;
    }).join("\n");
    objects[contentId - 1] = `<< /Length ${commands.length} >>\nstream\n${commands}\nendstream`;
  });
  let pdf = "%PDF-1.4\n";
  const offsets = [0];
  objects.forEach((object, index) => {
    offsets.push(pdf.length);
    pdf += `${index + 1} 0 obj\n${object}\nendobj\n`;
  });
  const xrefOffset = pdf.length;
  pdf += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`;
  offsets.slice(1).forEach((offset) => { pdf += `${String(offset).padStart(10, "0")} 00000 n \n`; });
  pdf += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xrefOffset}\n%%EOF`;
  return new Blob([pdf], { type: "application/pdf" });
}

resumeForm.addEventListener("submit", (event) => {
  event.preventDefault();
  const format = document.querySelector("#resume-format").value;
  const downloads = {
    pdf: { blob: createPdf(), extension: "pdf" },
    txt: { blob: new Blob([resumeText], { type: "text/plain;charset=utf-8" }), extension: "txt" },
    docx: { blob: createDocx(), extension: "docx" }
  };
  const download = downloads[format];
  const downloadUrl = URL.createObjectURL(download.blob);
  const link = document.createElement("a");
  link.href = downloadUrl;
  link.download = `Jovigha-K-C-Resume.${download.extension}`;
  document.body.append(link);
  link.click();
  link.remove();
  URL.revokeObjectURL(downloadUrl);
  resumeDialog.close();
  downloadStatus.textContent = `Resume download started as ${format.toUpperCase()}.`;
});

const revealItems = document.querySelectorAll(".reveal");
if ("IntersectionObserver" in window) {
  const revealObserver = new IntersectionObserver((entries, observer) => {
    entries.forEach((entry) => {
      if (entry.isIntersecting) {
        entry.target.classList.add("is-visible");
        observer.unobserve(entry.target);
      }
    });
  }, { threshold: 0.12 });
  revealItems.forEach((item) => revealObserver.observe(item));
} else {
  revealItems.forEach((item) => item.classList.add("is-visible"));
}
