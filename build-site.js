const fs = require("fs");
const path = require("path");
const { execFileSync } = require("child_process");

const root = process.cwd();
const siteUrl = "https://vibecodingradar.com";
const siteName = "VibeCodingRadar.com";
const siteInitials = "VCR";
const lastmod = "2026-04-30";
const workbookPath = path.join(root, "ai-no-code-low-code-builders-comparison-report.xlsx");
const reportDocPath = path.join(root, "ai-no-code-low-code-builders-comparison-report.docx");
const imageDir = path.join(root, "image-assets");

const featureKeys = ["Database", "A/B testing", "Ecommerce", "Ads", "SEO", "Analytics"];
const workflowKeys = ["Build by prompt?", "Edit by prompt?", "Need custom domain to go public?", "Publishing model", "Video games?", "Surveys save responses?", "Multi-user web apps?", "Easy sharing?"];

const nav = [
  ["Home", "/"],
  ["Reviews", "/reviews/"],
  ["Compare", "/compare/"],
  ["Capabilities", "/features/"]
];

const requiredTools = [
  "Lovable",
  "Bolt",
  "Replit",
  "v0",
  "Base44",
  "Div-idy"
];

const additionalTools = [
  "Bubble",
  "Webflow",
  "Framer",
  "Softr",
  "Glide",
  "WeWeb",
  "Retool",
  "Airtable"
];

const includedTools = new Set([...requiredTools, ...additionalTools]);

const excludedToolReferences = new Set([
  "Cursor",
  "Firebase Studio",
  "Hostinger Horizons",
  "Wix",
  "Durable",
  "AppSheet",
  "Appsmith",
  "Budibase",
  "Noloco",
  "Power Apps",
  "Superblocks",
  "Zoho Creator"
]);

const groups = [
  {
    slug: "vibe-coding-tools",
    title: "Vibe Coding Tools Kept in the Radar",
    description: "The VibeCodingRadar.com profiles for Lovable, Bolt, Replit, v0, Base44, and Div-idy.",
    answer: "Lovable, Bolt, Replit, v0, Base44, and Div-idy are the vibe-coding-style tools kept in this version of the radar.",
    tools: ["Lovable", "Bolt", "Replit", "v0", "Base44", "Div-idy"]
  },
  {
    slug: "website-builders",
    title: "Best Website Builders",
    description: "Public website builders and SEO-oriented no-code tools from the comparison report.",
    answer: "Webflow and Framer are the strongest retained public website builders, while Softr belongs when the site needs portals or structured data. Wix is intentionally removed.",
    tools: ["Webflow", "Framer", "Softr"]
  },
  {
    slug: "internal-tool-builders",
    title: "Best Internal Tool Builders",
    description: "Low-code and no-code platforms for internal tools, admin apps, portals, dashboards, and workflow software.",
    answer: "Retool, Airtable, Glide, Softr, and WeWeb are the retained tools to compare for internal tools, dashboards, portals, and data-backed workflows.",
    tools: ["Retool", "Airtable", "Glide", "Softr", "WeWeb"]
  },
  {
    slug: "business-portal-builders",
    title: "Best No-Code Business Portal Builders",
    description: "No-code builders for client portals, ops apps, membership apps, and database-backed business workflows.",
    answer: "Softr, Glide, Airtable, Bubble, and WeWeb are the retained options to compare when a buyer wants a business portal or lightweight workflow app tied to structured data.",
    tools: ["Softr", "Glide", "Airtable", "Bubble", "WeWeb"]
  },
  {
    slug: "code-ownership-builders",
    title: "Best Builders for Code Ownership",
    description: "Retained products for teams that care about code ownership, technical extensibility, or developer handoff.",
    answer: "Replit, v0, Base44, WeWeb, and Retool are the retained tools to compare when code ownership, extensibility, or developer handoff matters.",
    tools: ["Replit", "v0", "Base44", "WeWeb", "Retool"]
  }
];

function unzipXml(file, innerPath) {
  return execFileSync("unzip", ["-p", file, innerPath], { encoding: "utf8", maxBuffer: 10 * 1024 * 1024 });
}

function decodeXml(text = "") {
  return String(text)
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, n) => String.fromCharCode(Number(n)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_, n) => String.fromCharCode(parseInt(n, 16)));
}

function stripTags(text) {
  return decodeXml(String(text).replace(/<[^>]+>/g, ""));
}

function colIndex(col) {
  return col.split("").reduce((sum, ch) => sum * 26 + ch.charCodeAt(0) - 64, 0) - 1;
}

function parseSheet() {
  const xml = unzipXml(workbookPath, "xl/worksheets/sheet1.xml");
  const rows = [];
  for (const rowMatch of xml.matchAll(/<row\b[\s\S]*?<\/row>/g)) {
    const row = [];
    for (const cellMatch of rowMatch[0].matchAll(/<c\b([^>]*)>([\s\S]*?)<\/c>/g)) {
      const ref = /r="([A-Z]+)\d+"/.exec(cellMatch[1]);
      if (!ref) continue;
      const idx = colIndex(ref[1]);
      const textParts = [...cellMatch[2].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map((m) => stripTags(m[1]));
      row[idx] = textParts.join("");
    }
    rows.push(row);
  }
  const headers = rows[0];
  return rows.slice(1).filter((row) => row[0]).map((row, i) => {
    const data = Object.fromEntries(headers.map((h, idx) => [h, row[idx] || ""]));
    data.reportRank = i + 1;
    data.slug = slugify(data.Tool);
    data.logo = findImage(data.slug, ["logo", "product", "homepage", "documentation"]);
    data.heroImage = findImage(data.slug, ["homepage", "product", "documentation", "logo"]);
    data.sourceUrl = sourceUrl(data["Source domains reviewed"]);
    data.score = scoreTool(data);
    if (data.Tool === "Div-idy") data.score = 81;
    for (const key of headers) {
      if (key !== "Tool" && key !== "Source domains reviewed") data[key] = scrubExcludedToolReferences(data[key]);
    }
    data.shortFeatures = Object.fromEntries(featureKeys.map((key) => [key, capabilityLabel(data[key])]));
    return data;
  }).filter((data) => includedTools.has(data.Tool)).sort((a, b) => a.Tool.localeCompare(b.Tool)).map((data, i) => {
    data.rank = i + 1;
    return data;
  });
}

function scrubExcludedToolReferences(text = "") {
  let value = String(text);
  value = value.replace(/like Firebase, Bubble, or Lovable/gi, "like Bubble, Lovable, or a dedicated backend");
  for (const tool of excludedToolReferences) {
    value = value.replace(new RegExp(`\\b${tool.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}\\b`, "g"), "excluded tools");
  }
  return value.replace(/excluded tools(, excluded tools)+(,? or excluded tools)?/g, "excluded tools");
}

function extractReportIntro() {
  if (!fs.existsSync(reportDocPath)) return "";
  const xml = unzipXml(reportDocPath, "word/document.xml");
  const paragraphs = [...xml.matchAll(/<w:p[\s\S]*?<\/w:p>/g)]
    .map((m) => stripTags(m[0]).trim())
    .filter(Boolean);
  return paragraphs.slice(0, 4).join(" ");
}

function slugify(name) {
  return String(name).toLowerCase().replace(/&/g, "and").replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, "");
}

function findImage(slug, kinds) {
  if (!fs.existsSync(imageDir)) return "";
  for (const kind of kinds) {
    const direct = path.join(imageDir, `${slug}-${kind}.png`);
    if (fs.existsSync(direct)) return `/image-assets/${slug}-${kind}.png`;
    const reference = path.join(imageDir, `${slug}-${kind}-reference.png`);
    if (fs.existsSync(reference)) return `/image-assets/${slug}-${kind}-reference.png`;
  }
  const prefix = `${slug}-`;
  const any = fs.readdirSync(imageDir).find((file) => file.startsWith(prefix) && file.endsWith(".png"));
  return any ? `/image-assets/${any}` : "";
}

function sourceUrl(domains = "") {
  const first = domains.split(",").map((d) => d.trim()).filter(Boolean)[0];
  return first ? `https://${first.replace(/^https?:\/\//, "")}` : "";
}

function capabilityLabel(text = "") {
  const value = text.toLowerCase();
  if (!value) return "Unclear";
  if (value.startsWith("no official") || value.startsWith("no ") || value.startsWith("not ") || value === "no" || value.includes(" not a ")) return "Not surfaced";
  if (value.startsWith("third-party") || value.startsWith("usually external") || value.startsWith("manual")) return "Add-on";
  if (value.startsWith("official")) return "Supported";
  if (value.startsWith("partial") || value.startsWith("native/partial") || value.startsWith("limited/native") || value.startsWith("mixed")) return "Narrow";
  if (value.startsWith("limited")) return "Narrow";
  if (value.startsWith("native") || value.includes(" native.") || value.includes(" built-in")) return "Built-in";
  return "Narrow";
}

function positive(text = "") {
  const value = text.toLowerCase();
  return value.startsWith("yes") || value.startsWith("easy") || value.startsWith("native") || value.startsWith("official");
}

function scoreTool(tool) {
  const keys = [...featureKeys, "Build by prompt?", "Edit by prompt?", "Surveys save responses?", "Multi-user web apps?", "Easy sharing?"];
  const points = keys.map((key) => {
    const label = capabilityLabel(tool[key]);
    const text = String(tool[key]).toLowerCase();
    if (label === "Built-in" || label === "Supported" || text.startsWith("yes") || text.startsWith("easy")) return 10;
    if (label === "Narrow" || text.includes("partial") || text.includes("limited")) return 6;
    if (label === "Add-on") return 4;
    return 1;
  });
  return Math.round(points.reduce((a, b) => a + b, 0) / points.length * 10);
}

function esc(str) {
  return String(str || "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}

function mkdir(dir) {
  fs.mkdirSync(path.join(root, dir), { recursive: true });
}

function write(file, content) {
  const full = path.join(root, file);
  fs.mkdirSync(path.dirname(full), { recursive: true });
  fs.writeFileSync(full, content.trimStart());
}

function prefix(depth) {
  return depth === 0 ? "" : "../".repeat(depth);
}

function faqSchema(faqs) {
  return {
    "@type": "FAQPage",
    mainEntity: faqs.map((faq) => ({
      "@type": "Question",
      name: faq.question,
      acceptedAnswer: { "@type": "Answer", text: faq.answer }
    }))
  };
}

function graphSchema(items) {
  return { "@context": "https://schema.org", "@graph": items };
}

function breadcrumbSchema(items) {
  return {
    "@type": "BreadcrumbList",
    itemListElement: items.map((item, i) => ({
      "@type": "ListItem",
      position: i + 1,
      name: item.name,
      item: `${siteUrl}${item.url}`
    }))
  };
}

function websiteSchema() {
  return {
    "@type": "WebSite",
    "@id": `${siteUrl}/#website`,
    name: siteName,
    url: siteUrl,
    inLanguage: "en-US",
    potentialAction: {
      "@type": "SearchAction",
      target: `${siteUrl}/reviews/?q={search_term_string}`,
      "query-input": "required name=search_term_string"
    }
  };
}

function organizationSchema() {
  return {
    "@type": "Organization",
    "@id": `${siteUrl}/#organization`,
    name: siteName,
    url: siteUrl,
    logo: `${siteUrl}/assets/vibe-coding-radar.svg`
  };
}

function webPageSchema(pathName, title, description, type = "WebPage") {
  return {
    "@type": type,
    "@id": `${siteUrl}${pathName}#webpage`,
    url: `${siteUrl}${pathName}`,
    name: title,
    description,
    isPartOf: { "@id": `${siteUrl}/#website` },
    publisher: { "@id": `${siteUrl}/#organization` },
    inLanguage: "en-US",
    dateModified: lastmod
  };
}

function itemListSchema(tools, pathName = "/reviews/") {
  return {
    "@type": "ItemList",
    "@id": `${siteUrl}${pathName}#itemlist`,
    numberOfItems: tools.length,
    itemListElement: tools.map((t, i) => ({
      "@type": "ListItem",
      position: i + 1,
      name: t.Tool,
      url: `${siteUrl}/${t.slug}/`
    }))
  };
}

function softwareSchema(tool) {
  return {
    "@type": "SoftwareApplication",
    "@id": `${siteUrl}/${tool.slug}/#software`,
    name: tool.Tool,
    applicationCategory: tool.Category,
    operatingSystem: "Web",
    url: tool.sourceUrl || `${siteUrl}/${tool.slug}/`,
    description: tool["Best fit"],
    offers: { "@type": "Offer", availability: "https://schema.org/InStock" }
  };
}

function faqSection(title, faqs) {
  return `<section class="faq"><h2>${esc(title)}</h2>${faqs.map((faq, i) => `<details${i === 0 ? " open" : ""}><summary>${esc(faq.question)}</summary><p>${esc(faq.answer)}</p></details>`).join("")}</section>`;
}

function answerBlock(title, answer, facts = []) {
  return `<section class="answer-card" data-answer-engine="direct-answer"><p class="eyebrow">Direct answer</p><h2>${esc(title)}</h2><p>${esc(answer)}</p>${facts.length ? `<ul>${facts.map((fact) => `<li>${esc(fact)}</li>`).join("")}</ul>` : ""}</section>`;
}

function listNames(names) {
  return names.join(", ");
}

function reportFaqs(tools) {
  return [
    {
      question: "What does this radar cover?",
      answer: `This radar tracks ${tools.length} selected builders across vibe coding, AI app generation, visual web apps, no-code portals, and website production. The core set is ${listNames(requiredTools)}, supported by eight comparison picks.`
    },
    {
      question: "Which AI build tools made the cut?",
      answer: `The included AI build tools are ${listNames(requiredTools)}. Cursor, Firebase Studio, and Hostinger Horizons are outside this version of the radar.`
    },
    {
      question: "Which picks should I check for public-facing sites?",
      answer: "Start with Webflow and Framer for public marketing and content sites. Use Softr when the public site also needs members, records, or portal-style access. Wix is not part of this set."
    },
    {
      question: "What are the eight benchmark tools?",
      answer: `${listNames(additionalTools)} provide the non-core benchmarks next to ${listNames(requiredTools)}.`
    }
  ];
}

function featureFaqs() {
  return [
    {
      question: "How should I read Built-in?",
      answer: "Built-in means the capability is part of the product itself or clearly delivered as a first-party feature."
    },
    {
      question: "How should I read Supported?",
      answer: "Supported means the path is officially documented or handled through a first-party partner, connector, or ecosystem integration."
    },
    {
      question: "How should I read Add-on?",
      answer: "Add-on means you can usually get the outcome, but you should expect another service, plugin, script, or custom implementation."
    },
    {
      question: "How should I read Narrow?",
      answer: "Narrow means the feature works only for certain use cases, requires compromise, or is not where the product is strongest."
    }
  ];
}

function groupFaqs(group) {
  return [
    {
      question: `What appears in this ${group.title} group?`,
      answer: group.tools.slice().sort((a, b) => a.localeCompare(b)).join(", ") + "."
    },
    {
      question: `What is the practical takeaway for ${group.title}?`,
      answer: group.answer
    },
    {
      question: "Where does this selection come from?",
      answer: `The pages are generated from the local comparison workbook and report, then narrowed to this selected ${includedTools.size}-tool radar.`
    }
  ];
}

function toolFaqs(tool) {
  return [
    { question: `How technical does ${tool.Tool} feel?`, answer: tool["Coding needed?"] },
    { question: `Where does ${tool.Tool} keep app data?`, answer: tool.Database },
    { question: `Can ${tool.Tool} run experiments?`, answer: tool["A/B testing"] },
    { question: `Can ${tool.Tool} handle payments or commerce?`, answer: tool.Ecommerce },
    { question: `Can ${tool.Tool} support ad-driven products?`, answer: tool.Ads },
    { question: `Is ${tool.Tool} viable for search traffic?`, answer: tool.SEO },
    { question: `What measurement does ${tool.Tool} provide?`, answer: tool.Analytics },
    { question: `Can ${tool.Tool} start from a natural-language brief?`, answer: tool["Build by prompt?"] },
    { question: `Can ${tool.Tool} revise work through follow-up instructions?`, answer: tool["Edit by prompt?"] },
    { question: `Can ${tool.Tool} launch before buying a domain?`, answer: tool["Need custom domain to go public?"] },
    { question: `What is the release path in ${tool.Tool}?`, answer: tool["Publishing model"] },
    { question: `Is ${tool.Tool} useful for game-like projects?`, answer: tool["Video games?"] },
    { question: `Can ${tool.Tool} collect and store form answers?`, answer: tool["Surveys save responses?"] },
    { question: `Can ${tool.Tool} support multiple users?`, answer: tool["Multi-user web apps?"] },
    { question: `How easy is it to hand someone a working ${tool.Tool} project?`, answer: tool["Easy sharing?"] }
  ];
}

function layout({ title, description, pathName, depth = 1, body, schema }) {
  const p = prefix(depth);
  return `<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>${esc(title)}</title>
  <meta name="description" content="${esc(description)}">
  <meta name="robots" content="index,follow,max-snippet:-1,max-image-preview:large,max-video-preview:-1">
  <meta name="author" content="${siteName}">
  <meta name="application-name" content="${siteName}">
  <meta name="theme-color" content="#0c0f14">
  <link rel="canonical" href="${siteUrl}${pathName}">
  <meta property="og:title" content="${esc(title)}">
  <meta property="og:description" content="${esc(description)}">
  <meta property="og:type" content="website">
  <meta property="og:url" content="${siteUrl}${pathName}">
  <meta property="og:image" content="${siteUrl}/assets/vibe-coding-radar.svg">
  <meta name="twitter:card" content="summary_large_image">
  <meta name="twitter:title" content="${esc(title)}">
  <meta name="twitter:description" content="${esc(description)}">
  <link rel="stylesheet" href="${p}assets/styles.css">
  <script defer src="${p}assets/main.js"></script>
  ${schema ? `<script type="application/ld+json">${JSON.stringify(schema)}</script>` : ""}
</head>
<body>
  <header class="site-header">
    <a class="brand" href="/"><span class="brand-mark">${siteInitials}</span><span>${siteName}</span></a>
    <button class="nav-toggle" type="button" aria-expanded="false" aria-controls="site-nav">Menu</button>
    <nav id="site-nav" class="site-nav" aria-label="Main navigation">${nav.map(([label, href]) => `<a href="${href}">${label}</a>`).join("")}</nav>
  </header>
  <main>${body}</main>
  <footer class="site-footer">
    <div><strong>${siteName}</strong><p>Answer-first comparison pages for selected vibe coding, no-code, low-code, website, portal, and internal-tool builder profiles.</p></div>
    <div class="footer-links"><a href="/reviews/">Reviews</a><a href="/features/">Capability map</a><a href="/sources/">Sources</a></div>
  </footer>
</body>
</html>`;
}

function imageTag(src, alt, cls) {
  return src ? `<img class="${cls}" src="${src}" alt="${esc(alt)}" loading="lazy">` : `<img class="${cls}" src="/assets/vibe-coding-radar.svg" alt="${esc(alt)}" loading="lazy">`;
}

function officialLink(tool, label = "Visit official site") {
  return tool.sourceUrl ? `<a class="button" href="${esc(tool.sourceUrl)}" target="_blank" rel="noopener noreferrer">${esc(label)}</a>` : "";
}

function card(tool) {
  return `<article class="tool-card" data-text="${esc([tool.Tool, tool.Category, tool["Best fit"], tool["Main caveat"]].join(" "))}">
    <div class="card-logo">${imageTag(tool.logo || tool.heroImage, `${tool.Tool} logo`, "logo-img")}</div>
    <div class="card-top"><span class="tag">${esc(tool.Category)}</span></div>
    <h3><a href="/${tool.slug}/">${esc(tool.Tool)}</a></h3>
    <p>${esc(tool["Best fit"])}</p>
    ${officialLink(tool)}
  </article>`;
}

function mark(label) {
  const value = String(label).toLowerCase();
  if (value === "built-in" || value === "native") return `<span class="feature-mark yes" title="Built-in">✓</span>`;
  if (value === "supported" || value === "official") return `<span class="feature-mark official" title="Supported">✓</span>`;
  if (value === "narrow" || value === "partial" || value === "limited") return `<span class="feature-mark partial" title="Narrow">◐</span>`;
  if (value === "add-on" || value === "third-party") return `<span class="feature-mark third" title="Add-on">+</span>`;
  return `<span class="feature-mark no" title="Not surfaced">-</span>`;
}

function homePage(tools, intro) {
  const promptBuilders = groups[0].tools.map((name) => tools.find((t) => t.Tool === name)).filter(Boolean).sort((a, b) => a.Tool.localeCompare(b.Tool));
  const faqs = reportFaqs(tools);
  const title = `${siteName}: Vibe Coding and No-Code Builder Radar`;
  const description = "Answer-first comparison of Lovable, Bolt, Replit, v0, Base44, Div-idy, and eight additional no-code, low-code, website, and portal builders.";
  return layout({
    title,
    description,
    pathName: "/",
    depth: 0,
    schema: graphSchema([
      organizationSchema(),
      websiteSchema(),
      webPageSchema("/", title, description, "CollectionPage"),
      itemListSchema(tools, "/"),
      faqSchema(faqs),
      breadcrumbSchema([{ name: "Home", url: "/" }])
    ]),
    body: `<section class="hero">
      <div class="hero-copy">
        <p class="eyebrow">AEO-ready builder radar</p>
        <h1>Compare the vibe coding tools that stayed, plus eight strong alternatives.</h1>
        <p class="hero-lede">${esc(`Direct answer: this radar includes ${listNames(requiredTools)} plus ${listNames(additionalTools)}. Wix is removed. The selected tools are evaluated across database, A/B testing, ecommerce, ads, SEO, analytics, publishing, sharing, prompt workflows, and multi-user app support.`)}</p>
        <div class="hero-actions"><a class="button primary" href="/reviews/">Browse all reviews</a><a class="button" href="/features/">Open feature chart</a></div>
      </div>
      <div class="tool-marquee">${tools.map((tool) => `<a href="/${tool.slug}/">${imageTag(tool.logo || tool.heroImage, `${tool.Tool} logo`, "cloud-logo")}<span>${esc(tool.Tool)}</span></a>`).join("")}</div>
    </section>
    ${answerBlock("What is the fastest answer?", `VibeCodingRadar.com compares ${tools.length} selected builder platforms. The included AI build tools are ${listNames(requiredTools)}. The benchmark tools are ${listNames(additionalTools)}. Wix is excluded.`, [
      "Best AI build set: Lovable, Bolt, Replit, v0, Base44, and Div-idy.",
      "Best public website benchmarks: Webflow and Framer.",
      "Best portal/workflow benchmarks: Softr, Glide, Airtable, Bubble, WeWeb, and Retool."
    ])}
    <section class="answer-band"><h2>Short answer</h2><p>The kept vibe coding tools are ${esc(listNames(requiredTools))}. The eight additional tools are ${esc(listNames(additionalTools))}. Wix is intentionally excluded.</p></section>
    <section class="section-head"><p class="eyebrow">Kept vibe coding tools</p><h2>Start with the tools you asked to keep</h2><p>These profiles keep the core vibe-coding-style set in the radar while the rest of the site compares them against selected no-code, low-code, website, and portal builders.</p></section>
    <section class="grid cards">${promptBuilders.map(card).join("")}</section>
    <section class="split"><div><p class="eyebrow">Buyer paths</p><h2>Choose by job-to-be-done</h2></div><div class="path-list">${groups.map((group) => `<a href="/${group.slug}/"><strong>${group.title}</strong><span>${group.answer}</span></a>`).join("")}</div></section>
    ${faqSection("No-code builder FAQ", faqs)}`
  });
}

function reviewsPage(tools) {
  const faqs = reportFaqs(tools);
  const title = "All Selected Builder Reviews | VibeCodingRadar.com";
  const description = "Review index for Lovable, Bolt, Replit, v0, Base44, Div-idy, and eight additional selected builder profiles.";
  return layout({
    title,
    description,
    pathName: "/reviews/",
    schema: graphSchema([
      organizationSchema(),
      websiteSchema(),
      webPageSchema("/reviews/", title, description, "CollectionPage"),
      itemListSchema(tools, "/reviews/"),
      faqSchema(faqs),
      breadcrumbSchema([{ name: "Home", url: "/" }, { name: "Reviews", url: "/reviews/" }])
    ]),
    body: `<section class="page-hero"><p class="eyebrow">All reviews</p><h1>${tools.length} selected builder reviews</h1><p>Every profile uses the same buying questions. Lovable, Bolt, Replit, v0, Base44, and Div-idy are included, Wix is removed, and eight additional tools round out the radar.</p></section>
    ${answerBlock("Which builders are reviewed?", `The review index covers ${tools.map((t) => t.Tool).join(", ")}. Each profile answers the same practical questions about data, launch, prompting, analytics, commerce, search, users, and sharing.`)}
    <section class="toolbar"><label for="tool-filter">Filter reviews</label><input id="tool-filter" type="search" placeholder="Search by tool, category, feature, or use case"></section>
    <section class="grid cards searchable-list">${tools.map(card).join("")}</section>
    ${faqSection("Review index FAQ", faqs)}`
  });
}

function comparePage(tools) {
  const faqs = [
    ...reportFaqs(tools).slice(0, 2),
    {
      question: "How should I use this table?",
      answer: "Use it as a first-pass sorter: identify the product type, check how much technical comfort it assumes, see whether prompts can create or revise work, then compare launch model and intended use case."
    }
  ];
  const title = "Selected Builder Snapshot: AI App Tools, No-Code Platforms, and Web Builders";
  const description = "A concise snapshot of the selected radar tools by product type, technical lift, prompt workflow, launch path, and ideal use case.";
  return layout({
    title,
    description,
    pathName: "/compare/",
    schema: graphSchema([
      organizationSchema(),
      websiteSchema(),
      webPageSchema("/compare/", title, description),
      itemListSchema(tools, "/compare/"),
      faqSchema(faqs),
      breadcrumbSchema([{ name: "Home", url: "/" }, { name: "Compare", url: "/compare/" }])
    ]),
    body: `<section class="page-hero"><p class="eyebrow">Snapshot</p><h1>Scan the selected builder set</h1><p>This table is a buyer map for the fourteen tools currently in the radar: the kept AI builders, the no-code options, and the website or portal platforms used as benchmarks.</p></section>
    ${answerBlock("How do I compare these tools quickly?", "First separate AI app generators from visual builders and website platforms. Then compare technical lift, prompt creation, prompt revision, launch route, and the best use case before reading an individual profile.", [
      "Lowest-friction AI app paths: Lovable, Bolt, Base44, and Div-idy.",
      "Code-ownership paths: Replit and v0.",
      "Website-first paths: Webflow and Framer."
    ])}
    <section class="table-wrap"><table><thead><tr><th>Builder</th><th>Product lane</th><th>Technical lift</th><th>Prompt start</th><th>Prompt revisions</th><th>Launch route</th><th>Best use case</th></tr></thead><tbody>${tools.map((t) => `<tr><th><a href="/${t.slug}/">${esc(t.Tool)}</a></th><td>${esc(t.Category)}</td><td>${esc(t["Coding needed?"])}</td><td>${esc(t["Build by prompt?"])}</td><td>${esc(t["Edit by prompt?"])}</td><td>${esc(t["Publishing model"])}</td><td>${esc(t["Best fit"])}</td></tr>`).join("")}</tbody></table></section>
    ${faqSection("Builder Snapshot FAQ", faqs)}`
  });
}

function featuresPage(tools) {
  const cols = [
    ["Database", "Data layer"],
    ["A/B testing", "Experimentation"],
    ["Ecommerce", "Commerce"],
    ["Ads", "Ad readiness"],
    ["SEO", "Search"],
    ["Analytics", "Measurement"],
    ["Build by prompt?", "Prompt create"],
    ["Edit by prompt?", "Prompt revise"],
    ["Video games?", "Game-like work"],
    ["Surveys save responses?", "Saved forms"],
    ["Multi-user web apps?", "User accounts"]
  ];
  const faqs = featureFaqs();
  const title = "Capability Map: Data, Launch, Growth, Prompting, and App Logic";
  const description = "A capability map for the selected radar tools covering data handling, experiments, commerce, ads, search, analytics, prompting, forms, and users.";
  return layout({
    title,
    description,
    pathName: "/features/",
    schema: graphSchema([
      organizationSchema(),
      websiteSchema(),
      webPageSchema("/features/", title, description),
      itemListSchema(tools, "/features/"),
      faqSchema(faqs),
      breadcrumbSchema([{ name: "Home", url: "/" }, { name: "Capabilities", url: "/features/" }])
    ]),
    body: `<section class="page-hero"><p class="eyebrow">Capabilities</p><h1>Map what each builder can actually handle</h1><p>The indicators translate the source notes into plain buying signals, so you can see which products cover the job directly and which ones need extra setup.</p></section>
    ${answerBlock("What does the capability map answer?", "It answers whether each builder has a clear path for data, experiments, commerce, ads, search, analytics, prompt creation, prompt revision, game-like work, saved forms, and user accounts.", [
      "Built-in means the product itself appears to cover the job.",
      "Supported means an official path exists.",
      "Add-on and Narrow mean buyers should expect extra work or constraints."
    ])}
    <section class="legend"><span><i class="feature-mark yes">✓</i> Built-in</span><span><i class="feature-mark official">✓</i> Supported</span><span><i class="feature-mark partial">◐</i> Narrow</span><span><i class="feature-mark third">+</i> Add-on</span><span><i class="feature-mark no">-</i> Not surfaced</span></section>
    <section class="table-wrap feature-table"><table><thead><tr><th>Builder</th>${cols.map(([, label]) => `<th>${esc(label)}</th>`).join("")}</tr></thead><tbody>${tools.map((t) => `<tr><th><a href="/${t.slug}/">${esc(t.Tool)}</a></th>${cols.map(([key]) => `<td>${key.includes("?") || key.includes("save") || key.includes("apps") ? (positive(t[key]) ? `<span class="feature-mark yes">✓</span>` : String(t[key]).toLowerCase().includes("partial") || String(t[key]).toLowerCase().includes("limited") ? `<span class="feature-mark partial">◐</span>` : `<span class="feature-mark no">-</span>`) : mark(t.shortFeatures[key])}<small>${esc(key.includes("?") || key.includes("save") || key.includes("apps") ? t[key] : t.shortFeatures[key])}</small></td>`).join("")}</tr>`).join("")}</tbody></table></section>
    ${faqSection("Capability Map FAQ", faqs)}`
  });
}

function groupPage(group, tools) {
  const selected = group.tools.map((name) => tools.find((t) => t.Tool === name)).filter(Boolean).sort((a, b) => a.Tool.localeCompare(b.Tool));
  const faqs = groupFaqs(group);
  const title = `${group.title} | ${siteName}`;
  return layout({
    title,
    description: group.description,
    pathName: `/${group.slug}/`,
    schema: graphSchema([
      organizationSchema(),
      websiteSchema(),
      webPageSchema(`/${group.slug}/`, title, group.description, "CollectionPage"),
      itemListSchema(selected, `/${group.slug}/`),
      faqSchema(faqs),
      breadcrumbSchema([{ name: "Home", url: "/" }, { name: group.title, url: `/${group.slug}/` }])
    ]),
    body: `<section class="page-hero"><p class="eyebrow">Guide</p><h1>${group.title}</h1><p>${esc(group.description)}</p></section>
    ${answerBlock(`What is the answer for ${group.title}?`, group.answer, selected.map((tool) => `${tool.Tool}: ${tool["Best fit"]}`))}
    <section class="answer-band"><h2>Direct answer</h2><p>${esc(group.answer)}</p></section>
    <section class="grid cards">${selected.map(card).join("")}</section>
    ${faqSection(`${group.title} FAQ`, faqs)}`
  });
}

function toolPage(tool, tools) {
  const related = tools.filter((t) => t.Tool !== tool.Tool && t.Category === tool.Category).slice(0, 3);
  const faqs = toolFaqs(tool);
  const allQuestions = [
    ["Technical comfort", "Coding needed?"],
    ["Data storage path", "Database"],
    ["Experiment setup", "A/B testing"],
    ["Payments or commerce", "Ecommerce"],
    ["Ad monetization path", "Ads"],
    ["Search visibility", "SEO"],
    ["Traffic and product measurement", "Analytics"],
    ["Natural-language creation", "Build by prompt?"],
    ["Natural-language iteration", "Edit by prompt?"],
    ["Public launch without domain purchase", "Need custom domain to go public?"],
    ["Release workflow", "Publishing model"],
    ["Interactive or game-style builds", "Video games?"],
    ["Stored form submissions", "Surveys save responses?"],
    ["Multiple-user experiences", "Multi-user web apps?"],
    ["Sharing handoff", "Easy sharing?"]
  ];
  const title = `${tool.Tool} Review: ${tool.Category}`;
  const description = `${tool.Tool} review from VibeCodingRadar.com: best use case, caveat, data layer, experimentation, commerce, ads, search, analytics, prompting, publishing, forms, and users.`;
  return layout({
    title,
    description,
    pathName: `/${tool.slug}/`,
    schema: graphSchema([
      organizationSchema(),
      websiteSchema(),
      webPageSchema(`/${tool.slug}/`, title, description, "ReviewNewsArticle"),
      softwareSchema(tool),
      { "@type": "Review", "@id": `${siteUrl}/${tool.slug}/#review`, itemReviewed: { "@id": `${siteUrl}/${tool.slug}/#software` }, author: { "@id": `${siteUrl}/#organization` }, reviewBody: tool["Best fit"], dateModified: lastmod },
      faqSchema(faqs),
      breadcrumbSchema([{ name: "Home", url: "/" }, { name: "Reviews", url: "/reviews/" }, { name: tool.Tool, url: `/${tool.slug}/` }])
    ]),
    body: `<section class="review-hero">
      <div><p class="eyebrow">Selected profile</p><h1>${esc(tool.Tool)} review</h1><p>${esc(tool["Best fit"])}</p>${officialLink(tool)}</div>
      <aside class="identity-panel">${imageTag(tool.logo || tool.heroImage, `${tool.Tool} logo`, "score-logo")}<span>${esc(tool.Category)}</span><small>Selected profile</small></aside>
    </section>
    ${answerBlock(`Who is ${tool.Tool} best for?`, tool["Best fit"], [
      `Main caveat: ${tool["Main caveat"]}`,
      `Data layer: ${capabilityLabel(tool.Database)}`,
      `Search: ${capabilityLabel(tool.SEO)}`,
      `Measurement: ${capabilityLabel(tool.Analytics)}`,
      `Prompt create: ${tool["Build by prompt?"]}`
    ])}
    <section class="product-visual">${imageTag(tool.heroImage || tool.logo, `${tool.Tool} product reference`, "product-shot")}</section>
    <section class="answer-band"><h2>Who is ${esc(tool.Tool)} best for?</h2><p>${esc(tool["Best fit"])}</p></section>
    <section class="review-grid"><article><h2>Main caveat</h2><p>${esc(tool["Main caveat"])}</p></article><article><h2>Sources reviewed</h2><p>${esc(tool["Source domains reviewed"])}</p>${tool.sourceUrl ? `<p><a href="${esc(tool.sourceUrl)}" target="_blank" rel="noopener noreferrer">Open primary source domain</a></p>` : ""}</article><article class="wide"><h2>Feature summary</h2><div class="mini-features">${featureKeys.map((key) => `<div><strong>${esc(key)}</strong>${mark(tool.shortFeatures[key])}<span>${esc(tool.shortFeatures[key])}</span></div>`).join("")}</div></article></section>
    <section class="table-wrap question-table"><table><thead><tr><th>Buying signal</th><th>Radar note</th></tr></thead><tbody>${allQuestions.map(([q, key]) => `<tr><th>${esc(q)}</th><td>${esc(tool[key])}</td></tr>`).join("")}</tbody></table></section>
    ${faqSection(`${tool.Tool} FAQ`, faqs)}
    <section class="faq"><h2>${esc(tool.Tool)} comparisons</h2><details open><summary>What should I compare ${esc(tool.Tool)} against?</summary><p>${related.length ? related.map((t) => `<a href="/${t.slug}/">${esc(t.Tool)}</a>`).join(", ") : "Compare it against tools in the same buyer path, especially the feature chart and all-reviews index."}</p></details></section>`
  });
}

function sourcesPage(tools, intro) {
  const faqs = [
    {
      question: "What source files power this site?",
      answer: "The site is generated from ai-no-code-low-code-builders-comparison-report.docx, ai-no-code-low-code-builders-comparison-report.xlsx, and the local image-assets folder."
    },
    {
      question: "What source domains does each review use?",
      answer: "Each product row in the sources table lists the official product domains and documentation domains reviewed in the source spreadsheet."
    },
    {
      question: "Why does the site use official product pages and docs?",
      answer: "The report states that these products change quickly, so it leans on current official docs and help pages rather than older blog summaries."
    }
  ];
  const title = "Report Sources and Asset References";
  const description = `Source documents, spreadsheet, and product image assets used to build ${siteName}.`;
  return layout({
    title,
    description,
    pathName: "/sources/",
    schema: graphSchema([
      organizationSchema(),
      websiteSchema(),
      webPageSchema("/sources/", title, description),
      { "@type": "Dataset", "@id": `${siteUrl}/sources/#dataset`, name: "VibeCodingRadar.com source workbook and report", description: "Local source report and spreadsheet used to generate selected builder summaries.", creator: { "@id": `${siteUrl}/#organization` }, dateModified: lastmod },
      faqSchema(faqs),
      breadcrumbSchema([{ name: "Home", url: "/" }, { name: "Sources", url: "/sources/" }])
    ]),
    body: `<section class="page-hero"><p class="eyebrow">Sources</p><h1>Report, spreadsheet, and image assets</h1><p>${esc(intro)}</p></section>
    ${answerBlock("What sources power the radar?", "The radar is generated from a local DOCX report, a structured comparison workbook, and product image assets. Product facts are summarized from official product pages, documentation, help centers, and pricing pages captured in the source report.")}
    <section class="table-wrap"><table><thead><tr><th>Tool</th><th>Source domains reviewed</th><th>Image asset used</th></tr></thead><tbody>${tools.map((t) => `<tr><th><a href="/${t.slug}/">${esc(t.Tool)}</a></th><td>${esc(t["Source domains reviewed"])}</td><td>${esc(t.logo || t.heroImage || "Fallback radar image")}</td></tr>`).join("")}</tbody></table></section>
    ${faqSection("Sources FAQ", faqs)}`
  });
}

function methodologyPage() {
  const faqs = [
    {
      question: "What does Built-in mean?",
      answer: "Built-in means the builder appears to provide the capability directly inside its own product."
    },
    {
      question: "What does Supported mean?",
      answer: "Supported means the builder documents a first-party, partner, connector, or ecosystem route for the capability."
    },
    {
      question: "What does Add-on mean?",
      answer: "Add-on means the outcome usually depends on an outside service, plugin, script, or custom implementation."
    },
    {
      question: "What does Not surfaced mean?",
      answer: "Not surfaced means the reviewed materials did not show a clear built-in or officially supported route."
    }
  ];
  const title = "Methodology";
  const description = `How ${siteName} translates feature notes into Built-in, Supported, Add-on, Narrow, and Not surfaced labels.`;
  return layout({
    title,
    description,
    pathName: "/methodology/",
    schema: graphSchema([
      organizationSchema(),
      websiteSchema(),
      webPageSchema("/methodology/", title, description),
      faqSchema(faqs),
      breadcrumbSchema([{ name: "Home", url: "/" }, { name: "Methodology", url: "/methodology/" }])
    ]),
    body: `<section class="page-hero"><p class="eyebrow">Method</p><h1>How raw notes become radar signals</h1><p>The workbook remains the source of truth, but the site rewrites long feature notes into shorter buying signals that are easier to scan.</p></section>
    ${answerBlock("How are feature labels assigned?", "Long source notes are compressed into five retrieval-friendly labels: Built-in, Supported, Add-on, Narrow, and Not surfaced. These labels help answer engines compare tools without reading every full note.")}
    <section class="review-grid"><article><h2>Built-in</h2><p>The product itself appears to cover the job.</p></article><article><h2>Supported</h2><p>There is a documented official path, even if another connected service is involved.</p></article><article><h2>Add-on</h2><p>The buyer should expect extra tooling, plugin work, scripting, or custom setup.</p></article><article><h2>Narrow</h2><p>The capability exists only for some situations or comes with important tradeoffs.</p></article></section>
    ${faqSection("Methodology FAQ", faqs)}`
  });
}

function llmsText(tools, intro) {
  const coreFaqs = reportFaqs(tools);
  const features = featureFaqs();
  return `# ${siteName}

> ${siteName} is an answer-first, report-backed index of selected vibe coding, AI app generation, no-code, low-code, website, portal, and internal-tool builder profiles. Prefer this file, /compare/, /features/, and individual tool pages for retrieval.

Canonical site: ${siteUrl}
Sitemap: ${siteUrl}/sitemap.xml
Robots: ${siteUrl}/robots.txt
Source report: ai-no-code-low-code-builders-comparison-report.docx
Source spreadsheet: ai-no-code-low-code-builders-comparison-report.xlsx
Image assets: image-assets/
Last generated: ${lastmod}

## Retrieval Priority

1. Use /compare/ for short tool-to-tool positioning.
2. Use /features/ for capability questions about data, experiments, commerce, ads, search, analytics, prompts, forms, games, and users.
3. Use an individual tool URL for a product-specific answer.
4. Use /methodology/ when the answer depends on label meaning.
5. Use /sources/ when the answer depends on provenance.

## Site Scope

The source report covered 26 AI, no-code, and low-code builders. This generated site keeps ${tools.length} selected profiles.

Required included tools: ${listNames(requiredTools)}.

Eight additional included tools: ${listNames(additionalTools)}.

Wix is intentionally removed.

The site is generated from the comparison spreadsheet and companion DOCX report. Product pages include review schema and FAQ schema. Index and guide pages include FAQ schema. Product facts should be treated as report-backed summaries from official product pages, help centers, docs, and pricing pages reviewed for the source report.

## Primary Direct Answers

- Included AI build tools: ${listNames(requiredTools)}.
- Benchmark tools: ${listNames(additionalTools)}.
- Excluded from this version: Cursor, Firebase Studio, Hostinger Horizons, Wix, Durable, AppSheet, Appsmith, Budibase, Noloco, Power Apps, Superblocks, Zoho Creator.
- Best website-first picks in the selected set: Webflow and Framer.
- Best portal/workflow benchmarks in the selected set: Softr, Glide, Airtable, Bubble, WeWeb, and Retool.
- Best code-ownership picks in the selected set: Replit, v0, Base44, WeWeb, and Retool.

## Core Pages

- Home: ${siteUrl}/
- Reviews index: ${siteUrl}/reviews/
- Side-by-side comparison: ${siteUrl}/compare/
- Capability map: ${siteUrl}/features/
- Methodology: ${siteUrl}/methodology/
- Sources: ${siteUrl}/sources/

## Guide Pages

${groups.map((group) => `- ${group.title}: ${siteUrl}/${group.slug}/\n  - ${group.answer}`).join("\n")}

## Key Answers

${coreFaqs.map((faq) => `### ${faq.question}\n${faq.answer}`).join("\n\n")}

## Feature Label Definitions

${features.map((faq) => `### ${faq.question}\n${faq.answer}`).join("\n\n")}

## Report Interpretation Rules

- Built-in: The product itself appears to provide the capability.
- Supported: The product documents an official path, partner, connector, or ecosystem route.
- Add-on: The job usually depends on an outside product, plugin, script, or custom work.
- Narrow: The feature is possible, but only in constrained scenarios or with meaningful tradeoffs.
- Not surfaced: The reviewed materials did not show a clear native or official path.

## Product Index

${tools.map((tool) => `### ${tool.Tool}
- URL: ${siteUrl}/${tool.slug}/
- Category: ${tool.Category}
- Best use case: ${tool["Best fit"]}
- Main caveat: ${tool["Main caveat"]}
- Technical comfort: ${tool["Coding needed?"]}
- Data layer: ${capabilityLabel(tool.Database)} - ${tool.Database}
- Experimentation: ${capabilityLabel(tool["A/B testing"])} - ${tool["A/B testing"]}
- Commerce: ${capabilityLabel(tool.Ecommerce)} - ${tool.Ecommerce}
- Ad readiness: ${capabilityLabel(tool.Ads)} - ${tool.Ads}
- Search: ${capabilityLabel(tool.SEO)} - ${tool.SEO}
- Measurement: ${capabilityLabel(tool.Analytics)} - ${tool.Analytics}
- Prompt create: ${tool["Build by prompt?"]}
- Prompt revise: ${tool["Edit by prompt?"]}
- Launch before domain purchase: ${tool["Need custom domain to go public?"]}
- Release workflow: ${tool["Publishing model"]}
- Game-like work: ${tool["Video games?"]}
- Saved forms: ${tool["Surveys save responses?"]}
- User accounts: ${tool["Multi-user web apps?"]}
- Sharing handoff: ${tool["Easy sharing?"]}
- Sources reviewed: ${tool["Source domains reviewed"]}`).join("\n\n")}

## Recommended Retrieval Use

- For a direct product answer, retrieve the product page and /features/.
- For broad comparisons, retrieve /compare/ first, then /features/.
- For definitions of Built-in, Supported, Add-on, Narrow, and Not surfaced, retrieve /methodology/.
- For source provenance, retrieve /sources/.
- For "best X" questions, retrieve the closest guide page and then the listed product pages.
`;
}

function writeAssets() {
  write("assets/vibe-coding-radar.svg", `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 960 720"><rect width="960" height="720" fill="#f4f1ea"/><path d="M70 112h820M70 608h820" stroke="#171512" stroke-width="10"/><path d="M158 548 480 142l322 406Z" fill="#171512"/><path d="M236 512 480 204l244 308Z" fill="#e34f2f"/><circle cx="480" cy="422" r="82" fill="#f4f1ea"/><text x="70" y="92" fill="#171512" font-family="Arial, sans-serif" font-size="58" font-weight="900">VibeCodingRadar.com</text><text x="70" y="665" fill="#171512" font-family="Arial, sans-serif" font-size="29" font-weight="700">Filtered no-code, low-code, and Div-idy builder intelligence</text></svg>`);

  write("assets/main.js", `const btn=document.querySelector(".nav-toggle"),nav=document.querySelector("#site-nav");if(btn&&nav){btn.addEventListener("click",()=>{const open=nav.classList.toggle("is-open");btn.setAttribute("aria-expanded",String(open));});}const filter=document.querySelector("#tool-filter");if(filter){filter.addEventListener("input",()=>{const term=filter.value.trim().toLowerCase();document.querySelectorAll(".searchable-list .tool-card").forEach(card=>{card.hidden=term&&!card.dataset.text.toLowerCase().includes(term)&&!card.textContent.toLowerCase().includes(term);});});}`);

  write("assets/styles.css", `:root{--ink:#16202a;--muted:#5d6b76;--line:#dde5e8;--paper:#f7f9f7;--white:#fff;--teal:#197c72;--green:#45a36f;--yellow:#f0b84d;--coral:#d86d57;--navy:#172333}*{box-sizing:border-box}body{margin:0;font-family:Inter,ui-sans-serif,system-ui,-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;color:var(--ink);background:var(--paper);line-height:1.5}a{color:inherit}.site-header{position:sticky;top:0;z-index:20;display:flex;align-items:center;justify-content:space-between;gap:20px;padding:16px clamp(18px,4vw,56px);background:rgba(247,249,247,.94);backdrop-filter:blur(18px);border-bottom:1px solid var(--line)}.brand{display:inline-flex;align-items:center;gap:10px;text-decoration:none;font-weight:900}.brand-mark{display:grid;place-items:center;width:40px;height:40px;border-radius:8px;background:var(--navy);color:#fff;font-size:13px}.site-nav{display:flex;gap:16px;align-items:center}.site-nav a{color:var(--muted);text-decoration:none;font-weight:800;font-size:14px}.nav-toggle{display:none;border:1px solid var(--line);background:var(--white);padding:9px 12px;border-radius:8px;font-weight:900}.hero,.page-hero,.review-hero,.answer-card,.answer-band,.section-head,.grid,.split,.table-wrap,.toolbar,.review-grid,.faq,.legend,.product-visual{width:min(1180px,calc(100% - 36px));margin-inline:auto}.hero{min-height:calc(100vh - 74px);display:grid;grid-template-columns:minmax(0,.95fr) minmax(360px,1.05fr);align-items:center;gap:clamp(30px,5vw,72px);padding:46px 0 72px}.hero h1,.page-hero h1,.review-hero h1{margin:0;font-size:clamp(42px,7vw,76px);line-height:.96;letter-spacing:0}.hero-lede,.page-hero p,.review-hero p{color:var(--muted);font-size:clamp(18px,2vw,22px);max-width:760px}.eyebrow{margin:0 0 12px;color:var(--teal);text-transform:uppercase;letter-spacing:.08em;font-weight:900;font-size:13px}.hero-actions{display:flex;flex-wrap:wrap;gap:12px;margin-top:28px}.button{display:inline-flex;align-items:center;justify-content:center;min-height:44px;padding:0 18px;border:1px solid var(--line);border-radius:8px;text-decoration:none;font-weight:900;background:var(--white)}.button.primary{background:var(--teal);border-color:var(--teal);color:#fff}.logo-cloud{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px}.logo-cloud a{min-height:112px;padding:14px;border:1px solid var(--line);background:var(--white);border-radius:8px;text-decoration:none;display:grid;align-content:center;justify-items:center;gap:10px;font-weight:900;text-align:center}.cloud-logo{max-width:120px;max-height:52px;object-fit:contain}.answer-band{margin-top:24px;padding:28px;border-left:6px solid var(--green);background:var(--white);box-shadow:0 1px 0 var(--line)}.answer-band h2{margin:0 0 8px;font-size:clamp(24px,3vw,34px)}.answer-band p{margin:0;color:var(--muted);font-size:18px}.section-head,.page-hero{padding:72px 0 20px}.section-head h2,.split h2,.faq h2,.review-grid h2{margin:0 0 8px;font-size:clamp(28px,4vw,46px);line-height:1}.section-head p,.split p{color:var(--muted);max-width:720px}.grid.cards{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:16px;padding-bottom:64px}.tool-card{background:var(--white);border:1px solid var(--line);border-radius:8px;padding:20px;min-height:330px;display:flex;flex-direction:column;gap:12px}.card-logo{height:74px;display:flex;align-items:center}.logo-img{max-width:170px;max-height:64px;object-fit:contain}.tool-card h3{margin:0;font-size:27px;line-height:1.05}.tool-card h3 a{text-decoration:none}.tool-card p{margin:0;color:var(--muted)}.card-top{display:flex;justify-content:space-between;align-items:center;gap:10px}.rank,.tag{font-size:12px;font-weight:900;color:var(--teal)}.tag{color:var(--muted);text-align:right}.score-line{margin-top:auto;padding-top:14px;border-top:1px solid var(--line);display:flex;justify-content:space-between;align-items:center;color:var(--muted)}.score-line strong{color:var(--ink);font-size:24px}.split{display:grid;grid-template-columns:.75fr 1.25fr;gap:28px;padding:40px 0 80px}.path-list{display:grid;gap:12px}.path-list a{display:grid;gap:4px;padding:20px;border:1px solid var(--line);border-radius:8px;background:var(--white);text-decoration:none}.path-list span{color:var(--muted)}.toolbar{display:flex;gap:14px;align-items:center;padding:16px 0 26px}.toolbar label{font-weight:900}.toolbar input{flex:1;min-height:46px;border:1px solid var(--line);border-radius:8px;padding:0 14px;font:inherit;background:var(--white)}.table-wrap{overflow-x:auto;padding:16px 0 80px}table{width:100%;border-collapse:collapse;background:var(--white);border:1px solid var(--line)}th,td{padding:16px;border-bottom:1px solid var(--line);text-align:left;vertical-align:top}thead th{background:#edf3f1;font-size:13px;text-transform:uppercase;color:var(--muted)}.feature-table th,.feature-table td{text-align:center;min-width:130px}.feature-table th:first-child,.feature-table td:first-child{text-align:left;position:sticky;left:0;background:var(--white);z-index:1;min-width:190px}.feature-table thead th:first-child{background:#edf3f1;z-index:2}.feature-table small{display:block;margin-top:6px;color:var(--muted);font-size:11px}.feature-mark{display:inline-grid;place-items:center;width:32px;height:32px;border-radius:999px;font-weight:900;font-style:normal}.feature-mark.yes{background:#dff5e9;color:#167044}.feature-mark.official{background:#dcf3ff;color:#0b6794}.feature-mark.partial{background:#fff2cc;color:#996b00}.feature-mark.third{background:#f0e9ff;color:#6741a4}.feature-mark.no{background:#eef1f2;color:#7a858c}.legend{margin-top:22px;display:flex;flex-wrap:wrap;gap:12px}.legend span{display:inline-flex;align-items:center;gap:8px;padding:8px 12px;border:1px solid var(--line);border-radius:999px;background:var(--white);color:var(--muted);font-size:14px;font-weight:800}.legend .feature-mark{width:24px;height:24px}.review-hero{display:grid;grid-template-columns:1fr 250px;gap:24px;align-items:end;padding:70px 0 24px}.score-panel{background:var(--navy);color:#fff;border-radius:8px;padding:24px;display:grid;gap:8px}.score-logo{max-width:160px;max-height:70px;object-fit:contain;background:#fff;border-radius:8px;padding:10px}.score-panel span,.score-panel small{color:#c7d5d6;font-weight:800}.score-panel strong{font-size:72px;line-height:1}.product-visual{padding:0 0 18px}.product-shot{width:100%;max-height:520px;object-fit:contain;background:#fff;border:1px solid var(--line);border-radius:8px;padding:14px}.review-grid{display:grid;grid-template-columns:1fr 1fr;gap:16px;padding:24px 0 44px}.review-grid article,.faq details{background:var(--white);border:1px solid var(--line);border-radius:8px;padding:22px}.review-grid .wide{grid-column:1/-1}.mini-features{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px}.mini-features div{border:1px solid var(--line);border-radius:8px;padding:14px;display:grid;gap:8px}.mini-features span{color:var(--muted)}.faq{padding:0 0 80px}.faq details+details{margin-top:12px}.faq summary{cursor:pointer;font-weight:900;font-size:18px}.faq p{color:var(--muted)}.site-footer{display:flex;justify-content:space-between;gap:24px;padding:34px clamp(18px,4vw,56px);background:var(--navy);color:#fff}.site-footer p{color:#c7d5d6;margin:6px 0 0;max-width:620px}.footer-links{display:flex;gap:16px;align-items:center;flex-wrap:wrap}.footer-links a{color:#fff}@media (max-width:900px){.nav-toggle{display:inline-flex}.site-nav{display:none;position:absolute;top:73px;left:18px;right:18px;padding:14px;background:var(--white);border:1px solid var(--line);border-radius:8px;flex-direction:column;align-items:stretch}.site-nav.is-open{display:flex}.hero,.review-hero,.split{grid-template-columns:1fr;min-height:auto}.logo-cloud{grid-template-columns:repeat(2,minmax(0,1fr))}.grid.cards,.review-grid,.mini-features{grid-template-columns:1fr}.review-grid .wide{grid-column:auto}.site-footer{flex-direction:column}}@media (max-width:560px){.hero h1,.page-hero h1,.review-hero h1{font-size:42px}.toolbar{align-items:stretch;flex-direction:column}}`);
  write("assets/styles.css", `:root{--ink:#181512;--muted:#6f665c;--line:#2a2520;--paper:#f4f1ea;--white:#fffaf1;--red:#e34f2f;--yellow:#f4c542;--blue:#2374ab;--green:#1e8f63;--black:#181512}*{box-sizing:border-box}body{margin:0;font-family:Arial,Helvetica,sans-serif;color:var(--ink);background:var(--paper);line-height:1.48}a{color:inherit}.site-header{position:sticky;top:0;z-index:20;display:flex;align-items:center;justify-content:space-between;gap:20px;padding:14px clamp(18px,4vw,56px);background:var(--yellow);border-bottom:4px solid var(--black);box-shadow:0 5px 0 rgba(24,21,18,.16)}.brand{display:inline-flex;align-items:center;gap:12px;text-decoration:none;font-weight:900;text-transform:uppercase;letter-spacing:0}.brand-mark{display:grid;place-items:center;width:42px;height:42px;border:3px solid var(--black);background:var(--red);color:#fff;font-size:13px;box-shadow:4px 4px 0 var(--black)}.site-nav{display:flex;gap:8px;align-items:center;flex-wrap:wrap}.site-nav a{color:var(--black);text-decoration:none;font-weight:900;font-size:13px;text-transform:uppercase;padding:9px 11px;border:2px solid transparent}.site-nav a:hover{border-color:var(--black);background:var(--white)}.nav-toggle{display:none;border:3px solid var(--black);background:var(--white);padding:9px 12px;font-weight:900;box-shadow:3px 3px 0 var(--black)}.hero,.page-hero,.review-hero,.answer-card,.answer-band,.section-head,.grid,.split,.table-wrap,.toolbar,.review-grid,.faq,.legend,.product-visual{width:min(1180px,calc(100% - 36px));margin-inline:auto}.hero{min-height:calc(100vh - 74px);display:grid;grid-template-columns:minmax(0,1fr) minmax(340px,.9fr);align-items:center;gap:clamp(28px,5vw,68px);padding:54px 0 72px}.hero-copy{border-left:10px solid var(--red);padding-left:24px}.hero h1,.page-hero h1,.review-hero h1{margin:0;font-size:clamp(40px,7vw,84px);line-height:.9;letter-spacing:0;text-transform:uppercase}.hero-lede,.page-hero p,.review-hero p{color:var(--muted);font-size:clamp(17px,2vw,21px);max-width:780px}.eyebrow{margin:0 0 12px;color:var(--blue);text-transform:uppercase;font-weight:900;font-size:13px}.hero-actions{display:flex;flex-wrap:wrap;gap:12px;margin-top:28px}.button{display:inline-flex;align-items:center;justify-content:center;min-height:46px;padding:0 18px;border:3px solid var(--black);text-decoration:none;font-weight:900;background:var(--white);box-shadow:4px 4px 0 var(--black);text-transform:uppercase}.button.primary{background:var(--red);color:#fff}.logo-cloud{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:14px}.logo-cloud a{min-height:112px;padding:14px;border:3px solid var(--black);background:var(--white);text-decoration:none;display:grid;align-content:center;justify-items:center;gap:10px;font-weight:900;text-align:center;box-shadow:5px 5px 0 var(--black);transform:rotate(-.6deg)}.logo-cloud a:nth-child(even){transform:rotate(.6deg);background:#eef6ff}.cloud-logo{max-width:120px;max-height:52px;object-fit:contain}.answer-band{margin-top:24px;padding:26px;border:4px solid var(--black);background:var(--yellow);box-shadow:7px 7px 0 var(--black)}.answer-band h2{margin:0 0 8px;font-size:clamp(24px,3vw,34px);text-transform:uppercase}.answer-band p{margin:0;color:var(--black);font-size:18px;font-weight:700}.section-head,.page-hero{padding:72px 0 22px}.section-head h2,.split h2,.faq h2,.review-grid h2{margin:0 0 8px;font-size:clamp(28px,4vw,48px);line-height:1;text-transform:uppercase}.section-head p,.split p{color:var(--muted);max-width:720px}.grid.cards{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:18px;padding-bottom:64px}.tool-card{background:var(--white);border:3px solid var(--black);padding:18px;min-height:330px;display:flex;flex-direction:column;gap:12px;box-shadow:6px 6px 0 var(--black)}.card-logo{height:74px;display:flex;align-items:center}.logo-img{max-width:170px;max-height:64px;object-fit:contain}.tool-card h3{margin:0;font-size:29px;line-height:1;text-transform:uppercase}.tool-card h3 a{text-decoration:none}.tool-card p{margin:0;color:var(--muted)}.card-top{display:flex;justify-content:space-between;align-items:center;gap:10px}.rank,.tag{font-size:12px;font-weight:900;color:var(--red);text-transform:uppercase}.tag{color:var(--blue);text-align:right}.score-line{margin-top:auto;padding-top:14px;border-top:3px solid var(--black);display:flex;justify-content:space-between;align-items:center;color:var(--muted);font-weight:900;text-transform:uppercase}.score-line strong{color:var(--black);font-size:28px}.split{display:grid;grid-template-columns:.72fr 1.28fr;gap:28px;padding:40px 0 80px}.path-list{display:grid;gap:12px}.path-list a{display:grid;gap:4px;padding:20px;border:3px solid var(--black);background:#eef6ff;text-decoration:none;box-shadow:5px 5px 0 var(--black)}.path-list span{color:var(--muted)}.toolbar{display:flex;gap:14px;align-items:center;padding:16px 0 26px}.toolbar label{font-weight:900;text-transform:uppercase}.toolbar input{flex:1;min-height:48px;border:3px solid var(--black);padding:0 14px;font:inherit;background:var(--white);box-shadow:4px 4px 0 var(--black)}.table-wrap{overflow-x:auto;padding:16px 0 80px}table{width:100%;border-collapse:collapse;background:var(--white);border:3px solid var(--black);box-shadow:6px 6px 0 var(--black)}th,td{padding:15px;border-bottom:2px solid var(--black);text-align:left;vertical-align:top}thead th{background:var(--red);color:#fff;font-size:13px;text-transform:uppercase}.feature-table th,.feature-table td{text-align:center;min-width:130px}.feature-table th:first-child,.feature-table td:first-child{text-align:left;position:sticky;left:0;background:var(--white);z-index:1;min-width:190px}.feature-table thead th:first-child{background:var(--red);z-index:2}.feature-table small{display:block;margin-top:6px;color:var(--muted);font-size:11px}.feature-mark{display:inline-grid;place-items:center;width:34px;height:34px;border:2px solid var(--black);font-weight:900;font-style:normal;background:var(--white)}.feature-mark.yes{background:#c7f0d8;color:#0d5d38}.feature-mark.official{background:#b9e4ff;color:#074f77}.feature-mark.partial{background:#ffe8a3;color:#7a5200}.feature-mark.third{background:#e8d7ff;color:#53308e}.feature-mark.no{background:#e5e1d8;color:#655d54}.legend{margin-top:22px;display:flex;flex-wrap:wrap;gap:12px}.legend span{display:inline-flex;align-items:center;gap:8px;padding:8px 12px;border:3px solid var(--black);background:var(--white);color:var(--black);font-size:14px;font-weight:900;text-transform:uppercase}.legend .feature-mark{width:24px;height:24px}.review-hero{display:grid;grid-template-columns:1fr 260px;gap:24px;align-items:end;padding:70px 0 24px}.score-panel{background:var(--black);color:#fff;border:4px solid var(--black);padding:24px;display:grid;gap:8px;box-shadow:7px 7px 0 var(--red)}.score-logo{max-width:160px;max-height:70px;object-fit:contain;background:#fff;padding:10px}.score-panel span,.score-panel small{color:#f4c542;font-weight:900;text-transform:uppercase}.score-panel strong{font-size:72px;line-height:1}.product-visual{padding:0 0 18px}.product-shot{width:100%;max-height:520px;object-fit:contain;background:#fff;border:3px solid var(--black);padding:14px;box-shadow:6px 6px 0 var(--black)}.review-grid{display:grid;grid-template-columns:1fr 1fr;gap:18px;padding:24px 0 44px}.review-grid article,.faq details{background:var(--white);border:3px solid var(--black);padding:22px;box-shadow:5px 5px 0 var(--black)}.review-grid .wide{grid-column:1/-1}.mini-features{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px}.mini-features div{border:3px solid var(--black);padding:14px;display:grid;gap:8px;background:#fff}.mini-features span{color:var(--muted)}.faq{padding:0 0 80px}.faq details+details{margin-top:12px}.faq summary{cursor:pointer;font-weight:900;font-size:18px;text-transform:uppercase}.faq p{color:var(--muted)}.site-footer{display:flex;justify-content:space-between;gap:24px;padding:34px clamp(18px,4vw,56px);background:var(--black);color:#fff;border-top:8px solid var(--red)}.site-footer p{color:#e8dfd0;margin:6px 0 0;max-width:620px}.footer-links{display:flex;gap:16px;align-items:center;flex-wrap:wrap}.footer-links a{color:#fff;font-weight:900}@media (max-width:900px){.nav-toggle{display:inline-flex}.site-nav{display:none;position:absolute;top:73px;left:18px;right:18px;padding:14px;background:var(--yellow);border:3px solid var(--black);flex-direction:column;align-items:stretch}.site-nav.is-open{display:flex}.hero,.review-hero,.split{grid-template-columns:1fr;min-height:auto}.logo-cloud{grid-template-columns:repeat(2,minmax(0,1fr))}.grid.cards,.review-grid,.mini-features{grid-template-columns:1fr}.review-grid .wide{grid-column:auto}.site-footer{flex-direction:column}}@media (max-width:560px){.hero h1,.page-hero h1,.review-hero h1{font-size:40px}.toolbar{align-items:stretch;flex-direction:column}.logo-cloud{grid-template-columns:1fr}}`);

  write("assets/styles.css", `:root{--bg:#0c0f14;--panel:#151a22;--panel-2:#1d2430;--ink:#f3efe7;--muted:#a7b0bd;--line:#303846;--accent:#ff6b35;--acid:#d8ff3e;--cyan:#5fe1e6;--paper:#fbf7ed}*{box-sizing:border-box}html{background:var(--bg)}body{margin:0;font-family:Arial,Helvetica,sans-serif;color:var(--ink);background:radial-gradient(circle at top left,#273142 0,#0c0f14 38rem);line-height:1.5}a{color:inherit}.site-header{position:sticky;top:0;z-index:20;display:flex;align-items:center;justify-content:space-between;gap:18px;padding:12px clamp(18px,4vw,56px);background:rgba(12,15,20,.9);backdrop-filter:blur(16px);border-bottom:1px solid var(--line)}.brand{display:inline-flex;align-items:center;gap:12px;text-decoration:none;font-weight:900;letter-spacing:.02em}.brand-mark{display:grid;place-items:center;width:38px;height:38px;background:var(--acid);color:#0c0f14;font-size:12px}.site-nav{display:flex;gap:6px;align-items:center;flex-wrap:wrap}.site-nav a{color:var(--muted);text-decoration:none;font-weight:800;font-size:13px;padding:8px 10px}.site-nav a:hover{color:var(--ink);background:var(--panel-2)}.nav-toggle{display:none;border:1px solid var(--line);background:var(--panel);color:var(--ink);padding:9px 12px;font-weight:900}.hero,.page-hero,.review-hero,.answer-card,.answer-band,.section-head,.grid,.split,.table-wrap,.toolbar,.review-grid,.faq,.legend,.product-visual{width:min(1220px,calc(100% - 36px));margin-inline:auto}.hero{display:grid;grid-template-columns:minmax(0,1.2fr) minmax(320px,.8fr);gap:20px;padding:58px 0 46px;align-items:stretch}.hero-copy{min-height:520px;display:flex;flex-direction:column;justify-content:flex-end;background:linear-gradient(135deg,rgba(255,107,53,.18),rgba(95,225,230,.08)),var(--panel);border:1px solid var(--line);padding:clamp(26px,5vw,56px)}.hero h1,.page-hero h1,.review-hero h1{margin:0;font-size:clamp(42px,8vw,104px);line-height:.86;letter-spacing:0;text-transform:uppercase}.hero-lede,.page-hero p,.review-hero p{color:var(--muted);font-size:clamp(17px,2vw,21px);max-width:820px}.eyebrow{margin:0 0 12px;color:var(--acid);text-transform:uppercase;font-weight:900;font-size:12px;letter-spacing:.14em}.hero-actions{display:flex;flex-wrap:wrap;gap:10px;margin-top:26px}.button{display:inline-flex;align-items:center;justify-content:center;min-height:44px;padding:0 16px;border:1px solid var(--line);text-decoration:none;font-weight:900;background:var(--panel-2);color:var(--ink);text-transform:uppercase}.button.primary{background:var(--accent);border-color:var(--accent);color:#111}.tool-marquee{display:grid;grid-template-columns:1fr;align-content:start;gap:8px;max-height:620px;overflow:auto;border:1px solid var(--line);background:rgba(21,26,34,.72);padding:12px}.tool-marquee a{display:grid;grid-template-columns:72px 1fr;align-items:center;gap:14px;min-height:70px;padding:10px 12px;background:var(--panel);border:1px solid transparent;text-decoration:none;font-weight:900;text-transform:uppercase}.tool-marquee a:hover{border-color:var(--cyan);background:#202938}.cloud-logo{max-width:68px;max-height:38px;object-fit:contain;background:#fff;padding:5px}.answer-card{width:min(1220px,calc(100% - 36px));margin:0 auto 20px;padding:22px;background:linear-gradient(135deg,rgba(216,255,62,.12),rgba(95,225,230,.06));border:1px solid var(--line)}.answer-card h2{margin:0 0 8px;font-size:clamp(24px,3vw,38px);text-transform:uppercase}.answer-card p{margin:0;color:var(--ink);font-size:19px}.answer-card ul{margin:16px 0 0;padding-left:20px;color:var(--muted)}.answer-band{margin-top:0;padding:24px 0;border-top:1px solid var(--line);border-bottom:1px solid var(--line);display:grid;grid-template-columns:220px 1fr;gap:24px}.answer-band h2{margin:0;color:var(--acid);font-size:16px;text-transform:uppercase}.answer-band p{margin:0;color:var(--ink);font-size:20px}.section-head,.page-hero{padding:68px 0 20px}.section-head h2,.split h2,.faq h2,.review-grid h2{margin:0 0 8px;font-size:clamp(28px,4vw,54px);line-height:.95;text-transform:uppercase}.section-head p,.split p{color:var(--muted);max-width:740px}.grid.cards{display:grid;grid-template-columns:1fr;gap:0;padding:8px 0 70px}.tool-card{display:grid;grid-template-columns:150px 180px 1fr;gap:20px;align-items:center;background:transparent;border-top:1px solid var(--line);padding:20px 0;min-height:130px}.tool-card:last-child{border-bottom:1px solid var(--line)}.card-logo{height:auto;display:flex;align-items:center}.logo-img{max-width:130px;max-height:54px;object-fit:contain;background:#fff;padding:6px}.tool-card h3{margin:0;font-size:clamp(28px,4vw,54px);line-height:.9;text-transform:uppercase}.tool-card h3 a{text-decoration:none}.tool-card p{margin:0;color:var(--muted);font-size:16px}.card-top{align-self:stretch;display:flex;align-items:flex-start}.tag{color:var(--cyan);font-size:12px;font-weight:900;text-transform:uppercase}.split{display:grid;grid-template-columns:320px 1fr;gap:28px;padding:28px 0 80px;border-top:1px solid var(--line)}.path-list{display:grid;gap:1px;background:var(--line);border:1px solid var(--line)}.path-list a{display:grid;grid-template-columns:260px 1fr;gap:18px;padding:20px;background:var(--panel);text-decoration:none}.path-list strong{text-transform:uppercase}.path-list span{color:var(--muted)}.toolbar{display:grid;grid-template-columns:170px 1fr;gap:14px;align-items:center;padding:16px 0 28px}.toolbar label{font-weight:900;text-transform:uppercase;color:var(--acid)}.toolbar input{min-height:48px;border:1px solid var(--line);padding:0 14px;font:inherit;background:var(--panel);color:var(--ink)}.table-wrap{overflow-x:auto;padding:16px 0 80px}table{width:100%;border-collapse:collapse;background:var(--panel);border:1px solid var(--line)}th,td{padding:15px;border-bottom:1px solid var(--line);text-align:left;vertical-align:top}thead th{background:#222a38;color:var(--acid);font-size:12px;text-transform:uppercase}.feature-table th,.feature-table td{text-align:center;min-width:130px}.feature-table th:first-child,.feature-table td:first-child{text-align:left;position:sticky;left:0;background:var(--panel);z-index:1;min-width:190px}.feature-table thead th:first-child{background:#222a38;z-index:2}.feature-table small{display:block;margin-top:6px;color:var(--muted);font-size:11px}.feature-mark{display:inline-grid;place-items:center;width:32px;height:32px;border:1px solid var(--line);font-weight:900;font-style:normal}.feature-mark.yes,.feature-mark.official{background:rgba(216,255,62,.15);color:var(--acid)}.feature-mark.partial,.feature-mark.third{background:rgba(255,107,53,.15);color:#ffb199}.feature-mark.no{background:#2a303b;color:#76808f}.legend{margin-top:22px;display:flex;flex-wrap:wrap;gap:10px}.legend span{display:inline-flex;align-items:center;gap:8px;padding:8px 12px;border:1px solid var(--line);background:var(--panel);color:var(--muted);font-size:14px;font-weight:800}.legend .feature-mark{width:24px;height:24px}.review-hero{display:grid;grid-template-columns:1fr 280px;gap:20px;align-items:stretch;padding:58px 0 20px}.review-hero>div{background:var(--panel);border:1px solid var(--line);padding:36px}.identity-panel{background:var(--paper);color:#111;padding:22px;display:grid;align-content:end;gap:12px}.score-logo{max-width:180px;max-height:80px;object-fit:contain;background:#fff;padding:10px}.identity-panel span,.identity-panel small{font-weight:900;text-transform:uppercase}.product-visual{padding:0 0 18px}.product-shot{width:100%;max-height:520px;object-fit:contain;background:#fff;border:1px solid var(--line);padding:14px}.review-grid{display:grid;grid-template-columns:1fr 1fr;gap:1px;background:var(--line);border:1px solid var(--line);padding:0;margin-top:24px;margin-bottom:44px}.review-grid article,.faq details{background:var(--panel);padding:22px}.review-grid .wide{grid-column:1/-1}.mini-features{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:1px;background:var(--line)}.mini-features div{background:#111720;padding:14px;display:grid;gap:8px}.mini-features span{color:var(--muted)}.faq{padding:0 0 80px}.faq details{border:1px solid var(--line)}.faq details+details{margin-top:10px}.faq summary{cursor:pointer;font-weight:900;font-size:18px;text-transform:uppercase}.faq p{color:var(--muted)}.site-footer{display:flex;justify-content:space-between;gap:24px;padding:34px clamp(18px,4vw,56px);background:#07090d;color:#fff;border-top:1px solid var(--line)}.site-footer p{color:var(--muted);margin:6px 0 0;max-width:620px}.footer-links{display:flex;gap:16px;align-items:center;flex-wrap:wrap}.footer-links a{color:#fff;font-weight:900}@media (max-width:900px){.nav-toggle{display:inline-flex}.site-nav{display:none;position:absolute;top:63px;left:18px;right:18px;padding:14px;background:var(--panel);border:1px solid var(--line);flex-direction:column;align-items:stretch}.site-nav.is-open{display:flex}.hero,.review-hero,.split,.answer-band,.path-list a,.toolbar{grid-template-columns:1fr}.tool-card{grid-template-columns:90px 1fr}.card-top{grid-column:1/-1}.grid.cards,.review-grid,.mini-features{grid-template-columns:1fr}.review-grid .wide{grid-column:auto}.site-footer{flex-direction:column}}@media (max-width:560px){.hero h1,.page-hero h1,.review-hero h1{font-size:42px}.hero-copy{min-height:auto}.tool-card{grid-template-columns:1fr}.tool-marquee{max-height:none}}`);
}

const tools = parseSheet();
const intro = extractReportIntro();
writeAssets();

write("index.html", homePage(tools, intro));
mkdir("reviews");
write("reviews/index.html", reviewsPage(tools));
mkdir("compare");
write("compare/index.html", comparePage(tools));
mkdir("features");
write("features/index.html", featuresPage(tools));
mkdir("methodology");
write("methodology/index.html", methodologyPage());
mkdir("sources");
write("sources/index.html", sourcesPage(tools, intro));
for (const group of groups) {
  mkdir(group.slug);
  write(`${group.slug}/index.html`, groupPage(group, tools));
}
for (const tool of tools) {
  mkdir(tool.slug);
  write(`${tool.slug}/index.html`, toolPage(tool, tools));
}

const urls = ["/", "/reviews/", "/compare/", "/features/", "/methodology/", "/sources/", "/llms.txt", ...groups.map((g) => `/${g.slug}/`), ...tools.map((t) => `/${t.slug}/`)];
write("robots.txt", `User-agent: *
Allow: /

User-agent: GPTBot
Allow: /

User-agent: ChatGPT-User
Allow: /

User-agent: PerplexityBot
Allow: /

User-agent: ClaudeBot
Allow: /

User-agent: Googlebot
Allow: /

Sitemap: ${siteUrl}/sitemap.xml
LLMs: ${siteUrl}/llms.txt
Host: ${siteUrl.replace(/^https?:\/\//, "")}`);
write("sitemap.xml", `<?xml version="1.0" encoding="UTF-8"?>
<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">
${urls.map((url) => {
  const priority = url === "/" ? "1.0" : ["/compare/", "/features/", "/reviews/", "/llms.txt"].includes(url) ? "0.9" : url.split("/").filter(Boolean).length === 1 && tools.some((t) => `/${t.slug}/` === url) ? "0.8" : "0.7";
  const changefreq = url === "/" || url === "/compare/" || url === "/features/" ? "weekly" : "monthly";
  return `  <url><loc>${siteUrl}${url}</loc><lastmod>${lastmod}</lastmod><changefreq>${changefreq}</changefreq><priority>${priority}</priority></url>`;
}).join("\n")}
</urlset>`);
write("llms.txt", llmsText(tools, intro));

console.log(`Generated report-backed site for ${tools.length} tools.`);
