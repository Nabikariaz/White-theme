const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  HeadingLevel, AlignmentType, BorderStyle, WidthType, ShadingType,
  LevelFormat, UnderlineType, PageBreak
} = require('./node_modules/docx');
const fs = require('fs');

// ─── COLOR PALETTE ───────────────────────────────────────────────────────────
const RED    = "8B0000";   // Deep crimson red
const BLACK  = "1A1A1A";   // Near-black
const WHITE  = "FFFFFF";
const LIGHT  = "F9F9F9";   // Off-white sections
const ACCENT = "C0392B";   // Bright red for highlights
const GREY   = "4A4A4A";   // Body text grey

// ─── HELPERS ─────────────────────────────────────────────────────────────────
const sectionBorder = {
  top:    { style: BorderStyle.THICK, size: 8, color: RED },
  bottom: { style: BorderStyle.SINGLE, size: 1, color: "DDDDDD" },
  left:   { style: BorderStyle.NONE, size: 0, color: WHITE },
  right:  { style: BorderStyle.NONE, size: 0, color: WHITE },
};

function heading1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 480, after: 200 },
    border: { bottom: { style: BorderStyle.THICK, size: 10, color: RED, space: 4 } },
    children: [new TextRun({ text, font: "Arial Black", size: 40, color: RED, bold: true })],
  });
}

function heading2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 320, after: 120 },
    children: [new TextRun({ text, font: "Arial", size: 30, color: BLACK, bold: true })],
  });
}

function heading3(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_3,
    spacing: { before: 200, after: 80 },
    children: [new TextRun({ text, font: "Arial", size: 24, color: RED, bold: true })],
  });
}

function body(text, opts = {}) {
  return new Paragraph({
    spacing: { before: 60, after: 120 },
    children: [new TextRun({
      text,
      font: "Arial",
      size: 22,
      color: opts.color || GREY,
      bold: opts.bold || false,
      italics: opts.italic || false,
    })],
  });
}

function bullet(text, ref = "bullets") {
  return new Paragraph({
    numbering: { reference: ref, level: 0 },
    spacing: { before: 40, after: 40 },
    children: [new TextRun({ text, font: "Arial", size: 22, color: GREY })],
  });
}

function label(text) {
  return new Paragraph({
    spacing: { before: 80, after: 40 },
    children: [new TextRun({ text, font: "Arial", size: 20, color: RED, bold: true, allCaps: true })],
  });
}

function code(text) {
  return new Paragraph({
    spacing: { before: 60, after: 60 },
    shading: { fill: "F0F0F0", type: ShadingType.CLEAR },
    border: { left: { style: BorderStyle.THICK, size: 12, color: RED } },
    indent: { left: 360 },
    children: [new TextRun({ text, font: "Courier New", size: 18, color: BLACK })],
  });
}

function divider() {
  return new Paragraph({
    spacing: { before: 200, after: 200 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 2, color: "CCCCCC" } },
    children: [new TextRun("")],
  });
}

function redBox(lines) {
  const children = lines.map(l =>
    new Paragraph({
      spacing: { before: 60, after: 60 },
      children: [new TextRun({ text: l, font: "Arial", size: 22, color: WHITE, bold: l.startsWith("▶") || l.startsWith("✦") })],
    })
  );
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [9360],
    rows: [new TableRow({
      children: [new TableCell({
        shading: { fill: RED, type: ShadingType.CLEAR },
        margins: { top: 240, bottom: 240, left: 360, right: 360 },
        borders: { top: { style: BorderStyle.NONE }, bottom: { style: BorderStyle.NONE }, left: { style: BorderStyle.NONE }, right: { style: BorderStyle.NONE } },
        width: { size: 9360, type: WidthType.DXA },
        children,
      })]
    })]
  });
}

function twoColTable(rows) {
  const border = { style: BorderStyle.SINGLE, size: 1, color: "DDDDDD" };
  const borders = { top: border, bottom: border, left: border, right: border };
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [2880, 6480],
    rows: rows.map(([a, b]) => new TableRow({
      children: [
        new TableCell({
          borders,
          width: { size: 2880, type: WidthType.DXA },
          shading: { fill: "F5F5F5", type: ShadingType.CLEAR },
          margins: { top: 100, bottom: 100, left: 160, right: 160 },
          children: [new Paragraph({ children: [new TextRun({ text: a, font: "Arial", size: 20, bold: true, color: RED })] })],
        }),
        new TableCell({
          borders,
          width: { size: 6480, type: WidthType.DXA },
          margins: { top: 100, bottom: 100, left: 160, right: 160 },
          children: [new Paragraph({ children: [new TextRun({ text: b, font: "Arial", size: 20, color: GREY })] })],
        }),
      ]
    }))
  });
}

// ─── PAGE BREAK ──────────────────────────────────────────────────────────────
const pb = () => new Paragraph({ children: [new PageBreak()] });

// ─── DOCUMENT CONTENT ────────────────────────────────────────────────────────
const doc = new Document({
  numbering: {
    config: [
      {
        reference: "bullets",
        levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } } }]
      },
      {
        reference: "numbers",
        levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } } }]
      },
    ]
  },
  styles: {
    default: { document: { run: { font: "Arial", size: 22, color: GREY } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 40, bold: true, font: "Arial Black", color: RED },
        paragraph: { spacing: { before: 480, after: 200 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 30, bold: true, font: "Arial", color: BLACK },
        paragraph: { spacing: { before: 320, after: 120 }, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 24, bold: true, font: "Arial", color: RED },
        paragraph: { spacing: { before: 200, after: 80 }, outlineLevel: 2 } },
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
      }
    },
    children: [

      // ══════════════════════════════════════════════════════════
      // COVER PAGE
      // ══════════════════════════════════════════════════════════
      new Paragraph({ spacing: { before: 1440, after: 200 }, alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "WEBSITE BUILD PROMPT", font: "Arial Black", size: 64, color: RED, bold: true })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 100, after: 100 },
        children: [new TextRun({ text: "Vector Art & Embroidery Digitizing Company", font: "Arial", size: 32, color: BLACK, bold: true })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 100, after: 600 },
        children: [new TextRun({ text: "Inspired by fuxiongraphix.com  |  Rebuilt for Meridy Brand", font: "Arial", size: 24, color: GREY, italics: true })] }),

      redBox([
        "✦  This document contains the complete specification for building a professional",
        "   website for a Vector Art & Embroidery Digitizing business.",
        "",
        "✦  Color Theme: White | Deep Red (#8B0000) | Black (#1A1A1A)",
        "✦  Font Style: Stitching / Embroidery decorative fonts + clean sans-serif",
        "✦  Animations: Needle stitching, thread-drawing, SVG path animations",
        "✦  Tone: Bold, professional, craft-focused, premium",
      ]),

      new Paragraph({ spacing: { before: 400, after: 100 }, alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "Prepared by: Nabika  |  May 2026", font: "Arial", size: 20, color: GREY, italics: true })] }),

      pb(),

      // ══════════════════════════════════════════════════════════
      // SECTION 1 — OVERVIEW OF REFERENCE SITE
      // ══════════════════════════════════════════════════════════
      heading1("SECTION 1 — REFERENCE SITE ANALYSIS"),
      body("The following is a complete analysis of fuxiongraphix.com, the reference website that this new site is modeled after. Every word, section, page, and element has been documented."),

      heading2("1.1  Brand Identity (fuxiongraphix.com)"),
      twoColTable([
        ["Website URL",   "https://fuxiongraphix.com/"],
        ["Brand Name",    "FuXion Graphix"],
        ["Tagline",       "We Print Your Success"],
        ["Business Type", "Embroidery Digitizing, Vector Art, Website Development, Custom Garments"],
        ["Markets Served","USA (Garden City, IDAHO) and UK (Ilford, Essex, London)"],
        ["USA Phone",     "+1 (859) 203-7170"],
        ["UK Phone",      "+44 7459522271"],
        ["Email (USA)",   "Sales@fuxiongraphix.com"],
        ["Email (UK)",    "info@fuxiongraphix.co.uk"],
        ["Social Media",  "Facebook, Twitter, YouTube"],
        ["Team Size",     "200 professionals — 20 Level 5 Digitizers, 25 Web Devs, 25 Vector Designers"],
        ["Experience",    "14+ years in the industry"],
        ["Stats",         "+350,849 Custom Orders | +8,948,609 Artworks | +7,894,800 Happy Clients"],
      ]),

      divider(),
      heading2("1.2  Site Navigation Structure"),
      body("The navigation uses a hamburger menu (mobile-first) on the right side of the header. The menu slides in from the right as a full-width dark overlay panel. Navigation links:"),
      bullet("HOME — Main landing page"),
      bullet("SERVICES (dropdown)"),
      bullet("   → DIGITIZING  (/embdigitizing/)"),
      bullet("   → VECTOR  (/vector/)"),
      bullet("   → WEB DEVELOPMENT"),
      bullet("PRODUCTS (dropdown — currently broken link)"),
      bullet("CONTACT  (/contact/)"),
      bullet("ABOUT  (/about-2/)"),
      bullet("Get A Quote  (CTA button — outlined pill shape)"),

      divider(),
      heading2("1.3  Home Page — All Sections (Word for Word)"),

      heading3("SECTION A — Hero Slider"),
      body("Background: Full-viewport dark image of a TAJIMA industrial embroidery machine (multiple needles, thread bobbins visible). Dark overlay applied. White centered text overlay. Left/right arrow navigation. Single dot indicator at bottom center."),
      new Paragraph({ spacing: { before: 80, after: 80 }, children: [
        new TextRun({ text: "Headline: ", font: "Arial", size: 22, bold: true, color: BLACK }),
        new TextRun({ text: '"WE PRINT YOUR SUCESS"', font: "Arial", size: 22, color: GREY }),
      ]}),
      body("(Note: 'SUCESS' is intentionally misspelled on the original — correct to SUCCESS on new site)"),
      body("Body Text: \"Step into a world where ideas come to life and possibilities are endless. We’re dedicated to transforming your vision into something extraordinary, helping you leave a lasting impression and stand out from the crowd. Let’s make greatness happen!\""),

      heading3("SECTION B — Services Overview"),
      body("Background: Light cream/off-white (#F5F3EE). Section title: 'Services' in large bold serif/display font. Three service blocks stacked vertically, each with a bold heading and paragraph description:"),
      bullet("Embroidery Digitizing — Convert your creative concepts into meticulously crafted, embroidery-ready files with our expert digitizing services. Whether you need logos, intricate patterns, or custom artwork, we deliver high-quality results tailored to your specifications. With a commitment to precision, fast turnaround times, and exceptional attention to detail, we ensure excellence in every stitch."),
      bullet("Vector-Art — Transform your designs into high-quality, scalable vector graphics with our expert vectorization services. We convert images into sharp, precise vector files, ideal for printing, branding, and digital applications. Ensure flawless results tailored to your specifications with our meticulous attention to detail and professional craftsmanship."),
      bullet("Website Development — Establish a powerful online presence with our professional website development services. We craft visually stunning, highly functional, and user-centric websites that are fully responsive and customized to meet your business objectives. Elevate your digital experience with seamless performance and tailored solutions designed for success."),

      heading3("SECTION C — Embroidery Digitizing Feature Block"),
      body("Background: Large heading 'Embroidery Digitizing' on off-white. Below it, a deep red (#8B1A1A) rounded rectangle card with white text:"),
      body("Paragraph 1: \"Maximize the impact of your creative vision with our premium embroidery digitizing services. We specialize in converting corporate logos, intricate patterns, and custom artwork into meticulously crafted, embroidery-ready files with precision and expertise.\""),
      body("Paragraph 2: \"Our team of skilled professionals ensures every detail is accurately replicated, delivering superior quality tailored to your exact specifications. Whether it’s a simple design or a complex pattern, we bring your ideas to life with unmatched accuracy, care, and attention to detail.\""),
      body("Below the card: A row of embroidery artwork portfolio images (patches, crests, embroidered logos on dark backgrounds). Key text overlay: 'ATTENTION TO DETAIL | FASTEST TURNAROUND | AFFORDABLE PRICES'"),

      heading3("SECTION D — Our Promise"),
      body("Section heading: 'Our Promise'. White background. 5 icons arranged in 2 columns (last item centered):"),
      bullet("Precision Redefined — Target/bullseye with dart icon"),
      bullet("Excellence — Circular excellence seal/badge stamp icon"),
      bullet("Satisfaction Guaranteed — Satisfaction Guarantee circular stamp icon"),
      bullet("Quick Turn-Around Time — Circular clock/timer icon"),
      bullet("24/7 Support — Person with star/chat/lightbulb icons"),

      heading3("SECTION E — Vector Art Feature Block"),
      body("Deep red rounded rectangle card. Heading: 'Transform Ideas into Vectors That Wow!' Sub-text: 'Crisp. Scalable. Perfect. Our vector art services turn your designs into pixel-perfect masterpieces, ready for print, embroidery, or digital use.'"),
      body("'Why Vector Art?' heading with 3 bullet points:"),
      bullet("No Pixelation: Crystal-clear quality, no matter the size."),
      bullet("Easy Edits: Effortlessly tweak colors, shapes, and designs."),
      bullet("Multi-Purpose Use: Perfect for logos, branding, and large-scale printing."),

      heading3("SECTION F — How We Work"),
      body("Section heading: 'How We Work'. White background. 5-step process with icons:"),
      bullet("Step 1: Upload your Artwork — Upload icon (arrow above image placeholder)"),
      bullet("Step 2: Design & Development — Gear/cog with pen tool icon"),
      bullet("Step 3: Product Customization — Customization icon"),
      bullet("Step 4: Quality Assurance — Magnifying glass over document icon"),
      bullet("Step 5: Timely Delivered — Clock/delivery icon"),

      heading3("SECTION G — CTA Banner: Convert Your Design Today!"),
      body("White background. Bold large heading: 'Convert Your Design Today!' Sub-text: 'Let’s turn your creativity into scalable perfection. Get started now!' Button: 'Get Quote' — outlined pill/rounded rectangle, black text, white fill with black border."),

      heading3("SECTION H — Our Work Portfolio"),
      body("Background: Light cream/grey. Section heading: 'Our Work'. Image grid showing 3+ embroidery portfolio samples:"),
      bullet("Circular embroidered patch — fist with lightning roots, Palestinian colors"),
      bullet("Freehand Goods panther patch — golden/vintage style"),
      bullet("South Side Serpents leather jacket back — green snake emblem (Riverdale-style)"),
      bullet("Sports sublimation apparel — tennis player in blue/black/white kit"),
      bullet("Additional logos: HU (Hustlas Union) eagle crest, and more crests/emblems"),

      heading3("SECTION I — Why Choose Us"),
      body("Background: Cream/off-white. Section heading: 'Why Choose Us?' Six icons in grid:"),
      bullet("Expert Craftsmanship"),
      bullet("Custom-Tailored Solutions"),
      bullet("Fast Turnaround"),
      bullet("Attention to Detail"),
      bullet("All Formats are Available"),
      bullet("24/7 Customer Support"),

      heading3("SECTION J — Sports Wear Feature"),
      body("Full-width background image of athlete in sportswear. Heading: 'Sports Wear'. Sub-heading: 'Gear Up. Stand Out'. Tagline: 'Push your limits, crush your goals, and look unstoppable while doing it. Our sportswear is designed to move with you, combining performance, comfort, and style to help you own every moment.'"),
      body("Six feature badges/bullet points:"),
      bullet("Breathable Fabrics"),
      bullet("Unmatched Comfort"),
      bullet("Flexible Fit"),
      bullet("Durable Performance"),
      bullet("Stylish Designs"),
      bullet("Precision Craftsmanship"),

      heading3("SECTION K — Stats / Impact Counter"),
      body("Dark background (with sports imagery parallax). White text. Three animated counter stats with icons:"),
      bullet("+350,849 — CUSTOM ORDERS (shopping bag icon)"),
      bullet("+8,948,609 — NUMBER OF ARTWORKS (smiley face icon)"),
      bullet("+7,894,800 — HAPPY CLIENTS (handshake icon)"),

      heading3("SECTION L — Partner / Collaborate CTA"),
      body("Section heading: 'Connect with us! Let’s Collaborate to Build a Thriving Business'. Body text: 'When you partner with us, you’re not just growing your business alone. We are committed to supporting your success and dedicated to contributing to the growth of your entire team and organization. If you’re looking for a reliable partner to help establish a strong online presence while driving conversions and revenue, we are here to assist.'"),

      heading3("SECTION M — Testimonials / Reviews"),
      body("Section heading: 'Don’t Just Take Our Words'. Three testimonial cards with 4-star ratings (gold stars):"),
      bullet("Michelle Owens — \"Vector Images are Perfect\" — \"We’ve been working with this company for several months, and their attention to detail and high-quality Embroidery Digitizing Files have greatly enhanced our production. Their team truly understands our needs and consistently delivers top-notch results. The Vector Art and Website Development services have also helped us elevate our brand’s online presence. Highly recommend their expertise and dedication!\""),
      bullet("Herschelle Hermans — \"Exceptional Service and Support\" — \"I’ve had the pleasure of partnering with this company for custom sublimated uniforms, Caps, and Patches, and the experience has been fantastic. Their communication is clear, their turnaround time is quick, and the quality of the products is exceptional. They’ve been instrumental in ensuring our team’s branding is consistent and professional. Their customer support is always reliable, making them a top choice for all our needs.\""),
      bullet("Nelson — \"Perfect Vector Images\" — \"Working with this company has been an absolute game changer for us. From Embroidery Digitizing Files to Keychains and Labels, their ability to understand and execute our requirements has been outstanding. Their team is not only skilled but genuinely invested in our success. Their services have helped us improve both our online presence and customer engagement. They are truly a valuable partner in our business growth.\""),

      heading3("SECTION N — Subscribe / Newsletter"),
      body("Dark deep-red background (#8B0000). Section heading: 'Subscribe'. Email input field with placeholder 'Email Address'. Button: 'I’m Interested' — white outlined button."),

      pb(),

      // ══════════════════════════════════════════════════════════
      // SECTION 2 — SUB-PAGES
      // ══════════════════════════════════════════════════════════
      heading1("SECTION 2 — INNER PAGES (Word-for-Word Content)"),

      heading2("2.1  Digitizing Page  (/embdigitizing/)"),
      body("Hero Banner: Dark full-viewport background of sewing supplies (thread spools in green and navy, thimble, measuring tape, buttons on polka-dot fabric). Centered text:"),
      twoColTable([
        ["Page Title",    "Digitizing"],
        ["Title Color",   "Deep Red (#8B0000)"],
        ["Subtitle",      "Stitching Your Vision, One Pixel at a Time."],
        ["Subtitle Style","White, large serif font, bold"],
        ["Divider",       "Red horizontal rule under title"],
      ]),
      body("Section Heading: 'Professional Digitizing Services' — 'Professional' in black serif, 'Digitizing Services' in red italic serif."),
      body("Intro: \"At Fuxion Graphix, we specialize in delivering high-quality digitizing services for embroidery that bring your designs to life with precision and detail.\""),
      body("4 Feature Badges (checkmark bullets):"),
      bullet("Serving across UK & USA"),
      bullet("2 hours Turnaround Time"),
      bullet("All formats Available including PXF, POF"),
      bullet("Quality Guaranteed"),
      body("CTA Button: 'Get Quote'"),

      body("Section: 'The process is fast and easy.' — 'Our aim is to deliver quality files swiftly and accurately. Just follow three easy steps for a seamless service.'"),
      body("3-Step Process:"),
      bullet("Step 1 — Send your artwork! — We take all image file types like jpeg, png, gif, web, heic, tiff, pdf, and more."),
      bullet("Step 2 — Our designers get to work. — We use the latest versions of the most advanced software. Our team manually traces each design to achieve the best results for each file."),
      bullet("Step 3 — You’ve got a vector file! — You will receive an email with your vector file ready to use. We can deliver: eps, ai, svg, pdf, png and more!"),

      body("Gallery heading: 'Take a Tour and Get Inspired' / 'EMBROIDERY DIGITIZING FOR EVERY STYLE!'"),
      body("Three service categories displayed with sample images:"),
      bullet("3D EMBROIDERY — Bold - Elevated - Unmatched – 3D Puff Embroidery - That Stands Out!"),
      bullet("COMPLEX ARTWORK — Precision in Every Stitch – Elevating Complex Artwork to Perfection!"),
      bullet("EMBROIDERY FOR CAPS — Flawless Stitching – Perfect Fit – Premium Embroidery for Caps!"),

      body("Three Promise Cards (icon + heading):"),
      bullet("Quality — We provide precise digitizing services, ensuring your designs are accurately transformed into digital formats."),
      bullet("Quick Service — We offer fast and efficient digitizing services, ensuring quick turnaround times without compromising on quality."),
      bullet("3D Art Work — We create detailed and realistic 3D artwork, delivering high-quality and visually captivating results."),

      body("Testimonials ('Don’t Just Take Our Words'):"),
      bullet("Miriam Cardenas (Logodepot) — \"Very Happy With The work\" — Amazing service! The team transformed my designs into flawless digital formats with incredible attention to detail. Highly recommend!"),
      bullet("Ariel — \"Very Happy With The work\" — I was impressed by the quick turnaround time and top-notch quality of their digitizing services. Definitely my go-to choice!"),
      bullet("Elena Petz — \"Very Happy With The work\" — The 3D artwork they created for my project was stunning! Truly talented and professional team. Worth every penny!"),

      body("FAQ Section ('Have More Questions') — Accordion dropdowns:"),
      bullet("Do you offer bulk discounts? — Yes! We are happy to offer bulk discounts to customers with specific needs. Please contact our sales department. Sales@fuxiongraphix.com / info@fuxiongraphix.co.uk"),
      bullet("Do you offer same day digitizing?"),
      bullet("How will I receive my file?"),
      bullet("What are acceptable changes after my file is delivered?"),
      bullet("What is your turnaround time?"),

      body("Quote Form ('Complete the form to start work / Try us out today! / DISCOVER THE DIFFERENCE'):"),
      body("Fields: Name | Email Address | Phone | Size | Notes | Upload your images and files (Drag and Drop / Choose Files) | Submit button"),

      divider(),
      heading2("2.2  Vector Art Page  (/vector/)"),
      body("Hero Banner: Dark background of design workspace (laptop, papers with sketches, pen, mouse, phone, notepads). Centered text:"),
      twoColTable([
        ["Page Title",  "Vector-Art"],
        ["Title Color", "Deep Red (#8B0000)"],
        ["Subtitle",    "Precision in Every Line, Art in Every Design"],
        ["Subtitle Style", "White, bold, large"],
        ["Divider",     "Red horizontal rule under title"],
      ]),
      body("Large heading: 'Professional Vector Art Conversion Services' (red + black two-tone)"),
      body("Stat: 'OVER 60,000 HAPPY CUSTOMERS SINCE 2014'"),
      body("CTA Button: 'Get Quote'"),

      body("Educational Section — 'What is Vector-Art?': \"Vector Art files are images defined by vector graphics that can be scaled indefinitely without losing image quality. These graphics are defined by points, lines, curves, and shapes based on mathematical formulas. Unlike raster image files like .jpeg or .png, vector images are not defined by pixels, so they are independent of resolution and can be resized as large or small as needed. The shapes and layers are also independent, allowing easy separation and editing.\""),
      body("'What is Vector-Art used for?': \"Vector Art is an excellent solution for digital media, print production, screen printing, sublimation, vinyl cutting, laser engraving, laser cutting, promotional items, and more! We accept all image file formats: jpeg, png, pdf, bmp, psd, etc. We deliver: eps, ai, svg, psd, pdf and other formats.\""),

      body("3-Step Process (same structure as Digitizing page)"),
      body("Gallery: 'Take A Tour And Get Inspired / EMBROIDERY DIGITIZING FOR EVERY STYLE!' — Three categories: BLACK & WHITE | SOLID COLORS | DOTTED HALF TONES"),

      body("Testimonials:"),
      bullet("Miriam Cardenas — \"Outstanding Quality and Expertise!\" — The vector images I received were perfect! They captured every detail of my design with precision. Excellent work!"),
      bullet("Fatina Malik — \"Fast and Quality Service\" — Quick, professional, and high-quality vector artwork. I couldn’t be happier with the results. Highly recommend!"),
      bullet("Elena — \"A True Partner in Our Growth\" — I’m amazed at the accuracy and clarity of the vector images. They turned out exactly as I envisioned. Fantastic service!"),
      body("Quote Form — same fields as Digitizing page."),

      divider(),
      heading2("2.3  About Page  (/about-2/)"),
      body("Hero Banner: Dark background with office team working at computers. Heading: 'About Us' in bold white."),
      body("Main content: \"We are a dynamic team of 200 professionals, specializing in diverse areas to provide comprehensive digital and customization solutions. Our team includes 20 Level 5 Digitizers, 25 Web Developers, and 25 Vector and Graphic Designers, all dedicated to delivering top-tier services.\""),
      body("\"We have been serving businesses across the USA and UK, helping them grow with our expertise in Graphics Designing, Vector Art, Digitizing, and Web Development. With over 14 years of industry experience, we take pride in offering innovative, high-quality solutions tailored to our clients’ needs. Beyond digital services, we are a one-stop solution for garment customization, crafting everything from leather jackets to sublimated game uniforms, caps, and patches—all with a premium quality guarantee.\""),
      body("Core Values (6 items):"),
      bullet("Quality First"),
      bullet("Customer-Centric Approach"),
      bullet("Innovation & Creativity"),
      bullet("Integrity & Transparency"),
      bullet("Teamwork & Collaboration"),
      bullet("Commitment to Growth"),

      body("Testimonials (4 reviews, 4.5 stars each):"),
      bullet("Pricilia Doe — Rated 4.5/5 — \"We are extremely pleased with the website developed for us. The team was professional, efficient, and brought our vision to life with exceptional design and functionality.\""),
      bullet("Daniel Johnson — Rated 4.5/5 — \"We are thrilled with the custom sublimated uniforms we received! The team was attentive to our design requirements and delivered high-quality, vibrant uniforms.\""),
      bullet("Mark Hoffman — Rated 4.5/5 — (Same as Daniel’s review about custom sublimated uniforms)"),
      bullet("Ron — Rated 4.5/5 — \"We are extremely satisfied with the digitizing service provided. The team did an excellent job converting our logo into a high-quality, clean, and precise digital format.\""),
      body("CTA: 'Have a Project on mind? We can help you bring your ideas to life. Let’s talk about what we can build and raise together.'"),
      body("'Connect with us!' — 'Unlocking endless possibilities with top-tier digital and customization solutions. Let’s partner to build a thriving and successful business. With over 14 years of experience...'"),

      divider(),
      heading2("2.4  Contact Page  (/contact/)"),
      body("Hero: Dark background, heading 'Contact' in white bold. Red underline accent."),
      body("Deep red section with white text and icons:"),
      bullet("We are here to help!"),
      bullet("Location icon — Garden City, IDAHO USA"),
      bullet("Phone icon — +1 (859) 203-7170"),
      bullet("Location icon — Ilford, Essex. London UK"),
      bullet("Phone icon — +44 7459522271"),
      body("Social: 'Follow us' — Facebook | Twitter | YouTube icons"),
      body("Contact Form: 'Send us a message' — First Name | Last Name | Email | Subject | Comment or Message | Send Message button"),

      pb(),

      // ══════════════════════════════════════════════════════════
      // SECTION 3 — NEW WEBSITE PROMPT
      // ══════════════════════════════════════════════════════════
      heading1("SECTION 3 — NEW WEBSITE DEVELOPMENT PROMPT"),
      body("This section is the complete AI / developer prompt to build the new website from scratch. Paste this entire prompt into your preferred AI code generator (Claude, GPT-4, Cursor, Bolt, etc.) or hand it to your developer team."),

      divider(),
      redBox([
        "╔══════════════════════════════════════════════════════════╗",
        "║      FULL WEBSITE DEVELOPMENT PROMPT — START HERE       ║",
        "╚══════════════════════════════════════════════════════════╝",
      ]),
      new Paragraph({ spacing: { before: 200 }, children: [] }),

      heading2("3.1  Project Overview"),
      body("Build a single-page / multi-page professional website for a Vector Art and Embroidery Digitizing business. The website should be visually stunning, fast-loading, fully responsive (mobile-first), and themed around the craft of stitching, needlework, and vector art. The overall feeling should be premium, bold, and craft-proud."),
      twoColTable([
        ["Business Name",     "[YOUR COMPANY NAME HERE]"],
        ["Business Type",     "Vector Art & Embroidery Digitizing Services"],
        ["Target Market",     "USA & UK — Print shops, garment brands, sports teams, small businesses"],
        ["Brand Personality", "Bold, precise, premium-craft, professional, warm"],
        ["Tone of Voice",     "Confident, welcoming, expert, creative"],
        ["Tagline",           "[Your tagline here — e.g.: 'Stitch Your Vision Into Reality']"],
      ]),

      divider(),
      heading2("3.2  Color Theme"),
      body("Strictly use only these three colors and their shades. No other brand colors should be introduced."),
      twoColTable([
        ["Primary — Deep Red",      "#8B0000 (Dark Crimson) — used for headings, CTA buttons, cards, accents, footer bg"],
        ["Secondary — Pure White",  "#FFFFFF — used for backgrounds, text on dark sections, cards"],
        ["Tertiary — Black",        "#1A1A1A (near-black) — used for body text, navbar, section dividers"],
        ["Accent Red (Bright)",     "#C0392B — used for hover states, highlighted words, badges"],
        ["Off-White Background",    "#F9F5F0 — used for alternating section backgrounds"],
        ["Light Grey",              "#F0F0F0 — used for code backgrounds and subtle dividers"],
        ["Gold (stars only)",       "#F1C40F — used exclusively for review star ratings"],
      ]),

      divider(),
      heading2("3.3  Typography & Fonts"),
      body("The font strategy combines a decorative stitching-style display font for headings with a clean readable sans-serif for body text."),

      heading3("Display / Heading Font — Stitching Style"),
      body("Import from Google Fonts or similar. Recommended options:"),
      bullet("'Emilys Candy' — Google Fonts — decorative, stitched letterform feel"),
      bullet("'Special Elite' — Google Fonts — typewriter/stitch machine feel"),
      bullet("'Rye' — Google Fonts — bold western stitching aesthetic"),
      bullet("'Playfair Display' — Google Fonts — elegant serif, great for premium brands"),
      body("Use the chosen display font for: H1, H2, section titles, hero text, logo text."),
      body("CSS import example:"),
      code("@import url('https://fonts.googleapis.com/css2?family=Rye&family=Special+Elite&display=swap');"),

      heading3("Body / UI Font"),
      bullet("'Inter' — Google Fonts — clean modern sans-serif"),
      bullet("'DM Sans' — Google Fonts — geometric, highly readable"),
      body("Use body font for: paragraphs, nav links, button labels, captions, form fields."),

      heading3("Typography Scale"),
      twoColTable([
        ["H1 (Hero headline)", "72px / 4.5rem — Display font — White or Red"],
        ["H2 (Section title)", "48px / 3rem — Display font — Black or Red"],
        ["H3 (Sub-section)",   "32px / 2rem — Body font Bold — Red or Black"],
        ["H4 (Card title)",    "22px / 1.375rem — Body font SemiBold — Black"],
        ["Body text",          "16px / 1rem — Body font Regular — #4A4A4A"],
        ["Small / Caption",    "13px / 0.8rem — Body font — Grey #888888"],
        ["Button label",       "15px / 0.94rem — Body font Bold — White or Black"],
        ["Nav links",          "14px / 0.875rem — Body font SemiBold — Black or White"],
      ]),

      divider(),
      heading2("3.4  Background Animations"),
      body("The most distinctive feature of this website is its stitching-themed background animations. These should be implemented using CSS animations, SVG path animations, and/or Canvas/WebGL."),

      heading3("Animation 1 — Thread Drawing (SVG Path Animation)"),
      body("On the Hero section, animate a decorative thread path being drawn across the background. Use SVG stroke-dashoffset animation:"),
      code("/* CSS */"),
      code(".thread-path {"),
      code("  stroke-dasharray: 2000;"),
      code("  stroke-dashoffset: 2000;"),
      code("  animation: drawThread 4s ease forwards;"),
      code("}"),
      code("@keyframes drawThread {"),
      code("  to { stroke-dashoffset: 0; }"),
      code("}"),
      body("The thread should be a decorative curving line in red or white across the background. Can also include multiple overlapping curved paths for a layered stitched look."),

      heading3("Animation 2 — Needle Pulse"),
      body("A small animated needle/pin icon that moves up and down (simulating stitching motion) in the hero or CTA section. Implement with CSS keyframe animation:"),
      code("@keyframes stitch {"),
      code("  0%   { transform: translateY(0px); }"),
      code("  50%  { transform: translateY(-18px); }"),
      code("  100% { transform: translateY(0px); }"),
      code("}"),
      code(".needle { animation: stitch 0.8s ease-in-out infinite; }"),

      heading3("Animation 3 — Dotted Stitch Border"),
      body("Section dividers / borders styled to look like a dashed stitching seam:"),
      code("border-top: 3px dashed #8B0000;"),
      code("/* OR use an SVG pattern of small rectangles simulating cross-stitch */"),

      heading3("Animation 4 — Cross-Stitch Background Texture"),
      body("Apply a very subtle cross-stitch or grid pattern as an SVG background to alternating sections:"),
      code("background-image: url(\"data:image/svg+xml,%3Csvg ...\");"),
      body("The pattern should be extremely subtle (5-8% opacity) so it adds texture without distracting from content."),

      heading3("Animation 5 — Vector Path Reveal on Scroll"),
      body("As the user scrolls to the 'Our Work' portfolio section, each image card should animate in with a stroke/outline that draws around the card border before the image fades in. This simulates a pen/needle tracing the shape."),

      heading3("Animation 6 — Counter Number Roll"),
      body("The stats section (+350,849 Custom Orders, +8,948,609 Artworks, +7,894,800 Happy Clients) should use animated count-up numbers triggered when the section enters the viewport. Use IntersectionObserver + setInterval."),

      heading3("Animation 7 — Embroidery Frame Loader"),
      body("The initial page loader (show for max 1.5 seconds) should display an animated embroidery hoop being stitched — an SVG circle drawing itself with red thread, then fading out."),

      divider(),
      heading2("3.5  Page Structure & All Pages"),

      heading3("HEADER / NAVBAR"),
      body("Position: Fixed at top. Background: White with very subtle shadow. Height: 70px."),
      body("Left: Logo — Company name in display (stitching) font. Icon: A stylized needle-thread icon beside the name. Red accent on part of logo."),
      body("Right: Hamburger icon (three lines) — opens a full-overlay dark mobile menu OR use a horizontal nav on desktop."),
      body("Desktop Nav Links: Home | Services (dropdown) | Our Work | About | Contact | [Get A Quote] button"),
      body("'Get A Quote' button: Deep red background (#8B0000), white text, rounded pill shape, slight shadow. Hover: brightens to #C0392B."),
      body("On scroll: navbar transitions to white with red bottom border (1px solid red)."),

      heading3("HOME PAGE — FULL STRUCTURE"),
      body("1. HERO SECTION"),
      body("Full-viewport height. Background: dark overlay (rgba 0,0,0,0.65) over a high-quality image of an embroidery machine (multi-needle industrial, thread bobbins, colorful threads). OR use a looping background video of embroidery machine in action."),
      body("Centered content:"),
      bullet("Tag above headline: small red all-caps badge: 'PROFESSIONAL EMBROIDERY & VECTOR ART'"),
      bullet("Main Headline H1: '[Your Tagline Here]' — display stitching font — white — animated with word-by-word fade-in"),
      bullet("Sub-headline: 'Step into a world where ideas come to life and possibilities are endless. We are dedicated to transforming your vision into something extraordinary, helping you leave a lasting impression and stand out from the crowd. Let us make greatness happen!' — white — Inter font"),
      bullet("Two CTA buttons: [Get A Quote] (red filled) + [View Our Work] (white outlined)"),
      bullet("Animated thread SVG path drawing across the background"),
      bullet("Scroll-down indicator: bouncing arrow at bottom"),

      body("2. SERVICES OVERVIEW SECTION"),
      body("Background: Off-white (#F9F5F0). Stitched border top."),
      body("Section badge: 'WHAT WE DO'"),
      body("Section heading: 'Our Services' (display font, red)"),
      body("Three service cards in a row (or stacked on mobile). Each card:"),
      bullet("Icon (SVG, needle/thread themed for Digitizing; pen tool for Vector; screen for Web Dev)"),
      bullet("Card title: bold display font"),
      bullet("Description paragraph"),
      bullet("'Learn More' link in red with arrow"),
      body("Service 1: Embroidery Digitizing — Convert your creative concepts into meticulously crafted, embroidery-ready files. We deliver high-quality results tailored to your specifications with precision, fast turnaround, and exceptional attention to detail. Excellence in every stitch."),
      body("Service 2: Vector Art Conversion — Transform your designs into high-quality, scalable vector graphics. Sharp, precise vector files ideal for printing, branding, and digital applications. Flawless results with professional craftsmanship."),
      body("Service 3: Website Development — Establish a powerful online presence with professional website development. Visually stunning, functional, user-centric websites — fully responsive and customized to meet your business objectives."),

      body("3. EMBROIDERY DIGITIZING FEATURE SECTION"),
      body("Background: Off-white. Large section title (display font)."),
      body("Split layout: Text column + image column."),
      body("Text side: Deep red rounded card (#8B0000) with white text:"),
      bullet("Heading: 'Maximize the Impact of Your Creative Vision'"),
      bullet("Para: 'With our premium embroidery digitizing services, we specialize in converting corporate logos, intricate patterns, and custom artwork into meticulously crafted, embroidery-ready files with precision and expertise.'"),
      bullet("Para: 'Our team of skilled professionals ensures every detail is accurately replicated, delivering superior quality tailored to your exact specifications. Whether it is a simple design or a complex pattern, we bring your ideas to life with unmatched accuracy, care, and attention to detail.'"),
      body("Image side: Grid of 3-4 embroidery work samples. Types: patches, crests, logos on garments, 3D puff embroidery, cap embroidery."),
      body("Text overlay on images: 'ATTENTION TO DETAIL | FASTEST TURNAROUND | AFFORDABLE PRICES'"),

      body("4. OUR PROMISE SECTION"),
      body("Background: White. Section heading: 'Our Promise'."),
      body("Five icon cards in 2+2+1 grid layout. Each: Icon (PNG/SVG) + bold label below."),
      bullet("Precision Redefined — Bullseye/dartboard SVG icon"),
      bullet("Excellence — Excellence seal badge SVG"),
      bullet("Satisfaction Guaranteed — Satisfaction stamp SVG"),
      bullet("Quick Turn-Around Time — Circular clock SVG"),
      bullet("24/7 Support — Person surrounded by service icons SVG"),

      body("5. VECTOR ART FEATURE SECTION"),
      body("Background: Very light grey or white. Deep red rounded card (#8B0000):"),
      bullet("Headline: 'Transform Ideas into Vectors That Wow!'"),
      bullet("Sub: 'Crisp. Scalable. Perfect. Our vector art services turn your designs into pixel-perfect masterpieces, ready for print, embroidery, or digital use.'"),
      bullet("'Why Vector Art?' sub-heading + 3 bold bullets"),
      bullet("No Pixelation — Crystal-clear quality, no matter the size."),
      bullet("Easy Edits — Effortlessly tweak colors, shapes, and designs."),
      bullet("Multi-Purpose Use — Perfect for logos, branding, and large-scale printing."),

      body("6. HOW WE WORK SECTION"),
      body("Background: White. Section heading: 'How We Work'. Horizontal step-timeline on desktop, vertical on mobile."),
      body("5 steps with icons and connector lines:"),
      bullet("1. Upload your Artwork"),
      bullet("2. Design & Development"),
      bullet("3. Product Customization"),
      bullet("4. Quality Assurance"),
      bullet("5. Timely Delivered"),

      body("7. CTA BANNER — CONVERT YOUR DESIGN TODAY"),
      body("Background: White. Centered layout."),
      body("Heading (display font, large): 'Convert Your Design Today!'"),
      body("Sub-text: 'Let’s turn your creativity into scalable perfection. Get started now!'"),
      body("Button: 'Get Quote' — outlined, rounded rectangle, black border + text, hover fills red."),

      body("8. OUR WORK PORTFOLIO SECTION"),
      body("Background: Light cream (#F9F5F0). Section heading: 'Our Work'."),
      body("Masonry or 3-column grid of portfolio images. Categories filterable by: Embroidery | Vector Art | Patches | Caps | Sports Uniforms."),
      body("Each image card: on hover, a red outline traces around it (SVG path animation), then shows a slight overlay with a 'View' button."),
      body("Image types to include (stock/royalty-free alternatives if needed):"),
      bullet("Embroidered circular patch — bold graphic design on dark fabric"),
      bullet("Golden panther/animal patch on hat"),
      bullet("Leather jacket with back embroidery crest"),
      bullet("Sports sublimation kit on athlete"),
      bullet("Logo crests and emblems (eagle, snake, shield styles)"),
      bullet("3D puff cap embroidery close-up"),
      bullet("Vector artwork samples — black & white line art, solid color fills, dotted halftone"),

      body("9. WHY CHOOSE US SECTION"),
      body("Background: Off-white. Section heading: 'Why Choose Us?'"),
      body("6 icon cards (2 rows \xd7 3 cols on desktop, 1 col on mobile). Each: circular icon with red bg, white icon, bold label below."),
      bullet("Expert Craftsmanship"),
      bullet("Custom-Tailored Solutions"),
      bullet("Fast Turnaround"),
      bullet("Attention to Detail"),
      bullet("All Formats Available"),
      bullet("24/7 Customer Support"),

      body("10. SPORTS WEAR / APPAREL SECTION"),
      body("Full-width background image (athlete in action — football, tennis, or basketball — wearing branded kit). Dark overlay."),
      body("Left-aligned white text:"),
      bullet("Category tag: 'Sports Wear'"),
      bullet("Heading: 'Gear Up. Stand Out'"),
      bullet("Sub-text: 'Push your limits, crush your goals, and look unstoppable while doing it. Our sportswear is designed to move with you, combining performance, comfort, and style to help you own every moment.'"),
      body("Feature list (2 cols, 3 rows):"),
      bullet("Breathable Fabrics   |   Unmatched Comfort"),
      bullet("Flexible Fit         |   Durable Performance"),
      bullet("Stylish Designs      |   Precision Craftsmanship"),

      body("11. ANIMATED STATS SECTION"),
      body("Background: Dark (#1A1A1A) with very subtle sports background image at low opacity. Full-width."),
      body("Three counters centered with icons, white text, animated count-up on scroll:"),
      bullet("+350,849 — CUSTOM ORDERS"),
      bullet("+8,948,609 — NUMBER OF ARTWORKS"),
      bullet("+7,894,800 — HAPPY CLIENTS"),
      body("Separator lines between each stat. Icon above each counter."),

      body("12. COLLABORATE / PARTNER CTA"),
      body("Background: White. Centered. Section heading: 'Connect with us! Let’s Collaborate to Build a Thriving Business'"),
      body("Body: 'When you partner with us, you’re not just growing your business alone. We are committed to supporting your success and dedicated to contributing to the growth of your entire team and organization.'"),

      body("13. TESTIMONIALS / REVIEWS SECTION"),
      body("Background: White. Section heading: 'Don’t Just Take Our Words'. Carousel/slider of testimonial cards:"),
      body("Each card: 4 gold stars | Quote title in bold | Review body text | Reviewer name below."),
      bullet("Michelle Owens — 'Vector Images are Perfect' — [full text as above in Section 1.3M]"),
      bullet("Herschelle Hermans — 'Exceptional Service and Support' — [full text]"),
      bullet("Nelson — 'Perfect Vector Images' — [full text]"),

      body("14. NEWSLETTER SUBSCRIBE SECTION"),
      body("Background: Deep Red (#8B0000). White text. Section heading: 'Subscribe'"),
      body("Sub-text: 'Stay updated with our latest offers and news.'"),
      body("Email input field (white bg, black border-radius) + 'I’m Interested' button (white outlined)."),

      body("15. FOOTER"),
      body("Background: Black (#1A1A1A). White text. Four columns:"),
      bullet("Col 1: Logo + short company bio + social links (Facebook, Twitter, YouTube, Instagram)"),
      bullet("Col 2: Services — Embroidery Digitizing | Vector Art | Web Development | Custom Garments"),
      bullet("Col 3: Quick Links — Home | About | Our Work | Contact | Get A Quote"),
      bullet("Col 4: Contact Info — USA address + phone | UK address + phone | Email links"),
      body("Bottom bar: '© 2026 [Company Name]. All rights reserved.' | Privacy Policy | Terms of Service"),

      pb(),

      heading3("DIGITIZING SERVICE PAGE"),
      body("URL: /services/digitizing/"),
      body("Hero banner: Dark background — embroidery supplies (thread spools, thimble, sewing buttons). Red page title 'Digitizing'. White subtitle: 'Stitching Your Vision, One Pixel at a Time.' Red divider underline."),
      body("Section: 'Professional Digitizing Services' — intro paragraph + 4 feature badges + Get Quote button"),
      body("3-step process section"),
      body("Gallery: 3D Embroidery | Complex Artwork | Embroidery for Caps"),
      body("Quality promise cards"),
      body("Testimonials"),
      body("FAQ accordion"),
      body("Quote form (Name | Email | Phone | Size | Notes | File Upload | Submit)"),

      heading3("VECTOR ART SERVICE PAGE"),
      body("URL: /services/vector/"),
      body("Hero banner: Dark design workspace background. Red title 'Vector-Art'. White subtitle: 'Precision in Every Line, Art in Every Design.'"),
      body("Section: 'Professional Vector Art Conversion Services' + '60,000+ Happy Customers Since 2014'"),
      body("Educational sections: What is Vector Art? | What is it used for?"),
      body("3-step process"),
      body("Portfolio gallery: Black & White | Solid Colors | Dotted Half Tones"),
      body("Testimonials"),
      body("Quote form"),

      heading3("ABOUT PAGE"),
      body("URL: /about/"),
      body("Hero: Team at work. 'About Us' heading."),
      body("Company story and stats. Core values (6). Testimonials (4). Dual CTA."),

      heading3("CONTACT PAGE"),
      body("URL: /contact/"),
      body("Hero header. Deep red contact info section with 2 office addresses + phones + social. White contact form section."),

      pb(),

      // ══════════════════════════════════════════════════════════
      // SECTION 4 — TECHNICAL SPECIFICATIONS
      // ══════════════════════════════════════════════════════════
      heading1("SECTION 4 — TECHNICAL SPECIFICATIONS"),

      heading2("4.1  Tech Stack Recommendations"),
      twoColTable([
        ["Frontend Framework",    "React.js (Next.js for SSR/SEO) OR plain HTML5/CSS3/JS"],
        ["CSS Framework",         "Tailwind CSS — with custom color config for red/black/white"],
        ["Animation Library",     "GSAP (GreenSock) for scroll animations + SVG path drawing"],
        ["Icons",                 "Lucide Icons or Heroicons (SVG-based, lightweight)"],
        ["Fonts",                 "Google Fonts — Rye (display) + Inter (body)"],
        ["Form Handling",         "FormSubmit.co (no-backend) OR Node.js + Nodemailer"],
        ["Hosting",               "Vercel (Next.js) OR Netlify (static) OR cPanel shared hosting"],
        ["CMS (optional)",        "Sanity.io or Contentful for managing portfolio images + testimonials"],
        ["Image Optimization",    "Next.js Image component OR Cloudinary for auto-WebP conversion"],
        ["SEO",                   "next-seo package, sitemap.xml, robots.txt, OpenGraph meta tags"],
      ]),

      divider(),
      heading2("4.2  Responsive Breakpoints"),
      twoColTable([
        ["Mobile",   "< 640px — single column, stacked nav, compact typography"],
        ["Tablet",   "640px – 1024px — 2-column grids, hamburger nav"],
        ["Desktop",  "> 1024px — full 3-column grids, horizontal nav"],
        ["Wide",     "> 1440px — max content width 1280px, centered"],
      ]),

      divider(),
      heading2("4.3  Image & Asset Specifications"),
      body("All portfolio images should be embroidery/vector art focused. Use royalty-free sources or real client work. Image types:"),
      twoColTable([
        ["Embroidery patches",       "Close-up on dark fabric, sharp details, varied shapes (circle, shield, custom)"],
        ["Vector art samples",       "Clean flat illustrations, logos, icons in red/black/white theme"],
        ["Cap embroidery",           "Front-view caps with logos, 3D puff embroidery close-ups"],
        ["Jacket embroidery",        "Leather or bomber jackets with large back crests"],
        ["Sports uniforms",          "Athletes in sublimated kits, team uniforms with number prints"],
        ["Process images",           "Embroidery machine in action, thread close-ups, designer at computer"],
        ["Hero background",          "Industrial multi-needle embroidery machine (TAJIMA style), dramatic lighting"],
      ]),

      divider(),
      heading2("4.4  SEO & Metadata"),
      twoColTable([
        ["Title Tag (Home)",         "[Company Name] | Professional Vector Art & Embroidery Digitizing"],
        ["Meta Description",         "Premium embroidery digitizing and vector art services for USA & UK. Fast turnaround, all formats, 14+ years experience. Get a free quote today."],
        ["Keywords",                 "embroidery digitizing, vector art conversion, embroidery file formats, DST PES EMB, raster to vector, logo digitizing, patch design"],
        ["Schema Markup",            "LocalBusiness schema with addresses, phones, hours"],
        ["OpenGraph",                "Custom OG image (1200x630px), title, description"],
      ]),

      divider(),
      heading2("4.5  Performance Targets"),
      twoColTable([
        ["PageSpeed Score",     "90+ on Mobile, 95+ on Desktop"],
        ["LCP",                 "< 2.5 seconds (Largest Contentful Paint)"],
        ["CLS",                 "< 0.1 (Cumulative Layout Shift)"],
        ["FID",                 "< 100ms (First Input Delay)"],
        ["Image Format",        "WebP with JPEG fallback"],
        ["Font Loading",        "font-display: swap to prevent FOIT"],
        ["JS Bundle",           "< 150KB gzipped (code-split by route)"],
      ]),

      pb(),

      // ══════════════════════════════════════════════════════════
      // SECTION 5 — ANIMATION IMPLEMENTATION GUIDE
      // ══════════════════════════════════════════════════════════
      heading1("SECTION 5 — COMPLETE ANIMATION CODE GUIDE"),

      heading2("5.1  Hero Thread Drawing Animation (SVG)"),
      body("Place this SVG behind the hero content. It draws a decorative looping thread path on load:"),
      code("<svg viewBox='0 0 1440 800' class='hero-thread'>"),
      code("  <path id='thread1'"),
      code("    d='M0,400 C200,100 400,700 600,300 S900,500 1100,200 S1440,400 1440,400'"),
      code("    fill='none' stroke='#8B0000' stroke-width='2' opacity='0.4'"),
      code("    stroke-dasharray='3000' stroke-dashoffset='3000'/>"),
      code("  <path id='thread2'"),
      code("    d='M0,600 C300,200 500,800 800,350 S1100,600 1440,300'"),
      code("    fill='none' stroke='#FFFFFF' stroke-width='1.5' opacity='0.2'"),
      code("    stroke-dasharray='2500' stroke-dashoffset='2500'/>"),
      code("</svg>"),
      code(""),
      code("/* CSS */"),
      code("#thread1 { animation: drawThread 5s ease-out 0.5s forwards; }"),
      code("#thread2 { animation: drawThread 6s ease-out 1s forwards; }"),
      code("@keyframes drawThread {"),
      code("  to { stroke-dashoffset: 0; }"),
      code("}"),

      heading2("5.2  Stitched Divider Pattern"),
      body("Use this CSS for section dividers that look like a sewing seam:"),
      code(".stitch-divider {"),
      code("  border: none;"),
      code("  border-top: 3px dashed #8B0000;"),
      code("  position: relative;"),
      code("  margin: 48px 0;"),
      code("}"),
      code(".stitch-divider::before {"),
      code("  content: '✂';"),
      code("  position: absolute;"),
      code("  left: 50%;"),
      code("  top: -14px;"),
      code("  transform: translateX(-50%);"),
      code("  font-size: 20px;"),
      code("  color: #8B0000;"),
      code("  background: #fff;"),
      code("  padding: 0 8px;"),
      code("}"),

      heading2("5.3  Needle Stitch Animation"),
      code("<div class='needle-container'>"),
      code("  <svg class='needle' width='40' height='80' viewBox='0 0 40 80'>"),
      code("    <!-- needle body -->"),
      code("    <rect x='18' y='5' width='4' height='50' rx='2' fill='#1A1A1A'/>"),
      code("    <!-- needle eye hole -->"),
      code("    <ellipse cx='20' cy='20' rx='3' ry='5' fill='#F9F5F0'/>"),
      code("    <!-- needle tip -->"),
      code("    <polygon points='16,55 24,55 20,70' fill='#1A1A1A'/>"),
      code("    <!-- red thread -->"),
      code("    <path d='M20,20 Q35,40 20,70' fill='none' stroke='#8B0000' stroke-width='1.5'/>"),
      code("  </svg>"),
      code("</div>"),
      code(""),
      code(".needle { animation: stitchMotion 1.2s ease-in-out infinite; }"),
      code("@keyframes stitchMotion {"),
      code("  0%   { transform: translateY(0)  rotate(0deg); }"),
      code("  30%  { transform: translateY(-20px) rotate(-5deg); }"),
      code("  60%  { transform: translateY(5px) rotate(2deg); }"),
      code("  100% { transform: translateY(0) rotate(0deg); }"),
      code("}"),

      heading2("5.4  Portfolio Card Hover — Outline Trace"),
      code(".portfolio-card {"),
      code("  position: relative;"),
      code("  overflow: hidden;"),
      code("}"),
      code(".portfolio-card::after {"),
      code("  content: '';"),
      code("  position: absolute;"),
      code("  inset: 0;"),
      code("  border: 3px solid #8B0000;"),
      code("  transform: scale(0.8);"),
      code("  opacity: 0;"),
      code("  transition: transform 0.4s ease, opacity 0.4s ease;"),
      code("}"),
      code(".portfolio-card:hover::after {"),
      code("  transform: scale(1);"),
      code("  opacity: 1;"),
      code("}"),

      heading2("5.5  Animated Counter (JavaScript)"),
      code("function animateCounter(el, target, duration = 2000) {"),
      code("  let start = 0;"),
      code("  const increment = target / (duration / 16);"),
      code("  const timer = setInterval(() => {"),
      code("    start += increment;"),
      code("    if (start >= target) { el.textContent = '+' + target.toLocaleString(); clearInterval(timer); }"),
      code("    else { el.textContent = '+' + Math.floor(start).toLocaleString(); }"),
      code("  }, 16);"),
      code("}"),
      code(""),
      code("const observer = new IntersectionObserver((entries) => {"),
      code("  entries.forEach(e => {"),
      code("    if (e.isIntersecting) {"),
      code("      animateCounter(document.getElementById('stat1'), 350849);"),
      code("      animateCounter(document.getElementById('stat2'), 8948609);"),
      code("      animateCounter(document.getElementById('stat3'), 7894800);"),
      code("      observer.disconnect();"),
      code("    }"),
      code("  });"),
      code("});"),
      code("observer.observe(document.getElementById('stats-section'));"),

      heading2("5.6  Cross-Stitch SVG Background Texture"),
      code("background-image: url(\"data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg'"),
      code("  width='20' height='20'%3E"),
      code("  %3Cline x1='0' y1='0' x2='20' y2='20' stroke='%238B0000' stroke-width='0.5' opacity='0.08'/%3E"),
      code("  %3Cline x1='20' y1='0' x2='0' y2='20' stroke='%238B0000' stroke-width='0.5' opacity='0.08'/%3E"),
      code("%3C/svg%3E\");"),
      code("background-size: 20px 20px;"),

      pb(),

      // ══════════════════════════════════════════════════════════
      // SECTION 6 — COPY / CONTENT TEMPLATES
      // ══════════════════════════════════════════════════════════
      heading1("SECTION 6 — COPYWRITING TEMPLATES"),

      heading2("6.1  Homepage Headline Options"),
      body("Choose one or combine elements:"),
      twoColTable([
        ["Option A", "Stitch Your Vision Into Reality"],
        ["Option B", "Precision in Every Thread, Art in Every Pixel"],
        ["Option C", "We Digitize Your World, One Stitch at a Time"],
        ["Option D", "From Idea to Embroidery — Excellence Every Step"],
        ["Option E", "Your Brand. Stitched Perfectly."],
      ]),

      heading2("6.2  Taglines for Service Cards"),
      twoColTable([
        ["Embroidery Digitizing", "Excellence in every stitch — converting your art into thread-perfect reality"],
        ["Vector Art",            "Crisp, scalable, flawless — your designs at any size, any format"],
        ["Web Development",       "Websites as precise as our stitches — built to convert and impress"],
      ]),

      heading2("6.3  CTA Button Copy Options"),
      twoColTable([
        ["Primary CTA",   "Get A Free Quote"],
        ["Secondary CTA", "View Our Work"],
        ["Service Pages",  "Start My Order"],
        ["Contact",       "Send A Message"],
        ["Newsletter",    "I'm Interested"],
        ["Footer",        "Get Quote Now"],
      ]),

      pb(),

      // ══════════════════════════════════════════════════════════
      // SECTION 7 — IMAGE SOURCING GUIDE
      // ══════════════════════════════════════════════════════════
      heading1("SECTION 7 — IMAGE & ASSET SOURCING GUIDE"),

      heading2("7.1  Royalty-Free Image Sources"),
      body("Use these websites to source high-quality images for the website. All allow commercial use:"),
      twoColTable([
        ["Unsplash",      "https://unsplash.com — search: 'embroidery machine', 'thread spool', 'stitching', 'fabric close-up'"],
        ["Pexels",        "https://pexels.com — search: 'sewing', 'needle thread', 'embroidery hoop', 'textile'"],
        ["Freepik",       "https://freepik.com — search: 'vector art', 'embroidery digitizing', 'patch design' (free with attribution)"],
        ["Pixabay",       "https://pixabay.com — fully free, no attribution needed"],
        ["Vecteezy",      "https://vecteezy.com — free SVG embroidery vectors and illustrations"],
        ["SVGRepo",       "https://svgrepo.com — needle, thread, sewing, scissors icons (free SVG)"],
      ]),

      heading2("7.2  Recommended Search Keywords"),
      body("Use these keywords to find the most relevant images:"),
      bullet("'industrial embroidery machine' — for hero background"),
      bullet("'embroidery hoop close-up' — for section backgrounds"),
      bullet("'colorful thread spools' — for digitizing page hero"),
      bullet("'leather jacket back embroidery' — for portfolio"),
      bullet("'embroidered patch on black fabric' — for portfolio"),
      bullet("'3D puff embroidery cap' — for portfolio"),
      bullet("'sports team sublimation uniform' — for sportswear section"),
      bullet("'vector graphic design workspace' — for vector page hero"),
      bullet("'needle thread close-up macro' — for decorative backgrounds"),
      bullet("'cross-stitch fabric texture' — for background texture"),

      heading2("7.3  Icon Recommendations (Free SVG)"),
      body("All icons should be SVG format, stroke-based (not filled) where possible, in red or black:"),
      twoColTable([
        ["Needle + Thread",        "Search 'needle thread SVG' on SVGRepo — use for digitizing service icon"],
        ["Pen Tool / Vector Node", "Search 'bezier curve' or 'pen tool' on Heroicons"],
        ["Target/Bullseye",        "Lucide: 'target' icon — for Precision Redefined"],
        ["Clock/Timer",            "Lucide: 'clock' icon — for Quick Turnaround"],
        ["Star/Excellence Badge",  "Lucide: 'award' icon — for Excellence"],
        ["Check/Guarantee",        "Lucide: 'badge-check' icon — for Satisfaction Guaranteed"],
        ["Headphones/Support",     "Lucide: 'headphones' icon — for 24/7 Support"],
        ["Upload Arrow",           "Lucide: 'upload-cloud' — for How We Work Step 1"],
        ["Scissors",               "Search SVGRepo 'scissors' — use as decorative divider element"],
      ]),

      divider(),
      new Paragraph({ spacing: { before: 400, after: 100 }, alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "END OF DOCUMENT", font: "Arial Black", size: 28, color: RED, bold: true })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 60, after: 60 },
        children: [new TextRun({ text: "This document was auto-generated by Claude (Cowork Mode) after a full live exploration of fuxiongraphix.com", font: "Arial", size: 18, color: GREY, italics: true })] }),
      new Paragraph({ alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "Prepared for Nabika | May 2026", font: "Arial", size: 18, color: GREY, italics: true })] }),
    ]
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync('/sessions/nifty-stoic-clarke/mnt/outputs/Website_Build_Prompt_VectorArt_Embroidery.docx', buffer);
  console.log('Document written successfully!');
}).catch(err => {
  console.error('Error:', err);
  process.exit(1);
});
