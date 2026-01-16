const pptxgen = require("pptxgenjs");

function createPresentation() {
  const pptx = new pptxgen();
  pptx.layout = "LAYOUT_16x9";
  pptx.author = "LegalFlow AI";
  pptx.title = "LegalFlow AI - Sales Presentation";

  // Define color scheme
  const colors = {
    primary: "1e3a8a",      // Navy blue
    primaryLight: "3b82f6", // Light blue
    accent: "10b981",       // Green
    white: "FFFFFF",
    dark: "1f2937",
    muted: "64748b",
    lightBg: "f8fafc",
    redBg: "fee2e2",
    redBorder: "dc2626",
    greenBg: "dcfce7",
    greenBorder: "16a34a"
  };

  // Slide 1: Title Slide
  const slide1 = pptx.addSlide();
  slide1.background = { fill: colors.primary };

  slide1.addText("⚖️ LegalFlow AI", {
    x: 0, y: 1.5, w: 10, h: 1.2,
    fontSize: 64, bold: true, color: colors.white,
    align: "center"
  });

  slide1.addText("Your Associate. Your Paralegal. Your Time Back.", {
    x: 0, y: 2.8, w: 10, h: 0.6,
    fontSize: 28, italic: true, color: "e0e7ff",
    align: "center"
  });

  slide1.addShape(pptx.shapes.RECTANGLE, {
    x: 3, y: 3.6, w: 4, h: 0.02,
    fill: { color: colors.accent },
    line: { type: "none" }
  });

  slide1.addText("The Intelligent Email Assistant Built for NY Attorneys", {
    x: 0, y: 4, w: 10, h: 0.5,
    fontSize: 20, color: colors.white,
    align: "center"
  });

  // Slide 2: The Problem
  const slide2 = pptx.addSlide();
  slide2.background = { fill: colors.lightBg };

  slide2.addText("The $150,000 Annual Problem", {
    x: 0.4, y: 0.3, w: 9.2, h: 0.6,
    fontSize: 40, bold: true, color: colors.primary
  });

  // Left box - Old Way
  slide2.addShape(pptx.shapes.RECTANGLE, {
    x: 0.4, y: 1.2, w: 4.5, h: 3.2,
    fill: { color: colors.redBg },
    line: { type: "solid", color: colors.redBorder, pt: 4 }
  });

  slide2.addText("❌ The Old Way", {
    x: 0.6, y: 1.4, w: 4.1, h: 0.5,
    fontSize: 24, bold: true, color: "991b1b"
  });

  slide2.addText([
    { text: "• Manually respond to every client email\n", options: { bullet: true } },
    { text: "• Repeat same updates dozens of times\n", options: { bullet: true } },
    { text: "• Forget tasks buried in emails\n", options: { bullet: true } },
    { text: "• Delay responses during busy periods\n", options: { bullet: true } },
    { text: "• Burn out from inbox overload", options: { bullet: true } }
  ], {
    x: 0.6, y: 2, w: 4.1, h: 2.2,
    fontSize: 14, color: colors.dark, valign: "top"
  });

  // Right box - With LegalFlow
  slide2.addShape(pptx.shapes.RECTANGLE, {
    x: 5.1, y: 1.2, w: 4.5, h: 3.2,
    fill: { color: colors.greenBg },
    line: { type: "solid", color: colors.greenBorder, pt: 4 }
  });

  slide2.addText("✅ With LegalFlow", {
    x: 5.3, y: 1.4, w: 4.1, h: 0.5,
    fontSize: 24, bold: true, color: "166534"
  });

  slide2.addText([
    { text: "• AI drafts responses in seconds\n", options: { bullet: true } },
    { text: "• Attorney reviews and sends\n", options: { bullet: true } },
    { text: "• Auto-extract tasks and deadlines\n", options: { bullet: true } },
    { text: "• Respond in minutes, not hours\n", options: { bullet: true } },
    { text: "• Focus on high-value legal work", options: { bullet: true } }
  ], {
    x: 5.3, y: 2, w: 4.1, h: 2.2,
    fontSize: 14, color: colors.dark, valign: "top"
  });

  slide2.addText("NY attorneys spend 3-5 hours daily on email at $400/hour = $4,000 lost opportunity per day", {
    x: 0.4, y: 4.8, w: 9.2, h: 0.3,
    fontSize: 12, bold: true, color: colors.muted
  });

  // Slide 3: Value Proposition
  const slide3 = pptx.addSlide();
  slide3.background = { fill: colors.lightBg };

  slide3.addText("Save 15-25 Billable Hours Weekly", {
    x: 0.4, y: 0.3, w: 9.2, h: 0.6,
    fontSize: 40, bold: true, color: colors.primary
  });

  // Left - Stats
  slide3.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
    x: 0.6, y: 1.3, w: 4, h: 1.2,
    fill: { color: colors.white },
    line: { type: "none" }
  });
  slide3.addText("3-5", {
    x: 0.6, y: 1.5, w: 4, h: 0.6,
    fontSize: 48, bold: true, color: colors.accent, align: "center"
  });
  slide3.addText("Hours saved daily per attorney", {
    x: 0.6, y: 2.1, w: 4, h: 0.3,
    fontSize: 13, color: colors.muted, align: "center"
  });

  slide3.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
    x: 0.6, y: 2.7, w: 4, h: 1.2,
    fill: { color: colors.white },
    line: { type: "none" }
  });
  slide3.addText("87x", {
    x: 0.6, y: 2.9, w: 4, h: 0.6,
    fontSize: 48, bold: true, color: colors.accent, align: "center"
  });
  slide3.addText("Average ROI for firms", {
    x: 0.6, y: 3.5, w: 4, h: 0.3,
    fontSize: 13, color: colors.muted, align: "center"
  });

  // Right - Example calculation
  slide3.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
    x: 5, y: 1.3, w: 4.5, h: 2.6,
    fill: { color: "eff6ff" },
    line: { type: "solid", color: colors.primaryLight, pt: 2 }
  });

  slide3.addText("For a 20-Attorney Firm:", {
    x: 5.2, y: 1.5, w: 4.1, h: 0.4,
    fontSize: 20, bold: true, color: "1e40af"
  });

  slide3.addText([
    { text: "Monthly Cost:     ", options: {} },
    { text: "$6,000\n", options: { align: "right" } }
  ], {
    x: 5.2, y: 2, w: 4.1, h: 0.3,
    fontSize: 14, color: "475569"
  });

  slide3.addText([
    { text: "Time Saved:     ", options: {} },
    { text: "60 hrs/day\n", options: { align: "right" } }
  ], {
    x: 5.2, y: 2.4, w: 4.1, h: 0.3,
    fontSize: 14, color: "475569"
  });

  slide3.addText([
    { text: "Value @ $400/hr:     ", options: {} },
    { text: "$24,000/day\n", options: { align: "right" } }
  ], {
    x: 5.2, y: 2.8, w: 4.1, h: 0.3,
    fontSize: 14, color: "475569"
  });

  slide3.addText([
    { text: "Monthly Value:     ", options: { bold: true } },
    { text: "$528,000", options: { bold: true } }
  ], {
    x: 5.2, y: 3.4, w: 4.1, h: 0.4,
    fontSize: 18, color: colors.accent
  });

  // Slide 4: Key Features
  const slide4 = pptx.addSlide();
  slide4.background = { fill: colors.lightBg };

  slide4.addText("Built for Attorneys, Not Generic AI", {
    x: 0.4, y: 0.3, w: 9.2, h: 0.6,
    fontSize: 40, bold: true, color: colors.primary
  });

  const features = [
    { title: "✍️ Legal-Specific Responses", desc: "Draft client updates, court notifications, opposing counsel letters—all with appropriate legal tone", x: 0.4 },
    { title: "⚖️ Compliance & Conflict Checking", desc: "Auto-scan for conflicts, deadlines, statute of limitations—NY Rules compliant", x: 0.4 },
    { title: "✅ Intelligent Task Extraction", desc: "Never miss a deadline—extracts court dates, discovery responses, client commitments", x: 0.4 },
    { title: "📊 Practice Management Integration", desc: "Seamless integration with Clio, MyCase—auto-link emails, generate time entries", x: 5.3 },
    { title: "🔒 Bank-Level Security", desc: "SOC 2 certified, attorney-client privilege protected, US-only servers, HIPAA compliant", x: 5.3 },
    { title: "📈 Analytics Dashboard", desc: "Track response times, workload, client satisfaction—identify billing opportunities", x: 5.3 }
  ];

  features.forEach((feature, i) => {
    const y = 1.2 + (i % 3) * 1.0;
    const w = 4.5;

    slide4.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x: feature.x, y, w, h: 0.9,
      fill: { color: colors.white },
      line: { type: "none" }
    });

    slide4.addText(feature.title, {
      x: feature.x + 0.15, y: y + 0.1, w: w - 0.3, h: 0.3,
      fontSize: 16, bold: true, color: colors.primary
    });

    slide4.addText(feature.desc, {
      x: feature.x + 0.15, y: y + 0.4, w: w - 0.3, h: 0.4,
      fontSize: 12, color: "475569"
    });
  });

  // Slide 5: How It Works
  const slide5 = pptx.addSlide();
  slide5.background = { fill: colors.lightBg };

  slide5.addText("Simple 3-Step Workflow", {
    x: 0.4, y: 0.3, w: 9.2, h: 0.6,
    fontSize: 40, bold: true, color: colors.primary
  });

  const steps = [
    { num: "1", title: "Receive Email", desc: "Client sends status inquiry or document request", x: 0.6, bg: "eff6ff" },
    { num: "2", title: "AI Drafts Response", desc: "LegalFlow generates appropriate legal response in 3 seconds", x: 3.5, bg: "eff6ff" },
    { num: "3", title: "Review & Send", desc: "Attorney reviews, edits if needed, and sends—maintaining full control", x: 6.4, bg: colors.greenBg }
  ];

  steps.forEach((step, i) => {
    slide5.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x: step.x, y: 1.5, w: 2.6, h: 2.3,
      fill: { color: colors.white },
      line: { type: "none" }
    });

    slide5.addShape(pptx.shapes.OVAL, {
      x: step.x + 0.95, y: 1.7, w: 0.7, h: 0.7,
      fill: { color: step.bg },
      line: { type: "none" }
    });

    slide5.addText(step.num, {
      x: step.x + 0.95, y: 1.9, w: 0.7, h: 0.35,
      fontSize: 32, bold: true, color: colors.primary, align: "center", valign: "middle"
    });

    slide5.addText(step.title, {
      x: step.x + 0.1, y: 2.6, w: 2.4, h: 0.4,
      fontSize: 18, bold: true, color: colors.primary, align: "center"
    });

    slide5.addText(step.desc, {
      x: step.x + 0.1, y: 3.1, w: 2.4, h: 0.7,
      fontSize: 12, color: "475569", align: "center"
    });

    if (i < 2) {
      slide5.addText("→", {
        x: step.x + 2.7, y: 2.5, w: 0.6, h: 0.5,
        fontSize: 28, color: "cbd5e1", align: "center"
      });
    }
  });

  slide5.addText("⏱️ Total time: 30 seconds vs. 12 minutes manually", {
    x: 0.4, y: 4.8, w: 9.2, h: 0.3,
    fontSize: 12, bold: true, color: colors.muted
  });

  // Slide 6: Pricing
  const slide6 = pptx.addSlide();
  slide6.background = { fill: colors.lightBg };

  slide6.addText("Simple, Transparent Pricing", {
    x: 0.4, y: 0.3, w: 9.2, h: 0.6,
    fontSize: 40, bold: true, color: colors.primary
  });

  // Solo Plan
  slide6.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
    x: 0.6, y: 1.2, w: 2.8, h: 3.2,
    fill: { color: colors.white },
    line: { type: "solid", color: "e2e8f0", pt: 2 }
  });
  slide6.addText("Solo", {
    x: 0.7, y: 1.4, w: 2.6, h: 0.4,
    fontSize: 20, bold: true, color: colors.primary
  });
  slide6.addText("Individual practitioners", {
    x: 0.7, y: 1.8, w: 2.6, h: 0.3,
    fontSize: 12, color: colors.muted
  });
  slide6.addText([
    { text: "$149", options: { fontSize: 36, bold: true, color: colors.primary } },
    { text: "/month", options: { fontSize: 14, color: colors.muted } }
  ], {
    x: 0.7, y: 2.2, w: 2.6, h: 0.5
  });
  slide6.addText("• 1 attorney\n• 500 AI responses/month\n• Email summarization\n• Task extraction\n• Email support", {
    x: 0.7, y: 2.8, w: 2.6, h: 1.3,
    fontSize: 11, color: "475569", bullet: true
  });

  // Professional Plan (Most Popular)
  slide6.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
    x: 3.6, y: 1.0, w: 2.8, h: 3.6,
    fill: { color: colors.primary },
    line: { type: "none" }
  });
  slide6.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
    x: 3.8, y: 1.15, w: 1.2, h: 0.25,
    fill: { color: colors.accent },
    line: { type: "none" }
  });
  slide6.addText("MOST POPULAR", {
    x: 3.8, y: 1.15, w: 1.2, h: 0.25,
    fontSize: 9, bold: true, color: colors.white, align: "center", valign: "middle"
  });
  slide6.addText("Professional", {
    x: 3.7, y: 1.5, w: 2.6, h: 0.4,
    fontSize: 20, bold: true, color: colors.white
  });
  slide6.addText("Growing firms", {
    x: 3.7, y: 1.9, w: 2.6, h: 0.3,
    fontSize: 12, color: "cbd5e1"
  });
  slide6.addText([
    { text: "$299", options: { fontSize: 36, bold: true, color: colors.white } },
    { text: "/attorney/mo", options: { fontSize: 12, color: "cbd5e1" } }
  ], {
    x: 3.7, y: 2.3, w: 2.6, h: 0.5
  });
  slide6.addText("• 5+ attorneys\n• Unlimited AI responses\n• All core features\n• Practice mgmt integration\n• Analytics dashboard\n• Phone + email support", {
    x: 3.7, y: 2.9, w: 2.6, h: 1.4,
    fontSize: 10, color: colors.white, bullet: true
  });

  // Enterprise Plan
  slide6.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
    x: 6.6, y: 1.2, w: 2.8, h: 3.2,
    fill: { color: colors.white },
    line: { type: "solid", color: "e2e8f0", pt: 2 }
  });
  slide6.addText("Enterprise", {
    x: 6.7, y: 1.4, w: 2.6, h: 0.4,
    fontSize: 20, bold: true, color: colors.primary
  });
  slide6.addText("Large firms (25+)", {
    x: 6.7, y: 1.8, w: 2.6, h: 0.3,
    fontSize: 12, color: colors.muted
  });
  slide6.addText("Custom", {
    x: 6.7, y: 2.2, w: 2.6, h: 0.5,
    fontSize: 28, bold: true, color: colors.primary
  });
  slide6.addText("• 25+ attorneys\n• Custom AI training\n• Dedicated account manager\n• On-premise option\n• 24/7 priority support\n• SLA guarantee", {
    x: 6.7, y: 2.8, w: 2.6, h: 1.3,
    fontSize: 10, color: "475569", bullet: true
  });

  slide6.addText("✓ 30-day free trial • No credit card required • Cancel anytime", {
    x: 0.4, y: 4.8, w: 9.2, h: 0.3,
    fontSize: 12, color: colors.muted
  });

  // Slide 7: Call to Action
  const slide7 = pptx.addSlide();
  slide7.background = { fill: colors.primary };

  slide7.addText("Ready to Reclaim Your Time?", {
    x: 1.5, y: 1.2, w: 7, h: 0.8,
    fontSize: 48, bold: true, color: colors.white, align: "center"
  });

  slide7.addText("Join 200+ NY law firms saving 15-25 hours per week with LegalFlow AI", {
    x: 1, y: 2.1, w: 8, h: 0.5,
    fontSize: 20, color: "e0e7ff", align: "center"
  });

  // Stats boxes
  slide7.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
    x: 2.5, y: 2.9, w: 2, h: 1.1,
    fill: { color: colors.white },
    line: { type: "none" }
  });
  slide7.addText("30", {
    x: 2.5, y: 3, w: 2, h: 0.5,
    fontSize: 42, bold: true, color: colors.accent, align: "center"
  });
  slide7.addText("Day Free Trial", {
    x: 2.5, y: 3.6, w: 2, h: 0.3,
    fontSize: 14, bold: true, color: colors.muted, align: "center"
  });

  slide7.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
    x: 5.5, y: 2.9, w: 2, h: 1.1,
    fill: { color: colors.white },
    line: { type: "none" }
  });
  slide7.addText("10", {
    x: 5.5, y: 3, w: 2, h: 0.5,
    fontSize: 42, bold: true, color: colors.accent, align: "center"
  });
  slide7.addText("Minute Setup", {
    x: 5.5, y: 3.6, w: 2, h: 0.3,
    fontSize: 14, bold: true, color: colors.muted, align: "center"
  });

  // CTA Button
  slide7.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
    x: 3, y: 4.3, w: 4, h: 0.6,
    fill: { color: colors.accent },
    line: { type: "none" }
  });
  slide7.addText("Start Free Trial →", {
    x: 3, y: 4.3, w: 4, h: 0.6,
    fontSize: 22, bold: true, color: colors.white, align: "center", valign: "middle"
  });

  slide7.addText("✓ No credit card required • ✓ Full feature access • ✓ Cancel anytime", {
    x: 2, y: 5.1, w: 6, h: 0.3,
    fontSize: 13, color: "cbd5e1", align: "center"
  });

  // Save presentation
  pptx.writeFile({ fileName: "LegalFlow-AI-Sales-Deck.pptx" });
  console.log("✓ Presentation created successfully!");
}

createPresentation();
