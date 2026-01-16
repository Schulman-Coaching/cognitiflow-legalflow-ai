const pptxgen = require("pptxgenjs");
const { html2pptx } = require("./html2pptx");
const fs = require("fs");

async function createPresentation() {
  // Create shared CSS with legal-themed colors
  const sharedCSS = `
    :root {
      --color-primary: #1e3a8a;
      --color-primary-light: #3b82f6;
      --color-primary-dark: #1e40af;
      --color-primary-foreground: #ffffff;
      --color-accent: #10b981;
      --color-accent-foreground: #ffffff;
      --color-surface: #f8fafc;
      --color-muted-foreground: #64748b;
      --font-family-display: Georgia, serif;
      --font-family-content: Arial, sans-serif;
    }
  `;

  // Slide 1: Title Slide
  const slide1HTML = `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>LegalFlow AI - Title</title>
  <style>${sharedCSS}</style>
</head>
<body class="col center" style="width: 960px; height: 540px; background: linear-gradient(135deg, #1e3a8a 0%, #3b82f6 100%);">
  <div class="col items-center gap-lg" style="text-align: center;">
    <h1 style="font-size: 64px; color: white; margin: 0; font-weight: 700;">⚖️ LegalFlow AI</h1>
    <p class="text-4xl" style="color: #e0e7ff; margin: 20px 0; font-style: italic;">Your Associate. Your Paralegal. Your Time Back.</p>
    <div style="width: 400px; height: 3px; background: #10b981; margin: 20px 0;"></div>
    <p class="text-2xl" style="color: white; margin: 0;">The Intelligent Email Assistant Built for NY Attorneys</p>
  </div>
</body>
</html>`;

  // Slide 2: The Problem
  const slide2HTML = `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>The Problem</title>
  <style>${sharedCSS}</style>
</head>
<body class="col bg-surface" style="width: 960px; height: 540px;">
  <div style="width: 920px; margin: 0 20px; padding-top: 20px;" class="fit">
    <h1 style="margin: 0; color: #1e3a8a;">The $150,000 Annual Problem</h1>
  </div>
  <div class="col fill-height" style="padding: 20px 40px;">
    <div class="row gap-lg" style="height: 100%;">
      <div class="col" style="width: 48%; padding: 24px; background: #fee2e2; border-left: 6px solid #dc2626; border-radius: 8px;">
        <h2 style="margin: 0 0 16px 0; font-size: 28px; color: #991b1b;">❌ The Old Way</h2>
        <ul style="margin: 0; padding-left: 20px; font-size: 16px; line-height: 1.8; color: #1f2937;">
          <li>Manually respond to every client email</li>
          <li>Repeat same updates dozens of times</li>
          <li>Forget tasks buried in emails</li>
          <li>Delay responses during busy periods</li>
          <li>Burn out from inbox overload</li>
        </ul>
      </div>
      <div class="col" style="width: 48%; padding: 24px; background: #dcfce7; border-left: 6px solid: #16a34a; border-radius: 8px;">
        <h2 style="margin: 0 0 16px 0; font-size: 28px; color: #166534;">✅ With LegalFlow</h2>
        <ul style="margin: 0; padding-left: 20px; font-size: 16px; line-height: 1.8; color: #1f2937;">
          <li>AI drafts responses in seconds</li>
          <li>Attorney reviews and sends</li>
          <li>Auto-extract tasks and deadlines</li>
          <li>Respond in minutes, not hours</li>
          <li>Focus on high-value legal work</li>
        </ul>
      </div>
    </div>
  </div>
  <p style="position: absolute; bottom: 12px; left: 40px; font-size: 13px; color: #64748b; margin: 0; font-weight: 600;">
    NY attorneys spend 3-5 hours daily on email at $400/hour = $4,000 lost opportunity per day
  </p>
</body>
</html>`;

  // Slide 3: Core Value Prop
  const slide3HTML = `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, height=540px;">
  <title>Value Proposition</title>
  <style>${sharedCSS}</style>
</head>
<body class="col bg-surface" style="width: 960px; height: 540px;">
  <div style="width: 920px; margin: 0 20px; padding-top: 20px;" class="fit">
    <h1 style="margin: 0; color: #1e3a8a;">Save 15-25 Billable Hours Weekly</h1>
  </div>
  <div class="row fill-height gap-lg" style="padding: 20px 40px;">
    <div class="col gap-lg" style="width: 50%;">
      <div class="col items-center p-6" style="background: white; border-radius: 12px; box-shadow: 0 4px 12px rgba(0,0,0,0.1);">
        <p style="font-size: 56px; font-weight: 700; color: #10b981; margin: 0;">3-5</p>
        <p style="font-size: 14px; color: #64748b; margin: 8px 0 0 0; text-align: center;">Hours saved daily per attorney</p>
      </div>
      <div class="col items-center p-6" style="background: white; border-radius: 12px; box-shadow: 0 4px 12px rgba(0,0,0,0.1);">
        <p style="font-size: 56px; font-weight: 700; color: #10b981; margin: 0;">87x</p>
        <p style="font-size: 14px; color: #64748b; margin: 8px 0 0 0; text-align: center;">Average ROI for firms</p>
      </div>
    </div>
    <div class="col" style="width: 50%; justify-content: center;">
      <div class="col" style="background: #eff6ff; padding: 28px; border-radius: 12px; border: 2px solid #3b82f6;">
        <h3 style="margin: 0 0 16px 0; font-size: 22px; color: #1e40af;">For a 20-Attorney Firm:</h3>
        <div class="col" style="gap: 12px;">
          <div class="row" style="justify-content: space-between;">
            <p style="margin: 0; font-size: 15px; color: #475569;">Monthly Cost:</p>
            <p style="margin: 0; font-size: 15px; font-weight: 600; color: #1f2937;">$6,000</p>
          </div>
          <div style="height: 1px; background: #cbd5e1;"></div>
          <div class="row" style="justify-content: space-between;">
            <p style="margin: 0; font-size: 15px; color: #475569;">Time Saved:</p>
            <p style="margin: 0; font-size: 15px; font-weight: 600; color: #1f2937;">60 hrs/day</p>
          </div>
          <div class="row" style="justify-content: space-between;">
            <p style="margin: 0; font-size: 15px; color: #475569;">Value @ $400/hr:</p>
            <p style="margin: 0; font-size: 15px; font-weight: 600; color: #1f2937;">$24,000/day</p>
          </div>
          <div style="height: 1px; background: #cbd5e1;"></div>
          <div class="row" style="justify-content: space-between;">
            <p style="margin: 0; font-size: 17px; font-weight: 700; color: #10b981;">Monthly Value:</p>
            <p style="margin: 0; font-size: 24px; font-weight: 700; color: #10b981;">$528,000</p>
          </div>
        </div>
      </div>
    </div>
  </div>
</body>
</html>`;

  // Slide 4: Key Features
  const slide4HTML = `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device px; height=540px;">
  <title>Key Features</title>
  <style>${sharedCSS}</style>
</head>
<body class="col bg-surface" style="width: 960px; height: 540px;">
  <div style="width: 920px; margin: 0 20px; padding-top: 20px;" class="fit">
    <h1 style="margin: 0; color: #1e3a8a;">Built for Attorneys, Not Generic AI</h1>
  </div>
  <div class="col fill-height" style="padding: 16px 40px;">
    <div class="row gap-lg" style="height: 100%;">
      <div class="col gap-md" style="width: 50%;">
        <div style="padding: 16px; background: white; border-radius: 8px; box-shadow: 0 2px 6px rgba(0,0,0,0.08);">
          <h3 style="margin: 0 0 8px 0; font-size: 18px; color: #1e3a8a; font-weight: 700;">✍️ Legal-Specific Responses</h3>
          <p style="margin: 0; font-size: 14px; color: #475569; line-height: 1.5;">Draft client updates, court notifications, opposing counsel letters—all with appropriate legal tone</p>
        </div>
        <div style="padding: 16px; background: white; border-radius: 8px; box-shadow: 0 2px 6px rgba(0,0,0,0.08);">
          <h3 style="margin: 0 0 8px 0; font-size: 18px; color: #1e3a8a; font-weight: 700;">⚖️ Compliance & Conflict Checking</h3>
          <p style="margin: 0; font-size: 14px; color: #475569; line-height: 1.5;">Auto-scan for conflicts, deadlines, statute of limitations—NY Rules compliant</p>
        </div>
        <div style="padding: 16px; background: white; border-radius: 8px; box-shadow: 0 2px 6px rgba(0,0,0,0.08);">
          <h3 style="margin: 0 0 8px 0; font-size: 18px; color: #1e3a8a; font-weight: 700;">✅ Intelligent Task Extraction</h3>
          <p style="margin: 0; font-size: 14px; color: #475569; line-height: 1.5;">Never miss a deadline—extracts court dates, discovery responses, client commitments</p>
        </div>
      </div>
      <div class="col gap-md" style="width: 50%;">
        <div style="padding: 16px; background: white; border-radius: 8px; box-shadow: 0 2px 6px rgba(0,0,0,0.08);">
          <h3 style="margin: 0 0 8px 0; font-size: 18px; color: #1e3a8a; font-weight: 700;">📊 Practice Management Integration</h3>
          <p style="margin: 0; font-size: 14px; color: #475569; line-height: 1.5;">Seamless integration with Clio, MyCase—auto-link emails, generate time entries</p>
        </div>
        <div style="padding: 16px; background: white; border-radius: 8px; box-shadow: 0 2px 6px rgba(0,0,0,0.08);">
          <h3 style="margin: 0 0 8px 0; font-size: 18px; color: #1e3a8a; font-weight: 700;">🔒 Bank-Level Security</h3>
          <p style="margin: 0; font-size: 14px; color: #475569; line-height: 1.5;">SOC 2 certified, attorney-client privilege protected, US-only servers, HIPAA compliant</p>
        </div>
        <div style="padding: 16px; background: white; border-radius: 8px; box-shadow: 0 2px 6px rgba(0,0,0,0.08);">
          <h3 style="margin: 0 0 8px 0; font-size: 18px; color: #1e3a8a; font-weight: 700;">📈 Analytics Dashboard</h3>
          <p style="margin: 0; font-size: 14px; color: #475569; line-height: 1.5;">Track response times, workload, client satisfaction—identify billing opportunities</p>
        </div>
      </div>
    </div>
  </div>
</body>
</html>`;

  // Slide 5: How It Works
  const slide5HTML = `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>How It Works</title>
  <style>${sharedCSS}</style>
</head>
<body class="col bg-surface" style="width: 960px; height: 540px;">
  <div style="width: 920px; margin: 0 20px; padding-top: 20px;" class="fit">
    <h1 style="margin: 0; color: #1e3a8a;">Simple 3-Step Workflow</h1>
  </div>
  <div class="row items-center fill-height gap-lg" style="padding: 20px 30px;">
    <div class="col items-center" style="width: 30%; background: white; padding: 28px; border-radius: 12px; box-shadow: 0 4px 12px rgba(0,0,0,0.1); text-align: center;">
      <div style="width: 64px; height: 64px; background: #eff6ff; border-radius: 50%; display: flex; align-items: center; justify-content: center; margin-bottom: 16px;">
        <p style="margin: 0; font-size: 36px; font-weight: 700; color: #1e3a8a;">1</p>
      </div>
      <h3 style="margin: 0 0 12px 0; font-size: 20px; color: #1e3a8a; font-weight: 700;">Receive Email</h3>
      <p style="margin: 0; font-size: 14px; color: #475569; line-height: 1.6;">Client sends status inquiry or document request</p>
    </div>

    <div style="font-size: 32px; color: #cbd5e1;">→</div>

    <div class="col items-center" style="width: 30%; background: white; padding: 28px; border-radius: 12px; box-shadow: 0 4px 12px rgba(0,0,0,0.1); text-align: center;">
      <div style="width: 64px; height: 64px; background: #eff6ff; border-radius: 50%; display: flex; align-items: center; justify-content: center; margin-bottom: 16px;">
        <p style="margin: 0; font-size: 36px; font-weight: 700; color: #1e3a8a;">2</p>
      </div>
      <h3 style="margin: 0 0 12px 0; font-size: 20px; color: #1e3a8a; font-weight: 700;">AI Drafts Response</h3>
      <p style="margin: 0; font-size: 14px; color: #475569; line-height: 1.6;">LegalFlow generates appropriate legal response in 3 seconds</p>
    </div>

    <div style="font-size: 32px; color: #cbd5e1;">→</div>

    <div class="col items-center" style="width: 30%; background: white; padding: 28px; border-radius: 12px; box-shadow: 0 4px 12px rgba(0,0,0,0.1); text-align: center;">
      <div style="width: 64px; height: 64px; background: #dcfce7; border-radius: 50%; display: flex; align-items: center; justify-content: center; margin-bottom: 16px;">
        <p style="margin: 0; font-size: 36px; font-weight: 700; color: #166534;">3</p>
      </div>
      <h3 style="margin: 0 0 12px 0; font-size: 20px; color: #166534; font-weight: 700;">Review & Send</h3>
      <p style="margin: 0; font-size: 14px; color: #475569; line-height: 1.6;">Attorney reviews, edits if needed, and sends—maintaining full control</p>
    </div>
  </div>
  <p style="position: absolute; bottom: 12px; left: 40px; font-size: 13px; color: #64748b; margin: 0; font-weight: 600;">
    ⏱️ Total time: 30 seconds vs. 12 minutes manually
  </p>
</body>
</html>`;

  // Slide 6: Pricing
  const slide6HTML = `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Pricing</title>
  <style>${sharedCSS}</style>
</head>
<body class="col bg-surface" style="width: 960px; height: 540px;">
  <div style="width: 920px; margin: 0 20px; padding-top: 20px;" class="fit">
    <h1 style="margin: 0; color: #1e3a8a;">Simple, Transparent Pricing</h1>
  </div>
  <div class="row items-center fill-height gap-lg" style="padding: 20px 30px;">
    <div class="col" style="width: 30%; background: white; padding: 24px; border-radius: 12px; border: 2px solid #e2e8f0;">
      <h3 style="margin: 0 0 8px 0; font-size: 22px; color: #1e3a8a;">Solo</h3>
      <p style="margin: 0 0 16px 0; font-size: 14px; color: #64748b;">Individual practitioners</p>
      <p style="margin: 0 0 20px 0;"><span style="font-size: 42px; font-weight: 700; color: #1e3a8a;">$149</span><span style="font-size: 16px; color: #64748b;">/month</span></p>
      <ul style="margin: 0; padding-left: 20px; font-size: 13px; color: #475569; line-height: 2;">
        <li>1 attorney</li>
        <li>500 AI responses/month</li>
        <li>Email summarization</li>
        <li>Task extraction</li>
        <li>Email support</li>
      </ul>
    </div>

    <div class="col" style="width: 30%; background: linear-gradient(135deg, #1e3a8a 0%, #3b82f6 100%); padding: 24px; border-radius: 12px; box-shadow: 0 8px 24px rgba(30,58,138,0.3); transform: scale(1.05);">
      <div style="background: #10b981; color: white; font-size: 11px; font-weight: 700; padding: 4px 12px; border-radius: 12px; display: inline-block; margin-bottom: 8px;">MOST POPULAR</div>
      <h3 style="margin: 0 0 8px 0; font-size: 22px; color: white;">Professional</h3>
      <p style="margin: 0 0 16px 0; font-size: 14px; color: #cbd5e1;">Growing firms</p>
      <p style="margin: 0 0 20px 0;"><span style="font-size: 42px; font-weight: 700; color: white;">$299</span><span style="font-size: 16px; color: #cbd5e1;">/attorney/month</span></p>
      <ul style="margin: 0; padding-left: 20px; font-size: 13px; color: white; line-height: 2;">
        <li>5+ attorneys</li>
        <li><strong>Unlimited</strong> AI responses</li>
        <li>All core features</li>
        <li>Practice mgmt integration</li>
        <li>Analytics dashboard</li>
        <li>Phone + email support</li>
      </ul>
    </div>

    <div class="col" style="width: 30%; background: white; padding: 24px; border-radius: 12px; border: 2px solid #e2e8f0;">
      <h3 style="margin: 0 0 8px 0; font-size: 22px; color: #1e3a8a;">Enterprise</h3>
      <p style="margin: 0 0 16px 0; font-size: 14px; color: #64748b;">Large firms (25+)</p>
      <p style="margin: 0 0 20px 0;"><span style="font-size: 32px; font-weight: 700; color: #1e3a8a;">Custom</span></p>
      <ul style="margin: 0; padding-left: 20px; font-size: 13px; color: #475569; line-height: 2;">
        <li>25+ attorneys</li>
        <li>Custom AI training</li>
        <li>Dedicated account manager</li>
        <li>On-premise option</li>
        <li>24/7 priority support</li>
        <li>SLA guarantee</li>
      </ul>
    </div>
  </div>
  <p style="position: absolute; bottom: 12px; left: 40px; font-size: 13px; color: #64748b; margin: 0;">
    ✓ 30-day free trial • No credit card required • Cancel anytime
  </p>
</body>
</html>`;

  // Slide 7: Call to Action
  const slide7HTML = `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Get Started</title>
  <style>${sharedCSS}</style>
</head>
<body class="col center" style="width: 960px; height: 540px; background: linear-gradient(135deg, #1e3a8a 0%, #3b82f6 100%);">
  <div class="col items-center gap-lg" style="text-align: center; max-width: 700px;">
    <h1 style="font-size: 52px; color: white; margin: 0; font-weight: 700; line-height: 1.2;">Ready to Reclaim Your Time?</h1>
    <p class="text-2xl" style="color: #e0e7ff; margin: 20px 0;">Join 200+ NY law firms saving 15-25 hours per week with LegalFlow AI</p>

    <div class="row gap-lg" style="margin-top: 24px;">
      <div class="col items-center" style="background: white; padding: 32px 28px; border-radius: 12px; min-width: 200px;">
        <p style="margin: 0; font-size: 48px; font-weight: 700; color: #10b981;">30</p>
        <p style="margin: 8px 0 0 0; font-size: 15px; color: #64748b; font-weight: 600;">Day Free Trial</p>
      </div>
      <div class="col items-center" style="background: white; padding: 32px 28px; border-radius: 12px; min-width: 200px;">
        <p style="margin: 0; font-size: 48px; font-weight: 700; color: #10b981;">10</p>
        <p style="margin: 8px 0 0 0; font-size: 15px; color: #64748b; font-weight: 600;">Minute Setup</p>
      </div>
    </div>

    <div style="margin-top: 32px; background: #10b981; padding: 18px 48px; border-radius: 12px; box-shadow: 0 8px 24px rgba(16,185,129,0.4);">
      <p style="margin: 0; font-size: 24px; font-weight: 700; color: white;">Start Free Trial →</p>
    </div>

    <p style="margin: 24px 0 0 0; font-size: 14px; color: #cbd5e1;">
      ✓ No credit card required • ✓ Full feature access • ✓ Cancel anytime
    </p>
  </div>
</body>
</html>`;

  // Write all HTML files
  fs.writeFileSync("slide1.html", slide1HTML);
  fs.writeFileSync("slide2.html", slide2HTML);
  fs.writeFileSync("slide3.html", slide3HTML);
  fs.writeFileSync("slide4.html", slide4HTML);
  fs.writeFileSync("slide5.html", slide5HTML);
  fs.writeFileSync("slide6.html", slide6HTML);
  fs.writeFileSync("slide7.html", slide7HTML);

  // Create presentation
  const pptx = new pptxgen();
  pptx.layout = "LAYOUT_16x9";
  pptx.author = "LegalFlow AI";
  pptx.title = "LegalFlow AI - Sales Presentation";

  // Add slides
  await html2pptx("slide1.html", pptx);
  await html2pptx("slide2.html", pptx);
  await html2pptx("slide3.html", pptx);
  await html2pptx("slide4.html", pptx);
  await html2pptx("slide5.html", pptx);
  await html2pptx("slide6.html", pptx);
  await html2pptx("slide7.html", pptx);

  // Save presentation
  await pptx.writeFile({ fileName: "LegalFlow-AI-Sales-Deck.pptx" });
  console.log("✓ Presentation created successfully!");
}

createPresentation().catch(console.error);
