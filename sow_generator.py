import anthropic
import os
import subprocess
import sys
import json
from datetime import datetime

# ─── Install docx npm package if needed ───────────────────────────────────────
def ensure_docx_installed():
    result = subprocess.run(["npm", "list", "-g", "docx"], capture_output=True, text=True)
    if "docx" not in result.stdout:
        print("📦 Installing docx package...")
        subprocess.run(["npm", "install", "-g", "docx"], check=True)

# ─── Collect Inputs ────────────────────────────────────────────────────────────
def collect_inputs():
    print("\n" + "="*55)
    print("        SOW GENERATOR — Powered by Claude AI")
    print("="*55 + "\n")
    print("📋 Answer a few questions to generate your SOW:\n")

    return {
        "client_name":    input("1. Client company name: ").strip(),
        "project_name":   input("2. Project name: ").strip(),
        "project_type":   input("3. Project type (e.g. market research, process audit): ").strip(),
        "timeline":       input("4. Timeline (e.g. 8 weeks, 3 months): ").strip(),
        "budget":         input("5. Total budget (e.g. $25,000): ").strip(),
        "objectives":     input("6. Key objectives (brief description): ").strip(),
        "your_company":   input("7. Your consulting firm name: ").strip(),
        "team_size":      input("8. Team size (e.g. 2 consultants, 1 analyst): ").strip(),
        "exclusions":     input("9. What is NOT included? (e.g. implementation, support): ").strip(),
    }

# ─── Generate SOW via Claude API ──────────────────────────────────────────────
def generate_sow(inputs):
    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        print("\n❌ ERROR: ANTHROPIC_API_KEY environment variable not set.")
        print("Run: export ANTHROPIC_API_KEY='your-key-here'\n")
        sys.exit(1)

    client = anthropic.Anthropic(api_key=api_key)

    prompt = f"""You are a senior consultant writing a formal Statement of Work document.

Generate a complete, professional SOW with these details:

CLIENT: {inputs['client_name']}
CONSULTING FIRM: {inputs['your_company']}
PROJECT NAME: {inputs['project_name']}
PROJECT TYPE: {inputs['project_type']}
TIMELINE: {inputs['timeline']}
BUDGET: {inputs['budget']}
TEAM SIZE: {inputs['team_size']}
OBJECTIVES: {inputs['objectives']}
EXCLUSIONS: {inputs['exclusions']}
DATE: {datetime.today().strftime("%B %d, %Y")}

Write the following 9 sections in detail. Use formal, precise business language.

1. EXECUTIVE SUMMARY
Brief paragraph describing the client challenge and what this engagement will accomplish.

2. PROJECT OBJECTIVES
3-5 specific, measurable objectives.

3. SCOPE OF WORK
What IS included (detailed). What is explicitly NOT included (be specific about: {inputs['exclusions']}).

4. DELIVERABLES
Numbered list of 4-6 concrete deliverables the client will receive.

5. TIMELINE & MILESTONES
Break into phases with specific week numbers or dates based on the {inputs['timeline']} timeline.

6. ROLES & RESPONSIBILITIES
Consulting firm responsibilities AND client responsibilities side by side.

7. PRICING & PAYMENT SCHEDULE
Total: {inputs['budget']}. Propose a payment schedule (e.g. 30% upfront, 40% mid-project, 30% on completion).

8. TERMS & CONDITIONS
Cover: confidentiality, IP ownership, change orders, termination clause (2-3 sentences each).

9. APPROVAL & SIGNATURES
Signature blocks for both parties.

Format with clear section headers. Be specific. This is a legally binding document."""

    print("\n⏳ Claude is generating your SOW...\n")
    message = client.messages.create(
        model="claude-opus-4-6",
        max_tokens=3000,
        messages=[{"role": "user", "content": prompt}]
    )
    return message.content[0].text

# ─── Build Word Document via docx npm ─────────────────────────────────────────
def build_docx(sow_text, inputs):
    os.makedirs("outputs", exist_ok=True)
    date_str = datetime.today().strftime("%Y%m%d")
    safe_name = inputs["client_name"].replace(" ", "_").replace(",", "").replace(".", "")
    filename = f"outputs/SOW_{safe_name}_{date_str}.docx"

    # Escape text for JSON
    lines = sow_text.split("\n")

    # Build paragraph objects
    paragraphs = []

    # Title block
    paragraphs.append({"type": "title", "text": "Statement of Work"})
    paragraphs.append({"type": "subtitle", "text": f"{inputs['project_name']}"})
    paragraphs.append({"type": "subtitle", "text": f"{inputs['your_company']} × {inputs['client_name']}"})
    paragraphs.append({"type": "date", "text": datetime.today().strftime("%B %d, %Y")})
    paragraphs.append({"type": "spacer"})

    for line in lines:
        line = line.strip()
        if not line:
            paragraphs.append({"type": "spacer"})
            continue

        # Detect numbered section headers like "1. EXECUTIVE SUMMARY"
        import re
        if re.match(r"^\d+\.\s+[A-Z &]+$", line):
            paragraphs.append({"type": "heading1", "text": line})
        elif line.startswith("## "):
            paragraphs.append({"type": "heading1", "text": line[3:]})
        elif line.startswith("### "):
            paragraphs.append({"type": "heading2", "text": line[4:]})
        elif line.startswith("- ") or line.startswith("* "):
            paragraphs.append({"type": "bullet", "text": line[2:]})
        elif re.match(r"^\d+\.\s", line) and len(line) < 200:
            paragraphs.append({"type": "numbered", "text": line})
        else:
            paragraphs.append({"type": "body", "text": line})

    # Write JS builder script
    js_data = json.dumps({"paragraphs": paragraphs, "filename": filename}, indent=2)

    js_script = r"""
const { Document, Packer, Paragraph, TextRun, AlignmentType, HeadingLevel,
        LevelFormat, UnderlineType, BorderStyle } = require('docx');
const fs = require('fs');

const data = JSON.parse(fs.readFileSync('outputs/sow_data.json', 'utf8'));
const paras = [];

// Numbering config for bullets
const numberingConfig = [
  {
    reference: "bullets",
    levels: [{
      level: 0, format: LevelFormat.BULLET, text: "\u2022",
      alignment: AlignmentType.LEFT,
      style: { paragraph: { indent: { left: 720, hanging: 360 } } }
    }]
  },
  {
    reference: "numbers",
    levels: [{
      level: 0, format: LevelFormat.DECIMAL, text: "%1.",
      alignment: AlignmentType.LEFT,
      style: { paragraph: { indent: { left: 720, hanging: 360 } } }
    }]
  }
];

for (const p of data.paragraphs) {
  if (p.type === 'title') {
    paras.push(new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 120 },
      children: [new TextRun({ text: p.text, bold: true, size: 48, font: "Arial" })]
    }));
  } else if (p.type === 'subtitle') {
    paras.push(new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 80 },
      children: [new TextRun({ text: p.text, bold: true, size: 28, font: "Arial", color: "2E4057" })]
    }));
  } else if (p.type === 'date') {
    paras.push(new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 240 },
      children: [new TextRun({ text: p.text, size: 22, font: "Arial", color: "666666" })]
    }));
  } else if (p.type === 'heading1') {
    paras.push(new Paragraph({
      spacing: { before: 360, after: 120 },
      border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "2E4057", space: 1 } },
      children: [new TextRun({ text: p.text, bold: true, size: 28, font: "Arial", color: "2E4057" })]
    }));
  } else if (p.type === 'heading2') {
    paras.push(new Paragraph({
      spacing: { before: 240, after: 80 },
      children: [new TextRun({ text: p.text, bold: true, size: 24, font: "Arial", color: "444444" })]
    }));
  } else if (p.type === 'bullet') {
    paras.push(new Paragraph({
      numbering: { reference: "bullets", level: 0 },
      spacing: { after: 60 },
      children: [new TextRun({ text: p.text, size: 22, font: "Arial" })]
    }));
  } else if (p.type === 'numbered') {
    paras.push(new Paragraph({
      spacing: { after: 80 },
      children: [new TextRun({ text: p.text, size: 22, font: "Arial" })]
    }));
  } else if (p.type === 'spacer') {
    paras.push(new Paragraph({ children: [new TextRun({ text: "" })] }));
  } else {
    paras.push(new Paragraph({
      spacing: { after: 80 },
      children: [new TextRun({ text: p.text, size: 22, font: "Arial" })]
    }));
  }
}

const doc = new Document({
  numbering: { config: numberingConfig },
  styles: {
    default: { document: { run: { font: "Arial", size: 22 } } }
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
      }
    },
    children: paras
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync(data.filename, buffer);
  console.log('SUCCESS:' + data.filename);
});
"""

    # Save data and script
    with open("outputs/sow_data.json", "w") as f:
        f.write(js_data)

    with open("outputs/build_sow.js", "w") as f:
        f.write(js_script)

    # Run the JS builder
    result = subprocess.run(["node", "outputs/build_sow.js"], capture_output=True, text=True)

    if result.returncode != 0:
        print(f"❌ Error building document: {result.stderr}")
        # Fallback: save as plain text
        txt_filename = filename.replace(".docx", ".txt")
        with open(txt_filename, "w") as f:
            f.write(f"STATEMENT OF WORK\n")
            f.write(f"{inputs['project_name']} — {inputs['client_name']}\n")
            f.write(f"Date: {datetime.today().strftime('%B %d, %Y')}\n\n")
            f.write(sow_text)
        print(f"📄 Saved as text fallback: {txt_filename}")
        return txt_filename

    # Cleanup temp files
    os.remove("outputs/sow_data.json")
    os.remove("outputs/build_sow.js")

    return filename

# ─── Main ──────────────────────────────────────────────────────────────────────
def main():
    ensure_docx_installed()
    inputs = collect_inputs()
    sow_text = generate_sow(inputs)
    filename = build_docx(sow_text, inputs)

    print(f"\n✅ SOW generated successfully!")
    print(f"📄 Saved to: {filename}")
    print(f"\n--- PREVIEW (first 600 chars) ---\n")
    print(sow_text[:600])
    print("\n...\n(Open the .docx file to see the full document)\n")

if __name__ == "__main__":
    main()
