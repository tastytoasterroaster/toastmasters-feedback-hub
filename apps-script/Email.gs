// ============================================================================
// Email Builder (HTML + Plain Text, EN / NL / Bilingual)
// ============================================================================

function buildReportEmail_(person, items, meeting, emailLang, overrideBanner) {
  const name = String(person.Name || "").trim();
  const dateLabel = meeting.date || meeting.id;
  const meetingTitle = buildMeetingLabel_(meeting);
  const lang = ["en", "nl", "bilingual"].includes(emailLang) ? emailLang : "bilingual";

  const copy = {
    en: {
      subject: "Your Toastmasters feedback — " + dateLabel,
      heading: "Your Toastmasters feedback",
      intro: "Hi " + name + ", below is the anonymous feedback submitted for you at " + meetingTitle + ".",
      empty: "No feedback submissions were recorded for you for this meeting.",
      kinds: { "Speech": "Speech", "Evaluation": "Evaluation", "Meeting Role": "Meeting Role" },
      top1: "TOP 1 — What went well",
      tip: "TIP — What could improve",
      top2: "TOP 2 — Another positive point",
      footer: "No submitter name, email address or phone number was collected. Please treat this feedback as confidential."
    },
    nl: {
      subject: "Jouw Toastmasters-feedback — " + dateLabel,
      heading: "Jouw Toastmasters-feedback",
      intro: "Hoi " + name + ", hieronder vind je de anonieme feedback voor jou van " + meetingTitle + ".",
      empty: "Er is voor deze vergadering geen feedback voor jou ingediend.",
      kinds: { "Speech": "Speech", "Evaluation": "Evaluatie", "Meeting Role": "Vergaderrol" },
      top1: "TOP 1 — Wat ging er goed",
      tip: "TIP — Wat kan beter",
      top2: "TOP 2 — Nog een positief punt",
      footer: "Er zijn geen naam, e-mailadres of telefoonnummer van inzenders opgeslagen. Behandel deze feedback vertrouwelijk."
    },
    bilingual: {
      subject: "Your Toastmasters feedback / Jouw Toastmasters-feedback — " + dateLabel,
      heading: "Your Toastmasters feedback / Jouw Toastmasters-feedback",
      intro: "Hi " + name + ", below is the anonymous feedback submitted for you at " + meetingTitle + ".\n" +
             "Hoi " + name + ", hieronder vind je de anonieme feedback voor jou van " + meetingTitle + ".",
      empty: "No feedback submissions were recorded for this meeting. / Geen feedback ingediend voor deze vergadering.",
      kinds: {
        "Speech": "Speech",
        "Evaluation": "Evaluation / Evaluatie",
        "Meeting Role": "Meeting Role / Vergaderrol"
      },
      top1: "TOP 1 — What went well / Wat ging er goed",
      tip: "TIP — What could improve / Wat kan beter",
      top2: "TOP 2 — Another positive point / Nog een positief punt",
      footer: "No submitter name, email or phone number was collected. Treat as confidential. / " +
              "Er zijn geen persoonsgegevens van inzenders verzameld. Behandel vertrouwelijk."
    }
  }[lang];

  const groups = { "Speech": [], "Evaluation": [], "Meeting Role": [] };
  items.forEach(r => {
    const normalized = KIND_MAP[String(r.Kind || "").trim().toLowerCase()] || "Speech";
    groups[normalized].push(r);
  });

  let html = "<div style='font-family:Arial,Helvetica,sans-serif;max-width:680px;color:#172334;line-height:1.5'>";
  if (overrideBanner) {
    html += "<div style='background:#fff3cd;border:1px solid #f0ad4e;color:#664d03;padding:10px 14px;border-radius:8px;margin-bottom:14px;font-weight:bold'>" +
      escHtml_(overrideBanner) + "</div>";
  }
  html += "<h2 style='color:#183153;margin:0 0 8px'>" + escHtml_(copy.heading) + "</h2>";
  html += "<p style='margin:0 0 16px;color:#334155'>" + escHtmlWithBreaks_(copy.intro) + "</p>";

  if (!items.length) {
    html += "<p style='color:#64748b'>" + escHtml_(copy.empty) + "</p>";
  } else {
    Object.keys(groups).forEach(kind => {
      if (!groups[kind].length) return;
      html += "<h3 style='color:#183153;border-bottom:1px solid #e2e8f0;padding-bottom:4px;margin:20px 0 10px'>" +
        escHtml_(copy.kinds[kind]) + " (" + groups[kind].length + ")</h3>";
      groups[kind].forEach((r, idx) => {
        const top1Text = cleanForDisplay_(r["Top 1"]).trim() || "-";
        const tipText = cleanForDisplay_(r.Tip).trim() || "-";
        const top2Text = cleanForDisplay_(r["Top 2"]).trim() || "-";
        html += "<div style='border:1px solid #dbe3ec;border-radius:10px;padding:14px;margin:10px 0;background:#ffffff'>";
        html += "<div style='font-size:12px;color:#64748b;margin-bottom:8px'>#" + (idx + 1) + "</div>";
        html += "<p style='margin:0 0 10px'><strong>" + escHtml_(copy.top1) + "</strong><br>" + escHtmlWithBreaks_(top1Text) + "</p>";
        html += "<p style='margin:0 0 10px'><strong>" + escHtml_(copy.tip) + "</strong><br>" + escHtmlWithBreaks_(tipText) + "</p>";
        html += "<p style='margin:0'><strong>" + escHtml_(copy.top2) + "</strong><br>" + escHtmlWithBreaks_(top2Text) + "</p>";
        html += "</div>";
      });
    });
  }
  html += "<p style='color:#64748b;font-size:12px;margin-top:20px'>" + escHtml_(copy.footer) + "</p></div>";

  const lines = [];
  if (overrideBanner) lines.push("[" + overrideBanner + "]", "");
  lines.push(copy.heading, "=".repeat(Math.min(60, copy.heading.length)), "", copy.intro, "");
  if (!items.length) {
    lines.push(copy.empty, "");
  } else {
    Object.keys(groups).forEach(kind => {
      if (!groups[kind].length) return;
      lines.push("--- " + copy.kinds[kind] + " (" + groups[kind].length + ") ---", "");
      groups[kind].forEach((r, idx) => {
        lines.push("#" + (idx + 1));
        lines.push(copy.top1 + ":", cleanForDisplay_(r["Top 1"]).trim() || "-", "");
        lines.push(copy.tip + ":", cleanForDisplay_(r.Tip).trim() || "-", "");
        lines.push(copy.top2 + ":", cleanForDisplay_(r["Top 2"]).trim() || "-", "");
      });
    });
  }
  lines.push(copy.footer);

  return { subject: copy.subject, html, text: lines.join("\n") };
}
