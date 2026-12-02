
/*
 * Copyright (c) Microsoft Corporation.
 * All rights reserved.
 * Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global document, Office, DOMParser, window, fetch, URL */


/* ================================
   Start PhishGuard
   ================================ */

// wait for Outlook to finish loading before doing anything
Office.onReady((info) => {

  if (info.host === Office.HostType.Outlook) {

    // hide the sideload message and show PhishGuard
    document.getElementById("sideload-msg").style.display = "none";
    document.getElementById("app-body").style.display = "block";

    // load the currently selected email
    loadEmail();

    // reload everything when we select another email
    Office.context.mailbox.addHandlerAsync(
      Office.EventType.ItemChanged,
      loadEmail
    );

    // connect the Analyze Email button
    document.getElementById("run").onclick = runAnalysis;
  }
});


/* ================================
   Small HTML Helper
   ================================ */

// keeps text from emails from being treated as HTML code
function escapeHTML(value) {

  return String(value == null ? "" : value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");

}


/* ================================
   Load Email
   ================================ */

export async function loadEmail() {

  // clear the previous email's information
  window.phishGuardEmail = null;
  const runButton = document.getElementById("run");
  runButton.disabled = true;
  runButton.textContent = "Analyze email";
  const aiRating = document.getElementById("ai-rating");
  aiRating.hidden = true;
  aiRating.textContent = "";

  // reset the analysis results
  document.getElementById("analysis-results").textContent =
    "This email has not been analyzed yet.";

  // grab the selected email from Outlook
  const item = Office.context.mailbox.item;

  const output = document.getElementById("item-subject");

  if (!item) {

    output.textContent =
      "Select an email to view its information.";

    return;
  }

  // collect basic email information
  const subject = item.subject || "";

  const senderName = item.from
    ? item.from.displayName || ""
    : "";

  const senderEmail = item.from
    ? item.from.emailAddress || ""
    : "";

  output.textContent = "Loading email information...";


  /* ================================
     Get Email Body
     ================================ */

  // Outlook gives us the email body through this callback
  item.body.getAsync(
    Office.CoercionType.Html,
    function (result) {

      // don't display an old email if the user switched emails
      if (Office.context.mailbox.item !== item) {
        return;
      }

      if (result.status !== Office.AsyncResultStatus.Succeeded) {

        output.textContent =
          "Unable to load information from this email.";

        return;
      }

      const emailBodyHTML = result.value;

      // turn HTML into a document JavaScript can search
      const parser = new DOMParser();

      const emailDocument = parser.parseFromString(
        emailBodyHTML,
        "text/html"
      );


      /* ================================
         Find Links
         ================================ */

      const links = [];
      const linkLabels = [];

      // find all <a> tags in the email
      emailDocument.querySelectorAll("a").forEach((link) => {

        // href contains the actual destination URL
        const href = link.getAttribute("href");

        if (href) {
          links.push(href);
          linkLabels.push(link.textContent.trim() || link.querySelector("img")?.alt || "");
        }

      });


      /* ================================
         Find Attachments
         ================================ */

      const attachments = item.attachments || [];


      /* ================================
         Build Link List
         ================================ */

      const linkResults = analyzeAllLinks(links);
      const linkDetails = buildLinkGroups(linkResults, (link) =>
        `<div class="detail-item">${escapeHTML(link.url)}</div>`
      ) || "<p>No links found.</p>";

      /* ================================
         Build Attachment List
         ================================ */

      let attachmentDetails = "";

      if (attachments.length === 0) {

        attachmentDetails = "<p>No attachments found.</p>";

      } else {

        attachments.forEach((attachment) => {

          attachmentDetails += `
            <div class="detail-item">
              ${escapeHTML(attachment.name)}
            </div>
          `;

        });

      }


      /* ================================
         Display Email Information
         ================================ */

      output.innerHTML = `
        <div class="email-field">

          <div class="field-label">SUBJECT</div>

          <div class="field-value">
            ${escapeHTML(subject)}
          </div>

        </div>

        <div class="email-field">

          <div class="field-label">SENDER</div>

          <div class="sender-name">
            ${escapeHTML(senderName)}
          </div>

          <div class="sender-address">
            ${escapeHTML(senderEmail)}
          </div>

        </div>

        <div class="email-stats">

          <div class="stat-card">

            <div class="stat-label">LINKS</div>

            <div class="stat-count">
              ${links.length}
            </div>

            <div class="stat-description">
              ${links.length === 1
                ? "link detected"
                : "links detected"}
            </div>

            <details>
              <summary>View links</summary>

              <div class="details-content">
                ${linkDetails}
              </div>
            </details>

          </div>

          <div class="stat-card">

            <div class="stat-label">ATTACHMENTS</div>

            <div class="stat-count">
              ${attachments.length}
            </div>

            <div class="stat-description">
              ${attachments.length === 1
                ? "attachment"
                : "attachments"}
            </div>

            <details>
              <summary>View attachments</summary>

              <div class="details-content">
                ${attachmentDetails}
              </div>
            </details>

          </div>

        </div>
      `;


      /* ================================
         Save Email Data
         ================================ */

      // save everything for the Analyze Email button
      emailDocument.querySelectorAll("script, style, template, noscript").forEach((node) => node.remove());
      emailDocument.querySelectorAll("br, p, div, li, tr, h1, h2, h3, blockquote")
        .forEach((node) => node.after(emailDocument.createTextNode("\n")));
      const emailBodyText = emailDocument.body.textContent.trim();
      window.phishGuardEmail = {

        subject: subject,
        senderName: senderName,
        senderEmail: senderEmail,
        body: emailBodyText,
        linkLabels,
        linkResults,
        attachments: attachments

      };
      runButton.disabled = false;
    }
  );

}


/* ================================
   Analyze Sender
   ================================ */

function analyzeSender(senderEmail) {

  const findings = [];

  // split the email at the @ symbol
  const emailParts = senderEmail.split("@");

  if (emailParts.length !== 2) {

    return {
      domain: "Unknown",
      findings: [
        "Sender address could not be parsed."
      ]
    };

  }

  const username = emailParts[0];
  const domain = emailParts[1].toLowerCase();


  /* ================================
     IP Address Check
     ================================ */

  const ipAddressPattern =
    /^\d{1,3}(\.\d{1,3}){3}$/;

  if (ipAddressPattern.test(domain)) {

    findings.push(
      "Sender uses an IP address instead of a normal domain."
    );

  }


  /* ================================
     Domain Length Check
     ================================ */

  if (domain.length > 50) {

    findings.push(
      "Sender domain is unusually long."
    );

  }


  /* ================================
     Subdomain Check
     ================================ */

  if (domain.split(".").length > 4) {

    findings.push(
      "Sender address contains several subdomains."
    );

  }


  /* ================================
     Punycode Check
     ================================ */

  if (domain.includes("xn--")) {

    findings.push(
      "Sender domain contains Punycode."
    );

  }


  /* ================================
     Username Length Check
     ================================ */

  if (username.length > 40) {

    findings.push(
      "Sender username is unusually long."
    );

  }

  return {
    domain: domain,
    findings: findings
  };

}


/* ================================
   Known Domains
   ================================ */

// Recognizes domains commonly used in higher education.
const knownDomains = [
  // Learning platforms
  "blackboard.com",
  "instructure.com",
  "brightspace.com",
  "d2l.com",
  "moodle.org",

  // Email, documents, meetings, and campus sign-in
  "microsoft.com",
  "microsoftonline.com",
  "outlook.com",
  "office.com",
  "office365.com",
  "sharepoint.com",
  "live.com",
  "google.com",
  "gmail.com",
  "zoom.us",
  "duosecurity.com",

  // Student aid and academic resources
  "studentaid.gov",
  "fafsa.gov",
  "ed.gov",
  "jstor.org"
];


/* ================================
   Check Known Domain
   ================================ */

function isKnownDomain(domain) {

  // check the domain and any legitimate subdomains
  return knownDomains.some((known) => {

    return (
      domain === known ||
      domain.endsWith("." + known)
    );

  });

}


/* ================================
   Analyze One Link
   ================================ */

function analyzeLink(link) {

  const findings = [];

  let parsedURL;

  // URL() separates the address into its different parts
  try {

    parsedURL = new URL(link);

  } catch (error) {

    const hasScheme = /^[a-z][a-z\d+.-]*:/i.test(link.trim());
    return {
      url: link,
      isWebAddress: false,
      domain: "Unknown",
      status: hasScheme ? "Needs Review" : "Not Checked",
      findings: hasScheme ? ["This URL could not be read."] : ["No absolute web address."]
    };

  }

  const domain = parsedURL.hostname.toLowerCase();
  const protocol = parsedURL.protocol.toLowerCase();


  /* ================================
     Check Link Type
     ================================ */

  if (protocol !== "http:" && protocol !== "https:") {

    return {
      url: link,
      isWebAddress: false,
      domain: domain || "Not a web address",
      status: "Not Checked",
      findings: [
        "Not an HTTP or HTTPS link."
      ]
    };

  }


  /* ================================
     Check Domain Recognition
     ================================ */

  const known = isKnownDomain(domain);

  if (!known) {

    findings.push(
      "Unrecognized domain (not on our starter list)."
    );

  }


  /* ================================
     Suspicious URL Patterns
     ================================ */

  let patternWarnings = 0;

  if (protocol === "http:") {

    findings.push(
      "Uses HTTP instead of HTTPS."
    );

    patternWarnings++;
  }

  if (/^\d{1,3}(\.\d{1,3}){3}$/.test(domain)) {

    findings.push(
      "Uses an IP address instead of a domain name."
    );

    patternWarnings++;
  }

  if (domain.length > 50) {

    findings.push(
      "Domain is unusually long."
    );

    patternWarnings++;
  }

  if (domain.split(".").length > 4) {

    findings.push(
      "Contains several subdomains."
    );

    patternWarnings++;
  }

  if (domain.includes("xn--")) {

    findings.push(
      "Domain contains Punycode."
    );

    patternWarnings++;
  }

  if (parsedURL.username || parsedURL.password) {

    findings.push(
      "URL contains username or password information."
    );

    patternWarnings++;
  }


  /* ================================
     Decide Link Status
     ================================ */

  let status = "Recognized Domain";

  if (patternWarnings > 0) {

    status = "Suspicious Patterns";

  } else if (!known) {

    status = "Unrecognized Domain";

  }

  return {
    url: link,
    isWebAddress: true,
    domain: domain,
    status: status,
    findings: findings
  };

}


/* ================================
   Analyze All Links
   ================================ */

function analyzeAllLinks(links) {

  // map runs analyzeLink() on every URL
  return links.map((link) => analyzeLink(link));

}


/* ================================
   Build Link Analysis HTML
   ================================ */

function buildLinkGroups(linkResults, renderLink) {
  const webAddresses = [];
  const otherLinks = [];

  linkResults.forEach((result, index) => {
    const group = result.isWebAddress ? webAddresses : otherLinks;
    group.push(renderLink(result, index));
  });

  return [
    { title: "Web addresses", entries: webAddresses },
    { title: "Other links", entries: otherLinks }
  ].filter(({ entries }) => entries.length > 0).map(({ title, entries }) => `
    <section>
      <h3 class="link-group-heading">${title} (${entries.length})</h3>
      ${entries.join("")}
    </section>
  `).join("");
}

function buildLinkAnalysisHTML(linkResults) {
  if (linkResults.length === 0) {
    return "<b>All-Link Analysis</b><p>No links were found in this email.</p>";
  }

  const groupHTML = buildLinkGroups(linkResults, (result, index) => {
    if (result.status === "Not Checked") {
      return `
        <div class="detail-item">
          <b>Link ${index + 1}</b>
          <div>${escapeHTML(result.url)}</div>
        </div>
      `;
    }

    const findingsHTML = result.findings.length === 0
      ? "No basic URL warnings detected."
      : result.findings.map((finding) => `<div>&bull; ${escapeHTML(finding)}</div>`).join("");

    return `
      <div class="detail-item">
        <b>Link ${index + 1}: ${escapeHTML(result.status)}</b>
        ${result.isWebAddress ? `<div><b>Domain:</b> ${escapeHTML(result.domain)}</div>` : ""}
        <div><b>URL:</b> ${escapeHTML(result.url)}</div>
        <div style="margin-top: 6px;">${findingsHTML}</div>
      </div>
    `;
  });

  return `<b>All-Link Analysis</b>${groupHTML}`;
}

function buildRiskScoreHTML(rating, bodyTruncated) {
  const { score, reasons } = rating;
  let riskClass = "";
  let level = "Low risk";

  if (score >= 70) {
    riskClass = "risk-card--high";
    level = "High risk";
  } else if (score >= 30) {
    riskClass = "risk-card--suspicious";
    level = "Suspicious";
  }

  const reasonsHTML = reasons.map((reason) =>
    `<div class="detail-item">${escapeHTML(reason)}</div>`
  ).join("");

  return `
    <section class="risk-card ${riskClass}" aria-label="AI phishing risk score">
      <div class="risk-label">Phishing risk score</div>
      <div class="risk-value">${score}<span class="risk-max"> / 100</span></div>
      <div class="risk-level">${level}</div>
      <div class="risk-track" role="progressbar" aria-label="Phishing risk score"
           aria-valuemin="0" aria-valuemax="100" aria-valuenow="${score}">
        <span class="risk-fill" style="width: ${score}%;"></span>
      </div>
      <details class="risk-explanation" open>
        <summary>Why this score?</summary>
        <div class="risk-reasons">${reasonsHTML}</div>
      </details>
      <p class="small-note">Estimated by local AI. Use this score alongside the checks below.</p>
      ${bodyTruncated ? '<p class="small-note">The AI reviewed the beginning and end of this long email body.</p>' : ""}
    </section>
  `;
}


/* ================================
   Analyze Email
   ================================ */

async function runAnalysis() {
  const email = window.phishGuardEmail;
  if (!email) {
    document.getElementById("analysis-results").textContent =
      "Email information has not finished loading.";
    return;
  }

  const button = document.getElementById("run");
  const output = document.getElementById("ai-rating");
  button.disabled = true;
  button.textContent = "Analyzing...";
  output.hidden = false;
  output.textContent = "Preparing email evidence for the AI rating…";

  try {
    const checks = await analyzeEmail(email);
    if (window.phishGuardEmail !== email) {
      return;
    }
    output.textContent = "Getting the phishing rating from local AI…";

    const bodyLimit = 12000;
    const bodyTruncated = email.body.length > bodyLimit;
    const response = await fetch("http://127.0.0.1:3001/api/rate-email", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        subject: email.subject,
        senderName: email.senderName,
        senderEmail: email.senderEmail,
        body: bodyTruncated
          ? email.body.slice(0, 9000) + "\n[Middle of email omitted]\n" + email.body.slice(-3000)
          : email.body,
        bodyTruncated,
        attachments: email.attachments.map(({ name, contentType, size, isInline, attachmentType }) =>
          ({ name, contentType, size, isInline, attachmentType })),
        ...checks
      })
    });
    const rating = await response.json().catch(() => null);

    if (window.phishGuardEmail !== email) {
      return;
    }
    if (!response.ok || !Number.isInteger(rating?.score) ||
        rating.score < 0 || rating.score > 100 || !Array.isArray(rating.reasons) ||
        rating.reasons.length === 0) {
      output.textContent = rating?.error || "The PhishGuard backend could not return an AI rating. Restart the backend and try again.";
      return;
    }

    output.innerHTML = buildRiskScoreHTML(rating, bodyTruncated);
  } catch {
    if (window.phishGuardEmail === email) {
      output.textContent = "Could not get an AI phishing rating. Check that the PhishGuard backend is running on port 3001.";
    }
  } finally {
    if (window.phishGuardEmail === email) {
      button.disabled = false;
      button.textContent = "Analyze email";
    }
  }
}

async function analyzeEmail(email) {
  const results = document.getElementById("analysis-results");
  const senderAnalysis =
    analyzeSender(email.senderEmail);

  const { linkResults } = email;
  const firstWebAddress = linkResults.find((link) => link.isWebAddress);
  const url = firstWebAddress?.url;


  const senderFindingsHTML = senderAnalysis.findings.length === 0
    ? "<p>No basic sender warnings detected.</p>"
    : senderAnalysis.findings.map((finding) =>
        `<div class="detail-item">${escapeHTML(finding)}</div>`
      ).join("");

  const senderHTML = `
    <div class="check-label">Sender domain</div>
    <p>${escapeHTML(senderAnalysis.domain)}</p>
    <div class="check-label">Findings</div>
    ${senderFindingsHTML}
  `;

  const linksHTML =
    buildLinkAnalysisHTML(linkResults);


  /* ================================
     Update Analysis Results
     ================================ */

  // this gets called whenever new analysis data is ready
  function showResults(
    virusTotalHTML,
    vtData = null,
    vtStatus = "unavailable"
  ) {

    // don't display results for an email we switched away from
    if (window.phishGuardEmail !== email) {
      return;
    }

    results.innerHTML = `
      <div class="checks-title">Technical details</div>
      <details class="check-group">
        <summary>Sender checks</summary>
        <div class="check-content">${senderHTML}</div>
      </details>
      <details class="check-group">
        <summary>Link checks (${linkResults.length})</summary>
        <div class="check-content">${linksHTML}</div>
      </details>
      <details class="check-group">
        <summary>VirusTotal (first web address)</summary>
        <div class="check-content">${virusTotalHTML}</div>
      </details>
    `;

    return {
      senderChecks: senderAnalysis,
      links: linkResults.map((link, index) => ({ ...link, label: email.linkLabels[index] })),
      virusTotal: { status: vtStatus, checkedUrl: url, report: vtData }
    };

  }


  /* ================================
     No Links Found
     ================================ */

  if (!firstWebAddress) {

    return showResults(
      "No HTTP or HTTPS web addresses were found for VirusTotal.",
      null,
      "no-links"
    );
  }


  /* ================================
     Check First Link With VirusTotal
     ================================ */


  // display a temporary score while VirusTotal loads
  showResults(
    "Checking the first web address with VirusTotal...",
    null,
    "pending"
  );


  try {

    const response = await fetch(
      "http://127.0.0.1:3001/api/check-url",
      {
        method: "POST",

        headers: {
          "Content-Type": "application/json"
        },

        body: JSON.stringify({
          url: url
        })
      }
    );


    /* ================================
       Server Error
       ================================ */

    if (!response.ok) {

      throw new Error(
        `Server returned ${response.status}`
      );

    }


    const data = await response.json();


    /* ================================
       No VirusTotal Report
       ================================ */

    if (!data.found) {

      return showResults(`
        No existing VirusTotal report was found
        for the first web address.

        <br><br>

        <b>Checked URL:</b>
        <br>

        ${escapeHTML(url)}
      `, null, "unavailable");
    }


    /* ================================
       Show VirusTotal Results
       ================================ */

    // recalculate the risk score using VirusTotal findings
    return showResults(`
      <b>Malicious:</b>
      ${escapeHTML(data.malicious)}
      <br>

      <b>Suspicious:</b>
      ${escapeHTML(data.suspicious)}
      <br>

      <b>Harmless:</b>
      ${escapeHTML(data.harmless)}
      <br>

      <b>Undetected:</b>
      ${escapeHTML(data.undetected)}

      <br><br>

      <b>Checked URL:</b>
      <br>

      ${escapeHTML(url)}
    `, data, "checked");

  } catch (error) {

    // keep the local score if VirusTotal is unavailable
    console.error(
      "PhishGuard analysis error:",
      error
    );

    return showResults(
      "Could not contact the analysis server. Local checks are shown above.",
      null,
      "unavailable"
    );

  }

}
