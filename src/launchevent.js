/*
 * Nonantum Signature add-in for Outlook.
 * Runs on every new email, reply and forward, and inserts the Nonantum signature
 * for the person who is signed in.
 *
 * Name and email come from the signed-in Outlook account automatically.
 * Title and phone come from the DIRECTORY below. To add or change someone, edit their line,
 * save, and upload this file again. Outlook picks it up the next time it starts.
 */

/* ===== 1. EMPLOYEE DIRECTORY (edit here) =====
 * Key: the person's email address, lowercase.
 * title: job title. phone: work or mobile number as it should appear.
 * Leave a field empty ("") to hide that line. Anyone not listed still gets name and email.
 */
var DIRECTORY = {
  "marvin.chan@nonantumconsulting.com": { title: "Managing Partner", phone: "" },
  "kevin.chan@nonantumconsulting.com": { title: "Managing Partner", phone: "617-285-1591" },
  "brett.rooks@nonantumconsulting.com": { title: "Vice President, Consulting Services", phone: "" },
  "brandon.stetler@nonantumconsulting.com": { title: "Director, Consulting Services", phone: "" },
  "brian.roussell@nonantumconsulting.com": { title: "Director, Sales and Business Development", phone: "" },
  "alejandro.mariscal@nonantumconsulting.com": { title: "Manager, Consulting Services", phone: "" },
  "daniel.kim@nonantumconsulting.com": { title: "", phone: "" },
  "jhony.lima@nonantumconsulting.com": { title: "", phone: "" },
  "lucas.vargas@nonantumconsulting.com": { title: "Consultant", phone: "" }
};

/* ===== 2. SETTINGS ===== */
var COMPANY = "Nonantum Consulting";
var CATEGORY_LINE = "INTELLIGENT FINANCE TRANSFORMATION";
var WEBSITE = "nonantumconsulting.com";
// true: turn off the person's own Outlook signature on this email so it doesn't appear twice.
var DISABLE_PERSONAL_SIGNATURE = true;

/* ===== 3. BRAND (from the Nonantum signature template) ===== */
var NAVY = "#2B4257";
var INK = "#181818";
var GREY = "#6B7785";
var LIGHT = "#B0B7BF";
var GOLD = "#E8C547";
var FONT = "font-family:Aptos,Calibri,Arial,sans-serif;";

function esc(s) {
  return String(s == null ? "" : s)
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;").replace(/'/g, "&#39;");
}

function span(text, size, color, bold, extra) {
  return '<span style="' + FONT + "font-size:" + size + ";color:" + color + ";" +
    (bold ? "font-weight:bold;" : "") + (extra || "") + '">' + text + "</span>";
}

function link(href, text) {
  return '<a href="' + href + '" style="' + FONT + "font-size:12pt;color:" + NAVY +
    ';text-decoration:none;">' + text + "</a>";
}

function wrap(inner) {
  return '<table cellpadding="0" cellspacing="0" border="0" style="' + FONT +
    "font-size:12pt;color:" + INK + ';line-height:1.35;"><tr><td style="' + FONT + '">' +
    inner + "</td></tr></table>";
}

function getPerson() {
  var profile = Office.context.mailbox.userProfile;
  var email = (profile.emailAddress || "").toLowerCase();
  var extra = DIRECTORY[email] || {};
  return { name: profile.displayName || "", email: email, title: extra.title || "", phone: extra.phone || "" };
}

// Full signature for new emails.
function fullSignature(p) {
  var h = span(esc(p.name), "12pt", NAVY, true) + "<br>";
  if (p.title) h += span(esc(p.title), "12pt", INK) + "<br>";
  h += span(esc(COMPANY), "12pt", NAVY, true) + "<br>";
  h += span("&#9679;", "9.5pt", GOLD) +
       span("&nbsp;&nbsp;" + esc(CATEGORY_LINE), "9pt", GREY, true, "letter-spacing:1.5px;") + "<br><br>";
  if (p.phone) h += span(esc(p.phone), "12pt", INK) + span("&nbsp;&middot;&nbsp;", "12pt", LIGHT);
  h += link("mailto:" + esc(p.email), esc(p.email)) + "<br>";
  h += link("https://" + WEBSITE, esc(WEBSITE));
  return wrap(h);
}

// Short signature for replies and forwards.
function replySignature(p) {
  var h = span(esc(p.name), "12pt", NAVY, true) + "<br>";
  if (p.title) h += span(esc(p.title), "12pt", INK) + span("&nbsp;|&nbsp;", "12pt", LIGHT);
  h += span(esc(COMPANY), "12pt", NAVY, true);
  return wrap(h);
}

function insertSignature(html, event) {
  var item = Office.context.mailbox.item;
  var done = function () { event.completed(); };
  var set = function () {
    item.body.setSignatureAsync(html, { coercionType: Office.CoercionType.Html }, function (r) {
      if (r.status !== Office.AsyncResultStatus.Succeeded) {
        console.error("Nonantum Signature: " + JSON.stringify(r.error));
      }
      done();
    });
  };
  if (DISABLE_PERSONAL_SIGNATURE && item.disableClientSignatureAsync) {
    item.disableClientSignatureAsync(function () { set(); });
  } else {
    set();
  }
}

function onNewMessageComposeHandler(event) {
  try {
    var person = getPerson();
    var item = Office.context.mailbox.item;
    if (item.getComposeTypeAsync) {
      item.getComposeTypeAsync(function (r) {
        var type = r.status === Office.AsyncResultStatus.Succeeded ? r.value.composeType : "newMail";
        var html = type === "reply" || type === "forward" ? replySignature(person) : fullSignature(person);
        insertSignature(html, event);
      });
    } else {
      insertSignature(fullSignature(person), event);
    }
  } catch (e) {
    console.error("Nonantum Signature: " + e);
    event.completed();
  }
}

// Map the manifest's FunctionName to the function above. Must stay at the end of the file.
if (typeof Office !== "undefined" && Office.actions) {
  Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
}
