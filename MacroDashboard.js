/**
 * Creates the sidebar UI for the Workspace Add-on.
 * This is the entry point that prevents repeated authorizations.
 */
function onDefaultHomePageOpen(e) {
  return createMacroCard();
}

function createMacroCard(errorMessage, options) {
  options = options || {};
  var builder = CardService.newCardBuilder();
  builder.setHeader(CardService.newCardHeader().setTitle("Macro Dashboard"));

  var section = CardService.newCardSection();

  // Create buttons for each macro
  section.addWidget(CardService.newTextButton()
      .setText("Format & Set Title")
      .setOnClickAction(CardService.newAction().setFunctionName("formatAndSetTitle")));

  section.addWidget(CardService.newTextButton()
      .setText("Format Links")
      .setOnClickAction(CardService.newAction().setFunctionName("formatLinks")));

  section.addWidget(CardService.newTextButton()
      .setText("Format Code")
      .setOnClickAction(CardService.newAction().setFunctionName("formatCode")));

  section.addWidget(CardService.newTextButton()
      .setText("Format Table")
      .setOnClickAction(CardService.newAction().setFunctionName("formatCurrentTable")));

  section.addWidget(CardService.newTextButton()
      .setText("Set Pageless")
      .setOnClickAction(CardService.newAction().setFunctionName("setPageless")));

  builder.addSection(section);

  if (options.statusMessage) {
    var statusEscaped = escapeCardText_(options.statusMessage);
    var statusSection = CardService.newCardSection()
        .setHeader("Status")
        .addWidget(CardService.newTextParagraph().setText(statusEscaped))
        .addWidget(CardService.newTextButton()
            .setText("Dismiss")
            .setOnClickAction(CardService.newAction().setFunctionName("clearCardError")));
    builder.addSection(statusSection);
  }

  if (errorMessage) {
    var escaped = escapeCardText_(errorMessage);
    var errorSection = CardService.newCardSection()
        .setHeader("Last Error")
        .addWidget(CardService.newTextParagraph().setText(escaped));
    if (options.showFileScopeButton) {
      errorSection.addWidget(CardService.newTextButton()
          .setText("Grant Access to This Doc")
          .setOnClickAction(CardService.newAction().setFunctionName("requestFileScope")));
    }
    errorSection.addWidget(CardService.newTextButton()
        .setText("Dismiss")
        .setOnClickAction(CardService.newAction().setFunctionName("clearCardError")));
    builder.addSection(errorSection);
  }

  return builder.build();
}

function escapeCardText_(text) {
  return String(text)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;");
}

function requestFileScope() {
  return CardService.newEditorFileScopeActionResponseBuilder()
      .requestFileScopeForActiveDocument()
      .build();
}

function onFileScopeGranted(e) {
  console.log("onFileScopeGranted event: " + JSON.stringify(e));
  return [createMacroCard(null, {
    statusMessage: "Access granted for this doc. Click a macro button again to run (Docs API fallback enabled)."
  })];
}

function clearCardError() {
  return CardService.newActionResponseBuilder()
      .setNavigation(CardService.newNavigation().updateCard(createMacroCard()))
      .build();
}

/**
 * Standard onOpen for container-bound usage (as a fallback).
 */
function onOpen(e) {
  var ui = DocumentApp.getUi();
  ui.createAddonMenu()
    .addItem('Open Sidebar Dashboard', 'showSidebar')
    .addItem('Format and set Title', 'formatAndSetTitle')
    .addItem('Format links', 'formatLinks')
    .addItem('Format code', 'formatCode')
    .addItem('Format table at cursor', 'formatCurrentTable')
    .addItem('Set pageless', 'setPageless')
    .addToUi();
}

function showSidebar() {
  var card = createMacroCard();
  // Note: Workspace add-ons show cards automatically,
  // but for bound scripts we can't easily show a 'Card' as a sidebar.
  // This function is just a placeholder to maintain compatibility.
}

function onInstall(e) {
  onOpen(e);
}

/**
 * Resolves the active document in a Workspace Add-on context and preserves
 * any underlying DocumentApp exception plus the event's docId (if drive.file
 * scope has been granted for the current document) so callers can either
 * fall back to the Docs REST API or display the exact error.
 */
function resolveDocument(e) {
  console.log("Event object: " + JSON.stringify(e));
  var docId = (e && e.docs && e.docs.id) ? e.docs.id : null;
  var activeErr = null;

  // Prefer getActiveDocument() first so editor-bound features (cursor/selection)
  // continue to work on normal docs.
  try {
    var activeDoc = DocumentApp.getActiveDocument();
    if (activeDoc) {
      return {
        doc: activeDoc,
        docId: docId || activeDoc.getId(),
        error: null,
        needsFileScope: false
      };
    }
    activeErr = "DocumentApp.getActiveDocument() returned null.";
  } catch (err) {
    activeErr = err.toString();
    console.log("getActiveDocument failed: " + activeErr);
  }

  // Fallback to openById() when drive.file scope supplied e.docs.id.
  if (docId) {
    try {
      var openedDoc = DocumentApp.openById(docId);
      if (openedDoc) {
        return {
          doc: openedDoc,
          docId: docId,
          error: null,
          needsFileScope: false
        };
      }
      return {
        doc: null,
        docId: docId,
        error: "DocumentApp.getActiveDocument() failed (" + activeErr + "); openById(" + docId + ") returned null.",
        needsFileScope: false
      };
    } catch (openErr) {
      console.log("Could not open by ID: " + docId + " Error: " + openErr);
      return {
        doc: null,
        docId: docId,
        error: "DocumentApp failed — getActiveDocument: " + activeErr + " | openById: " + openErr.toString(),
        needsFileScope: false
      };
    }
  }

  return {
    doc: null,
    docId: null,
    error: "DocumentApp.getActiveDocument() failed: " + activeErr,
    needsFileScope: true
  };
}

/**
 * Helper to get the active document in a Workspace Add-on context.
 */
function getActiveDocument(e) {
  return resolveDocument(e).doc;
}

function notifyDocAccessError_(res, supportsDocsApiFallback) {
  var msg = res.error || "Error: Could not access the document.";
  if (res.needsFileScope && supportsDocsApiFallback) {
    msg += "\n\nTip: Docs created via API/Markdown import can hit this Google Docs bug. Click \"Grant Access to This Doc\" below to retry via the Docs REST API (or copy-paste into a fresh docs.new doc).";
    return notify(msg, true, { showFileScopeButton: true });
  }
  msg += "\n\nTip: Docs created via API/Markdown import can hit this Google Docs bug. Copy-paste the content into a fresh docs.new doc to run this macro.";
  return notify(msg, true);
}

/**
 * Helper: build a CardService notification response so we can report status
 * from the sidebar without relying on DocumentApp.getUi() (which is not
 * reliably available in a Workspace Add-on context).
 * When isError is true, the message is also rendered persistently inside the
 * Macro Dashboard card so it can be read/copied without disappearing.
 */
function notify(text, isError, options) {
  var card = isError ? createMacroCard(text, options) : createMacroCard();
  return CardService.newActionResponseBuilder()
      .setNotification(CardService.newNotification().setText(text))
      .setNavigation(CardService.newNavigation().updateCard(card))
      .build();
}

function formatAndSetTitle(e) {
  const res = resolveDocument(e);
  if (!res.doc) {
    if (res.docId) {
      return formatAndSetTitleViaDocsApi_(res.docId);
    }
    return notifyDocAccessError_(res, true);
  }

  const doc = res.doc;
  try {
    const body = doc.getBody();
    const firstParagraph = body.getParagraphs()[0];

    if (!firstParagraph || firstParagraph.getText().trim() === "") {
      return notify("The first line of the document appears to be empty.", true);
    }

    // Apply Title paragraph style before resizing so the calculated font size
    // isn't overwritten by the Title style's default font size.
    firstParagraph.setHeading(DocumentApp.ParagraphHeading.TITLE);

    const textElement = firstParagraph.editAsText();
    let textString = textElement.getText();

    // Append current date (yyMMdd) if no date is present at the end of the title
    const hasDateRegex = /(?:\b\d{6}(?:\s+\d{4}\s+[A-Z][a-z]{2})?|[A-Z][a-z]{2}\s+\d{1,2}\s+[A-Z][a-z]{2}\s+\d{2})\s*$/;
    if (!hasDateRegex.test(textString)) {
      const trimmed = textString.trimEnd();
      if (trimmed.length < textString.length) {
        textElement.deleteText(trimmed.length, textString.length - 1);
      }
      const dateOnly = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyMMdd');
      const suffix = /[?!-]$/.test(trimmed) ? '  ' + dateOnly : '  -  ' + dateOnly;
      textElement.appendText(suffix);
      textString = textElement.getText();
    }

    // --- CONFIGURATION ---
    const MAX_TITLE_SIZE = 34;
    const pageWidth = body.getPageWidth() - body.getMarginLeft() - body.getMarginRight();
    const PAGE_WIDTH_POINTS = (pageWidth > 0) ? pageWidth : 468;
    const CHAR_WIDTH_FACTOR = 0.47;
    const MIN_FONT_SIZE = 6;

    // Approximate width calculation (uniform font size for title and date)
    const getEstimatedWidth = (size) => {
      return textString.length * size * CHAR_WIDTH_FACTOR;
    };

    let titleFontSize = Math.min(Math.max(textElement.getFontSize(0) || 12, MIN_FONT_SIZE), MAX_TITLE_SIZE);

    // STEP 1: Shrink Logic
    // If the line currently wraps, shrink until it fits
    if (getEstimatedWidth(titleFontSize) > PAGE_WIDTH_POINTS) {
      while (getEstimatedWidth(titleFontSize) > PAGE_WIDTH_POINTS && titleFontSize > MIN_FONT_SIZE) {
        titleFontSize--;
      }
    }
    // STEP 2: Grow Logic
    // If it fits, increase size up to MAX_TITLE_SIZE
    else {
      while (getEstimatedWidth(titleFontSize + 1) <= PAGE_WIDTH_POINTS && titleFontSize < MAX_TITLE_SIZE) {
        titleFontSize++;
      }
    }

    // APPLY FORMATTING (same font size for both title and date)
    textElement.setFontSize(0, textString.length - 1, titleFontSize);

    // Set the document name to the first-line text (same as the old setTitle(),
    // but reusing the doc we already resolved instead of a fresh getActiveDocument()).
    doc.setName(firstParagraph.getText());

    // Flush DocumentApp edits before switching to Pageless mode via the Docs REST API.
    const docId = doc.getId();
    doc.saveAndClose();
    try {
      setDocumentPageless_(docId);
    } catch (err) {
      console.error("Failed to set pageless mode: " + err);
      return notify("Title resized to " + titleFontSize + "pt, but pageless failed: " + err.message, true);
    }

    return notify("Title resized to " + titleFontSize + "pt (pageless).");
  } catch (err) {
    return notify("Error in Format & Set Title: " + err.toString(), true);
  }
}

function setDocumentPageless_(docId) {
  Docs.Documents.batchUpdate({
    requests: [{
      updateDocumentStyle: {
        documentStyle: {
          documentFormat: {
            documentMode: 'PAGELESS'
          }
        },
        fields: 'documentFormat.documentMode'
      }
    }]
  }, docId);
}

function setPageless(e) {
  let docId = (e && e.docs && e.docs.id) ? e.docs.id : null;
  if (!docId) {
    const res = resolveDocument(e);
    docId = res.docId;
    if (!docId) {
      return notifyDocAccessError_(res, true);
    }
  }

  try {
    setDocumentPageless_(docId);
    return notify("Document set to pageless.");
  } catch (err) {
    console.error("Failed to set pageless mode: " + err);
    return notify("Failed to set pageless: " + (err.message || err.toString()), true);
  }
}

function formatAndSetTitleViaDocsApi_(docId) {
  try {
    const docJson = Docs.Documents.get(docId);
    const content = (docJson.body && docJson.body.content) || [];
    let firstParaEl = null;
    for (let i = 0; i < content.length; i++) {
      if (content[i].paragraph) {
        firstParaEl = content[i];
        break;
      }
    }

    if (!firstParaEl) {
      return notify("The first line of the document appears to be empty.", true);
    }

    const elems = firstParaEl.paragraph.elements || [];
    let rawText = "";
    let initialFontSize = 12;
    let foundFontSize = false;
    for (let i = 0; i < elems.length; i++) {
      if (elems[i].textRun && elems[i].textRun.content) {
        rawText += elems[i].textRun.content;
        if (!foundFontSize && elems[i].textRun.textStyle &&
            elems[i].textRun.textStyle.fontSize && elems[i].textRun.textStyle.fontSize.magnitude) {
          initialFontSize = elems[i].textRun.textStyle.fontSize.magnitude;
          foundFontSize = true;
        }
      }
    }

    const textString = rawText.replace(/\n$/, '');
    if (textString.trim() === "") {
      return notify("The first line of the document appears to be empty.", true);
    }

    const paraStart = firstParaEl.startIndex;
    const contentEnd = firstParaEl.endIndex - 1; // index of trailing \n
    const requests = [];
    let finalText = textString;
    let finalTextEnd = contentEnd;

    // Append current date (yyMMdd) if no date is present at the end of the title
    const hasDateRegex = /(?:\b\d{6}(?:\s+\d{4}\s+[A-Z][a-z]{2})?|[A-Z][a-z]{2}\s+\d{1,2}\s+[A-Z][a-z]{2}\s+\d{2})\s*$/;
    if (!hasDateRegex.test(textString)) {
      const trimmed = textString.trimEnd();
      const trailingSpaces = textString.length - trimmed.length;
      if (trailingSpaces > 0) {
        requests.push({
          deleteContentRange: {
            range: {
              startIndex: contentEnd - trailingSpaces,
              endIndex: contentEnd
            }
          }
        });
      }
      const dateOnly = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyMMdd');
      const suffix = /[?!-]$/.test(trimmed) ? '  ' + dateOnly : '  -  ' + dateOnly;
      requests.push({
        insertText: {
          location: { index: contentEnd - trailingSpaces },
          text: suffix
        }
      });
      finalText = trimmed + suffix;
      finalTextEnd = contentEnd - trailingSpaces + suffix.length;
    }

    // --- CONFIGURATION ---
    const MAX_TITLE_SIZE = 34;
    const style = docJson.documentStyle || {};
    const psW = style.pageSize && style.pageSize.width && style.pageSize.width.magnitude;
    const mL = style.marginLeft && style.marginLeft.magnitude;
    const mR = style.marginRight && style.marginRight.magnitude;
    const computedWidth = (psW && mL != null && mR != null) ? (psW - mL - mR) : 0;
    const PAGE_WIDTH_POINTS = (computedWidth > 0) ? computedWidth : 468;
    const CHAR_WIDTH_FACTOR = 0.47;
    const MIN_FONT_SIZE = 6;

    const getEstimatedWidth = (size) => {
      return finalText.length * size * CHAR_WIDTH_FACTOR;
    };

    let titleFontSize = Math.min(Math.max(initialFontSize || 12, MIN_FONT_SIZE), MAX_TITLE_SIZE);
    if (getEstimatedWidth(titleFontSize) > PAGE_WIDTH_POINTS) {
      while (getEstimatedWidth(titleFontSize) > PAGE_WIDTH_POINTS && titleFontSize > MIN_FONT_SIZE) {
        titleFontSize--;
      }
    } else {
      while (getEstimatedWidth(titleFontSize + 1) <= PAGE_WIDTH_POINTS && titleFontSize < MAX_TITLE_SIZE) {
        titleFontSize++;
      }
    }

    // Apply Title paragraph style first, then calculated font size, then Pageless mode.
    requests.push({
      updateParagraphStyle: {
        range: { startIndex: paraStart, endIndex: finalTextEnd + 1 },
        paragraphStyle: { namedStyleType: 'TITLE' },
        fields: 'namedStyleType'
      }
    });
    requests.push({
      updateTextStyle: {
        range: { startIndex: paraStart, endIndex: finalTextEnd },
        textStyle: { fontSize: { magnitude: titleFontSize, unit: 'PT' } },
        fields: 'fontSize'
      }
    });
    requests.push({
      updateDocumentStyle: {
        documentStyle: {
          documentFormat: { documentMode: 'PAGELESS' }
        },
        fields: 'documentFormat.documentMode'
      }
    });

    Docs.Documents.batchUpdate({ requests: requests }, docId);
    DriveApp.getFileById(docId).setName(finalText);

    return notify("Title resized to " + titleFontSize + "pt (pageless via Docs API).");
  } catch (err) {
    console.error("formatAndSetTitleViaDocsApi_ failed: " + err);
    return notify("Docs API fallback error: " + err.toString(), true);
  }
}


function resizeTitle2() {
  const doc = DocumentApp.getActiveDocument();
  const body = doc.getBody();
  const firstParagraph = body.getParagraphs()[0];

  if (!firstParagraph || firstParagraph.getText().trim() === "") {
    DocumentApp.getUi().alert('The first line of the document appears to be empty.');
    return;
  }

  const textElement = firstParagraph.editAsText();
  const textString = textElement.getText();

  // Split the text into Title and Date using " - " as the delimiter
  const splitIndex = textString.lastIndexOf(" - ");

  // If the format doesn't match, we can't reliably split it.
  if (splitIndex === -1) {
    DocumentApp.getUi().alert('Format not found. Ensure the line ends with " - <date>".');
    return;
  }

  const titlePart = textString.substring(0, splitIndex);
  const datePart = textString.substring(splitIndex);

  // --- CONFIGURATION ---
  const MAX_TITLE_SIZE = 30;
  const PAGE_WIDTH_POINTS = 502; // by trial and error
  const CHAR_WIDTH_FACTOR = 0.44; // Tuned for Spectral Light (thin serif)
  const MIN_FONT_SIZE = 9;

  // Approximate width calculation
  const getEstimatedWidth = (tSize, dSize) => {
    return (titlePart.length * tSize * CHAR_WIDTH_FACTOR) +
           (datePart.length * dSize * CHAR_WIDTH_FACTOR);
  };

  let currentFontSize = textElement.getFontSize(0) || 12;
  let titleFontSize = currentFontSize;
  let dateFontSize = 12;

  // STEP 1: Shrink Logic
  // If it currently doesn't fit, shrink both Title and Date equally
  if (getEstimatedWidth(titleFontSize, dateFontSize) > PAGE_WIDTH_POINTS) {
    while (getEstimatedWidth(titleFontSize, dateFontSize) > PAGE_WIDTH_POINTS && titleFontSize > MIN_FONT_SIZE) {
      titleFontSize--;
      dateFontSize--;
    }
  }

  // STEP 2: Grow Logic.   If it fits, increase ONLY the Title size up to 30
  else {
    let tempTitleSize = titleFontSize;
    while (getEstimatedWidth(tempTitleSize + 1, dateFontSize) <= PAGE_WIDTH_POINTS && tempTitleSize < MAX_TITLE_SIZE) {
      tempTitleSize++;
    }
    titleFontSize = tempTitleSize;
  }

  // APPLY FORMATTING
  // 1. Title Size
  textElement.setFontSize(0, splitIndex - 1, titleFontSize);
  // 2. Date Size (everything from the " - " onwards)
  textElement.setFontSize(splitIndex, textString.length - 1, dateFontSize);

  setTitle();
}


function setTitle() {
  var doc = DocumentApp.getActiveDocument();
  var body = doc.getBody();
  paragraph = body.getParagraphs()[0];
  doc.setName(paragraph.getText());
}

function formatLinks(e) {
  var res = resolveDocument(e);
  if (!res.doc) {
    return notifyDocAccessError_(res, false);
  }

  try {
    var body = res.doc.getBody();

    // Basic cleanup
    body.replaceText('https://www\\.', '');
    body.replaceText('\\.com/', '/');
    body.replaceText('facebook/', '');
    body.replaceText('https://', '');

    var paragraphs = body.getParagraphs();
    paragraphs.forEach(function(paragraph) {
      const textElement = paragraph.editAsText();
      var text = textElement.getText();
      var isUnderlined = false;

      // Check if any of the text is underlined (common for links)
      for (let j = 0; j < text.length; j++) {
        if (textElement.isUnderline(j)) {
          isUnderlined = true;
          break;
        }
      }

      if (isUnderlined) {
        // Replace slashes with spaces and remove underline
        textElement.replaceText('/', ' ');
        textElement.setUnderline(false);
        text = textElement.getText(); // Refresh text after changes
      }

      // --- NEW: Handle lmarena links ---
      // Target: lmarena.ai -> lm arena ai
      if (text.indexOf('lmarena.ai') !== -1) {
        // 1. Replace "lmarena.ai" with "lm arena ai" (adds space between lm/arena and arena/ai)
        textElement.replaceText('lmarena\\\\.ai', 'lm arena ai');
        text = textElement.getText(); // Refresh text for index calculation

        var lmRegex = /lm arena ai/g;
        var lmMatch;
        while ((lmMatch = lmRegex.exec(text)) !== null) {
          var start = lmMatch.index;

          // "lm " = 3 chars. "arena" = 5 chars.
          // Format "arena" to 30pt (Indices: start + 3 to start + 7)
          textElement.setFontSize(start + 3, start + 7, 30);

          // "lm arena ai" = 11 chars.
          // Format everything AFTER "ai" to 8pt
          var afterAiIndex = start + 11;
          if (afterAiIndex < text.length) {
            textElement.setFontSize(afterAiIndex, text.length - 1, 8);
          }
        }
      }

      if ((startIndex = text.indexOf('- Wikipedia')) !== -1) {
        //                            12345678901
        textElement.setFontSize(startIndex, startIndex + 10, 15);
      }

      // --- Existing: Handle aistudio links ---
      if (text.indexOf('aistudio.google') !== -1) {
        textElement.replaceText('aistudio\.google', 'ai studio google');
        text = textElement.getText();

        var aiRegex = /ai studio google/g;
        var match;
        while ((match = aiRegex.exec(text)) !== null) {
          var startIndex = match.index;
          textElement.setFontSize(startIndex, startIndex + 1, 30);
          var afterGoogleIndex = startIndex + 16;
          if (afterGoogleIndex < text.length) {
            textElement.setFontSize(afterGoogleIndex, text.length - 1, 8);
          }
        }
      }

      // --- Existing: Format "status <number>" ---
      var statusRegex = /status (\d+)/g;
      var sMatch;
      while ((sMatch = statusRegex.exec(text)) !== null) {
        textElement.setFontSize(sMatch.index, sMatch.index + sMatch[0].length - 1, 8);
      }
    });

    return notify("Links formatted.");
  } catch (err) {
    return notify("Error formatting links: " + err.toString(), true);
  }
}

function formatCode(e) {
  const res = resolveDocument(e);
  if (!res.doc) {
    return notifyDocAccessError_(res, false);
  }
  const doc = res.doc;
  try {
    const selection = doc.getSelection();

    var elementType = DocumentApp.ElementType;
    if (selection) {
      var elements = selection.getRangeElements();
      elements.forEach(function(element) {
        var type = element.getElement().getType();
        if (type == elementType.PARAGRAPH) {
          var paragraph = element.getElement().asParagraph();
          paragraph.setFontFamily("Spectral;300");  // 300 indicates Spectral Light, from trial and error
          paragraph.setFontSize(12);
          paragraph.setLineSpacing(0.7);
          paragraph.setSpacingAfter(0);
          paragraph.setSpacingBefore(0);
        }
      });
      return notify("Code formatted.");
    } else {
      // Assume misclick and I want to format links.
      return formatLinks(e);
    }
  } catch (err) {
    return notify("Error formatting code: " + err.toString(), true);
  }
}

function setBeforeAfterSpacingOne() {
  var doc = DocumentApp.getActiveDocument();
  var selection = doc.getSelection();
  var elementType = DocumentApp.ElementType;
  if (selection) {
    var elements = selection.getRangeElements();
    elements.forEach(function(element) {
      var type = element.getElement().getType();
      // if (type === DocumentApp.ElementType.TEXT) {
      //   element = element.getParent();
      //   console.log('element : ' + element)
      //   type = element.getElement().getType();
      //   console.log('type : ' + type)
      // }
      if (type == elementType.PARAGRAPH) {
        var paragraph = element.getElement().asParagraph();
        paragraph.setSpacingAfter(1);
        paragraph.setSpacingBefore(1);
      }
    });
  } else {
    // DocumentApp.getUi().alert('Macro works on a selection.  Nothing selected.');
    // Assume misclick and I want to format links.
    formatLinks();
  }
}


/**
 * Takes the user's selected text and sets the line spacing to 0.7,
 * and the paragraph spacing before and after to 9 points.
 *
 * This version uses the most aggressive method: it first clears all
 * formatting from the element and then applies the new attributes.
 */
function formatSelection() {
  const selection = DocumentApp.getActiveDocument().getSelection();

  if (selection) {
    // Define the final, correct formatting attributes.
    const finalAttributes = {};
    finalAttributes[DocumentApp.Attribute.LINE_SPACING] = 0.7;
    finalAttributes[DocumentApp.Attribute.SPACING_BEFORE] = 9;
    finalAttributes[DocumentApp.Attribute.SPACING_AFTER] = 10;

    // We need to collect the unique paragraphs/list items to format.
    // A selection can span multiple text runs in the same paragraph.
    const elementsToFormat = {};

    const rangeElements = selection.getRangeElements();
    for (const rangeElement of rangeElements) {
      let container = rangeElement.getElement();

      // If the element is Text, we need to format its parent.
      if (container.getType() === DocumentApp.ElementType.TEXT) {
        container = container.getParent();
      }

      // We only care about elements that can have paragraph-level attributes.
      if (container.setAttributes) {
        // Use the element's unique ID to avoid formatting the same one multiple times.
        const elementId = container.getAttributes()['ELEMENT_ID']; // A trick to get a unique ID
        if (!elementId) {
           // Fallback for elements without a stable ID
           elementsToFormat[Math.random()] = container;
        } else {
           elementsToFormat[elementId] = container;
        }
      }
    }

    // Now, iterate over the unique elements and format them.
    for (const id in elementsToFormat) {
      const element = elementsToFormat[id];
      try {
        // STEP 1: THE NUCLEAR OPTION. Clear all formatting.
        // An empty attributes object tells the API to remove all styling.
        element.setAttributes({});

        // STEP 2: REBUILD. Apply the correct formatting to the clean slate.
        element.setAttributes(finalAttributes);

      } catch (e) {
        console.error(`Could not format element of type ${element.getType()}: ${e.message}`);
        DocumentApp.getUi().alert(`An error occurred: ${e.message}`);
      }
    }

  } else {
    DocumentApp.getUi().alert('Please select some text first.');
  }
}


/**
 * Takes the user's selected text and sets the line spacing to 0.7,
 * and the paragraph spacing before and after to 9 points.
 *
 * This version includes a specific workaround for a known bug where
 * formatting does not apply to new ListItem elements.
 */
function formatSelectionVerticalSpacing() {
  const selection = DocumentApp.getActiveDocument().getSelection();

  if (selection) {
    // Define the final, correct formatting attributes.
    const finalAttributes = {};
    finalAttributes[DocumentApp.Attribute.LINE_SPACING] = 0.7;
    finalAttributes[DocumentApp.Attribute.SPACING_BEFORE] = 10;
    finalAttributes[DocumentApp.Attribute.SPACING_AFTER] = 10;

    const rangeElements = selection.getRangeElements();

    for (const rangeElement of rangeElements) {
      // We only care about the element if it's not a partial selection.
      // If it is partial, getElement() will be the Text, and we'll get its parent.
      if (!rangeElement.isPartial()) {
        const element = rangeElement.getElement();

        // Check if the element is a Paragraph or ListItem that can be formatted.
        if (element.setAttributes) {
          applyFormatting(element, finalAttributes);
        }
      } else {
        // For partial selections, get the parent container (Paragraph or ListItem).
        const container = rangeElement.getElement().getParent();
        if (container.setAttributes) {
          applyFormatting(container, finalAttributes);
        }
      }
    }
  } else {
    DocumentApp.getUi().alert('Please select some text first.');
  }
  setSpacingBeforeAfter()
}

/**
 * Helper function to apply formatting attributes, containing the bug workaround.
 * @param {GoogleAppsScript.Document.Paragraph|GoogleAppsScript.Document.ListItem} element The element to format.
 * @param {Object} attributes The attributes object to apply.
 */
function applyFormatting(element, attributes) {
  try {
    // === THE BUG WORKAROUND ===
    // For ListItem elements, the API often fails to apply attributes directly
    // because the item inherits styles from the parent List.
    // By setting a single attribute first (even to a temporary value),
    // we "detach" the item from the default style, forcing it to accept
    // the new set of attributes immediately after.
    if (element.getType() === DocumentApp.ElementType.LIST_ITEM) {
      // The "nudge": set a value to force the element to have its own attributes.
      element.setSpacingBefore(0);
    }

    // Now, apply the final, correct attributes. This will now work.
    element.setAttributes(attributes);

  } catch (e) {
    console.error(`Could not format element of type ${element.getType()}: ${e.message}`);
    DocumentApp.getUi().alert(`An error occurred: ${e.message}`);
  }
}

/**
 * Takes the user's selected text and sets the line spacing to 0.7,
 * and the paragraph spacing before and after to 9 points.
 * This version uses setAttributes() for greater reliability, especially with list items.
 */
function setSpacingBeforeAfter() {
  setParagraphSpacing()
  // Get the active document's user selection.
  const selection = DocumentApp.getActiveDocument().getSelection();

  if (selection) {
    // Define the formatting attributes we want to apply.
    // Using the Attribute enum is best practice.
    const formattingAttributes = {};
    formattingAttributes[DocumentApp.Attribute.LINE_SPACING] = 0.7;
    formattingAttributes[DocumentApp.Attribute.SPACING_BEFORE] = 8;
    formattingAttributes[DocumentApp.Attribute.SPACING_AFTER] = 8;

    // Get the individual elements within the selection.
    const rangeElements = selection.getRangeElements();

    for (const rangeElement of rangeElements) {
      const element = rangeElement.getElement();
      let container = element;

      // If the selected element is Text, get its parent (Paragraph or ListItem).
      if (element.getType() === DocumentApp.ElementType.TEXT) {
        container = element.getParent();
      }

      // Check if the container element is a type that supports attributes.
      // This will work for both PARAGRAPH and LIST_ITEM.
      if (container.setAttributes) {
        try {
          // Apply all attributes at once. This is more robust.
          container.setAttributes(formattingAttributes);
        } catch (e) {
          console.error(`Could not format element of type ${container.getType()}: ${e.message}`);
        }
      }
    }
  } else {
    // If nothing is selected, inform the user.
    DocumentApp.getUi().alert('Please select some text first.');
  }
}

/**
 * Takes the user's selected text and sets the line spacing to 0.7,
 * and the paragraph spacing before and after to 9 points.
 *
 * Similar to function formatCode()
 */
function setParagraphSpacing() {
  // Get the active document's user selection.
  const selection = DocumentApp.getActiveDocument().getSelection();

  if (selection) {
    // Get the individual elements within the selection (like text, paragraphs, etc.).
    const rangeElements = selection.getRangeElements();

    for (const rangeElement of rangeElements) {
      const element = rangeElement.getElement();
      console.log('element: ' + element)
      let container = element;

      // If the selected element is a Text element (i.e., a partial selection),
      // we need to get its parent paragraph or list item to apply formatting.
      if (element.getType() === DocumentApp.ElementType.TEXT) {
        container = element.getParent();
        console.log('element.getParent();  container: ' + container);
      }

      // Check if the container element is a type that supports paragraph-level
      // formatting (like PARAGRAPH or LIST_ITEM).
      // This is a robust way to ensure we don't try to format something unsupported.
      if (container.setLineSpacing && container.setSpacingBefore && container.setSpacingAfter) {
        console.log('try set...Spacing...()')
        try {
          // Apply the desired formatting.
          container.setLineSpacing(0.7);
          console.log('Done with: container.setLineSpacing(0.7);')
        } catch (e) {
          console.error(`Could not setLineSpacing(0.7) of type ${container.getType()}: ${e.message}`);
        }
        try {
          container.setSpacingBefore(9);
          console.log('Done with: container.setSpacingBefore();')
        } catch (e) {
          console.error(`Could not setSpacingBefore() for element of type ${container.getType()}: ${e.message}`);
        }
        try {
          container.setSpacingAfter(10);
          console.log('Done with: container.setSpacingAfter();')
        } catch (e) {
          console.error(`Could not setSpacingAfter() for element of type ${container.getType()}: ${e.message}`);
        }
      }
    }
  } else {
    // If nothing is selected, inform the user.
    DocumentApp.getUi().alert('Please select some text first.');
  }
}



/**
 * Formats the table the cursor is currently in.
 *
 * 1. Removes the minimum row height option.
 * 2. Decreases the font size of the entire table by 2 points.
 * 3. Sets line and paragraph spacing to 2 points before and after for text in each cell.
 * 4. Sets cell padding to 0.02 inches for all cells.
 */
function formatCurrentTable(e) {
  try {
    // 1. Get the current document and cursor position.
    const res = resolveDocument(e);
    if (!res.doc) {
      return notifyDocAccessError_(res, false);
    }
    const doc = res.doc;
    const cursor = doc.getCursor();

    if (!cursor) {
      Logger.log("No cursor found in the document.");
      return notify("Place your cursor inside a table first — no cursor found.", true);
    }

    // 2. Find the table containing the cursor. Iterate upwards through parent elements.
    let element = cursor.getElement();
    let table = null;

    while (element) {
      if (element.getType() === DocumentApp.ElementType.TABLE) {
        table = element.asTable();
        break;  // Found the table, exit the loop.
      }
      element = element.getParent();
    }

    if (!table) {
      Logger.log("No table found at the cursor's position.");
      return notify("No table found at the cursor's position.", true);
    }

    // DocumentApp snaps fractional widths like 0.25pt to 0pt (removing borders).
    // Set a visible 1pt light-grey baseline here, then refine to an exact 0.5pt
    // faint border via the Docs REST API after saveAndClose().
    table.setBorderWidth(1);
    table.setBorderColor('#cccccc');

    // Locate this table's ordinal within its body section and active tab ID so
    // the Docs REST API refinement targets the exact same table after saveAndClose().
    let tableOrdinal = -1;
    const tableParent = table.getParent();
    if (tableParent && tableParent.getType() === DocumentApp.ElementType.BODY_SECTION) {
      const tableChildIndex = tableParent.getChildIndex(table);
      tableOrdinal = 0;
      for (let idx = 0; idx < tableChildIndex; idx++) {
        if (tableParent.getChild(idx).getType() === DocumentApp.ElementType.TABLE) {
          tableOrdinal++;
        }
      }
    }
    const activeTabId = (typeof doc.getActiveTab === 'function' && doc.getActiveTab())
      ? doc.getActiveTab().getId()
      : null;
    const headerRow = table.getRow(0);
    // Loop through each cell in the header row
    for (var col = 0; col < headerRow.getNumCells(); col++) {
      var cell = headerRow.getCell(col);

      // Set cell alignment to middle
      cell.setVerticalAlignment(DocumentApp.VerticalAlignment.MIDDLE);
      cell.getChild(0).asParagraph().setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    }

    // 3. Iterate through rows and cells to apply formatting

    const numRows = table.getNumRows();
    for (let i = 0; i < numRows; i++) {
      const row = table.getRow(i);
      const numCells = row.getNumCells();

      for (let j = 0; j < numCells; j++) {
        const cell = row.getCell(j);

        // Apply the formatting steps to the current cell:
        // -----------------------------------------------------

        // Step 1: Remove minimum row height (applied to the row containing the cell).
        row.setMinimumHeight(null);

        // Step 2: Decrease font size by 2 (to the text content of the cell).
        // Get the cell's text.
        const cellText = cell.getText();

        // Get the current font size (if any, otherwise default to 11)
        let currentFontSize = 16; // Default value.  Important to have a sensible default.
        const firstElement = cell.getChild(0);
        if (firstElement && firstElement.getType() === DocumentApp.ElementType.PARAGRAPH){
          const textStyle = firstElement.getAttributes();
          if(textStyle && textStyle[DocumentApp.Attribute.FONT_SIZE]){
             currentFontSize = textStyle[DocumentApp.Attribute.FONT_SIZE];
          }
        }

        // Ensure the font size does not go below 1pt.
        const newFontSize = Math.max(currentFontSize - 2, 1);

        // Apply the font size change to the entire cell text.
        cell.editAsText().setFontSize(newFontSize);

        // Step 3: Set line and paragraph spacing to 2 points before and after.
        // Iterate through all paragraphs in the cell.
        for (let k = 0; k < cell.getNumChildren(); k++) {
          const child = cell.getChild(k);
          if (child.getType() === DocumentApp.ElementType.PARAGRAPH) {
            const paragraph = child.asParagraph();
            paragraph.setSpacingBefore(2);
            paragraph.setSpacingAfter(2);
          }
        }

        // Step 4: Set cell padding
        cell.setPaddingTop(2);
        cell.setPaddingBottom(2);
        cell.setPaddingLeft(2);
        cell.setPaddingRight(2);
        cell.setVerticalAlignment(DocumentApp.VerticalAlignment.CENTER);
      }
    }

    // Flush DocumentApp edits, then apply exact 0.5pt faint grey borders via Docs API.
    const docId = doc.getId();
    doc.saveAndClose();
    try {
      setTableThinBordersViaDocsApi_(docId, activeTabId, tableOrdinal);
    } catch (borderErr) {
      console.warn("Docs API 0.5pt table border refinement failed (kept 1pt #cccccc): " + borderErr);
    }
    DocumentApp.openById(docId); // Reopen to refresh.

    Logger.log("Table formatting complete.");
    return notify("Table formatted.");
  } catch (e) {
    Logger.log("Error formatting table: " + e.toString());
    return notify("Error formatting table: " + e.toString(), true);
  }
}

function findTabBodyContent_(tabs, targetTabId) {
  if (!tabs) return null;
  for (let i = 0; i < tabs.length; i++) {
    const tab = tabs[i];
    if (tab.tabProperties && tab.tabProperties.tabId === targetTabId) {
      return tab.documentTab && tab.documentTab.body && tab.documentTab.body.content;
    }
    if (tab.childTabs && tab.childTabs.length > 0) {
      const nested = findTabBodyContent_(tab.childTabs, targetTabId);
      if (nested) return nested;
    }
  }
  return null;
}

function setTableThinBordersViaDocsApi_(docId, activeTabId, tableOrdinal) {
  if (tableOrdinal < 0) return;

  const docJson = activeTabId
    ? Docs.Documents.get(docId, { includeTabsContent: true })
    : Docs.Documents.get(docId);

  const content = (activeTabId && findTabBodyContent_(docJson.tabs, activeTabId))
    || (docJson.body && docJson.body.content);
  if (!content) return;

  let seenTables = 0;
  let tableStart = null;
  for (let i = 0; i < content.length; i++) {
    if (content[i].table) {
      if (seenTables === tableOrdinal) {
        tableStart = content[i].startIndex;
        break;
      }
      seenTables++;
    }
  }
  if (tableStart == null) return;

  const faintBorder = {
    dashStyle: 'SOLID',
    width: { magnitude: 0.5, unit: 'PT' },
    color: { color: { rgbColor: { red: 0.8, green: 0.8, blue: 0.8 } } } // #cccccc
  };

  const tableStartLocation = activeTabId
    ? { index: tableStart, tabId: activeTabId }
    : { index: tableStart };

  Docs.Documents.batchUpdate({
    requests: [{
      updateTableCellStyle: {
        tableStartLocation: tableStartLocation,
        tableCellStyle: {
          borderTop: faintBorder,
          borderBottom: faintBorder,
          borderLeft: faintBorder,
          borderRight: faintBorder
        },
        fields: 'borderTop,borderBottom,borderLeft,borderRight'
      }
    }]
  }, docId);
}


function formatTitle() {
    var doc = DocumentApp.getActiveDocument();
    var body = doc.getBody();
    var paragraph = body.getParagraphs()[0];
    var text = paragraph.getText();
    var dashIndex = text.indexOf('-');

    if (dashIndex > -1) {
        // Format from start (0) to right before the dash (dashIndex)
        var textElement = paragraph.editAsText();
        textElement.setFontSize(0, dashIndex - 1, 30);
    }
}
