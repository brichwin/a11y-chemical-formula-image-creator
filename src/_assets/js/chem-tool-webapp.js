"use strict";

/* See design description in src/tools/webapp/chemical-formula-image-creator.html */

(() => {
  // Prevent double-load
  if (window.__ChemToolWebAppInstalled) return;

  let renderInProgress = false;
  let mathCAT = null;
  let MathJax = null;
  let actualImageWidth = null;
  let actualImageHeight = null;
  let actualOverScaleFactorUsed = null;
  let actualDisplayMode = null;
  let actualPngBlob = null;
  

  const MATHJAX_SRC = "https://cdn.jsdelivr.net/npm/mathjax@4.1.0/tex-svg.js";

  // MathCATForWeb via jsDelivr (GitHub tag pinned)
  const MATHCAT_TAG = "0.7.6-beta.1-web.1";
  const MATHCAT_PKG_BASE = `https://cdn.jsdelivr.net/gh/brichwin/MathCATForWeb@${MATHCAT_TAG}/pkg/`;
  const MATHCAT_JS_URL = MATHCAT_PKG_BASE + "mathcat_web.js";
  const MATHCAT_WASM_URL = MATHCAT_PKG_BASE + "mathcat_web_bg.wasm";

  const TEX_INPUT_TEXTAREA_ID = "texInput";
  const EM_SIZE_ID = "emSizeSetting";
  const EX_SIZE_ID = "exSizeSetting";
  const CONTAINER_WIDTH_ID = "containerWidthSetting";
  const OVER_SCALE_FACTOR_ID = "overScaleFactor";
  const DISPLAY_MODE_TRUE_ID = "displayDisplayModeRB";
  const INLINE_MODE_TRUE_ID = "inlineDisplayModeRB";
  const RENDER_BUTTON_ID = "renderBtn";
  const SPEECH_TEXT_CONTAINER_ID = "speechTextContainer";
  const MATHJAX_OUTPUT_CONTAINER_ID = "mathJaxOutputContainer";
  const PNG_IMAGE_CONTAINER_ID = "pngImageOutputContainer";
  const PMG_IMAGE_SIZE_CONTAINER_ID = "imageSizeContainer";
  const COPY_ALT_TEXT_BUTTON_ID = "copyAltTextBtn";
  const COPY_IMAGE_BUTTON_ID = "copyImageBtn";
  const COPY_IMAGE_AS_HTML_CODE_BUTTON_ID = "copyImageAsHTMLBtn";
  const DOWNLOAD_IMAGE_BUTTON_ID = "downloadImageBtn";
  const RESET_BUTTON_ID = "resetAppBtn";
  const DEBUG_CONTAINER_ID = "debugContainer";
  const VERSION_INFO_CONTAINER_ID = "versionInfoContainer";
  const STATUS_MESSAGE_CONTAINER_ID = "statusMessageContainer";

  function applyMathCATPrefs(mathCAT) {
    // Preference names/values are case-sensitive. [3](https://docs.rs/mathcat/latest/libmathcat/interface/fn.set_preference.html)

    // If this WASM build supports it, this has helped prevent odd WASM rule-check behavior. [1](https://outlook.office365.com/owa/?ItemID=AAMkADAyODFkNGZkLTU0OWYtNDMwYS05Y2Y5LTI0MzUyMjVjNTBhNABGAAAAAACVfz18HLTUEZ4cAIBfZbvIBwAvXRgWXLHSEZ4NAIBfZbvIAAAG5ePzAABqkkab6PyOS4vCb05lpCUnAAQmgL29AAA%3d&exvsurl=1&viewmodel=ReadMessageItem)
    try {
      mathCAT.setPreference("CheckRuleFiles", "None");
    } catch {}

    mathCAT.setPreference("Language", "en");
    mathCAT.setPreference("SpeechStyle", "ClearSpeak");
    mathCAT.setPreference("Verbosity", "Verbose");
  }

  let __mathcatPromise = null;

  async function ensureMathCAT() {
    if (__mathcatPromise) return __mathcatPromise;

    __mathcatPromise = (async () => {
      const mod = await import(MATHCAT_JS_URL);
      const init = mod.default;
      const mathCAT = mod.MathCAT;

      if (!init || !mathCAT) {
        throw new Error(
          "MathCATForWeb module did not export expected init default + MathCAT named export.",
        );
      }

      // Newer wasm-bindgen init prefers an options object; fallback for compatibility
      try {
        await init({ module_or_path: MATHCAT_WASM_URL });
      } catch (e) {
        try {
          await init(MATHCAT_WASM_URL);
        } catch {
          await init();
        }
      }

      // In the WASM build, "Rules" is treated as a special value (embedded rules).
      try {
        mathCAT.setRulesDir("Rules");
      } catch {}

      // Apply “known-good” preferences immediately
      applyMathCATPrefs(mathCAT);

      // Optional: sanity log
      // console.log("MathCAT version:", mathCAT.getVersion());

      return mathCAT;
    })();

    return __mathcatPromise;
  }

  function normalizeMhchemPua(xmlDoc) {
    // Map MathJax mhchem PUA characters to standard Unicode operators
    const puaMap = new Map([
      ["\uE408", "\u{1F8D1}"], // ⇌ U+1F8D1 mhchemlongrightleftharpoons
      ["\uE409", "\u{1F8D2}"], // 🣒 U+1F8D2 mhchemlongRightleftharpoons
      ["\uE40A", "\u{1F8D3}"], // 🣓 U+1F8D3 mhchemlongLeftrightharpoons
      ["\uE42B", "\u21C4"], // ⇄ U+21C4 mhchemleftrightarrows
      ["\uE42C", "\u2190"], // ← U+2190 mhchemleftarrow
      ["\uE42D", "\u2192"], // → U+2192 mhchemrightarrow
      ["\uE42E", "\u2194"], // ↔ U+2194 mhchemleftrightarrow
      ["\uE428", "\u27F5"], // ⟵ U+27F5 mhchemlongleftarrow
      ["\uE429", "\u27F6"], // ⟶ U+27F6 mhchemlongrightarrow
      ["\uE42A", "\u27F7"], // ⟷ U+27F7 mhchemlongleftrightarrow
    ]);

    // Replace any <mo> that contains a MathJax mhchem PUA character
    const mos = xmlDoc.querySelectorAll("mo");
    for (const mo of mos) {
      const text = mo.textContent || "";
      if (text.length === 1) {
        const replacement = puaMap.get(text);
        if (replacement) {
          mo.textContent = replacement;
        }
      }
    }
  }

  function addChemIntentToMathML(mathml, intentValue = ":chemical-formula") {
    const parser = new DOMParser();
    const xmlDoc = parser.parseFromString(mathml, "application/xml");
    if (xmlDoc.getElementsByTagName("parsererror").length) return mathml;

    normalizeMhchemPua(xmlDoc);

    const mathEl = xmlDoc.documentElement;
    if (!mathEl || mathEl.tagName !== "math") return mathml;

    // Respect intent on math element itself or anywhere in subtree
    const hasAnyIntent =
      mathEl.hasAttribute("intent") ||
      mathEl.querySelector("[intent]") !== null;
    if (!hasAnyIntent) {
      mathEl.setAttribute("intent", intentValue);
    }

    // Helper: strip data-* attributes
    const stripDataAttrs = (el) => {
      for (const a of Array.from(el.attributes)) {
        if (a.name.startsWith("data-")) el.removeAttribute(a.name);
      }
    };

    // Helper: strip aria-* attributes
    const stripAriaAttrs = (el) => {
      for (const a of Array.from(el.attributes)) {
        if (a.name.startsWith("aria-")) el.removeAttribute(a.name);
      }
    };

    // 2) Clean root + descendants
    stripDataAttrs(mathEl);
    stripAriaAttrs(mathEl);
    for (const el of mathEl.querySelectorAll("*")) {
      stripDataAttrs(el);
      stripAriaAttrs(el);
    }

    return new XMLSerializer().serializeToString(mathEl);
  }

  async function texToSpeech(tex, displayMode) {
    // TeX -> MathML via MathJax
    const mml = await MathJax.tex2mmlPromise(tex, { display: !!displayMode });

    // Add chemistry intent hint
    const mmlWithIntent = addChemIntentToMathML(mml, ":chemical-formula");

    const mathCAT = await ensureMathCAT();

    // Re-apply prefs every time
    applyMathCATPrefs(mathCAT);

    mathCAT.setMathML(mmlWithIntent);
    return mathCAT.getSpokenText();
  }

  // ----------------------------
  // Safe attribute escaping
  // ----------------------------
  function escapeAttr(s) {
    return String(s)
      .replaceAll("&", "&amp;")
      .replaceAll("<", "&lt;")
      .replaceAll(">", "&gt;")
      .replaceAll('"', "&quot;")
      .replace(/'/g, "&#39;");
  }

  // ----------------------------
  // MathJax v4.1 loader (mhchem)
  // ----------------------------
  async function loadMathJaxV4() {
    if (window.MathJax?.tex2svgPromise) return window.MathJax;

    // MathJax 4 configuration
    window.MathJax = {
      loader: { load: ["[tex]/mhchem"] },
      tex: { packages: { "[+]": ["mhchem"] } },
      svg: { fontCache: "none" },
      options: {
        enableMenu: false,
        menuOptions: {
          settings: {
            enrich: false,
            speech: false,
            braille: false,
            collapsible: false,
            assistiveMml: false,
          },
        },
      },
    };

    const s = document.createElement("script");
    s.id = "MathJax-script";
    s.async = true;
    s.src = MATHJAX_SRC;
    document.head.appendChild(s);

    await new Promise((resolve, reject) => {
      const t0 = performance.now();
      const timer = setInterval(() => {
        if (window.MathJax?.tex2svgPromise) {
          clearInterval(timer);
          resolve();
        } else if (performance.now() - t0 > 20000) {
          clearInterval(timer);
          reject(new Error("Timed out waiting for MathJax startup."));
        }
      }, 50);
    });

    return window.MathJax;
  }

  /**
 * Enable/disable a button by ID.
 * @param {string} id - The button element's id attribute.
 * @param {boolean} enabled - true to enable; false to disable.
 * @returns {boolean} true if the button was found and updated; otherwise false.
 */
function setButtonEnabled(id, enabled) {
  const el = document.getElementById(String(id));
  if (!el) return false;

  // Be strict about only acting on buttons / button-like inputs
  const tag = el.tagName.toLowerCase();
  const isButton =
    tag === "button" ||
    (tag === "input" && /^(button|submit|reset)$/i.test(el.type));

  if (!isButton) return false;

  el.disabled = !enabled;
  el.setAttribute("aria-disabled", String(!enabled)); // helpful if styled as disabled
  return true;
}

  /**
   * Reveal an element visually and to assistive technology, without changing its
   * intended display type (block/inline/flex/etc.).
   */
  function revealElement(el) {
    if (!el || el.nodeType !== 1) return;

    // Restore prior inline display value if we saved one
    const prevDisplay = el.getAttribute("data-prev-display");
    if (prevDisplay !== null) {
      if (prevDisplay === "") el.style.removeProperty("display");
      else el.style.display = prevDisplay;
      el.removeAttribute("data-prev-display");
    } else if (el.style.display === "none") {
      // Fallback: remove only the explicit inline 'none'
      el.style.removeProperty("display");
    }

    // Restore prior inline visibility value if we saved one
    const prevVisibility = el.getAttribute("data-prev-visibility");
    if (prevVisibility !== null) {
      if (prevVisibility === "") el.style.removeProperty("visibility");
      else el.style.visibility = prevVisibility;
      el.removeAttribute("data-prev-visibility");
    } else if (el.style.visibility === "hidden") {
      el.style.removeProperty("visibility");
    }

    // Expose to AT
    el.removeAttribute("aria-hidden");
    // Optional: ensure it can be interacted with again if your hide() disabled it
    el.style.removeProperty("pointer-events");
  }

  /**
   * Hide an element both visually and from assistive technology, without losing
   * its original display type for later restoration.
   */
  function hideElement(el) {
    if (!el || el.nodeType !== 1) return;

    // Save current inline styles so we can restore exactly
    if (!el.hasAttribute("data-prev-display")) {
      el.setAttribute("data-prev-display", el.style.display); // may be ""
    }
    if (!el.hasAttribute("data-prev-visibility")) {
      el.setAttribute("data-prev-visibility", el.style.visibility); // may be ""
    }

    // Hide visually
    el.style.display = "none";
    // Hide from AT
    el.setAttribute("aria-hidden", "true");

    // Optional hardening (usually redundant once display:none)
    el.style.pointerEvents = "none";
  }

  function getBoolFromCheckboxOrRadioButton(inputID, defaultValue) {
    const input = document.getElementById(inputID);
    if (!input) return defaultValue;
    const value = input.checked;
    return value;
  }

  function getNumberFromInput(inputID, defaultValue) {
    const input = document.getElementById(inputID);
    if (!input) return defaultValue;
    const value = parseFloat(input.value);
    return isNaN(value) ? defaultValue : value;
  }

  function getStringFromInput(inputID, defaultValue) {
    const input = document.getElementById(inputID);
    if (!input) return defaultValue;
    const value = (input.value || "").trim();
    return defaultValue ? (value || defaultValue) : value;
  }

  function getTextContentFromEl(inputID, defaultValue) {
    const input = document.getElementById(inputID);
    if (!input) return defaultValue;
    const value = (input.textContent || "").trim();
    return defaultValue ? (value || defaultValue) : value;
  }
  
  function buildMathJaxConversionOptions() {
    const displayMode = getBoolFromCheckboxOrRadioButton(DISPLAY_MODE_TRUE_ID);
    const emValue = getNumberFromInput(EM_SIZE_ID, 16);
    const exValue = getNumberFromInput(EX_SIZE_ID, 16);
    const containerWidthValue = getNumberFromInput(CONTAINER_WIDTH_ID);

    const options = {
      display: displayMode,
      em: emValue,
      ex: exValue,
      containerWidth: containerWidthValue,
      scale: 1,
    };

    return options;
  }

  // ----------------------------
  // Rendering helpers
  // ----------------------------
  async function renderTeXToMathJaxOutputDiv(mathJaxOutputEl, tex) {
    const options = buildMathJaxConversionOptions();

    // Set font metrics according to Em and Ex values to div#mathJaxOutput element for accurate sizing
    mathJaxOutputEl.style.fontSize = `${options.em}px`;

    const mjxNode = await window.MathJax.tex2svgPromise(tex, options);
    actualDisplayMode = options.display;
    mathJaxOutputEl.innerHTML = "";
    mathJaxOutputEl.appendChild(mjxNode);
  }

  // ----------------------------
  // SVG fragments -> single PNG Blob
  // (rasterize each SVG then composite onto one canvas)
  // ----------------------------
  function ensureSvgHasXmlns(svgStr) {
    // Some serializers omit xmlns; add it if absent
    if (!/xmlns=/.test(svgStr)) {
      return svgStr.replace("<svg", '<svg xmlns="http://www.w3.org/2000/svg"');
    }
    return svgStr;
  }

  async function svgElToImage(svgEl) {
    // Get the actual rendered bounding box
    const bbox = svgEl.getBoundingClientRect();

    const raw = new XMLSerializer().serializeToString(svgEl);
    const svgStr = ensureSvgHasXmlns(raw);

    const svgBlob = new Blob([svgStr], { type: "image/svg+xml;charset=utf-8" });
    const url = URL.createObjectURL(svgBlob);

    const img = new Image();
    img.decoding = "async";

    await new Promise((resolve, reject) => {
      img.onload = resolve;
      img.onerror = () => reject(new Error("Failed to load SVG into Image()"));
      img.src = url;
    });

    URL.revokeObjectURL(url);

    // Attach the actual rendered dimensions
    img.renderedWidth = bbox.width;
    img.renderedHeight = bbox.height;

    return img;
  }

  async function svgsToSinglePngBlob(svgEls, overScaleFactor = 4, gapPx = 2) {
    actualOverScaleFactorUsed = overScaleFactor;
    const imgs = [];
    for (const svg of svgEls) imgs.push(await svgElToImage(svg));

    // Use the rendered dimensions instead of intrinsic dimensions
    const widths = imgs.map((i) => i.renderedWidth || i.width);
    const heights = imgs.map((i) => i.renderedHeight || i.height);

    const totalW =
      widths.reduce((a, b) => a + b, 0) + gapPx * Math.max(0, imgs.length - 1);
    const maxH = Math.max(...heights);

    const canvas = document.createElement("canvas");
    canvas.width = Math.ceil(totalW * overScaleFactor);
    canvas.height = Math.ceil(maxH * overScaleFactor);

    const ctx = canvas.getContext("2d");
    ctx.clearRect(0, 0, canvas.width, canvas.height);

    let x = 0;
    for (let idx = 0; idx < imgs.length; idx++) {
      const img = imgs[idx];
      const w = widths[idx];
      const h = heights[idx];
      const y = (maxH - h) / 2; // vertically center fragment
      ctx.drawImage(
        img,
        Math.round(x * overScaleFactor),
        Math.round(y * overScaleFactor),
        Math.round(w * overScaleFactor),
        Math.round(h * overScaleFactor),
      );
      x += w + gapPx;
    }

    const pngBlob = await new Promise((resolve) =>
      canvas.toBlob(resolve, "image/png"),
    );
    if (!pngBlob) throw new Error("canvas.toBlob() returned null.");

    actualImageWidth = canvas.width;
    actualImageHeight = canvas.height;
    actualPngBlob = pngBlob;

    // Return blob with dimensions for setting width attribute
    return {
      blob: pngBlob,
      width: canvas.width,
      height: canvas.height,
    };
  }

  // ----------------------------
  // Widget <img> construction + selection
  // ----------------------------
  function buildImgHTML({ tex, speech, url, displayMode, width, overScaleFactor }) {
    const safeTex = escapeAttr(tex);
    const safeSpeech = escapeAttr(speech);

    // Width attribute: PNG width divided by the over scale factor
    const widthAttr = width
      ? ` width="${Math.round(width / overScaleFactor)}"`
      : "";

    const style = displayMode
      ? 'style="display:block;margin:0.75em auto;"'
      : 'style="vertical-align:-0.35ex;"';

    return `<img class="chem-mathcat" ${style}"${widthAttr} alt="${safeSpeech}" title="${safeSpeech}" data-equation-content="${safeTex}" src="${url}" />`;
  }

  function clearDebugContainer() {
    const debugContainer = document.getElementById(DEBUG_CONTAINER_ID);
    if (!debugContainer) return;
    hideElement(debugContainer);
    debugContainer.textContent = "";
  }

  function logDebug(obj) {
    const debugContainer = document.getElementById(DEBUG_CONTAINER_ID);
    if (!debugContainer) return;
    revealElement(debugContainer);
    const message = typeof obj === "string" ? obj : JSON.stringify(obj, null, 2);
    console.error(message);
    debugContainer.textContent +=
      (debugContainer.textContent.length > 0 ? "\n" : "") + message;
  }

  function setStatusMessage(txt) {
    const statusEl = document.getElementById(STATUS_MESSAGE_CONTAINER_ID);
    if (!statusEl) return;
    statusEl.textContent = `Status: ${txt}`;
  }

  function patchSpeech(speechText) {
    if (!speechText) return speechText;

    const replacements = {
      "\uE408": "is in equilibrium with",
      "\u{1F8D1}": "is in equilibrium with",
      "\uE409": "is in equilibrium biased to the right with",
      "\u{1F8D2}": "is in equilibrium biased to the right with",
      "\uE40A": "is in equilibrium biased to the left with",
      "\u{1F8D3}": "is in equilibrium biased to the left with",
    };

    const result = [...speechText]
      .map((char) => replacements[char] ?? char)
      .join("");

    return result;
  }

  /**
   * Normalize a TeX string:
   * - If wrapped in standard LaTeX math delimiters, strip them and set displayMode accordingly.
   * - If not wrapped, trim and default displayMode = true.
   *
   * Recognized delimiter pairs:
   *   Display:   $$...$$, \[...\], \begin{equation|equation*|align|align*|gather|gather*|multline|multline*}...\end{...}
   *   Inline:    $...$, \( ... \)
   *
   * Returns: { tex: string, displayMode: boolean }
   */
  function normalizeTeXInput(input) {
    let s = String(input ?? "").trim();

    // Helper to strip a known prefix/suffix.
    const stripPair = (prefix, suffix, displayMode) => {
      const inner = s.slice(prefix.length, s.length - suffix.length).trim();
      return { tex: inner, displayMode };
    };

    // ----------------------------
    // 1) Environment forms: \begin{X}...\end{X}
    //    Treat common display math environments as displayMode=true
    // ----------------------------
    {
      const m = s.match(/^\\begin\{([a-zA-Z*]+)\}([\s\S]*)\\end\{\1\}$/);
      if (m) {
        const env = m[1];
        const inner = String(m[2] ?? "").trim();

        // Common display math envs (extend if you want more)
        const displayEnvs = new Set([
          "equation",
          "equation*",
          "align",
          "align*",
          "gather",
          "gather*",
          "multline",
          "multline*",
          "flalign",
          "flalign*",
          "alignat",
          "alignat*",
          "split",
          "eqnarray",
          "eqnarray*",
        ]);

        // If it's a math display env, return display; otherwise treat as "not a delimiter"
        if (displayEnvs.has(env)) {
          return { tex: inner, displayMode: true };
        }
        // fall through if it's some other environment
      }
    }

    // ----------------------------
    // 2) Bracket delimiters: \[...\] (display), \( ... \) (inline)
    // ----------------------------
    if (s.startsWith("\\[") && s.endsWith("\\]") && s.length >= 4) {
      return stripPair("\\[", "\\]", true);
    }
    if (s.startsWith("\\(") && s.endsWith("\\)") && s.length >= 4) {
      return stripPair("\\(", "\\)", false);
    }

    // ----------------------------
    // 3) Dollar delimiters:
    //    $$...$$ (display), $...$ (inline)
    //    For $...$: require exactly one leading $ and one trailing $, not $$.
    // ----------------------------
    if (s.startsWith("$$") && s.endsWith("$$") && s.length >= 4) {
      return stripPair("$$", "$$", true);
    }
    if (
      s.startsWith("$") &&
      s.endsWith("$") &&
      !s.startsWith("$$") &&
      !s.endsWith("$$") &&
      s.length >= 2
    ) {
      return stripPair("$", "$", false);
    }

    // ----------------------------
    // 4) No recognized wrapper: default to displayMode = true
    // ----------------------------
    return { tex: s, displayMode: true };
  }

  function setDisplayModeRadioButton(displayMode) {
    const displayRB = document.getElementById(DISPLAY_MODE_TRUE_ID);
    const inlineRB = document.getElementById(INLINE_MODE_TRUE_ID);
    displayRB.checked = !!displayMode;
    inlineRB.checked = !displayMode;
  }

  function handleTexInputChanged() {
    const texInputEl = document.getElementById(TEX_INPUT_TEXTAREA_ID);

    if (!texInputEl) return;

    const s = String(texInputEl.value ?? "").trim();

    setButtonEnabled(RENDER_BUTTON_ID, s.length>0);

    // ----------------------------
    // 1) Environment forms: \begin{X}...\end{X}
    //    Treat common display math environments as displayMode=true
    // ----------------------------
    {
      const m = s.match(/^\\begin\{([a-zA-Z*]+)\}([\s\S]*)\\end\{\1\}$/);
      if (m) {
        const env = m[1];
        const inner = String(m[2] ?? "").trim();

        // Common display math envs (extend if you want more)
        const displayEnvs = new Set([
          "equation",
          "equation*",
          "align",
          "align*",
          "gather",
          "gather*",
          "multline",
          "multline*",
          "flalign",
          "flalign*",
          "alignat",
          "alignat*",
          "split",
          "eqnarray",
          "eqnarray*",
        ]);

        // If it's a math display env, return display; otherwise treat as "not a delimiter"
        setDisplayModeRadioButton(true);
        // fall through if it's some other environment
      }
    }

    // ----------------------------
    // 2) Bracket delimiters: \[...\] (display), \( ... \) (inline)
    // ----------------------------
    if (s.startsWith("\\[") && s.endsWith("\\]") && s.length >= 4) {
      setDisplayModeRadioButton(true);
    }
    if (s.startsWith("\\(") && s.endsWith("\\)") && s.length >= 4) {
      setDisplayModeRadioButton(false);
    }

    // ----------------------------
    // 3) Dollar delimiters:
    //    $$...$$ (display), $...$ (inline)
    //    For $...$: require exactly one leading $ and one trailing $, not $$.
    // ----------------------------
    if (s.startsWith("$$") && s.endsWith("$$") && s.length >= 4) {
      setDisplayModeRadioButton(true);
    }
    if (
      s.startsWith("$") &&
      s.endsWith("$") &&
      !s.startsWith("$$") &&
      !s.endsWith("$$") &&
      s.length >= 2
    ) {
      setDisplayModeRadioButton(false);
    }
  }

  async function renderTex2ImagesAndSpeechText() {
    if(renderInProgress) return;
    renderInProgress = true;
    setButtonEnabled(RENDER_BUTTON_ID, false);

    try {
      setStatusMessage("Rendering preview…");
      clearDebugContainer();

      const texInputEl = document.getElementById(TEX_INPUT_TEXTAREA_ID);

      if (!texInputEl) {
        setStatusMessage("TeX input not found.");
        logDebug("texInputEl is null");
        return;
      }

      const speechEl = document.getElementById(SPEECH_TEXT_CONTAINER_ID);
      const mathJaxOutputEl = document.getElementById(MATHJAX_OUTPUT_CONTAINER_ID);
      const normalizedTeX = normalizeTeXInput(texInputEl.value);
      const tex = normalizedTeX.tex;

      if (!tex) {
        mathJaxOutputEl.innerHTML = "";
        speechEl.value = "";
        setStatusMessage("No TeX input found. Enter TeX to render.");
        return;
      }

      await renderTeXToMathJaxOutputDiv(mathJaxOutputEl, tex);

      setStatusMessage("Preview rendered ✓");

      // Speech generation (non-fatal)
      setStatusMessage("Generating speech (MathCAT)…");

      try {
        const displayMode = getBoolFromCheckboxOrRadioButton(DISPLAY_MODE_TRUE_ID);
        const speech = patchSpeech(await texToSpeech(tex, displayMode));

        speechEl.value = speech;
        setStatusMessage("Preview + speech ready ✓")
      } catch (e) {
        console.warn("MathCAT speech generation failed:", e);
        setStatusMessage("Preview rendered ✓ (speech unavailable — see console)");
      }

      // PNG generation (non-fatal)
      try {
        await renderPngFromMathJaxSvgs();
      } catch(e) {
        console.warn("PNG image generation failed:", e);
        setStatusMessage("MathJax SVG and speech rendered ✓ (PNG unavailable — see debug info)");
        logDebug(e);
      }
      setStatusMessage("Render complete.");
    } catch (e) {
      setStatusMessage(`Preview error: ${e?.message || e}`);
      logDebug(e?.message || e);
    } finally {
      renderInProgress = false;
      setButtonEnabled(RENDER_BUTTON_ID, true);
    }
  }

  function blobToDataUrl(blob) {
    return new Promise((resolve, reject) => {
      const r = new FileReader();
      r.onload = () => resolve(r.result);      // string: "data:image/png;base64,..."
      r.onerror = () => reject(r.error);
      r.readAsDataURL(blob);
    });
  }

  async function makeImgEmbedCodeFromPngBlob(pngBlob) {
    const dataUrl = await blobToDataUrl(pngBlob);
    const pngImageContainerEl = document.getElementById(PNG_IMAGE_CONTAINER_ID);
    const pngImageEl = pngImageContainerEl.querySelector('img');

    if(pngImageEl) {
      const attrs = [
        `alt="${escapeAttr(getStringFromInput(SPEECH_TEXT_CONTAINER_ID,"").trim())}"`,
        `title="${escapeAttr(getStringFromInput(SPEECH_TEXT_CONTAINER_ID,"").trim())}"`,
        `width="${pngImageEl.getAttribute("width")}"`,
        `style="${pngImageEl.getAttribute("style")}"`,
        `src="${escapeAttr(dataUrl)}"`
      ].filter(Boolean).join(" ");
  
      return `<img ${attrs}>`;
    }

    const attrs = [
      `alt="${escapeAttr(getStringFromInput(SPEECH_TEXT_CONTAINER_ID,"").trim())}"`,
      actualImageWidth ? `width="${escapeAttr(actualImageWidth)}"` : "",
      `src="${escapeAttr(dataUrl)}"`
    ].filter(Boolean).join(" ");

    return `<img ${attrs}>`;
  }

  function displayPngImageSize() {
    const pngImageSizeInfoEl = document.getElementById(PMG_IMAGE_SIZE_CONTAINER_ID);
    if(!pngImageSizeInfoEl) return;
    pngImageSizeInfoEl.textContent = `Actual PNG size: w:${actualImageWidth}px, h: ${actualImageHeight}px; Displayed size: w:${(actualImageWidth/actualOverScaleFactorUsed).toFixed(2)}px, h:${(actualImageHeight/actualOverScaleFactorUsed).toFixed(2)}px`;
  }
  function setImageWidthToScaleItDown(imgEl) {
    if(!imgEl) return;
    imgEl.setAttribute("width", (actualImageWidth/actualOverScaleFactorUsed).toFixed(2));
    window.setTimeout(()=>{displayPngImageSize()}, 5);
  }

  async function renderPngFromMathJaxSvgs() {

    const mathJaxOutputEl = document.getElementById(MATHJAX_OUTPUT_CONTAINER_ID);
    const containerDiv = document.getElementById(PNG_IMAGE_CONTAINER_ID);
    const overScaleFactor = getNumberFromInput(OVER_SCALE_FACTOR_ID, 4);

    const svgs = Array.from(mathJaxOutputEl.querySelectorAll("svg"));
    if (!svgs.length) throw new Error("No SVG found in preview.");

    setStatusMessage(`Converting ${svgs.length} SVG fragment(s) → single PNG…`);
    const pngBlobObject = await svgsToSinglePngBlob(svgs, overScaleFactor, 2);
    const pngBlob = pngBlobObject.blob;

    if (!(pngBlob instanceof Blob)) throw new TypeError("pngBlob must be a Blob");
    if (!(containerDiv instanceof HTMLElement)) throw new TypeError("containerDiv must be an HTMLElement");

    // Create a temporary URL for the Blob
    const url = URL.createObjectURL(pngBlob);

    // Create the <img>
    const img = document.createElement("img");
    img.alt = getStringFromInput(SPEECH_TEXT_CONTAINER_ID, "");
    img.title = img.alt;
    img.loading = "lazy";
    img.decoding = "async";

    // Optional styling so it behaves nicely in a container
    img.style.maxWidth = "100%";
    img.style.height = "auto";
    img.style.display = "block";
    if(!!actualDisplayMode) {
      img.style.marginLeft = "auto";
      img.style.marginRight = "auto";
    }
    // When it finishes loading, revoke the object URL, read image dimensions, and set width to (image actual width) / (over scale factor)
    img.addEventListener("load", () => {
      URL.revokeObjectURL(url);
      window.setTimeout(()=>{setImageWidthToScaleItDown(img);},1);
    }, { once: true });
    img.addEventListener("error", () => URL.revokeObjectURL(url), { once: true });

    img.src = url;

    // Clear container and append
    containerDiv.replaceChildren(img);
    setStatusMessage(`PNG rendered.`);

  }

  /**
   * Copy plain text to the clipboard.
   * Intended to be called directly from a user gesture (e.g., button click handler).
   *
   * @param {string} text - The plain text to copy.
   * @returns {Promise<boolean>} true if copied successfully, false otherwise.
   */
  async function copyPlainTextToClipboard(text) {
    const s = String(text ?? "");

    // Preferred: modern Clipboard API (requires HTTPS or localhost)
    if (navigator.clipboard && typeof navigator.clipboard.writeText === "function") {
      try {
        await navigator.clipboard.writeText(s);
        return true;
      } catch {
        // Fall through to legacy method
      }
    }

    // Fallback: hidden textarea + execCommand('copy')
    try {
      const ta = document.createElement("textarea");
      ta.value = s;

      // Prevent scrolling to bottom on iOS and keep it off-screen
      ta.setAttribute("readonly", "");
      ta.style.position = "fixed";
      ta.style.top = "-9999px";
      ta.style.left = "-9999px";
      ta.style.opacity = "0";

      document.body.appendChild(ta);

      ta.focus();
      ta.select();
      ta.setSelectionRange(0, ta.value.length); // iOS support

      const ok = document.execCommand("copy");
      document.body.removeChild(ta);
      return !!ok;
    } catch {
      return false;
    }
  }

  function copyAltTextToClipboard() {
    try {
      copyPlainTextToClipboard(getStringFromInput(SPEECH_TEXT_CONTAINER_ID,"").trim());
      setStatusMessage("Alt Text copied to clipboard.")
    } catch(e) {
      setStatusMessage("Error copying alt text to clipboard");
      logDebug(e);
      console.warn(e);
    }
  }

  function copyPngImageToClipboard() {
    (async () => {
      try {
        if (!(actualPngBlob instanceof Blob)) {
          setStatusMessage("No PNG available. Click Render first.");
          return;
        }

        setStatusMessage("Copying PNG to clipboard…");

        const htmlEmbedCode = await makeImgEmbedCodeFromPngBlob(actualPngBlob);

        // Best-effort: include HTML with alt/title so paste targets like Word can
        // pick up the alternative text when they prefer CF_HTML.
        const clipboardPayload = {
          "image/png": actualPngBlob,
        };

        if (htmlEmbedCode) {
          clipboardPayload["text/html"] = new Blob([htmlEmbedCode], {
            type: "text/html;charset=utf-8",
          });
        }

        const altText = getStringFromInput(SPEECH_TEXT_CONTAINER_ID, "").trim();
        if (altText) {
          clipboardPayload["text/plain"] = new Blob([altText], {
            type: "text/plain;charset=utf-8",
          });
        }

        const canWriteBinary =
          navigator.clipboard &&
          typeof navigator.clipboard.write === "function" &&
          typeof window.ClipboardItem === "function";

        if (!canWriteBinary) {
          // Fallback: at least provide HTML embed code (includes alt/title).
          const ok = await copyPlainTextToClipboard(htmlEmbedCode || "");
          setStatusMessage(
            ok
              ? "Clipboard image copy unavailable; copied HTML embed code instead."
              : "Clipboard image copy unavailable in this browser/context.",
          );
          return;
        }

        await navigator.clipboard.write([new ClipboardItem(clipboardPayload)]);
        setStatusMessage("PNG copied to clipboard.");
      } catch (e) {
        setStatusMessage("Error copying PNG image to clipboard");
        logDebug(e);
        console.warn(e);
      }
    })();
  }

  async function renderHtmlEmbedCodeAndCopyToClipboard() {
    if(actualPngBlob != null) {
      try {
        const htmlEmbedCode = await makeImgEmbedCodeFromPngBlob(actualPngBlob);
        copyPlainTextToClipboard(htmlEmbedCode);
        setStatusMessage("HTML embed code copied to clipboard.")
      } catch(e) {
        setStatusMessage("Error copying HTML embed code to clipboard");
        logDebug(e);
        console.warn(e);
      }
    }
  } 
  
  function downLoadPngImage() {
    try {
      if (!(actualPngBlob instanceof Blob)) {
        setStatusMessage("No PNG available. Click Render first.");
        return;
      }

      const filename = "chemical_formula.png";
      const url = URL.createObjectURL(actualPngBlob);

      const a = document.createElement("a");
      a.href = url;
      a.download = filename;
      a.rel = "noopener";
      a.style.position = "fixed";
      a.style.left = "-9999px";

      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);

      // Revoke shortly after the click to allow the download to start.
      window.setTimeout(() => URL.revokeObjectURL(url), 1000);

      setStatusMessage(`Downloaded ${filename}.`);
    } catch (e) {
      setStatusMessage("Error downloading PNG image");
      logDebug(e);
      console.warn(e);
    }
  }

  function resetWebApp() {

  }

  // ----------------------------
  // init
  // ----------------------------
  async function initChemToolWebApp() {
    MathJax = await loadMathJaxV4();
    mathCAT = await ensureMathCAT();

    (async () => {
      const versionInfoEl = document.getElementById(VERSION_INFO_CONTAINER_ID);
      try {
        const mathJaxVersion = window.MathJax?.version || "unknown";
        const mathCATVersion = mathCAT.getVersion?.() || "unknown";
        versionInfoEl.innerHTML = `Version info: MathJax ${mathJaxVersion} • MathCAT ${mathCATVersion}`;
      } catch (e) {
        versionInfoEl.textContent = "Error loading MathJax and MathCAT " + e.toString();
        logDebug(e.toString())
      }
    })();

    const texInputEl = document.getElementById(TEX_INPUT_TEXTAREA_ID);
    texInputEl.addEventListener("change", handleTexInputChanged);
    texInputEl.addEventListener("input", handleTexInputChanged);
    handleTexInputChanged();

    const renderBtn = document.getElementById(RENDER_BUTTON_ID);
    renderBtn.addEventListener("click", renderTex2ImagesAndSpeechText);

    const copyAltTextBtn = document.getElementById(COPY_ALT_TEXT_BUTTON_ID);
    copyAltTextBtn.addEventListener("click", copyAltTextToClipboard);

    const copyImageElBtn = document.getElementById(COPY_IMAGE_BUTTON_ID);
    copyImageElBtn.addEventListener("click", copyPngImageToClipboard);

    const copyImageAsHtmlBtn = document.getElementById(COPY_IMAGE_AS_HTML_CODE_BUTTON_ID);
    copyImageAsHtmlBtn.addEventListener("click", renderHtmlEmbedCodeAndCopyToClipboard);

    const downloadImageBtn = document.getElementById(DOWNLOAD_IMAGE_BUTTON_ID);
    downloadImageBtn.addEventListener("click", downLoadPngImage);

    const resetBtn = document.getElementById(RESET_BUTTON_ID);
    resetBtn.addEventListener("click", resetWebApp);

    window.__ChemToolWebAppInstalled = true;
    setStatusMessage('Ready');
  }

  // Expose init globally
  window.__InitChemToolWebApp = initChemToolWebApp;
  document.addEventListener("DOMContentLoaded", window.__InitChemToolWebApp);
})();
