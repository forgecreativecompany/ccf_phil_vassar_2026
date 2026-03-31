/**
 * CCF Phil Vassar 2026 – Google Sheets Integration Module
 * ─────────────────────────────────────────────────────────
 * Add this entire file to the JavaScript section of your Duda custom widget.
 *
 * HOW IT WORKS
 * ────────────
 * 1. A MutationObserver watches the Step 4 (Confirmation) panel.
 * 2. The moment that panel becomes visible (payment succeeded), it:
 *      a. Reads all order fields from the DOM (confirmation card + form inputs)
 *      b. Generates a PDF of the rendered ticket(s) using html2canvas + jsPDF
 *         (gracefully skipped if those libraries are not loaded)
 *      c. POSTs everything to your deployed Google Apps Script web app
 * 3. The Apps Script saves the PDF to Google Drive and logs the row to the
 *    Google Sheet so your staff can email each customer manually.
 *
 * REQUIRED SETUP
 * ──────────────
 * 1. Deploy google_apps_script/Code.gs as a Google Apps Script Web App
 *    (Execute as: Me · Who has access: Anyone)
 * 2. Copy the deployment URL into the Duda widget property "sheetsProxyUrl"
 *    OR hardcode it in CCF_DEFAULT_SHEETS_URL below.
 * 3. (Optional) Add html2canvas and jsPDF CDN links to your Duda page head
 *    for PDF capture:
 *      <script src="https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js"></script>
 *      <script src="https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js"></script>
 *
 * DUDA WIDGET PROPERTY (Settings panel → Content)
 * ─────────────────────────────────────────────────
 *   Name:    sheetsProxyUrl
 *   Label:   Google Sheets Proxy URL
 *   Type:    text
 *   Binding: {{sheetsProxyUrl}}   (referenced as window.dmAPI or widget vars)
 *
 * The widget's HTML template already contains {{eventTitle}} etc.
 * Add a matching property for sheetsProxyUrl and Duda will inject its value
 * into the page. Then set CCF_DEFAULT_SHEETS_URL = "{{sheetsProxyUrl}}" in
 * the widget JS, or read it from window.CCF_SHEETS_URL as shown below.
 */

(function (global) {
  'use strict';

  // ── CONFIGURATION ──────────────────────────────────────────────────────────
  //
  // Option A: hardcode the Apps Script URL here (easiest for a single event)
  var CCF_DEFAULT_SHEETS_URL = '';  // e.g. 'https://script.google.com/macros/s/AKfy.../exec'
  //
  // Option B: set window.CCF_SHEETS_URL anywhere before this script loads,
  //           or bind it via a Duda widget property (see header comment).
  //
  // ───────────────────────────────────────────────────────────────────────────

  // ── INTERNAL STATE ─────────────────────────────────────────────────────────
  var _observerAttached = false;
  var _submitted        = false;   // guard against double-submit

  // ── PUBLIC API ─────────────────────────────────────────────────────────────

  /**
   * Manually submit an order to Google Sheets.
   * Call this from your payment-success handler if you prefer explicit control
   * over the automatic MutationObserver approach.
   *
   * @param {Object} orderData  – see field list in Code.gs
   * @param {string} [pdfBase64] – base64-encoded PDF (no "data:" prefix)
   * @returns {Promise<{ok: boolean}>}
   */
  function submitOrder(orderData, pdfBase64) {
    var url = getScriptUrl();
    if (!url) {
      console.warn('[CCF Sheets] No Apps Script URL configured – order not logged to Google Sheets.');
      return Promise.resolve({ ok: false, reason: 'no_url' });
    }

    var payload = Object.assign({}, orderData, {
      pdfBase64:    pdfBase64    || '',
      purchaseDate: orderData.purchaseDate || new Date().toISOString()
    });

    /*
     * We POST with Content-Type: text/plain to avoid a CORS preflight request.
     * Apps Script returns Access-Control-Allow-Origin: * for simple requests,
     * so the response IS readable even without mode: 'no-cors'.
     */
    return fetch(url, {
      method:  'POST',
      headers: { 'Content-Type': 'text/plain' },
      body:    JSON.stringify(payload)
    })
    .then(function (response) {
      return response.json();
    })
    .then(function (result) {
      console.log('[CCF Sheets] Order logged:', result);
      return result;
    })
    .catch(function (err) {
      /*
       * Fallback: if the normal fetch fails (e.g. network hiccup or an
       * unexpected CORS rejection), retry once with no-cors so at least
       * the data gets delivered even if we can't read the response.
       */
      console.warn('[CCF Sheets] Normal fetch failed, retrying no-cors:', err.message);
      return fetch(url, {
        method:  'POST',
        mode:    'no-cors',
        headers: { 'Content-Type': 'text/plain' },
        body:    JSON.stringify(payload)
      })
      .then(function () {
        return { ok: true, note: 'sent_no_cors' };
      })
      .catch(function (err2) {
        console.error('[CCF Sheets] Both submit attempts failed:', err2);
        return { ok: false, error: err2.message };
      });
    });
  }

  /**
   * Capture the rendered ticket list as a multi-page PDF.
   * Returns a Promise that resolves to a base64 string (no "data:" prefix),
   * or '' if html2canvas / jsPDF are not available.
   */
  function captureTicketPdf() {
    return new Promise(function (resolve) {
      var el = document.querySelector('.js-ticket-list');
      if (!el || el.children.length === 0) { resolve(''); return; }

      // Require html2canvas
      if (typeof global.html2canvas !== 'function') {
        console.info('[CCF Sheets] html2canvas not loaded – PDF capture skipped.');
        resolve('');
        return;
      }

      // Support both jspdf UMD bundle (global.jspdf.jsPDF) and legacy (global.jsPDF)
      var jsPDFCtor = (global.jspdf && global.jspdf.jsPDF) || global.jsPDF;
      if (!jsPDFCtor) {
        console.info('[CCF Sheets] jsPDF not loaded – PDF capture skipped.');
        resolve('');
        return;
      }

      global.html2canvas(el, {
        scale:   2,
        useCORS: true,
        logging: false,
        backgroundColor: '#ffffff'
      })
      .then(function (canvas) {
        var imgData  = canvas.toDataURL('image/png');
        var pdf      = new jsPDFCtor({ orientation: 'portrait', unit: 'pt', format: 'a4' });
        var pageW    = pdf.internal.pageSize.getWidth();
        var pageH    = pdf.internal.pageSize.getHeight();
        var imgH     = (canvas.height / canvas.width) * pageW;
        var yOffset  = 0;

        // Tile across multiple pages if tickets overflow a single page
        while (yOffset < imgH) {
          if (yOffset > 0) pdf.addPage();
          pdf.addImage(imgData, 'PNG', 0, -yOffset, pageW, imgH);
          yOffset += pageH;
        }

        var b64 = pdf.output('datauristring').split(',')[1];
        resolve(b64);
      })
      .catch(function (err) {
        console.warn('[CCF Sheets] PDF capture error:', err);
        resolve('');
      });
    });
  }

  // ── DOM SCRAPING ───────────────────────────────────────────────────────────

  /**
   * Read order data from the Step 4 confirmation card and the Step 2 form
   * inputs (which remain in the DOM after submission).
   */
  function scrapeOrderData() {
    function text(sel) {
      var el = document.querySelector(sel);
      return el ? (el.textContent || el.innerText || '').trim() : '';
    }
    function val(sel) {
      var el = document.querySelector(sel);
      return el ? (el.value || '').trim() : '';
    }

    var fullName  = text('.js-conf-name');
    var nameParts = fullName.split(/\s+/);
    var firstName = nameParts[0] || val('.js-first');
    var lastName  = nameParts.slice(1).join(' ') || val('.js-last');

    // M&G eligibility: the widget sets this text in .js-conf-mg
    var mgText    = text('.js-conf-mg').toLowerCase();
    var mgEligible = mgText.includes('eligible') ||
                     mgText.includes('entered')  ||
                     mgText.includes('yes')       ||
                     mgText.includes('entered in drawing');

    // Parse quantity – might be "2 tickets" or just "2"
    var qtyRaw  = text('.js-conf-qty');
    var qtyNum  = parseInt(qtyRaw, 10) || 1;

    return {
      orderNumber:       text('.js-conf-ordernum'),
      firstName:         firstName,
      lastName:          lastName,
      email:             text('.js-conf-email') || val('.js-email'),
      phone:             val('.js-phone'),
      organization:      val('.js-org'),
      address:           val('.js-address'),
      city:              val('.js-city'),
      state:             val('.js-state'),
      zip:               val('.js-zip'),
      quantity:          qtyNum,
      orderTotal:        text('.js-conf-total') || text('.js-sum-total'),
      ticketTotal:       text('.js-sum-tickets'),
      processingFee:     text('.js-sum-fee'),
      paymentMethod:     detectPaymentMethod(),
      paymentId:         '',   // populated by the explicit-hook path if available
      meetGreetEligible: mgEligible,
      purchaseDate:      new Date().toISOString()
    };
  }

  /** Best-effort: detect which payment method was used. */
  function detectPaymentMethod() {
    // PayPal container visible = PayPal was used
    var ppBox = document.querySelector('.ccf-paypal-box');
    if (ppBox && ppBox.offsetParent !== null) return 'PayPal';

    // Stripe box visible = Stripe was used
    var stBox = document.querySelector('.js-stripe-box');
    if (stBox && stBox.style.display !== 'none') return 'Stripe';

    return 'Unknown';
  }

  // ── MUTATION OBSERVER (automatic trigger) ─────────────────────────────────

  /**
   * Watch the Step 4 panel. When it becomes visible, scrape + submit.
   * Safe to call multiple times – will only attach one observer.
   */
  function attachConfirmationObserver() {
    if (_observerAttached) return;
    _observerAttached = true;

    function tryAttach() {
      var panel = document.querySelector('.js-step-panel-4');
      if (!panel) {
        // Panel not yet in DOM (widget still loading) – retry
        setTimeout(tryAttach, 400);
        return;
      }

      var observer = new MutationObserver(function (mutations) {
        mutations.forEach(function (mutation) {
          if (mutation.attributeName !== 'style') return;
          var style     = panel.getAttribute('style') || '';
          var isHidden  = /display\s*:\s*none/i.test(style);
          if (!isHidden && !_submitted) {
            _submitted = true;   // prevent double-fire

            // Give the widget ~300 ms to populate the confirmation fields
            setTimeout(function () {
              var orderData = scrapeOrderData();
              captureTicketPdf().then(function (pdfBase64) {
                submitOrder(orderData, pdfBase64);
              });
            }, 300);
          }
        });
      });

      observer.observe(panel, { attributes: true, attributeFilter: ['style'] });
    }

    tryAttach();
  }

  // ── HELPER ─────────────────────────────────────────────────────────────────

  function getScriptUrl() {
    // Priority: explicit window var → default constant → Duda widget binding
    return global.CCF_SHEETS_URL
      || CCF_DEFAULT_SHEETS_URL
      || (global.dmAPI && global.dmAPI.getWidgetProperty
          ? global.dmAPI.getWidgetProperty('sheetsProxyUrl')
          : '');
  }

  // ── EXPORT ─────────────────────────────────────────────────────────────────

  global.ccfSheetsIntegration = {
    /**
     * Called automatically via MutationObserver.
     * Also call manually from your payment-success handler for extra reliability:
     *
     *   ccfSheetsIntegration.submitOrder({
     *     orderNumber: '...', firstName: '...', email: '...', ...
     *   });
     */
    submitOrder:       submitOrder,
    captureTicketPdf:  captureTicketPdf,
    scrapeOrderData:   scrapeOrderData,

    /**
     * Kick off the auto-observer. Called at the bottom of this file,
     * but safe to call again if the widget re-renders.
     */
    init: attachConfirmationObserver
  };

  // ── AUTO-INIT ──────────────────────────────────────────────────────────────
  // Start watching as soon as this script loads.
  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', attachConfirmationObserver);
  } else {
    attachConfirmationObserver();
  }

})(window);

/* ─────────────────────────────────────────────────────────────────────────────
 * INTEGRATION GUIDE FOR YOUR EXISTING WIDGET JS
 * ─────────────────────────────────────────────────────────────────────────────
 *
 * The MutationObserver above handles submission automatically, but if you want
 * to pass the exact Payment ID (PayPal capture ID / Stripe PaymentIntent ID)
 * you can also call submitOrder explicitly inside your payment success handler.
 *
 * PAYPAL EXAMPLE
 * ──────────────
 *   // Inside your onApprove / captureOrder success callback:
 *   paypal.Buttons({
 *     onApprove: function(data, actions) {
 *       return actions.order.capture().then(function(details) {
 *         // ... your existing step-4 display logic ...
 *
 *         // Submit to Google Sheets with the real PayPal order ID
 *         var orderData = ccfSheetsIntegration.scrapeOrderData();
 *         orderData.paymentMethod = 'PayPal';
 *         orderData.paymentId     = details.id;          // e.g. "4XF53....."
 *         ccfSheetsIntegration.captureTicketPdf().then(function(pdf) {
 *           ccfSheetsIntegration.submitOrder(orderData, pdf);
 *         });
 *       });
 *     }
 *   }).render('#paypal-button-container');
 *
 *
 * STRIPE EXAMPLE
 * ──────────────
 *   // After stripe.confirmPayment() resolves successfully:
 *   stripe.confirmPayment({ elements, confirmParams: {...} }).then(function(result) {
 *     if (!result.error) {
 *       // ... your existing step-4 display logic ...
 *
 *       var orderData = ccfSheetsIntegration.scrapeOrderData();
 *       orderData.paymentMethod = 'Stripe';
 *       orderData.paymentId     = result.paymentIntent.id;  // e.g. "pi_3P..."
 *       ccfSheetsIntegration.captureTicketPdf().then(function(pdf) {
 *         ccfSheetsIntegration.submitOrder(orderData, pdf);
 *       });
 *     }
 *   });
 *
 * ───────────────────────────────────────────────────────────────────────────── */
