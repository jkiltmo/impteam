/* Shared utility helpers for all Implementation Team tools */
(function (global) {
  'use strict';

  function xmlEscape(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }

  function escapeHtml(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function sanitizeFilename(s, maxLen) {
    var limit = maxLen || 120;
    return String(s == null ? '' : s)
      .replace(/[\/\\?%*:|"<>]/g, '_')
      .replace(/\s+/g, ' ')
      .trim()
      .slice(0, limit);
  }

  function downloadBlob(blob, filename) {
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 2000);
  }

  function setStatus(el, msg, kind) {
    if (!el) return;
    el.textContent = msg || '';
    if (!msg) {
      el.className = 'status';
      return;
    }
    var cls = 'status';
    if (kind === 'error' || kind === true) cls += ' error';
    else if (kind === 'warning') cls += ' warning';
    else if (kind === 'success') cls += ' success';
    el.className = cls;
  }

  function createProgress(fillEl, labelEl) {
    return {
      set: function (percent, label) {
        var n = Math.max(0, Math.min(100, Math.round(percent)));
        if (fillEl) {
          fillEl.style.width = n + '%';
          if (fillEl.parentElement) {
            fillEl.parentElement.setAttribute('aria-valuenow', String(n));
          }
        }
        if (labelEl) {
          labelEl.textContent = label != null ? label : (n + '%');
        }
      },
      reset: function (label) {
        this.set(0, label || 'Idle');
      }
    };
  }

  /* Yield briefly so browser repaints progress bars on heavy loops */
  function nextFrame() {
    return new Promise(function (resolve) { setTimeout(resolve, 16); });
  }

  /* Fetch a binary template from local repo first, with optional fallback URL */
  var templateCache = new Map();
  async function fetchBinaryTemplate(localUrl, fallbackUrl, label) {
    var cacheKey = localUrl + '|' + (fallbackUrl || '');
    if (templateCache.has(cacheKey)) {
      return { buffer: templateCache.get(cacheKey).slice(0), source: 'cache' };
    }

    async function tryUrl(url) {
      var res = await fetch(url, { cache: 'no-store' });
      if (!res.ok) throw new Error('HTTP ' + res.status);
      var ct = (res.headers.get('content-type') || '').toLowerCase();
      if (ct.includes('text/html')) {
        throw new Error('Returned HTML instead of binary file');
      }
      return await res.arrayBuffer();
    }

    try {
      var buf = await tryUrl(localUrl);
      templateCache.set(cacheKey, buf.slice(0));
      return { buffer: buf, source: 'local' };
    } catch (localErr) {
      if (fallbackUrl) {
        try {
          var fbBuf = await tryUrl(fallbackUrl);
          templateCache.set(cacheKey, fbBuf.slice(0));
          return { buffer: fbBuf, source: 'fallback' };
        } catch (fbErr) {
          throw new Error(
            'Could not load ' + (label || localUrl) +
            '. Local file failed (' + localErr.message + ') and fallback failed (' + fbErr.message + '). ' +
            'Make sure you are running through a web server (or Test Site Locally.bat) and that the template exists in the templates/ folder.'
          );
        }
      }
      throw new Error(
        'Could not load template "' + localUrl + '" (' + localErr.message + '). ' +
        'Make sure you are viewing the site via a web server (use Test Site Locally.bat) and the file exists in templates/.'
      );
    }
  }

  /* Wire a drag-and-drop container around a file input */
  function wireDropzone(zoneEl, inputEl, onChange) {
    if (!zoneEl || !inputEl) return;
    var fileDisplay = zoneEl.querySelector('.drop-file');

    function updateDisplay() {
      var file = inputEl.files && inputEl.files[0];
      if (file) {
        zoneEl.classList.add('has-file');
        if (fileDisplay) fileDisplay.textContent = 'Selected: ' + file.name;
      } else {
        zoneEl.classList.remove('has-file');
        if (fileDisplay) fileDisplay.textContent = '';
      }
      if (typeof onChange === 'function') onChange(file || null);
    }

    ['dragenter', 'dragover'].forEach(function (evt) {
      zoneEl.addEventListener(evt, function (e) {
        e.preventDefault();
        e.stopPropagation();
        zoneEl.classList.add('drag-over');
      });
    });
    ['dragleave', 'drop'].forEach(function (evt) {
      zoneEl.addEventListener(evt, function (e) {
        e.preventDefault();
        e.stopPropagation();
        zoneEl.classList.remove('drag-over');
      });
    });

    zoneEl.addEventListener('drop', function (e) {
      var files = e.dataTransfer && e.dataTransfer.files;
      if (files && files.length) {
        try {
          var dt = new DataTransfer();
          dt.items.add(files[0]);
          inputEl.files = dt.files;
        } catch (err) {
          // Older browsers fallback
        }
        updateDisplay();
      }
    });

    inputEl.addEventListener('change', updateDisplay);
    updateDisplay();

    return { refresh: updateDisplay };
  }

  /* Reassign unique wp:docPr IDs inside a Word document XML DOM to prevent Word corruption warnings */
  function deduplicateDocPrIds(xmlDoc) {
    var nodes = xmlDoc.getElementsByTagName('*');
    var nextId = 1;
    for (var i = 0; i < nodes.length; i++) {
      if (nodes[i].localName === 'docPr') {
        nodes[i].setAttribute('id', String(nextId++));
      }
    }
  }

  /* Warn if opened directly via file:// where fetch() of local templates/CSVs is blocked by browsers */
  function warnIfFileProtocol(statusEl) {
    if (location.protocol === 'file:' && statusEl) {
      setStatus(
        statusEl,
        'Heads up: You opened this page directly from a folder (file://). Browsers block local template/CSV loading in file:// mode. Double-click "Test Site Locally.bat" in this folder to test properly.',
        'warning'
      );
    }
  }

  global.ImpShared = {
    xmlEscape: xmlEscape,
    escapeHtml: escapeHtml,
    sanitizeFilename: sanitizeFilename,
    downloadBlob: downloadBlob,
    setStatus: setStatus,
    createProgress: createProgress,
    nextFrame: nextFrame,
    fetchBinaryTemplate: fetchBinaryTemplate,
    wireDropzone: wireDropzone,
    deduplicateDocPrIds: deduplicateDocPrIds,
    warnIfFileProtocol: warnIfFileProtocol
  };
})(window);
