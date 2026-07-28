(function () {
  var mapperVersion = '20260721_capped_pricing_v1';
  if (window.__nosisColumnMapperInstalledVersion === mapperVersion) return;
  window.__nosisColumnMapperInstalled = true;
  window.__nosisColumnMapperInstalledVersion = mapperVersion;

  var inspectUrl = new URL('/webapi/spreadsheet-import-inspect', window.location.origin).toString();
  var validateUrl = new URL('/webapi/spreadsheet-import-validate', window.location.origin).toString();
  var uploadEndpoints = {
    catalog: '/webapi/excel-upload',
    price_sheet: '/webapi/update-manufacturer-six',
    kit: '/webapi/kit-excel-upload',
    tote: '/webapi/tote-excel-upload',
    tray: '/webapi/tray-excel-upload',
    procedure: '/webapi/procedure-excel-upload'
  };

  function importTitle(importType, payload) {
    if (importType === 'catalog') return 'Upload Product Catalog';
    if (importType === 'price_sheet') return payload && payload.pricing_type === 'procedure' ? 'Upload Capped Procedure Price Sheet' : 'Upload Product Price Sheet';
    if (importType === 'opening_stock') return 'Upload Opening Stock';
    if (importType === 'kit') return 'Bulk Upload Kits';
    if (importType === 'tote') return 'Bulk Upload Totes';
    if (importType === 'tray') return 'Bulk Upload Trays';
    if (importType === 'procedure') return 'Bulk Upload Procedures';
    return 'Map Excel Columns';
  }

  function fileFieldsForImport(importType) {
    // price_sheet arrives under different keys depending on the caller: the manufacturer
    // onboarding wizard posts `uploadGlobalProductPricingFile`, while the /contracts page
    // "Upload Price Sheet" / per-card "Re-upload Price Sheet" modals post `price_sheet`.
    if (importType === 'price_sheet') return ['uploadGlobalProductPricingFile', 'price_sheet', 'priceSheet'];
    return ['globalProductCatalogue'];
  }

  function payloadFile(payload, importType) {
    if (!payload) return null;
    var keys = fileFieldsForImport(importType);
    for (var i = 0; i < keys.length; i++) {
      if (payload[keys[i]]) return payload[keys[i]];
    }
    return null;
  }

  function hasFilePayload(filePayload) {
    return !!(filePayload && filePayloadName(filePayload) && filePayloadData(filePayload));
  }

  function payloadHasFile(payload, importType) {
    return hasFilePayload(payloadFile(payload, importType));
  }

  function hasMapping(payload, importType) {
    if (!payload) return false;
    if (payload.__skip_column_mapper || payload['__skip_column_mapper_' + importType]) return true;
    if (importType === 'catalog') return !!(payload.catalog_column_mapping || payload.column_mapping || payload.columnMapping);
    if (importType === 'price_sheet') return !!(payload.price_sheet_column_mapping || payload.priceSheetColumnMapping || payload.column_mapping || payload.columnMapping);
    return !!(payload.column_mapping || payload.columnMapping);
  }

  function mapperImportType(meta, body) {
    if (!meta || String(meta.method || '').toUpperCase() !== 'POST') return null;
    if (typeof body !== 'string') return null;
    var url = String(meta.url || '');
    try {
      var payload = JSON.parse(body);
      if (url.includes('/open-stock-excel-upload') && payloadHasFile(payload, 'opening_stock') && !hasMapping(payload, 'opening_stock')) return 'opening_stock';
      if (url.includes('/excel-upload') && payloadHasFile(payload, 'catalog') && !hasMapping(payload, 'catalog')) return 'catalog';
      if (url.includes('/update-manufacturer-six') && payloadHasFile(payload, 'price_sheet') && !hasMapping(payload, 'price_sheet')) return 'price_sheet';
      if (url.includes('/contract-price-sheet-upload') && payloadHasFile(payload, 'price_sheet') && !hasMapping(payload, 'price_sheet')) return 'price_sheet';
      if (url.includes('/store-manufacture-record')) {
        var needsCatalog = payloadHasFile(payload, 'catalog') && !hasMapping(payload, 'catalog');
        var needsPrice = payloadHasFile(payload, 'price_sheet') && !hasMapping(payload, 'price_sheet');
        return needsCatalog || needsPrice ? 'manufacturer_onboarding' : null;
      }
      return null;
    } catch (error) {
      return null;
    }
  }

  function jsonHeaders(capturedHeaders) {
    var headers = { 'Content-Type': 'application/json', Accept: 'application/json' };
    Object.keys(capturedHeaders || {}).forEach(function (key) {
      if (/^authorization$/i.test(key)) headers.Authorization = capturedHeaders[key];
      if (/^x-requested-with$/i.test(key)) headers['X-Requested-With'] = capturedHeaders[key];
    });
    if (!headers.Authorization) {
      var token = readUserContext().token;
      if (token) headers.Authorization = 'Bearer ' + token;
    }
    return headers;
  }

  function postJson(url, payload, capturedHeaders) {
    return fetch(url, {
      method: 'POST',
      credentials: 'same-origin',
      headers: jsonHeaders(capturedHeaders),
      body: JSON.stringify(payload)
    }).then(function (response) {
      return response.json().then(function (json) {
        if (!response.ok || (json && (json.status === 0 || json.status === -1))) {
          var message = json && (json.message || json.error) ? (json.message || json.error) : 'Request failed.';
          var err = new Error(message);
          err.response = json;
          throw err;
        }
        return json;
      });
    });
  }

  function responseErrors(error) {
    var response = error && error.response ? error.response : {};
    if (Array.isArray(response.errors)) return response.errors;
    if (response.data && Array.isArray(response.data.errors)) return response.data.errors;
    return [];
  }

  function readableError(error) {
    var items = responseErrors(error);
    var detail = items.slice(0, 12).map(function (item) {
      return 'Row ' + (item.row || '-') + ': ' + (item.message || item);
    }).join('\n');
    return (error && error.message ? error.message : 'Request failed.') + (detail ? '\n\n' + detail : '');
  }

  function escapeHtml(value) {
    return String(value == null ? '' : value)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#039;');
  }

  function applyMappedPayload(originalPayload, importType, collected, headerRow, sheetName) {
    var next = Object.assign({}, originalPayload);
    if (importType === 'price_sheet') {
      // /update-manufacturer-six reads the price_sheet_* keys; the /contracts
      // ContractPriceSheetController reads the generic column_mapping/default_values/header_row.
      // Write both so the same mapped re-POST works for either endpoint.
      next.price_sheet_column_mapping = collected.mapping;
      next.price_sheet_default_values = collected.defaults;
      next.price_sheet_header_row = headerRow;
      next.column_mapping = collected.mapping;
      next.default_values = collected.defaults;
      next.header_row = headerRow;
      next.sheet_name = sheetName;
      return next;
    }
    if (importType === 'catalog' && originalPayload.__nosis_onboarding_payload) {
      next.catalog_column_mapping = collected.mapping;
      next.catalog_default_values = collected.defaults;
      next.catalog_header_row = headerRow;
      next.sheet_name = sheetName;
      return next;
    }
    next.column_mapping = collected.mapping;
    next.default_values = collected.defaults;
    next.header_row = headerRow;
    next.sheet_name = sheetName;
    return next;
  }

  var wizardUploadMappings = [];
  var wizardMappingSession = 1;

  function resetWizardMappingSession() {
    wizardMappingSession += 1;
    wizardUploadMappings = [];
  }

  function filePayloadName(filePayload) {
    return String((filePayload && (filePayload.fileName || filePayload.name || filePayload.filename)) || '');
  }

  function filePayloadData(filePayload) {
    return String((filePayload && (filePayload.fileData || filePayload.data || filePayload.base64)) || '')
      .replace(/^data:.*;base64,/, '')
      .replace(/\s+/g, '');
  }

  function filePayloadSignature(filePayload) {
    var data = filePayloadData(filePayload);
    return [
      filePayloadName(filePayload).toLowerCase(),
      data.length,
      data.slice(0, 96),
      data.slice(-96)
    ].join('|');
  }

  function mappedColumnMapping(mappedPayload, importType) {
    if (importType === 'price_sheet') return mappedPayload.price_sheet_column_mapping || mappedPayload.column_mapping || {};
    if (importType === 'catalog') return mappedPayload.catalog_column_mapping || mappedPayload.column_mapping || {};
    return mappedPayload.column_mapping || {};
  }

  function mappedDefaults(mappedPayload, importType) {
    if (importType === 'price_sheet') return mappedPayload.price_sheet_default_values || mappedPayload.default_values || {};
    if (importType === 'catalog') return mappedPayload.catalog_default_values || mappedPayload.default_values || {};
    return mappedPayload.default_values || {};
  }

  function mappedHeaderRow(mappedPayload, importType) {
    if (importType === 'price_sheet') return mappedPayload.price_sheet_header_row || mappedPayload.header_row || 1;
    if (importType === 'catalog') return mappedPayload.catalog_header_row || mappedPayload.header_row || 1;
    return mappedPayload.header_row || 1;
  }

  function rememberWizardMapping(importType, sourcePayload, mappedPayload) {
    var filePayload = payloadFile(sourcePayload, importType);
    if (!filePayload) return;

    var entry = {
      importType: importType,
      session: wizardMappingSession,
      signature: filePayloadSignature(filePayload),
      fileName: filePayloadName(filePayload),
      skipped: !!(mappedPayload && mappedPayload.__skip_column_mapper),
      mapping: mappedColumnMapping(mappedPayload || {}, importType),
      defaults: mappedDefaults(mappedPayload || {}, importType),
      headerRow: mappedHeaderRow(mappedPayload || {}, importType)
    };

    wizardUploadMappings = wizardUploadMappings.filter(function (item) {
      return !(item.importType === entry.importType && item.signature === entry.signature);
    });
    wizardUploadMappings.push(entry);
  }

  function findWizardMapping(importType, filePayload) {
    var signature = filePayloadSignature(filePayload);
    for (var i = wizardUploadMappings.length - 1; i >= 0; i--) {
      var item = wizardUploadMappings[i];
      if (item.importType === importType && item.session === wizardMappingSession && item.signature === signature) return item;
    }
    return null;
  }

  function applyWizardMapping(payload, importType) {
    var filePayload = payloadFile(payload, importType);
    var entry = hasFilePayload(filePayload) ? findWizardMapping(importType, filePayload) : null;
    if (!entry || hasMapping(payload, importType)) return { payload: payload, changed: false };

    var next = Object.assign({}, payload);
    if (entry.skipped) {
      next['__skip_column_mapper_' + importType] = true;
      return { payload: next, changed: true };
    }

    if (importType === 'price_sheet') {
      next.price_sheet_column_mapping = entry.mapping;
      next.price_sheet_default_values = entry.defaults;
      next.price_sheet_header_row = entry.headerRow;
      return { payload: next, changed: true };
    }

    if (importType === 'catalog') {
      next.catalog_column_mapping = entry.mapping;
      next.catalog_default_values = entry.defaults;
      next.catalog_header_row = entry.headerRow;
      return { payload: next, changed: true };
    }

    return { payload: payload, changed: false };
  }

  function applyWizardMappings(payload, url) {
    var next = payload;
    var changed = false;
    var path = String(url || '');
    var result;

    if (path.includes('/store-manufacture-record')) {
      result = applyWizardMapping(next, 'catalog');
      next = result.payload;
      changed = changed || result.changed;
      result = applyWizardMapping(next, 'price_sheet');
      next = result.payload;
      changed = changed || result.changed;
      return { payload: next, changed: changed };
    }

    if (path.includes('/update-manufacturer-six')) {
      result = applyWizardMapping(next, 'price_sheet');
      return { payload: result.payload, changed: result.changed };
    }

    // FABLE 2026-07-03: the standalone "Add/Replace Global Product Catalog" modal posts the
    // catalog straight to /excel-upload. If the inline mapper already ran for this file,
    // carry that mapping into the request so the popup mapper does NOT open a second time.
    if (path.includes('/excel-upload') && !path.includes('/open-stock-excel-upload')) {
      result = applyWizardMapping(next, 'catalog');
      return { payload: result.payload, changed: result.changed };
    }

    return { payload: payload, changed: false };
  }

  function normalizeMapperLabel(value) {
    return String(value == null ? '' : value).replace(/[^A-Za-z0-9]/g, '').toLowerCase();
  }

  function fieldKey(field) {
    return String(field && field.key ? field.key : '');
  }

  function catalogMapperFields(fields) {
    var next = (fields || []).map(function (field) {
      if (fieldKey(field) === 'product_type') {
        return Object.assign({}, field, { label: 'PB Type' });
      }
      return field;
    });
    var fallbackFields = [
      { key: 'product_type', label: 'PB Type', required: false },
      { key: 'product_line', label: 'Product Line', required: false },
      { key: 'family', label: 'Family', required: false }
    ];

    fallbackFields.forEach(function (field) {
      if (!next.some(function (item) { return fieldKey(item) === field.key; })) {
        next.push(field);
      }
    });

    return next;
  }

  function procedurePriceSheetFields() {
    return [
      { key: 'procedure_code', label: 'Procedure Code', required: true },
      { key: 'procedure_name', label: 'Procedure Name', required: true },
      { key: 'capped_price', label: 'Capped Price', required: true }
    ];
  }

  function mapperFieldsForImport(importType, fields, payload) {
    if (importType === 'price_sheet' && payload && payload.pricing_type === 'procedure') return procedurePriceSheetFields();
    return importType === 'catalog' ? catalogMapperFields(fields) : fields;
  }

  function findHeaderLabel(headers, labels) {
    for (var i = 0; i < labels.length; i++) {
      var normalizedLabel = normalizeMapperLabel(labels[i]);
      var match = (headers || []).find(function (header) {
        return normalizeMapperLabel(header.label) === normalizedLabel;
      });
      if (match) return match.label;
    }
    return '';
  }

  function mapperSuggestionsForImport(importType, suggestions, headers, payload) {
    if (importType === 'price_sheet' && payload && payload.pricing_type === 'procedure') {
      return {
        procedure_code: findHeaderLabel(headers, ['Procedure Code', 'ProcedureCode', 'Code']),
        procedure_name: findHeaderLabel(headers, ['Procedure Name', 'ProcedureName', 'Name']),
        capped_price: findHeaderLabel(headers, ['Capped Price', 'CappedPrice', 'Cap Price', 'Procedure Price'])
      };
    }
    if (importType !== 'catalog') return suggestions || {};
    var next = Object.assign({}, suggestions || {});
    if (!next.product_type) next.product_type = findHeaderLabel(headers, ['PB Type']);
    if (!next.product_line) next.product_line = findHeaderLabel(headers, ['Product Line']);
    if (!next.family) next.family = findHeaderLabel(headers, ['Family']);
    return next;
  }

  function buildModal(inspectData, originalPayload, capturedHeaders, importType, options) {
    options = options || {};
    var inlineTarget = options.inlineTarget || null;
    var isInline = !!inlineTarget;
    var data = inspectData.data || {};
    var headers = data.headers || [];
    var fields = mapperFieldsForImport(importType, data.fields || [], originalPayload);
    var suggestions = mapperSuggestionsForImport(importType, data.suggested_mapping || {}, headers, originalPayload);
    var resolvedPayload = null;
    var filePayload = payloadFile(originalPayload, importType);
    var headerRow = data.header_row || 1;
    var sheetName = data.sheet_name || '';
    var availableSheets = data.available_sheets || (sheetName ? [sheetName] : []);

    function headerByLabel(label) {
      return headers.find(function (header) { return header.label === label; });
    }

    function sampleHtmlFor(label) {
      if (!label) return '<span class="nosis-column-mapper-muted">Choose a column to preview its contents.</span>';
      var header = headerByLabel(label);
      var values = header && header.sample_values ? header.sample_values.slice(0, 5) : [];
      if (!values.length) return '<strong>' + escapeHtml(label) + '</strong><br><span class="nosis-column-mapper-muted">No sample rows found.</span>';
      return [
        '<strong>' + escapeHtml(label) + '</strong>',
        '<div class="nosis-column-mapper-sample-list">',
        values.map(function (value) { return '<span>' + escapeHtml(value == null || value === '' ? '-' : value) + '</span>'; }).join(''),
        '</div>'
      ].join('');
    }

    return new Promise(function (resolve, reject) {
      var overlay = document.createElement('div');
      overlay.className = isInline ? 'nosis-column-mapper-inline' : 'nosis-column-mapper-overlay';
      overlay.innerHTML = [
        '<div class="nosis-column-mapper-panel' + (isInline ? ' nosis-column-mapper-inline-panel' : '') + '" role="' + (isInline ? 'region' : 'dialog') + '" aria-label="Map Excel columns">',
        '  <div class="nosis-column-mapper-header">',
        '    <div>',
        '      <h3>' + escapeHtml(importTitle(importType, originalPayload)) + '</h3>',
        '      <p>' + escapeHtml((data.file && data.file.name) || (filePayload && filePayload.fileName) || 'Uploaded spreadsheet') + ' · Mapper v' + escapeHtml(mapperVersion) + '</p>',
        '    </div>',
        '    <button type="button" class="nosis-column-mapper-icon" data-action="cancel" aria-label="Close">&times;</button>',
        '  </div>',
        '  <div class="nosis-column-mapper-summary">',
        '    <label>Sheet: <select data-sheet-name>' + availableSheets.map(function (name) { return '<option value="' + escapeHtml(name) + '"' + (name === sheetName ? ' selected' : '') + '>' + escapeHtml(name) + '</option>'; }).join('') + '</select></label>',
        '    <span>Header row: ' + escapeHtml(headerRow) + '</span>',
        '    <span>Rows: ' + escapeHtml(data.total_data_rows || 0) + '</span>',
        '  </div>',
        '  <div class="nosis-column-mapper-tablewrap">',
        '    <table class="nosis-column-mapper-table">',
        '      <thead><tr><th>DB Field</th><th>Excel Column</th><th>Column Contents</th></tr></thead>',
        '      <tbody></tbody>',
        '    </table>',
        '  </div>',
        '  <div class="nosis-column-mapper-result" aria-live="polite"></div>',
        '  <div class="nosis-column-mapper-actions">',
        '    <button type="button" class="nosis-column-mapper-secondary" data-action="skip">Use Current Template</button>',
        '    <button type="button" class="nosis-column-mapper-secondary" data-action="validate">Validate Mapping</button>',
        '    <button type="button" class="nosis-column-mapper-primary" data-action="continue" disabled>Continue</button>',
        '  </div>',
        '</div>'
      ].join('');

      var tbody = overlay.querySelector('tbody');
      fields.forEach(function (field) {
        var row = document.createElement('tr');
        var suggested = suggestions[field.key] || '';
        var required = field.required ? '<span class="nosis-column-mapper-required">Required</span>' : '<span class="nosis-column-mapper-optional">Optional</span>';
        var options = '<option value="">Not mapped</option>' + headers.map(function (header) {
          var selected = header.label === suggested ? ' selected' : '';
          return '<option value="' + escapeHtml(header.label) + '"' + selected + '>' + escapeHtml(header.letter + ' - ' + header.label) + '</option>';
        }).join('');

        row.innerHTML = [
          '<td><strong>' + escapeHtml(field.label) + '</strong><br>' + required + '</td>',
          '<td><select class="form-select form-select-sm nosis-column-map-select" data-map-field="' + escapeHtml(field.key) + '">' + options + '</select><input type="text" data-default-field="' + escapeHtml(field.key) + '" placeholder="Default when blank (optional)" /></td>',
          '<td class="nosis-column-mapper-samples">' + sampleHtmlFor(suggested) + '</td>'
        ].join('');
        tbody.appendChild(row);
      });

      function close() {
        if (overlay.parentNode) overlay.parentNode.removeChild(overlay);
      }

      function collect() {
        var mapping = {};
        overlay.querySelectorAll('[data-map-field]').forEach(function (select) {
          if (select.value) mapping[select.getAttribute('data-map-field')] = select.value;
        });
        var defaults = {};
        overlay.querySelectorAll('[data-default-field]').forEach(function (input) {
          if (input.value.trim()) defaults[input.getAttribute('data-default-field')] = input.value.trim();
        });
        return { mapping: mapping, defaults: defaults };
      }

      function updateSampleCell(select) {
        var row = select.closest ? select.closest('tr') : null;
        var sampleCell = row ? row.querySelector('.nosis-column-mapper-samples') : null;
        if (sampleCell) sampleCell.innerHTML = sampleHtmlFor(select.value);
      }

      function setResult(type, html) {
        var result = overlay.querySelector('.nosis-column-mapper-result');
        result.className = 'nosis-column-mapper-result ' + type;
        result.innerHTML = html;
      }

      function validate() {
        var collected = collect();
        var requiredMissing = fields.filter(function (field) {
          return field.required && !collected.mapping[field.key] && !collected.defaults[field.key];
        });
        if (requiredMissing.length) {
          setResult('error', 'Map required fields: ' + requiredMissing.map(function (field) { return escapeHtml(field.label); }).join(', '));
          return;
        }

        var button = overlay.querySelector('[data-action="validate"]');
        var continueButton = overlay.querySelector('[data-action="continue"]');
        button.disabled = true;
        continueButton.disabled = true;
        setResult('info', 'Validating mapped rows...');

        postJson(validateUrl, {
          import_type: importType,
          pricing_type: originalPayload.pricing_type || 'product',
          manufacturer_id: originalPayload.manufacture_id || originalPayload.manufacturer_id || originalPayload.manufacturer,
          globalProductCatalogue: filePayload,
          column_mapping: collected.mapping,
          default_values: collected.defaults,
          header_row: headerRow,
          sheet_name: sheetName
        }, capturedHeaders).then(function (response) {
          var preview = response.data && response.data.preview_rows ? response.data.preview_rows : [];
          var first = preview[0] || {};
          resolvedPayload = applyMappedPayload(originalPayload, importType, collected, headerRow, sheetName);
          continueButton.disabled = false;
          var previewLeft = first['Procedure Code'] || first.procedure_code || first['Product Code'] || first.product_code || first.container_code || '-';
          var previewRight = first['Capped Price'] || first.capped_price || first['Product Description'] || first.product_description || first.price || first.serial_or_lot_number || first.component_product_code || first.container_name || '-';
          setResult('success', 'Validated ' + escapeHtml(response.data.rows_count || 0) + ' rows. Preview: ' + escapeHtml(previewLeft) + ' / ' + escapeHtml(previewRight));
        }).catch(function (error) {
          var details = '';
          var errors = responseErrors(error);
          if (errors.length) {
            details = '<ul>' + errors.slice(0, 8).map(function (item) {
              return '<li>Row ' + escapeHtml(item.row) + ': ' + escapeHtml(item.message) + '</li>';
            }).join('') + '</ul>';
          }
          setResult('error', escapeHtml(error.message || 'Validation failed.') + details);
        }).finally(function () {
          button.disabled = false;
        });
      }

      overlay.addEventListener('change', function (event) {
        var sheetSelect = event.target && event.target.closest ? event.target.closest('[data-sheet-name]') : null;
        if (sheetSelect && sheetSelect.value !== sheetName) {
          setResult('info', 'Loading worksheet ' + escapeHtml(sheetSelect.value) + '...');
          postJson(inspectUrl, {
            import_type: importType,
            pricing_type: originalPayload.pricing_type || 'product',
            manufacturer_id: originalPayload.manufacture_id || originalPayload.manufacturer_id || originalPayload.manufacturer,
            globalProductCatalogue: filePayload,
            sheet_name: sheetSelect.value
          }, capturedHeaders).then(function (nextInspectData) {
            close();
            buildModal(nextInspectData, originalPayload, capturedHeaders, importType, options).then(resolve, reject);
          }).catch(function (error) {
            setResult('error', escapeHtml(readableError(error)).replace(/\n/g, '<br>'));
          });
          return;
        }
        var select = event.target && event.target.closest ? event.target.closest('[data-map-field]') : null;
        if (select) updateSampleCell(select);
      });

      overlay.addEventListener('click', function (event) {
        var action = event.target && event.target.getAttribute('data-action');
        if (!action) return;
        if (action === 'cancel') {
          close();
          reject(new Error('Column mapping cancelled.'));
        }
        if (action === 'skip') {
          close();
          resolve(Object.assign({}, originalPayload, { __skip_column_mapper: true }));
        }
        if (action === 'validate') validate();
        if (action === 'continue' && resolvedPayload) {
          close();
          resolve(resolvedPayload);
        }
      });

      if (isInline) {
        inlineTarget.innerHTML = '';
        inlineTarget.appendChild(overlay);
        overlay.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
      } else {
        document.body.appendChild(overlay);
      }
    });
  }

  function openMapper(payload, capturedHeaders, importType, options) {
    var filePayload = payloadFile(payload, importType);
    if (!hasFilePayload(filePayload)) return Promise.reject(new Error('No spreadsheet file selected.'));
    return postJson(inspectUrl, {
      import_type: importType,
      pricing_type: payload.pricing_type || 'product',
      manufacturer_id: payload.manufacture_id || payload.manufacturer_id || payload.manufacturer,
      globalProductCatalogue: filePayload,
      sheet_name: payload.sheet_name || ''
    }, capturedHeaders).then(function (inspectData) {
      return buildModal(inspectData, payload, capturedHeaders, importType, options);
    });
  }

  function readUserContext() {
    var stored = {};
    try { stored = JSON.parse(localStorage.getItem('User') || '{}'); } catch (_) {}
    var user = stored.user || stored || {};
    var token = localStorage.getItem('auth_token') || localStorage.getItem('authToken') || stored.auth_token || stored.authToken || '';
    return {
      manufacturerId: user.manf_id || user.manufacturer_id || user.manufacture_id || '',
      distributorCode: user.dist_code || user.distributor_code || '',
      token: token
    };
  }

  function readFileAsDataUrl(file) {
    return new Promise(function (resolve, reject) {
      var reader = new FileReader();
      reader.onload = function () { resolve(String(reader.result || '')); };
      reader.onerror = function () { reject(new Error('Could not read selected file.')); };
      reader.readAsDataURL(file);
    });
  }

  function showDirectUploadStart(importType) {
    var context = readUserContext();
    return new Promise(function (resolve, reject) {
      var overlay = document.createElement('div');
      overlay.className = 'nosis-column-mapper-overlay';
      overlay.innerHTML = [
        '<div class="nosis-column-mapper-panel nosis-direct-upload-panel" role="dialog" aria-modal="true" aria-label="Upload spreadsheet">',
        '  <div class="nosis-column-mapper-header">',
        '    <div><h3>' + escapeHtml(importTitle(importType)) + '</h3><p>Select the Excel file first, then map its columns to DB fields.</p></div>',
        '    <button type="button" class="nosis-column-mapper-icon" data-action="cancel" aria-label="Close">&times;</button>',
        '  </div>',
        '  <div class="nosis-direct-upload-form">',
        '    <label>Manufacturer ID<input data-field="manufacturer" type="number" min="1" placeholder="Auto-resolved for procedures" value="' + escapeHtml(context.manufacturerId) + '" /></label>',
        '    <label>Excel / CSV File<input data-field="file" type="file" accept=".xlsx,.xls,.csv" /></label>',
        '    <div class="nosis-column-mapper-result info" style="display:block">You will choose which Excel column maps to each DB field on the next screen.</div>',
        '  </div>',
        '  <div class="nosis-column-mapper-actions">',
        '    <button type="button" class="nosis-column-mapper-secondary" data-action="cancel">Cancel</button>',
        '    <button type="button" class="nosis-column-mapper-primary" data-action="next">Next</button>',
        '  </div>',
        '</div>'
      ].join('');

      function close() {
        if (overlay.parentNode) overlay.parentNode.removeChild(overlay);
      }

      overlay.addEventListener('click', function (event) {
        var action = event.target && event.target.getAttribute('data-action');
        if (!action) return;
        if (action === 'cancel') {
          close();
          reject(new Error('Upload cancelled.'));
          return;
        }
        if (action === 'next') {
          var manufacturerId = overlay.querySelector('[data-field="manufacturer"]').value.trim();
          var fileInput = overlay.querySelector('[data-field="file"]');
          var file = fileInput.files && fileInput.files[0];
          if (!manufacturerId || !file) {
            var result = overlay.querySelector('.nosis-column-mapper-result');
            result.className = 'nosis-column-mapper-result error';
            result.innerHTML = 'Manufacturer ID and file are required.';
            return;
          }
          close();
          resolve({ manufacturerId: manufacturerId, file: file, token: context.token });
        }
      });

      document.body.appendChild(overlay);
    });
  }

  function runDirectMappedUpload(importType) {
    showDirectUploadStart(importType).then(function (selection) {
      return readFileAsDataUrl(selection.file).then(function (fileData) {
        var headers = selection.token ? { Authorization: 'Bearer ' + selection.token } : {};
        var filePayload = { fileName: selection.file.name, fileData: fileData };
        var payload = importType === 'price_sheet'
          ? { manufacturer_id: selection.manufacturerId, uploadGlobalProductPricingFile: filePayload }
          : { manufacture_id: selection.manufacturerId, manufacturer_id: selection.manufacturerId, globalProductCatalogue: filePayload };

        return openMapper(payload, headers, importType).then(function (mappedPayload) {
          var endpoint = uploadEndpoints[importType];
          return postJson(endpoint, mappedPayload, headers).then(function (response) {
            window.alert(response.message || 'Upload completed.');
            window.location.reload();
            return response;
          });
        });
      });
    }).catch(function (error) {
      if (error && error.message && !/cancelled/i.test(error.message)) window.alert(error.message);
    });
  }

  function shouldHandleDirectUploadClick(target) {
    var trigger = target && target.closest ? target.closest('button,a,[role="button"]') : null;
    if (!trigger || trigger.closest('.nosis-column-mapper-overlay')) return null;
    // The /contracts page ships its own React "Upload Price Sheet" modal (distributor +
    // facility selects) that posts real contract rows. The direct-upload interception here
    // is only for the manufacturer-onboarding wizard, so never hijack the contracts page.
    if (routeLooksLikeContractsPage()) return null;
    if (routeLooksLikeManufacturerWizard()) return null;
    var text = String(trigger.innerText || trigger.textContent || '').replace(/\s+/g, ' ').trim().toLowerCase();
    if (!text || text.includes('download')) return null;
    if (/upload\s+(global\s+)?product\s+(catalog|catalogue)/.test(text)) return { trigger: trigger, type: 'catalog' };
    if (/upload\s+(product\s+)?(pricing\s+file|price\s+sheet|pricing\s+sheet)/.test(text)) return { trigger: trigger, type: 'price_sheet' };
    return null;
  }

  document.addEventListener('click', function (event) {
    var match = shouldHandleDirectUploadClick(event.target);
    if (!match) return;
    event.preventDefault();
    event.stopPropagation();
    if (event.stopImmediatePropagation) event.stopImmediatePropagation();
    runDirectMappedUpload(match.type);
  }, true);

  document.addEventListener('click', function (event) {
    var target = event.target;
    var trigger = target && target.closest ? target.closest('button,a,[role="button"]') : null;
    var text = normalizedText(trigger && (trigger.innerText || trigger.textContent || ''));
    // Reset only when ENTERING the wizard from the list page ("Create New Manufacturer").
    // The wizard's final submit button says "Create Manufacturer" — resetting there wiped the
    // remembered inline mapping and forced the popup mapper to reopen at submit time.
    if (text === 'create new manufacturer') {
      resetWizardMappingSession();
      return;
    }

    var input = target && target.matches && target.matches('input[type="file"]') ? target : null;
    if (!inferManufacturerWizardUploadType(input)) return;
    input.removeAttribute('data-nosis-mapper-marker');
    input.removeAttribute('data-nosis-mapper-state');
    try { input.value = ''; } catch (_) {}
  }, true);

  function normalizedText(value) {
    return String(value || '').replace(/\s+/g, ' ').trim().toLowerCase();
  }

  function visibleText(node) {
    if (!node) return '';
    return normalizedText(node.innerText || node.textContent || '');
  }

  function textFromAncestors(node, maxDepth) {
    var parts = [];
    var current = node;
    var depth = 0;
    while (current && current !== document.body && depth < maxDepth) {
      parts.push(visibleText(current));
      current = current.parentElement;
      depth++;
    }
    return normalizedText(parts.join(' '));
  }

  function routeLooksLikeContractsPage() {
    // BrowserRouter serves the contracts screen at <basename>/contracts (e.g. /react-now/contracts).
    var path = normalizedText(window.location.pathname + ' ' + window.location.hash);
    return /(^|\/|#)contracts(\/|$|\?|\s)/.test(path);
  }

  function routeLooksLikeManufacturerWizard() {
    var url = normalizedText(window.location.pathname + ' ' + window.location.hash + ' ' + window.location.search);
    var bodyText = visibleText(document.body);
    return url.includes('manufacturer') || bodyText.includes('create manufacturer') || bodyText.includes('manage manufacturers');
  }

  function inferManufacturerWizardUploadType(input) {
    if (!input || input.type !== 'file') return null;
    if (input.closest && input.closest('.nosis-column-mapper-overlay')) return null;
    if (!routeLooksLikeManufacturerWizard()) return null;

    var inputName = normalizedText(input.getAttribute('name') || input.name || '');
    var scopedNode = input.closest && input.closest('.multisteps-form__panel,.tab-pane,.card,form,section,main');
    var scopeText = visibleText(scopedNode);
    var ancestorText = textFromAncestors(input, 8);
    var fullText = normalizedText(scopeText + ' ' + ancestorText);

    if (fullText.includes('product pricing file') || fullText.includes('pricing sheet') || fullText.includes('price sheet')) {
      return 'price_sheet';
    }

    if (
      inputName.includes('globalproductcatalogue') ||
      inputName.includes('globalproductcatalog') ||
      fullText.includes('upload global product catalogue template') ||
      fullText.includes('upload global product catalog template') ||
      fullText.includes('upload global product catalogue msrp') ||
      fullText.includes('upload global product catalog msrp') ||
      fullText.includes('download the global product catalogue file') ||
      fullText.includes('download the global product catalog file')
    ) {
      return 'catalog';
    }

    if (fullText.includes('global product catalogue') || fullText.includes('global product catalog')) {
      var activeStepText = visibleText(document.querySelector('.multisteps-form__progress-btn.js-active,.active,[aria-current="step"]'));
      return activeStepText.includes('product pricing file') ? 'price_sheet' : 'catalog';
    }

    return null;
  }

  function inlineHostForWizardInput(input, importType) {
    if (!input || !input.parentNode) return null;
    var host = input.closest && input.closest('.col-lg-12,.col-md-12,.col-sm-12,.col-12,.form-group,.mb-3,.mb-4,.row,section,form');
    if (!host || host === document.body) host = input.parentElement;

    var parent = host.parentNode || input.parentNode;
    var existing = parent.querySelector ? parent.querySelector('.nosis-column-mapper-inline-host[data-import-type="' + importType + '"]') : null;
    if (existing) return existing;

    var inlineHost = document.createElement('div');
    inlineHost.className = 'nosis-column-mapper-inline-host';
    inlineHost.setAttribute('data-import-type', importType);
    parent.insertBefore(inlineHost, host.nextSibling);
    return inlineHost;
  }

  function showInlineMapperStatus(input, importType, message, type) {
    var host = inlineHostForWizardInput(input, importType);
    if (!host) return null;
    host.innerHTML = [
      '<div class="nosis-column-mapper-inline-status ' + escapeHtml(type || 'info') + '">',
      escapeHtml(message),
      '</div>'
    ].join('');
    return host;
  }

  function runManufacturerWizardFileMapping(input, importType, file) {
    var inlineTarget = showInlineMapperStatus(input, importType, 'Preparing column mapper...', 'info');
    return readFileAsDataUrl(file).then(function (fileData) {
      var context = readUserContext();
      var filePayload = { fileName: file.name, fileData: fileData };
      var payload = importType === 'price_sheet'
        ? { manufacturer_id: context.manufacturerId, uploadGlobalProductPricingFile: filePayload }
        : { manufacture_id: context.manufacturerId, manufacturer_id: context.manufacturerId, globalProductCatalogue: filePayload, __nosis_onboarding_payload: true };
      var headers = context.token ? { Authorization: 'Bearer ' + context.token } : {};

      input.setAttribute('data-nosis-mapper-state', 'open');
      return openMapper(payload, headers, importType, { inlineTarget: inlineTarget }).then(function (mappedPayload) {
        rememberWizardMapping(importType, payload, mappedPayload);
        input.setAttribute('data-nosis-mapper-state', 'mapped');
        return mappedPayload;
      });
    }).catch(function (error) {
      input.removeAttribute('data-nosis-mapper-state');
      if (error && error.message && !/cancelled/i.test(error.message)) {
        showInlineMapperStatus(input, importType, error.message, 'error');
        window.alert(error.message);
      }
      throw error;
    });
  }

  document.addEventListener('change', function (event) {
    var input = event.target;
    var importType = inferManufacturerWizardUploadType(input);
    if (!importType) return;

    var file = input.files && input.files[0];
    if (!file) return;

    var marker = [importType, file.name, file.size, file.lastModified].join('|');
    var state = input.getAttribute('data-nosis-mapper-state');
    if (input.getAttribute('data-nosis-mapper-marker') === marker && (state === 'queued' || state === 'open')) return;
    input.setAttribute('data-nosis-mapper-marker', marker);
    input.setAttribute('data-nosis-mapper-state', 'queued');

    setTimeout(function () {
      runManufacturerWizardFileMapping(input, importType, file).catch(function () {});
    }, 0);
  }, true);

  function mapManufacturerOnboardingPayload(payload, headers) {
    var next = Object.assign({}, payload, { __nosis_onboarding_payload: true });
    var chain = Promise.resolve(next);
    if (payloadHasFile(payload, 'catalog') && !payload.catalog_column_mapping) {
      chain = chain.then(function (current) {
        return openMapper(current, headers, 'catalog').then(function (mapped) {
          return Object.assign({}, current, {
            catalog_column_mapping: mapped.catalog_column_mapping || mapped.column_mapping,
            catalog_default_values: mapped.catalog_default_values || mapped.default_values,
            catalog_header_row: mapped.catalog_header_row || mapped.header_row
          });
        });
      });
    }
    if (payloadHasFile(payload, 'price_sheet') && !payload.price_sheet_column_mapping) {
      chain = chain.then(function (current) {
        return openMapper(current, headers, 'price_sheet').then(function (mapped) {
          return Object.assign({}, current, {
            price_sheet_column_mapping: mapped.price_sheet_column_mapping || mapped.column_mapping,
            price_sheet_default_values: mapped.price_sheet_default_values || mapped.default_values,
            price_sheet_header_row: mapped.price_sheet_header_row || mapped.header_row
          });
        });
      });
    }
    return chain.then(function (mapped) {
      delete mapped.__nosis_onboarding_payload;
      return mapped;
    });
  }

  var containerBulkEndpoints = {
    kit: '/webapi/kit-excel-upload',
    tote: '/webapi/tote-excel-upload',
    tray: '/webapi/tray-excel-upload',
    procedure: '/webapi/procedure-excel-upload'
  };

  function inferContainerBulkType() {
    var url = String(window.location.pathname + window.location.hash + window.location.search).toLowerCase();
    if (url.includes('kit')) return 'kit';
    if (url.includes('tote') || url.includes('tot')) return 'tote';
    if (url.includes('tray')) return 'tray';
    if (url.includes('procedure')) return 'procedure';
    return null;
  }

  function showContainerBulkStart(defaultType) {
    var context = readUserContext();
    return new Promise(function (resolve, reject) {
      var overlay = document.createElement('div');
      overlay.className = 'nosis-column-mapper-overlay';
      overlay.innerHTML = [
        '<div class="nosis-column-mapper-panel nosis-container-bulk-panel" role="dialog" aria-modal="true" aria-label="Bulk upload">',
        '  <div class="nosis-column-mapper-header">',
        '    <div><h3>Bulk Upload</h3><p>Create kits, totes, trays, or procedures from Excel.</p></div>',
        '    <button type="button" class="nosis-column-mapper-icon" data-action="cancel" aria-label="Close">&times;</button>',
        '  </div>',
        '  <div class="nosis-container-bulk-form">',
        '    <label>Import Type<select data-field="type"><option value="kit">Kit</option><option value="tote">Tote</option><option value="tray">Tray</option><option value="procedure">Procedure</option></select></label>',
        '    <label>Manufacturer ID<input data-field="manufacturer" type="number" min="1" placeholder="Required" value="' + escapeHtml(context.manufacturerId) + '" /></label>',
        '    <label>Distributor Code<input data-field="distributor" type="text" placeholder="Optional" value="' + escapeHtml(context.distributorCode) + '" /></label>',
        '    <label>Excel / CSV File<input data-field="file" type="file" accept=".xlsx,.xls,.csv" /></label>',
        '    <div class="nosis-column-mapper-result info" style="display:block">Choose the worksheet, then map its columns to the required fields on the next screen. Ownership is taken from your signed-in role.</div>',
        '  </div>',
        '  <div class="nosis-column-mapper-actions">',
        '    <button type="button" class="nosis-column-mapper-secondary" data-action="cancel">Cancel</button>',
        '    <button type="button" class="nosis-column-mapper-primary" data-action="next">Next</button>',
        '  </div>',
        '</div>'
      ].join('');
      overlay.querySelector('[data-field="type"]').value = defaultType || 'kit';
      function close() { if (overlay.parentNode) overlay.parentNode.removeChild(overlay); }
      overlay.addEventListener('click', function (event) {
        var action = event.target && event.target.getAttribute('data-action');
        if (!action) return;
        if (action === 'cancel') { close(); reject(new Error('Bulk upload cancelled.')); return; }
        if (action === 'next') {
          var type = overlay.querySelector('[data-field="type"]').value;
          var manufacturerId = overlay.querySelector('[data-field="manufacturer"]').value.trim();
          var distributorCode = overlay.querySelector('[data-field="distributor"]').value.trim();
          var fileInput = overlay.querySelector('[data-field="file"]');
          var file = fileInput.files && fileInput.files[0];
          if (!manufacturerId || !file) {
            var result = overlay.querySelector('.nosis-column-mapper-result');
            result.className = 'nosis-column-mapper-result error';
            result.innerHTML = 'Manufacturer ID and file are required.';
            return;
          }
          close();
          resolve({ type: type, manufacturerId: manufacturerId, distributorCode: distributorCode, file: file, token: context.token });
        }
      });
      document.body.appendChild(overlay);
    });
  }

  function summarizeDryRun(type, response) {
    var data = response.data || {};
    var preview = data.preview || [];
    if (type === 'procedure') {
      var procedures = preview.slice(0, 5).map(function (item) { return '- ' + item.code + ': ' + item.name; }).join('\n');
      return 'Validated ' + (data.procedures_count || 0) + ' procedure(s). Visibility: ' + (data.visibility_scope || '-') + '.\n\n' + procedures + '\n\nImport now?';
    }
    var lines = preview.slice(0, 5).map(function (item) { return '- ' + item.code + ' (' + item.components + ' components)'; }).join('\n');
    return 'Validated ' + (data.containers_count || 0) + ' ' + type + '(s) and ' + (data.components_count || 0) + ' component rows.\n\n' + lines + '\n\nImport now?';
  }

  function runContainerBulkUpload(defaultType) {
    showContainerBulkStart(defaultType).then(function (selection) {
      return readFileAsDataUrl(selection.file).then(function (fileData) {
        var payload = {
          manufacturer_id: selection.manufacturerId,
          distributor_code: selection.distributorCode,
          globalProductCatalogue: { fileName: selection.file.name, fileData: fileData }
        };
        var headers = selection.token ? { Authorization: 'Bearer ' + selection.token } : {};
        return openMapper(payload, headers, selection.type).then(function (mappedPayload) {
          var endpoint = containerBulkEndpoints[selection.type];
          return postJson(endpoint, Object.assign({}, mappedPayload, { dry_run: true }), headers).then(function (dryRun) {
            if (!window.confirm(summarizeDryRun(selection.type, dryRun))) return null;
            return postJson(endpoint, Object.assign({}, mappedPayload, { dry_run: false }), headers).then(function (created) {
              window.alert((created.message || 'Bulk import completed.') + '\nCreated: ' + ((created.data && created.data.created_count) || 0));
              window.location.reload();
              return created;
            });
          });
        });
      });
    }).catch(function (error) {
      if (error && error.message && !/cancelled/i.test(error.message)) window.alert(readableError(error));
    });
  }

  function ensureContainerBulkButton() {
    var type = inferContainerBulkType();
    var existing = document.getElementById('nosis-container-bulk-upload');
    if (!type) { if (existing) existing.remove(); return; }
    if (existing) {
      existing.setAttribute('data-type', type);
      existing.textContent = 'Bulk Upload ' + (type === 'tote' ? 'Totes' : type.charAt(0).toUpperCase() + type.slice(1) + 's');
      return;
    }
    var button = document.createElement('button');
    button.id = 'nosis-container-bulk-upload';
    button.type = 'button';
    button.className = 'nosis-container-bulk-button';
    button.setAttribute('data-type', type);
    button.textContent = 'Bulk Upload ' + (type === 'tote' ? 'Totes' : type.charAt(0).toUpperCase() + type.slice(1) + 's');
    button.addEventListener('click', function () { runContainerBulkUpload(button.getAttribute('data-type') || type); });
    document.body.appendChild(button);
  }

  var style = document.createElement('style');
  style.textContent = [
    '.nosis-column-mapper-overlay{position:fixed;inset:0;z-index:2147483647;background:rgba(52,71,103,.38);display:flex;align-items:center;justify-content:center;padding:24px}',
    '.nosis-column-mapper-panel{width:min(980px,100%);max-height:88vh;overflow:auto;background:#fff;border:1px solid #dee2e6;border-radius:.85rem;box-shadow:0 12px 28px rgba(50,50,93,.12),0 4px 12px rgba(0,0,0,.08);color:#67748e;font-family:inherit}',
    '.nosis-column-mapper-inline-host{width:100%;margin:1rem 0 1.5rem}.nosis-column-mapper-inline{width:100%}.nosis-column-mapper-inline-panel{width:100%;max-height:none;box-shadow:none;border:1px solid #d1d9e6}.nosis-column-mapper-inline .nosis-column-mapper-tablewrap{max-height:430px}.nosis-column-mapper-inline-status{border-radius:.55rem;border:1px solid rgba(77,195,197,.35);background:rgba(77,195,197,.12);color:#344767;font:13px inherit;padding:.75rem .875rem;margin:.75rem 0}.nosis-column-mapper-inline-status.error{border-color:#f5c2c7;background:#f8d7da;color:#842029}',
    '.nosis-column-mapper-header{display:flex;align-items:flex-start;justify-content:space-between;padding:1rem 1.25rem;border-bottom:1px solid #dee2e6;background:transparent}',
    '.nosis-column-mapper-header h3{margin:0;color:#344767;font-size:1rem;line-height:1.25;font-weight:700}.nosis-column-mapper-header p{margin:.35rem 0 0;color:#8392ab;font-size:.8125rem}',
    '.nosis-column-mapper-icon{border:1px solid #d1d9e6;background:#fff;color:#8392ab;width:32px;height:32px;border-radius:50%;font-size:20px;line-height:26px;cursor:pointer;box-shadow:inset 2px 2px 5px rgba(209,217,230,.65),inset -3px -3px 7px rgba(255,255,255,.9)}.nosis-column-mapper-icon:hover{color:#344767}',
    '.nosis-column-mapper-summary{display:flex;gap:.5rem;flex-wrap:wrap;padding:.75rem 1.25rem;background:#f8f9fa;border-bottom:1px solid #dee2e6;font-size:.8125rem;color:#8392ab}.nosis-column-mapper-summary span{border:1px solid #dee2e6;border-radius:999px;background:#fff;padding:.25rem .625rem}',
    '.nosis-column-mapper-tablewrap{padding:1rem 1.25rem;overflow:auto}.nosis-column-mapper-table{width:100%;border-collapse:collapse;font-size:.8125rem;color:#67748e}',
    '.nosis-column-mapper-table th,.nosis-column-mapper-table td{border-bottom:1px solid #e9ecef;text-align:left;vertical-align:top;padding:.65rem .75rem}.nosis-column-mapper-table tr:last-child td{border-bottom:0}',
    '.nosis-column-mapper-table th{background:#f8f9fa;color:#344767;font-weight:700}.nosis-column-mapper-table select,.nosis-column-mapper-table input{width:100%;min-height:38px;border:1px solid #d1d9e6;border-radius:.55rem;padding:.5rem .75rem;background:#fff;color:#344767;box-shadow:inset 2px 2px 5px rgba(209,217,230,.45),inset -3px -3px 7px rgba(255,255,255,.75)}.nosis-column-mapper-table select:focus{border-color:#4dc3c5;outline:0;box-shadow:0 0 0 .15rem rgba(77,195,197,.18)}',
    '.nosis-column-mapper-required{color:#fb6340;font-size:.75rem}.nosis-column-mapper-optional,.nosis-column-mapper-muted,.nosis-column-mapper-samples{color:#8392ab;font-size:.75rem}',
    '.nosis-column-mapper-table th:nth-child(1){width:28%}.nosis-column-mapper-table th:nth-child(2){width:30%}.nosis-column-mapper-table th:nth-child(3){width:42%}.nosis-column-mapper-samples strong{display:block;color:#344767;font-size:.75rem;margin-bottom:.375rem}.nosis-column-mapper-sample-list{display:flex;flex-wrap:wrap;gap:.375rem}.nosis-column-mapper-sample-list span{max-width:180px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;background:#f8f9fa;border:1px solid #dee2e6;color:#67748e;border-radius:.5rem;padding:.25rem .5rem}',
    '.nosis-column-mapper-result{margin:0 1.25rem 1rem;padding:.65rem .75rem;border-radius:.55rem;font-size:.8125rem;display:none}.nosis-column-mapper-result.info,.nosis-column-mapper-result.success,.nosis-column-mapper-result.error{display:block}.nosis-column-mapper-result.info{background:rgba(77,195,197,.12);color:#344767;border:1px solid rgba(77,195,197,.35)}.nosis-column-mapper-result.success{background:rgba(45,206,137,.12);color:#1f7a52;border:1px solid rgba(45,206,137,.35)}.nosis-column-mapper-result.error{background:#f8d7da;color:#842029;border:1px solid #f5c2c7}.nosis-column-mapper-result ul{margin:.5rem 0 0;padding-left:1.25rem}',
    '.nosis-column-mapper-actions{display:flex;justify-content:flex-end;gap:.625rem;padding:1rem 1.25rem;border-top:1px solid #dee2e6;background:transparent}.nosis-column-mapper-actions button{border-radius:.5rem;padding:.625rem .875rem;font-weight:700;cursor:pointer;font-size:.8125rem}.nosis-column-mapper-primary{border:0;background-image:linear-gradient(310deg,#344767,#344767);color:#fff;box-shadow:0 4px 6px rgba(50,50,93,.11),0 1px 3px rgba(0,0,0,.08)}.nosis-column-mapper-secondary{border:1px solid #d1d9e6;background:#fff;color:#344767}.nosis-column-mapper-actions button:disabled{opacity:.55;cursor:not-allowed}',
    '.nosis-direct-upload-panel,.nosis-container-bulk-panel{max-width:680px}.nosis-direct-upload-form,.nosis-container-bulk-form{padding:1.25rem;display:grid;grid-template-columns:1fr 1fr;gap:.875rem}.nosis-direct-upload-form label,.nosis-container-bulk-form label{display:flex;flex-direction:column;gap:.375rem;font-size:.8125rem;font-weight:700;color:#344767}.nosis-direct-upload-form input,.nosis-container-bulk-form input,.nosis-container-bulk-form select{min-height:38px;border:1px solid #d1d9e6;border-radius:.55rem;padding:.5rem .75rem;background:#fff;color:#344767}.nosis-direct-upload-form .nosis-column-mapper-result,.nosis-container-bulk-form .nosis-column-mapper-result{grid-column:1/-1;margin:0}',
    '.nosis-container-bulk-button{position:fixed;right:22px;bottom:22px;z-index:2147483000;border:0;border-radius:.5rem;background:#4dc3c5;color:#fff;font-weight:700;padding:.7rem .95rem;box-shadow:0 6px 12px rgba(0,0,0,.16);cursor:pointer}.nosis-container-bulk-button:hover{background:#42aeb0}',
    '@media (prefers-color-scheme:dark){.nosis-column-mapper-panel{background:#272938;border-color:#14131f;color:#8b92a9;box-shadow:6px 6px 12px #161721,-6px -6px 12px #161721}.nosis-column-mapper-header,.nosis-column-mapper-actions,.nosis-column-mapper-summary{border-color:#161721;background:transparent}.nosis-column-mapper-header h3,.nosis-column-mapper-table th,.nosis-column-mapper-samples strong,.nosis-column-mapper-secondary,.nosis-direct-upload-form label,.nosis-container-bulk-form label{color:#8b92a9}.nosis-column-mapper-header p,.nosis-column-mapper-summary,.nosis-column-mapper-muted,.nosis-column-mapper-samples{color:#8b92a9}.nosis-column-mapper-summary span,.nosis-column-mapper-table th,.nosis-column-mapper-sample-list span{background:#161721;border-color:#14131f;color:#8b92a9}.nosis-column-mapper-table th,.nosis-column-mapper-table td{border-color:#161721}.nosis-column-mapper-table select,.nosis-column-mapper-table input,.nosis-direct-upload-form input,.nosis-container-bulk-form input,.nosis-container-bulk-form select{background:#272938;color:#8b92a9;border-color:#161721;box-shadow:inset 2px 2px 5px rgba(20,19,31,.6),inset -3px -3px 7px rgba(20,19,31,.35)}.nosis-column-mapper-secondary,.nosis-column-mapper-icon{background:#272938;border-color:#161721;color:#8b92a9;box-shadow:inset 2px 2px 5px rgba(20,19,31,.6),inset -3px -3px 7px rgba(20,19,31,.35)}}',
    '@media (max-width:720px){.nosis-direct-upload-form,.nosis-container-bulk-form{grid-template-columns:1fr}.nosis-column-mapper-actions{flex-wrap:wrap}.nosis-column-mapper-actions button{flex:1 1 auto}.nosis-column-mapper-table th:nth-child(1),.nosis-column-mapper-table th:nth-child(2),.nosis-column-mapper-table th:nth-child(3){width:auto}}'
  ].join('');
  document.head.appendChild(style);

  setInterval(ensureContainerBulkButton, 1500);
  setTimeout(ensureContainerBulkButton, 800);

  var xhrOpen = XMLHttpRequest.prototype.open;
  var xhrSend = XMLHttpRequest.prototype.send;
  var xhrSetRequestHeader = XMLHttpRequest.prototype.setRequestHeader;

  XMLHttpRequest.prototype.open = function (method, url) {
    this.__nosisMapperMeta = { method: method, url: url, headers: {} };
    return xhrOpen.apply(this, arguments);
  };

  XMLHttpRequest.prototype.setRequestHeader = function (name, value) {
    if (this.__nosisMapperMeta) this.__nosisMapperMeta.headers[name] = value;
    return xhrSetRequestHeader.apply(this, arguments);
  };

  XMLHttpRequest.prototype.send = function (body) {
    var xhr = this;
    var meta = xhr.__nosisMapperMeta;
    var requestBody = body;

    if (meta && typeof requestBody === 'string') {
      try {
        var originalPayload = JSON.parse(requestBody);
        var applied = applyWizardMappings(originalPayload, meta.url);
        if (applied.changed) requestBody = JSON.stringify(applied.payload);
      } catch (_) {}
    }

    var importType = mapperImportType(meta, requestBody);
    if (!importType) return xhrSend.call(xhr, requestBody);

    try {
      var payload = JSON.parse(requestBody);
      var mapperPromise = importType === 'manufacturer_onboarding'
        ? mapManufacturerOnboardingPayload(payload, meta.headers)
        : openMapper(payload, meta.headers, importType);
      mapperPromise.then(function (mappedPayload) {
        xhrSend.call(xhr, JSON.stringify(mappedPayload));
      }).catch(function (error) {
        console.warn('[NosisColumnMapper] upload cancelled or mapper failed:', error && error.message ? error.message : error);
        if (importType === 'manufacturer_onboarding') {
          xhrSend.call(xhr, requestBody);
          return;
        }
        try { xhr.abort(); } catch (_) {}
      });
      return;
    } catch (error) {
      return xhrSend.apply(xhr, arguments);
    }
  };
})();
