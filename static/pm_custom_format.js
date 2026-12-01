// ═══════════════════════════════════════════════════════════════
// PLATE MAPPER — Custom Sample ID formats
// Shared by plate_mapper.html (Standard Mode, Modular plate defaults,
// Modular groups) and plate_mapper_settings.html (presets).
//
// A custom config looks like:
//   { enabled: bool,
//     separator: '-',                       // splits a typed entry into chunks
//     formats: [ { chunks: [ { prefix, suffix, idLength, padChar }, ... ] }, ... ] }
//
// A typed entry such as "1-1-0" is split on the separator. Its chunk count
// picks the format (the first format with that many chunks), and each chunk is
// padded, then wrapped in its own prefix/suffix, then joined in order.
// An entry whose chunk count matches no format (or which has an empty chunk)
// is returned as typed and flagged as an error.
// ═══════════════════════════════════════════════════════════════

function pmCfBlankChunk() {
    return { prefix: '', suffix: '', idLength: 0, padChar: '' };
}

function pmCfDefault() {
    return { enabled: false, separator: '-', formats: [ { chunks: [ pmCfBlankChunk(), pmCfBlankChunk() ] } ] };
}

// Returns a fresh, well-formed copy of any (possibly missing or legacy) config,
// so callers can safely mutate the result without touching the source.
function pmCfNormalize(cfg) {
    if (!cfg || typeof cfg !== 'object') return pmCfDefault();
    function str(v) { return typeof v === 'string' ? v : ''; }
    var out = {
        enabled: !!cfg.enabled,
        separator: typeof cfg.separator === 'string' ? cfg.separator : '-',
        formats: []
    };
    (Array.isArray(cfg.formats) ? cfg.formats : []).forEach(function(f) {
        var chunks = (f && Array.isArray(f.chunks) ? f.chunks : []).map(function(c) {
            c = c || {};
            return {
                prefix:   str(c.prefix),
                suffix:   str(c.suffix),
                idLength: Math.max(0, parseInt(c.idLength) || 0),
                padChar:  str(c.padChar).slice(0, 1)
            };
        });
        if (chunks.length) out.formats.push({ chunks: chunks });
    });
    if (!out.formats.length) out.formats = pmCfDefault().formats;
    return out;
}

// A blank separator box means the default hyphen.
function pmCfSeparator(cfg) {
    return (cfg && cfg.separator) ? cfg.separator : '-';
}

// First format with exactly `n` chunks, or null. Later formats with the same
// chunk count are never used (the editor warns about them).
function pmCfFormatFor(cfg, n) {
    for (var i = 0; i < cfg.formats.length; i++) {
        if (cfg.formats[i].chunks.length === n) return cfg.formats[i];
    }
    return null;
}

function pmCfApplyFormat(fmt, parts) {
    var out = '';
    parts.forEach(function(p, i) {
        var c = fmt.chunks[i];
        if (c.idLength > 0) p = p.padStart(c.idLength, c.padChar || '0');
        out += c.prefix + p + c.suffix;
    });
    return out;
}

// Formats one typed entry. Returns null for a blank entry, otherwise
// { value: string, error: bool }. A leading "!" keeps the rest literally,
// the same escape Standard formatting uses.
function pmCfFormat(entry, cfg) {
    entry = (entry || '').trim();
    if (!entry) return null;
    if (entry.charAt(0) === '!') return { value: entry.substring(1), error: false };
    var parts = entry.split(pmCfSeparator(cfg)).map(function(s) { return s.trim(); });
    var fmt = pmCfFormatFor(cfg, parts.length);
    if (!fmt || parts.some(function(p) { return !p; })) return { value: entry, error: true };
    return { value: pmCfApplyFormat(fmt, parts), error: false };
}

function pmCfWarnings(cfg) {
    var msgs = [];
    if (/[,;]/.test(pmCfSeparator(cfg))) {
        msgs.push('Commas and semicolons already separate one sample ID from the next, so they can’t be used as the chunk separator.');
    }
    var seen = {};
    cfg.formats.forEach(function(f, i) {
        var n = f.chunks.length;
        if (seen[n] !== undefined) {
            msgs.push('Format ' + (i + 1) + ' has the same number of chunks (' + n + ') as Format ' + (seen[n] + 1) +
                      ', so it will never be used. Add or remove a chunk to make it distinct.');
        } else {
            seen[n] = i;
        }
    });
    return msgs;
}

// Short description for summaries, e.g. "custom: 2 formats (2 and 3 chunks)".
function pmCfSummary(cfg) {
    var counts = cfg.formats.map(function(f) { return f.chunks.length; });
    var list = counts.length > 1
        ? counts.slice(0, -1).join(', ') + ' and ' + counts[counts.length - 1]
        : String(counts[0]);
    return 'custom: ' + counts.length + ' format' + (counts.length !== 1 ? 's' : '') + ' (' + list + ' chunks)';
}

function pmCfEsc(s) {
    return String(s === null || s === undefined ? '' : s)
        .replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

// "e.g. 1-1 → MOV-01-J1", or a note when the format is shadowed by an earlier one.
function pmCfExampleText(cfg, fi) {
    var fmt = cfg.formats[fi];
    if (pmCfFormatFor(cfg, fmt.chunks.length) !== fmt) return 'Not used — an earlier format has the same number of chunks';
    var parts = fmt.chunks.map(function() { return '1'; });
    return 'e.g. ' + parts.join(pmCfSeparator(cfg)) + ' → ' + pmCfApplyFormat(fmt, parts);
}

var pmCfStylesInjected = false;
function pmCfInjectStyles() {
    if (pmCfStylesInjected) return;
    pmCfStylesInjected = true;
    var css =
        '.pm-cf-format{border:1px solid var(--border,rgba(127,127,127,0.2));border-radius:6px;padding:0.6rem 0.75rem;margin-bottom:0.6rem;background:var(--bg-raised,rgba(127,127,127,0.04));}' +
        '.pm-cf-format__head{display:flex;align-items:center;flex-wrap:wrap;gap:0.5rem;margin-bottom:0.45rem;}' +
        '.pm-cf-format__title{font-weight:600;font-size:0.85rem;}' +
        '.pm-cf-example{font-family:monospace;font-size:0.78rem;color:var(--text-dim,#888);}' +
        '.pm-cf-grid{display:grid;grid-template-columns:4.2rem minmax(0,1fr) minmax(0,1fr) 5rem 4.2rem 2rem;gap:0.35rem 0.5rem;align-items:center;}' +
        '.pm-cf-grid__head{font-size:0.74rem;color:var(--text-dim,#888);}' +
        '.pm-cf-grid__chunk{font-size:0.8rem;color:var(--text-dim,#888);white-space:nowrap;}' +
        '.pm-cf-remove{padding:0 0.35rem;line-height:1.4;}' +
        '.pm-cf-warnings{font-size:0.8rem;color:var(--danger,#c0392b);margin-top:0.25rem;}' +
        '.pm-cf-warnings div{margin-bottom:0.2rem;}' +
        '@media (max-width:575px){.pm-cf-grid{grid-template-columns:3.6rem minmax(0,1fr) minmax(0,1fr) 3.6rem 3.2rem 1.8rem;gap:0.3rem;}}';
    var el = document.createElement('style');
    el.textContent = css;
    document.head.appendChild(el);
}

// Mounts the format editor into `container`, editing `cfg` in place.
// `onChange(cfg)` fires after every edit. Typing only refreshes the example
// and warning text, never rebuilds the inputs, so focus is never lost.
// Returns { setConfig(cfg) } for swapping in another config (e.g. on plate change).
function pmCfMountEditor(container, cfg, onChange) {
    pmCfInjectStyles();
    var state = { cfg: cfg };

    function chunkRow(fi, ci, c, canRemove) {
        function input(key, type, val, extra) {
            return '<input type="' + type + '" class="form-control form-control-sm" data-cf-key="' + key + '" data-cf-f="' + fi + '" data-cf-c="' + ci + '" value="' + pmCfEsc(val) + '"' + (extra || '') + '>';
        }
        return '<span class="pm-cf-grid__chunk">Chunk ' + (ci + 1) + '</span>' +
            input('prefix', 'text', c.prefix, ' placeholder="Optional"') +
            input('suffix', 'text', c.suffix, ' placeholder="Optional"') +
            input('idLength', 'number', c.idLength || '', ' min="1" placeholder="—"') +
            input('padChar', 'text', c.padChar, ' maxlength="1" placeholder="0"') +
            '<button type="button" class="btn btn-sm btn-outline-secondary pm-cf-remove" title="Remove chunk" data-cf-action="remove-chunk" data-cf-f="' + fi + '" data-cf-c="' + ci + '"' + (canRemove ? '' : ' disabled') + '>×</button>';
    }

    function render() {
        var c = state.cfg;
        var html =
            '<div class="row g-3 mb-2 align-items-end">' +
              '<div class="col-6 col-md-3">' +
                '<label class="form-label" style="font-size:0.85rem;">Chunk Separator</label>' +
                '<input type="text" class="form-control form-control-sm" data-cf-key="separator" value="' + pmCfEsc(c.separator) + '" placeholder="-">' +
              '</div>' +
              '<div class="col-12 col-md-9" style="font-size:0.78rem; color:var(--text-dim,#888);">' +
                'Each sample ID you type is split into chunks on this character. It uses the format with the same number of chunks.' +
              '</div>' +
            '</div>';
        c.formats.forEach(function(f, fi) {
            html += '<div class="pm-cf-format">' +
                '<div class="pm-cf-format__head">' +
                  '<span class="pm-cf-format__title">Format ' + (fi + 1) + '</span>' +
                  '<span class="pm-cf-example" data-cf-example="' + fi + '"></span>' +
                  '<button type="button" class="btn btn-sm btn-outline-danger ms-auto" style="font-size:0.75rem; padding:0.1rem 0.5rem;" data-cf-action="remove-format" data-cf-f="' + fi + '"' + (c.formats.length > 1 ? '' : ' disabled') + '>Remove Format</button>' +
                '</div>' +
                '<div class="pm-cf-grid">' +
                  '<span></span><span class="pm-cf-grid__head">Prefix</span><span class="pm-cf-grid__head">Suffix</span>' +
                  '<span class="pm-cf-grid__head">ID Length</span><span class="pm-cf-grid__head">Pad</span><span></span>';
            f.chunks.forEach(function(ch, ci) { html += chunkRow(fi, ci, ch, f.chunks.length > 1); });
            html += '</div>' +
                '<button type="button" class="btn btn-sm btn-outline-secondary mt-2" style="font-size:0.75rem; padding:0.1rem 0.5rem;" data-cf-action="add-chunk" data-cf-f="' + fi + '">+ Add Chunk</button>' +
                '</div>';
        });
        html += '<button type="button" class="btn btn-sm btn-outline-primary" data-cf-action="add-format">+ Add Format</button>' +
                '<div class="pm-cf-warnings" data-cf-warnings></div>';
        container.innerHTML = html;
        refreshInfo();
    }

    function refreshInfo() {
        container.querySelectorAll('[data-cf-example]').forEach(function(el) {
            el.textContent = pmCfExampleText(state.cfg, parseInt(el.dataset.cfExample));
        });
        var warnEl = container.querySelector('[data-cf-warnings]');
        if (warnEl) {
            warnEl.innerHTML = pmCfWarnings(state.cfg).map(function(m) { return '<div>⚠ ' + pmCfEsc(m) + '</div>'; }).join('');
        }
    }

    function changed() { if (onChange) onChange(state.cfg); }

    container.addEventListener('input', function(e) {
        var el = e.target;
        var key = el.dataset ? el.dataset.cfKey : null;
        if (!key) return;
        if (key === 'separator') {
            state.cfg.separator = el.value;
        } else {
            var fmt = state.cfg.formats[parseInt(el.dataset.cfF)];
            var chunk = fmt && fmt.chunks[parseInt(el.dataset.cfC)];
            if (!chunk) return;
            if (key === 'idLength')     chunk.idLength = Math.max(0, parseInt(el.value) || 0);
            else if (key === 'padChar') chunk.padChar = el.value.slice(0, 1);
            else                        chunk[key] = el.value;
        }
        refreshInfo();
        changed();
    });

    container.addEventListener('click', function(e) {
        var btn = e.target.closest('[data-cf-action]');
        if (!btn || !container.contains(btn) || btn.disabled) return;
        var formats = state.cfg.formats;
        var fi = parseInt(btn.dataset.cfF);
        var ci = parseInt(btn.dataset.cfC);
        switch (btn.dataset.cfAction) {
            case 'add-format':
                // One more chunk than the largest existing format, so the new
                // format never clashes with an existing chunk count.
                var maxN = formats.reduce(function(m, f) { return Math.max(m, f.chunks.length); }, 0);
                var chunks = [];
                for (var i = 0; i < maxN + 1; i++) chunks.push(pmCfBlankChunk());
                formats.push({ chunks: chunks });
                break;
            case 'remove-format':
                if (formats.length > 1) formats.splice(fi, 1);
                break;
            case 'add-chunk':
                if (formats[fi]) formats[fi].chunks.push(pmCfBlankChunk());
                break;
            case 'remove-chunk':
                if (formats[fi] && formats[fi].chunks.length > 1) formats[fi].chunks.splice(ci, 1);
                break;
            default:
                return;
        }
        render();
        changed();
    });

    render();
    return {
        setConfig: function(newCfg) { state.cfg = newCfg; render(); }
    };
}
