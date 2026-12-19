// Lengths are millimetres everywhere inside the engine.
export const MM_PER_INCH = 25.4;

// Same presets as the website (sheetbuilder.net/builder.html).
export const PAPER_PRESETS = {
    a4: { width: 210, height: 297, label: 'A4' },
    a3: { width: 297, height: 420, label: 'A3' },
    a5: { width: 148, height: 210, label: 'A5' },
    letter: { width: 216, height: 279, label: 'Letter' },
    legal: { width: 216, height: 356, label: 'Legal' },
    tabloid: { width: 279, height: 432, label: 'Tabloid' },
    photo4x6: { width: 102, height: 152, label: 'Photo 4×6' },
    photo5x7: { width: 127, height: 178, label: 'Photo 5×7' },
    photo8x10: { width: 203, height: 254, label: 'Photo 8×10' }
};

const UNIT_TO_MM = {
    mm: 1,
    cm: 10,
    in: MM_PER_INCH,
    inch: MM_PER_INCH,
    inches: MM_PER_INCH,
    '"': MM_PER_INCH,
    pt: MM_PER_INCH / 72
};

export function normalizeUnit(unit) {
    const u = String(unit ?? 'mm').trim().toLowerCase();
    if (!(u in UNIT_TO_MM)) throw new Error(`Unknown unit "${unit}". Use mm, cm, in or pt.`);
    return u;
}

// "63mm", "2.5in", "2.5\"", "1cm", 63 (uses defaultUnit) -> millimetres.
export function parseLength(value, defaultUnit = 'mm') {
    if (typeof value === 'number') {
        if (!Number.isFinite(value)) throw new Error(`Invalid length: ${value}`);
        return value * UNIT_TO_MM[normalizeUnit(defaultUnit)];
    }
    const s = String(value ?? '').trim().toLowerCase();
    const m = s.match(/^(-?\d+(?:\.\d+)?|-?\.\d+)\s*(mm|cm|inches|inch|in|"|pt)?$/);
    if (!m) throw new Error(`Invalid length "${value}". Examples: 63mm, 2.5in, 10.`);
    const unit = m[2] ?? normalizeUnit(defaultUnit);
    return parseFloat(m[1]) * UNIT_TO_MM[unit];
}

// Split "63x88mm", "22in x 60in", "22xauto", "8.5 × 11 in" into two parts.
// A unit written only once at the end applies to both numbers.
function splitPair(spec) {
    const s = String(spec).trim().toLowerCase().replace(/×/g, 'x');
    const parts = s.split(/\s*x\s*/);
    if (parts.length !== 2 || !parts[0] || !parts[1]) return null;
    const unitRe = /(mm|cm|inches|inch|in|"|pt)$/;
    const trailing = parts[1].match(unitRe)?.[1];
    if (trailing && !unitRe.test(parts[0]) && parts[0] !== 'auto') parts[0] += trailing;
    return parts;
}

// "63x88mm" -> { width, height }. Either side may be "auto" (keep aspect ratio).
export function parseSize(spec, defaultUnit = 'mm') {
    const parts = splitPair(spec);
    if (!parts) throw new Error(`Invalid size "${spec}". Use WIDTHxHEIGHT, e.g. 63x88mm, or 3inxauto.`);
    const side = (p) => (p === 'auto' || p === '?') ? null : parseLength(p, defaultUnit);
    return { width: side(parts[0]), height: side(parts[1]) };
}

// Sheet spec: preset name ("a4"), "WxH" ("22x60in"), "Wxauto" or a single width ("22in" = auto height).
// Returns { width, height } in mm; height null means auto height (roll).
export function parseSheet(spec, defaultUnit = 'mm') {
    const s = String(spec ?? '').trim().toLowerCase().replace(/[\s_-]/g, '');
    if (s in PAPER_PRESETS) {
        const p = PAPER_PRESETS[s];
        return { width: p.width, height: p.height, preset: s };
    }
    const parts = splitPair(spec);
    if (parts) {
        const width = parseLength(parts[0], defaultUnit);
        const height = (parts[1] === 'auto' || parts[1] === 'roll' || parts[1] === '∞') ? null : parseLength(parts[1], defaultUnit);
        return { width, height };
    }
    return { width: parseLength(spec, defaultUnit), height: null };
}

export function mmTo(mm, unit) {
    return mm / UNIT_TO_MM[normalizeUnit(unit)];
}

export function round(n, digits = 2) {
    const f = 10 ** digits;
    return Math.round(n * f) / f;
}
