// Deterministic 2D rectangle packing (Skyline Bottom-Left), ported unchanged from the website
// so the CLI and sheetbuilder.net produce the same layouts.
// Items: { width, height, name, isRequired?, ... } in mm. Rotation is used only when it avoids a new page.

const EPS = 1e-6;

export function packImages(images, pageWidth, pageHeight, margin, allowRotation = true) {
    const sorted = [...images].sort((a, b) => {
        const aRequired = Boolean(a.isRequired);
        const bRequired = Boolean(b.isRequired);
        if (aRequired !== bRequired) return aRequired ? -1 : 1;
        const aArea = a.width * a.height;
        const bArea = b.width * b.height;
        if (bArea !== aArea) return bArea - aArea;
        const aMax = Math.max(a.width, a.height);
        const bMax = Math.max(b.width, b.height);
        if (bMax !== aMax) return bMax - aMax;
        return String(a.name).localeCompare(String(b.name));
    });

    const createPage = () => ({ images: [], _skyline: [{ x: 0, y: 0, width: pageWidth }] });
    const pages = [];
    const unplaced = [];

    const tryPlaceOnPage = (page, img, rotationAllowed) => {
        const placement = skylineFindBestPosition(page._skyline, img, pageWidth, pageHeight, margin, rotationAllowed);
        if (!placement) return false;
        skylineAddLevel(page._skyline, placement.x, placement.y, placement.reserveWidth, placement.reserveHeight);
        page.images.push({
            ...img,
            x: placement.x,
            y: placement.y,
            width: placement.placedWidth,
            height: placement.placedHeight,
            rotated: placement.rotated
        });
        return true;
    };
    const tryPlaceOnExistingPages = (img, rotationAllowed) => pages.some(page => tryPlaceOnPage(page, img, rotationAllowed));
    const placeOnNewPage = (img, rotationAllowed) => {
        const page = createPage();
        if (!tryPlaceOnPage(page, img, rotationAllowed)) return false;
        pages.push(page);
        return true;
    };

    for (const img of sorted) {
        if (tryPlaceOnExistingPages(img, false)) continue;               // 1) unrotated on existing pages
        if (allowRotation && tryPlaceOnExistingPages(img, true)) continue; // 2) rotated, only to avoid a new page
        if (placeOnNewPage(img, false)) continue;                         // 3) new page, unrotated
        if (allowRotation && placeOnNewPage(img, true)) continue;         // 4) new page, rotated
        unplaced.push(img);
    }

    for (const page of pages) delete page._skyline;
    pages.unplaced = unplaced;
    return pages;
}

function skylineFindBestPosition(skyline, image, pageWidth, pageHeight, margin, allowRotation) {
    const orientations = [{ w: image.width, h: image.height, rotated: false }];
    if (allowRotation) orientations.push({ w: image.height, h: image.width, rotated: true });

    let best = null;
    for (const o of orientations) {
        for (let i = 0; i < skyline.length; i++) {
            const x = skyline[i].x;

            // Reserve trailing spacing on right/bottom, except against an edge.
            let reserveW = o.w + margin;
            if (x + reserveW > pageWidth + EPS && x + o.w <= pageWidth + EPS) reserveW = o.w;

            const fit = skylineFindMinY(skyline, i, reserveW, pageWidth);
            if (!fit) continue;

            let reserveH = o.h + margin;
            if (fit.y + reserveH > pageHeight + EPS && fit.y + o.h <= pageHeight + EPS) reserveH = o.h;
            if (fit.y + reserveH > pageHeight + EPS) continue;

            const candidate = {
                x,
                y: fit.y,
                placedWidth: o.w,
                placedHeight: o.h,
                reserveWidth: reserveW,
                reserveHeight: reserveH,
                rotated: o.rotated,
                scoreY: fit.y,
                scoreX: x,
                scoreRot: o.rotated ? 1 : 0,
                scoreBottom: fit.y + reserveH
            };

            if (!best) { best = candidate; continue; }
            // Bottom-left: minimise y, then x, then rotation, then bottom edge.
            if (candidate.scoreY !== best.scoreY) { if (candidate.scoreY < best.scoreY) best = candidate; continue; }
            if (candidate.scoreX !== best.scoreX) { if (candidate.scoreX < best.scoreX) best = candidate; continue; }
            if (candidate.scoreRot !== best.scoreRot) { if (candidate.scoreRot < best.scoreRot) best = candidate; continue; }
            if (candidate.scoreBottom !== best.scoreBottom) { if (candidate.scoreBottom < best.scoreBottom) best = candidate; continue; }
        }
    }
    return best;
}

function skylineFindMinY(skyline, startIndex, width, pageWidth) {
    const startX = skyline[startIndex].x;
    if (startX + width > pageWidth + EPS) return null;
    let y = skyline[startIndex].y;
    let widthLeft = width;
    let i = startIndex;
    while (widthLeft > EPS) {
        y = Math.max(y, skyline[i].y);
        widthLeft -= skyline[i].width;
        i += 1;
        if (i >= skyline.length && widthLeft > EPS) return null;
    }
    return { x: startX, y };
}

function skylineAddLevel(skyline, x, y, width, height) {
    const newNode = { x, y: y + height, width };
    let index = 0;
    while (index < skyline.length && skyline[index].x < x - EPS) index++;
    skyline.splice(index, 0, newNode);

    // Trim nodes the new one overlaps horizontally.
    for (let i = index + 1; i < skyline.length; i++) {
        const node = skyline[i];
        const prev = skyline[i - 1];
        const prevRight = prev.x + prev.width;
        if (node.x >= prevRight - EPS) break;
        const shrink = prevRight - node.x;
        node.x += shrink;
        node.width -= shrink;
        if (node.width <= EPS) { skyline.splice(i, 1); i--; }
    }

    // Merge neighbours at the same height.
    for (let i = 0; i < skyline.length - 1; i++) {
        if (Math.abs(skyline[i].y - skyline[i + 1].y) <= EPS) {
            skyline[i].width += skyline[i + 1].width;
            skyline.splice(i + 1, 1);
            i--;
        }
    }
}

export function sizeGroupKey(img) {
    const w = Number.isFinite(img?.contentWidth) ? img.contentWidth : img?.width;
    const h = Number.isFinite(img?.contentHeight) ? img.contentHeight : img?.height;
    const r = (v) => {
        const n = Number(v);
        return Number.isFinite(n) ? String(Math.round(n * 100) / 100) : 'NaN';
    };
    return `${r(w)}x${r(h)}`;
}

// Pack, optionally keeping each image size on its own pages (groups in order of first appearance).
export function packRespectingSizeGroups(images, pageWidth, pageHeight, margin, allowRotation, separateBySize) {
    if (!separateBySize) return packImages(images, pageWidth, pageHeight, margin, allowRotation);

    const groups = new Map();
    for (const img of images) {
        const key = sizeGroupKey(img);
        if (!groups.has(key)) groups.set(key, []);
        groups.get(key).push(img);
    }
    const combined = [];
    combined.unplaced = [];
    for (const [key, group] of groups) {
        const groupPages = packImages(group, pageWidth, pageHeight, margin, allowRotation);
        for (const page of groupPages) {
            page.sizeGroupKey = key;
            combined.push(page);
        }
        combined.unplaced.push(...groupPages.unplaced);
    }
    return combined;
}
