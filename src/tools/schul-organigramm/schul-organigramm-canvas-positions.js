/**
 * Absolute Root-Area-Positionen aus gemessenen Landkarten-Boxen zurückschreiben.
 * @param {unknown} layout
 * @param {object[]} boxes
 * @param {object} helpers
 */
export function applyLandkarteRootPositionsFromBoxes(layout, boxes, helpers) {
    return applyLandkartePositionsFromBoxes(layout, boxes, { rootsOnly: true }, helpers);
}

/**
 * Landkarten-Box-Positionen ins Layout schreiben.
 * @param {unknown} layout
 * @param {object[]} boxes
 * @param {{ rootsOnly?: boolean }} [opts]
 * @param {object} helpers
 */
export function applyLandkartePositionsFromBoxes(layout, boxes, opts, helpers) {
    const rootsOnly = !(opts && opts.rootsOnly === false);
    const base = helpers.normalize(layout);
    const list = Array.isArray(boxes) ? boxes : [];
    let changed = false;
    list.forEach(function (b) {
        if (!b || b.kind !== 'area' || !b.node || !b.node.id) return;
        if (b.parentAreaId != null && b.parentAreaId !== '') {
            if (rootsOnly) return;
            if (
                helpers.normStr(b.node.refKind).toLowerCase() === 'jahrgang' ||
                /^sec_jahrgang_/i.test(helpers.normStr(b.node.id))
            ) {
                return;
            }
        }
        const node = base.nodes.find(function (n) {
            return n.id === b.node.id && helpers.isArea(n);
        });
        if (!node) return;
        const nx = Math.round(Number(b.x) || 0);
        const ny = Math.round(Number(b.y) || 0);
        if (b.parentAreaId == null || b.parentAreaId === '') {
            if (node.x !== nx || node.y !== ny) {
                node.x = nx;
                node.y = ny;
                changed = true;
            }
            if (node.w != null || node.h != null) {
                const bw = helpers.parseCoord(b.w);
                const bh = helpers.parseCoord(b.h);
                if (bw != null && bh != null) {
                    const clamped = helpers.clampSize(bw, bh);
                    if (clamped.w != null && node.w !== clamped.w) {
                        node.w = clamped.w;
                        changed = true;
                    }
                    if (clamped.h != null && node.h !== clamped.h) {
                        node.h = clamped.h;
                        changed = true;
                    }
                }
            }
        }
    });
    return changed ? helpers.normalize(base) : base;
}

/**
 * Live-Karten-Layout mit aufgelöstem Settings-Layout mergen.
 * @param {unknown} resolvedLayout
 * @param {unknown} liveLayout
 * @param {object} helpers
 */
export function mergeSchulOrganigrammLivePositions(resolvedLayout, liveLayout, helpers) {
    const base = helpers.normalize(resolvedLayout);
    const live = helpers.normalize(liveLayout);
    if (!live.nodes.length) return base;
    const liveById = new Map(
        live.nodes.map(function (n) {
            return [n.id, n];
        })
    );
    base.nodes = base.nodes.map(function (n) {
        const prev = liveById.get(n.id);
        if (!prev) return n;
        const out = Object.assign({}, n);
        if (helpers.isArea(n) && (n.parentId == null || n.parentId === '')) {
            const px = helpers.parseCoord(prev.x);
            const py = helpers.parseCoord(prev.y);
            if (px != null) out.x = px;
            if (py != null) out.y = py;
            const pw = helpers.parseCoord(prev.w);
            const ph = helpers.parseCoord(prev.h);
            if (pw != null && ph != null) {
                const clamped = helpers.clampSize(pw, ph);
                if (clamped.w != null) out.w = clamped.w;
                if (clamped.h != null) out.h = clamped.h;
            } else {
                if (pw != null) {
                    out.w = helpers.clampSize(pw, helpers.areaMinH).w;
                }
                if (ph != null) {
                    out.h = helpers.clampSize(helpers.areaMinW, ph).h;
                }
            }
        }
        if (typeof prev.order === 'number') out.order = prev.order;
        if (prev.parentId !== undefined && helpers.isArea(n)) {
            out.parentId =
                prev.parentId == null || prev.parentId === '' ? null : String(prev.parentId);
        }
        if (helpers.isArea(n)) {
            if (prev.collapsed === true) out.collapsed = true;
            else if ('collapsed' in prev) delete out.collapsed;
        }
        return out;
    });
    if (live.view) base.view = live.view;
    if (Array.isArray(live.removedAreaIds) && live.removedAreaIds.length) {
        base.removedAreaIds = helpers.removedAreaIds({
            removedAreaIds: [].concat(base.removedAreaIds || [], live.removedAreaIds)
        });
    }
    return helpers.normalize(base);
}
