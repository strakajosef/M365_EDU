/**
 * ============================================================================
 * HRA KOLO ŠTĚSTÍ (kolo_stesti.js) – HOLOGRAFICKÉ 3D SKLENĚNÉ KOLO
 * ============================================================================
 * Kolo tvoří 16 (příp. 12) širokých průsvitných neonově-skleněných panelů
 * v tmavém chromovém rámu s obvody, LED diodami, krystalovým ukazatelem
 * a holografickým reaktorem uprostřed.
 * Při každé čtvrtotáčce (90°) během točení vylétne z kola obrysová ikonka M365.
 */
(function () {
    const MAX_HOLD_MS = 2000;
    const MODERATOR_DELAY_MS = 1000;
    const CX = 220;
    const CY = 220;

    // Futuristická neonově-skleněná paleta (inspirována ukázkou)
    const NEON_PALETTE = {
        copilot:  { main: "#38BDF8", deep: "#0284C7", glow: "#7DD3FC" },
        onedrive: { main: "#22D3EE", deep: "#0891B2", glow: "#67E8F9" },
        teams:    { main: "#818CF8", deep: "#4F46E5", glow: "#C7D2FE" },
        outlook:  { main: "#3B82F6", deep: "#1D4ED8", glow: "#93C5FD" },
        onenote:  { main: "#C084FC", deep: "#7E22CE", glow: "#E9D5FF" },
        forms:    { main: "#34D399", deep: "#059669", glow: "#A7F3D0" },
        todo:     { main: "#60A5FA", deep: "#2563EB", glow: "#BFDBFE" },
        planner:  { main: "#F472B6", deep: "#BE185D", glow: "#FBCFE8" }
    };

    // Čisté obrysové (wireframe) vektorové ikonky bez rámečku (24x24 viewBox)
    const WIREFRAME_ICONS = {
        outlook: `<rect x="3" y="5" width="18" height="14" rx="2.5"/><path d="M3.5 6.5 L12 13 L20.5 6.5"/>`,
        forms: `<path d="M6 3 h9 l4 4 v14 H6 z"/><path d="M14 3 v4 h4"/><path d="M10.2 11.4 a2.1 2.1 0 1 1 2.9 1.9 c-.8 .4 -1.1 .9 -1.1 1.7"/><circle cx="12" cy="17.8" r=".7" fill="currentColor" stroke="none"/>`,
        onedrive: `<path d="M7 17.5 h10.5 a4 4 0 0 0 .5 -7.95 A5.5 5.5 0 0 0 7.4 8.2 a3.8 3.8 0 0 0 -.4 9.3 z"/>`,
        teams: `<circle cx="9.5" cy="8.5" r="3"/><path d="M4 19 c0 -3.2 2.4 -5 5.5 -5 s5.5 1.8 5.5 5"/><circle cx="17" cy="9.5" r="2.2"/><path d="M15.8 14.3 c2.5 .4 4.2 1.9 4.2 4.7"/>`,
        copilot: `<path d="M12 3 L14.2 9.8 L21 12 L14.2 14.2 L12 21 L9.8 14.2 L3 12 L9.8 9.8 Z"/><path d="M18.5 3 L19.4 5.6 L22 6.5 L19.4 7.4 L18.5 10 L17.6 7.4 L15 6.5 L17.6 5.6 Z"/>`,
        onenote: `<rect x="5" y="3.5" width="12.5" height="17" rx="2"/><path d="M17.5 7 h2 v3 h-2 M17.5 11.5 h2 v3 h-2 M17.5 16 h2 v2.5 h-2"/><path d="M9 15.5 V8.5 L13.5 15.5 V8.5"/>`,
        todo: `<circle cx="12" cy="12" r="8.5"/><path d="M8.3 12.2 L10.9 14.8 L15.8 9.2"/>`,
        planner: `<rect x="4" y="4" width="4.2" height="16" rx="1"/><rect x="9.9" y="4" width="4.2" height="11.5" rx="1"/><rect x="15.8" y="4" width="4.2" height="7.5" rx="1"/>`
    };

    const PARTICLE_COLORS = ["#67E8F9", "#C084FC", "#F472B6", "#7DD3FC", "#6EE7B7", "#FDE047"];

    const core = () => window.EduaCore;
    const state = {
        rotation: 0,
        spinning: false,
        holding: false,
        holdStart: 0,
        power: 0,
        rafId: null,
        particleRafId: null,
        segments: [],
        spinTimer: null,
        launchTimer: null
    };
    let els = {};

    const game = {
        id: "kolo-stesti",
        card: {
            title: "Kolo štěstí",
            tag: "Náhodný výběr oblasti",
            tagClass: "tag-active",
            description: "Roztoč kolo štěstí. Oblast, na které se zastaví, ti vybere náhodný úkol dle tvé úrovně. Sílu roztočení nastavíš tím, jak dlouho držíš tlačítko Roztoč.",
            buttonText: "Roztoč kolo štěstí",
            imageText: "IKONA HRY: KOLO ŠTĚSTÍ<br><small>(Náhodný úkol z kola)</small>",
            imageStyle: "background: linear-gradient(135deg, #f59e0b, #ef4444);",
            imageUrl: "card_kolo_stesti.jpg"
        },
        cssFile: "kolo_stesti.css?v=8",
        mountScreen,
        start,
        canContinue: () => getSegments().length > 0,
        onMissionFinished,
        cancel
    };

    GameRegistry.register(game);

    function mountScreen(parent, anchor) {
        const section = document.createElement("section");
        section.id = `screen-${game.id}`;
        section.className = "screen hidden kolo-screen";
        section.innerHTML = `
            <div class="jeopardy-header-info">
                <span class="game-counter-wrap">Odehráno úkolů: <strong data-game-counter>0 / 5</strong><span class="game-progress-dots" data-game-progress></span></span>
                <span data-level-badge class="difficulty-legend"></span>
            </div>
            <div class="kolo-banner">Kolo štěstí</div>
            <div class="kolo-wheel-stage">
                <div class="kolo-hud-arcs" aria-hidden="true">${buildHudArcsSvg()}</div>
                <div class="kolo-wheel-box">
                    <div class="kolo-pointer" aria-hidden="true">${buildPointerSvg()}</div>
                    <div class="kolo-wheel"></div>
                    <div class="kolo-hub" aria-hidden="true">${buildHubSvg()}</div>
                </div>
                <div class="kolo-particles" aria-hidden="true"></div>
            </div>
            <div class="kolo-power">
                <div class="kolo-power-track"><div class="kolo-power-fill"></div></div>
                <span class="kolo-power-text">Síla: 0 %</span>
            </div>
            <button class="btn btn-primary kolo-spin-btn">Roztoč</button>
            <p class="kolo-hint">Drž tlačítko – čím déle, tím silnější roztočení.</p>
        `;
        parent.insertBefore(section, anchor);

        els = {
            wheel: section.querySelector(".kolo-wheel"),
            particles: section.querySelector(".kolo-particles"),
            spinBtn: section.querySelector(".kolo-spin-btn"),
            powerFill: section.querySelector(".kolo-power-fill"),
            powerText: section.querySelector(".kolo-power-text")
        };

        els.spinBtn.addEventListener("pointerdown", onHoldStart);
        els.spinBtn.addEventListener("pointerup", onHoldEnd);
        els.spinBtn.addEventListener("pointercancel", onHoldEnd);
        els.spinBtn.addEventListener("keydown", e => {
            if ((e.code === "Space" || e.code === "Enter") && !e.repeat) {
                e.preventDefault();
                onHoldStart();
            }
        });
        els.spinBtn.addEventListener("keyup", e => {
            if (e.code === "Space" || e.code === "Enter") onHoldEnd();
        });
    }

    function start() {
        cancel();
        core().beginGame(game);
        renderWheel();
        updatePowerUI(0);
        core().showScreen(game.id);
        core().setModeratorText("Vítej u Kola štěstí! Roztoč kolo a nech štěstí rozhodnout, jaký úkol tě čeká.");
        core().setModeratorAvatar("norm");
    }

    function cancel() {
        clearTimeout(state.spinTimer);
        clearTimeout(state.launchTimer);
        cancelAnimationFrame(state.rafId);
        cancelAnimationFrame(state.particleRafId);
        state.spinTimer = null;
        state.launchTimer = null;
        state.rafId = null;
        state.particleRafId = null;
        state.holding = false;
        state.spinning = false;
        if (els.particles) els.particles.innerHTML = "";
    }

    function shuffle(arr) {
        for (let i = arr.length - 1; i > 0; i--) {
            const j = Math.floor(Math.random() * (i + 1));
            [arr[i], arr[j]] = [arr[j], arr[i]];
        }
        return arr;
    }

    // Vždy široké dramatické panely (16, příp. 12 při méně kategoriích) jako na ukázce
    function getSegments() {
        const available = GAME_DATA.categories.filter(c => core().getEligibleMissions(c.id).length > 0);
        if (available.length === 0) return [];

        const panelCount = available.length < 4 ? 12 : 16;
        const result = [];
        for (let i = 0; i < panelCount; i++) {
            result.push({ category: available[i % available.length] });
        }
        return result;
    }

    function polarToCartesian(cx, cy, r, deg) {
        const rad = (deg * Math.PI) / 180;
        return {
            x: cx + r * Math.cos(rad),
            y: cy + r * Math.sin(rad)
        };
    }

    function wedgePath(cx, cy, rIn, rOut, startDeg, endDeg) {
        const p1 = polarToCartesian(cx, cy, rOut, startDeg);
        const p2 = polarToCartesian(cx, cy, rOut, endDeg);
        const p3 = polarToCartesian(cx, cy, rIn, endDeg);
        const p4 = polarToCartesian(cx, cy, rIn, startDeg);
        const largeArc = endDeg - startDeg > 180 ? 1 : 0;
        return [
            `M ${p1.x.toFixed(2)} ${p1.y.toFixed(2)}`,
            `A ${rOut} ${rOut} 0 ${largeArc} 1 ${p2.x.toFixed(2)} ${p2.y.toFixed(2)}`,
            `L ${p3.x.toFixed(2)} ${p3.y.toFixed(2)}`,
            `A ${rIn} ${rIn} 0 ${largeArc} 0 ${p4.x.toFixed(2)} ${p4.y.toFixed(2)}`,
            "Z"
        ].join(" ");
    }

    function renderWheel() {
        state.segments = shuffle(getSegments());
        const n = state.segments.length;
        if (n === 0) {
            els.wheel.innerHTML = "";
            els.spinBtn.disabled = true;
            return;
        }

        const span = 360 / n;
        const pad = Math.min(2.1, span * 0.085);

        const defs = [
            `<linearGradient id="koloChrome" x1="0%" y1="0%" x2="100%" y2="100%">
                <stop offset="0%" stop-color="#94A3B8"/>
                <stop offset="22%" stop-color="#1E293B"/>
                <stop offset="50%" stop-color="#475569"/>
                <stop offset="78%" stop-color="#0F172A"/>
                <stop offset="100%" stop-color="#64748B"/>
            </linearGradient>`,
            `<linearGradient id="koloBezel" x1="0%" y1="0%" x2="0%" y2="100%">
                <stop offset="0%" stop-color="#334155"/>
                <stop offset="50%" stop-color="#0B1120"/>
                <stop offset="100%" stop-color="#1E293B"/>
            </linearGradient>`,
            `<filter id="koloGlow" x="-40%" y="-40%" width="180%" height="180%">
                <feGaussianBlur stdDeviation="2.6" result="blur"/>
                <feMerge><feMergeNode in="blur"/><feMergeNode in="SourceGraphic"/></feMerge>
            </filter>`,
            `<filter id="koloLedGlow" x="-120%" y="-120%" width="340%" height="340%">
                <feGaussianBlur stdDeviation="3.2" result="blur"/>
                <feMerge><feMergeNode in="blur"/><feMergeNode in="SourceGraphic"/></feMerge>
            </filter>`
        ];

        const wedges = state.segments.map((seg, i) => {
            const cat = seg.category;
            const pal = NEON_PALETTE[cat.id] || { main: cat.color || "#38BDF8", deep: "#0E7490", glow: "#BAE6FD" };
            const gradId = `koloPanel_${i}`;
            const sheenId = `koloPanelSheen_${i}`;
            defs.push(
                `<radialGradient id="${gradId}" cx="${CX}" cy="${CY}" r="186" gradientUnits="userSpaceOnUse">
                    <stop offset="40%" stop-color="${pal.glow}" stop-opacity="0.68"/>
                    <stop offset="60%" stop-color="${pal.main}" stop-opacity="0.22"/>
                    <stop offset="86%" stop-color="${pal.deep}" stop-opacity="0.28"/>
                    <stop offset="100%" stop-color="${pal.glow}" stop-opacity="0.54"/>
                </radialGradient>`,
                `<linearGradient id="${sheenId}" x1="0%" y1="0%" x2="100%" y2="100%">
                    <stop offset="0%" stop-color="#FFFFFF" stop-opacity="0.42"/>
                    <stop offset="38%" stop-color="#FFFFFF" stop-opacity="0.06"/>
                    <stop offset="100%" stop-color="${pal.glow}" stop-opacity="0.16"/>
                </linearGradient>`
            );

            const startDeg = i * span + pad - 90;
            const endDeg = (i + 1) * span - pad - 90;
            const midDeg = (i + 0.5) * span;
            const dOuter = wedgePath(CX, CY, 74, 185, startDeg, endDeg);
            const dInner = wedgePath(CX, CY, 80, 179, startDeg + 0.65, endDeg - 0.65);
            const dSpecArc = (() => {
                const a1 = polarToCartesian(CX, CY, 175, startDeg + 1.8);
                const a2 = polarToCartesian(CX, CY, 175, endDeg - 1.8);
                return `M ${a1.x.toFixed(2)} ${a1.y.toFixed(2)} A 175 175 0 0 1 ${a2.x.toFixed(2)} ${a2.y.toFixed(2)}`;
            })();
            const iconPath = WIREFRAME_ICONS[cat.id] || WIREFRAME_ICONS.copilot;

            return `
                <g class="kolo-panel">
                    <path d="${dOuter}" fill="url(#${gradId})" stroke="${pal.glow}" stroke-width="2" stroke-opacity="0.96"/>
                    <path d="${dOuter}" fill="url(#${sheenId})"/>
                    <path d="${dInner}" fill="none" stroke="rgba(255,255,255,0.62)" stroke-width="1"/>
                    <path d="${dSpecArc}" fill="none" stroke="rgba(255,255,255,0.58)" stroke-width="1.6" stroke-linecap="round"/>
                    <g transform="rotate(${midDeg} ${CX} ${CY})">
                        <path d="M ${CX - 6} 140 V 104 L ${CX - 12} 94 M ${CX + 6} 140 V 102 L ${CX + 12} 92 M ${CX} 140 V 92" fill="none" stroke="${pal.glow}" stroke-width="1.15" stroke-opacity="0.62" stroke-linecap="round"/>
                        <circle cx="${CX - 12}" cy="94" r="1.9" fill="${pal.glow}" opacity="0.88"/>
                        <circle cx="${CX + 12}" cy="92" r="1.9" fill="${pal.glow}" opacity="0.88"/>
                        <g transform="translate(${CX - 13}, 56) scale(1.08)" fill="none" stroke="#FFFFFF" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" filter="url(#koloGlow)" opacity="0.96">
                            ${iconPath}
                        </g>
                    </g>
                </g>
            `;
        }).join("");

        // 24 svítících LED diod po obvodu chromového rámu
        const ledCount = 24;
        const leds = Array.from({ length: ledCount }, (_, i) => {
            const p = polarToCartesian(CX, CY, 200, (i * 360) / ledCount - 90);
            const isAlt = i % 2 === 0;
            return `
                <circle cx="${p.x.toFixed(2)}" cy="${p.y.toFixed(2)}" r="${isAlt ? 3.8 : 2.6}" fill="${isAlt ? "#E0F2FE" : "#67E8F9"}" filter="url(#koloLedGlow)" opacity="${isAlt ? 0.98 : 0.72}"/>
                <circle cx="${p.x.toFixed(2)}" cy="${p.y.toFixed(2)}" r="${isAlt ? 1.9 : 1.3}" fill="#FFFFFF"/>
            `;
        }).join("");

        // Lesklý diagonální odlesk skla přes celé kolo
        defs.push(
            `<linearGradient id="koloGlassSheen" x1="8%" y1="0%" x2="88%" y2="100%">
                <stop offset="0%" stop-color="#FFFFFF" stop-opacity="0.34"/>
                <stop offset="26%" stop-color="#BAE6FD" stop-opacity="0.1"/>
                <stop offset="50%" stop-color="#FFFFFF" stop-opacity="0"/>
                <stop offset="100%" stop-color="#C084FC" stop-opacity="0.16"/>
            </linearGradient>`
        );

        els.wheel.innerHTML = `
            <svg viewBox="0 0 440 440" class="kolo-wheel-svg" xmlns="http://www.w3.org/2000/svg">
                <defs>${defs.join("")}</defs>
                <!-- Vnější tmavý chromový rám -->
                <circle cx="${CX}" cy="${CY}" r="216" fill="url(#koloBezel)" stroke="url(#koloChrome)" stroke-width="5"/>
                <circle cx="${CX}" cy="${CY}" r="210" fill="none" stroke="rgba(125,211,252,0.55)" stroke-width="1.3"/>
                <circle cx="${CX}" cy="${CY}" r="189" fill="#060B1A" stroke="rgba(103,232,249,0.75)" stroke-width="1.8"/>
                <!-- Skleněné panely s obvody a ikonami -->
                ${wedges}
                <!-- Vnitřní mezikruží -->
                <circle cx="${CX}" cy="${CY}" r="73" fill="#070E22" stroke="#67E8F9" stroke-width="2" filter="url(#koloGlow)"/>
                <!-- Diagonální odlesk skla -->
                <circle cx="${CX}" cy="${CY}" r="186" fill="url(#koloGlassSheen)" pointer-events="none"/>
                <!-- LED žárovky na obvodu -->
                ${leds}
            </svg>
        `;

        els.spinBtn.disabled = state.spinning;
    }

    function buildHubSvg() {
        return `
            <svg viewBox="0 0 180 180" xmlns="http://www.w3.org/2000/svg">
                <defs>
                    <radialGradient id="hubCore" cx="50%" cy="50%" r="50%">
                        <stop offset="0%" stop-color="#FFFFFF"/>
                        <stop offset="28%" stop-color="#67E8F9"/>
                        <stop offset="68%" stop-color="#0C4A6E" stop-opacity="0.75"/>
                        <stop offset="100%" stop-color="#040919" stop-opacity="0.95"/>
                    </radialGradient>
                    <filter id="hubGlow" x="-50%" y="-50%" width="200%" height="200%">
                        <feGaussianBlur stdDeviation="3.4" result="b"/>
                        <feMerge><feMergeNode in="b"/><feMergeNode in="SourceGraphic"/></feMerge>
                    </filter>
                </defs>
                <circle cx="90" cy="90" r="82" fill="#070E22" stroke="#64748B" stroke-width="4.5"/>
                <circle cx="90" cy="90" r="76" fill="none" stroke="#67E8F9" stroke-width="2" filter="url(#hubGlow)"/>
                <circle cx="90" cy="90" r="64" fill="none" stroke="rgba(125,211,252,0.45)" stroke-width="1.5" stroke-dasharray="26 10"/>
                <circle cx="90" cy="90" r="52" fill="#050C1F" stroke="#38BDF8" stroke-width="2.2"/>
                <!-- 4 kardinální světelná žebra -->
                <path d="M90 12 V38 M90 142 V168 M12 90 H38 M142 90 H168" stroke="#67E8F9" stroke-width="3.2" stroke-linecap="round" filter="url(#hubGlow)"/>
                <circle cx="90" cy="90" r="39" fill="none" stroke="#A5F3FC" stroke-width="2.5" stroke-dasharray="42 18" filter="url(#hubGlow)"/>
                <circle cx="90" cy="90" r="24" fill="url(#hubCore)" filter="url(#hubGlow)"/>
                <circle cx="90" cy="90" r="10" fill="#FFFFFF"/>
            </svg>
        `;
    }

    function buildPointerSvg() {
        return `
            <svg viewBox="0 0 60 68" xmlns="http://www.w3.org/2000/svg">
                <defs>
                    <linearGradient id="prismL" x1="0%" y1="0%" x2="100%" y2="100%">
                        <stop offset="0%" stop-color="#E0F2FE" stop-opacity="0.92"/>
                        <stop offset="100%" stop-color="#06B6D4" stop-opacity="0.45"/>
                    </linearGradient>
                    <linearGradient id="prismR" x1="100%" y1="0%" x2="0%" y2="100%">
                        <stop offset="0%" stop-color="#A5F3FC" stop-opacity="0.88"/>
                        <stop offset="100%" stop-color="#0E7490" stop-opacity="0.55"/>
                    </linearGradient>
                </defs>
                <polygon points="8,8 30,62 30,16" fill="url(#prismL)" stroke="#E0F2FE" stroke-width="2"/>
                <polygon points="52,8 30,62 30,16" fill="url(#prismR)" stroke="#67E8F9" stroke-width="2"/>
                <polygon points="8,8 30,2 52,8 30,16" fill="rgba(255,255,255,0.62)" stroke="#FFFFFF" stroke-width="1.6"/>
                <circle cx="30" cy="40" r="3" fill="#FFFFFF"/>
            </svg>
        `;
    }

    function buildHudArcsSvg() {
        return `
            <svg viewBox="0 0 560 480" xmlns="http://www.w3.org/2000/svg">
                <g fill="none" stroke-linecap="round">
                    <!-- Levé HUD oblouky -->
                    <path d="M 88 122 A 210 210 0 0 0 70 330" stroke="rgba(103,232,249,0.5)" stroke-width="8"/>
                    <path d="M 88 122 A 210 210 0 0 0 70 330" stroke="rgba(224,242,254,0.85)" stroke-width="1.5"/>
                    <path d="M 106 364 A 192 192 0 0 0 210 426" stroke="rgba(103,232,249,0.38)" stroke-width="2.5"/>
                    <!-- Pravé HUD oblouky -->
                    <path d="M 468 118 A 210 210 0 0 1 486 324" stroke="rgba(103,232,249,0.5)" stroke-width="8"/>
                    <path d="M 468 118 A 210 210 0 0 1 486 324" stroke="rgba(224,242,254,0.85)" stroke-width="1.5"/>
                    <path d="M 448 362 A 192 192 0 0 1 356 426" stroke="rgba(192,132,252,0.42)" stroke-width="2.5"/>
                    <!-- Plovoucí krystalové střepy jako v náhledu -->
                    <polygon points="48,84 62,74 70,86 58,98 46,94" fill="rgba(186,230,253,0.35)" stroke="#E0F2FE" stroke-width="1.3"/>
                    <polygon points="502,68 524,58 532,76 512,86 498,78" fill="rgba(186,230,253,0.38)" stroke="#E0F2FE" stroke-width="1.3"/>
                    <polygon points="486,388 504,378 510,396 496,408" fill="rgba(192,132,252,0.32)" stroke="#E9D5FF" stroke-width="1.2"/>
                    <polygon points="38,376 58,366 64,386 44,398" fill="rgba(103,232,249,0.32)" stroke="#A5F3FC" stroke-width="1.2"/>
                </g>
            </svg>
        `;
    }

    function updatePowerUI(power) {
        els.powerFill.style.width = `${Math.round(power * 100)}%`;
        els.powerText.textContent = `Síla: ${Math.round(power * 100)} %`;
    }

    function onHoldStart() {
        if (state.spinning || state.holding || getSegments().length === 0) return;
        state.holding = true;
        state.holdStart = performance.now();
        trackPower();
    }

    function trackPower() {
        if (!state.holding) return;
        state.power = Math.min((performance.now() - state.holdStart) / MAX_HOLD_MS, 1);
        updatePowerUI(state.power);
        state.rafId = requestAnimationFrame(trackPower);
    }

    function onHoldEnd() {
        if (!state.holding) return;
        state.holding = false;
        cancelAnimationFrame(state.rafId);
        startSpin(Math.max(state.power, 0.15));
    }

    // Index segmentu pod horním ukazatelem při dané rotaci (panel 0 začíná na 12. hodině)
    function segmentIndexAt(rotation, n) {
        const span = 360 / n;
        const angle = ((360 - (rotation % 360)) % 360 + 360) % 360;
        return Math.floor(angle / span) % n;
    }

    // Aproximace cubic-bezier(0.15, 0.6, 0.1, 1) pro synchronizaci částic se skutečnou rotací
    function cubicBezierSample(t, p1x, p1y, p2x, p2y) {
        const cx = 3 * p1x;
        const bx = 3 * (p2x - p1x) - cx;
        const ax = 1 - cx - bx;
        const cy = 3 * p1y;
        const by = 3 * (p2y - p1y) - cy;
        const ay = 1 - cy - by;

        const xAt = u => ((ax * u + bx) * u + cx) * u;
        const dxAt = u => (3 * ax * u + 2 * bx) * u + cx;
        const yAt = u => ((ay * u + by) * u + cy) * u;

        let u = t;
        for (let i = 0; i < 6; i++) {
            const err = xAt(u) - t;
            const d = dxAt(u);
            if (Math.abs(err) < 1e-4 || Math.abs(d) < 1e-5) break;
            u -= err / d;
        }
        return yAt(Math.max(0, Math.min(1, u)));
    }

    // Vypustí futuristickou obrysovou ikonku aplikace směrem ven z kola
    function spawnFlyingIcon() {
        if (!els.particles) return;
        const keys = Object.keys(WIREFRAME_ICONS);
        const key = keys[Math.floor(Math.random() * keys.length)];
        const color = PARTICLE_COLORS[Math.floor(Math.random() * PARTICLE_COLORS.length)];

        const angleRad = Math.random() * Math.PI * 2;
        const startR = 138 + Math.random() * 42;
        const dist = 235 + Math.random() * 175;
        const sx = Math.cos(angleRad) * startR;
        const sy = Math.sin(angleRad) * startR * 0.88;
        const dx = Math.cos(angleRad + 0.42) * dist;
        const dy = Math.sin(angleRad + 0.42) * dist;
        const rot = (Math.random() > 0.5 ? 1 : -1) * (24 + Math.random() * 52);

        const el = document.createElement("div");
        el.className = "kolo-flying-icon";
        el.style.color = color;
        el.style.setProperty("--sx", `${sx.toFixed(1)}px`);
        el.style.setProperty("--sy", `${sy.toFixed(1)}px`);
        el.style.setProperty("--dx", `${dx.toFixed(1)}px`);
        el.style.setProperty("--dy", `${dy.toFixed(1)}px`);
        el.style.setProperty("--rot", `${rot.toFixed(1)}deg`);
        el.innerHTML = `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">${WIREFRAME_ICONS[key]}</svg>`;

        el.addEventListener("animationend", () => el.remove());
        els.particles.appendChild(el);
    }

    function trackSpinParticles(durationMs, totalDegrees) {
        cancelAnimationFrame(state.particleRafId);
        const startTime = performance.now();
        let lastQuarter = 0;

        const tick = (now) => {
            if (!state.spinning) return;
            const t = Math.min(1, (now - startTime) / durationMs);
            const eased = cubicBezierSample(t, 0.15, 0.6, 0.1, 1);
            const turned = eased * totalDegrees;
            const currentQuarter = Math.floor(turned / 90);

            if (currentQuarter > lastQuarter) {
                lastQuarter = currentQuarter;
                spawnFlyingIcon();
            }
            if (t < 1) {
                state.particleRafId = requestAnimationFrame(tick);
            }
        };
        state.particleRafId = requestAnimationFrame(tick);
    }

    function startSpin(power) {
        const segments = state.segments;
        const n = segments.length;
        if (n === 0 || state.spinning) return;

        state.spinning = true;
        els.spinBtn.disabled = true;
        core().setModeratorText("Roztáčím kolo… Uvidíme, kam padne!");

        // 1 dílek síly (10 % na ukazateli) = otočení o 3/4 kola
        const dilky = Math.max(1, Math.round(power * 10));
        const degrees = dilky * 270 + Math.random() * 360;
        const duration = 1.2 + 0.25 * dilky;

        const target = state.rotation + degrees;
        state.rotation = target;
        els.wheel.style.transition = `transform ${duration}s cubic-bezier(0.15, 0.6, 0.1, 1)`;
        els.wheel.style.transform = `rotate(${target}deg)`;

        trackSpinParticles(duration * 1000, degrees);

        const winnerSeg = segments[segmentIndexAt(target, n)];
        const pool = core().getEligibleMissions(winnerSeg.category.id);
        const mission = pool[Math.floor(Math.random() * pool.length)];
        state.spinTimer = setTimeout(() => onWheelStopped(winnerSeg.category, mission), duration * 1000 + 50);
    }

    function onWheelStopped(category, mission) {
        state.spinTimer = null;
        if (!mission) {
            state.spinning = false;
            renderWheel();
            return;
        }
        core().setModeratorText(`Vytočil(a) jsi úkol z aplikace ${category.name}: ${mission.topic}. Hned se do toho dáme.`);
        core().setModeratorAvatar("ques");
        state.launchTimer = setTimeout(() => launchMissionFromWheel(mission), MODERATOR_DELAY_MS);
    }

    function launchMissionFromWheel(mission) {
        state.launchTimer = null;
        const points = GAME_DATA.config.difficulties[mission.difficulty]?.points || 100;
        core().launchMission(mission, points);
    }

    function onMissionFinished() {
        state.spinning = false;
        state.power = 0;
        updatePowerUI(0);
        renderWheel();
        core().showScreen(game.id);
    }
})();
