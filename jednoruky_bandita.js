/**
 * ============================================================================
 * HRA JEDNORUKÝ BANDITA – M365 JACKPOT (jednoruky_bandita.js)
 * ============================================================================
 * Živé interaktivní ovládací prvky a 3 otáčející se válce přesně zasazené
 * do fotorealistického 3D skleněného automatu (bandita_cabinet.jpg).
 * - Spuštění tlačítkem ROZTOČ nebo kliknutím na krystalovou páku vpravo.
 * - Každý kotouč lze zastavit ručně tlačítkem STOP.
 * - Bez zásahu hráče se kotouče zastavují samy po 5 s zleva doprava.
 * - Po 2 s prodlevě se zobrazí přehled 3 úkolů a po kliknutí na „Jdeme na to!“
 *   se spustí postupně jeden po druhém.
 */
(function () {
    const REEL_COUNT = 3;
    const AUTO_STOP_SECONDS = 5;
    const SUMMARY_DELAY_MS = 2000;

    const core = () => window.EduaCore;

    const state = {
        phase: "idle", // 'idle' | 'spinning' | 'summary' | 'playing' | 'done'
        categories: [],
        reels: [], // [{ trackEl, wrapEl, stopBtn, pos, speed, stopped, landedCat, strip }]
        rafId: null,
        lastFrame: 0,
        autoTimer: null,
        autoTick: null,
        countdownReelIdx: -1,
        countdownLeft: 0,
        summaryTimer: null,
        leverTimer: null,
        queue: [], // [{ mission, category, points }]
        queueIndex: 0
    };

    let els = {};

    const game = {
        id: "jednoruky-bandita",
        maxQuestions: 3,
        card: {
            title: "Jednoruký bandita",
            tag: "3 úkoly v sérii",
            tagClass: "tag-active",
            description: "Zatáhni za páku nebo klikni na Roztoč! Zastav jednotlivé kotouče tlačítky STOP (nebo počkej na automat) a pak splň 3 vylosované úkoly pěkně za sebou.",
            buttonText: "Spustit M365 Jackpot",
            imageUrl: "card_bandita.jpg"
        },
        cssFile: "jednoruky_bandita.css?v=5",
        mountScreen,
        start,
        canContinue,
        onMissionFinished,
        cancel
    };

    GameRegistry.register(game);

    function mountScreen(parent, anchor) {
        const section = document.createElement("section");
        section.id = `screen-${game.id}`;
        section.className = "screen hidden bandita-screen";
        section.innerHTML = `
            <div class="jeopardy-header-info">
                <span class="game-counter-wrap">Splněno úkolů: <strong data-game-counter>0 / 3</strong><span class="game-progress-dots" data-game-progress></span></span>
                <span data-level-badge class="difficulty-legend"></span>
            </div>

            <div class="bandita-stage">
                <div class="bandita-photo-stage">
                    <img class="bandita-photo-bg" src="bandita_cabinet.jpg" alt="M365 Jackpot automat">

                    <!-- Překryvný holografický nadpis přes původní text v horním štítu -->
                    <div class="bandita-marquee-overlay" aria-hidden="true">
                        <span>M365 JACKPOT</span>
                    </div>

                    <!-- 3 živé skleněné otáčející se válce přesně přes okna v obrázku -->
                    <div class="bandita-reel bandita-reel-0" data-reel="0"><div class="bandita-reel-track"></div></div>
                    <div class="bandita-reel bandita-reel-1" data-reel="1"><div class="bandita-reel-track"></div></div>
                    <div class="bandita-reel bandita-reel-2" data-reel="2"><div class="bandita-reel-track"></div></div>

                    <!-- Zlatý laserový paprsek propojující levou a pravou šipku přes živé válce -->
                    <div class="bandita-payline-overlay" aria-hidden="true"></div>

                    <!-- Interaktivní tlačítka STOP přesně přes skleněná tlačítka v obrázku -->
                    <button type="button" class="bandita-stop-btn bandita-stop-0" data-stop="0" disabled>STOP</button>
                    <button type="button" class="bandita-stop-btn bandita-stop-1" data-stop="1" disabled>STOP</button>
                    <button type="button" class="bandita-stop-btn bandita-stop-2" data-stop="2" disabled>STOP</button>

                    <!-- Hlavní tlačítko ROZTOČ -->
                    <button type="button" class="bandita-spin-btn">ROZTOČ</button>

                    <!-- Interaktivní oblast pravé krystalové páky -->
                    <button type="button" class="bandita-lever-hit" aria-label="Zatáhnout za páku a roztočit">
                        <span class="bandita-lever-pulse" aria-hidden="true"></span>
                    </button>
                </div>
            </div>

            <p class="bandita-hint">Klikni na <strong>Roztoč</strong> nebo na svítící páku vpravo. Kotouče zastavíš tlačítkem <strong>STOP</strong>, jinak se zastaví samy po 5 s zleva doprava.</p>

            <!-- Přehledové okno vylosovaných 3 úkolů -->
            <div class="bandita-summary-backdrop hidden" role="dialog" aria-modal="true" aria-labelledby="bandita-summary-title">
                <div class="bandita-summary-card">
                    <div class="bandita-summary-header">
                        <h3 id="bandita-summary-title">Vylosované úkoly</h3>
                        <span class="modal-badge">M365 Jackpot</span>
                    </div>
                    <div class="bandita-summary-body">
                        <div class="bandita-jackpot-banner hidden"></div>
                        <div class="bandita-task-list"></div>
                    </div>
                    <div class="bandita-summary-footer">
                        <button type="button" class="btn btn-primary bandita-go-btn">Jdeme na to!</button>
                    </div>
                </div>
            </div>
        `;
        parent.insertBefore(section, anchor);

        els = {
            section,
            spinBtn: section.querySelector(".bandita-spin-btn"),
            leverBtn: section.querySelector(".bandita-lever-hit"),
            summaryBackdrop: section.querySelector(".bandita-summary-backdrop"),
            jackpotBanner: section.querySelector(".bandita-jackpot-banner"),
            taskList: section.querySelector(".bandita-task-list"),
            goBtn: section.querySelector(".bandita-go-btn")
        };

        state.reels = Array.from({ length: REEL_COUNT }, (_, i) => ({
            wrapEl: section.querySelector(`[data-reel="${i}"]`),
            trackEl: section.querySelector(`[data-reel="${i}"] .bandita-reel-track`),
            stopBtn: section.querySelector(`[data-stop="${i}"]`),
            pos: 0, // pozice v jednotkách dlaždic (škálování je responzivní)
            speed: 0, // dlaždic za vteřinu
            stopped: true,
            landedCat: null,
            strip: []
        }));

        els.spinBtn.addEventListener("click", triggerSpin);
        els.leverBtn.addEventListener("click", triggerSpin);
        state.reels.forEach((reel, idx) => {
            reel.stopBtn.addEventListener("click", () => stopReel(idx));
        });
        els.goBtn.addEventListener("click", startQueue);
        window.addEventListener("resize", syncAllReelTransforms);
    }

    function applyReelTransform(reel) {
        if (!reel.wrapEl || !reel.trackEl) return;
        const cellH = reel.wrapEl.clientHeight / 3;
        if (cellH > 0) {
            reel.trackEl.style.transform = `translateY(-${(reel.pos * cellH).toFixed(1)}px)`;
        }
    }

    function syncAllReelTransforms() {
        state.reels.forEach(applyReelTransform);
    }

    function start() {
        cancel();
        state.phase = "idle";
        state.queue = [];
        state.queueIndex = 0;

        core().beginGame(game);
        state.categories = GAME_DATA.categories.filter(c => core().getEligibleMissions(c.id).length > 0);
        buildReels();
        resetControlsUI();
        core().showScreen(game.id);
        // Po zobrazení obrazovky zná prohlížeč skutečnou výšku válců -> přesné zarovnání
        requestAnimationFrame(syncAllReelTransforms);
        core().setModeratorText("Vítej u M365 Jackpotu! Zatáhni za páku nebo klikni na Roztoč a vytoč si sérii 3 úkolů.");
        core().setModeratorAvatar("norm");
    }

    function cancel() {
        cancelAnimationFrame(state.rafId);
        clearTimeout(state.autoTimer);
        clearInterval(state.autoTick);
        clearTimeout(state.summaryTimer);
        clearTimeout(state.leverTimer);
        state.rafId = null;
        state.autoTimer = null;
        state.autoTick = null;
        state.summaryTimer = null;
        state.leverTimer = null;
        state.countdownReelIdx = -1;
        state.countdownLeft = 0;
        if (els.leverBtn) els.leverBtn.classList.remove("is-pulled");
        if (els.summaryBackdrop) els.summaryBackdrop.classList.add("hidden");
    }

    function shuffle(arr) {
        const copy = arr.slice();
        for (let i = copy.length - 1; i > 0; i--) {
            const j = Math.floor(Math.random() * (i + 1));
            [copy[i], copy[j]] = [copy[j], copy[i]];
        }
        return copy;
    }

    function buildReels() {
        const baseCats = state.categories.length ? state.categories : GAME_DATA.categories;
        state.reels.forEach((reel, idx) => {
            const singlePass = shuffle(baseCats);
            const strip = [...singlePass, ...singlePass, ...singlePass, ...singlePass];
            reel.strip = singlePass;
            reel.trackEl.innerHTML = strip.map(cat => `
                <div class="bandita-reel-cell">
                    <div class="bandita-tile">
                        <img src="${cat.iconPlaceholder}" alt="${cat.name}">
                    </div>
                </div>
            `).join("");

            reel.pos = idx % singlePass.length;
            reel.stopped = true;
            reel.landedCat = null;
            reel.wrapEl.classList.remove("is-spinning", "is-stopped");
            applyReelTransform(reel);
        });
    }

    function resetControlsUI() {
        const hasCategories = state.categories.length > 0;
        els.spinBtn.disabled = !hasCategories;
        els.leverBtn.disabled = !hasCategories;
        els.summaryBackdrop.classList.add("hidden");
        state.reels.forEach(reel => {
            reel.stopBtn.disabled = true;
            reel.stopBtn.textContent = "STOP";
            reel.stopBtn.classList.remove("is-countdown", "is-locked");
        });
    }

    function triggerSpin() {
        if (state.phase !== "idle" || state.categories.length === 0) return;
        state.phase = "spinning";

        els.leverBtn.classList.add("is-pulled");
        clearTimeout(state.leverTimer);
        state.leverTimer = setTimeout(() => {
            els.leverBtn.classList.remove("is-pulled");
        }, 650);

        els.spinBtn.disabled = true;
        els.leverBtn.disabled = true;
        core().setModeratorText("Kotouče běží! Zastav si aplikace tlačítky STOP, nebo počkej 5 vteřin na automat.");
        core().setModeratorAvatar("ques");

        // Rychlost v dlaždicích/s (každý válec lehce jiná)
        const baseSpeeds = [8.4, 9.8, 11.2];
        state.reels.forEach((reel, idx) => {
            reel.stopped = false;
            reel.landedCat = null;
            reel.speed = baseSpeeds[idx] + Math.random() * 1.6;
            reel.wrapEl.classList.remove("is-stopped");
            reel.wrapEl.classList.add("is-spinning");
            reel.stopBtn.disabled = false;
            reel.stopBtn.classList.remove("is-locked", "is-countdown");
            reel.stopBtn.textContent = "STOP";
        });

        state.lastFrame = performance.now();
        cancelAnimationFrame(state.rafId);
        state.rafId = requestAnimationFrame(spinLoop);

        scheduleNextAutoStop();
    }

    function spinLoop(now) {
        if (state.phase !== "spinning") return;
        const dt = Math.min(0.05, Math.max(0, (now - state.lastFrame) / 1000));
        state.lastFrame = now;

        let anyRunning = false;
        state.reels.forEach(reel => {
            if (reel.stopped) return;
            anyRunning = true;
            const len = reel.strip.length;
            reel.pos = (reel.pos + reel.speed * dt) % len;
            applyReelTransform(reel);
        });

        if (anyRunning) {
            state.rafId = requestAnimationFrame(spinLoop);
        }
    }

    function scheduleNextAutoStop() {
        clearTimeout(state.autoTimer);
        clearInterval(state.autoTick);
        state.autoTimer = null;
        state.autoTick = null;

        const nextIdx = state.reels.findIndex(r => !r.stopped);
        if (nextIdx === -1) {
            state.countdownReelIdx = -1;
            return;
        }

        state.countdownReelIdx = nextIdx;
        state.countdownLeft = AUTO_STOP_SECONDS;
        updateStopCountdownUI();

        state.autoTick = setInterval(() => {
            state.countdownLeft--;
            if (state.countdownLeft > 0) {
                updateStopCountdownUI();
            }
        }, 1000);

        state.autoTimer = setTimeout(() => {
            stopReel(nextIdx);
        }, AUTO_STOP_SECONDS * 1000);
    }

    function updateStopCountdownUI() {
        state.reels.forEach((reel, idx) => {
            if (reel.stopped) return;
            if (idx === state.countdownReelIdx) {
                reel.stopBtn.classList.add("is-countdown");
                reel.stopBtn.textContent = `STOP (${state.countdownLeft}s)`;
            } else {
                reel.stopBtn.classList.remove("is-countdown");
                reel.stopBtn.textContent = "STOP";
            }
        });
    }

    function stopReel(idx) {
        const reel = state.reels[idx];
        if (!reel || reel.stopped || state.phase !== "spinning") return;

        reel.stopped = true;
        const len = reel.strip.length;
        const snappedCell = Math.round(reel.pos) % len;
        reel.pos = snappedCell;
        applyReelTransform(reel);

        // Střední viditelný řádek = (horní řádek + 1)
        const middleIdx = (snappedCell + 1) % len;
        reel.landedCat = reel.strip[middleIdx];

        reel.wrapEl.classList.remove("is-spinning");
        reel.wrapEl.classList.add("is-stopped");
        reel.stopBtn.disabled = true;
        reel.stopBtn.classList.remove("is-countdown");
        reel.stopBtn.classList.add("is-locked");
        reel.stopBtn.textContent = `✓ ${reel.landedCat.name}`;

        const allStopped = state.reels.every(r => r.stopped);
        if (allStopped) {
            clearTimeout(state.autoTimer);
            clearInterval(state.autoTick);
            cancelAnimationFrame(state.rafId);
            state.countdownReelIdx = -1;
            finalizeSpin();
        } else if (idx === state.countdownReelIdx) {
            scheduleNextAutoStop();
        }
    }

    function buildMissionQueue() {
        const usedIds = new Set();
        const queue = [];

        state.reels.forEach(reel => {
            const cat = reel.landedCat;
            let pool = cat
                ? core().getEligibleMissions(cat.id).filter(m => !usedIds.has(m.id))
                : [];
            if (pool.length === 0) {
                pool = GAME_DATA.categories.flatMap(c =>
                    core().getEligibleMissions(c.id).filter(m => !usedIds.has(m.id))
                );
            }
            if (pool.length === 0) return;

            const mission = pool[Math.floor(Math.random() * pool.length)];
            usedIds.add(mission.id);
            const missionCat = GAME_DATA.categories.find(c => c.id === mission.categoryId) || cat;
            const points = GAME_DATA.config.difficulties[mission.difficulty]?.points || 100;
            queue.push({ mission, category: missionCat, points });
        });

        return queue;
    }

    function finalizeSpin() {
        state.queue = buildMissionQueue();
        state.queueIndex = 0;

        if (state.queue.length === 0) {
            state.phase = "done";
            core().checkGameEnd(true);
            return;
        }

        core().setMaxQuestions?.(state.queue.length);

        const landedIds = state.reels.map(r => r.landedCat?.id).filter(Boolean);
        const uniqueLanded = new Set(landedIds).size;
        let bannerText = "";
        if (uniqueLanded === 1 && landedIds.length === 3) {
            bannerText = "🎰 M365 JACKPOT! Padly ti 3 stejné aplikace!";
        } else if (uniqueLanded === 2 && landedIds.length === 3) {
            bannerText = "✨ Dvojitá shoda! Čeká tě zaměřená kombinace.";
        }

        if (bannerText) {
            els.jackpotBanner.textContent = bannerText;
            els.jackpotBanner.classList.remove("hidden");
        } else {
            els.jackpotBanner.classList.add("hidden");
        }

        els.taskList.innerHTML = state.queue.map((item, idx) => {
            const diffName = GAME_DATA.config.difficulties[item.mission.difficulty]?.name || "Úkol";
            return `
                <div class="bandita-task-item">
                    <span class="bandita-task-num">${idx + 1}</span>
                    <img src="${item.category.iconPlaceholder}" alt="${item.category.name}">
                    <div class="bandita-task-info">
                        <div class="bandita-task-meta">${item.category.name} · ${item.mission.difficulty} – ${diffName}</div>
                        <div class="bandita-task-topic">${item.mission.topic}</div>
                    </div>
                    <span class="bandita-task-points">${item.points} b.</span>
                </div>
            `;
        }).join("");

        core().setModeratorText("Máš vytočeno! Mrkni na svou sérii úkolů a klikni na „Jdeme na to!“.");
        core().setModeratorAvatar("happy", 4000);

        state.summaryTimer = setTimeout(() => {
            state.phase = "summary";
            els.summaryBackdrop.classList.remove("hidden");
            els.goBtn.focus();
        }, SUMMARY_DELAY_MS);
    }

    function startQueue() {
        if (!state.queue.length) return;
        els.summaryBackdrop.classList.add("hidden");
        state.phase = "playing";
        state.queueIndex = 0;
        const first = state.queue[0];
        core().launchMission(first.mission, first.points);
    }

    function canContinue() {
        if (state.phase === "playing") {
            return state.queueIndex < state.queue.length;
        }
        if (state.phase === "done") return false;
        return GAME_DATA.categories.some(c => core().getEligibleMissions(c.id).length > 0);
    }

    function onMissionFinished() {
        state.queueIndex++;
        if (state.queueIndex < state.queue.length) {
            const next = state.queue[state.queueIndex];
            core().launchMission(next.mission, next.points);
        } else {
            state.phase = "done";
            core().showScreen(game.id);
        }
    }
})();
