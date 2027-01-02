/**
 * ============================================================================
 * HLAVNÍ HERNÍ ENGINE (app.js)
 * ============================================================================
 */

window.SandboxModules = window.SandboxModules || {};

const TIME_LIMIT_BY_LEVEL = {
    0: 90, // Základní: 90 vteřin
    1: 50, // Pokročilý: 50 vteřin
    2: 40, // Specialista: 40 vteřin
    3: 30  // Expert: 30 vteřin
};

const MODERATOR_IMAGES = {
    norm: "moderator_norm.png",
    ques: "moderator_ques.png",
    happy: "moderator_happy.png",
    no: "moderator_no.png"
};

const SANDBOX_ASSET_VERSION = 20;
const EXTRA_DYNAMIC_CSS_IDS = [
    "dynamic-css-teams-embed",
    "dynamic-css-onedrive-teams",
    "teams-dynamic-css",
    "onedrive-teams-css",
    "tm-embedded-od-css"
];

const appState = {
    solvedFreeMissionIds: new Set(), // Splněné úkoly volného tréninku (jen pro aktuální relaci)
    userLevel: 0, // 0 = Základní, 1 = Pokročilý, 2 = Specialista, 3 = Expert
    score: 0,
    answeredCount: 0,
    maxQuestions: GAME_DATA.config.maxQuestionsPerGame,
    wrongTopics: [],
    roundResults: [],
    learningMissions: [],
    playedMissionIds: [],

    activeMission: null,
    activePoints: 0,
    activeCellBtn: null,
    isFreeTraining: false,
    activeGame: null,
    activeModuleName: null,

    timerInterval: null,
    finishMissionTimer: null,
    missionSettled: false,
    lastSuccessToastAt: 0,
    totalSeconds: 0,
    remainingSeconds: 0,
    remainingLives: 3,
    loadedCssLink: null,
    extraCssLinks: [],

    moderatorResetTimer: null,
    lastModeratorQuote: ""
};

const dom = {
    screenMenu: document.getElementById("screen-menu"),
    screenSandbox: document.getElementById("screen-sandbox"),
    btnBackToMenu: document.getElementById("btn-back-to-menu"),
    userLevelSelector: document.getElementById("user-level-selector"),

    podiumDesk: document.getElementById("podium-desk"),
    scoreDisplay: document.getElementById("score-display"),
    moderatorText: document.getElementById("moderator-text"),
    speechBubble: document.getElementById("speech-bubble"),
    moderatorImg: document.getElementById("moderator-img"),
    moderatorAvatarBox: document.getElementById("moderator-avatar-box") || document.querySelector(".moderator-avatar"),
    moderatorHoverBadge: document.getElementById("moderator-hover-badge"),
    guideModeratorBox: document.getElementById("guide-moderator-box"),
    guideModeratorBubble: document.getElementById("guide-moderator-bubble"),
    guideModeratorAvatar: document.getElementById("guide-moderator-avatar"),

    // Sandbox UI
    sandboxAppBadge: document.getElementById("sandbox-app-badge"),
    sandboxTopicTitle: document.getElementById("sandbox-topic-title"),
    sandboxTaskDesc: document.getElementById("sandbox-task-desc"),
    sandboxHintWrapper: document.getElementById("sandbox-hint-wrapper"),
    sandboxHintPopup: document.getElementById("sandbox-hint-popup"),
    sandboxTimerBox: document.getElementById("sandbox-timer-box"),
    sandboxTimer: document.getElementById("sandbox-timer"),
    sandboxTimerTrack: document.getElementById("sandbox-timer-track"),
    sandboxTimerBar: document.getElementById("sandbox-timer-bar"),
    sandboxLivesBox: document.getElementById("sandbox-lives-box"),
    sandboxLives: document.getElementById("sandbox-lives"),
    sandboxViewport: document.getElementById("sandbox-viewport"),
    btnAbortSandbox: document.getElementById("btn-abort-sandbox"),
    sandboxToast: document.getElementById("sandbox-toast"),

    // Zadání úkolu před startem časovače
    modalMissionBrief: document.getElementById("modal-mission-brief"),
    briefAppBadge: document.getElementById("brief-app-badge"),
    briefPoints: document.getElementById("brief-points"),
    briefTopic: document.getElementById("brief-topic"),
    briefTaskDesc: document.getElementById("brief-task-desc"),
    briefTimeLimit: document.getElementById("brief-time-limit"),
    briefLives: document.getElementById("brief-lives"),
    btnStartMission: document.getElementById("btn-start-mission"),

    // Průvodce funkcí (překryvné okno)
    modalMissionGuide: document.getElementById("modal-mission-guide"),
    guideModalAppBadge: document.getElementById("guide-modal-app-badge"),
    guideModalDiffBadge: document.getElementById("guide-modal-diff-badge"),
    guideModalTitle: document.getElementById("guide-modal-title"),
    guideModalBody: document.getElementById("guide-modal-body"),
    btnCloseGuideModal: document.getElementById("btn-close-guide-modal"),

    // Upozornění k ukončení Microsoft To Do
    modalTodoNotice: document.getElementById("modal-todo-notice"),
    btnTodoContinue: document.getElementById("btn-todo-continue"),
    btnTodoSwitchPlanner: document.getElementById("btn-todo-switch-planner"),

    // Vyhodnocení Modal
    modalEvaluation: document.getElementById("modal-evaluation"),
    finalScoreValue: document.getElementById("final-score-value"),
    evaluationRecommendations: document.getElementById("evaluation-recommendations"),
    btnPlayAgain: document.getElementById("btn-play-again"),
    btnLearnWrong: document.getElementById("btn-learn-wrong"),
    btnEvalToMenu: document.getElementById("btn-eval-to-menu")
};

const COPILOT_AGENT_URL = "https://m365.cloud.microsoft/chat/?titleId=T_b041f691-d215-6f56-804c-cbe3b8d78c33&source=embedded-builder";
const COPILOT_AGENT_TEXT = "Ještě mě nemáš jako Copilot agenta? Tak na mě klikni!";
const GUIDE_MODERATOR_DEFAULT_TEXT = "Proč tuto funkci umět?";
const GUIDE_MODERATOR_HOVER_TEXT = "Klikni na mě a já ti řeknu proč";
let menuHoverPrevText = null;

function isMainMenuVisible() {
    return dom.screenMenu && !dom.screenMenu.classList.contains("hidden");
}

document.addEventListener("DOMContentLoaded", () => {
    // 0. Vytvoření obrazovek a karet všech zaregistrovaných her
    GameRegistry.mountAll({
        grid: document.querySelector(".games-grid"),
        screenAnchor: dom.screenSandbox
    });

    // 1. Přepínání úrovně uživatele v Hlavním menu
    document.querySelectorAll("#user-level-selector .level-btn").forEach(btn => {
        btn.addEventListener("click", () => {
            document.querySelectorAll("#user-level-selector .level-btn").forEach(b => b.classList.remove("active"));
            btn.classList.add("active");
            appState.userLevel = parseInt(btn.getAttribute("data-level"), 10);
        });
    });

    // 2. Spuštění Volného tréninku (s doplněním ladících ikonek aplikací)
    document.querySelectorAll("[data-free-app]").forEach(btn => {
        const appName = btn.getAttribute("data-free-app");
        const cat = GAME_DATA.categories.find(c => c.id === appName);
        if (cat?.iconPlaceholder && !btn.querySelector(".free-app-icon")) {
            const icon = document.createElement("img");
            icon.className = "free-app-icon";
            icon.src = cat.iconPlaceholder;
            icon.alt = "";
            icon.setAttribute("aria-hidden", "true");
            btn.prepend(icon);
        }
        btn.addEventListener("click", (e) => {
            e.stopPropagation();
            if (appName === "todo" && dom.modalTodoNotice) {
                dom.modalTodoNotice.classList.remove("hidden");
                dom.btnTodoSwitchPlanner?.focus();
                return;
            }
            startFreeSandbox(appName);
        });
    });

    dom.btnBackToMenu.addEventListener("click", () => {
        stopSandboxTimer();
        cleanupSandbox(true);
        appState.isFreeTraining = false;
        appState.activeMission = null;
        appState.activeGame = null;
        showScreen("menu");
        setModeratorQuote("menu");
        setModeratorAvatar("norm");
    });

    dom.btnAbortSandbox.addEventListener("click", () => {
        if (appState.isFreeTraining) {
            stopSandboxTimer();
            cleanupSandbox(true);
            appState.isFreeTraining = false;
            appState.activeMission = null;
            showScreen("menu");
            setModeratorQuote("menu");
            setModeratorAvatar("norm");
        } else {
            finishSandboxMission(false, "Mise byla předčasně ukončena.");
        }
    });

    dom.btnPlayAgain.addEventListener("click", () => {
        dom.modalEvaluation.classList.add("hidden");
        appState.activeGame?.start();
    });

    dom.btnLearnWrong.addEventListener("click", () => {
        startLearningMode();
    });

    dom.btnEvalToMenu.addEventListener("click", () => {
        dom.modalEvaluation.classList.add("hidden");
        stopSandboxTimer();
        cleanupSandbox(true);
        appState.isFreeTraining = false;
        appState.activeMission = null;
        appState.activeGame = null;
        showScreen("menu");
        setModeratorQuote("menu");
        setModeratorAvatar("norm");
    });

    if (dom.btnStartMission) {
        dom.btnStartMission.addEventListener("click", () => {
            if (dom.modalMissionBrief) dom.modalMissionBrief.classList.add("hidden");
            if (appState.activeMission && !appState.isFreeTraining && !appState.missionSettled) {
                setModeratorQuote("beforeSandbox");
                startSandboxTimer();
            }
        });
    }

    // 4. Hover události na postavě moderátora pro zobrazení návodu ve Volném tréninku
    if (dom.moderatorAvatarBox) {
        dom.moderatorAvatarBox.addEventListener("mouseenter", () => {
            if (isMainMenuVisible()) {
                menuHoverPrevText = dom.moderatorText.textContent;
                dom.moderatorAvatarBox.classList.add("is-copilot-link");
                dom.moderatorText.textContent = COPILOT_AGENT_TEXT;
                return;
            }
            if (appState.isFreeTraining && appState.activeMission?.hint) {
                dom.speechBubble.classList.add("hint-active");
                dom.moderatorText.innerHTML = `<strong>💡 Návod jak na to:</strong><br>${appState.activeMission.hint}`;
            }
        });

        dom.moderatorAvatarBox.addEventListener("mouseleave", () => {
            if (menuHoverPrevText !== null) {
                dom.moderatorAvatarBox.classList.remove("is-copilot-link");
                dom.moderatorText.textContent = menuHoverPrevText;
                menuHoverPrevText = null;
                return;
            }
            if (appState.isFreeTraining) {
                dom.speechBubble.classList.remove("hint-active");
                dom.moderatorText.textContent = appState.lastModeratorQuote || "Trénuj vlastním tempem! Když si nebudeš vědět rady, najeď na mě myší.";
            }
        });

        dom.moderatorAvatarBox.addEventListener("click", () => {
            if (isMainMenuVisible()) {
                window.open(COPILOT_AGENT_URL, "_blank", "noopener");
            }
        });
    }

    // 5. Druhý moderátor (průvodce významem funkce) ve Volném tréninku a Režimu učení
    if (dom.guideModeratorBox) {
        const showGuideHover = () => {
            dom.guideModeratorBox.classList.add("is-hovered");
            if (dom.guideModeratorBubble) {
                dom.guideModeratorBubble.textContent = GUIDE_MODERATOR_HOVER_TEXT;
            }
        };
        const resetGuideHover = () => {
            dom.guideModeratorBox.classList.remove("is-hovered");
            if (dom.guideModeratorBubble) {
                dom.guideModeratorBubble.textContent = GUIDE_MODERATOR_DEFAULT_TEXT;
            }
        };
        const openGuidePage = () => {
            if (!appState.activeMission) return;
            openMissionGuideModal(appState.activeMission);
        };

        dom.guideModeratorBox.addEventListener("mouseenter", showGuideHover);
        dom.guideModeratorBox.addEventListener("focusin", showGuideHover);
        dom.guideModeratorBox.addEventListener("mouseleave", resetGuideHover);
        dom.guideModeratorBox.addEventListener("focusout", resetGuideHover);
        dom.guideModeratorBox.addEventListener("click", openGuidePage);
        dom.guideModeratorBox.addEventListener("keydown", (e) => {
            if (e.key === "Enter" || e.key === " ") {
                e.preventDefault();
                openGuidePage();
            }
        });
    }

    if (dom.btnCloseGuideModal) {
        dom.btnCloseGuideModal.addEventListener("click", closeMissionGuideModal);
    }

    if (dom.modalMissionGuide) {
        dom.modalMissionGuide.addEventListener("click", (e) => {
            if (e.target === dom.modalMissionGuide) {
                closeMissionGuideModal();
            }
        });
    }

    if (dom.btnTodoContinue) {
        dom.btnTodoContinue.addEventListener("click", () => {
            dom.modalTodoNotice?.classList.add("hidden");
            startFreeSandbox("todo");
        });
    }

    if (dom.btnTodoSwitchPlanner) {
        dom.btnTodoSwitchPlanner.addEventListener("click", () => {
            dom.modalTodoNotice?.classList.add("hidden");
            startFreeSandbox("planner");
        });
    }

    if (dom.modalTodoNotice) {
        dom.modalTodoNotice.addEventListener("click", (e) => {
            if (e.target === dom.modalTodoNotice) {
                dom.modalTodoNotice.classList.add("hidden");
            }
        });
    }

    document.addEventListener("keydown", (e) => {
        if (e.key === "Escape" && dom.modalMissionGuide && !dom.modalMissionGuide.classList.contains("hidden")) {
            closeMissionGuideModal();
        }
        if (e.key === "Escape" && dom.modalTodoNotice && !dom.modalTodoNotice.classList.contains("hidden")) {
            dom.modalTodoNotice.classList.add("hidden");
        }
    });

    setModeratorQuote("menu");
    setModeratorAvatar("norm");
});

/**
 * Nastaví obrázek moderátora.
 * Pokud je zadán durationMs (např. 5000 pro happy/no), po uplynutí doby vrátí výchozí postavu
 * (moderator_ques ve volném tréninku, jinak moderator_norm).
 */
function setModeratorAvatar(type, durationMs = 0) {
    if (!dom.moderatorImg) return;

    if (appState.moderatorResetTimer) {
        clearTimeout(appState.moderatorResetTimer);
        appState.moderatorResetTimer = null;
    }

    const src = MODERATOR_IMAGES[type] || MODERATOR_IMAGES.norm;
    dom.moderatorImg.src = src;

    // Vizuální indikace, že moderátor nabízí nápovědu po najetí myší (pouze ve volném tréninku)
    const showHintIndicator = appState.isFreeTraining && !dom.screenSandbox.classList.contains("hidden");
    if (dom.moderatorAvatarBox) {
        dom.moderatorAvatarBox.classList.toggle("has-hint", showHintIndicator);
    }
    if (dom.moderatorHoverBadge) {
        dom.moderatorHoverBadge.classList.toggle("hidden", !showHintIndicator);
    }

    if (durationMs > 0) {
        appState.moderatorResetTimer = setTimeout(() => {
            const defaultType = (appState.isFreeTraining && !dom.screenSandbox.classList.contains("hidden"))
                ? "ques"
                : "norm";
            dom.moderatorImg.src = MODERATOR_IMAGES[defaultType];
            appState.moderatorResetTimer = null;
        }, durationMs);
    }
}

/**
 * Zobrazí obrazovku "screen-<name>" (menu, sandbox nebo obrazovka libovolné hry).
 * Návrat do menu zruší časovače aktivní hry.
 */
function updateThemeMode(screenName) {
    const isShowMode = screenName !== "menu" && screenName !== "sandbox";
    document.body.classList.toggle("show-mode", isShowMode);
}

function showScreen(screenName) {
    if (screenName === "menu") {
        stopSandboxTimer();
        cleanupSandbox(true);
        appState.activeGame?.cancel?.();
        dom.modalMissionBrief?.classList.add("hidden");
        dom.modalTodoNotice?.classList.add("hidden");
        closeMissionGuideModal();
    }
    document.querySelectorAll(".screen").forEach(s => {
        s.classList.toggle("hidden", s.id !== `screen-${screenName}`);
    });
    dom.btnBackToMenu.classList.toggle("hidden", screenName === "menu");
    dom.speechBubble?.classList.remove("hint-active");
    updateThemeMode(screenName);
    updateGuideModeratorVisibility();
}

function escapeGuideHtml(value) {
    return String(value ?? "").replace(/[&<>"']/g, ch => ({
        "&": "&amp;",
        "<": "&lt;",
        ">": "&gt;",
        '"': "&quot;",
        "'": "&#39;"
    }[ch]));
}

function safeGuideUrl(url) {
    const raw = String(url ?? "").trim();
    return /^https?:\/\//i.test(raw) ? raw : "#";
}

function openMissionGuideModal(mission) {
    if (!mission || !dom.modalMissionGuide || !dom.guideModalBody) return;

    const guides = window.MISSION_GUIDES || {};
    const guide = guides[mission.id] || null;
    const category = GAME_DATA.categories.find(c => c.id === mission.categoryId);
    const diffInfo = GAME_DATA.config.difficulties[mission.difficulty];
    const appLabel = category ? category.name : mission.appModule.toUpperCase();

    if (dom.guideModalAppBadge) dom.guideModalAppBadge.textContent = appLabel;
    if (dom.guideModalDiffBadge) {
        dom.guideModalDiffBadge.textContent = diffInfo ? `${mission.difficulty} – ${diffInfo.name}` : `${mission.difficulty}`;
        dom.guideModalDiffBadge.classList.toggle("hidden", !diffInfo);
    }
    if (dom.guideModalTitle) {
        dom.guideModalTitle.textContent = (guide && guide.title) ? guide.title : mission.topic;
    }

    const renderParagraphs = (desc) => {
        const parts = Array.isArray(desc) ? desc : String(desc ?? "").split(/\n+/);
        return parts.map(p => p.trim()).filter(Boolean).map(p => `<p>${escapeGuideHtml(p)}</p>`).join("");
    };

    const renderLinks = (items, icon, actionLabel) => `
        <div class="guide-links-grid">
            ${items.map(item => `
                <a class="guide-resource-link" href="${escapeGuideHtml(safeGuideUrl(item.url))}" target="_blank" rel="noopener noreferrer">
                    <span>${icon} ${escapeGuideHtml(item.title || item.url)}</span>
                    <small>${escapeGuideHtml(actionLabel)} ↗</small>
                </a>
            `).join("")}
        </div>
    `;

    const sections = [];
    if (guide) {
        if (guide.description) {
            sections.push(`
                <section class="guide-section">
                    <h3>ℹ️ Co tato funkce dělá</h3>
                    ${renderParagraphs(guide.description)}
                </section>
            `);
        }

        if (Array.isArray(guide.benefits) && guide.benefits.length > 0) {
            sections.push(`
                <section class="guide-section">
                    <h3>⭐ Proč je dobré tuto funkci umět</h3>
                    <ul class="guide-benefits-list">
                        ${guide.benefits.map(b => `<li>${escapeGuideHtml(b)}</li>`).join("")}
                    </ul>
                </section>
            `);
        }

        if (Array.isArray(guide.videos) && guide.videos.length > 0) {
            sections.push(`
                <section class="guide-section">
                    <h3>🎬 Odkazy na videa</h3>
                    ${renderLinks(guide.videos, "▶️", "Otevřít video")}
                </section>
            `);
        } else {
            sections.push(`
                <section class="guide-section">
                    <h3>🎬 Odkazy na videa</h3>
                    <p class="guide-muted-note">K tomuto tématu zatím není připojené žádné video. Odkaz lze kdykoli doplnit do souboru <code>mission-guides-data.js</code>.</p>
                </section>
            `);
        }

        if (Array.isArray(guide.links) && guide.links.length > 0) {
            sections.push(`
                <section class="guide-section">
                    <h3>🔗 Užitečné odkazy</h3>
                    ${renderLinks(guide.links, "📖", "Otevřít odkaz")}
                </section>
            `);
        }
    } else {
        sections.push(`
            <section class="guide-section">
                <h3>ℹ️ Základní informace k tématu</h3>
                <div class="guide-note-box">
                    Podrobný text „Proč je dobré tuto funkci umět“ pro úkol <code>${escapeGuideHtml(mission.id)}</code> zatím nebyl vyplněn.
                    Snadno ho doplníš přidáním klíče <code>${escapeGuideHtml(mission.id)}</code> do souboru <code>mission-guides-data.js</code>.
                </div>
            </section>
        `);
        if (mission.hint) {
            sections.push(`
                <section class="guide-section">
                    <h3>💡 Jak na to</h3>
                    <p>${escapeGuideHtml(mission.hint)}</p>
                </section>
            `);
        }
    }

    dom.guideModalBody.innerHTML = sections.join("");
    dom.modalMissionGuide.classList.remove("hidden");
    dom.btnCloseGuideModal?.focus();
}

function closeMissionGuideModal() {
    dom.modalMissionGuide?.classList.add("hidden");
}

function updateGuideModeratorVisibility() {
    if (!dom.guideModeratorBox) return;
    const shouldShow = appState.isFreeTraining
        && dom.screenSandbox
        && !dom.screenSandbox.classList.contains("hidden")
        && !!appState.activeMission;
    dom.guideModeratorBox.classList.toggle("hidden", !shouldShow);
    dom.podiumDesk?.classList.toggle("hidden", shouldShow);
    if (!shouldShow) {
        dom.guideModeratorBox.classList.remove("is-hovered");
        if (dom.guideModeratorBubble) {
            dom.guideModeratorBubble.textContent = GUIDE_MODERATOR_DEFAULT_TEXT;
        }
    }
}

function cleanupSandbox(removeModuleCss = false) {
    if (appState.finishMissionTimer) {
        clearTimeout(appState.finishMissionTimer);
        appState.finishMissionTimer = null;
    }
    appState.missionSettled = false;

    if (appState.activeModuleName) {
        try {
            window.SandboxModules[appState.activeModuleName]?.destroy?.();
        } catch (err) {
            console.warn("Chyba při úklidu modulu:", appState.activeModuleName, err);
        }
        appState.activeModuleName = null;
    }

    EXTRA_DYNAMIC_CSS_IDS.forEach(id => {
        document.getElementById(id)?.remove();
    });
    if (Array.isArray(appState.extraCssLinks)) {
        appState.extraCssLinks.forEach(el => el?.remove?.());
        appState.extraCssLinks = [];
    }

    if (removeModuleCss && appState.loadedCssLink) {
        appState.loadedCssLink.remove();
        appState.loadedCssLink = null;
    }

    if (dom.sandboxViewport && dom.sandboxViewport.parentNode) {
        const freshViewport = dom.sandboxViewport.cloneNode(false);
        dom.sandboxViewport.replaceWith(freshViewport);
        dom.sandboxViewport = freshViewport;
    }
}

function loadModuleStylesheet(appModuleName) {
    if (appState.loadedCssLink) {
        appState.loadedCssLink.remove();
        appState.loadedCssLink = null;
    }
    EXTRA_DYNAMIC_CSS_IDS.forEach(id => {
        document.getElementById(id)?.remove();
    });
    const link = document.createElement("link");
    link.rel = "stylesheet";
    link.href = `${appModuleName}.css?v=${SANDBOX_ASSET_VERSION}`;
    link.id = `dynamic-css-${appModuleName}`;
    document.head.appendChild(link);
    appState.loadedCssLink = link;
}

// ============================================================================
// SOUTĚŽ RISKUJ! (NÁHODNÝ VÝBĚR OTÁZKY DLE ÚROVNĚ PŘI KLIKNUTÍ NA POLE)
// ============================================================================
// ============================================================================
// JÁDRO PRO HRY (EduaCore) – sdílí je Riskuj, Kolo štěstí a případné další hry
// ============================================================================

/** Resetuje běh hry a nastaví ji jako aktivní. */
function beginGame(game) {
    appState.activeGame = game;
    appState.maxQuestions = game.maxQuestions || GAME_DATA.config.maxQuestionsPerGame;
    appState.score = 0;
    appState.answeredCount = 0;
    appState.wrongTopics = [];
    appState.roundResults = [];
    appState.playedMissionIds = [];
    appState.isFreeTraining = false;

    const levelInfo = GAME_DATA.config.difficulties[appState.userLevel];
    const timeLimit = TIME_LIMIT_BY_LEVEL[appState.userLevel] || 60;
    const badge = document.querySelector(`#screen-${game.id} [data-level-badge]`);
    if (badge) {
        badge.innerHTML = `
            Zvolená úroveň: <b>${appState.userLevel} – ${levelInfo.name}</b> (losují se úkoly úrovně 0 až ${appState.userLevel} | čas na úkol: <b>${timeLimit} s</b>)
        `;
    }

    updateScoreUI(0);
    updateCounterUI();
}

/** Nevybrané úkoly dané oblasti odpovídající úrovni hráče. */
function getEligibleMissions(categoryId) {
    return GAME_DATA.missions.filter(
        m => m.categoryId === categoryId
            && m.difficulty <= appState.userLevel
            && !appState.playedMissionIds.includes(m.id)
    );
}

/** Spustí sandbox s daným úkolem v soutěžním režimu (zadání se zobrazí přímo nad úkolem před startem časovače). */
function launchMission(mission, points) {
    appState.playedMissionIds.push(mission.id);
    appState.activeMission = mission;
    appState.activePoints = points;
    appState.isFreeTraining = false;
    openSandboxMission(mission);
}

// Přednost: oblasti, ze kterých ještě nic nevybral a nejsou na aktuální ploše;
// poté oblasti, ze kterých ještě nic nevybral, ale jsou na ploše;
// nakonec (když už žádné nezbydou) náhodné oblasti, ze kterých již něco vybral.

// ============================================================================
// OTEVŘENÝ SANDBOX (Soutěžní mise vs. Volný trénink s moderator_ques)
// ============================================================================
function openSandboxMission(mission) {
    stopSandboxTimer();
    cleanupSandbox(false);
    appState.missionSettled = false;
    appState.lastSuccessToastAt = 0;
    const startModule = mission.startModule || mission.appModule;
    loadModuleStylesheet(startModule);
    showScreen("sandbox");
    setModeratorAvatar("norm");
    if (dom.speechBubble) dom.speechBubble.classList.remove("hint-active");
    if (dom.moderatorText) dom.moderatorText.textContent = "Přečti si zadání mise a až budeš připraven(a), klikni na „Jdu na to!“.";

    const diffName = GAME_DATA.config.difficulties[mission.difficulty]?.name || "Úkol";
    dom.sandboxAppBadge.textContent = `${mission.appModule.toUpperCase()} (${mission.difficulty}-${diffName})`;
    dom.sandboxTopicTitle.textContent = `${mission.topic} (${appState.activePoints} bodů)`;
    dom.sandboxTaskDesc.textContent = mission.taskDescription;
    dom.btnAbortSandbox.textContent = "Vzdat misi (-body)";

    // Horní štítek nápovědy zůstává trvale skrytý (nápovědu drží moderátor ve volném tréninku)
    dom.sandboxHintWrapper?.classList.add("hidden");

    const lives = mission.maxMistakes || 3;
    const timeLimit = TIME_LIMIT_BY_LEVEL[appState.userLevel] || TIME_LIMIT_BY_LEVEL[mission.difficulty] || 90;
    appState.remainingLives = lives;
    appState.totalSeconds = timeLimit;
    appState.remainingSeconds = timeLimit;

    dom.sandboxTimerBox.classList.remove("hidden", "danger-pulse");
    dom.sandboxTimerTrack?.classList.remove("hidden");
    dom.sandboxLivesBox.classList.remove("hidden");
    updateSandboxMetricsUI();
    updateThemeMode("sandbox");
    updateGuideModeratorVisibility();

    mountSandboxModule(startModule, mission);

    if (dom.modalMissionBrief) {
        const cat = GAME_DATA.categories.find(c => c.id === mission.categoryId);
        const appName = cat ? cat.name.toUpperCase() : mission.appModule.toUpperCase();
        dom.briefAppBadge.textContent = `${appName} (${mission.difficulty}-${diffName})`;
        dom.briefPoints.textContent = `${appState.activePoints} bodů`;
        dom.briefTopic.textContent = mission.topic;
        dom.briefTaskDesc.textContent = mission.taskDescription;
        dom.briefTimeLimit.textContent = `${timeLimit} s`;
        dom.briefLives.textContent = `${lives}`;
        dom.modalMissionBrief.classList.remove("hidden");
        setTimeout(() => dom.btnStartMission?.focus(), 0);
    } else {
        setModeratorQuote("beforeSandbox");
        startSandboxTimer();
    }
}

function startFreeSandbox(appModuleName, selectedMissionId = null) {
    const appMissions = GAME_DATA.missions.filter(
        m => m.appModule === appModuleName
    );
    if (!appMissions.length) return;

    stopSandboxTimer();
    cleanupSandbox(false);

    const activeMission = appMissions.find(m => m.id === selectedMissionId) || appMissions[0];
    const startModule = activeMission.startModule || appModuleName;

    appState.isFreeTraining = true;
    appState.activeGame = null;
    appState.activeMission = activeMission;
    appState.lastSuccessToastAt = 0;
    loadModuleStylesheet(startModule);
    showScreen("sandbox");

    // Ve volném tréninku se zobrazí postavička moderator_ques a po najetí myší ukáže návod
    setModeratorQuote("freeTraining");
    setModeratorAvatar("ques");

    dom.sandboxAppBadge.textContent = `${appModuleName.toUpperCase()} (VOLNÝ TRÉNINK)`;

    if (appMissions.length > 1) {
        dom.sandboxTopicTitle.innerHTML = `
            Tréninkový úkol: 
            <select id="free-mission-switcher" style="padding:3px 8px; border-radius:6px; border:1px solid #cbd5e1; font-weight:600; font-family:inherit;">
                ${appMissions.map((m, idx) => `
                    <option value="${m.id}" ${m.id === activeMission.id ? "selected" : ""}>
                        ${idx + 1}. [${GAME_DATA.config.difficulties[m.difficulty]?.name}] ${m.topic}
                    </option>
                `).join("")}
            </select>
        `;
        document.getElementById("free-mission-switcher")?.addEventListener("change", (e) => {
            startFreeSandbox(appModuleName, e.target.value);
        });
    } else {
        dom.sandboxTopicTitle.textContent = activeMission.topic;
    }

    dom.sandboxTaskDesc.textContent = activeMission.taskDescription;
    dom.btnAbortSandbox.textContent = "Ukončit trénink";

    // Původní horní bublinu nápovědy skryjeme, protože návod je nyní u postavičky moderátora
    dom.sandboxHintWrapper?.classList.add("hidden");

    dom.sandboxTimerBox.classList.add("hidden");
    dom.sandboxTimerTrack?.classList.add("hidden");
    dom.sandboxLivesBox.classList.add("hidden");
    updateThemeMode("sandbox");
    updateGuideModeratorVisibility();

    mountSandboxModule(startModule, activeMission);
}

function mountSandboxModule(appModuleName, mission) {
    if (appState.activeModuleName) {
        try {
            window.SandboxModules[appState.activeModuleName]?.destroy?.();
        } catch (err) {
            console.warn("Chyba při úklidu modulu:", appState.activeModuleName, err);
        }
    }
    if (dom.sandboxViewport && dom.sandboxViewport.parentNode) {
        const freshViewport = dom.sandboxViewport.cloneNode(false);
        dom.sandboxViewport.replaceWith(freshViewport);
        dom.sandboxViewport = freshViewport;
    }

    const moduleObj = window.SandboxModules[appModuleName];
    if (moduleObj && typeof moduleObj.init === "function") {
        appState.activeModuleName = appModuleName;
        moduleObj.init(dom.sandboxViewport, mission, {
            onAction: (actionPayload) => verifySandboxAction(actionPayload),
            onNavigate: (nextModule) => {
                loadModuleStylesheet(nextModule);
                mountSandboxModule(nextModule, mission);
            },
            onMistake: (reasonText) => {
                if (appState.isFreeTraining) {
                    setModeratorAvatar("no", 5000);
                    showSandboxToast(`⚠️ Pozor: ${reasonText}`, "#F59E0B");
                } else {
                    handleSandboxMistake(reasonText);
                }
            },
            onInfo: (infoText) => {
                if (Date.now() - appState.lastSuccessToastAt < 800) return;
                showSandboxToast(infoText, "#0078D4");
            },
            isMissionSolved: (missionId) => appState.solvedFreeMissionIds.has(missionId),
            isFreeMode: () => appState.isFreeTraining
        });
    } else {
        appState.activeModuleName = null;
        console.error("Modul nenalezen:", appModuleName);
    }
}

function isBriefModalVisible() {
    return !!(dom.modalMissionBrief && !dom.modalMissionBrief.classList.contains("hidden"));
}

function verifySandboxAction(payload) {
    const cond = appState.activeMission?.targetCondition;
    if (!cond) return false;
    if (!appState.isFreeTraining && (appState.missionSettled || isBriefModalVisible())) {
        return false;
    }

    let isMatch = true;
    for (const key of Object.keys(cond)) {
        if (key === "minLength") {
            if (!payload.value || payload.value.length < cond.minLength) isMatch = false;
        } else if (Array.isArray(cond[key])) {
            if (!cond[key].includes(payload[key])) isMatch = false;
        } else if (payload[key] !== cond[key]) {
            isMatch = false;
        }
    }

    if (isMatch) {
        appState.lastSuccessToastAt = Date.now();
        if (appState.isFreeTraining) {
            appState.solvedFreeMissionIds.add(appState.activeMission.id);
            setModeratorQuote("correctAnswer");
            setModeratorAvatar("happy", 5000);
            showSandboxToast("🎉 Skvělá práce! Úkol v tréninkovém režimu jsi splnil(a). Můžeš si nahoře přepnout další úkol nebo aplikaci dál zkoumat.", "#10B981");
        } else {
            finishSandboxMission(true, `🎉 Mise splněna v čase! Získáváš +${appState.activePoints} bodů.`);
        }
        return true;
    }
    return false;
}

function handleSandboxMistake(reasonText) {
    if (!appState.isFreeTraining && (appState.missionSettled || isBriefModalVisible())) {
        return;
    }
    appState.remainingLives--;
    updateSandboxMetricsUI();
    setModeratorQuote("sandboxMistake");
    setModeratorAvatar("no", 5000);
    showSandboxToast(`⚠️ Chybný krok (-1 pokus): ${reasonText}`, "#EF4444");

    if (appState.remainingLives <= 0 && !appState.isFreeTraining) {
        finishSandboxMission(false, "Vyčerpal(a) jsi všechny povolené pokusy v této misi!");
    }
}

function startSandboxTimer() {
    stopSandboxTimer();
    appState.timerInterval = setInterval(() => {
        appState.remainingSeconds--;
        updateSandboxMetricsUI();

        if (appState.remainingSeconds <= 10) {
            dom.sandboxTimerBox.classList.add("danger-pulse");
        }
        if (appState.remainingSeconds <= 0) {
            finishSandboxMission(false, "⏱️ Časový limit pro splnění praktického úkolu vypršel!");
        }
    }, 1000);
}

function stopSandboxTimer() {
    if (appState.timerInterval) {
        clearInterval(appState.timerInterval);
        appState.timerInterval = null;
    }
}

function updateSandboxMetricsUI() {
    const mins = String(Math.floor(appState.remainingSeconds / 60)).padStart(2, "0");
    const secs = String(appState.remainingSeconds % 60).padStart(2, "0");
    dom.sandboxTimer.textContent = `${mins}:${secs}`;
    dom.sandboxLives.textContent = `${appState.remainingLives} / ${appState.activeMission?.maxMistakes || 3}`;

    if (dom.sandboxTimerBar) {
        const pct = appState.totalSeconds > 0
            ? Math.max(0, Math.min(100, (appState.remainingSeconds / appState.totalSeconds) * 100))
            : 0;
        dom.sandboxTimerBar.style.width = `${pct}%`;
        const isDanger = pct <= 25 || appState.remainingSeconds <= 10;
        const isWarn = !isDanger && pct <= 50;
        dom.sandboxTimerBar.classList.toggle("timer-warn", isWarn);
        dom.sandboxTimerBar.classList.toggle("timer-danger", isDanger);
    }
}

function finishSandboxMission(isSuccess, message) {
    if (appState.missionSettled) return;
    appState.missionSettled = true;
    stopSandboxTimer();
    if (appState.finishMissionTimer) {
        clearTimeout(appState.finishMissionTimer);
        appState.finishMissionTimer = null;
    }
    showSandboxToast(message, isSuccess ? "#10B981" : "#EF4444");

    if (isSuccess) {
        updateScoreUI(appState.activePoints);
        setModeratorQuote("correctAnswer");
        setModeratorAvatar("happy", 5000);
    } else {
        updateScoreUI(-appState.activePoints);
        setModeratorQuote("wrongAnswer");
        setModeratorAvatar("no", 5000);
        recordMistakeTopic(appState.activeMission);
    }

    appState.roundResults.push(isSuccess ? "win" : "loss");
    appState.answeredCount++;
    updateCounterUI();

    appState.finishMissionTimer = setTimeout(() => {
        appState.finishMissionTimer = null;
        // Udržet happy/no postavičku po zbytek 5vteřinového intervalu
        if (dom.moderatorHoverBadge) dom.moderatorHoverBadge.classList.add("hidden");
        if (dom.moderatorAvatarBox) dom.moderatorAvatarBox.classList.remove("has-hint");
        appState.activeGame?.onMissionFinished?.();
        checkGameEnd();
    }, 1800);
}

function recordMistakeTopic(mission) {
    const cat = GAME_DATA.categories.find(c => c.id === mission.categoryId);
    appState.wrongTopics.push({
        categoryName: cat ? cat.name : mission.categoryId,
        topic: mission.topic,
        mission
    });
}

/** Unikátní chybně vyřešené úkoly aktuální hry (podklad pro režim učení). */
function getLearningMissions() {
    const unique = [];
    appState.wrongTopics.forEach(item => {
        if (!unique.some(m => m.id === item.mission.id)) unique.push(item.mission);
    });
    return unique;
}

/** Spustí režim učení: tréninkový režim pouze s úkoly, ve kterých uživatel chyboval. */
function startLearningMode() {
    const missions = getLearningMissions();
    if (!missions.length) return;

    dom.modalEvaluation.classList.add("hidden");
    appState.activeGame = null;
    appState.isFreeTraining = true;
    appState.learningMissions = missions;
    openLearningMission(missions[0].id);
}

function openLearningMission(missionId) {
    stopSandboxTimer();
    cleanupSandbox(false);
    const mission = appState.learningMissions.find(m => m.id === missionId) || appState.learningMissions[0];
    const startModule = mission.startModule || mission.appModule;

    appState.activeMission = mission;
    appState.lastSuccessToastAt = 0;
    loadModuleStylesheet(startModule);
    showScreen("sandbox");

    setModeratorQuote("freeTraining");
    setModeratorAvatar("ques");

    dom.sandboxAppBadge.textContent = `${mission.appModule.toUpperCase()} (REŽIM UČENÍ)`;

    const options = appState.learningMissions.map((m, idx) => `
        <option value="${m.id}" ${m.id === mission.id ? "selected" : ""}>
            ${idx + 1}. [${GAME_DATA.config.difficulties[m.difficulty]?.name}] ${m.topic}
        </option>
    `).join("");
    dom.sandboxTopicTitle.innerHTML = `
        Úkol k procvičení:
        <select id="free-mission-switcher" style="padding:3px 8px; border-radius:6px; border:1px solid #cbd5e1; font-weight:600; font-family:inherit;">
            ${options}
        </select>
    `;
    document.getElementById("free-mission-switcher")?.addEventListener("change", (e) => {
        openLearningMission(e.target.value);
    });

    dom.sandboxTaskDesc.textContent = mission.taskDescription;
    dom.btnAbortSandbox.textContent = "Ukončit učení";
    dom.sandboxHintWrapper?.classList.add("hidden");
    dom.sandboxTimerBox.classList.add("hidden");
    dom.sandboxTimerTrack?.classList.add("hidden");
    dom.sandboxLivesBox.classList.add("hidden");
    updateThemeMode("sandbox");
    updateGuideModeratorVisibility();

    mountSandboxModule(startModule, mission);
}

/** Ukončí hru při vyčerpání 5 úkolů nebo když aktivní hra nemá další úkoly (force = vynucené ukončení). */
function checkGameEnd(force = false) {
    const noMoreTasks = !!appState.activeGame?.canContinue && !appState.activeGame.canContinue();
    if (force || noMoreTasks || appState.answeredCount >= appState.maxQuestions) {
        setModeratorQuote("gameOver");
        dom.finalScoreValue.textContent = appState.score;

        const errorCount = appState.wrongTopics.length;
        let verdict;
        let verdictColor;
        if (appState.score < 0 || errorCount >= 3) {
            verdict = "Žádná sláva 😒";
            verdictColor = "#d13438";
        } else if (errorCount === 0) {
            verdict = "Skvělý výkon!";
            verdictColor = "#107c10";
        } else if (errorCount === 1) {
            verdict = "Dobrý výkon 😊";
            verdictColor = "#107c10";
        } else {
            verdict = "To by ušlo. ";
            verdictColor = "#d83b01";
        }

        const finalVerdict = document.getElementById("final-verdict");
        if (finalVerdict) {
            finalVerdict.textContent = `${verdict} Zde je tvé vyhodnocení:`;
            finalVerdict.style.color = verdictColor;
        }

        if (errorCount === 0) {
            dom.evaluationRecommendations.innerHTML = "<p>Žádné chyby, žádná doporučení.</p>";
        } else {
            const uniqueItems = [];
            appState.wrongTopics.forEach(item => {
                const str = `Kategorie <strong>${item.categoryName}</strong> – zaměř se na téma: <em>${item.topic}</em>`;
                if (!uniqueItems.includes(str)) uniqueItems.push(str);
            });
            dom.evaluationRecommendations.innerHTML = `<ul>${uniqueItems.map(u => `<li>${u}</li>`).join("")}</ul>`;
        }

        dom.btnLearnWrong.classList.toggle("hidden", errorCount === 0);
        dom.modalEvaluation.classList.remove("hidden");
    }
}

function updateScoreUI(delta) {
    appState.score += delta;
    dom.scoreDisplay.textContent = appState.score;
    dom.scoreDisplay.classList.remove("score-up", "score-down");
    if (delta > 0) dom.scoreDisplay.classList.add("score-up");
    if (delta < 0) dom.scoreDisplay.classList.add("score-down");
    setTimeout(() => dom.scoreDisplay.classList.remove("score-up", "score-down"), 450);
}

function updateCounterUI() {
    document.querySelectorAll("[data-game-counter]").forEach(el => {
        el.textContent = `${appState.answeredCount} / ${appState.maxQuestions}`;
    });
    document.querySelectorAll("[data-game-progress]").forEach(el => {
        const dots = [];
        for (let i = 0; i < appState.maxQuestions; i++) {
            const res = appState.roundResults[i];
            let cls = "progress-dot dot-pending";
            if (res === "win") cls = "progress-dot dot-win";
            else if (res === "loss") cls = "progress-dot dot-loss";
            else if (i === appState.answeredCount) cls = "progress-dot dot-current";
            dots.push(`<span class="${cls}" aria-hidden="true"></span>`);
        }
        el.innerHTML = dots.join("");
    });
}

function setModeratorQuote(key) {
    const list = GAME_DATA.moderatorQuotes[key];
    if (!list || !list.length) return;
    const quote = list[Math.floor(Math.random() * list.length)];
    appState.lastModeratorQuote = quote;
    dom.speechBubble?.classList.remove("hint-active");
    dom.moderatorText.textContent = quote;
}

let toastTimer = null;
function showSandboxToast(text, borderColor) {
    dom.sandboxToast.textContent = text;
    dom.sandboxToast.style.borderLeftColor = borderColor;
    dom.sandboxToast.classList.remove("hidden");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => dom.sandboxToast.classList.add("hidden"), 4200);
}

/** Veřejné rozhraní jádra pro moduly her (riskuj.js, kolo_stesti.js, ...). */
window.EduaCore = {
    get state() { return appState; },
    showScreen,
    beginGame,
    getEligibleMissions,
    launchMission,
    checkGameEnd,
    setMaxQuestions(count) {
        appState.maxQuestions = count;
        updateCounterUI();
    },
    setModeratorQuote,
    setModeratorAvatar,
    setModeratorText(text) {
        appState.lastModeratorQuote = text;
        dom.speechBubble?.classList.remove("hint-active");
        dom.moderatorText.textContent = text;
    }
};