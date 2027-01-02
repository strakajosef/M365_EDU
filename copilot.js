/**
 * ============================================================================
 * INTERAKTIVNÍ MODUL MICROSOFT 365 COPILOT (copilot.js)
 * Fluent 2 rozhraní – Chat, +, /, @, Agenti, Knihovna, Stránky & Kontext menu
 * ============================================================================
 */

window.SandboxModules = window.SandboxModules || {};

(function () {
    "use strict";

    function escapeHtml(str) {
        return String(str == null ? "" : str)
            .replace(/&/g, "&amp;")
            .replace(/</g, "&lt;")
            .replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;")
            .replace(/'/g, "&#39;");
    }

    function highlightHtml(code) {
        const escaped = escapeHtml(code);
        return escaped
            .replace(/(&lt;!--[\s\S]*?--&gt;)/g, '<span class="cp-tok-com">$1</span>')
            .replace(/(&lt;\/?)([a-zA-Z0-9-]+)([\s\S]*?)(\/?&gt;)/g, function (match, open, tag, attrs, close) {
                const coloredAttrs = attrs.replace(
                    /([a-zA-Z-:]+)(=)(&quot;[\s\S]*?&quot;|&#39;[\s\S]*?&#39;)/g,
                    '<span class="cp-tok-attr">$1</span>$2<span class="cp-tok-str">$3</span>'
                );
                return open + '<span class="cp-tok-tag">' + tag + '</span>' + coloredAttrs + close;
            });
    }

    function uid(prefix) {
        return prefix + "_" + Math.random().toString(36).slice(2, 9);
    }

    const SAMPLE_HTML_APP = [
        "<!DOCTYPE html>",
        '<html lang="cs">',
        "<head>",
        '  <meta charset="UTF-8">',
        "  <title>Evidence návštěv</title>",
        "  <style>",
        '    body { font-family: "Segoe UI", sans-serif; background: #f5f5f5; padding: 24px; color: #242424; margin: 0; }',
        "    .card { max-width: 520px; margin: 0 auto; background: #fff; border-radius: 12px; padding: 20px; box-shadow: 0 4px 16px rgba(0,0,0,0.08); }",
        "    h2 { margin: 0 0 14px; font-size: 20px; color: #0f6cbd; }",
        "    label { display: block; font-size: 13px; font-weight: 600; margin: 10px 0 4px; }",
        "    input, select { width: 100%; box-sizing: border-box; padding: 8px 10px; border: 1px solid #d1d1d1; border-radius: 6px; font-size: 13px; }",
        "    .btn { margin-top: 14px; width: 100%; padding: 10px; border: none; border-radius: 6px; background: #0f6cbd; color: #fff; font-weight: 600; cursor: pointer; }",
        "    table { width: 100%; border-collapse: collapse; margin-top: 16px; font-size: 12.5px; }",
        "    th, td { text-align: left; padding: 6px 8px; border-bottom: 1px solid #e6e6e6; }",
        "    th { color: #616161; }",
        "  </style>",
        "</head>",
        "<body>",
        '  <div class="card">',
        "    <h2>Evidence návštěv – Recepce</h2>",
        '    <form action="#">',
        "      <label>Jméno a příjmení návštěvy</label>",
        '      <input type="text" placeholder="např. Petr Vzorový">',
        "      <label>Navštívená osoba / oddělení</label>",
        '      <input type="text" placeholder="např. Jana Testovací – IT">',
        "      <label>Účel návštěvy</label>",
        "      <select><option>Obchodní schůzka</option><option>Servis / dodávka</option><option>Školení</option></select>",
        '      <button type="button" class="btn">Zapsat návštěvu</button>',
        "    </form>",
        "    <table>",
        "      <tr><th>Jméno</th><th>Příchod</th><th>Cíl</th></tr>",
        "      <tr><td>Jana Testovací</td><td>09:15</td><td>Poradna A</td></tr>",
        "      <tr><td>Petr Vzorový</td><td>10:05</td><td>Oddělení IT</td></tr>",
        "    </table>",
        "  </div>",
        "</body>",
        "</html>"
    ].join("\n");

    const ICONS = {
        waffle: '<svg width="16" height="16" viewBox="0 0 16 16" fill="currentColor"><circle cx="3" cy="3" r="1.2"/><circle cx="8" cy="3" r="1.2"/><circle cx="13" cy="3" r="1.2"/><circle cx="3" cy="8" r="1.2"/><circle cx="8" cy="8" r="1.2"/><circle cx="13" cy="8" r="1.2"/><circle cx="3" cy="13" r="1.2"/><circle cx="8" cy="13" r="1.2"/><circle cx="13" cy="13" r="1.2"/></svg>',
        tasks: '<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4"><rect x="2.2" y="2.2" width="11.6" height="11.6" rx="2.5"/><path d="M5.2 8.2l1.9 1.9 3.7-3.9" stroke-linecap="round" stroke-linejoin="round"/></svg>',
        panel: '<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4"><rect x="1.8" y="2.5" width="12.4" height="11" rx="2"/><path d="M6 2.5v11"/></svg>',
        plusSmall: '<svg width="11" height="11" viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"><path d="M6 2v8M2 6h8"/></svg>',
        plus: '<svg width="18" height="18" viewBox="0 0 20 20" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"><path d="M10 4v12M4 10h12"/></svg>',
        search: '<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4"><circle cx="7" cy="7" r="4.5"/><path d="M10.4 10.4L14 14" stroke-linecap="round"/></svg>',
        library: '<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round"><rect x="2.3" y="2.5" width="2.8" height="11" rx="0.6"/><rect x="6.5" y="2.5" width="2.8" height="11" rx="0.6"/><path d="M10.9 3.4l2.3-.7 2 10.5-2.3.5z"/></svg>',
        agents: '<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"><path d="M5.5 4.2L2.4 8l3.1 3.8M10.5 4.2L13.6 8l-3.1 3.8M9 2.8L7 13.2"/></svg>',
        notebook: '<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round"><path d="M2 4.3A1.5 1.5 0 0 1 3.5 2.8h3l1.3 1.5h4.7A1.5 1.5 0 0 1 14 5.8v6.1a1.5 1.5 0 0 1-1.5 1.5h-9A1.5 1.5 0 0 1 2 11.9z"/></svg>',
        chevronDown: '<svg width="12" height="12" viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><path d="M3 4.5l3 3 3-3"/></svg>',
        chevronRight: '<svg width="12" height="12" viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><path d="M4.5 3l3 3-3 3"/></svg>',
        settings: '<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.35"><circle cx="8" cy="8" r="2.2"/><path d="M8 1.8v1.6M8 12.6v1.6M1.8 8h1.6M12.6 8h1.6M3.6 3.6l1.1 1.1M11.3 11.3l1.1 1.1M12.4 3.6l-1.1 1.1M4.7 11.3l-1.1 1.1" stroke-linecap="round"/></svg>',
        shield: '<svg width="17" height="17" viewBox="0 0 18 18" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linejoin="round"><path d="M9 1.8L3.2 4v4.6c0 3.7 2.5 6.4 5.8 7.6 3.3-1.2 5.8-3.9 5.8-7.6V4L9 1.8z"/><path d="M6.4 9.1l1.8 1.8 3.5-3.6" stroke-linecap="round" stroke-linejoin="round"/></svg>',
        tempChat: '<svg width="17" height="17" viewBox="0 0 18 18" fill="none" stroke="currentColor" stroke-width="1.4" stroke-dasharray="2.4 2.1"><path d="M9 2.2a6.6 6.6 0 0 1 5.6 10.1l.8 3.1-3.2-.8A6.6 6.6 0 1 1 9 2.2z"/></svg>',
        more: '<svg width="16" height="16" viewBox="0 0 16 16" fill="currentColor"><circle cx="3.2" cy="8" r="1.25"/><circle cx="8" cy="8" r="1.25"/><circle cx="12.8" cy="8" r="1.25"/></svg>',
        mic: '<svg width="17" height="17" viewBox="0 0 18 18" fill="none" stroke="currentColor" stroke-width="1.45" stroke-linecap="round"><rect x="6.5" y="2.2" width="5" height="8.6" rx="2.5"/><path d="M4 8.8a5 5 0 0 0 10 0M9 13.8v2.2"/></svg>',
        send: '<svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"><path d="M8 13V3.2M4 7.2L8 3.2l4 4"/></svg>',
        clip: '<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round"><path d="M10.8 4.4L5.6 9.6a1.5 1.5 0 0 0 2.1 2.1l5.4-5.4a3 3 0 0 0-4.2-4.2L3.5 7.5a4.4 4.4 0 0 0 6.2 6.2l3.8-3.8"/></svg>',
        upload: '<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"><path d="M8 12.2V3.2M4.8 6.4L8 3.2l3.2 3.2M3 13.5h10"/></svg>',
        cloud: '<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round"><path d="M4.6 12.2h7.1a2.7 2.7 0 0 0 .4-5.36A3.8 3.8 0 0 0 4.9 6.2a2.5 2.5 0 0 0-.3 6z"/></svg>',
        sliders: '<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round"><path d="M2.2 5h6M11 5h2.8M2.2 11h2.8M7.8 11h6"/><circle cx="9.6" cy="5" r="1.4"/><circle cx="6.4" cy="11" r="1.4"/></svg>',
        at: '<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.35" stroke-linecap="round"><circle cx="8" cy="8" r="2.6"/><path d="M10.6 8v.9a1.8 1.8 0 0 0 3.6 0V8a6.2 6.2 0 1 0-2.6 5.05"/></svg>',
        grid: '<svg width="15" height="15" viewBox="0 0 16 16" fill="currentColor"><rect x="2" y="2" width="5" height="5" rx="1"/><rect x="9" y="2" width="5" height="5" rx="1"/><rect x="2" y="9" width="5" height="5" rx="1"/><rect x="9" y="9" width="5" height="5" rx="1"/></svg>',
        list: '<svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"><path d="M5 4h9M5 8h9M5 12h9"/><circle cx="2.5" cy="4" r="0.7" fill="currentColor"/><circle cx="2.5" cy="8" r="0.7" fill="currentColor"/><circle cx="2.5" cy="12" r="0.7" fill="currentColor"/></svg>',
        image: '<svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round"><rect x="3" y="4" width="18" height="16" rx="2.5"/><circle cx="8.5" cy="9.5" r="1.6"/><path d="M4 17l5-5 4 4 3-3 4 4" stroke-linecap="round"/></svg>',
        doc: '<svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round"><path d="M4 2h5.2L12.5 5.3V13a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1V3a1 1 0 0 1 1-1z"/><path d="M9 2v3.5h3.5"/></svg>',
        newAgent: '<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"><path d="M5.5 4L2.5 7.5 5.5 11"/><path d="M10.5 4l2.2 2.5"/><circle cx="11.5" cy="11" r="2.8"/><path d="M11.5 9.8v2.4M10.3 11h2.4"/></svg>',
        copy: '<svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4"><rect x="5" y="5" width="8.2" height="8.5" rx="1.5"/><path d="M3 10.5V3.5A1.5 1.5 0 0 1 4.5 2h6.2"/></svg>',
        edit: '<svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round"><path d="M11.2 2.6l2.2 2.2-7.8 7.8-2.8.6.6-2.8z"/></svg>',
        export: '<svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"><path d="M8 2.5v7.5M5 7l3 3 3-3M2.8 11.5v1.2a1 1 0 0 0 1 1h8.4a1 1 0 0 0 1-1v-1.2"/></svg>',
        refresh: '<svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"><path d="M13 8a5 5 0 1 1-1.3-3.35"/><path d="M13 2.8v2.4h-2.4"/></svg>',
        pin: '<svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round"><path d="M9.6 2.4l4 4-1.3 1.3-1-.4-2.8 2.8.4 1.6-1.2 1.2-2.6-2.6-2.7 3 3-2.7-2.6-2.6 1.2-1.2 1.6.4 2.8-2.8-.4-1z"/></svg>',
        trash: '<svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round"><path d="M3 4.5h10M6.2 4.5V3a.8.8 0 0 1 .8-.8h2a.8.8 0 0 1 .8.8v1.5M4.5 4.5l.6 8.3a1 1 0 0 0 1 .9h3.8a1 1 0 0 0 1-.9l.6-8.3"/></svg>',
        link: '<svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round"><path d="M6.8 9.2l2.4-2.4M5.4 10.6a2.3 2.3 0 0 1 0-3.2l1.6-1.6a2.3 2.3 0 0 1 3.2 0M10.6 5.4a2.3 2.3 0 0 1 0 3.2L9 10.2a2.3 2.3 0 0 1-3.2 0"/></svg>',
        check: '<svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M3.2 8.4l3 3 6.6-6.8"/></svg>',
        close: '<svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"><path d="M4 4l8 8M12 4l-8 8"/></svg>',
        back: '<svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="M9.8 3.2L5 8l4.8 4.8"/></svg>',
        play: '<svg width="13" height="13" viewBox="0 0 16 16" fill="currentColor"><path d="M4 2.8v10.4L13 8z"/></svg>',
        globe: '<svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.35"><circle cx="8" cy="8" r="5.6"/><path d="M2.6 8h10.8M8 2.4c1.6 1.6 2.3 3.5 2.3 5.6S9.6 12 8 13.6C6.4 12 5.7 10.1 5.7 8S6.4 4 8 2.4z"/></svg>',
        spark: '<svg width="15" height="15" viewBox="0 0 16 16" fill="none"><path d="M8 1.5l1.6 4.4L14 7.5l-4.4 1.6L8 13.5 6.4 9.1 2 7.5l4.4-1.6z" fill="url(#cpSparkG)"/><defs><linearGradient id="cpSparkG" x1="2" y1="1.5" x2="14" y2="13.5" gradientUnits="userSpaceOnUse"><stop stop-color="#0f6cbd"/><stop offset="0.55" stop-color="#7c3aed"/><stop offset="1" stop-color="#e3008c"/></linearGradient></defs></svg>',
        pageIcon: '<svg width="14" height="14" viewBox="0 0 16 16" fill="none"><defs><linearGradient id="cpPgG" x1="2" y1="2" x2="14" y2="14" gradientUnits="userSpaceOnUse"><stop stop-color="#9333ea"/><stop offset="0.55" stop-color="#ec4899"/><stop offset="1" stop-color="#f97316"/></linearGradient></defs><path d="M4 2.2h6.2l3 3v8.1a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1V3.2a1 1 0 0 1 1-1z" fill="url(#cpPgG)"/><path d="M5.5 7.5h5M5.5 10h3.5" stroke="#fff" stroke-width="1.2" stroke-linecap="round"/></svg>',
        copilotBadge: '<svg width="16" height="16" viewBox="0 0 18 18" fill="none"><defs><linearGradient id="cpB1" x1="2" y1="2" x2="16" y2="16" gradientUnits="userSpaceOnUse"><stop stop-color="#2563eb"/><stop offset="0.5" stop-color="#7c3aed"/><stop offset="1" stop-color="#ec4899"/></linearGradient></defs><path d="M5.2 3.2h5.1c2.5 0 4.5 2 4.5 4.5v.8c0 1.4-.7 2.7-1.9 3.5l-1.9 1.3a4.4 4.4 0 0 1-2.5.8H5.4a2.4 2.4 0 0 1-2.4-2.4V5.4a2.2 2.2 0 0 1 2.2-2.2z" fill="url(#cpB1)" opacity="0.92"/><circle cx="7.2" cy="8.5" r="1.15" fill="#fff"/><circle cx="11" cy="8.5" r="1.15" fill="#fff"/></svg>'
    };

    function agentGlyphSvg(glyph) {
        switch (glyph) {
            case "check": return '<svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="#fff" stroke-width="1.7" stroke-linecap="round"><rect x="2.5" y="2.5" width="11" height="11" rx="2"/><path d="M5.5 8l1.8 1.8 3.4-3.6"/></svg>';
            case "med": return '<svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="#fff" stroke-width="1.7"><path d="M8 3.2v9.6M3.2 8h9.6" stroke-linecap="round"/></svg>';
            case "oracle": return '<svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="#0f6cbd" stroke-width="1.7"><circle cx="8" cy="8" r="4.5"/><path d="M8 5.2v2.8l2 1.4" stroke-linecap="round"/></svg>';
            case "python": return '<svg width="12" height="12" viewBox="0 0 16 16" fill="none"><path d="M5 4.2A2 2 0 0 1 7 2.5h2a2 2 0 0 1 2 2v3H5.5a2 2 0 0 0-2 2V11H3a1.5 1.5 0 0 1-1.5-1.5V6.8A1.8 1.8 0 0 1 3.3 5z" fill="#3776ab"/><path d="M11 11.8a2 2 0 0 1-2 1.7H7a2 2 0 0 1-2-2v-3h5.5a2 2 0 0 0 2-2V5h.5a1.5 1.5 0 0 1 1.5 1.5v2.7a1.8 1.8 0 0 1-1.8 1.8z" fill="#ffd43b"/></svg>';
            case "shield": return '<svg width="12" height="12" viewBox="0 0 16 16" fill="#fff"><path d="M8 1.8l5 2v4c0 3.2-2.1 5.5-5 6.5-2.9-1-5-3.3-5-6.5v-4l5-2z"/></svg>';
            case "flow": return '<svg width="12" height="12" viewBox="0 0 16 16" fill="#0f6cbd"><path d="M2.5 4h5l3 4-3 4h-5l3-4-3-4zm6.5 0h4.5l-3 4 3 4H9l3-4-3-4z"/></svg>';
            case "mia": return '<svg width="12" height="12" viewBox="0 0 16 16" fill="#fff"><path d="M3 12V4.5l5 4.2 5-4.2V12h-1.8V7.8L8 10.6 4.8 7.8V12z"/></svg>';
            case "service": return '<svg width="12" height="12" viewBox="0 0 16 16" fill="#fff"><path d="M8 13s-4.6-2.9-4.6-6.2a2.5 2.5 0 0 1 4.6-1.4 2.5 2.5 0 0 1 4.6 1.4C12.6 10.1 8 13 8 13z"/></svg>';
            default: return '<svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="#fff" stroke-width="1.6"><circle cx="8" cy="8" r="4"/><path d="M8 2v2M8 12v2"/></svg>';
        }
    }

    function renderAgentBadge(agent, size) {
        const dim = size || 20;
        const border = agent.light ? "border:1px solid #d9e6f6;" : "";
        return '<span class="cp-agent-icon" style="width:' + dim + "px;height:" + dim + "px;background:" + escapeHtml(agent.color) + ";" + border + '">' + agentGlyphSvg(agent.glyph) + "</span>";
    }

    const AGENT_COLORS = ["#d83b79", "#e04a8c", "#0f6cbd", "#008272", "#d18f00", "#8b1e24", "#6b4ce6", "#242424"];

    const DEFAULT_AGENTS = [
        { id: "ag_audit", name: "Audit Digi dovedností", color: "#d83b79", glyph: "check", description: "Vyhodnocuje digitální kompetence týmu a doporučuje školení." },
        { id: "ag_med", name: "Lékový asistent", color: "#e04a8c", glyph: "med", description: "Rychlá orientace v interním katalogu a standardech péče." },
        { id: "ag_oracle", name: "Oracle", color: "#edf4fc", glyph: "oracle", light: true, description: "Analytický asistent pro databázové dotazy a reporty." },
        { id: "ag_python", name: "Python", color: "#f6f7f9", glyph: "python", light: true, description: "Pomocník pro psaní, refaktoring a ladění skriptů." },
        { id: "ag_guard", name: "Strážník Vzorový", color: "#d18f00", glyph: "shield", description: "Kontrola souladu s bezpečnostními předpisy a směrnicemi." },
        { id: "ag_pa", name: "Power Automate", color: "#edf4fc", glyph: "flow", light: true, description: "Návrh automatizovaných toků mezi aplikacemi M365." },
        { id: "ag_mia", name: "Mia", color: "#8b1e24", glyph: "mia", description: "Interní asistentka pro HR, onboarding a firemní benefity." },
        { id: "ag_service", name: "Service", color: "linear-gradient(135deg,#6264a7,#a855f7)", glyph: "service", description: "IT podpora, diagnostika chyb a návody pro uživatele." }
    ];

    const STORE_AGENTS = [
        { id: "st_sales", name: "Obchodní poradce", color: "#0f6cbd", glyph: "check", description: "Připravuje nabídky, sleduje obchodní příležitosti a trendy." },
        { id: "st_legal", name: "Právní rešerše", color: "#242424", glyph: "shield", description: "Shrnuje smlouvy a upozorňuje na rizikové klauzule." },
        { id: "st_design", name: "Prezentace & Design", color: "#e04a8c", glyph: "mia", description: "Navrhuje osnovu slajdů a vizuální strukturu reportů." },
        { id: "st_excel", name: "Datový analytik", color: "#107c10", glyph: "flow", description: "Tvoří vzorce, kontingenční přehledy a interpretace KPI." }
    ];

    const SAMPLE_FILES = [
        { id: "f1", name: "Prodeje_Q3_2026.xlsx", source: "cloud", meta: "OneDrive · 248 KB", type: "Excel" },
        { id: "f2", name: "Zápis_celofiremní_porada.docx", source: "cloud", meta: "SharePoint · 96 KB", type: "Word" },
        { id: "f3", name: "Rozpočet_IT_2026.pdf", source: "cloud", meta: "SharePoint · 1,2 MB", type: "PDF" },
        { id: "f4", name: "Prezentace_tým_Q4.pptx", source: "cloud", meta: "OneDrive · 3,4 MB", type: "PowerPoint" },
        { id: "f5", name: "Screenshot_chyba_0x80070005.png", source: "local", meta: "Obrázek · 412 KB", type: "PNG" },
        { id: "f6", name: "Katalog_služeb_interní.pdf", source: "local", meta: "Dokument · 850 KB", type: "PDF" },
        { id: "f7", name: "Export_návštěvy_září.csv", source: "local", meta: "Tabulka · 64 KB", type: "CSV" }
    ];

    const OPTION_DEFS = [
        { id: "web", label: "Vyhledávání na webu" },
        { id: "image", label: "Vytvořit obrázek" },
        { id: "internal", label: "Interní zdroje firmy" },
        { id: "deep", label: "Hloubková analýza" }
    ];

    const MODEL_DEFS = [
        { id: "auto", label: "Automaticky", desc: "Vybere nejvhodnější model pro dotaz" },
        { id: "fast", label: "Rychlá odpověď", desc: "Okamžité shrnutí a krátké úkoly" },
        { id: "deep", label: "Hloubkové uvažování", desc: "Komplexní analýza a více kroků" },
        { id: "gpt5", label: "GPT-5 (Chat)", desc: "Nejnovější konverzační model" }
    ];

    window.SandboxModules.copilot = {
        state: null,
        container: null,
        callbacks: null,
        mission: null,
        _onDocClick: null,
        _onDocKeydown: null,
        _onDocContext: null,
        _recognition: null,
        _micTimer: null,
        _pendingScrollBottom: false,

        init(container, mission, callbacks) {
            this.destroy();
            this.container = container;
            this.mission = mission || null;
            this.callbacks = callbacks || {
                onAction: () => {},
                onMistake: () => {},
                onInfo: () => {}
            };

            this.state = {
                activeNav: "chat", // chat | search | library | notebooks | page_editor
                sidebarCollapsed: false,
                pinnedCollapsed: false,
                chatsCollapsed: false,
                model: "auto",
                modelMenuOpen: false,
                scope: "work", // work | web
                tempChat: false,
                topbarMenuOpen: false,
                waffleOpen: false,
                tasksOpen: false,
                addContentMenuOpen: false,
                addOptionsOpen: false,
                agentsMenuOpen: false,
                moreChipsOpen: false,
                autocompleteMode: null, // null | 'slash' | 'at'
                autocompleteQuery: "",
                activeOptions: [],
                attachedFiles: [],
                isRecording: false,

                libFilter: "all", // all | images | pages | templates
                libCloudOnly: false,
                libViewMode: "grid", // grid | list
                libSearchOpen: false,
                libSearchQuery: "",
                editingPageId: null,

                searchQuery: "",
                selectedAgentId: null,
                activeChatId: null,
                messages: [],

                modal: null, // null | { type, ... }
                ctxMenu: null, // null | { x, y, items: [...] }

                pinnedItems: [
                    { id: "pin_1", kind: "chat", title: "Jana Testovací – DEVb", color: "#c239b3", abbr: "JT" },
                    { id: "pin_2", kind: "chat", title: "Petr Vzorový", color: "#242424", abbr: "PV" }
                ],
                chats: [
                    { id: "c1", title: "Chyba None při spojování řetězců" },
                    { id: "c2", title: "Osnova školení Microsoft Teams" },
                    { id: "c3", title: "Oprava typové chyby návratu" },
                    { id: "c4", title: "mám tento skript na převod legacy dat" },
                    { id: "c5", title: "Prioritní výpočet věku z data narození" },
                    { id: "c6", title: "Proč se nevrací vstupní věk" },
                    { id: "c7", title: "Objekt pro nápovědu atributů stavu" },
                    { id: "c8", title: "Zábavné situace s notebookem HR" },
                    { id: "c9", title: "Přidání položek do Pydantic modelu" },
                    { id: "c10", title: "Simple Math Question" }
                ],
                agentsList: DEFAULT_AGENTS.map(a => Object.assign({}, a)),
                libraryItems: [
                    { id: "lib_1", kind: "page", title: "Study Guide: Fill in the Blanks", preview: true, cloud: true, content: "Studijní průvodce – doplňování pojmů:\n1. Microsoft 365 Copilot využívá kontext z ___________.\n2. Enterprise Data Protection (EDP) zajišťuje ___________.\n3. Pro připojení souboru do chatu lze napsat znak ___." },
                    { id: "lib_2", kind: "page", title: "Study Guide: Quiz", preview: true, cloud: true, content: "Kvízové otázky pro tým:\n- Co je Copilot Page?\n- Jaký je rozdíl mezi režimem Práce a Web?\n- Kdy použít specializovaného Agenta?" },
                    { id: "lib_img_1", kind: "image", title: "Vizualizace architektury M365", cloud: false, bg: "#e9ecef" },
                    { id: "lib_3", kind: "page", title: "Mám výsledky auditu", preview: false, cloud: true, content: "Souhrn výsledků interního auditu digitálních dovedností za Q3 2026.\nSilné stránky: spolupráce v Teams, práce s OneDrive.\nPříležitosti: pokročilé promptování a automatizace v Power Automate." },
                    { id: "lib_4", kind: "page", title: "Mám výsledky auditu digitálních znalostí...", preview: false, cloud: false, content: "Detailní doporučení pro rozvoj jednotlivých oddělení včetně plánu workshopů." },
                    { id: "lib_5", kind: "page", title: "HTML šablonátor e-mailů (Ukázka) 2", preview: false, cloud: true, content: "Responzivní HTML šablona pro interní newslettery a oznámení společnosti Firma Příklad s.r.o." },
                    { id: "lib_6", kind: "page", title: "HTML šablonátor e-mailů (Ukázka) 1", preview: false, cloud: false, content: "Základní verze HTML šablony pro pozvánky na porady a školení." },
                    { id: "lib_7", kind: "page", title: "Souhrn digi učení týmu – výstupy a best practices", preview: false, cloud: true, content: "Klíčová doporučení z týmového učení:\n• Pište prompt s jasným cílem, kontextem a formátem.\n• Využívejte opakovaně šablony z Knihovny.\n• Vytvářejte agenty pro opakující se procesy." },
                    { id: "lib_8", kind: "page", title: "Digitipy – základy vibecoding", preview: false, cloud: false, content: "Rychlý návod jak s pomocí Copilota vytvořit jednoduchou webovou stránku nebo formulář v HTML." },
                    { id: "lib_img_2", kind: "image", title: "Infografika trendů Q3", cloud: true, bg: "#eef3f8" }
                ],
                promptTemplates: [
                    { id: "tpl_1", title: "Shrnutí porady", text: "Napiš shrnutí porady pro tým Firma Příklad s.r.o. v pěti stručných bodech včetně odpovědných osob a termínů." },
                    { id: "tpl_2", title: "Pozvánka na schůzku", text: "Připrav e-mail pro kolegyni Jana Testovací (jana@example.com) s pozvánkou na projektovou schůzku, programem a délkou 45 minut." },
                    { id: "tpl_3", title: "Osnova školení Teams", text: "Vytvoř osnovu interního školení o Microsoft Teams pro 10 účastníků rozdělenou do 3 praktických bloků." },
                    { id: "tpl_4", title: "Analýza prodejních dat", text: "Analyzuj tabulku prodejů za poslední čtvrtletí, identifikuj hlavní trendy a navrhni 3 doporučení." }
                ],
                notebooks: [
                    { id: "nb_1", title: "Porady – Firma Příklad s.r.o.", updated: "Dnes, 09:40", notesCount: 8 },
                    { id: "nb_2", title: "Osobní poznámky Jana Testovací", updated: "Včera", notesCount: 5 },
                    { id: "nb_3", title: "Katalog promptů a šablon", updated: "Před 3 dny", notesCount: 12 }
                ]
            };

            this._onDocClick = (e) => {
                if (!this.container) return;
                const insidePopup = e.target.closest(".cp-popup-menu, .cp-ctx-menu, .cp-plus-btn, #cp-agents-btn, #cp-model-btn, #cp-topbar-more-btn, #cp-waffle-btn, #cp-tasks-btn, .cp-autocomplete-menu");
                if (!insidePopup) {
                    const hadOpen = this.closeAllPopups();
                    if (hadOpen) this.render();
                }
            };

            this._onDocKeydown = (e) => {
                if (e.key === "Escape") {
                    if (this.state.modal) {
                        this.state.modal = null;
                        this.render();
                    } else if (this.closeAllPopups()) {
                        this.render();
                    }
                }
            };

            this._onDocContext = () => {
                if (this.state && this.state.ctxMenu) {
                    this.state.ctxMenu = null;
                    this.render();
                }
            };

            document.addEventListener("click", this._onDocClick);
            document.addEventListener("keydown", this._onDocKeydown);
            document.addEventListener("scroll", this._onDocContext, true);

            this.render();
        },

        destroy() {
            if (this._onDocClick) {
                document.removeEventListener("click", this._onDocClick);
                this._onDocClick = null;
            }
            if (this._onDocKeydown) {
                document.removeEventListener("keydown", this._onDocKeydown);
                this._onDocKeydown = null;
            }
            if (this._onDocContext) {
                document.removeEventListener("scroll", this._onDocContext, true);
                this._onDocContext = null;
            }
            this.stopMic();
            this.container = null;
            this.callbacks = null;
            this.mission = null;
        },

        closeAllPopups() {
            const s = this.state;
            if (!s) return false;
            const changed = !!(
                s.addContentMenuOpen || s.agentsMenuOpen || s.modelMenuOpen ||
                s.topbarMenuOpen || s.waffleOpen || s.tasksOpen ||
                s.autocompleteMode || s.ctxMenu
            );
            s.addContentMenuOpen = false;
            s.agentsMenuOpen = false;
            s.modelMenuOpen = false;
            s.topbarMenuOpen = false;
            s.waffleOpen = false;
            s.tasksOpen = false;
            s.autocompleteMode = null;
            s.autocompleteQuery = "";
            s.ctxMenu = null;
            return changed;
        },

        stopMic() {
            if (this._micTimer) {
                clearTimeout(this._micTimer);
                this._micTimer = null;
            }
            if (this._recognition) {
                try { this._recognition.stop(); } catch (err) {}
                this._recognition = null;
            }
            if (this.state) this.state.isRecording = false;
        },

        getSelectedAgent() {
            if (!this.state.selectedAgentId) return null;
            return this.state.agentsList.find(a => a.id === this.state.selectedAgentId) || null;
        },

        getModelLabel() {
            const found = MODEL_DEFS.find(m => m.id === this.state.model);
            return found ? found.label : "Automaticky";
        },

        emitAction(action) {
            if (this.callbacks && typeof this.callbacks.onAction === "function") {
                this.callbacks.onAction({ action: action, completed: true });
            }
        },

        emitMistake(msg) {
            if (this.callbacks && typeof this.callbacks.onMistake === "function") {
                this.callbacks.onMistake(msg);
            }
        },

        emitInfo(msg) {
            if (this.callbacks && typeof this.callbacks.onInfo === "function") {
                this.callbacks.onInfo(msg);
            }
        },

        render() {
            if (!this.container || !this.state) return;
            const s = this.state;

            // Zachovej rozepsaný text v composeru přes re-render
            const prevInput = this.container.querySelector("#cp-prompt-input");
            const prevDraft = prevInput ? prevInput.value : null;

            const activePage = s.activeNav === "page_editor"
                ? s.libraryItems.find(it => it.id === s.editingPageId)
                : null;

            this.container.innerHTML =
                '<div class="cp-app" id="cp-root">' +
                    '<div class="cp-workspace">' +
                        this.renderSidebar() +
                        '<div class="cp-main-column">' +
                            this.renderTopbar() +
                            (s.activeNav === "library" ? this.renderLibrary()
                                : s.activeNav === "search" ? this.renderSearch()
                                : s.activeNav === "notebooks" ? this.renderNotebooks()
                                : s.activeNav === "page_editor" && activePage ? this.renderPageEditor(activePage)
                                : this.renderChatCanvas()) +
                        '</div>' +
                        (s.agentsMenuOpen ? this.renderAgentsFlyout() : "") +
                        (s.waffleOpen ? this.renderWaffleMenu() : "") +
                        (s.tasksOpen ? this.renderTasksMenu() : "") +
                    '</div>' +
                    (s.ctxMenu ? this.renderContextMenu() : "") +
                    (s.modal ? this.renderModal() : "") +
                '</div>';

            this.bindEvents();

            const nextInput = this.container.querySelector("#cp-prompt-input");
            if (nextInput && prevDraft !== null) {
                nextInput.value = prevDraft;
                this.autoGrowTextarea(nextInput);
                this.updateSendButton();
            }

            if (this._pendingScrollBottom) {
                this._pendingScrollBottom = false;
                const sc = this.container.querySelector("#cp-chat-scroll");
                if (sc) sc.scrollTop = sc.scrollHeight;
            }
        },

        renderSidebar() {
            const s = this.state;
            const navItems = [
                { key: "chat", label: "Nový chat", icon: '<span class="cp-nav-plus-badge">' + ICONS.plusSmall + "</span>", active: s.activeNav === "chat" && !s.selectedAgentId && !s.activeChatId },
                { key: "search", label: "Vyhledávání", icon: ICONS.search, active: s.activeNav === "search" },
                { key: "library", label: "Knihovna", icon: ICONS.library, active: s.activeNav === "library" || s.activeNav === "page_editor" },
                { key: "agents", label: "Agenti", icon: ICONS.agents, active: s.agentsMenuOpen || !!s.selectedAgentId, isAgents: true },
                { key: "notebooks", label: "Poznámkové bloky", icon: ICONS.notebook, active: s.activeNav === "notebooks" }
            ];

            return (
                '<aside class="cp-sidebar ' + (s.sidebarCollapsed ? "collapsed" : "") + '">' +
                    '<div class="cp-sidebar-header">' +
                        '<div class="cp-brand" id="cp-brand-home" title="Microsoft 365 Copilot">Copilot</div>' +
                        '<div class="cp-header-actions">' +
                            '<button class="cp-icon-btn ' + (s.waffleOpen ? "active" : "") + '" id="cp-waffle-btn" title="Aplikace Microsoft 365">' + ICONS.waffle + '</button>' +
                            '<button class="cp-icon-btn ' + (s.tasksOpen ? "active" : "") + '" id="cp-tasks-btn" title="Úkoly a tipy">' + ICONS.tasks + '</button>' +
                            '<button class="cp-icon-btn" id="cp-collapse-btn" title="Sbalit panel">' + ICONS.panel + '</button>' +
                        '</div>' +
                    '</div>' +

                    '<nav class="cp-sidebar-nav">' +
                        navItems.map(item =>
                            '<div class="cp-nav-item ' + (item.active ? "active" : "") + '" ' +
                                (item.isAgents ? 'id="cp-agents-btn"' : 'data-cp-nav="' + item.key + '"') + '>' +
                                '<span class="cp-nav-icon">' + item.icon + '</span>' +
                                '<span>' + escapeHtml(item.label) + '</span>' +
                            '</div>'
                        ).join("") +
                    '</nav>' +

                    '<div class="cp-sidebar-scroll">' +
                        '<div class="cp-section-header" id="cp-toggle-pinned">' +
                            '<span>Připnuto</span>' +
                            '<span class="cp-section-chevron ' + (s.pinnedCollapsed ? "collapsed" : "") + '">' + ICONS.chevronDown + '</span>' +
                        '</div>' +
                        (s.pinnedCollapsed ? "" : s.pinnedItems.map(pin => {
                            let avatarHtml;
                            if (pin.kind === "agent") {
                                const ag = s.agentsList.find(a => a.id === pin.agentId);
                                avatarHtml = ag ? renderAgentBadge(ag, 18) : '<span class="cp-pin-avatar" style="background:#0f6cbd;">A</span>';
                            } else {
                                avatarHtml = '<span class="cp-pin-avatar" style="background:' + escapeHtml(pin.color || "#6264a7") + ';">' + escapeHtml(pin.abbr || pin.title.slice(0, 2).toUpperCase()) + '</span>';
                            }
                            return (
                                '<div class="cp-sidebar-item ' + (s.activeChatId === pin.id ? "active" : "") + '" data-cp-pin="' + escapeHtml(pin.id) + '">' +
                                    avatarHtml +
                                    '<span class="cp-sidebar-item-text">' + escapeHtml(pin.title) + '</span>' +
                                '</div>'
                            );
                        }).join("")) +

                        '<div class="cp-section-header" id="cp-toggle-chats" style="margin-top:8px;">' +
                            '<span>Chaty</span>' +
                            '<span class="cp-section-chevron ' + (s.chatsCollapsed ? "collapsed" : "") + '">' + ICONS.chevronDown + '</span>' +
                        '</div>' +
                        (s.chatsCollapsed ? "" : s.chats.map(ch =>
                            '<div class="cp-sidebar-item ' + (s.activeChatId === ch.id ? "active" : "") + '" data-cp-chat="' + escapeHtml(ch.id) + '" title="' + escapeHtml(ch.title) + '">' +
                                '<span class="cp-sidebar-item-text">' + escapeHtml(ch.title) + '</span>' +
                            '</div>'
                        ).join("")) +
                    '</div>' +

                    '<div class="cp-sidebar-footer">' +
                        '<div class="cp-profile-row">' +
                            '<div class="cp-avatar">JT</div>' +
                            '<div class="cp-profile-meta">' +
                                '<div class="cp-profile-top">' +
                                    '<span class="cp-work-badge">Práce</span>' +
                                    '<span class="cp-profile-name">Jana</span>' +
                                '</div>' +
                                '<div class="cp-profile-plan">Copilot Chat (Basic)</div>' +
                            '</div>' +
                            '<button class="cp-icon-btn" id="cp-settings-btn" title="Nastavení">' + ICONS.settings + '</button>' +
                        '</div>' +
                        '<button class="cp-upgrade-btn" id="cp-upgrade-btn">Upgradovat</button>' +
                    '</div>' +
                '</aside>'
            );
        },

        renderTopbar() {
            const s = this.state;
            const showChatControls = s.activeNav === "chat";
            return (
                '<header class="cp-topbar">' +
                    '<div class="cp-topbar-left">' +
                        (s.sidebarCollapsed ? '<button class="cp-icon-btn" id="cp-expand-btn" title="Rozbalit panel">' + ICONS.panel + '</button>' : "") +
                        (showChatControls ? (
                            '<button class="cp-model-btn" id="cp-model-btn">' +
                                '<span>' + escapeHtml(this.getModelLabel()) + '</span>' +
                                ICONS.chevronDown +
                            '</button>' +
                            '<div class="cp-scope-toggle" title="Zdroj dat pro odpověď">' +
                                '<button class="cp-scope-btn ' + (s.scope === "work" ? "active" : "") + '" data-cp-scope="work">Práce</button>' +
                                '<button class="cp-scope-btn ' + (s.scope === "web" ? "active" : "") + '" data-cp-scope="web">Web</button>' +
                            '</div>'
                        ) : "") +
                        (s.tempChat && showChatControls ? '<span class="cp-temp-banner">' + ICONS.tempChat + '<span>Dočasný chat</span></span>' : "") +
                    '</div>' +
                    '<div class="cp-topbar-right">' +
                        (showChatControls ? (
                            '<span class="cp-edp-shield" data-tooltip="Enterprise Data Protection: Data zůstávají chráněna v organizaci." aria-label="Enterprise Data Protection">' + ICONS.shield + '</span>' +
                            '<button class="cp-icon-btn ' + (s.tempChat ? "active" : "") + '" id="cp-temp-btn" title="' + (s.tempChat ? "Vypnout dočasný chat" : "Dočasný chat (neukládá historii)") + '">' + ICONS.tempChat + '</button>'
                        ) : "") +
                        '<button class="cp-icon-btn ' + (s.topbarMenuOpen ? "active" : "") + '" id="cp-topbar-more-btn" title="Další možnosti">' + ICONS.more + '</button>' +
                    '</div>' +
                    (s.modelMenuOpen ? this.renderModelMenu() : "") +
                    (s.topbarMenuOpen ? this.renderTopbarMenu() : "") +
                '</header>'
            );
        },

        renderModelMenu() {
            const s = this.state;
            return (
                '<div class="cp-popup-menu cp-model-menu">' +
                    MODEL_DEFS.map(m =>
                        '<div class="cp-popup-row" data-cp-model="' + m.id + '">' +
                            '<div style="flex:1;min-width:0;">' +
                                '<div style="font-weight:500;">' + escapeHtml(m.label) + '</div>' +
                                '<div class="cp-popup-row-meta">' + escapeHtml(m.desc) + '</div>' +
                            '</div>' +
                            (s.model === m.id ? '<span class="cp-popup-subcheck">' + ICONS.check + '</span>' : "") +
                        '</div>'
                    ).join("") +
                '</div>'
            );
        },

        renderTopbarMenu() {
            return (
                '<div class="cp-popup-menu cp-topbar-menu">' +
                    '<div class="cp-popup-row" data-cp-topact="export"><span class="cp-popup-icon">' + ICONS.export + '</span><span class="cp-popup-row-label">Exportovat konverzaci</span></div>' +
                    '<div class="cp-popup-row" data-cp-topact="clear"><span class="cp-popup-icon">' + ICONS.trash + '</span><span class="cp-popup-row-label">Vymazat chat</span></div>' +
                    '<div class="cp-popup-sep"></div>' +
                    '<div class="cp-popup-row" data-cp-topact="shortcuts"><span class="cp-popup-icon">' + ICONS.spark + '</span><span class="cp-popup-row-label">Klávesové zkratky</span></div>' +
                    '<div class="cp-popup-row" data-cp-topact="about"><span class="cp-popup-icon">' + ICONS.shield + '</span><span class="cp-popup-row-label">O Copilotovi</span></div>' +
                '</div>'
            );
        },

        renderWaffleMenu() {
            const apps = ["Outlook", "Teams", "OneDrive", "Word", "Excel", "PowerPoint"];
            return (
                '<div class="cp-popup-menu cp-waffle-menu">' +
                    '<div class="cp-autocomplete-head">Microsoft 365 aplikace</div>' +
                    apps.map(name =>
                        '<div class="cp-popup-row" data-cp-waffle-app="' + escapeHtml(name) + '">' +
                            '<span class="cp-popup-icon">' + ICONS.grid + '</span>' +
                            '<span class="cp-popup-row-label">' + escapeHtml(name) + '</span>' +
                        '</div>'
                    ).join("") +
                '</div>'
            );
        },

        renderTasksMenu() {
            const hint = this.mission && this.mission.hint ? this.mission.hint : "Tip: Napiš / pro rychlé připojení souboru nebo @ pro výběr agenta.";
            return (
                '<div class="cp-popup-menu cp-tasks-menu">' +
                    '<div class="cp-autocomplete-head">Nápověda k aktuálnímu úkolu</div>' +
                    '<div style="padding:4px 10px 8px;font-size:12.5px;color:#424242;line-height:1.45;">' + escapeHtml(hint) + '</div>' +
                '</div>'
            );
        },

        renderAgentsFlyout() {
            const s = this.state;
            return (
                '<div class="cp-popup-menu cp-agents-flyout" id="cp-agents-flyout">' +
                    s.agentsList.map(ag =>
                        '<div class="cp-popup-row" data-cp-agent="' + escapeHtml(ag.id) + '" title="' + escapeHtml(ag.description || "") + '">' +
                            renderAgentBadge(ag, 20) +
                            '<span class="cp-popup-row-label">' + escapeHtml(ag.name) + '</span>' +
                            (s.selectedAgentId === ag.id ? '<span class="cp-popup-subcheck">' + ICONS.check + '</span>' : "") +
                        '</div>'
                    ).join("") +
                    '<div class="cp-popup-sep"></div>' +
                    '<div class="cp-popup-row" data-cp-action="new_agent">' +
                        '<span class="cp-popup-icon">' + ICONS.newAgent + '</span>' +
                        '<span class="cp-popup-row-label">Nový agent</span>' +
                    '</div>' +
                    '<div class="cp-popup-row" data-cp-action="more_agents">' +
                        '<span class="cp-popup-icon">' + ICONS.agents + '</span>' +
                        '<span class="cp-popup-row-label">Další agenti</span>' +
                    '</div>' +
                '</div>'
            );
        },

        renderPlusMenu() {
            const s = this.state;
            return (
                '<div class="cp-popup-menu cp-plus-menu" id="cp-plus-menu">' +
                    '<div class="cp-popup-row focused" data-cp-action="add_content">' +
                        '<span class="cp-popup-icon">' + ICONS.clip + '</span>' +
                        '<span class="cp-popup-row-label">Přidat obsah</span>' +
                    '</div>' +
                    '<div class="cp-popup-row" data-cp-action="upload">' +
                        '<span class="cp-popup-icon">' + ICONS.upload + '</span>' +
                        '<span class="cp-popup-row-label">Nahrát obrázky a soubory</span>' +
                    '</div>' +
                    '<div class="cp-popup-row" data-cp-action="cloud">' +
                        '<span class="cp-popup-icon">' + ICONS.cloud + '</span>' +
                        '<span class="cp-popup-row-label">Připojit cloudové soubory</span>' +
                    '</div>' +
                    '<div class="cp-popup-sep"></div>' +
                    '<div class="cp-popup-row" data-cp-action="options">' +
                        '<span class="cp-popup-icon">' + ICONS.sliders + '</span>' +
                        '<span class="cp-popup-row-label">Přidání možnosti</span>' +
                        '<span class="cp-popup-icon" style="width:14px;">' + (s.addOptionsOpen ? ICONS.chevronDown : ICONS.chevronRight) + '</span>' +
                    '</div>' +
                    (s.addOptionsOpen ? (
                        '<div class="cp-popup-subwrap">' +
                            OPTION_DEFS.map(opt => {
                                const active = s.activeOptions.includes(opt.id);
                                return (
                                    '<div class="cp-popup-row" data-cp-opt="' + opt.id + '">' +
                                        '<span class="cp-popup-row-label">' + escapeHtml(opt.label) + '</span>' +
                                        (active ? '<span class="cp-popup-subcheck">' + ICONS.check + '</span>' : "") +
                                    '</div>'
                                );
                            }).join("") +
                        '</div>'
                    ) : "") +
                    '<div class="cp-popup-row" data-cp-action="agent_chat">' +
                        '<span class="cp-popup-icon">' + ICONS.at + '</span>' +
                        '<span class="cp-popup-row-label">Chatovat s agentem</span>' +
                    '</div>' +
                '</div>'
            );
        },

        renderAutocompleteMenu() {
            const s = this.state;
            if (!s.autocompleteMode) return "";
            const q = (s.autocompleteQuery || "").toLowerCase();

            if (s.autocompleteMode === "slash") {
                const items = SAMPLE_FILES.filter(f => f.name.toLowerCase().includes(q) || f.type.toLowerCase().includes(q));
                return (
                    '<div class="cp-popup-menu cp-autocomplete-menu" id="cp-ac-menu">' +
                        '<div class="cp-autocomplete-head">Soubory k připojení (/)</div>' +
                        (items.length ? items.map(f =>
                            '<div class="cp-popup-row" data-cp-ac-file="' + escapeHtml(f.id) + '">' +
                                '<span class="cp-popup-icon">' + (f.source === "cloud" ? ICONS.cloud : ICONS.doc) + '</span>' +
                                '<div style="flex:1;min-width:0;">' +
                                    '<div class="cp-popup-row-label">' + escapeHtml(f.name) + '</div>' +
                                    '<div class="cp-popup-row-meta">' + escapeHtml(f.meta) + '</div>' +
                                '</div>' +
                            '</div>'
                        ).join("") : '<div class="cp-empty-note" style="padding:10px;">Žádný odpovídající soubor.</div>') +
                    '</div>'
                );
            }

            if (s.autocompleteMode === "at") {
                const items = s.agentsList.filter(a => a.name.toLowerCase().includes(q));
                return (
                    '<div class="cp-popup-menu cp-autocomplete-menu" id="cp-ac-menu">' +
                        '<div class="cp-autocomplete-head">Chatovat s agentem (@)</div>' +
                        (items.length ? items.map(ag =>
                            '<div class="cp-popup-row" data-cp-ac-agent="' + escapeHtml(ag.id) + '">' +
                                renderAgentBadge(ag, 20) +
                                '<div style="flex:1;min-width:0;">' +
                                    '<div class="cp-popup-row-label">' + escapeHtml(ag.name) + '</div>' +
                                    '<div class="cp-popup-row-meta">' + escapeHtml(ag.description || "") + '</div>' +
                                '</div>' +
                            '</div>'
                        ).join("") : '<div class="cp-empty-note" style="padding:10px;">Žádný odpovídající agent.</div>') +
                    '</div>'
                );
            }
            return "";
        },

        renderComposer() {
            const s = this.state;
            const hasChips = s.attachedFiles.length > 0 || s.activeOptions.length > 0;
            const placeholder = s.selectedAgentId
                ? "Zeptejte se agenta " + (this.getSelectedAgent()?.name || "") + "..."
                : "Poslat zprávu Copilotovi";

            return (
                '<div class="cp-input-wrapper">' +
                    (s.addContentMenuOpen ? this.renderPlusMenu() : "") +
                    (s.autocompleteMode ? this.renderAutocompleteMenu() : "") +
                    '<div class="cp-input-container">' +
                        (hasChips ? (
                            '<div class="cp-composer-chips">' +
                                s.attachedFiles.map(f =>
                                    '<span class="cp-attached-chip">' +
                                        (f.source === "cloud" ? ICONS.cloud : ICONS.doc) +
                                        '<span>' + escapeHtml(f.name) + '</span>' +
                                        '<button class="cp-chip-x" data-cp-rm-file="' + escapeHtml(f.id) + '" title="Odebrat soubor">' + ICONS.close + '</button>' +
                                    '</span>'
                                ).join("") +
                                s.activeOptions.map(optId => {
                                    const def = OPTION_DEFS.find(o => o.id === optId);
                                    if (!def) return "";
                                    return (
                                        '<span class="cp-attached-chip option">' +
                                            '<span>' + escapeHtml(def.label) + '</span>' +
                                            '<button class="cp-chip-x" data-cp-rm-opt="' + escapeHtml(optId) + '" title="Odebrat možnost">' + ICONS.close + '</button>' +
                                        '</span>'
                                    );
                                }).join("") +
                            '</div>'
                        ) : "") +
                        '<div class="cp-input-row">' +
                            '<button class="cp-plus-btn ' + (s.addContentMenuOpen ? "open" : "") + '" id="cp-btn-plus" title="Přidat obsah">' + ICONS.plus + '</button>' +
                            '<textarea class="cp-textarea" id="cp-prompt-input" rows="1" placeholder="' + escapeHtml(placeholder) + '"></textarea>' +
                            '<div class="cp-input-tools">' +
                                '<button class="cp-mic-btn ' + (s.isRecording ? "recording" : "") + '" id="cp-btn-mic" title="' + (s.isRecording ? "Zastavit diktování" : "Hlasový vstup") + '">' + ICONS.mic + '</button>' +
                                '<button class="cp-send-btn" id="cp-btn-send" title="Odeslat zprávu">' + ICONS.send + '</button>' +
                            '</div>' +
                        '</div>' +
                    '</div>' +
                '</div>'
            );
        },

        renderQuickChips() {
            const s = this.state;
            return (
                '<div class="cp-chips-row">' +
                    '<button class="cp-chip" data-cp-chip="refine">Upřesnit psaní</button>' +
                    '<button class="cp-chip" data-cp-chip="draft">Koncept obsahu</button>' +
                    '<button class="cp-chip" id="cp-chip-summarize" data-cp-chip="summarize">Shrnout</button>' +
                    '<button class="cp-chip" data-cp-chip="find">Najít obsah</button>' +
                    '<button class="cp-chip-more-btn" id="cp-chip-more" title="Další rychlé akce">' + ICONS.more + '</button>' +
                    (s.moreChipsOpen ? (
                        '<button class="cp-chip" data-cp-chip="data_analysis">Analyzovat data</button>' +
                        '<button class="cp-chip" data-cp-chip="it_error">Najít návod k chybě</button>' +
                        '<button class="cp-chip" data-cp-chip="html_app">Vytvořit HTML aplikaci</button>'
                    ) : "") +
                '</div>'
            );
        },

        renderMessage(msg) {
            if (msg.role === "user") {
                return (
                    '<div class="cp-msg cp-msg-user" data-cp-msgid="' + escapeHtml(msg.id) + '">' +
                        (msg.files && msg.files.length ? (
                            '<div class="cp-msg-user-files">' +
                                msg.files.map(name => '<span class="cp-attached-chip">' + ICONS.doc + '<span>' + escapeHtml(name) + '</span></span>').join("") +
                            '</div>'
                        ) : "") +
                        '<div class="cp-msg-user-bubble">' + escapeHtml(msg.text) + '</div>' +
                    '</div>'
                );
            }

            const agent = msg.agentName ? this.state.agentsList.find(a => a.name === msg.agentName) : null;
            const headIcon = agent ? renderAgentBadge(agent, 18) : ICONS.copilotBadge;
            const headLabel = agent ? agent.name : "Copilot";

            let extraHtml = "";
            if (msg.kind === "warning") {
                return (
                    '<div class="cp-msg cp-msg-assistant" data-cp-msgid="' + escapeHtml(msg.id) + '">' +
                        '<div class="cp-msg-assistant-head">' + headIcon + '<span>' + escapeHtml(headLabel) + '</span></div>' +
                        '<div class="cp-msg-error-card">' + escapeHtml(msg.text) + '</div>' +
                    '</div>'
                );
            }

            if (msg.kind === "data_analysis") {
                extraHtml =
                    '<div class="cp-data-card">' +
                        '<table class="cp-data-table">' +
                            '<thead><tr><th>Měsíc (Q3)</th><th>Prodeje</th><th>Meziměsíční změna</th></tr></thead>' +
                            '<tbody>' +
                                '<tr><td>Červenec</td><td>1 240 000 Kč</td><td class="cp-data-up">+6,4 %</td></tr>' +
                                '<tr><td>Srpen</td><td>1 385 000 Kč</td><td class="cp-data-up">+11,7 %</td></tr>' +
                                '<tr><td>Září</td><td>1 620 000 Kč</td><td class="cp-data-up">+17,0 %</td></tr>' +
                            '</tbody>' +
                        '</table>' +
                        '<svg width="100%" height="74" viewBox="0 0 360 74" preserveAspectRatio="none" aria-label="Trend prodejů">' +
                            '<polyline points="20,58 130,42 240,28 340,12" fill="none" stroke="#0f6cbd" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"/>' +
                            '<circle cx="20" cy="58" r="3.5" fill="#0f6cbd"/>' +
                            '<circle cx="130" cy="42" r="3.5" fill="#0f6cbd"/>' +
                            '<circle cx="240" cy="28" r="3.5" fill="#0f6cbd"/>' +
                            '<circle cx="340" cy="12" r="3.5" fill="#0f6cbd"/>' +
                            '<text x="16" y="72" font-size="10" fill="#616161">Červen</text>' +
                            '<text x="118" y="72" font-size="10" fill="#616161">Červenec</text>' +
                            '<text x="228" y="72" font-size="10" fill="#616161">Srpen</text>' +
                            '<text x="322" y="72" font-size="10" fill="#616161">Září</text>' +
                        '</svg>' +
                    '</div>';
            }

            if (msg.htmlCode) {
                extraHtml =
                    '<div class="cp-code-box">' +
                        '<div class="cp-code-head">' +
                            '<span>HTML · evidence-navstev.html</span>' +
                            '<div class="cp-code-actions">' +
                                '<button class="cp-code-btn" data-cp-copy-code="' + escapeHtml(msg.id) + '">' + ICONS.copy + '<span>Kopírovat</span></button>' +
                                '<button class="cp-code-btn primary" data-cp-preview-html="' + escapeHtml(msg.id) + '">' + ICONS.play + '<span>Živý náhled</span></button>' +
                            '</div>' +
                        '</div>' +
                        '<pre class="cp-code-pre"><code>' + highlightHtml(msg.htmlCode) + '</code></pre>' +
                    '</div>';
            }

            const bodyParagraphs = escapeHtml(msg.text).split("\n").map(line => {
                if (!line.trim()) return "";
                return "<p>" + line + "</p>";
            }).join("");

            return (
                '<div class="cp-msg cp-msg-assistant" data-cp-msgid="' + escapeHtml(msg.id) + '">' +
                    '<div class="cp-msg-assistant-head">' + headIcon + '<span>' + escapeHtml(headLabel) + '</span></div>' +
                    '<div class="cp-msg-assistant-body">' + bodyParagraphs + extraHtml + '</div>' +
                    '<div class="cp-msg-actions">' +
                        '<button class="cp-msg-act-btn" data-cp-msgact="copy" data-cp-target="' + escapeHtml(msg.id) + '" title="Kopírovat">' + ICONS.copy + '<span>Kopírovat</span></button>' +
                        '<button class="cp-msg-act-btn" data-cp-msgact="page" data-cp-target="' + escapeHtml(msg.id) + '" title="Upravit na stránce">' + ICONS.edit + '<span>Na stránku</span></button>' +
                        '<button class="cp-msg-act-btn" data-cp-msgact="export" data-cp-target="' + escapeHtml(msg.id) + '" title="Exportovat">' + ICONS.export + '<span>Exportovat</span></button>' +
                        '<button class="cp-msg-act-btn" data-cp-msgact="regen" data-cp-target="' + escapeHtml(msg.id) + '" title="Znovu vygenerovat">' + ICONS.refresh + '<span>Znovu</span></button>' +
                    '</div>' +
                '</div>'
            );
        },

        renderChatCanvas() {
            const s = this.state;
            const agent = this.getSelectedAgent();

            if (s.messages.length === 0) {
                return (
                    '<main class="cp-main-canvas">' +
                        '<div class="cp-chat-empty">' +
                            '<div class="cp-empty-inner">' +
                                '<h1 class="cp-greeting">' +
                                    (agent ? '<span class="cp-greeting-agent-badge">' + renderAgentBadge(agent, 32) + '</span><span>' + escapeHtml(agent.name) + '</span>' : "S čím vám můžu pomoci?") +
                                '</h1>' +
                                (agent ? (
                                    '<div class="cp-agent-subnote">' +
                                        '<span>' + escapeHtml(agent.description || "Specializovaný podnikový agent") + '</span>' +
                                        '<button class="cp-link-btn" id="cp-clear-agent">Zpět na obecný chat</button>' +
                                    '</div>'
                                ) : "") +
                                this.renderComposer() +
                                this.renderQuickChips() +
                            '</div>' +
                        '</div>' +
                    '</main>'
                );
            }

            return (
                '<main class="cp-main-canvas">' +
                    '<div class="cp-chat-scroll" id="cp-chat-scroll">' +
                        '<div class="cp-chat-thread">' +
                            (agent ? (
                                '<div class="cp-active-agent-banner">' +
                                    renderAgentBadge(agent, 22) +
                                    '<span style="font-weight:600;">' + escapeHtml(agent.name) + '</span>' +
                                    '<span style="color:#616161;font-size:12px;">' + escapeHtml(agent.description || "") + '</span>' +
                                    '<button class="cp-link-btn" id="cp-clear-agent" style="margin-left:auto;">Ukončit</button>' +
                                '</div>'
                            ) : "") +
                            s.messages.map(m => this.renderMessage(m)).join("") +
                        '</div>' +
                    '</div>' +
                    '<div class="cp-composer-dock">' +
                        '<div class="cp-composer-dock-inner">' +
                            this.renderComposer() +
                            '<div class="cp-disclaimer">Obsah generovaný pomocí AI může obsahovat chyby. Vždy si ověřte důležité údaje.</div>' +
                        '</div>' +
                    '</div>' +
                '</main>'
            );
        },

        renderLibrary() {
            const s = this.state;
            const tabs = [
                ["all", "Vše"],
                ["images", "Obrázky"],
                ["pages", "Stránky"],
                ["templates", "Šablony promptů"]
            ];

            const q = s.libSearchQuery.trim().toLowerCase();
            let contentHtml = "";

            if (s.libFilter === "templates") {
                const tpls = s.promptTemplates.filter(t => !q || t.title.toLowerCase().includes(q) || t.text.toLowerCase().includes(q));
                contentHtml = tpls.length ? (
                    '<div class="cp-lib-grid">' +
                        tpls.map(t =>
                            '<div class="cp-lib-card cp-lib-card-template" data-cp-template="' + escapeHtml(t.id) + '">' +
                                '<div class="cp-lib-card-head">' +
                                    '<span class="cp-page-badge">' + ICONS.spark + '</span>' +
                                    '<div class="cp-lib-card-title">' + escapeHtml(t.title) + '</div>' +
                                '</div>' +
                                '<div class="cp-lib-template-text">' + escapeHtml(t.text) + '</div>' +
                                '<div class="cp-lib-card-foot">Kliknutím vložíte šablonu do chatu</div>' +
                            '</div>'
                        ).join("") +
                    '</div>'
                ) : '<div class="cp-empty-note">Žádné odpovídající šablony promptů.</div>';
            } else {
                const items = s.libraryItems.filter(it => {
                    if (s.libFilter === "images" && it.kind !== "image") return false;
                    if (s.libFilter === "pages" && it.kind !== "page") return false;
                    if (s.libCloudOnly && !it.cloud) return false;
                    if (q && !it.title.toLowerCase().includes(q)) return false;
                    return true;
                });

                if (!items.length) {
                    contentHtml = '<div class="cp-empty-note">Žádné položky neodpovídají zvolenému filtru.</div>';
                } else if (s.libViewMode === "list") {
                    contentHtml =
                        '<div class="cp-lib-list">' +
                            items.map(it =>
                                '<div class="cp-lib-list-row" data-cp-libitem="' + escapeHtml(it.id) + '">' +
                                    '<span class="cp-page-badge">' + (it.kind === "image" ? ICONS.image : ICONS.pageIcon) + '</span>' +
                                    '<span class="cp-lib-list-title">' + escapeHtml(it.title) + '</span>' +
                                    '<span class="cp-lib-list-meta">' + (it.kind === "image" ? "Obrázek" : "Stránka Copilot") + (it.cloud ? " · Cloud" : "") + '</span>' +
                                '</div>'
                            ).join("") +
                        '</div>';
                } else {
                    contentHtml =
                        '<div class="cp-lib-grid">' +
                            items.map(it => {
                                if (it.kind === "image") {
                                    return (
                                        '<div class="cp-lib-card cp-lib-card-image" data-cp-libitem="' + escapeHtml(it.id) + '" style="background:' + escapeHtml(it.bg || "#efefef") + ';">' +
                                            '<div class="cp-lib-img-thumb">' +
                                                ICONS.image +
                                                '<span class="cp-lib-img-caption">' + escapeHtml(it.title) + '</span>' +
                                            '</div>' +
                                        '</div>'
                                    );
                                }
                                return (
                                    '<div class="cp-lib-card" data-cp-libitem="' + escapeHtml(it.id) + '">' +
                                        '<div class="cp-lib-card-head">' +
                                            '<span class="cp-page-badge">' + ICONS.pageIcon + '</span>' +
                                            '<div class="cp-lib-card-title">' + escapeHtml(it.title) + '</div>' +
                                        '</div>' +
                                        (it.preview ? (
                                            '<div class="cp-wireframe">' +
                                                '<span class="cp-wireframe-dot"></span>' +
                                                '<span class="cp-wireframe-line" style="width:45%;"></span>' +
                                                '<span class="cp-wireframe-line" style="width:82%;"></span>' +
                                                '<span class="cp-wireframe-line" style="width:74%;"></span>' +
                                                '<span class="cp-wireframe-line" style="width:58%;"></span>' +
                                            '</div>' +
                                            '<div class="cp-lib-card-foot">Obsah generovaný pomocí AI může být neúplný.</div>'
                                        ) : "") +
                                    '</div>'
                                );
                            }).join("") +
                        '</div>';
                }
            }

            return (
                '<main class="cp-library-view">' +
                    '<div class="cp-lib-header">' +
                        '<h1 class="cp-lib-title">Knihovna</h1>' +
                        '<button class="cp-create-btn" id="cp-lib-create-btn">' + ICONS.plusSmall + '<span>Vytvořit</span></button>' +
                    '</div>' +
                    '<div class="cp-lib-toolbar">' +
                        '<div class="cp-lib-filters">' +
                            tabs.map(([key, label]) =>
                                '<button class="cp-lib-pill ' + (s.libFilter === key ? "active" : "") + '" data-cp-libtab="' + key + '">' + escapeHtml(label) + '</button>'
                            ).join("") +
                            '<span class="cp-toolbar-sep"></span>' +
                            '<button class="cp-icon-btn ' + (s.libCloudOnly ? "active" : "") + '" id="cp-lib-cloud-btn" title="Pouze cloudové položky">' + ICONS.cloud + '</button>' +
                        '</div>' +
                        '<div class="cp-lib-right-tools">' +
                            (s.libSearchOpen ? '<input class="cp-lib-search-box" id="cp-lib-search-input" type="text" placeholder="Hledat v knihovně..." value="' + escapeHtml(s.libSearchQuery) + '">' : "") +
                            '<button class="cp-icon-btn ' + (s.libSearchOpen ? "active" : "") + '" id="cp-lib-search-toggle" title="Hledat v knihovně">' + ICONS.search + '</button>' +
                            '<div class="cp-view-toggle">' +
                                '<button class="cp-view-btn ' + (s.libViewMode === "grid" ? "active" : "") + '" data-cp-libview="grid" title="Mřížka">' + ICONS.grid + '</button>' +
                                '<button class="cp-view-btn ' + (s.libViewMode === "list" ? "active" : "") + '" data-cp-libview="list" title="Seznam">' + ICONS.list + '</button>' +
                            '</div>' +
                        '</div>' +
                    '</div>' +
                    contentHtml +
                '</main>'
            );
        },

        renderPageEditor(page) {
            return (
                '<main class="cp-subpage-view">' +
                    '<div class="cp-subpage-inner">' +
                        '<div class="cp-editor-toolbar">' +
                            '<button class="cp-btn" id="cp-editor-back">' + ICONS.back + '<span>Zpět do knihovny</span></button>' +
                            '<div style="display:flex;gap:8px;align-items:center;">' +
                                '<button class="cp-btn" id="cp-editor-copy">' + ICONS.link + '<span>Kopírovat odkaz</span></button>' +
                                '<button class="cp-btn" id="cp-editor-delete">' + ICONS.trash + '<span>Odstranit</span></button>' +
                                '<button class="cp-btn primary" id="cp-editor-save">' + ICONS.check + '<span>Uložit</span></button>' +
                            '</div>' +
                        '</div>' +
                        '<div style="display:flex;align-items:center;gap:8px;margin-bottom:8px;color:#616161;font-size:12px;">' +
                            '<span class="cp-page-badge">' + ICONS.pageIcon + '</span><span>Stránka Copilot (upravitelné plátno)</span>' +
                        '</div>' +
                        '<input class="cp-editor-title" id="cp-editor-title" type="text" value="' + escapeHtml(page.title) + '">' +
                        '<textarea class="cp-editor-body" id="cp-editor-body">' + escapeHtml(page.content || "") + '</textarea>' +
                    '</div>' +
                '</main>'
            );
        },

        renderSearch() {
            const s = this.state;
            const q = s.searchQuery.trim().toLowerCase();
            const chatMatches = s.chats.filter(c => !q || c.title.toLowerCase().includes(q));
            const pinMatches = s.pinnedItems.filter(p => !q || p.title.toLowerCase().includes(q));

            return (
                '<main class="cp-subpage-view">' +
                    '<div class="cp-subpage-inner">' +
                        '<h1 class="cp-lib-title" style="margin-bottom:16px;">Vyhledávání</h1>' +
                        '<div class="cp-search-input-wrap">' +
                            '<span style="color:#616161;display:inline-flex;">' + ICONS.search + '</span>' +
                            '<input class="cp-search-input" id="cp-search-input" type="text" placeholder="Hledat v chatech a připnutých položkách..." value="' + escapeHtml(s.searchQuery) + '">' +
                        '</div>' +
                        '<div id="cp-search-results">' +
                            this.renderSearchResultsHtml(pinMatches, chatMatches) +
                        '</div>' +
                    '</div>' +
                '</main>'
            );
        },

        renderSearchResultsHtml(pins, chats) {
            const combined = pins.map(p => (
                '<div class="cp-result-row" data-cp-pin="' + escapeHtml(p.id) + '">' +
                    '<span class="cp-popup-icon">' + ICONS.pin + '</span>' +
                    '<span style="flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">' + escapeHtml(p.title) + '</span>' +
                    '<span class="cp-popup-row-meta">Připnuto</span>' +
                '</div>'
            )).concat(chats.map(c => (
                '<div class="cp-result-row" data-cp-chat="' + escapeHtml(c.id) + '">' +
                    '<span class="cp-popup-icon">' + ICONS.copilotBadge + '</span>' +
                    '<span style="flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">' + escapeHtml(c.title) + '</span>' +
                    '<span class="cp-popup-row-meta">Chat</span>' +
                '</div>'
            )));
            return combined.length ? combined.join("") : '<div class="cp-empty-note">Nic nenalezeno.</div>';
        },

        renderNotebooks() {
            const s = this.state;
            return (
                '<main class="cp-subpage-view">' +
                    '<div class="cp-subpage-inner">' +
                        '<div class="cp-lib-header">' +
                            '<h1 class="cp-lib-title">Poznámkové bloky</h1>' +
                            '<button class="cp-create-btn" id="cp-nb-new-btn">' + ICONS.plusSmall + '<span>Nový blok</span></button>' +
                        '</div>' +
                        '<div class="cp-nb-grid">' +
                            s.notebooks.map(nb =>
                                '<div class="cp-nb-card" data-cp-notebook="' + escapeHtml(nb.id) + '">' +
                                    '<div style="display:flex;align-items:center;gap:10px;">' +
                                        '<span class="cp-page-badge">' + ICONS.notebook + '</span>' +
                                        '<strong style="font-size:13.5px;">' + escapeHtml(nb.title) + '</strong>' +
                                    '</div>' +
                                    '<div style="font-size:12px;color:#616161;">' + nb.notesCount + ' stránek · Upraveno: ' + escapeHtml(nb.updated) + '</div>' +
                                '</div>'
                            ).join("") +
                        '</div>' +
                    '</div>' +
                '</main>'
            );
        },

        renderContextMenu() {
            const cm = this.state.ctxMenu;
            if (!cm) return "";
            const estW = 210;
            const estH = cm.items.reduce((acc, it) => acc + (it.sep ? 9 : 32), 12);
            const left = Math.max(8, Math.min(cm.x, window.innerWidth - estW - 8));
            const top = Math.max(8, Math.min(cm.y, window.innerHeight - estH - 8));

            return (
                '<div class="cp-ctx-menu" id="cp-ctx-menu" style="left:' + left + "px;top:" + top + 'px;">' +
                    cm.items.map((it, idx) => {
                        if (it.sep) return '<div class="cp-ctx-sep"></div>';
                        return (
                            '<div class="cp-ctx-item ' + (it.danger ? "danger" : "") + '" data-cp-ctx-idx="' + idx + '">' +
                                '<span style="display:inline-flex;width:16px;justify-content:center;">' + (it.icon || "") + '</span>' +
                                '<span>' + escapeHtml(it.label) + '</span>' +
                            '</div>'
                        );
                    }).join("") +
                '</div>'
            );
        },

        renderModal() {
            const m = this.state.modal;
            if (!m) return "";

            if (m.type === "agent_builder") {
                const chosenColor = m.color || AGENT_COLORS[0];
                return (
                    '<div class="cp-modal-overlay" id="cp-modal-bg">' +
                        '<div class="cp-modal" role="dialog" aria-label="Nový agent">' +
                            '<div class="cp-modal-head"><span>Vytvořit nového agenta</span><button class="cp-icon-btn" data-cp-modal-close="1">' + ICONS.close + '</button></div>' +
                            '<div class="cp-modal-body">' +
                                '<label class="cp-field-label">Název agenta<input class="cp-input" id="cp-ag-name" type="text" placeholder="např. Pomocník pro onboarding" value="' + escapeHtml(m.name || "") + '"></label>' +
                                '<label class="cp-field-label">Popis<input class="cp-input" id="cp-ag-desc" type="text" placeholder="S čím agent pomáhá vašemu týmu?" value="' + escapeHtml(m.desc || "") + '"></label>' +
                                '<label class="cp-field-label">Instrukce chování<textarea class="cp-field-textarea" id="cp-ag-inst" rows="3" placeholder="Odpovídej stručně česky podle interních směrnic...">' + escapeHtml(m.inst || "") + '</textarea></label>' +
                                '<label style="display:flex;align-items:center;gap:8px;font-size:13px;color:#242424;cursor:pointer;">' +
                                    '<input type="checkbox" id="cp-ag-knowledge" checked> Použít interní dokumenty ze SharePointu jako zdroj znalostí' +
                                '</label>' +
                                '<div class="cp-field-label">Barva ikony<div class="cp-color-row">' +
                                    AGENT_COLORS.map(col => '<button type="button" class="cp-color-swatch ' + (chosenColor === col ? "active" : "") + '" data-cp-ag-color="' + col + '" style="background:' + col + ';"></button>').join("") +
                                '</div></div>' +
                            '</div>' +
                            '<div class="cp-modal-foot">' +
                                '<button class="cp-btn" data-cp-modal-close="1">Zrušit</button>' +
                                '<button class="cp-btn primary" id="cp-ag-submit">Vytvořit agenta</button>' +
                            '</div>' +
                        '</div>' +
                    '</div>'
                );
            }

            if (m.type === "agent_store") {
                return (
                    '<div class="cp-modal-overlay" id="cp-modal-bg">' +
                        '<div class="cp-modal wide" role="dialog" aria-label="Obchod s agenty">' +
                            '<div class="cp-modal-head"><span>Další agenti (Katalog)</span><button class="cp-icon-btn" data-cp-modal-close="1">' + ICONS.close + '</button></div>' +
                            '<div class="cp-modal-body">' +
                                '<div class="cp-store-grid">' +
                                    STORE_AGENTS.map(st => {
                                        const added = this.state.agentsList.some(a => a.id === st.id);
                                        return (
                                            '<div class="cp-store-card">' +
                                                '<div class="cp-store-card-head">' + renderAgentBadge(st, 22) + '<span>' + escapeHtml(st.name) + '</span></div>' +
                                                '<div class="cp-store-card-desc">' + escapeHtml(st.description) + '</div>' +
                                                '<button class="cp-btn ' + (added ? "" : "primary") + '" data-cp-store-add="' + escapeHtml(st.id) + '" style="align-self:flex-start;height:30px;">' + (added ? "Spustit" : "Přidat agenta") + '</button>' +
                                            '</div>'
                                        );
                                    }).join("") +
                                '</div>' +
                            '</div>' +
                            '<div class="cp-modal-foot"><button class="cp-btn" data-cp-modal-close="1">Zavřít</button></div>' +
                        '</div>' +
                    '</div>'
                );
            }

            if (m.type === "file_picker") {
                const isCloud = m.source === "cloud";
                const list = m.source === "all" ? SAMPLE_FILES : SAMPLE_FILES.filter(f => f.source === m.source);
                return (
                    '<div class="cp-modal-overlay" id="cp-modal-bg">' +
                        '<div class="cp-modal" role="dialog" aria-label="Připojit soubor">' +
                            '<div class="cp-modal-head"><span>' + (isCloud ? "Připojit cloudové soubory (OneDrive / SharePoint)" : "Nahrát obrázky a soubory") + '</span><button class="cp-icon-btn" data-cp-modal-close="1">' + ICONS.close + '</button></div>' +
                            '<div class="cp-modal-body">' +
                                list.map(f =>
                                    '<div class="cp-picker-row" data-cp-pick-file="' + escapeHtml(f.id) + '">' +
                                        '<span class="cp-popup-icon">' + (f.source === "cloud" ? ICONS.cloud : ICONS.doc) + '</span>' +
                                        '<div style="flex:1;min-width:0;">' +
                                            '<div style="font-weight:500;">' + escapeHtml(f.name) + '</div>' +
                                            '<div class="cp-popup-row-meta">' + escapeHtml(f.meta) + '</div>' +
                                        '</div>' +
                                        '<span class="cp-btn" style="height:28px;font-size:12px;">Připojit</span>' +
                                    '</div>'
                                ).join("") +
                                (!isCloud ? '<label class="cp-btn" style="align-self:flex-start;cursor:pointer;">' + ICONS.upload + '<span>Vybrat soubor z počítače</span><input type="file" id="cp-local-file-input" style="display:none;"></label>' : "") +
                            '</div>' +
                            '<div class="cp-modal-foot"><button class="cp-btn" data-cp-modal-close="1">Zavřít</button></div>' +
                        '</div>' +
                    '</div>'
                );
            }

            if (m.type === "html_preview") {
                return (
                    '<div class="cp-modal-overlay" id="cp-modal-bg">' +
                        '<div class="cp-modal wide" role="dialog" aria-label="Živý náhled HTML">' +
                            '<div class="cp-modal-head"><span>Živý náhled – evidence-navstev.html</span><button class="cp-icon-btn" data-cp-modal-close="1">' + ICONS.close + '</button></div>' +
                            '<div class="cp-modal-body">' +
                                '<iframe class="cp-preview-iframe" sandbox="" srcdoc="' + escapeHtml(m.htmlCode) + '" title="Náhled HTML aplikace"></iframe>' +
                            '</div>' +
                            '<div class="cp-modal-foot"><button class="cp-btn primary" data-cp-modal-close="1">Zavřít náhled</button></div>' +
                        '</div>' +
                    '</div>'
                );
            }

            if (m.type === "image_preview") {
                return (
                    '<div class="cp-modal-overlay" id="cp-modal-bg">' +
                        '<div class="cp-modal" role="dialog" aria-label="Náhled obrázku">' +
                            '<div class="cp-modal-head"><span>' + escapeHtml(m.title) + '</span><button class="cp-icon-btn" data-cp-modal-close="1">' + ICONS.close + '</button></div>' +
                            '<div class="cp-modal-body" style="align-items:center;padding:28px;background:' + escapeHtml(m.bg || "#efefef") + ';">' +
                                '<div style="transform:scale(1.6);color:#555;margin:28px 0;">' + ICONS.image + '</div>' +
                                '<div style="font-size:13px;color:#424242;">Vygenerovaný ukázkový obrázek z Knihovny Microsoft 365 Copilot.</div>' +
                            '</div>' +
                            '<div class="cp-modal-foot"><button class="cp-btn primary" data-cp-modal-close="1">Zavřít</button></div>' +
                        '</div>' +
                    '</div>'
                );
            }

            if (m.type === "rename") {
                return (
                    '<div class="cp-modal-overlay" id="cp-modal-bg">' +
                        '<div class="cp-modal narrow" role="dialog" aria-label="Přejmenovat">' +
                            '<div class="cp-modal-head"><span>' + escapeHtml(m.heading || "Přejmenovat") + '</span><button class="cp-icon-btn" data-cp-modal-close="1">' + ICONS.close + '</button></div>' +
                            '<div class="cp-modal-body">' +
                                '<input class="cp-input" id="cp-rename-input" type="text" value="' + escapeHtml(m.value || "") + '">' +
                            '</div>' +
                            '<div class="cp-modal-foot">' +
                                '<button class="cp-btn" data-cp-modal-close="1">Zrušit</button>' +
                                '<button class="cp-btn primary" id="cp-rename-save">Uložit</button>' +
                            '</div>' +
                        '</div>' +
                    '</div>'
                );
            }

            if (m.type === "settings") {
                return (
                    '<div class="cp-modal-overlay" id="cp-modal-bg">' +
                        '<div class="cp-modal" role="dialog" aria-label="Nastavení Copilot">' +
                            '<div class="cp-modal-head"><span>Nastavení</span><button class="cp-icon-btn" data-cp-modal-close="1">' + ICONS.close + '</button></div>' +
                            '<div class="cp-modal-body">' +
                                '<div style="display:flex;justify-content:space-between;align-items:center;padding:8px 0;border-bottom:1px solid #f0f0f0;"><span>Jazyk rozhraní</span><strong>Čeština</strong></div>' +
                                '<div style="display:flex;justify-content:space-between;align-items:center;padding:8px 0;border-bottom:1px solid #f0f0f0;"><span>Ochrana dat</span><strong style="color:#107c10;">Enterprise Data Protection</strong></div>' +
                                '<div style="display:flex;justify-content:space-between;align-items:center;padding:8px 0;"><span>Vymazat aktuální konverzaci</span><button class="cp-btn" id="cp-settings-clear">Vymazat</button></div>' +
                            '</div>' +
                            '<div class="cp-modal-foot"><button class="cp-btn primary" data-cp-modal-close="1">Hotovo</button></div>' +
                        '</div>' +
                    '</div>'
                );
            }

            if (m.type === "upgrade") {
                return (
                    '<div class="cp-modal-overlay" id="cp-modal-bg">' +
                        '<div class="cp-modal wide" role="dialog" aria-label="Porovnání plánů Copilot">' +
                            '<div class="cp-modal-head"><span>Upgradovat na Microsoft 365 Copilot</span><button class="cp-icon-btn" data-cp-modal-close="1">' + ICONS.close + '</button></div>' +
                            '<div class="cp-modal-body">' +
                                '<div class="cp-upgrade-grid">' +
                                    '<div class="cp-plan-card"><strong>Copilot Chat (Basic)</strong><div style="font-size:12.5px;color:#616161;">Bezpečný chat s webovým groundingem a Enterprise Data Protection.</div><div style="font-size:12px;">• Neomezené dotazy na web<br>• Základní agenti<br>• Knihovna stránek</div></div>' +
                                    '<div class="cp-plan-card highlight"><strong>Microsoft 365 Copilot</strong><div style="font-size:12.5px;color:#0f548c;">Plná integrace s Microsoft Graph, Word, Excel, PowerPoint, Outlook a Teams.</div><div style="font-size:12px;">• Firemní data z e-mailů a souborů<br>• Rekapitulace schůzek v Teams<br>• Vlastní agenti nad SharePointem</div></div>' +
                                '</div>' +
                            '</div>' +
                            '<div class="cp-modal-foot"><button class="cp-btn primary" data-cp-modal-close="1">Rozumím</button></div>' +
                        '</div>' +
                    '</div>'
                );
            }

            return "";
        },

        autoGrowTextarea(el) {
            if (!el) return;
            el.style.height = "auto";
            el.style.height = Math.min(el.scrollHeight, 160) + "px";
        },

        updateSendButton() {
            const inp = this.container?.querySelector("#cp-prompt-input");
            const btn = this.container?.querySelector("#cp-btn-send");
            if (!btn) return;
            const ready = (inp && inp.value.trim().length > 0) || this.state.attachedFiles.length > 0;
            btn.classList.toggle("ready", !!ready);
        },

        attachFile(fileObj) {
            const s = this.state;
            if (!s.attachedFiles.some(f => f.name === fileObj.name)) {
                s.attachedFiles.push({
                    id: fileObj.id || uid("f"),
                    name: fileObj.name,
                    source: fileObj.source || "local"
                });
            }
            s.modal = null;
            s.addContentMenuOpen = false;
            s.autocompleteMode = null;
            s.autocompleteQuery = "";
            s.activeNav = "chat";
            this.render();
            this.emitAction("copilot_upload");
            this.emitInfo("Soubor byl připojen: " + fileObj.name);
        },

        selectAgent(agentId) {
            const s = this.state;
            const ag = s.agentsList.find(a => a.id === agentId);
            if (!ag) return;
            s.selectedAgentId = ag.id;
            s.activeNav = "chat";
            s.activeChatId = null;
            s.messages = [];
            s.agentsMenuOpen = false;
            s.addContentMenuOpen = false;
            s.autocompleteMode = null;
            s.autocompleteQuery = "";
            this.render();
            this.emitAction("copilot_agent");
            this.emitInfo("Spuštěn specializovaný agent: " + ag.name);
        },

        openContextMenu(e, items) {
            e.preventDefault();
            e.stopPropagation();
            this.closeAllPopups();
            this.state.ctxMenu = { x: e.clientX, y: e.clientY, items: items };
            this.render();
        },

        createPageFromText(title, bodyText) {
            const newPage = {
                id: uid("lib"),
                kind: "page",
                title: title || "Nová stránka Copilot",
                preview: true,
                cloud: true,
                content: bodyText || ""
            };
            this.state.libraryItems.unshift(newPage);
            this.state.editingPageId = newPage.id;
            this.state.activeNav = "page_editor";
            this.render();
            this.emitInfo("Vytvořena nová stránka Copilot: " + newPage.title);
        },

        handleChipClick(chipType, label) {
            const s = this.state;
            const responses = {
                refine: "Tady je vylepšená verze textu se srozumitelnou strukturou, jasným tónem a výzvou k akci:\n• Zkraťte úvodní větu na max. 15 slov.\n• Zdůrazněte hlavní přínos pro příjemce.\n• Zakončete konkrétním dalším krokem a termínem.",
                draft: "Předmět: Pozvánka na týmovou schůzku – plán Q4\n\nDobrý den,\nrád(a) bych vás pozval(a) na krátkou týmovou schůzku ve čtvrtek v 10:00 (45 min) v zasedací místnosti A i online v Teams.\nProgram:\n1. Shrnutí výsledků minulého období\n2. Priority na nadcházející měsíc\n3. Diskuze a další kroky\n\nProsím potvrďte svou účast.\nS pozdravem,\nJana Testovací",
                summarize: "Stručné shrnutí klíčových bodů:\n• Cíl porady byl splněn a tým schválil nový harmonogram.\n• IT oddělení zajistí do pátku přístup do sdílené složky.\n• Další kontrolní schůzka proběhne za 14 dní.\n• Zodpovědná osoba: Jana Testovací (Firma Příklad s.r.o.).",
                find: "Nalezené související materiály ve vašem prostředí:\n• Zápis_celofiremní_porada.docx (SharePoint)\n• Prodeje_Q3_2026.xlsx (OneDrive)\n• Souhrn digi učení týmu (Knihovna Copilot)",
                data_analysis: "Analýza prodejů za poslední čtvrtletí (Q3):\n• Celkový obrat dosáhl 4 245 000 Kč (+35 % oproti Q2).\n• Nejsilnější růst byl zaznamenán v září (+17 % meziměsíčně).\n• Doporučení: posílit zásoby nejprodávanějších položek před Q4.",
                it_error: "Postup řešení chyby (např. kód 0x80070005 – Odepřen přístup):\n1. Restartujte aplikaci a zkuste akci spustit jako správce.\n2. Zkontrolujte oprávnění ke složce / účtu Microsoft 365.\n3. Ověřte aktualizace Windows v Nastavení → Windows Update.\n4. Pokud chyba přetrvává, spusťte příkaz sfc /scannow nebo kontaktujte IT podporu.",
                html_app: "Připravil jsem pro vás jednoduchou responzivní HTML stránku s formulářem pro evidenci návštěv. Kliknutím na „Živý náhled“ si ji můžete hned prohlédnout."
            };

            s.messages.push({ id: uid("m"), role: "user", text: "Použít rychlou akci: " + label });
            s.messages.push({
                id: uid("m"),
                role: "assistant",
                text: responses[chipType] || "Zde je vygenerovaný výstup podle vašeho požadavku.",
                kind: chipType === "data_analysis" ? "data_analysis" : "text",
                htmlCode: chipType === "html_app" ? SAMPLE_HTML_APP : null,
                agentName: this.getSelectedAgent()?.name || null,
                chipType: chipType
            });
            this._pendingScrollBottom = true;
            this.render();

            const actionMap = {
                summarize: "copilot_summarize",
                draft: "copilot_generate",
                data_analysis: "copilot_data_analysis",
                it_error: "copilot_it_error",
                html_app: "copilot_html_app"
            };
            if (actionMap[chipType]) {
                this.emitAction(actionMap[chipType]);
            } else {
                this.emitInfo("Rychlý prompt byl vložen do chatu.");
            }
        },

        generateReplyForIntent(intent, val) {
            if (intent === "html_app") {
                return {
                    text: "Zde je kompletní HTML stránka s formulářem pro evidenci návštěv. Můžete si ji zkopírovat nebo rovnou otevřít v živém náhledu.",
                    kind: "text",
                    htmlCode: SAMPLE_HTML_APP
                };
            }
            if (intent === "data_analysis") {
                return {
                    text: "Analyzoval jsem vaše prodejní data za poslední čtvrtletí. Trend je výrazně rostoucí:",
                    kind: "data_analysis"
                };
            }
            if (intent === "it_error") {
                return {
                    text: "Dohledal jsem postup řešení pro uvedenou IT chybu:\n1. Zkontrolujte připojení k firemní síti / VPN a přihlášení k účtu M365.\n2. Vymažte mezipaměť aplikace a restartujte zařízení.\n3. Ověřte oprávnění a dostupné aktualizace systému.\n4. Pokud kód chyby (např. 0x80070005) přetrvává, předejte záznam na Service Desk.",
                    kind: "text"
                };
            }
            if (intent === "generate") {
                return {
                    text: "Zde je připravený koncept na základě vašeho zadání:\n\nPředmět: Pozvánka / Návrh sdělení\n\nDobrý den,\nposílám připravený návrh textu pro váš tým. Můžete ho rovnou upravit nebo přesunout na Stránku Copilot.\n\n• Cíl: jasně shrnout hlavní informaci\n• Termín: dle společné dohody\n• Další krok: potvrdit zpětnou vazbu",
                    kind: "text"
                };
            }
            if (intent === "prompt_craft") {
                return {
                    text: "Skvělé a konkrétní zadání! Obsahuje jasný cíl, kontext i požadovaný formát.\n\nPřipravený výstup pro: \"" + val.slice(0, 72) + (val.length > 72 ? "..." : "") + "\"\n• Přehledná struktura rozdělená do logických bodů\n• Profesionální, srozumitelný tón vhodný pro interní komunikaci\n• Doporučený další krok pro okamžité použití.",
                    kind: "text"
                };
            }
            return {
                text: "Stručné shrnutí vašeho požadavku:\n• Hlavní téma: " + val.slice(0, 80) + (val.length > 80 ? "..." : "") + "\n• Klíčové body jsou vytaženy do přehledného seznamu.\n• Chcete výstup převést na e-mail, tabulku nebo Stránku Copilot?",
                kind: "text"
            };
        },

        sendPrompt() {
            const s = this.state;
            const inp = this.container.querySelector("#cp-prompt-input");
            const val = inp ? inp.value.trim() : "";
            if (!val) return;

            this.stopMic();
            const attachedNames = s.attachedFiles.map(f => f.name);
            const missionId = this.mission ? this.mission.id : null;

            s.messages.push({
                id: uid("m"),
                role: "user",
                text: val,
                files: attachedNames
            });
            s.attachedFiles = [];
            s.autocompleteMode = null;
            s.autocompleteQuery = "";
            if (inp) {
                inp.value = "";
                this.autoGrowTextarea(inp);
            }

            if (!s.tempChat && !s.activeChatId) {
                const chatTitle = val.slice(0, 44) + (val.length > 44 ? "..." : "");
                const newChat = { id: uid("c"), title: chatTitle };
                s.chats.unshift(newChat);
                s.activeChatId = newChat.id;
            }

            // Speciální kontrola délky promptu pro m_copilot_6 (>= 60 znaků)
            if (missionId === "m_copilot_6" && val.length < 60) {
                s.messages.push({
                    id: uid("m"),
                    role: "assistant",
                    kind: "warning",
                    text: "Prompt má pouze " + val.length + " znaků. Zkuste zadání upřesnit alespoň na 60 znaků: uveďte cíl (co chcete vytvořit), kontext (pro koho) a požadovaný formát výstupu.",
                    agentName: this.getSelectedAgent()?.name || null
                });
                this._pendingScrollBottom = true;
                this.render();
                this.emitMistake("Prompt je příliš krátký – zadej alespoň 60 znaků s kontextem, cílem a formátem výstupu.");
                return;
            }

            // Přirozené rozpoznání záměru (regexy přesně podle specifikace)
            const reGenerate = /koncept|napiš|vytvoř.*(text|pozván|e-mail|článek|zpráv)|generuj|připrav.*návrh/i;
            const reData = /analyz|prodej|trend|data|tabulk|čtvrtlet|excel|graf/i;
            const reError = /chyb|error|0x|návod|oprav|nefunguj|přístup|kód/i;
            const reHtmlCore = /html|webov|stránk|formulář|aplikac|evidenc/i;
            const reHtml = /html|webov|stránk|formulář|aplikac|evidenc|kód/i;

            let actionToEmit = null;
            let replyIntent = "summarize";

            if (missionId === "m_copilot_6") {
                actionToEmit = "copilot_prompt_craft";
                replyIntent = reHtmlCore.test(val) ? "html_app" : "prompt_craft";
            } else if (missionId === "m_copilot_10" && reHtml.test(val)) {
                actionToEmit = "copilot_html_app";
                replyIntent = "html_app";
            } else if (missionId === "m_copilot_8" && reError.test(val)) {
                actionToEmit = "copilot_it_error";
                replyIntent = "it_error";
            } else if (missionId === "m_copilot_7" && reData.test(val)) {
                actionToEmit = "copilot_data_analysis";
                replyIntent = "data_analysis";
            } else if (missionId === "m_copilot_4" && reGenerate.test(val)) {
                actionToEmit = "copilot_generate";
                replyIntent = "generate";
            } else if (reHtmlCore.test(val)) {
                actionToEmit = "copilot_html_app";
                replyIntent = "html_app";
            } else if (reError.test(val)) {
                actionToEmit = "copilot_it_error";
                replyIntent = "it_error";
            } else if (reData.test(val)) {
                actionToEmit = "copilot_data_analysis";
                replyIntent = "data_analysis";
            } else if (reGenerate.test(val)) {
                actionToEmit = "copilot_generate";
                replyIntent = "generate";
            } else if (val.length >= 60 && !missionId) {
                actionToEmit = "copilot_prompt_craft";
                replyIntent = "prompt_craft";
            } else if (val.length >= 12) {
                actionToEmit = "copilot_summarize";
                replyIntent = "summarize";
            } else {
                // Krátký dotaz (< 12 znaků) nesplňuje smysluplné zadání pro m_copilot_0
                s.messages.push({
                    id: uid("m"),
                    role: "assistant",
                    text: "Rozumím – upřesněte prosím svůj požadavek (alespoň pár slov) nebo klikněte na některou z rychlých akcí pod polem.",
                    agentName: this.getSelectedAgent()?.name || null
                });
                this._pendingScrollBottom = true;
                this.render();
                return;
            }

            const reply = this.generateReplyForIntent(replyIntent, val);
            s.messages.push({
                id: uid("m"),
                role: "assistant",
                text: reply.text,
                kind: reply.kind,
                htmlCode: reply.htmlCode || null,
                agentName: this.getSelectedAgent()?.name || null,
                sourcePrompt: val,
                intent: replyIntent
            });
            this._pendingScrollBottom = true;
            this.render();

            // VŽDY přesně jedno volání onAction
            if (actionToEmit) {
                this.emitAction(actionToEmit);
            }
        },

        toggleMic() {
            const s = this.state;
            if (s.isRecording) {
                this.stopMic();
                this.render();
                return;
            }

            const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
            if (SR) {
                try {
                    const rec = new SR();
                    rec.lang = "cs-CZ";
                    rec.interimResults = false;
                    rec.maxAlternatives = 1;
                    this._recognition = rec;
                    s.isRecording = true;
                    this.render();

                    rec.onresult = (ev) => {
                        const transcript = ev.results?.[0]?.[0]?.transcript || "";
                        const inp = this.container?.querySelector("#cp-prompt-input");
                        if (inp && transcript) {
                            inp.value = (inp.value ? inp.value + " " : "") + transcript;
                            this.autoGrowTextarea(inp);
                            this.updateSendButton();
                        }
                    };
                    rec.onerror = () => {
                        this.stopMic();
                        this.render();
                        this.emitInfo("Hlasový vstup není dostupný – můžete psát přímo do pole.");
                    };
                    rec.onend = () => {
                        this.stopMic();
                        this.render();
                    };
                    rec.start();
                    return;
                } catch (err) {}
            }

            // Simulovaný diktát jako bezpečný fallback
            s.isRecording = true;
            this.render();
            this._micTimer = setTimeout(() => {
                this._micTimer = null;
                s.isRecording = false;
                this.render();
                const inp = this.container?.querySelector("#cp-prompt-input");
                if (inp) {
                    const demo = "Shrň prosím hlavní body z dnešní porady v pěti bodech.";
                    inp.value = inp.value ? inp.value + " " + demo : demo;
                    this.autoGrowTextarea(inp);
                    this.updateSendButton();
                    inp.focus();
                }
                this.emitInfo("Ukázkový hlasový vstup byl vložen do pole.");
            }, 900);
        },

        exportText(filename, text) {
            try {
                const blob = new Blob([text], { type: "text/plain;charset=utf-8" });
                const url = URL.createObjectURL(blob);
                const a = document.createElement("a");
                a.href = url;
                a.download = filename;
                document.body.appendChild(a);
                a.click();
                a.remove();
                setTimeout(() => URL.revokeObjectURL(url), 500);
            } catch (err) {}
            this.emitInfo("Exportováno jako " + filename);
        },

        copyToClipboard(text, infoMsg) {
            if (navigator.clipboard && typeof navigator.clipboard.writeText === "function") {
                navigator.clipboard.writeText(text).catch(() => {});
            }
            this.emitInfo(infoMsg || "Zkopírováno do schránky.");
        },

        updateAutocompleteFromInput(inp) {
            const s = this.state;
            if (!inp) return;
            const val = inp.value;
            const cursor = inp.selectionStart || val.length;
            const before = val.slice(0, cursor);
            const match = before.match(/(?:^|\s)([/@])([^\s/@]*)$/);

            let nextMode = null;
            let nextQuery = "";
            if (match) {
                nextMode = match[1] === "/" ? "slash" : "at";
                nextQuery = match[2] || "";
            }

            if (nextMode !== s.autocompleteMode || nextQuery !== s.autocompleteQuery) {
                s.autocompleteMode = nextMode;
                s.autocompleteQuery = nextQuery;
                const wrap = this.container.querySelector(".cp-input-wrapper");
                if (wrap) {
                    const oldMenu = wrap.querySelector("#cp-ac-menu");
                    if (oldMenu) oldMenu.remove();
                    if (s.autocompleteMode) {
                        wrap.insertAdjacentHTML("afterbegin", this.renderAutocompleteMenu());
                        this.bindAutocompleteEvents();
                    }
                }
            }
        },

        bindAutocompleteEvents() {
            const c = this.container;
            if (!c) return;
            c.querySelectorAll("[data-cp-ac-file]").forEach(el => {
                el.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const file = SAMPLE_FILES.find(f => f.id === el.getAttribute("data-cp-ac-file"));
                    if (!file) return;
                    const inp = c.querySelector("#cp-prompt-input");
                    if (inp) {
                        inp.value = inp.value.replace(/(?:^|\s)\/[^\s/@]*$/, "").trim();
                    }
                    this.attachFile(file);
                });
            });
            c.querySelectorAll("[data-cp-ac-agent]").forEach(el => {
                el.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const agId = el.getAttribute("data-cp-ac-agent");
                    const inp = c.querySelector("#cp-prompt-input");
                    if (inp) {
                        inp.value = inp.value.replace(/(?:^|\s)@[^\s/@]*$/, "").trim();
                    }
                    this.selectAgent(agId);
                });
            });
        },

        bindEvents() {
            const c = this.container;
            const s = this.state;
            if (!c) return;

            // Sidebar & header
            c.querySelector("#cp-brand-home")?.addEventListener("click", () => {
                s.activeNav = "chat";
                s.activeChatId = null;
                s.selectedAgentId = null;
                s.messages = [];
                this.closeAllPopups();
                this.render();
            });
            c.querySelector("#cp-collapse-btn")?.addEventListener("click", () => {
                s.sidebarCollapsed = true;
                this.closeAllPopups();
                this.render();
            });
            c.querySelector("#cp-expand-btn")?.addEventListener("click", () => {
                s.sidebarCollapsed = false;
                this.render();
            });
            c.querySelector("#cp-waffle-btn")?.addEventListener("click", (e) => {
                e.stopPropagation();
                const open = !s.waffleOpen;
                this.closeAllPopups();
                s.waffleOpen = open;
                this.render();
            });
            c.querySelector("#cp-tasks-btn")?.addEventListener("click", (e) => {
                e.stopPropagation();
                const open = !s.tasksOpen;
                this.closeAllPopups();
                s.tasksOpen = open;
                this.render();
            });
            c.querySelectorAll("[data-cp-waffle-app]").forEach(el => {
                el.addEventListener("click", (e) => {
                    e.stopPropagation();
                    s.waffleOpen = false;
                    this.render();
                    this.emitInfo("Aplikace " + el.getAttribute("data-cp-waffle-app") + " je dostupná v hlavním menu EduArény.");
                });
            });
            c.querySelector("#cp-settings-btn")?.addEventListener("click", () => {
                this.closeAllPopups();
                s.modal = { type: "settings" };
                this.render();
            });
            c.querySelector("#cp-upgrade-btn")?.addEventListener("click", () => {
                this.closeAllPopups();
                s.modal = { type: "upgrade" };
                this.render();
            });

            // Collapse sections
            c.querySelector("#cp-toggle-pinned")?.addEventListener("click", () => {
                s.pinnedCollapsed = !s.pinnedCollapsed;
                this.render();
            });
            c.querySelector("#cp-toggle-chats")?.addEventListener("click", () => {
                s.chatsCollapsed = !s.chatsCollapsed;
                this.render();
            });

            // Primary nav
            c.querySelectorAll("[data-cp-nav]").forEach(item => {
                item.addEventListener("click", () => {
                    const nav = item.getAttribute("data-cp-nav");
                    if (nav === "chat") {
                        s.messages = [];
                        s.activeChatId = null;
                        s.selectedAgentId = null;
                    }
                    s.activeNav = nav;
                    this.closeAllPopups();
                    this.render();
                });
            });

            // Pinned items (click + context menu)
            c.querySelectorAll("[data-cp-pin]").forEach(el => {
                const pinId = el.getAttribute("data-cp-pin");
                el.addEventListener("click", () => {
                    const pin = s.pinnedItems.find(p => p.id === pinId);
                    if (!pin) return;
                    if (pin.kind === "agent" && pin.agentId) {
                        this.selectAgent(pin.agentId);
                        return;
                    }
                    s.activeNav = "chat";
                    s.activeChatId = pin.id;
                    s.selectedAgentId = null;
                    s.messages = [
                        { id: uid("m"), role: "user", text: pin.title },
                        { id: uid("m"), role: "assistant", text: "Ukázková připnutá konverzace k tématu: " + pin.title }
                    ];
                    this.render();
                });
                el.addEventListener("contextmenu", (e) => {
                    const pin = s.pinnedItems.find(p => p.id === pinId);
                    if (!pin) return;
                    this.openContextMenu(e, [
                        { label: "Odepnout", icon: ICONS.pin, onClick: () => {
                            s.pinnedItems = s.pinnedItems.filter(p => p.id !== pin.id);
                            if (pin.kind === "chat") s.chats.unshift({ id: pin.id, title: pin.title });
                            this.render();
                        }},
                        { label: "Přejmenovat", icon: ICONS.edit, onClick: () => {
                            s.modal = { type: "rename", heading: "Přejmenovat chat", value: pin.title, onSave: (nv) => { pin.title = nv; } };
                            this.render();
                        }},
                        { sep: true },
                        { label: "Odstranit", icon: ICONS.trash, danger: true, onClick: () => {
                            s.pinnedItems = s.pinnedItems.filter(p => p.id !== pin.id);
                            if (s.activeChatId === pin.id) { s.activeChatId = null; s.messages = []; }
                            this.render();
                        }}
                    ]);
                });
            });

            // Chat history items (click + context menu)
            c.querySelectorAll("[data-cp-chat]").forEach(el => {
                const chatId = el.getAttribute("data-cp-chat");
                el.addEventListener("click", () => {
                    const ch = s.chats.find(x => x.id === chatId);
                    if (!ch) return;
                    s.activeNav = "chat";
                    s.activeChatId = ch.id;
                    s.selectedAgentId = null;
                    s.messages = [
                        { id: uid("m"), role: "user", text: ch.title },
                        { id: uid("m"), role: "assistant", text: "Ukázková konverzace (fiktivní obsah) k tématu: " + ch.title }
                    ];
                    this.render();
                });
                el.addEventListener("contextmenu", (e) => {
                    const ch = s.chats.find(x => x.id === chatId);
                    if (!ch) return;
                    this.openContextMenu(e, [
                        { label: "Připnout", icon: ICONS.pin, onClick: () => {
                            s.chats = s.chats.filter(x => x.id !== ch.id);
                            s.pinnedItems.push({ id: ch.id, kind: "chat", title: ch.title, color: "#0f6cbd", abbr: ch.title.slice(0, 2).toUpperCase() });
                            this.render();
                        }},
                        { label: "Přejmenovat", icon: ICONS.edit, onClick: () => {
                            s.modal = { type: "rename", heading: "Přejmenovat chat", value: ch.title, onSave: (nv) => { ch.title = nv; } };
                            this.render();
                        }},
                        { sep: true },
                        { label: "Odstranit", icon: ICONS.trash, danger: true, onClick: () => {
                            s.chats = s.chats.filter(x => x.id !== ch.id);
                            if (s.activeChatId === ch.id) { s.activeChatId = null; s.messages = []; }
                            this.render();
                        }}
                    ]);
                });
            });

            // Topbar controls
            c.querySelector("#cp-model-btn")?.addEventListener("click", (e) => {
                e.stopPropagation();
                const open = !s.modelMenuOpen;
                this.closeAllPopups();
                s.modelMenuOpen = open;
                this.render();
            });
            c.querySelectorAll("[data-cp-model]").forEach(el => {
                el.addEventListener("click", (e) => {
                    e.stopPropagation();
                    s.model = el.getAttribute("data-cp-model");
                    s.modelMenuOpen = false;
                    this.render();
                    this.emitInfo("Model přepnut na: " + this.getModelLabel());
                });
            });
            c.querySelectorAll("[data-cp-scope]").forEach(btn => {
                btn.addEventListener("click", () => {
                    s.scope = btn.getAttribute("data-cp-scope");
                    this.render();
                });
            });
            c.querySelector("#cp-temp-btn")?.addEventListener("click", () => {
                s.tempChat = !s.tempChat;
                this.render();
                this.emitInfo(s.tempChat ? "Dočasný chat zapnut – konverzace se neuloží do historie." : "Dočasný chat vypnut.");
            });
            c.querySelector("#cp-topbar-more-btn")?.addEventListener("click", (e) => {
                e.stopPropagation();
                const open = !s.topbarMenuOpen;
                this.closeAllPopups();
                s.topbarMenuOpen = open;
                this.render();
            });
            c.querySelectorAll("[data-cp-topact]").forEach(el => {
                el.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const act = el.getAttribute("data-cp-topact");
                    s.topbarMenuOpen = false;
                    if (act === "clear") {
                        s.messages = [];
                        s.activeChatId = null;
                        this.emitInfo("Konverzace byla vymazána.");
                    } else if (act === "export") {
                        const dump = s.messages.map(m => (m.role === "user" ? "Vy: " : "Copilot: ") + m.text).join("\n\n") || "Prázdná konverzace.";
                        this.exportText("copilot-konverzace.txt", dump);
                    } else if (act === "shortcuts") {
                        this.emitInfo("Enter = odeslat | Shift+Enter = nový řádek | / = soubor | @ = agent | Esc = zavřít menu");
                    } else if (act === "about") {
                        s.modal = { type: "upgrade" };
                    }
                    this.render();
                });
            });

            // Agents flyout
            c.querySelector("#cp-agents-btn")?.addEventListener("click", (e) => {
                e.stopPropagation();
                const open = !s.agentsMenuOpen;
                this.closeAllPopups();
                s.agentsMenuOpen = open;
                this.render();
            });
            c.querySelectorAll("[data-cp-agent]").forEach(el => {
                const agId = el.getAttribute("data-cp-agent");
                el.addEventListener("click", (e) => {
                    e.stopPropagation();
                    this.selectAgent(agId);
                });
                el.addEventListener("contextmenu", (e) => {
                    const ag = s.agentsList.find(a => a.id === agId);
                    if (!ag) return;
                    const isPinned = s.pinnedItems.some(p => p.kind === "agent" && p.agentId === ag.id);
                    this.openContextMenu(e, [
                        { label: "Nový chat", icon: ICONS.plus, onClick: () => this.selectAgent(ag.id) },
                        { label: isPinned ? "Odepnout" : "Připnout", icon: ICONS.pin, onClick: () => {
                            if (isPinned) {
                                s.pinnedItems = s.pinnedItems.filter(p => !(p.kind === "agent" && p.agentId === ag.id));
                            } else {
                                s.pinnedItems.push({ id: "pin_" + ag.id, kind: "agent", agentId: ag.id, title: ag.name });
                            }
                            this.render();
                        }}
                    ]);
                });
            });

            c.querySelector("#cp-clear-agent")?.addEventListener("click", () => {
                s.selectedAgentId = null;
                this.render();
            });

            // '+' menu
            c.querySelector("#cp-btn-plus")?.addEventListener("click", (e) => {
                e.stopPropagation();
                const open = !s.addContentMenuOpen;
                this.closeAllPopups();
                s.addContentMenuOpen = open;
                this.render();
            });

            c.querySelectorAll("[data-cp-action]").forEach(el => {
                el.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const type = el.getAttribute("data-cp-action");
                    if (type === "options") {
                        s.addOptionsOpen = !s.addOptionsOpen;
                        this.render();
                        return;
                    }
                    if (type === "add_content") {
                        s.addContentMenuOpen = false;
                        s.autocompleteMode = "slash";
                        s.autocompleteQuery = "";
                        this.render();
                        const inp = c.querySelector("#cp-prompt-input");
                        if (inp) inp.focus();
                        return;
                    }
                    if (type === "upload") {
                        s.addContentMenuOpen = false;
                        s.modal = { type: "file_picker", source: "local" };
                        this.render();
                        return;
                    }
                    if (type === "cloud") {
                        s.addContentMenuOpen = false;
                        s.modal = { type: "file_picker", source: "cloud" };
                        this.render();
                        return;
                    }
                    if (type === "agent_chat") {
                        s.addContentMenuOpen = false;
                        s.autocompleteMode = "at";
                        s.autocompleteQuery = "";
                        this.render();
                        const inp = c.querySelector("#cp-prompt-input");
                        if (inp) inp.focus();
                        return;
                    }
                    if (type === "new_agent") {
                        s.agentsMenuOpen = false;
                        s.modal = { type: "agent_builder", color: AGENT_COLORS[0] };
                        this.render();
                        return;
                    }
                    if (type === "more_agents") {
                        s.agentsMenuOpen = false;
                        s.modal = { type: "agent_store" };
                        this.render();
                    }
                });
            });

            c.querySelectorAll("[data-cp-opt]").forEach(el => {
                el.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const optId = el.getAttribute("data-cp-opt");
                    if (s.activeOptions.includes(optId)) {
                        s.activeOptions = s.activeOptions.filter(x => x !== optId);
                    } else {
                        s.activeOptions.push(optId);
                    }
                    this.render();
                });
            });

            c.querySelectorAll("[data-cp-rm-file]").forEach(btn => {
                btn.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const fid = btn.getAttribute("data-cp-rm-file");
                    s.attachedFiles = s.attachedFiles.filter(f => f.id !== fid);
                    this.render();
                });
            });
            c.querySelectorAll("[data-cp-rm-opt]").forEach(btn => {
                btn.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const oid = btn.getAttribute("data-cp-rm-opt");
                    s.activeOptions = s.activeOptions.filter(x => x !== oid);
                    this.render();
                });
            });

            this.bindAutocompleteEvents();

            // Composer input
            const promptInp = c.querySelector("#cp-prompt-input");
            if (promptInp) {
                promptInp.addEventListener("input", () => {
                    this.autoGrowTextarea(promptInp);
                    this.updateSendButton();
                    this.updateAutocompleteFromInput(promptInp);
                });
                promptInp.addEventListener("keydown", (e) => {
                    if (e.key === "Enter" && !e.shiftKey) {
                        e.preventDefault();
                        this.sendPrompt();
                    }
                });
            }
            c.querySelector("#cp-btn-send")?.addEventListener("click", () => this.sendPrompt());
            c.querySelector("#cp-btn-mic")?.addEventListener("click", () => this.toggleMic());

            // Quick chips
            c.querySelector("#cp-chip-more")?.addEventListener("click", (e) => {
                e.stopPropagation();
                s.moreChipsOpen = !s.moreChipsOpen;
                this.render();
            });
            c.querySelectorAll("[data-cp-chip]").forEach(chip => {
                chip.addEventListener("click", () => {
                    this.handleChipClick(chip.getAttribute("data-cp-chip"), chip.textContent.trim());
                });
            });

            // Message actions & context menu
            c.querySelectorAll("[data-cp-copy-code]").forEach(btn => {
                btn.addEventListener("click", () => {
                    const msg = s.messages.find(m => m.id === btn.getAttribute("data-cp-copy-code"));
                    if (msg && msg.htmlCode) this.copyToClipboard(msg.htmlCode, "HTML kód zkopírován do schránky.");
                });
            });
            c.querySelectorAll("[data-cp-preview-html]").forEach(btn => {
                btn.addEventListener("click", () => {
                    const msg = s.messages.find(m => m.id === btn.getAttribute("data-cp-preview-html"));
                    if (msg && msg.htmlCode) {
                        s.modal = { type: "html_preview", htmlCode: msg.htmlCode };
                        this.render();
                    }
                });
            });

            const runMsgAction = (act, msg) => {
                if (!msg) return;
                if (act === "copy") {
                    this.copyToClipboard(msg.htmlCode ? msg.text + "\n\n" + msg.htmlCode : msg.text, "Odpověď zkopírována.");
                } else if (act === "page") {
                    this.createPageFromText("Stránka z chatu", msg.text + (msg.htmlCode ? "\n\n" + msg.htmlCode : ""));
                } else if (act === "export") {
                    this.exportText("copilot-odpoved.txt", msg.text + (msg.htmlCode ? "\n\n" + msg.htmlCode : ""));
                } else if (act === "regen") {
                    const reply = this.generateReplyForIntent(msg.intent || msg.chipType || "summarize", msg.sourcePrompt || msg.text);
                    s.messages.push({
                        id: uid("m"),
                        role: "assistant",
                        text: "(Vygenerováno znovu)\n" + reply.text,
                        kind: reply.kind,
                        htmlCode: reply.htmlCode || msg.htmlCode || null,
                        agentName: msg.agentName || null,
                        intent: msg.intent
                    });
                    this._pendingScrollBottom = true;
                    this.render();
                }
            };

            c.querySelectorAll("[data-cp-msgact]").forEach(btn => {
                btn.addEventListener("click", () => {
                    const msg = s.messages.find(m => m.id === btn.getAttribute("data-cp-target"));
                    runMsgAction(btn.getAttribute("data-cp-msgact"), msg);
                });
            });

            c.querySelectorAll("[data-cp-msgid]").forEach(el => {
                el.addEventListener("contextmenu", (e) => {
                    const msg = s.messages.find(m => m.id === el.getAttribute("data-cp-msgid"));
                    if (!msg) return;
                    this.openContextMenu(e, [
                        { label: "Kopírovat", icon: ICONS.copy, onClick: () => runMsgAction("copy", msg) },
                        { label: "Upravit na stránce", icon: ICONS.edit, onClick: () => runMsgAction("page", msg) },
                        { label: "Exportovat", icon: ICONS.export, onClick: () => runMsgAction("export", msg) },
                        ...(msg.role === "assistant" ? [
                            { sep: true },
                            { label: "Znovu vygenerovat", icon: ICONS.refresh, onClick: () => runMsgAction("regen", msg) }
                        ] : [])
                    ]);
                });
            });

            // Library
            c.querySelector("#cp-lib-create-btn")?.addEventListener("click", () => {
                this.createPageFromText("Nová stránka Copilot", "Zapište obsah vaší nové stránky...");
            });
            c.querySelectorAll("[data-cp-libtab]").forEach(tab => {
                tab.addEventListener("click", () => {
                    s.libFilter = tab.getAttribute("data-cp-libtab");
                    this.render();
                    if (s.libFilter === "templates") {
                        this.emitAction("copilot_prompt_library");
                    }
                });
            });
            c.querySelector("#cp-lib-cloud-btn")?.addEventListener("click", () => {
                s.libCloudOnly = !s.libCloudOnly;
                this.render();
            });
            c.querySelector("#cp-lib-search-toggle")?.addEventListener("click", () => {
                s.libSearchOpen = !s.libSearchOpen;
                this.render();
                const box = c.querySelector("#cp-lib-search-input");
                if (box) box.focus();
            });
            c.querySelector("#cp-lib-search-input")?.addEventListener("input", (e) => {
                s.libSearchQuery = e.target.value;
                this.render();
                const box = c.querySelector("#cp-lib-search-input");
                if (box) {
                    box.focus();
                    const len = box.value.length;
                    box.setSelectionRange(len, len);
                }
            });
            c.querySelectorAll("[data-cp-libview]").forEach(btn => {
                btn.addEventListener("click", () => {
                    s.libViewMode = btn.getAttribute("data-cp-libview");
                    this.render();
                });
            });

            c.querySelectorAll("[data-cp-libitem]").forEach(card => {
                const itemId = card.getAttribute("data-cp-libitem");
                const openLibItem = () => {
                    const it = s.libraryItems.find(x => x.id === itemId);
                    if (!it) return;
                    this.emitAction("copilot_library");
                    if (it.kind === "image") {
                        s.modal = { type: "image_preview", title: it.title, bg: it.bg };
                        this.render();
                    } else {
                        s.editingPageId = it.id;
                        s.activeNav = "page_editor";
                        this.render();
                    }
                };
                card.addEventListener("click", openLibItem);
                card.addEventListener("contextmenu", (e) => {
                    const it = s.libraryItems.find(x => x.id === itemId);
                    if (!it) return;
                    this.openContextMenu(e, [
                        { label: "Otevřít", icon: ICONS.doc, onClick: openLibItem },
                        { label: "Přejmenovat", icon: ICONS.edit, onClick: () => {
                            s.modal = { type: "rename", heading: "Přejmenovat položku", value: it.title, onSave: (nv) => { it.title = nv; } };
                            this.render();
                        }},
                        { label: "Kopírovat odkaz", icon: ICONS.link, onClick: () => {
                            this.copyToClipboard("https://m365.cloud.microsoft/library/" + it.id, "Odkaz na položku zkopírován.");
                        }},
                        { sep: true },
                        { label: "Odstranit", icon: ICONS.trash, danger: true, onClick: () => {
                            s.libraryItems = s.libraryItems.filter(x => x.id !== it.id);
                            this.render();
                        }}
                    ]);
                });
            });

            c.querySelectorAll("[data-cp-template]").forEach(card => {
                card.addEventListener("click", () => {
                    const tpl = s.promptTemplates.find(t => t.id === card.getAttribute("data-cp-template"));
                    if (!tpl) return;
                    s.activeNav = "chat";
                    s.messages = [];
                    this.render();
                    const inp = c.querySelector("#cp-prompt-input");
                    if (inp) {
                        inp.value = tpl.text;
                        this.autoGrowTextarea(inp);
                        this.updateSendButton();
                        inp.focus();
                    }
                    const mid = this.mission ? this.mission.id : null;
                    this.emitAction(mid === "m_copilot_3" || mid === "m_copilot_0" ? "copilot_library" : "copilot_prompt_library");
                    this.emitInfo("Šablona promptu byla vložena do chatu.");
                });
            });

            // Page editor
            c.querySelector("#cp-editor-back")?.addEventListener("click", () => {
                s.activeNav = "library";
                this.render();
            });
            c.querySelector("#cp-editor-save")?.addEventListener("click", () => {
                const it = s.libraryItems.find(x => x.id === s.editingPageId);
                if (it) {
                    it.title = c.querySelector("#cp-editor-title")?.value.trim() || it.title;
                    it.content = c.querySelector("#cp-editor-body")?.value || "";
                }
                this.emitInfo("Stránka Copilot byla uložena.");
            });
            c.querySelector("#cp-editor-copy")?.addEventListener("click", () => {
                this.copyToClipboard("https://m365.cloud.microsoft/pages/" + (s.editingPageId || ""), "Odkaz na stránku zkopírován.");
            });
            c.querySelector("#cp-editor-delete")?.addEventListener("click", () => {
                s.libraryItems = s.libraryItems.filter(x => x.id !== s.editingPageId);
                s.editingPageId = null;
                s.activeNav = "library";
                this.render();
                this.emitInfo("Stránka byla odstraněna.");
            });

            // Search view
            c.querySelector("#cp-search-input")?.addEventListener("input", (e) => {
                s.searchQuery = e.target.value;
                const q = s.searchQuery.trim().toLowerCase();
                const pins = s.pinnedItems.filter(p => !q || p.title.toLowerCase().includes(q));
                const chats = s.chats.filter(ch => !q || ch.title.toLowerCase().includes(q));
                const box = c.querySelector("#cp-search-results");
                if (box) {
                    box.innerHTML = this.renderSearchResultsHtml(pins, chats);
                    box.querySelectorAll("[data-cp-pin]").forEach(el => {
                        el.addEventListener("click", () => {
                            const pin = s.pinnedItems.find(p => p.id === el.getAttribute("data-cp-pin"));
                            if (!pin) return;
                            if (pin.kind === "agent" && pin.agentId) return this.selectAgent(pin.agentId);
                            s.activeNav = "chat";
                            s.activeChatId = pin.id;
                            s.messages = [{ id: uid("m"), role: "user", text: pin.title }, { id: uid("m"), role: "assistant", text: "Ukázková konverzace: " + pin.title }];
                            this.render();
                        });
                    });
                    box.querySelectorAll("[data-cp-chat]").forEach(el => {
                        el.addEventListener("click", () => {
                            const ch = s.chats.find(x => x.id === el.getAttribute("data-cp-chat"));
                            if (!ch) return;
                            s.activeNav = "chat";
                            s.activeChatId = ch.id;
                            s.messages = [{ id: uid("m"), role: "user", text: ch.title }, { id: uid("m"), role: "assistant", text: "Ukázková konverzace: " + ch.title }];
                            this.render();
                        });
                    });
                }
            });

            // Notebooks
            c.querySelector("#cp-nb-new-btn")?.addEventListener("click", () => {
                s.notebooks.unshift({ id: uid("nb"), title: "Nový poznámkový blok", updated: "Právě teď", notesCount: 0 });
                this.render();
            });
            c.querySelectorAll("[data-cp-notebook]").forEach(el => {
                const nbId = el.getAttribute("data-cp-notebook");
                el.addEventListener("click", () => {
                    const nb = s.notebooks.find(n => n.id === nbId);
                    if (nb) this.emitInfo("Poznámkový blok otevřen: " + nb.title);
                });
                el.addEventListener("contextmenu", (e) => {
                    const nb = s.notebooks.find(n => n.id === nbId);
                    if (!nb) return;
                    this.openContextMenu(e, [
                        { label: "Otevřít", icon: ICONS.notebook, onClick: () => this.emitInfo("Poznámkový blok otevřen: " + nb.title) },
                        { label: "Přejmenovat", icon: ICONS.edit, onClick: () => {
                            s.modal = { type: "rename", heading: "Přejmenovat blok", value: nb.title, onSave: (nv) => { nb.title = nv; } };
                            this.render();
                        }},
                        { sep: true },
                        { label: "Odstranit", icon: ICONS.trash, danger: true, onClick: () => {
                            s.notebooks = s.notebooks.filter(n => n.id !== nb.id);
                            this.render();
                        }}
                    ]);
                });
            });

            // Context menu actions
            c.querySelectorAll("[data-cp-ctx-idx]").forEach(el => {
                el.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const idx = parseInt(el.getAttribute("data-cp-ctx-idx"), 10);
                    const item = s.ctxMenu && s.ctxMenu.items[idx];
                    s.ctxMenu = null;
                    if (item && typeof item.onClick === "function") {
                        item.onClick();
                    } else {
                        this.render();
                    }
                });
            });

            // Modals
            c.querySelector("#cp-modal-bg")?.addEventListener("click", (e) => {
                if (e.target.id === "cp-modal-bg") {
                    s.modal = null;
                    this.render();
                }
            });
            c.querySelectorAll("[data-cp-modal-close]").forEach(btn => {
                btn.addEventListener("click", () => {
                    s.modal = null;
                    this.render();
                });
            });
            c.querySelectorAll("[data-cp-ag-color]").forEach(sw => {
                sw.addEventListener("click", () => {
                    if (!s.modal) return;
                    s.modal.name = c.querySelector("#cp-ag-name")?.value || "";
                    s.modal.desc = c.querySelector("#cp-ag-desc")?.value || "";
                    s.modal.inst = c.querySelector("#cp-ag-inst")?.value || "";
                    s.modal.color = sw.getAttribute("data-cp-ag-color");
                    this.render();
                });
            });
            c.querySelector("#cp-ag-submit")?.addEventListener("click", () => {
                const name = (c.querySelector("#cp-ag-name")?.value || "").trim() || "Můj týmový agent";
                const desc = (c.querySelector("#cp-ag-desc")?.value || "").trim() || "Vlastní specializovaný agent pro interní postupy.";
                const color = (s.modal && s.modal.color) || AGENT_COLORS[0];
                const newAg = { id: uid("ag"), name: name, description: desc, color: color, glyph: "custom" };
                s.agentsList.push(newAg);
                s.selectedAgentId = newAg.id;
                s.activeNav = "chat";
                s.messages = [];
                s.modal = null;
                this.render();
                const mid = this.mission ? this.mission.id : null;
                this.emitAction(mid === "m_copilot_1" ? "copilot_agent" : "copilot_agent_create");
                this.emitInfo("Nový agent byl vytvořen: " + name);
            });
            c.querySelectorAll("[data-cp-store-add]").forEach(btn => {
                btn.addEventListener("click", () => {
                    const stId = btn.getAttribute("data-cp-store-add");
                    const st = STORE_AGENTS.find(x => x.id === stId);
                    if (!st) return;
                    if (!s.agentsList.some(a => a.id === st.id)) {
                        s.agentsList.push(Object.assign({}, st));
                    }
                    s.modal = null;
                    this.selectAgent(st.id);
                });
            });
            c.querySelectorAll("[data-cp-pick-file]").forEach(el => {
                el.addEventListener("click", () => {
                    const f = SAMPLE_FILES.find(x => x.id === el.getAttribute("data-cp-pick-file"));
                    if (f) this.attachFile(f);
                });
            });
            c.querySelector("#cp-local-file-input")?.addEventListener("change", (e) => {
                const file = e.target.files && e.target.files[0];
                if (file) this.attachFile({ id: uid("f"), name: file.name, source: "local" });
            });
            c.querySelector("#cp-rename-save")?.addEventListener("click", () => {
                const nv = (c.querySelector("#cp-rename-input")?.value || "").trim();
                if (nv && s.modal && typeof s.modal.onSave === "function") {
                    s.modal.onSave(nv);
                }
                s.modal = null;
                this.render();
            });
            c.querySelector("#cp-rename-input")?.addEventListener("keydown", (e) => {
                if (e.key === "Enter") {
                    e.preventDefault();
                    c.querySelector("#cp-rename-save")?.click();
                }
            });
            c.querySelector("#cp-settings-clear")?.addEventListener("click", () => {
                s.messages = [];
                s.activeChatId = null;
                s.modal = null;
                this.render();
                this.emitInfo("Historie aktuální konverzace byla vymazána.");
            });
        }
    };
})();
