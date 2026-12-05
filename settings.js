/**
 * Settings management for PackNotice
 * Uses localStorage to persist user configurations.
 */

const SETTINGS_KEY = 'PackNoticeSettings';

const DefaultSettings = {
    zimmetMode: 'BIRIM', // 'BIRIM' or 'PLANNER'
    saw1To: [
        'tt-ubbsaw-bay1planner@thy.com',
        'ttubbsawbay1yoneticipersonel@thy.com',
        'ttubbsawbay2planner@thy.com',
        'ttubbsawbay2yoneticipersonel@thy.com'
    ],
    saw2To: [
        'ttubbsawbay3planner@thy.com',
        'ttubbsawbay3yoneticipersonel@thy.com',
        'ttubbsawbay2planner@thy.com',
        'ttubbsawbay2yoneticipersonel@thy.com'
    ],
    cc: ['ttubbsawpakethazirlik@thy.com', 'ttubbsawbakimplanlama@thy.com']
};

function cloneDefaults() {
    return {
        zimmetMode: DefaultSettings.zimmetMode,
        saw1To: [...DefaultSettings.saw1To],
        saw2To: [...DefaultSettings.saw2To],
        cc: [...DefaultSettings.cc]
    };
}

function loadSettings() {
    const saved = localStorage.getItem(SETTINGS_KEY);
    if (saved) {
        try {
            const parsed = JSON.parse(saved);
            // Backward compatibility: migrate strings to arrays if needed
            ['saw1To', 'saw2To', 'cc'].forEach(key => {
                if (typeof parsed[key] === 'string') {
                    parsed[key] = parsed[key].split(',').map(e => e.trim()).filter(e => e);
                }
            });
            return {
                zimmetMode: parsed.zimmetMode || DefaultSettings.zimmetMode,
                saw1To: Array.isArray(parsed.saw1To) && parsed.saw1To.length > 0 ? [...parsed.saw1To] : [...DefaultSettings.saw1To],
                saw2To: Array.isArray(parsed.saw2To) && parsed.saw2To.length > 0 ? [...parsed.saw2To] : [...DefaultSettings.saw2To],
                cc: Array.isArray(parsed.cc) ? [...parsed.cc] : [...DefaultSettings.cc]
            };
        } catch (e) {
            console.error('Failed to parse settings', e);
        }
    }
    return cloneDefaults();
}

function saveSettings(settings) {
    localStorage.setItem(SETTINGS_KEY, JSON.stringify(settings));
}

// Global accessor
window.PackSettings = {
    get: loadSettings,
    save: saveSettings,
    reset: () => {
        localStorage.removeItem(SETTINGS_KEY);
        return cloneDefaults();
    }
};
