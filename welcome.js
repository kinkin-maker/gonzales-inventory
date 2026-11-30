// Welcome screen handler - separate file to avoid CSP issues
document.addEventListener('DOMContentLoaded', () => {
    const enterBtn = document.getElementById('enter-app');
    const welcomeScreen = document.getElementById('welcome-screen');
    const appScreen = document.getElementById('app-screen');

    console.log('Welcome screen initialized', { enterBtn, welcomeScreen, appScreen });

    if (enterBtn) {
        enterBtn.addEventListener('click', (e) => {
            console.log('Enter button clicked');
            e.preventDefault();
            welcomeScreen.hidden = true;
            welcomeScreen.classList.remove('active');
            appScreen.hidden = false;
            // Initialize app
            if (window.UI && window.UI.showApp) {
                window.UI.showApp();
            } else {
                // Fallback: render nav and dashboard
                if (window.UI && window.UI.renderNav) {
                    window.UI.renderNav();
                    window.UI.navigateTo('dashboard');
                }
            }
        });
    } else {
        console.error('Enter button not found!');
    }
});