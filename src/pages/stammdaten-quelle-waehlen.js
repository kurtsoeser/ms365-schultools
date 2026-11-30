(function () {
    'use strict';

    function bindSourceChoice() {
        const root = document.querySelector('.sq-routes');
        if (!root) return;
        root.querySelectorAll('a[href]').forEach(function (link) {
            link.addEventListener('click', function () {
                let source = 'other';
                const route = link.closest('.sq-route');
                if (route && route.classList.contains('sq-route--recommended')) source = 'webuntis';
                else if (route && route.classList.contains('sq-route--alt')) source = 'sokrates-excel';
                else if (route && route.classList.contains('sq-route--future')) source = 'bildungsportal';
                try {
                    localStorage.setItem('ms365-onboarding-source-v1', source);
                    window.dispatchEvent(
                        new CustomEvent('ms365-app-local-data-changed', {
                            detail: { source: 'onboarding-source', sourceType: source }
                        })
                    );
                } catch {
                    /* ignore */
                }
            });
        });
    }

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', bindSourceChoice);
    } else {
        bindSourceChoice();
    }
})();
