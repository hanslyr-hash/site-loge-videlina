/* =========================================================
   VIDELINA — INTERACTIONS DE L'ESPACE MEMBRE
   ========================================================= */

document.addEventListener("DOMContentLoaded", () => {

    const sidebar = document.getElementById("member-sidebar");
    const menuButton = document.getElementById("mobile-menu-button");
    const closeButton = document.getElementById("mobile-menu-close");
    const overlay = document.getElementById("mobile-menu-overlay");

    const notificationButton = document.getElementById("notification-button");
    const notificationPanel = document.getElementById("notification-panel");


    /* =====================================================
       NOTIFICATIONS
       ===================================================== */

    function closeNotifications() {

        if (!notificationPanel || !notificationButton) return;

        notificationPanel.classList.remove("show");

        notificationButton.setAttribute(
            "aria-expanded",
            "false"
        );
    }


    function toggleNotifications() {

        if (!notificationPanel || !notificationButton) return;

        const isOpen = notificationPanel.classList.toggle("show");

        notificationButton.setAttribute(
            "aria-expanded",
            String(isOpen)
        );
    }


    // Compatibilité avec les éventuelles pages existantes.
    window.toggleNotifications = toggleNotifications;


    if (notificationButton) {

        notificationButton.addEventListener("click", (event) => {

            event.stopPropagation();

            toggleNotifications();

        });

    }


    document.addEventListener("click", (event) => {

        const wrapper = document.querySelector(".notification-wrapper");

        if (wrapper && !wrapper.contains(event.target)) {

            closeNotifications();

        }

    });



    /* =====================================================
       MENU MOBILE
       ===================================================== */

    function openMobileMenu() {

        if (!sidebar) return;

        sidebar.classList.add("mobile-open");

        overlay?.classList.add("show");

        document.body.classList.add("menu-open");

        menuButton?.setAttribute("aria-expanded", "true");

        menuButton?.setAttribute(
            "aria-label",
            "Fermer le menu"
        );

        overlay?.setAttribute("aria-hidden", "false");

    }


    function closeMobileMenu() {

        if (!sidebar) return;

        sidebar.classList.remove("mobile-open");

        overlay?.classList.remove("show");

        document.body.classList.remove("menu-open");

        menuButton?.setAttribute("aria-expanded", "false");

        menuButton?.setAttribute(
            "aria-label",
            "Ouvrir le menu"
        );

        overlay?.setAttribute("aria-hidden", "true");

    }


    if (menuButton) {

        menuButton.addEventListener("click", () => {

            const isOpen = sidebar?.classList.contains("mobile-open");

            if (isOpen) {

                closeMobileMenu();

            } else {

                openMobileMenu();

            }

        });

    }


    closeButton?.addEventListener(
        "click",
        closeMobileMenu
    );


    overlay?.addEventListener(
        "click",
        closeMobileMenu
    );


    sidebar?.querySelectorAll(
        "nav a, .logout, .member-brand"
    ).forEach((link) => {

        link.addEventListener(
            "click",
            closeMobileMenu
        );

    });



    /* =====================================================
       FERMETURE AVEC LA TOUCHE ÉCHAP
       ===================================================== */

    document.addEventListener("keydown", (event) => {

        if (event.key === "Escape") {

            closeMobileMenu();

            closeNotifications();

        }

    });



    /* =====================================================
       RÉINITIALISATION SUR GRAND ÉCRAN
       ===================================================== */

    window.addEventListener("resize", () => {

        if (window.innerWidth > 850) {

            closeMobileMenu();

        }

    });

});