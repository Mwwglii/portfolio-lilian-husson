const navLinks = document.querySelectorAll('#menu a[href^="#"]');

navLinks.forEach((link) => {
    link.addEventListener("click", (event) => {
        const targetId = link.getAttribute("href");
        const target = document.querySelector(targetId);

        if (!target) {
            return;
        }

        event.preventDefault();
        target.scrollIntoView({ behavior: "auto", block: "start" });
    });
});

const menu = document.getElementById("menu");
const menuHoverZone = document.getElementById("menu-hover-zone");
const SCROLL_THRESHOLD = 8;
const TOP_THRESHOLD = 16;

let prevScrollPos = window.pageYOffset;
let ticking = false;
let menuHidden = false;
let hideMenuTimeout = null;

function showMenu() {
    menu.classList.remove("is-hidden");
    menuHoverZone.classList.remove("active");
    menuHidden = false;

    if (hideMenuTimeout) {
        clearTimeout(hideMenuTimeout);
        hideMenuTimeout = null;
    }
}

function hideMenu() {
    if (window.pageYOffset <= TOP_THRESHOLD) {
        showMenu();
        return;
    }

    menu.classList.add("is-hidden");
    menuHoverZone.classList.add("active");
    menuHidden = true;
}

function updateMenuOnScroll() {
    const currentScrollPos = window.pageYOffset;
    const scrollDelta = currentScrollPos - prevScrollPos;

    if (currentScrollPos <= TOP_THRESHOLD) {
        showMenu();
    } else if (scrollDelta < -SCROLL_THRESHOLD) {
        showMenu();
    } else if (scrollDelta > SCROLL_THRESHOLD) {
        hideMenu();
    }

    prevScrollPos = currentScrollPos;
    ticking = false;
}

window.addEventListener(
    "scroll",
    () => {
        if (!ticking) {
            window.requestAnimationFrame(updateMenuOnScroll);
            ticking = true;
        }
    },
    { passive: true }
);

function scheduleHideMenu() {
    if (hideMenuTimeout) {
        clearTimeout(hideMenuTimeout);
    }

    hideMenuTimeout = window.setTimeout(() => {
        if (window.pageYOffset <= TOP_THRESHOLD) {
            return;
        }

        if (!menu.matches(":hover") && !menuHoverZone.matches(":hover")) {
            hideMenu();
        }
    }, 250);
}

menuHoverZone.addEventListener("mouseenter", showMenu);
menu.addEventListener("mouseenter", showMenu);

menu.addEventListener("mouseleave", scheduleHideMenu);
menuHoverZone.addEventListener("mouseleave", scheduleHideMenu);

showMenu();
