"use strict";

(function () {
    const body = document.body;
    const reduceMotion = window.matchMedia("(prefers-reduced-motion: reduce)");
    const isPhone = window.matchMedia("(max-width: 599px)");
    const TEXT_FIELD = "textarea, input:not([type=radio]):not([type=checkbox]):not([type=file])" +
        ":not([type=range]):not([type=button]):not([type=submit]):not([type=reset])";

    function isTyping() {
        return isPhone.matches && document.activeElement && document.activeElement.matches(TEXT_FIELD);
    }

    let lastY = window.scrollY;
    let ticking = false;

    function updateNav() {
        ticking = false;
        if (isTyping()) {
            body.classList.add("nav-hidden");
            return;
        }

        const y = window.scrollY;
        const delta = y - lastY;
        if (Math.abs(delta) < 8) {
            return;
        }

        const nearTop = y < 80;
        const nearBottom = window.innerHeight + y >= document.documentElement.scrollHeight - 80;

        if (nearTop || nearBottom || delta < 0) {
            body.classList.remove("nav-hidden");
        } else {
            body.classList.add("nav-hidden");
        }
        lastY = y;
    }

    window.addEventListener("scroll", function () {
        if (!ticking) {
            ticking = true;
            requestAnimationFrame(updateNav);
        }
    }, { passive: true });

    document.addEventListener("focusin", function (event) {
        if (isPhone.matches && event.target.matches(TEXT_FIELD)) {
            body.classList.add("nav-hidden");
        }
    });

    document.addEventListener("focusout", function (event) {
        if (event.target.matches(TEXT_FIELD)) {
            body.classList.remove("nav-hidden");
        }
    });

    const toTop = document.createElement("button");
    toTop.type = "button";
    toTop.className = "back-to-top";
    toTop.setAttribute("aria-label", "Back to top");
    toTop.textContent = "\u2191";
    toTop.addEventListener("click", function () {
        window.scrollTo({ top: 0 });
    });
    body.appendChild(toTop);

    const header = document.getElementById("top");
    if (header && "IntersectionObserver" in window) {
        new IntersectionObserver(function (entries) {
            toTop.classList.toggle("is-shown", !entries[0].isIntersecting);
        }).observe(header);
    }

    document.addEventListener("pointerdown", function (event) {
        const button = event.target.closest("button");
        if (!button || button.disabled || reduceMotion.matches) {
            return;
        }

        const rect = button.getBoundingClientRect();
        const size = Math.max(rect.width, rect.height) * 2;
        const ripple = document.createElement("span");
        ripple.className = "ripple";
        ripple.style.width = size + "px";
        ripple.style.height = size + "px";
        ripple.style.left = (event.clientX - rect.left - size / 2) + "px";
        ripple.style.top = (event.clientY - rect.top - size / 2) + "px";
        button.appendChild(ripple);

        ripple.addEventListener("animationend", function () { ripple.remove(); });
        setTimeout(function () { ripple.remove(); }, 800);
    });

    let frame = 0;

    function trackPointer(event) {
        const card = event.target.closest(".card-grid article");
        if (!card || frame) {
            return;
        }
        const x = event.clientX;
        const y = event.clientY;
        frame = requestAnimationFrame(function () {
            frame = 0;
            const rect = card.getBoundingClientRect();
            card.style.setProperty("--mx", (x - rect.left) + "px");
            card.style.setProperty("--my", (y - rect.top) + "px");
        });
    }

    document.addEventListener("pointermove", trackPointer);
    document.addEventListener("pointerdown", trackPointer);
    document.querySelectorAll(".tool-status").forEach(function (status) {
        new MutationObserver(function () {
            const text = status.textContent;
            status.classList.toggle("is-working", text.indexOf("...") !== -1);
            status.classList.remove("is-done");
            if (text.indexOf("Done") === 0) {
                void status.offsetWidth;
                status.classList.add("is-done");
            }
        }).observe(status, { childList: true, characterData: true, subtree: true });
    });
})();