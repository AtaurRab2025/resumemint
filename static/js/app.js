const tabs = document.querySelectorAll(".tab-button");
const forms = document.querySelectorAll(".auth-form");
const featureTabs = document.querySelectorAll(".feature-tab");
const featurePanels = document.querySelectorAll(".feature-panel");

tabs.forEach((button) => {
    button.addEventListener("click", () => {
        tabs.forEach((tab) => tab.classList.remove("active"));
        forms.forEach((form) => form.classList.remove("active"));
        button.classList.add("active");
        const target = document.getElementById(button.dataset.tabTarget);
        if (target) {
            target.classList.add("active");
        }
    });
});

featureTabs.forEach((button) => {
    button.addEventListener("click", () => {
        featureTabs.forEach((tab) => tab.classList.remove("active"));
        featurePanels.forEach((panel) => panel.classList.remove("active"));
        button.classList.add("active");
        const target = document.getElementById(button.dataset.featureTarget);
        if (target) {
            target.classList.add("active");
        }
    });
});

document.querySelectorAll(".tool-form").forEach((form) => {
    form.addEventListener("submit", () => {
        const button = form.querySelector("button[type='submit']");
        if (button) {
            button.disabled = true;
            button.textContent = "Processing...";
            window.setTimeout(() => {
                button.disabled = false;
                if (button.dataset.originalText) {
                    button.textContent = button.dataset.originalText;
                }
            }, 8000);
        }
    });

    const button = form.querySelector("button[type='submit']");
    if (button) {
        button.dataset.originalText = button.textContent;
    }

    form.querySelectorAll("input, select").forEach((field) => {
        field.addEventListener("change", () => {
            if (button && button.dataset.originalText) {
                button.disabled = false;
                button.textContent = button.dataset.originalText;
            }
        });
    });
});
