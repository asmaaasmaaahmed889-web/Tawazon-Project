// Shared light/dark theme preference for all pages.
const THEME_STORAGE_KEY = "wp_theme";

function updateThemeButtons(theme) {
  const label = typeof i18n !== "undefined"
    ? i18n.t(theme === "dark" ? "theme_light" : "theme_dark")
    : theme === "dark" ? "Light mode" : "Dark mode";

  document.querySelectorAll("[data-theme-toggle]").forEach(button => {
    button.querySelector(".theme-btn-label").textContent = label;
    button.setAttribute("aria-label", label);
    button.setAttribute("aria-pressed", String(theme === "dark"));
    button.title = label;
  });
}

function applyTheme(theme) {
  document.documentElement.dataset.theme = theme;
  localStorage.setItem(THEME_STORAGE_KEY, theme);
  updateThemeButtons(theme);
  document.dispatchEvent(new CustomEvent("themechange", { detail: theme }));
}

document.documentElement.dataset.theme =
  localStorage.getItem(THEME_STORAGE_KEY) === "dark" ? "dark" : "light";

document.addEventListener("DOMContentLoaded", () => {
  document.querySelectorAll("[data-theme-toggle]").forEach(button => {
    button.addEventListener("click", () => {
      const nextTheme = document.documentElement.dataset.theme === "dark" ? "light" : "dark";
      applyTheme(nextTheme);
    });
  });

  applyTheme(document.documentElement.dataset.theme);
  document.addEventListener("langchange", () => updateThemeButtons(document.documentElement.dataset.theme));
});
