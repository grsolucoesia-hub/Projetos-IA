(() => {
  const year = document.getElementById("year");
  if (year) {
    year.textContent = String(new Date().getFullYear());
  }

  const themeToggle = document.getElementById("theme-toggle");
  const root = document.documentElement;

  const syncThemeButton = (theme) => {
    if (!themeToggle) return;
    const next = theme === "dark" ? "claro" : "escuro";
    themeToggle.setAttribute("aria-label", `Ativar modo ${next}`);
    themeToggle.setAttribute(
      "title",
      `Modo ${theme === "dark" ? "escuro" : "claro"} — alternar`
    );
  };

  const applyTheme = (theme) => {
    root.setAttribute("data-theme", theme);
    localStorage.setItem("theme", theme);
    syncThemeButton(theme);
  };

  syncThemeButton(root.getAttribute("data-theme") || "light");

  if (themeToggle) {
    themeToggle.addEventListener("click", () => {
      const current = root.getAttribute("data-theme") === "dark" ? "dark" : "light";
      applyTheme(current === "dark" ? "light" : "dark");
    });
  }
})();
