(() => {
  const themeToggle = document.getElementById("theme-toggle");
  const root = document.documentElement;
  const navLinks = document.querySelectorAll(".bottom-nav__link");
  const sections = document.querySelectorAll("section[id]");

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

  const setActiveNav = (id) => {
    navLinks.forEach((link) => {
      const isActive = link.getAttribute("data-nav") === id;
      link.classList.toggle("is-active", isActive);
    });
  };

  navLinks.forEach((link) => {
    link.addEventListener("click", (event) => {
      event.preventDefault();
      const id = link.getAttribute("data-nav");
      const target = document.getElementById(id);
      if (!target) return;

      setActiveNav(id);
      const offset = 80;
      window.scrollTo({
        top: target.offsetTop - offset,
        behavior: "smooth",
      });
    });
  });

  const observer = new IntersectionObserver(
    (entries) => {
      entries.forEach((entry) => {
        if (!entry.isIntersecting) return;
        setActiveNav(entry.target.id);
      });
    },
    { threshold: 0.45, rootMargin: "-64px 0px -40% 0px" }
  );

  sections.forEach((section) => observer.observe(section));

  const downloadBtn = document.getElementById("btn-download-pdf");

  const downloadPdf = async () => {
    if (!downloadBtn) return;

    const page = document.querySelector(".page");
    if (!page) return;

    if (typeof html2pdf === "undefined") {
      window.print();
      return;
    }

    const previousLabel = downloadBtn.textContent;
    downloadBtn.disabled = true;
    downloadBtn.textContent = "Gerando PDF…";

    const previousTheme = root.getAttribute("data-theme");
    root.setAttribute("data-theme", "light");
    downloadBtn.classList.add("is-printing");

    const options = {
      margin: [10, 10, 10, 10],
      filename: "Gustavo_dos_Reis_Curriculo.pdf",
      image: { type: "jpeg", quality: 0.98 },
      html2canvas: {
        scale: 2,
        useCORS: true,
        logging: false,
        backgroundColor: "#f9f9f9",
      },
      jsPDF: { unit: "mm", format: "a4", orientation: "portrait" },
      pagebreak: { mode: ["avoid-all", "css", "legacy"] },
    };

    try {
      await html2pdf().set(options).from(page).save();
    } catch (error) {
      console.error("Falha ao gerar PDF:", error);
      window.print();
    } finally {
      downloadBtn.classList.remove("is-printing");
      root.setAttribute("data-theme", previousTheme || "light");
      downloadBtn.disabled = false;
      downloadBtn.textContent = previousLabel;
    }
  };

  if (downloadBtn) {
    downloadBtn.addEventListener("click", downloadPdf);
  }
})();
