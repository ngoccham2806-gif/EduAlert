document.addEventListener("DOMContentLoaded", () => {
  const menuToggle = document.querySelector("[data-menu-toggle]");
  const sidebar = document.querySelector("[data-sidebar]");
  const scrim = document.querySelector("[data-menu-close]");

  if (!menuToggle || !sidebar) {
    return;
  }

  const closeMenu = () => {
    document.body.classList.remove("menu-open");
    menuToggle.setAttribute("aria-expanded", "false");
  };

  menuToggle.addEventListener("click", () => {
    const isOpen = document.body.classList.toggle("menu-open");
    menuToggle.setAttribute("aria-expanded", String(isOpen));
  });

  if (scrim) {
    scrim.addEventListener("click", closeMenu);
  }

  sidebar.querySelectorAll("a").forEach((link) => {
    link.addEventListener("click", closeMenu);
  });

  document.querySelectorAll("[data-course-select]").forEach((select) => {
    select.addEventListener("change", () => {
      const batchSelect = select.form
        ? select.form.elements.namedItem("batch_id")
        : null;
      if (batchSelect) {
        batchSelect.value = "";
      }
    });
  });
});
