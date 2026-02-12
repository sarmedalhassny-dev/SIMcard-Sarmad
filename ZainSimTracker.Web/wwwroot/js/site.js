document.addEventListener("DOMContentLoaded", () => {
  const tabs = Array.from(document.querySelectorAll(".tab"));
  const panels = Array.from(document.querySelectorAll(".tab-panel"));
  const tabsWrapper = document.querySelector(".tabs");

  const activateTab = (name) => {
    tabs.forEach((tab) => {
      tab.classList.toggle("active", tab.dataset.tab === name);
    });
    panels.forEach((panel) => {
      panel.classList.toggle("active", panel.id === name);
    });
    if (name) {
      localStorage.setItem("zainTab", name);
    }
  };

  const initialTab = tabsWrapper?.dataset?.tab;
  if (initialTab) {
    activateTab(initialTab);
  } else {
    const stored = localStorage.getItem("zainTab");
    if (stored) {
      activateTab(stored);
    }
  }

  tabs.forEach((tab) => {
    tab.addEventListener("click", () => {
      activateTab(tab.dataset.tab);
    });
  });

  const form = document.getElementById("sim-form");
  const clearBtn = document.getElementById("clear-form");
  if (form && clearBtn) {
    clearBtn.addEventListener("click", () => {
      form.reset();
    });
  }

  const setValue = (name, value) => {
    const field = form?.querySelector(`[name='${name}']`);
    if (!field) {
      return;
    }

    if (field.tagName === "SELECT") {
      Array.from(field.options).forEach((opt) => {
        opt.selected = opt.value === value;
      });
      return;
    }

    field.value = value ?? "";
  };

  document.querySelectorAll("[data-edit-sim]").forEach((button) => {
    button.addEventListener("click", () => {
      setValue("Sim.Msisdn", button.dataset.msisdn);
      setValue("Sim.OwnerName", button.dataset.owner);
      setValue("Sim.WorkLocation", button.dataset.location);
      setValue("Sim.ServiceType", button.dataset.service);
      setValue("Sim.SubscriptionValue", button.dataset.value);
      setValue("Sim.SubscriptionDuration", button.dataset.duration);
      setValue("Sim.Status", button.dataset.status);
      setValue("Sim.Notes", button.dataset.notes);
      form?.scrollIntoView({ behavior: "smooth", block: "start" });
      activateTab("inventory");
    });
  });

  document.querySelectorAll("[data-confirm]").forEach((button) => {
    button.addEventListener("click", (event) => {
      const message = button.dataset.confirm || "Confirm this action?";
      if (!window.confirm(message)) {
        event.preventDefault();
      }
    });
  });
});
