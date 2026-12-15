/**
 * SkansawaDocs — iOS Liquid Glass Select Popover
 * Enhances a native <select> with a frosted Liquid Glass menu & spring animations
 * while preserving the underlying <select> value, disabled state, and change events.
 */

const CHEVRON_SVG = `<svg class="glass-select__chevron" xmlns="http://www.w3.org/2000/svg" width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.25" stroke-linecap="round" stroke-linejoin="round"><polyline points="6 9 12 15 18 9"/></svg>`;
const CHECK_SVG = `<svg class="glass-select__check" xmlns="http://www.w3.org/2000/svg" width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><polyline points="20 6 9 17 4 12"/></svg>`;

/** @type {Set<Function>} */
const closeCallbacks = new Set();
let globalListenersAttached = false;

function ensureGlobalListeners() {
  if (globalListenersAttached) return;
  globalListenersAttached = true;

  document.addEventListener("click", (e) => {
    const target = /** @type {HTMLElement} */ (e.target);
    if (!target.closest(".glass-select")) {
      closeCallbacks.forEach((close) => close());
    }
  });

  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape") {
      closeCallbacks.forEach((close) => close());
    }
  });
}

/**
 * Enhance a <select> element with an iOS Liquid Glass popover list.
 * @param {HTMLSelectElement | null} selectEl
 */
export function initGlassSelect(selectEl) {
  if (!selectEl || !selectEl.parentNode) return;
  ensureGlobalListeners();

  // If already wrapped, just re-sync
  if (selectEl.closest(".glass-select")) {
    syncGlassSelect(selectEl);
    return;
  }

  const wrapper = document.createElement("div");
  wrapper.className = "glass-select";

  selectEl.parentNode.insertBefore(wrapper, selectEl);
  selectEl.classList.add("glass-select__native");
  selectEl.tabIndex = -1;
  selectEl.setAttribute("aria-hidden", "true");
  wrapper.appendChild(selectEl);

  const trigger = document.createElement("button");
  trigger.type = "button";
  trigger.className = "glass-select__trigger";
  trigger.setAttribute("aria-haspopup", "listbox");
  trigger.setAttribute("aria-expanded", "false");
  trigger.innerHTML = `<span class="glass-select__value"></span>${CHEVRON_SVG}`;

  const menu = document.createElement("div");
  menu.className = "glass-select__menu";
  menu.setAttribute("role", "listbox");

  wrapper.appendChild(trigger);
  wrapper.appendChild(menu);

  let isOpen = false;

  function close() {
    if (!isOpen) return;
    isOpen = false;
    wrapper.classList.remove("is-open");
    trigger.setAttribute("aria-expanded", "false");
  }

  function open() {
    if (selectEl.disabled) return;
    closeCallbacks.forEach((cb) => {
      if (cb !== close) cb();
    });
    isOpen = true;
    wrapper.classList.add("is-open");
    trigger.setAttribute("aria-expanded", "true");

    const selectedItem = menu.querySelector(".glass-select__option.is-selected");
    if (selectedItem) {
      selectedItem.scrollIntoView({ block: "nearest" });
    }
  }

  closeCallbacks.add(close);

  function render() {
    const selectedOpt = selectEl.options[selectEl.selectedIndex];
    const valueEl = trigger.querySelector(".glass-select__value");
    const isPlaceholder = !selectedOpt || selectedOpt.value === "";

    if (valueEl) {
      valueEl.textContent = selectedOpt ? selectedOpt.textContent : "";
      valueEl.classList.toggle("is-placeholder", isPlaceholder);
    }

    trigger.disabled = selectEl.disabled;
    wrapper.classList.toggle("is-disabled", selectEl.disabled);
    if (selectEl.disabled) close();

    menu.innerHTML = "";
    Array.from(selectEl.options).forEach((opt) => {
      // Skip empty placeholder options from the popover list
      if (opt.value === "" && opt.disabled) return;

      const item = document.createElement("button");
      item.type = "button";
      item.className = "glass-select__option";
      item.setAttribute("role", "option");

      const isSelected = opt.value === selectEl.value && opt.value !== "";
      item.setAttribute("aria-selected", isSelected ? "true" : "false");
      if (isSelected) item.classList.add("is-selected");

      if (opt.disabled) {
        item.disabled = true;
        item.classList.add("is-disabled");
      }

      const labelSpan = document.createElement("span");
      labelSpan.className = "glass-select__option-label";
      labelSpan.textContent = opt.textContent || "";
      item.appendChild(labelSpan);

      if (isSelected) {
        item.insertAdjacentHTML("beforeend", CHECK_SVG);
      }

      item.addEventListener("click", () => {
        if (opt.disabled) return;
        const changed = selectEl.value !== opt.value;
        selectEl.value = opt.value;
        close();
        render();
        if (changed) {
          selectEl.dispatchEvent(new Event("change", { bubbles: true }));
        }
      });

      menu.appendChild(item);
    });
  }

  trigger.addEventListener("click", (e) => {
    e.stopPropagation();
    if (isOpen) close();
    else open();
  });

  selectEl.addEventListener("change", render);

  // @ts-ignore — internal sync hook for programmatic disabled/value updates
  selectEl._syncGlassSelect = render;
  render();
}

/**
 * Re-sync visual trigger & options after programmatic updates to <select>.
 * @param {HTMLSelectElement | null} selectEl
 */
export function syncGlassSelect(selectEl) {
  // @ts-ignore
  if (selectEl && typeof selectEl._syncGlassSelect === "function") {
    // @ts-ignore
    selectEl._syncGlassSelect();
  }
}
