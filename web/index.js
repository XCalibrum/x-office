// SPDX-License-Identifier: Apache-2.0
// Ustawienia X-Office: czego brakuje na serwerze i przycisk instalacji. Bez budowania: React i kontrolki daje XBPM.
const { React, api, humanMessage, ui, useLocale } = window.XBPM;
const h = React.createElement;

const TEXTS = {
  pl: {
    title: "Wymagania na serwerze",
    basic: "Czytanie, tworzenie i edycja DOCX i XLSX działają bez dodatkowych programów.",
    installed: "Zainstalowany",
    missing: "Brakuje",
    install: "Zainstaluj {name}",
    installing: "Instaluję {name}, to może potrwać kilka minut.",
    failed: "Instalacja się nie powiodła. Zwykle brakuje uprawnień administratora: uruchom na serwerze polecenie",
    manual: "Na tym serwerze zainstaluj ręcznie:",
    check: "Sprawdź ponownie",
  },
  en: {
    title: "Server requirements",
    basic: "Reading, creating and editing DOCX and XLSX work without extra programs.",
    installed: "Installed",
    missing: "Missing",
    install: "Install {name}",
    installing: "Installing {name}, this can take a few minutes.",
    failed: "The installation failed. Usually administrator rights are missing: run this command on the server",
    manual: "On this server install it by hand:",
    check: "Check again",
  },
};
const PATH = "/x/x-office/requirements";

export function Settings() {
  const locale = useLocale();
  const t = (key, name) => (TEXTS[locale] ?? TEXTS.en)[key].replace("{name}", name ?? "");
  const { Alert, Button, ProgressIndicator } = ui;
  const [items, setItems] = React.useState(null);
  const [error, setError] = React.useState(null);

  const call = React.useCallback((path, options) => {
    setError(null);
    return api(path, options).then(setItems, (e) => setError(humanMessage(e)));
  }, []);

  React.useEffect(() => {
    call(PATH);
  }, [call]);

  // w trakcie instalacji pytamy o stan co kilka sekund
  React.useEffect(() => {
    if (!items?.some((i) => i.installing)) return undefined;
    const timer = setTimeout(() => call(PATH), 3000);
    return () => clearTimeout(timer);
  }, [items, call]);

  if (!items) return error ? h(Alert, null, error) : h(ProgressIndicator, { active: true });

  return h(
    "div",
    { className: "space-y-3" },
    h("h3", { className: "text-sm font-semibold" }, t("title")),
    h("p", { className: "text-sm text-muted" }, t("basic")),
    error && h(Alert, null, error),
    items.map((item) =>
      h(
        "div",
        { key: item.id, className: "space-y-2" },
        h("p", { className: "text-sm" }, h("strong", null, item.name), ": ", t(item.installed ? "installed" : "missing")),
        h("p", { className: "text-xs text-muted" }, item.needed_for[locale] ?? item.needed_for.en),
        !item.installed &&
          item.can_install &&
          h(
            Button,
            {
              variant: "primary",
              busy: item.installing,
              disabled: item.installing,
              onClick: () => call(`${PATH}/${item.id}/install`, { method: "POST" }),
            },
            t("install", item.name),
          ),
        item.installing && h(ProgressIndicator, { active: true, step: t("installing", item.name) }),
        item.failed && h(Alert, null, `${t("failed")}: ${item.command}`),
        item.failed && item.log && h("pre", { className: "max-h-40 overflow-auto whitespace-pre-wrap text-xs" }, item.log),
        !item.installed &&
          !item.can_install &&
          h("p", { className: "text-sm" }, t("manual"), " ", h("a", { href: item.download, target: "_blank", rel: "noreferrer" }, item.download)),
      ),
    ),
    h(Button, { variant: "ghost", onClick: () => call(PATH) }, t("check")),
  );
}
