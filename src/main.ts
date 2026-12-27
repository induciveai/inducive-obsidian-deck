import { Notice, Plugin, PluginSettingTab, requestUrl, Setting, TFile, type App } from "obsidian";
import { buildDeck, listLayouts } from "./build.ts";
import { builtinTemplate } from "./builtin.ts";
import { linkPath } from "./image.ts";
import type { Choice, Role } from "./layouts.ts";
import { BUY_URL, checkLicence, PREVIEW_SLIDES } from "./licence.ts";
import { parseNote } from "./markdown.ts";

type Settings = { template: string; licenceKey: string; licensed: boolean; layouts: Choice };

const DEFAULTS: Settings = { template: "", licenceKey: "", licensed: false, layouts: {} };

export default class DeckPlugin extends Plugin {
  settings: Settings = DEFAULTS;

  async onload() {
    this.settings = { ...DEFAULTS, ...((await this.loadData()) as Partial<Settings>) };
    this.addCommand({ id: "export", name: "Export note to PowerPoint", checkCallback: (checking) => this.run(checking, false) });
    this.addCommand({ id: "export-template", name: "Export note to PowerPoint on my template", checkCallback: (checking) => this.run(checking, true) });
    this.addSettingTab(new DeckSettings(this.app, this));
  }

  private run(checking: boolean, onTemplate: boolean): boolean {
    const note = this.app.workspace.getActiveFile();
    if (note?.extension !== "md") return false;
    if (!checking) this.export(note, onTemplate).catch((error: Error) => new Notice(`Export failed: ${error.message}`, 10000));
    return true;
  }

  async templateData(): Promise<Uint8Array> {
    const file = this.app.vault.getAbstractFileByPath(this.settings.template);
    if (!(file instanceof TFile)) throw new Error("Choose your .pptx or .potx template in the plugin settings.");
    return new Uint8Array(await this.app.vault.readBinary(file));
  }

  private async export(note: TFile, onTemplate: boolean) {
    const template = onTemplate ? await this.templateData() : builtinTemplate();
    const preview = onTemplate && !this.settings.licensed;
    const images = async (src: string) => {
      const file = this.app.metadataCache.getFirstLinkpathDest(linkPath(src), note.path);
      return file ? new Uint8Array(await this.app.vault.readBinary(file)) : undefined;
    };
    const slides = parseNote(await this.app.vault.cachedRead(note), note.basename);
    const result = await buildDeck(template, slides, images, onTemplate ? this.settings.layouts : {}, preview ? PREVIEW_SLIDES : Infinity);

    const folder = note.parent && !note.parent.isRoot() ? `${note.parent.path}/` : "";
    const stem = `${folder}${note.basename}${preview ? " (preview)" : ""}`;
    let path = `${stem}.pptx`;
    for (let n = 2; await this.app.vault.adapter.exists(path); n++) path = `${stem} ${n}.pptx`;
    await this.app.vault.createBinary(path, result.data.slice().buffer);

    const cut = result.total > result.slides ? ` Preview: ${result.slides} of ${result.total} slides. The full deck needs a licence (see settings).` : "";
    new Notice(`Saved ${path}.${cut}`, cut ? 12000 : 6000);
    for (const warning of result.warnings) new Notice(warning, 10000);
  }

  async activate(key: string) {
    const ok = await checkLicence(key, async (url, body) => {
      const response = await requestUrl({ url, method: "POST", body, contentType: "application/x-www-form-urlencoded", throw: false });
      return { status: response.status, json: response.status < 500 ? response.json : undefined };
    });
    this.settings.licenceKey = ok ? key.trim() : "";
    this.settings.licensed = ok;
    await this.saveData(this.settings);
    new Notice(ok ? "Licence accepted." : "Gumroad does not accept that key.");
  }
}

class DeckSettings extends PluginSettingTab {
  constructor(app: App, private plugin: DeckPlugin) {
    super(app, plugin);
  }

  display() {
    this.draw().catch((error: Error) => new Notice(error.message, 10000));
  }

  private async draw() {
    const { containerEl, plugin } = this;
    containerEl.empty();
    const save = () => plugin.saveData(plugin.settings);

    new Setting(containerEl)
      .setName("Template")
      .setDesc("A .pptx or .potx file in this vault. Its own layouts are used.")
      .addDropdown((dropdown) => {
        dropdown.addOption("", "None");
        for (const file of this.app.vault.getFiles())
          if (["pptx", "potx"].includes(file.extension.toLowerCase())) dropdown.addOption(file.path, file.path);
        dropdown.setValue(plugin.settings.template).onChange(async (value) => {
          plugin.settings.template = value;
          plugin.settings.layouts = {};
          await save();
          this.display();
        });
      });

    let key = plugin.settings.licenceKey;
    new Setting(containerEl)
      .setName(plugin.settings.licensed ? "Licence: active" : "Licence")
      .setDesc(
        plugin.settings.licensed
          ? "Full export on your template is on."
          : `Without a licence, export on your template saves the first ${PREVIEW_SLIDES} slides. A licence is $12, paid once.`,
      )
      .addText((text) => text.setPlaceholder("Licence key").setValue(key).onChange((value) => (key = value)))
      .addButton((button) =>
        button.setButtonText("Activate").onClick(async () => {
          await plugin.activate(key).catch((error: Error) => new Notice(error.message, 10000));
          this.display();
        }),
      )
      .addButton((button) => button.setButtonText("Buy").onClick(() => window.open(BUY_URL)));

    if (!plugin.settings.template) return;
    const names = listLayouts(await plugin.templateData());
    const roles: [Role, string][] = [["title", "Title slide layout"], ["section", "Section slide layout"], ["content", "Content slide layout"]];
    for (const [role, label] of roles)
      new Setting(containerEl).setName(label).addDropdown((dropdown) => {
        dropdown.addOption("", "Automatic");
        for (const name of names) dropdown.addOption(name, name);
        dropdown.setValue(plugin.settings.layouts[role] ?? "").onChange(async (value) => {
          plugin.settings.layouts[role] = value || undefined;
          await save();
        });
      });
  }
}
