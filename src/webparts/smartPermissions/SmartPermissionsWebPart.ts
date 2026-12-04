import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneDropdown,
  PropertyPaneTextField,
  PropertyPaneToggle,
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import type { IReadonlyTheme } from '@microsoft/sp-component-base';
import * as React from 'react';
import * as ReactDom from 'react-dom';

import { App, AppView, IBrandColors } from './components/App';
import { SharePointService } from './services/SharePointService';
import { ExcelExportService } from './services/ExcelExportService';
import * as strings from 'SmartPermissionsWebPartStrings';

export interface ISmartPermissionsWebPartProps {
  defaultView: AppView;
  hideReport?: boolean;
  hideExplorer?: boolean;
  hideUserAccess?: boolean;
  /** Site the part opens on instead of the page's own site. */
  defaultSiteUrl?: string;
  /** When true, Change URL is hidden so viewers can't point the part at another site. */
  lockSiteUrl?: boolean;
  /** Defaults for the scan settings, used until a viewer changes them in Settings. */
  defaultIncludeHidden?: boolean;
  defaultExcludeLimitedAccess?: boolean;
  defaultExcludeSharingLinks?: boolean;
}

export default class SmartPermissionsWebPart extends BaseClientSideWebPart<ISmartPermissionsWebPartProps> {
  private _sp: SharePointService;
  private _excel: ExcelExportService;
  private _isInverted = false;
  /** Set as onInit's last step. SPFx raises onThemeChanged (and may render) before onInit. */
  private _partReady = false;
  private _brandColors: IBrandColors = {
    primary:  '#0078d4',
    darkAlt:  '#106ebe',
    dark:     '#005a9e',
    darker:   '#004578',
    light:    '#c7e0f4',
    lighter:  '#deecf9',
  };

  protected onInit(): Promise<void> {
    // Initialize services first so this._sp is defined before any render() call.
    try {
      this._sp = new SharePointService(this.context);
      this._excel = new ExcelExportService();
    } catch (err: any) {
      return Promise.reject(
        new Error(`[SmartPermissions] Service init failed: ${err?.message ?? String(err)}
${err?.stack ?? ''}`)
      );
    }

    return super.onInit().then(() => {
      this._partReady = true;
    });
  }

  // SPFx calls this BEFORE onInit with the first theme, and again whenever the site theme
  // changes. Store the theme but only repaint once initialized: before onInit,
  // this.properties/this.context are not populated and rendering would throw inside host
  // code (surfacing only as "[object Object]"). SPFx renders after onInit resolves anyway.
  protected onThemeChanged(theme: IReadonlyTheme | undefined): void {
    const p = theme?.palette;
    this._isInverted = !!theme?.isInverted;
    if (p?.themePrimary) {
      this._brandColors = {
        primary:  p.themePrimary,
        darkAlt:  p.themeDarkAlt  ?? p.themePrimary,
        dark:     p.themeDark     ?? p.themePrimary,
        darker:   p.themeDarker   ?? p.themeDark ?? p.themePrimary,
        light:    p.themeLight    ?? '#c7e0f4',
        lighter:  p.themeLighter  ?? '#deecf9',
      };
    }
    if (!this._partReady) return;
    this.render();
  }

  public render(): void {
    // First statement, before any getter: not initialized yet — SPFx renders again later.
    if (!this._partReady || !this._sp) return;
    try {
      const element = React.createElement(App, {
        context: this.context,
        sp: this._sp,
        excel: this._excel,
        defaultView: this.properties.defaultView ?? 'home',
        hiddenViews: [
          this.properties.hideReport ? 'report' : undefined,
          this.properties.hideExplorer ? 'explorer' : undefined,
          this.properties.hideUserAccess ? 'userAccess' : undefined,
        ].filter((v): v is AppView => !!v),
        defaultSiteUrl: this.properties.defaultSiteUrl,
        lockSiteUrl: !!this.properties.lockSiteUrl,
        defaultIncludeHidden: !!this.properties.defaultIncludeHidden,
        defaultExcludeLimitedAccess: !!this.properties.defaultExcludeLimitedAccess,
        defaultExcludeSharingLinks: !!this.properties.defaultExcludeSharingLinks,
        brandColors: this._brandColors,
        isInverted: this._isInverted,
      });
      ReactDom.render(element, this.domElement);
    } catch (err: any) {
      const msg = err?.message ?? String(err);
      const stack = err?.stack ?? '(no stack)';
      this.domElement.innerHTML =
        `<div style="padding:16px;font-family:Consolas,monospace;font-size:13px;` +
        `background:#fff3f3;color:#242424;border:1px solid #c00;border-radius:4px;margin:8px">` +
        `<strong style="color:#c00;font-size:14px">Smart Permissions — Startup Error</strong><br><br>` +
        `<strong>Message:</strong> ${this._escHtml(msg)}<br><br>` +
        `<strong>Stack:</strong><pre style="font-size:11px;white-space:pre-wrap;` +
        `background:#f5f5f5;padding:8px;margin:4px 0;border-radius:2px">` +
        `${this._escHtml(stack)}</pre></div>`;
    }
  }

  private _escHtml(s: string): string {
    return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  // Property changes apply when the author clicks Apply, not on every keystroke: the site
  // URL field would otherwise reset the connected site and remount the tools per character.
  protected get disableReactivePropertyChanges(): boolean {
    return true;
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [{
        header: { description: strings.PropertyPane_HeaderDescription },
        groups: [
          {
            groupName: strings.PropertyPane_GroupName,
            groupFields: [
              PropertyPaneDropdown('defaultView', {
                label: strings.PropertyPane_DefaultViewLabel,
                options: [
                  { key: 'home', text: strings.PropertyPane_View_Home },
                  { key: 'report', text: strings.PropertyPane_View_Report },
                  { key: 'explorer', text: strings.PropertyPane_View_Explorer },
                  { key: 'userAccess', text: strings.PropertyPane_View_UserAccess },
                ],
                selectedKey: this.properties.defaultView ?? 'home',
              }),
            ],
          },
          {
            groupName: strings.PropertyPane_ToolsGroupName,
            groupFields: [
              PropertyPaneToggle('hideReport', { label: strings.PropertyPane_HideReport }),
              PropertyPaneToggle('hideExplorer', { label: strings.PropertyPane_HideExplorer }),
              PropertyPaneToggle('hideUserAccess', { label: strings.PropertyPane_HideUserAccess }),
            ],
          },
          {
            groupName: strings.PropertyPane_SiteGroupName,
            groupFields: [
              PropertyPaneTextField('defaultSiteUrl', {
                label: strings.PropertyPane_DefaultSiteUrlLabel,
                description: strings.PropertyPane_DefaultSiteUrlDescription,
              }),
              PropertyPaneToggle('lockSiteUrl', { label: strings.PropertyPane_LockSiteUrl }),
            ],
          },
          {
            groupName: strings.PropertyPane_DefaultsGroupName,
            groupFields: [
              PropertyPaneToggle('defaultIncludeHidden', { label: strings.IncludeHiddenLabel }),
              PropertyPaneToggle('defaultExcludeLimitedAccess', { label: strings.ExcludeLimitedAccessLabel }),
              PropertyPaneToggle('defaultExcludeSharingLinks', { label: strings.ExcludeSharingLinksLabel }),
            ],
          },
        ],
      }],
    };
  }
}
