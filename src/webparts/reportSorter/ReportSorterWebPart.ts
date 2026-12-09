import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import { type IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import ReportSorter from './components/ReportSorter';
import { IReportSorterProps } from './components/IReportSorterProps';
import { Graph } from './services/graph';
import { DEFAULT_CONFIG, IAppConfig } from './services/config';
import { loadTenantOverride } from './services/spOverride';

export interface IReportSorterWebPartProps {
  siteUrl?: string;
  rootFolder?: string;
  rosterSiteUrl?: string;
  rosterFilePath?: string;
  homeroomSheet?: string;
  studentSheet?: string;
}

export default class ReportSorterWebPart extends BaseClientSideWebPart<IReportSorterWebPartProps> {
  private _isDarkTheme: boolean = false;
  private _root: Root | undefined;
  private _graph: Graph | undefined;
  private _tenantOverride: Partial<IAppConfig> = {};
  private _appLink: string | undefined;
  private _initialFeature: string | undefined;

  protected async onInit(): Promise<void> {
    const provider = await this.context.aadTokenProviderFactory.getTokenProvider();
    // SPFx의 둘째 인자는 useCachedToken(캐시 사용 여부): Graph가 넘기는 forceRefresh와 뜻이 반대다
    this._graph = new Graph({ getToken: (resource, forceRefresh) => provider.getToken(resource, !forceRefresh) });
    this._tenantOverride = await loadTenantOverride(this.context.spHttpClient, this.context.pageContext.web.absoluteUrl);
    this._appLink = await this._findAppLink();
  }

  /** Teams 안에서 열렸으면 이 앱으로 바로 가는 링크, 아니면 지금 페이지 주소 */
  private async _findAppLink(): Promise<string | undefined> {
    try {
      const teams = this.context.sdks.microsoftTeams;
      if (teams) {
        const ctx = await teams.teamsJs.app.getContext();
        if (ctx.page.subPageId) this._initialFeature = ctx.page.subPageId;
        const appId = ctx.app.appId ? ctx.app.appId.toString() : '';
        if (appId && ctx.page.id) return `https://teams.microsoft.com/l/entity/${appId}/${encodeURIComponent(ctx.page.id)}`;
        return undefined;
      }
    } catch {
      /* 무시 */
    }
    return window.location.href.split('#')[0];
  }

  /** 우선순위: 웹파트 속성(SharePoint 페이지에서 설정) > 테넌트 속성 > 기본값 */
  private get config(): IAppConfig {
    const p = this.properties;
    const pick = <K extends keyof IAppConfig>(k: K): IAppConfig[K] =>
      ((p as Record<string, unknown>)[k] as IAppConfig[K]) || this._tenantOverride[k] || DEFAULT_CONFIG[k];
    return {
      siteUrl: pick('siteUrl'),
      rootFolder: pick('rootFolder'),
      rosterSiteUrl: pick('rosterSiteUrl'),
      rosterFilePath: pick('rosterFilePath'),
      homeroomSheet: pick('homeroomSheet'),
      studentSheet: pick('studentSheet')
    };
  }

  public render(): void {
    const element: React.ReactElement<IReportSorterProps> = React.createElement(ReportSorter, {
      graph: this._graph as Graph,
      config: this.config,
      isDarkTheme: this._isDarkTheme,
      appLink: this._appLink,
      initialFeature: this._initialFeature
    });
    if (!this._root) this._root = createRoot(this.domElement);
    this._root.render(element);
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) return;
    const dark = !!currentTheme.isInverted;
    if (dark !== this._isDarkTheme) {
      this._isDarkTheme = dark;
      if (this._root) this.render();
    }
  }

  protected onDispose(): void {
    this._root?.unmount();
    this._root = undefined;
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: '비워 두면 기본값(또는 테넌트 속성 ReportSorterConfig)을 사용합니다.' },
          groups: [
            {
              groupName: '저장 위치',
              groupFields: [
                PropertyPaneTextField('siteUrl', { label: '보고서 저장 사이트 주소', placeholder: DEFAULT_CONFIG.siteUrl }),
                PropertyPaneTextField('rootFolder', { label: "'문서' 안의 최상위 폴더", placeholder: DEFAULT_CONFIG.rootFolder })
              ]
            },
            {
              groupName: '명단 엑셀',
              groupFields: [
                PropertyPaneTextField('rosterSiteUrl', { label: '명단 엑셀이 있는 사이트(비우면 위와 같음)' }),
                PropertyPaneTextField('rosterFilePath', { label: "'문서' 기준 파일 경로", multiline: true }),
                PropertyPaneTextField('homeroomSheet', { label: '담임 명단 시트 이름', placeholder: DEFAULT_CONFIG.homeroomSheet }),
                PropertyPaneTextField('studentSheet', { label: '학생 명단 시트 이름', placeholder: DEFAULT_CONFIG.studentSheet })
              ]
            }
          ]
        }
      ]
    };
  }
}
