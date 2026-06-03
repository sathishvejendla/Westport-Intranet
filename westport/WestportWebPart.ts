import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

// ─── PnPjs v3 — correct imports ───────────────────────────────────────────────
import { spfi, SPFx, SPFI } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/site-users/web";

import * as strings from 'WestportWebPartStrings';
import Westport from './components/Westport';
import { IWestportProps, UserRole } from './components/IWestportProps';

// ─── Update this to match your SharePoint site group name exactly ─────────────
const MANAGER_GROUP_NAME = 'Westports Managers';

export interface IWestportWebPartProps {
  description: string;
}

export default class WestportWebPart extends BaseClientSideWebPart<IWestportWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';
  private _userRole: UserRole = 'TeamMember';
  private _currentUserName: string = '';
  private _currentUserEmail: string = '';
  private _sp!: SPFI;

  // ─── RENDER ────────────────────────────────────────────────────────────────
  public render(): void {
    const element: React.ReactElement<IWestportProps> = React.createElement(
      Westport,
      {
        description: this.properties.description,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this._currentUserName,
        userRole: this._userRole,
        currentUserName: this._currentUserName,
        currentUserEmail: this._currentUserEmail,
        sp: this._sp,
      }
    );
    ReactDom.render(element, this.domElement);
  }

  // ─── INIT ──────────────────────────────────────────────────────────────────
  protected async onInit(): Promise<void> {
    // 1. PnPjs v3 — scoped to this webpart context
    this._sp = spfi().using(SPFx(this.context));

    // 2. Environment message
    this._environmentMessage = await this._getEnvironmentMessage();

    // 3. Current user
    this._currentUserName = this.context.pageContext.user.displayName;
    this._currentUserEmail = this.context.pageContext.user.email;

    // 4. Role from SharePoint group membership
    this._userRole = await this._resolveUserRole();
  }

  // ─── ROLE RESOLUTION ───────────────────────────────────────────────────────
  private async _resolveUserRole(): Promise<UserRole> {
    try {
      const groups = await this._sp.web.currentUser.groups();
      const groupNames = groups.map((g: { Title: string }) => g.Title);

      if (groupNames.indexOf(MANAGER_GROUP_NAME) !== -1) {
        return 'Manager';
      }

      // Site admins also get Manager access
      const isSiteAdmin = this.context.pageContext.legacyPageContext?.isSiteAdmin;
      if (isSiteAdmin) {
        return 'Manager';
      }

      return 'TeamMember';
    } catch (err) {
      console.warn('[Westport] Role resolution failed, defaulting to TeamMember.', err);
      return 'TeamMember';
    }
  }

  // ─── ENVIRONMENT MESSAGE ───────────────────────────────────────────────────
  private _getEnvironmentMessage(): Promise<string> {
    if (!!this.context.sdks.microsoftTeams) {
      return this.context.sdks.microsoftTeams.teamsJs.app.getContext()
        .then(context => {
          let msg = '';
          switch (context.app.host.name) {
            case 'Office':
              msg = this.context.isServedFromLocalhost
                ? strings.AppLocalEnvironmentOffice
                : strings.AppOfficeEnvironment;
              break;
            case 'Outlook':
              msg = this.context.isServedFromLocalhost
                ? strings.AppLocalEnvironmentOutlook
                : strings.AppOutlookEnvironment;
              break;
            case 'Teams':
            case 'TeamsModern':
              msg = this.context.isServedFromLocalhost
                ? strings.AppLocalEnvironmentTeams
                : strings.AppTeamsTabEnvironment;
              break;
            default:
              msg = strings.UnknownEnvironment;
          }
          return msg;
        });
    }
    return Promise.resolve(
      this.context.isServedFromLocalhost
        ? strings.AppLocalEnvironmentSharePoint
        : strings.AppSharePointEnvironment
    );
  }

  // ─── THEME ─────────────────────────────────────────────────────────────────
  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) return;
    this._isDarkTheme = !!currentTheme.isInverted;
    const { semanticColors } = currentTheme;
    if (semanticColors) {
      this.domElement.style.setProperty('--bodyText', semanticColors.bodyText || null);
      this.domElement.style.setProperty('--link', semanticColors.link || null);
      this.domElement.style.setProperty('--linkHovered', semanticColors.linkHovered || null);
    }
  }

  // ─── LIFECYCLE ─────────────────────────────────────────────────────────────
  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  // ─── PROPERTY PANE ─────────────────────────────────────────────────────────
  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: strings.PropertyPaneDescription },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('description', {
                  label: strings.DescriptionFieldLabel
                })
              ]
            }
          ]
        }
      ]
    };
  }
}