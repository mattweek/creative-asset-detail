import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient } from '@microsoft/sp-http';
import { escape } from '@microsoft/sp-lodash-subset';

export interface ICreativeAssetsDetailWebPartProps {
  // no properties required
}

interface ICreativeAssetsMappedItem {
  Title: string;
  WFProjectName: string;
  WFProjectLink: string;
  Division: string;
  Region: string;
  BriefDescription: string;
  Complexity: string;
  ProjectType: string;
  ProjectDeliverable: string;
  Features: string;
  Thumbnails: string;
  _rawKeys: string[];
}

export default class CreativeAssetsDetailWebPart
  extends BaseClientSideWebPart<ICreativeAssetsDetailWebPartProps> {

  public render(): void {
    this.domElement.innerHTML = `<div id="creativeAssetsDetail_root">Loading Creative Asset...</div>`;

    const projectId = this._getProjectIdFromQuery();
    if (!projectId) {
      this._renderMessage('No projectID found in URL.');
      return;
    }

    this._loadItem(projectId)
      .then((item) => {
        if (!item) {
          this._renderMessage(`No item with ID ${projectId} found in list "Creative Assets Catalog".`);
          return;
        }

        // eslint-disable-next-line no-console
        console.log('SP Item:', item);

        const mapped = this._mapItem(item);
        const html = this._buildHtml(mapped);
        this.domElement.innerHTML = html;
      })
      .catch((err: Error) => {
        // eslint-disable-next-line no-console
        console.error(err);
        this._renderMessage('Error loading item (see console).');
      });
  }

  private _renderMessage(msg: string): void {
    this.domElement.innerHTML = `<div style="color:#b00">${escape(msg)}</div>`;
  }

  /** parse projectID from URL (accepts projectID, projectId, or id) */
  private _getProjectIdFromQuery(): number | null {
    try {
      const params = new URLSearchParams(window.location.search);
      const id = params.get('projectID') || params.get('projectId') || params.get('id');
      if (!id) {
        return null;
      }

      const n = parseInt(id, 10);
      return isNaN(n) ? null : n;
    } catch {
      return null;
    }
  }

  private _loadItem(id: number): Promise<Record<string, unknown>> {
    const selectFields = [
      'Id',
      'Title',
      'WFProjectName',
      'WFProjectLink',
      'Division_x002f_Portfolio',
      'Region',
      'BriefDescription',
      'ProjectDeliverable',
      'ProjectTrype',
      'Complexity',
      'Features',
      'Thumbnails'
    ].join(',');

    const requestUrl =
      `${this.context.pageContext.web.absoluteUrl}` +
      `/_api/web/lists/getbytitle('Creative Assets Catalog')/items(${id})` +
      `?$select=${selectFields}`;

    return this.context.spHttpClient
      .get(requestUrl, SPHttpClient.configurations.v1)
      .then((response) => {
        if (!response.ok) {
          return response.text().then((txt) => {
            // eslint-disable-next-line no-console
            console.error('Response body:', txt);
            throw new Error(`HTTP ${response.status} - ${response.statusText}`);
          });
        }

        return response.json() as Promise<Record<string, unknown>>;
      });
  }

  private _mapItem(item: Record<string, unknown>): ICreativeAssetsMappedItem {
    const get = (key: string): unknown => {
      return item[key];
    };

    const normalize = (val: unknown): string => {
      if (val === null || val === undefined) {
        return '';
      }

      if (Array.isArray(val)) {
        return val.join(', ');
      }

      if (typeof val === 'object') {
        const results = (val as { results?: string[] }).results;
        if (Array.isArray(results)) {
          return results.join(', ');
        }
        try {
          return JSON.stringify(val);
        } catch {
          return String(val);
        }
      }

      if (typeof val === 'string') {
        if (val.indexOf(';#') > -1) {
          return val.split(';#').filter(Boolean).join(', ');
        }
        return val;
      }

      return String(val);
    };

    const wfProjectLinkField = get('WFProjectLink') as
      | { Url?: string; url?: string }
      | string
      | undefined;

    const wfProjectLink =
      typeof wfProjectLinkField === 'string'
        ? wfProjectLinkField
        : wfProjectLinkField?.Url || wfProjectLinkField?.url || '';

    const mapped: ICreativeAssetsMappedItem = {
      Title: normalize(get('Title')),
      WFProjectName: normalize(get('WFProjectName')),
      WFProjectLink: wfProjectLink,
      Division: normalize(get('Division_x002f_Portfolio')),
      Region: normalize(get('Region')),
      BriefDescription: normalize(get('BriefDescription')),
      Complexity: normalize(get('Complexity')),
      ProjectType: normalize(get('ProjectTrype')),
      ProjectDeliverable: normalize(get('ProjectDeliverable')),
      Features: normalize(get('Features')),
      Thumbnails: normalize(get('Thumbnails')),
      _rawKeys: Object.keys(item)
    };

    // eslint-disable-next-line no-console
    console.log('Mapped item:', mapped);

    return mapped;
  }

  private _buildHtml(m: ICreativeAssetsMappedItem): string {
    return `
      <div align="left" valign="top" style="font-family:'inventionregular'; font-size:14px">
        <strong>${escape(m.Title)}</strong>
        <br>
        <a style="color:#00857c; font-size:16px; font-weight:700"
           href="${escape(m.WFProjectLink || '#')}"
           target="_blank" rel="noopener noreferrer">
          ${escape(m.WFProjectName)}
        </a>

        <br><br>
        <strong>Division</strong> - ${escape(m.Division)}
        <br><strong>Region</strong> - ${escape(m.Region)}

        <br><br>
        <strong>Brief Description</strong> - ${escape(m.BriefDescription)}
        <br><strong>Complexity</strong> - ${escape(m.Complexity)}
        <br><strong>Project Type</strong> - ${escape(m.ProjectType)}
        <br><strong>Project Deliverables</strong> - ${escape(m.ProjectDeliverable || 'Powerpoint, Graphic')}
        <br><strong>Features</strong> - ${escape(m.Features)}
        <br><br>
      </div>
    `;
  }
}
