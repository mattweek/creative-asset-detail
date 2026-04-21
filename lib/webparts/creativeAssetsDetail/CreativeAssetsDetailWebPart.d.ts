import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
export interface ICreativeAssetsDetailWebPartProps {
}
export default class CreativeAssetsDetailWebPart extends BaseClientSideWebPart<ICreativeAssetsDetailWebPartProps> {
    render(): void;
    private _renderMessage;
    /** parse projectID from URL (accepts projectID, projectId, or id) */
    private _getProjectIdFromQuery;
    private _loadItem;
    private _mapItem;
    private _buildHtml;
}
//# sourceMappingURL=CreativeAssetsDetailWebPart.d.ts.map