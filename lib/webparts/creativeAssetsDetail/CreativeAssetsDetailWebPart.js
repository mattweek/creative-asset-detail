var __extends = (this && this.__extends) || (function () {
    var extendStatics = function (d, b) {
        extendStatics = Object.setPrototypeOf ||
            ({ __proto__: [] } instanceof Array && function (d, b) { d.__proto__ = b; }) ||
            function (d, b) { for (var p in b) if (Object.prototype.hasOwnProperty.call(b, p)) d[p] = b[p]; };
        return extendStatics(d, b);
    };
    return function (d, b) {
        if (typeof b !== "function" && b !== null)
            throw new TypeError("Class extends value " + String(b) + " is not a constructor or null");
        extendStatics(d, b);
        function __() { this.constructor = d; }
        d.prototype = b === null ? Object.create(b) : (__.prototype = b.prototype, new __());
    };
})();
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient } from '@microsoft/sp-http';
import { escape } from '@microsoft/sp-lodash-subset';
var CreativeAssetsDetailWebPart = /** @class */ (function (_super) {
    __extends(CreativeAssetsDetailWebPart, _super);
    function CreativeAssetsDetailWebPart() {
        return _super !== null && _super.apply(this, arguments) || this;
    }
    CreativeAssetsDetailWebPart.prototype.render = function () {
        var _this = this;
        this.domElement.innerHTML = "<div id=\"creativeAssetsDetail_root\">Loading Creative Asset...</div>";
        var projectId = this._getProjectIdFromQuery();
        if (!projectId) {
            this._renderMessage('No projectID found in URL.');
            return;
        }
        this._loadItem(projectId)
            .then(function (item) {
            if (!item) {
                _this._renderMessage("No item with ID ".concat(projectId, " found in list \"Creative Assets Catalog\"."));
                return;
            }
            // eslint-disable-next-line no-console
            console.log('SP Item:', item);
            var mapped = _this._mapItem(item);
            var html = _this._buildHtml(mapped);
            _this.domElement.innerHTML = html;
        })
            .catch(function (err) {
            // eslint-disable-next-line no-console
            console.error(err);
            _this._renderMessage('Error loading item (see console).');
        });
    };
    CreativeAssetsDetailWebPart.prototype._renderMessage = function (msg) {
        this.domElement.innerHTML = "<div style=\"color:#b00\">".concat(escape(msg), "</div>");
    };
    /** parse projectID from URL (accepts projectID, projectId, or id) */
    CreativeAssetsDetailWebPart.prototype._getProjectIdFromQuery = function () {
        try {
            var params = new URLSearchParams(window.location.search);
            var id = params.get('projectID') || params.get('projectId') || params.get('id');
            if (!id) {
                return null;
            }
            var n = parseInt(id, 10);
            return isNaN(n) ? null : n;
        }
        catch (_a) {
            return null;
        }
    };
    CreativeAssetsDetailWebPart.prototype._loadItem = function (id) {
        var selectFields = [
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
        var requestUrl = "".concat(this.context.pageContext.web.absoluteUrl) +
            "/_api/web/lists/getbytitle('Creative Assets Catalog')/items(".concat(id, ")") +
            "?$select=".concat(selectFields);
        return this.context.spHttpClient
            .get(requestUrl, SPHttpClient.configurations.v1)
            .then(function (response) {
            if (!response.ok) {
                return response.text().then(function (txt) {
                    // eslint-disable-next-line no-console
                    console.error('Response body:', txt);
                    throw new Error("HTTP ".concat(response.status, " - ").concat(response.statusText));
                });
            }
            return response.json();
        });
    };
    CreativeAssetsDetailWebPart.prototype._mapItem = function (item) {
        var get = function (key) {
            return item[key];
        };
        var normalize = function (val) {
            if (val === null || val === undefined) {
                return '';
            }
            if (Array.isArray(val)) {
                return val.join(', ');
            }
            if (typeof val === 'object') {
                var results = val.results;
                if (Array.isArray(results)) {
                    return results.join(', ');
                }
                try {
                    return JSON.stringify(val);
                }
                catch (_a) {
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
        var wfProjectLinkField = get('WFProjectLink');
        var wfProjectLink = typeof wfProjectLinkField === 'string'
            ? wfProjectLinkField
            : (wfProjectLinkField === null || wfProjectLinkField === void 0 ? void 0 : wfProjectLinkField.Url) || (wfProjectLinkField === null || wfProjectLinkField === void 0 ? void 0 : wfProjectLinkField.url) || '';
        var mapped = {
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
    };
    CreativeAssetsDetailWebPart.prototype._buildHtml = function (m) {
        return "\n      <div align=\"left\" valign=\"top\" style=\"font-family:'inventionregular'; font-size:14px\">\n        <strong>".concat(escape(m.Title), "</strong>\n        <br>\n        <a style=\"color:#00857c; font-size:16px; font-weight:700\"\n           href=\"").concat(escape(m.WFProjectLink || '#'), "\"\n           target=\"_blank\" rel=\"noopener noreferrer\">\n          ").concat(escape(m.WFProjectName), "\n        </a>\n\n        <br><br>\n        <strong>Division</strong> - ").concat(escape(m.Division), "\n        <br><strong>Region</strong> - ").concat(escape(m.Region), "\n\n        <br><br>\n        <strong>Brief Description</strong> - ").concat(escape(m.BriefDescription), "\n        <br><strong>Complexity</strong> - ").concat(escape(m.Complexity), "\n        <br><strong>Project Type</strong> - ").concat(escape(m.ProjectType), "\n        <br><strong>Project Deliverables</strong> - ").concat(escape(m.ProjectDeliverable || 'Powerpoint, Graphic'), "\n        <br><strong>Features</strong> - ").concat(escape(m.Features), "\n        <br><br>\n      </div>\n    ");
    };
    return CreativeAssetsDetailWebPart;
}(BaseClientSideWebPart));
export default CreativeAssetsDetailWebPart;
//# sourceMappingURL=CreativeAssetsDetailWebPart.js.map