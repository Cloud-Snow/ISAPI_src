using System;

namespace Microsoft.SharePoint.Search.Extended.Administration.ResourceStorage.WebServerSpecifics;

internal class IIS7Specifics : IWebServerSpecifics
{
	public Uri ListScript => new Uri("/config/ListResources.aspx", UriKind.Relative);
}
