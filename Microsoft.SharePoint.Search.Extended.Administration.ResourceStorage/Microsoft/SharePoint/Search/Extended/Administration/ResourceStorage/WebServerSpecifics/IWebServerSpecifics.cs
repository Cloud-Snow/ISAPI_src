using System;

namespace Microsoft.SharePoint.Search.Extended.Administration.ResourceStorage.WebServerSpecifics;

internal interface IWebServerSpecifics
{
	Uri ListScript { get; }
}
