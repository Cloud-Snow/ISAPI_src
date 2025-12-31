using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ManagedResult : SearchSetting, Describable, Identifiable
{
	Uri Uri { get; set; }

	string Teaser { get; set; }

	string TeaserContentType { get; set; }

	short Position { get; set; }
}
