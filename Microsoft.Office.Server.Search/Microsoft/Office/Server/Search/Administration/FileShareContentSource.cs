using System.Security.Permissions;
using Microsoft.Office.Server.Search.Internal.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a content source for file share content.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class FileShareContentSource : HierarchicalContentSource
{
	private static string[] fileshareProtocols = new string[2] { "file", "sps" };

	public override ContentSourceType Type => ContentSourceType.File;

	internal FileShareContentSource(ContentSourceCollection parent, string name)
		: base(parent, name)
	{
		base.AllowedProtocols = fileshareProtocols;
	}

	internal FileShareContentSource(ContentSourceCollection parent, Microsoft.Office.Server.Search.Internal.Administration.ContentSourceInternal settings)
		: base(parent, settings.name)
	{
		RestoreState(settings);
		base.AllowedProtocols = fileshareProtocols;
	}

	internal new void RestoreState(Microsoft.Office.Server.Search.Internal.Administration.ContentSourceInternal settings)
	{
		base.RestoreState(settings);
	}
}
