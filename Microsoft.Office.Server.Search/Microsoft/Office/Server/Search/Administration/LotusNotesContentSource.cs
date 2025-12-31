using System.Security.Permissions;
using Microsoft.Office.Server.Search.Internal.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a content source for Lotus Notes content.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class LotusNotesContentSource : HierarchicalContentSource
{
	private static string[] lotusProtocols = new string[1] { "notes" };

	public override ContentSourceType Type => ContentSourceType.LotusNotes;

	internal LotusNotesContentSource(ContentSourceCollection parent, string name)
		: base(parent, name)
	{
		base.AllowedProtocols = lotusProtocols;
	}

	internal LotusNotesContentSource(ContentSourceCollection parent, Microsoft.Office.Server.Search.Internal.Administration.ContentSourceInternal settings)
		: base(parent, settings.name)
	{
		RestoreState(settings);
		base.AllowedProtocols = lotusProtocols;
	}

	internal new void RestoreState(Microsoft.Office.Server.Search.Internal.Administration.ContentSourceInternal settings)
	{
		base.RestoreState(settings);
	}
}
