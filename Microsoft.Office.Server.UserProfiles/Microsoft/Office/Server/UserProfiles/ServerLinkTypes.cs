using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the types of published link to a Windows SharePoint Services 3.0 site that is targeted to the current user. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ServerLinkTypes
{
	/// <summary>Specifies a SharePoint site.</summary>
	public const long SharePointSite = 1L;

	/// <summary>Specifies a personalization site.</summary>
	public const long PersonalSite = 2L;

	/// <summary>Specifies a portal site.</summary>
	public const long PortalSite = 4L;

	/// <summary>Specifies a project workspace.</summary>
	public const long ProjectWorkspace = 8L;

	/// <summary>Specifies a document repository for large documents.</summary>
	public const long BigDocumentRepository = 16777216L;

	/// <summary>Specifies a document library.</summary>
	public const long DocumentLibrary = 33554432L;

	/// <summary>Specifies a data connection library.</summary>
	public const long DataConnectionLibrary = 67108864L;

	public const long SlideLibrary = 134217728L;

	public const long AssetLibrary = 268435456L;

	public const long ProcessRepository = 536870912L;

	/// <summary>No published link to a site is specified.</summary>
	public const long None = 0L;

	/// <summary>Specifies a user profile site.</summary>
	public const long ProfileSite = 72057594037927936L;

	/// <summary>Specifies a document library on My Site.</summary>
	public const long MySiteDocumentLibrary = 144115188075855872L;

	/// <summary>Specifies a personal document library synchronization on My Site.</summary>
	public const long MySitePersonalDocLibSync = 288230376151711744L;

	/// <summary>Specifies a shared document library synchronization on My Site.</summary>
	public const long MySiteSharedDocLibSync = 576460752303423488L;

	public const long TemplateSource = 1152921504606846976L;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.ServerLinkTypes" /> class.</summary>
	public ServerLinkTypes()
	{
	}
}
