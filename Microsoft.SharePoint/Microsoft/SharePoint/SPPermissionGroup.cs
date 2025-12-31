using System;

namespace Microsoft.SharePoint;

/// <summary>Represents the permissions available for role definitions on a Web site. This enumeration is obsolete. Use the <see cref="T:Microsoft.SharePoint.SPPermissionGroup64" /> enumeration instead.</summary>
[Flags]
public enum SPPermissionGroup
{
	/// <summary>Has no permissions on the Web site.</summary>
	None = 0,
	/// <summary>Has limited permissions to view specific pages and page elements. Has access to a specific list but not to the entire site.</summary>
	Guest = 0x8010000,
	/// <summary>Has read-only access to the Web site and cannot add content. Has permissions to view items, personalize Web Parts, use alerts, and create a Web site.</summary>
	Reader = 0x8430001,
	/// <summary>Has Reader permissions, as well as permissions to add and edit items, manage personal groups and views, and personalize Web Parts Pages. Cannot create lists or document libraries, but can add content to existing ones.</summary>
	Contributor = 0x3D43020F,
	Editor = 0x3D430A0F,
	/// <summary>Has Contributor permissions, plus permissions to cancel check-out, delete items, manage lists, and add and customize pages. Can modify the structure of the site and create lists or document libraries.</summary>
	WebDesigner = 0x3D5F0B0F,
	/// <summary>Has full control of the Web site, including the ability to manage role definitions and groups and to view usage data.</summary>
	Administrator = -1,
	/// <summary>Has all permissions on the Web site.</summary>
	All = -1,
	/// <summary>Has valid permissions for the site.</summary>
	ValidPermissions = 0x7FFF6F0F
}
