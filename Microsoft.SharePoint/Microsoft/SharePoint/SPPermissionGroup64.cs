using System;

namespace Microsoft.SharePoint;

/// <summary>Represents the permissions available for role definitions on a Web site.</summary>
[Flags]
public enum SPPermissionGroup64 : ulong
{
	/// <summary>Has no permissions on the Web site.</summary>
	None = 0uL,
	/// <summary>Has limited permissions to view specific pages and page elements. Has access to a specific list but not to the entire site. Includes the following base permissions (see <see cref="T:Microsoft.SharePoint.SPBasePermission" />): Open, BrowseUserInfo, ViewFormPages, UseClientIntegration, UseRemoteAPIs.</summary>
	Guest = 0x3008011000uL,
	/// <summary>Has read-only access to the Web site and cannot add content. Has permissions to view items, personalize Web Parts, use alerts, and create a Web site. In addition to the base permissions of Guest, includes the following base permissions (see <see cref="T:Microsoft.SharePoint.SPBasePermission" />): ViewPages, ViewListItems, OpenItems, ViewVersions, CreateAlerts, CreateSSCSite.</summary>
	Reader = 0xB008431061uL,
	/// <summary>Has Reader permissions, as well as permissions to add and edit items, manage personal groups and views, and personalize Web Parts Pages. Cannot create lists or document libraries, but can add content to existing ones. In addition to the base permissions of Reader, includes the following base permissions (see <see cref="T:Microsoft.SharePoint.SPBasePermission" />): BrowseDirectories, ManagePersonalViews, UpdatePersonalWebParts, AddDelPrivateWebParts, AddListItems, EditListItems, DeleteListItems, DeleteVersions, EditMyUserInfo.</summary>
	Contributor = 0x1B03C4312EFuL,
	Editor = 0x1B03C431AEFuL,
	/// <summary>Has Contributor permissions, plus permissions to cancel check-out, delete items, manage lists, and add and customize pages. Can modify the structure of the site and create lists or document libraries. In addition to the base permissions of Contributor, includes the following base permissions (see <see cref="T:Microsoft.SharePoint.SPBasePermission" />): AddAndCustomizePages, ManageLists, ApproveItems, ApplyThemeAndBorder, ApplyStyleSheets, CancelCheckout.</summary>
	WebDesigner = 0x1B03C5F1BFFuL,
	/// <summary>Has full control of the Web site, including the ability to manage groups and to view usage data. Includes the FullMask base permission (see <see cref="T:Microsoft.SharePoint.SPBasePermission" />).</summary>
	Administrator = 0x7FFFFFFFFFFFFFFFuL,
	/// <summary>Has all permissions on the Web site. Includes the base permissions of Administrator.</summary>
	All = 0x7FFFFFFFFFFFFFFFuL,
	/// <summary>Has valid permissions for the site. Includes the following base permissions (see <see cref="T:Microsoft.SharePoint.SPBasePermission" />): ViewListItems, ViewFormPages,AddListItems, EditListItems, DeleteListItems, ApproveItems, CancelCheckout, ManagePersonalViews, ManageLists, Open, ViewPages, AddAndCustomizePages, ApplyThemeAndBorder, ApplyStyleSheets, ViewUsageData, CreateSSCSite, ManageSubwebs, CreateGroups, ManagePermissions, BrowseDirectories, BrowseUserInfo, AddDelPrivateWebParts, UpdatePersonalWebParts, ManageWeb, UseRemoteAPIs, EditMyUserInfo, EnumeratePermissions, OpenItems, ViewVersions, DeleteVersions, ManageAlerts, CreateAlerts.</summary>
	ValidPermissions = 0x400001E0FFFF3BFFuL
}
