using System;

namespace Microsoft.SharePoint;

/// <summary>Specifies the rights that apply to users, site groups, and cross-site groups.</summary>
[Flags]
[Obsolete("Use SPBasePermissions instead")]
public enum SPRights
{
	/// <summary>Value: 0x00000000. Has no permissions on the Web site. Not available through the user interface. Groups: N/A.</summary>
	EmptyMask = 0,
	/// <summary>Value: 0x00000001. View items in lists, documents in document libraries, and view Web discussion comments. Groups: Reader, Contributor, Web Designer, Administrator.</summary>
	ViewListItems = 1,
	/// <summary>Value: 0x00000002. Add items to lists, add documents to document libraries, and add Web discussion comments. Groups: Contributor, Web Designer, Administrator.</summary>
	AddListItems = 2,
	/// <summary>Value: 0x00000004. Edit items in lists, edit documents in document libraries, edit Web discussion comments in documents, and customize Web Part Pages in document libraries. Groups: Contributor, Web Designer, Administrator.</summary>
	EditListItems = 4,
	/// <summary>Value: 0x00000008. Delete items from a list, documents from a document library, and Web discussion comments in documents. Groups: Contributor, WebDesigner, Administrator.</summary>
	DeleteListItems = 8,
	/// <summary>Value: 0x00000100. Check in a document without saving the current changes. Groups: WebDesigner, Administrator.</summary>
	CancelCheckout = 0x100,
	/// <summary>Value: 0x00000200. Create, change, and delete personal views of lists. Groups: Contributor, WebDesigner, Administrator.</summary>
	ManagePersonalViews = 0x200,
	/// <summary>No longer used.</summary>
	ManageListPermissions = 0x400,
	/// <summary>Value: 0x00000800. Create and delete lists, add or remove columns in a list, and add or remove public views of a list. Groups: WebDesigner, Administrator.</summary>
	ManageLists = 0x800,
	AnonymousSearchAccessList = 0x2000,
	AnonymousSearchAccessWebLists = 0x4000,
	/// <summary>Value: 0x00010000. Allow users to open a Web site, list, or folder. Groups: Guest, Reader, Contributor, WebDesigner, Administrator.</summary>
	OpenWeb = 0x10000,
	/// <summary>Value: 0x00020000. View pages in a Web site. Groups: Reader, Contributor, WebDesigner, Administrator.</summary>
	ViewPages = 0x20000,
	/// <summary>Value: 0x00040000. Add, change, or delete HTML pages or Web Part Pages, and edit the Web site using a Windows SharePoint Services–compatible editor. Groups: WebDesigner, Administrator.</summary>
	AddAndCustomizePages = 0x40000,
	/// <summary>Value: 0x00080000. Apply a theme or borders to the entire Web site. Groups: Web Designer, Administrator.</summary>
	ApplyThemeAndBorder = 0x80000,
	/// <summary>Value: 0x00100000. Apply a style sheet (.css file) to the Web site. Groups: WebDesigner, Administrator.</summary>
	ApplyStyleSheets = 0x100000,
	/// <summary>Value: 0x00200000. View reports on Web site usage. Groups: Administrator.</summary>
	ViewUsageData = 0x200000,
	/// <summary>Value: 0x00400000. Create a Web site using Self-Service Site Creation. Groups: Reader, Contributor, Web Designer, Administrator.</summary>
	CreateSSCSite = 0x400000,
	/// <summary>Value: 0x00800000. Create subsites such as team sites, Meeting Workspace sites, and Document Workspace sites. Groups: Administrator.</summary>
	ManageSubwebs = 0x800000,
	/// <summary>Value: 0x01000000. Create a group of users that can be used anywhere within the site collection. Groups: Administrator.</summary>
	CreatePersonalGroups = 0x1000000,
	/// <summary>Value: 0x02000000. Create, change, and delete site groups, including add users to the site groups and specifyi which rights are assigned to a site group. Groups: Administrator.</summary>
	ManageRoles = 0x2000000,
	/// <summary>Value: 0x04000000. Enumerate files and folders in a Web site by using Microsoft Office SharePoint Designer 2007 and Web DAV interfaces. Groups: Contributor, WebDesigner, Administrator.</summary>
	BrowseDirectories = 0x4000000,
	/// <summary>Value: 0x08000000. View information about users of the web site. Guest, Reader, Contributor, Web Designer, Administrator.</summary>
	BrowseUserInfo = 0x8000000,
	/// <summary>Value: 0x10000000. Add or remove personal Web Parts on a Web Part. Groups: Contributor, WebDesigner, Administrator.</summary>
	AddDelPrivateWebParts = 0x10000000,
	/// <summary>Value: 0x20000000. Update Web Parts to display personalized information. Groups: Contributor, WebDesigner, Administrator.</summary>
	UpdatePersonalWebParts = 0x20000000,
	/// <summary>Value: 0x40000000. Manage a site, including the ability to perform all administration tasks for the site and manage contents and permissions. Groups: Administrator.</summary>
	ManageWeb = 0x40000000,
	/// <summary>Value: -1. Has all permissions on the Web site. Not available through the user interface. Groups: N/A.</summary>
	FullMask = -1
}
