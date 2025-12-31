using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the built-in permissions available in Windows SharePoint Services.  </summary>
[Flags]
[SubsetCallableTreatAsExternalType]
public enum SPBasePermissions : ulong
{
	/// <summary>Has no permissions on the Web site. Not available through the user interface.</summary>
	EmptyMask = 0uL,
	/// <summary>View items in lists, documents in document libraries, and view Web discussion comments.</summary>
	ViewListItems = 1uL,
	/// <summary>Add items to lists, add documents to document libraries, and add Web discussion comments.</summary>
	AddListItems = 2uL,
	/// <summary>Edit items in lists, edit documents in document libraries, edit Web discussion comments in documents, and customize Web Part Pages in document libraries.</summary>
	EditListItems = 4uL,
	/// <summary>Delete items from a list, documents from a document library, and Web discussion comments in documents.</summary>
	DeleteListItems = 8uL,
	/// <summary>Approve a minor version of a list item or document.</summary>
	ApproveItems = 0x10uL,
	/// <summary>View the source of documents with server-side file handlers.</summary>
	OpenItems = 0x20uL,
	/// <summary>View past versions of a list item or document.</summary>
	ViewVersions = 0x40uL,
	/// <summary>Delete past versions of a list item or document.</summary>
	DeleteVersions = 0x80uL,
	/// <summary>Discard or check in a document which is checked out to another user.</summary>
	CancelCheckout = 0x100uL,
	/// <summary>Create, change, and delete personal views of lists.</summary>
	ManagePersonalViews = 0x200uL,
	/// <summary>Create and delete lists, add or remove columns in a list, and add or remove public views of a list.</summary>
	ManageLists = 0x800uL,
	/// <summary>View forms, views, and application pages, and enumerate lists.</summary>
	ViewFormPages = 0x1000uL,
	AnonymousSearchAccessList = 0x2000uL,
	/// <summary>Allow users to open a Web site, list, or folder to access items inside that container.</summary>
	Open = 0x10000uL,
	/// <summary>View pages in a Web site.</summary>
	ViewPages = 0x20000uL,
	/// <summary>Add, change, or delete HTML pages or Web Part Pages, and edit the Web site using a Windows SharePoint Services–compatible editor.</summary>
	AddAndCustomizePages = 0x40000uL,
	/// <summary>Apply a theme or borders to the entire Web site.</summary>
	ApplyThemeAndBorder = 0x80000uL,
	/// <summary>Apply a style sheet (.css file) to the Web site.</summary>
	ApplyStyleSheets = 0x100000uL,
	/// <summary>View reports on Web site usage.</summary>
	ViewUsageData = 0x200000uL,
	/// <summary>Create a Web site using Self-Service Site Creation.</summary>
	CreateSSCSite = 0x400000uL,
	/// <summary>Create subsites such as team sites, Meeting Workspace sites, and Document Workspace sites. </summary>
	ManageSubwebs = 0x800000uL,
	/// <summary>Create a group of users that can be used anywhere within the site collection.</summary>
	CreateGroups = 0x1000000uL,
	/// <summary>Create and change permission levels on the Web site and assign permissions to users and groups.</summary>
	ManagePermissions = 0x2000000uL,
	/// <summary>Enumerate files and folders in a Web site using Microsoft Office SharePoint Designer 2007 and WebDAV interfaces.</summary>
	BrowseDirectories = 0x4000000uL,
	/// <summary>View information about users of the Web site.</summary>
	BrowseUserInfo = 0x8000000uL,
	/// <summary>Add or remove personal Web Parts on a Web Part Page.</summary>
	AddDelPrivateWebParts = 0x10000000uL,
	/// <summary>Update Web Parts to display personalized information.</summary>
	UpdatePersonalWebParts = 0x20000000uL,
	/// <summary>Grant the ability to perform all administration tasks for the Web site as well as manage content. Activate, deactivate, or edit properties of Web site scoped Features through the object model or through the user interface (UI). When granted on the root Web site of a site collection, activate, deactivate, or edit properties of site collection scoped Features through the object model. To browse to the Site Collection Features page and activate or deactivate site collection scoped Features through the UI, you must be a site collection administrator.</summary>
	ManageWeb = 0x40000000uL,
	AnonymousSearchAccessWebLists = 0x80000000uL,
	/// <summary>Use features that launch client applications; otherwise, users must work on documents locally and upload changes. </summary>
	UseClientIntegration = 0x1000000000uL,
	/// <summary>Use SOAP, WebDAV, or Microsoft Office SharePoint Designer 2007 interfaces to access the Web site.</summary>
	UseRemoteAPIs = 0x2000000000uL,
	/// <summary>Manage alerts for all users of the Web site.</summary>
	ManageAlerts = 0x4000000000uL,
	/// <summary>Create e-mail alerts.</summary>
	CreateAlerts = 0x8000000000uL,
	/// <summary>Allows a user to change his or her user information, such as adding a picture.</summary>
	EditMyUserInfo = 0x10000000000uL,
	/// <summary>Enumerate permissions on the Web site, list, folder, document, or list item.</summary>
	EnumeratePermissions = 0x4000000000000000uL,
	/// <summary>Has all permissions on the Web site. Not available through the user interface.</summary>
	FullMask = 0x7FFFFFFFFFFFFFFFuL
}
