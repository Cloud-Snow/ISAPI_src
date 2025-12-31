using System;

namespace Microsoft.SharePoint.Portal.Security;

/// <summary>Obsolete. Use classes in the <see cref="N:Microsoft.SharePoint" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Flags]
[Obsolete("This enum is obsolete.")]
public enum PortalRight : uint
{
	/// <summary>Obsolete.</summary>
	EmptyMask = 0u,
	/// <summary>Obsolete.</summary>
	ManageSubscriptions = 0x400000u,
	/// <summary>Obsolete.</summary>
	UseSubscriptions = 0x20000u,
	/// <summary>This field has been moved to the <see cref="N:Microsoft.Office.Server" /> namespace where the security mode is not role-based.</summary>
	ManagePeople = 0x10000u,
	/// <summary>This field has been moved to the <see cref="N:Microsoft.Office.Server" /> namespace where the security mode is not role-based.</summary>
	ManageAudiences = 0x40000u,
	/// <summary>This field has been moved to the <see cref="N:Microsoft.Office.Server" /> namespace where the security mode is not role-based.</summary>
	CreatePersonalSite = 0x80000u,
	/// <summary>This field has been moved to the <see cref="N:Microsoft.Office.Server" /> namespace where the security mode is not role-based.</summary>
	ManageSearchIndexing = 0x100000u,
	/// <summary>Obsolete.</summary>
	UseSearch = 0x200000u,
	/// <summary>Obsolete.</summary>
	ManageSite = 0x800000u,
	/// <summary>Obsolete.</summary>
	CreateSSCSite = 0x1000000u,
	/// <summary>Obsolete.</summary>
	BrowseUserInfo = 0x2000000u,
	/// <summary>Obsolete.</summary>
	AllSiteRights = 0x3C20000u,
	/// <summary>Obsolete.</summary>
	ViewArea = 1u,
	/// <summary>Obsolete.</summary>
	AddListItems = 2u,
	/// <summary>Obsolete.</summary>
	EditListItems = 4u,
	/// <summary>Obsolete.</summary>
	DeleteListItems = 8u,
	/// <summary>Obsolete.</summary>
	CancelCheckout = 0x10u,
	/// <summary>Obsolete.</summary>
	ManagePersonalViews = 0x20u,
	/// <summary>Obsolete.</summary>
	ViewPages = 0x40u,
	/// <summary>Obsolete.</summary>
	AddAndCustomizePages = 0x80u,
	/// <summary>Obsolete.</summary>
	ApplyStyleSheets = 0x100u,
	/// <summary>Obsolete.</summary>
	BrowseDirectories = 0x200u,
	/// <summary>Obsolete.</summary>
	AddDelPrivateWebParts = 0x400u,
	/// <summary>Obsolete.</summary>
	UpdatePersonalWebParts = 0x800u,
	/// <summary>Obsolete.</summary>
	CreateCategory = 0x1000u,
	/// <summary>Obsolete.</summary>
	ManageCategory = 0x2000u,
	/// <summary>Obsolete.</summary>
	ManageCategorySecurity = 0x4000u,
	/// <summary>Obsolete.</summary>
	AllCategoryRights = 0x7FFFu
}
