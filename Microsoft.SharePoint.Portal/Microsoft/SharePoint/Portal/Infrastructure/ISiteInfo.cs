using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Infrastructure;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ISiteInfo
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	string SiteDefaultFullUrl { get; }

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	string SiteUrlRelativeToServer { get; }

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	string LayoutsUrlRelativeToServer { get; }

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	string DocumentLibraryFullUrl { get; }

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	string SiteTitle { get; }

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	string SiteDescription { get; }

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	int WebTemplateID { get; }

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	CultureInfo SiteUICulture { get; }

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	CultureInfo SiteCulture { get; }

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	short CalendarType { get; }

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	bool Use24HourTime { get; }

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	SharePointTimeZone SharePointTimeZone { get; }

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	string Collation { get; }

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	string PortalLogoImageUrl { get; }

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	string TeamSitesCreationNavigateUrl { get; }

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	string PortalRecoveryBackupInformation { get; }

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	string PortalRecoveryRestoreInformation { get; }

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="dtInUTC"></param>
	DateTime ToSiteTime(DateTime dtInUTC);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="ctx"></param>
	/// <param name="fAllowPortalApplicationRefresh"></param>
	[Obsolete("This method is obsolete.")]
	ISiteInfo GetNewSiteInfoInstance(PortalContext ctx, bool fAllowPortalApplicationRefresh);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	ISiteInfo GetSiteInfoForCurrentHttpContext();

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="ctx"></param>
	[Obsolete("This method is obsolete.")]
	ISiteInfo GetSiteInfoForPortalContext(PortalContext ctx);
}
