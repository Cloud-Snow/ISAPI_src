using System;
using System.Collections;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Controls which Web Parts are rendered at run time based on a set of arbitrary parameters stored in the IsIncludedFilter property of the Web Part base class.</summary>
[Obsolete("Use IRuntimeFilter2 instead.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IRuntimeFilter
{
	/// <summary>Indicates whether the Web Part will be rendered on the page.</summary>
	/// <returns>A Boolean value that indicates whether the Web Part will be rendered. true if the Web Part will be included on the page; otherwise, false.</returns>
	/// <param name="IsIncludedFilter">Stores the parameters used by the IRuntimeFilter interface to determine whether the Web Part will be included on the page.</param>
	[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	bool CheckRuntimeRender(string IsIncludedFilter);

	/// <summary>Checks that the values in the IsIncludedFilter property are valid before they are saved to the database.</summary>
	/// <returns>String   Contains the string IsIncludedFilter.</returns>
	/// <param name="persistedString">Contains the values of the IsIncludedFilter property.</param>
	[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	string ValidateIsIncludedFilter(string persistedString);

	/// <summary>Initializes string constants based on the value of the cultureInfo parameter.</summary>
	/// <returns>System.Collections.ArrayList   An ArrayList consisting of the following constants (in this order): IsIncludedFilterFriendlyName, IsIncludedFilterTooltip, IsIncludedFilterFriendlyNameButtonLabel, IsIncludedBuilderDialog.</returns>
	/// <param name="cultureInfo">Used to specify culturally-sensitive (locale-related) data like dates and times, if any.</param>
	[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	ArrayList InitializeStrings(CultureInfo cultureInfo);

	/// <summary>Controls whether the runtime filter is active and visible for different sites.</summary>
	/// <returns>true if a run-time filter exists for the site; otherwise, false.</returns>
	[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	bool IsFilterActive();
}
