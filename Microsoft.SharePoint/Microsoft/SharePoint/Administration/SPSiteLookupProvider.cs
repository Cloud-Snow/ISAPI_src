using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a site lookup provider that is used to identify the content database that holds a specific site collection by using the site collection URL or identifier.
/// </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SPSiteLookupProvider
{
	/// <summary>Returns an <see cref="T:Microsoft.SharePoint.Administration.SPSiteLookupInfo" /> object that can be used to get the <see cref="T:Microsoft.SharePoint.Administration.SPContentDatabase" /> object that contains the site collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPSiteLookupInfo" /> object that contains information about the site collection if it can be found in the local server farm. Otherwise, returns null.</returns>
	/// <param name="application">An <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> object that represents the Web application that contains the site collection.</param>
	/// <param name="sitePath">A string that contains the server-relative path of the site collection.</param>
	public abstract SPSiteLookupInfo LookupSite(SPWebApplication application, string sitePath);

	/// <summary>Returns an <see cref="T:Microsoft.SharePoint.Administration.SPSiteLookupInfo" /> object that can be used to get information about a typical or host-header site collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPSiteLookupInfo" /> object that contains information about the site collection if it can be found in the local server farm. Otherwise, returns null.</returns>
	/// <param name="siteId">A <see cref="System.Guid" /> that identifies the site collection.</param>
	public abstract SPSiteLookupInfo LookupSite(Guid siteId);

	public abstract SPSiteMultiUrlLookupInfo LookupHostHeaderSiteInfo(string hostHeaderSiteName);

	internal abstract SPSiteMultiUrlLookupInfo LookupAppSiteDomainPrefixSiteIdAndZone(string appSiteDomainPrefix, SPHostHeaderSiteUriScheme scheme);

	/// <summary>Adds a new record about the site collection to the site mapping table.</summary>
	/// <returns>An <see cref="T:System.Int32" /> value that specifies the number of site collections currently stored in the content database according to the site map. If this value is incorrect, the algorithm that attempts to load-balance site collections between databases will not function correctly.</returns>
	/// <param name="info">An <see cref="T:Microsoft.SharePoint.Administration.SPSiteLookupInfo" /> object that specifies information about the site collection to add.</param>
	public abstract int AddSite(SPSiteLookupInfo info);

	/// <summary>Removes the record for the specified site collection from the site mapping table.</summary>
	/// <returns>A <see cref="T:System.Boolean" /> value that specifies true if the record existed in the table prior to the execution of this method. Otherwise, false.</returns>
	/// <param name="siteId">A System.Guid that identifies the site collection to remove.</param>
	public abstract bool RemoveSite(Guid siteId);

	public abstract void RenameHostHeaderSite(Guid siteId, Uri newHostHeaderSiteUri);

	public abstract void RenamePathBasedSite(Guid siteId, Uri newUri);

	/// <summary>Checks the site mapping table to see if a site collection with the specified identifier exists in the local server farm.</summary>
	/// <returns>Returns a <see cref="T:System.Boolean" /> that specifies true if the mapping table contains the specified identifier. Otherwise, false.</returns>
	/// <param name="id">A <see cref="System.Guid" /> that specifies the site collection for which to search.</param>
	public abstract bool SiteExists(Guid id);

	public abstract void SetSiteSubscription(Guid siteId, Guid siteSubscriptionId);

	/// <summary>Returns a list of all site collections in the specified Web application.</summary>
	/// <returns>An <see cref="T:System.Collections.Generic.IList`1" /> that contains the site collection names.</returns>
	/// <param name="application">An <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> object that specifies the Web application.</param>
	public abstract IList<string> GetSiteNames(SPWebApplication application);

	/// <summary>Returns a list of all the names of site collections in the specified content database.</summary>
	/// <returns>An  <see cref="T:System.Collections.Generic.IList`1" /> that contains the site collection names.</returns>
	/// <param name="database">An <see cref="T:Microsoft.SharePoint.Administration.SPContentDatabase" /> object that specifies the content database.</param>
	public abstract IList<string> GetSiteNames(SPContentDatabase database);

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPSiteLookupProvider" /> class.</summary>
	protected SPSiteLookupProvider()
	{
	}
}
