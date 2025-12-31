using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Search.PortalCrawl;

/// <summary>Obsolete.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IPortalCrawl
{
	uint EnumerateMySiteHostBuckets(out _PortalItem[] vItems);

	uint EnumerateMySiteHosts(string buckedId, out _PortalItem[] vItems);

	uint EnumerateMySiteHostsEx(string bucketId, out _PortalSite[] vSites);

	uint CheckMySiteHostExists(string partitionId, string mySiteHostUrl, out bool exists);

	/// <summary>Obsolete.</summary>
	/// <param name="sSite"></param>
	uint GetSite(ref _PortalSite sSite);

	/// <summary>Obsolete.</summary>
	/// <param name="strFolder"></param>
	/// <param name="strCatalog"></param>
	/// <param name="strScope"></param>
	/// <param name="vItems"></param>
	uint EnumerateFolder(string strFolder, string strCatalog, string strScope, out _PortalItem[] vItems);

	/// <summary>Obsolete.</summary>
	/// <param name="strFolder"></param>
	/// <param name="strBucketId"></param>
	/// <param name="strCatalog"></param>
	/// <param name="strScope"></param>
	/// <param name="vItems"></param>
	uint EnumerateBucket(string strFolder, string strBucketId, string strCatalog, string strScope, out _PortalItem[] vItems);

	/// <summary>Obsolete.</summary>
	/// <param name="strFolder"></param>
	/// <param name="strBucketId"></param>
	/// <param name="vPropValues"></param>
	uint GetBucket(string strFolder, string strBucketId, out _PortalPropValue[] vPropValues);

	/// <summary>Obsolete.</summary>
	/// <param name="strFolder"></param>
	/// <param name="strItemId"></param>
	/// <param name="vPropValues"></param>
	uint GetItem(string strFolder, string strItemId, out _PortalPropValue[] vPropValues);
}
