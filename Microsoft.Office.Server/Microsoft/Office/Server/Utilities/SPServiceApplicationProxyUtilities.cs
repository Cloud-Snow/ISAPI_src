using System;
using System.Collections;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Utilities;

internal static class SPServiceApplicationProxyUtilities
{
	private const string PartitionOptionsKey = "Microsoft.Office.Server.Utilities.SPPartitionOptions";

	internal static SPPartitionOptions GetPartitionOptions(SPServiceApplicationProxy applicationProxy)
	{
		if (null == applicationProxy)
		{
			throw new ArgumentNullException("applicationProxy");
		}
		SPPartitionOptions result = SPPartitionOptions.UnPartitioned;
		Hashtable properties = applicationProxy.Properties;
		if (properties != null)
		{
			if (!properties.ContainsKey("Microsoft.Office.Server.Utilities.SPPartitionOptions"))
			{
				throw new SPException(SPResource.GetString("UnableToGetPartitionOptions"));
			}
			result = (SPPartitionOptions)properties["Microsoft.Office.Server.Utilities.SPPartitionOptions"];
		}
		return result;
	}

	internal static void SetPartitionOptions(SPServiceApplicationProxy applicationProxy, SPPartitionOptions partitionOptions)
	{
		if (null == applicationProxy)
		{
			throw new ArgumentNullException("applicationProxy");
		}
		Hashtable properties = applicationProxy.Properties;
		if (properties != null)
		{
			properties["Microsoft.Office.Server.Utilities.SPPartitionOptions"] = partitionOptions;
			return;
		}
		throw new SPException(SPResource.GetString("UnableToStorePartitionOptions"));
	}

	internal static Guid GetRawPartitionId(SPServiceApplicationProxy applicationProxy, Guid siteSubscriptionId)
	{
		if (null == applicationProxy)
		{
			throw new ArgumentNullException("applicationProxy");
		}
		SPPartitionOptions partitionOptions = GetPartitionOptions(applicationProxy);
		return SPServiceApplicationUtilities.GetRawPartitionId(partitionOptions, siteSubscriptionId);
	}
}
