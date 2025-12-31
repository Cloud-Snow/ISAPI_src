using System;
using System.Collections;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;

namespace Microsoft.SharePoint.Portal;

internal sealed class TopologyCache
{
	private readonly SPFarm m_Farm;

	private readonly PortalFarmContext m_PortalFarmContext;

	private readonly object m_RefreshLock = new object();

	internal SPFarm Farm => m_Farm;

	internal PortalFarmContext FarmContext => m_PortalFarmContext;

	internal TopologyCache(SPFarm farm)
	{
		if (null == farm)
		{
			throw new ArgumentNullException("farm");
		}
		m_Farm = farm;
		m_PortalFarmContext = new PortalFarmContext();
		Refresh();
		ULS.SendTraceTag(946303030u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Medium, "Initialized portal topology cache for application domain '{0}'", AppDomain.CurrentDomain.FriendlyName);
	}

	public void Refresh()
	{
		lock (m_RefreshLock)
		{
			RefreshPortalFarmContextCache();
			ULS.SendTraceTag(946303031u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Medium, "Topology cache updated. (AppDomain: {0})", AppDomain.CurrentDomain.FriendlyName);
		}
	}

	private void RefreshPortalFarmContextCache()
	{
		ArrayList arrayList = new ArrayList();
		ArrayList indexServiceCollection = new ArrayList();
		foreach (SPServiceInstance instance in SearchService.GetService(Farm).Instances)
		{
			SearchServiceInstance searchServiceInstance = instance as SearchServiceInstance;
			if (null != searchServiceInstance)
			{
				arrayList.Add(instance);
			}
		}
		m_PortalFarmContext.Update(arrayList, indexServiceCollection);
	}
}
