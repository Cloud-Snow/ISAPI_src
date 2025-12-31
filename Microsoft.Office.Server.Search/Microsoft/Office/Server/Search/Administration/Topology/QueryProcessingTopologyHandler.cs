using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using Microsoft.Ceres.Common.Utils.Registry;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal class QueryProcessingTopologyHandler : Microsoft.Office.Server.Search.Administration.Topology.CeresTopologyHandler
{
	public QueryProcessingTopologyHandler(Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyManager manager)
		: base(manager, typeof(QueryProcessingComponent))
	{
	}

	public static int GetImsAddresses(SearchServiceApplication searchApplication, IList<Uri> imsQueryInternalAddresses)
	{
		return GetImsAddresses(Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyUtils.GenerateSystemName(searchApplication.ApplicationName), searchApplication.ActiveTopology, imsQueryInternalAddresses, null);
	}

	public static int GetImsAddresses(string systemName, ISearchTopology topology, IList<Uri> imsQueryInternalAddresses, IList<string> imsHostNames)
	{
		bool flag = RegistryUtils.GetProductName() == RegistryUtils.SupportedProducts.Exchange;
		topology.GetComponents();
		IEnumerable<ISearchComponent> enumerable = ((!flag) ? ((IEnumerable<Component>)(from x in topology.GetComponents().OfType<QueryProcessingComponent>()
			orderby x.Name
			select x)) : ((IEnumerable<Component>)(from x in topology.GetComponents().OfType<IndexComponent>()
			orderby x.Name
			select x)));
		foreach (ISearchComponent item in enumerable)
		{
			string text = Dns.GetHostEntry(item.ServerName).HostName;
			int num = text.IndexOf('.');
			if (num > 0)
			{
				text = text.Substring(0, num);
			}
			if (imsQueryInternalAddresses != null)
			{
				string uriString = $"net.tcp://{text}/{systemName}/{item.Name}/ImsQueryInternal";
				imsQueryInternalAddresses.Add(new Uri(uriString));
			}
			imsHostNames?.Add(text);
		}
		return enumerable.Count();
	}

	public override void ActivateTopology(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology topology)
	{
		try
		{
			List<string> imsHostNames = new List<string>();
			GetImsAddresses(Manager.SystemName, topology, null, imsHostNames);
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(919616u, ULSCat.msoulscat_SEARCH_Admin, ex, "failed to set ImsQueryInternalUri for application {0}", Manager.SearchApplication.DisplayName);
		}
	}

	public override void Validate(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology previousTopology, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology newTopology)
	{
	}
}
