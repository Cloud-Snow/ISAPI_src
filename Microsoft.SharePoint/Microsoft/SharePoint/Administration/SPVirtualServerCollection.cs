using System;
using System.Collections.Generic;
using System.DirectoryServices;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Obsolete. Use the <see cref="T:Microsoft.SharePoint.Administration.SPWebApplicationCollection" /> class instead. (In Windows SharePoint Services 2.0, the SPVirtualServerCollection class represented a collection of <see cref="T:Microsoft.SharePoint.Administration.SPVirtualServer" /> objects, and is maintained for backward compatibility.)</summary>
[Obsolete("The SPVirtualServerCollection class is deprecated.  Use an SPWebApplicationCollection instead.", false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class SPVirtualServerCollection : SPBaseCollection
{
	private List<SPVirtualServer> m_Collection;

	/// <summary>Gets the number of virtual servers in the collection. </summary>
	/// <returns>A 32-bit integer that indicates the number of virtual servers.</returns>
	public override int Count => m_Collection.Count;

	/// <summary>Gets the virtual server object at the specified index in the collection. In C#, this property is the indexer for the <see cref="T:Microsoft.SharePoint.Administration.SPVirtualServerCollection" /> class.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPVirtualServer" /> object that represents the virtual server.</returns>
	/// <param name="index">A 32-bit integer that specifies the index.</param>
	public SPVirtualServer this[int index] => m_Collection[index];

	internal override bool IsDirty => false;

	internal SPVirtualServerCollection()
	{
		Undirty();
	}

	internal override object ItemAtIndex(int iIndex)
	{
		return this[iIndex];
	}

	internal override void Undirty()
	{
		Dictionary<int, SPVirtualServer> dictionary = new Dictionary<int, SPVirtualServer>();
		using (DirectoryEntry directoryEntry = new DirectoryEntry(SPMetabaseObject.s_W3SVC))
		{
			foreach (DirectoryEntry child in directoryEntry.Children)
			{
				if (!(child.SchemaClassName != SPConstants.IisWebSiteSchemaClassName))
				{
					int num = int.Parse(child.Name, NumberFormatInfo.InvariantInfo);
					using SPIisWebSite iisInstance = new SPIisWebSite(num);
					dictionary.Add(num, new SPVirtualServer(iisInstance));
				}
			}
		}
		SPFarm local = SPFarm.Local;
		if (local != null)
		{
			SPWebServiceInstance value = SPServer.Local.ServiceInstances.GetValue<SPWebServiceInstance>();
			if (value != null)
			{
				SPWebService sPWebService = (SPWebService)value.Service;
				foreach (SPWebApplication webApplication in sPWebService.WebApplications)
				{
					if (!(webApplication.GetType() == typeof(SPWebApplication)))
					{
						continue;
					}
					foreach (SPIisWebSite localIisWebSite in webApplication.GetLocalIisWebSites())
					{
						if (!dictionary.TryGetValue(localIisWebSite.InstanceId, out var value2))
						{
							localIisWebSite.Dispose();
							continue;
						}
						value2.InitializeApplicationComponents(webApplication, SPUrlZone.Default);
						localIisWebSite.Dispose();
					}
				}
			}
			SPWebApplication local2 = SPAdministrationWebApplication.Local;
			foreach (SPIisWebSite localIisWebSite2 in local2.GetLocalIisWebSites())
			{
				if (!dictionary.TryGetValue(localIisWebSite2.InstanceId, out var value3))
				{
					localIisWebSite2.Dispose();
					continue;
				}
				value3.InitializeApplicationComponents(local2, SPUrlZone.Default);
				localIisWebSite2.Dispose();
			}
		}
		m_Collection = new List<SPVirtualServer>();
		foreach (SPVirtualServer value4 in dictionary.Values)
		{
			m_Collection.Add(value4);
		}
	}
}
