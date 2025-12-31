using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Microfeed;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedDataCollection", ServerTypeId = "1DE211E0-243F-4788-AF36-CCF84ADF8960", CollectionChildItemType = typeof(Microsoft.Office.Server.Microfeed.SPMicrofeedData))]
internal class SPMicrofeedDataCollection : IEnumerable<Microsoft.Office.Server.Microfeed.SPMicrofeedData>, IEnumerable
{
	private List<Microsoft.Office.Server.Microfeed.SPMicrofeedData> m_list;

	[ClientCallable]
	public DateTime LastItemDeletedDate { get; set; }

	public int Count => m_list.Count;

	public Microsoft.Office.Server.Microfeed.SPMicrofeedData this[int index] => m_list[index];

	public SPMicrofeedDataCollection()
	{
		m_list = new List<Microsoft.Office.Server.Microfeed.SPMicrofeedData>();
	}

	public SPMicrofeedDataCollection(IEnumerable<Microsoft.Office.Server.Microfeed.SPMicrofeedData> dataItems)
	{
		m_list = new List<Microsoft.Office.Server.Microfeed.SPMicrofeedData>(dataItems);
	}

	[ClientCallable]
	public void DeleteAll()
	{
		foreach (Microsoft.Office.Server.Microfeed.SPMicrofeedData item in m_list)
		{
			try
			{
				item.Delete();
			}
			catch (Exception ex)
			{
				if (item != null && item.ListItem != null)
				{
					ULS.SendTraceTag(2159115u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedStore.DeleteAll failed to delete:[{0}], Exception:[{1}]", item.ListItem.ID, ex.ToString());
				}
				else
				{
					ULS.SendTraceTag(2159116u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedStore.DeleteAll failed to delete an item");
				}
			}
		}
	}

	internal static Microsoft.Office.Server.Microfeed.SPMicrofeedDataCollection ToServer(Microsoft.Office.Server.Microfeed.SPMicrofeedStore store, MicrofeedDataCollection clientObj)
	{
		Microsoft.Office.Server.Microfeed.SPMicrofeedDataCollection sPMicrofeedDataCollection = new Microsoft.Office.Server.Microfeed.SPMicrofeedDataCollection();
		foreach (MicrofeedData item in clientObj)
		{
			sPMicrofeedDataCollection.Add(Microsoft.Office.Server.Microfeed.SPMicrofeedData.ToServer(store, item));
		}
		sPMicrofeedDataCollection.LastItemDeletedDate = clientObj.LastItemDeletedDate;
		return sPMicrofeedDataCollection;
	}

	public void Add(Microsoft.Office.Server.Microfeed.SPMicrofeedData data)
	{
		m_list.Add(data);
	}

	public Microsoft.Office.Server.Microfeed.SPMicrofeedData At(int index)
	{
		if (index >= 0 && index < Count)
		{
			return m_list[index];
		}
		throw new ArgumentOutOfRangeException("index");
	}

	internal void Clear()
	{
		m_list.Clear();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator<Microsoft.Office.Server.Microfeed.SPMicrofeedData> GetEnumerator()
	{
		return m_list.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return ((IEnumerable)m_list).GetEnumerator();
	}
}
