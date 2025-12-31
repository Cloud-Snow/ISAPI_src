using System;
using System.Collections;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.Collections;

namespace Microsoft.SharePoint.Portal;

internal sealed class ServiceAddressCollection : CachedCollectionBase
{
	private long m_CommittedVersion;

	private ArrayList List => (ArrayList)base.InnerList;

	internal ServiceAddressCollection()
		: base(ArrayList.Synchronized(new ArrayList()))
	{
	}

	internal void Refresh(IEnumerable serviceCollection)
	{
		if (serviceCollection == null)
		{
			throw new ArgumentNullException("serviceCollection");
		}
		long num = 0L;
		List.Clear();
		foreach (SPServiceInstance item in serviceCollection)
		{
			SPServer server = item.Server;
			if (item.Status == SPObjectStatus.Online && null != server && server.Address != null && server.Status == SPObjectStatus.Online)
			{
				List.Add(server.Address);
				if (item.Version > num)
				{
					num = item.Version;
				}
				if (server.Version > num)
				{
					num = server.Version;
				}
			}
		}
		if (base.Count != base.InnerList.Count || num > m_CommittedVersion)
		{
			Commit();
			m_CommittedVersion = num;
		}
		List.Clear();
	}
}
