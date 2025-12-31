using System;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Administration;

[Obsolete("Deprecated O12 object. Do not use except for upgrade.", false)]
internal sealed class SharedResourceProviderCollection : SPPersistedChildCollection<SharedResourceProvider>
{
	private SPFarm Farm => (SPFarm)base.Parent;

	private ServerFarm ServerFarm => ServerFarm.Open(Farm);

	public SharedResourceProvider Default => ServerFarm.DefaultSharedResourceProvider;

	public SharedResourceProvider this[SPSite site]
	{
		get
		{
			if (site == null)
			{
				return null;
			}
			return this[site.WebApplication];
		}
	}

	public SharedResourceProvider this[SPWebApplication webApplication]
	{
		get
		{
			if (null == webApplication)
			{
				return null;
			}
			return ServerFarm.GetSharedResourceProvider(webApplication);
		}
	}

	public SharedResourceProviderCollection(SPFarm farm)
		: base((SPPersistedObject)farm)
	{
	}
}
