using System;
using System.Globalization;
using System.IO;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration;

internal class Consumer
{
	internal const string SharedConsumerName = "shared";

	private string name;

	private Microsoft.Office.Server.Search.Administration.ConsumerCollection owningCollection;

	private ScopesManager scopesManager;

	internal string Name => name;

	internal SPSite SPSite
	{
		get
		{
			if (name == "shared")
			{
				return null;
			}
			Guid guid = new Guid(name);
			SPContext current = SPContext.Current;
			SPUrlZone zone = ((current != null && current.Site != null && object.Equals(current.Site.ID, guid)) ? current.Site.Zone : SPUrlZone.Default);
			try
			{
				return new SPSite(guid, zone);
			}
			catch (FileNotFoundException)
			{
				throw new DeletedConcurrencyException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundException_FormatMessage), new object[2]
				{
					Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SiteCollection_Name),
					guid.ToString("B", CultureInfo.CurrentCulture)
				}));
			}
		}
	}

	internal Uri Url
	{
		get
		{
			using SPSite sPSite = SPSite;
			Uri result = null;
			if (sPSite != null)
			{
				result = new Uri(sPSite.Url);
			}
			return result;
		}
	}

	internal void Delete()
	{
		scopesManager.DeleteConsumer(this);
		owningCollection.Remove(this);
	}

	internal Consumer(string name, Microsoft.Office.Server.Search.Administration.ConsumerCollection owningCollection, ScopesManager scopesManager)
	{
		this.name = name;
		this.owningCollection = owningCollection;
		this.scopesManager = scopesManager;
	}

	internal static string GetAsConsumerName(Uri url)
	{
		if (null == url)
		{
			return "shared";
		}
		using SPSite sPSite = new SPSite(url.ToString());
		return sPSite.ID.ToString("D");
	}

	internal static string GetAsConsumerName(SPSite site)
	{
		if (site == null)
		{
			return "shared";
		}
		return site.ID.ToString("D");
	}

	internal static SPSite GetAsSite(string consumerName)
	{
		if ("shared" == consumerName)
		{
			return null;
		}
		Guid id = new Guid(consumerName);
		try
		{
			return new SPSite(id);
		}
		catch (FileNotFoundException)
		{
			return null;
		}
	}
}
