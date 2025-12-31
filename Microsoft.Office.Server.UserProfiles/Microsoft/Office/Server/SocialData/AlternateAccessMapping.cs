using System;
using System.Web;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.SocialData;

internal static class AlternateAccessMapping
{
	internal static Uri GetSerializedUrl(Uri Url)
	{
		if (SPFarm.Local.AlternateUrlCollections.SerializeUrlForStorage(Url.AbsoluteUri) != null)
		{
			return new Uri(SPFarm.Local.AlternateUrlCollections.SerializeUrlForStorage(Url.AbsoluteUri));
		}
		return Url;
	}

	internal static Uri GetDeserializedUrl(Uri Url)
	{
		if (HttpContext.Current != null)
		{
			SPSite contextSite = SPControl.GetContextSite(HttpContext.Current);
			Uri uri = ((SPFarm.Local.AlternateUrlCollections.DeserializeUrlFromStorage(Url.AbsoluteUri, contextSite?.Zone ?? SPUrlZone.Default) == null) ? Url : new Uri(SPFarm.Local.AlternateUrlCollections.DeserializeUrlFromStorage(Url.AbsoluteUri, contextSite?.Zone ?? SPUrlZone.Default)));
			if (uri != null)
			{
				Url = uri;
			}
		}
		return Url;
	}
}
