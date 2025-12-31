using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Internal.Administration;

namespace Microsoft.Office.Server.Search.Administration;

internal class SiteRestrictionCollection : IEnumerable
{
	private Content parent;

	private List<Microsoft.Office.Server.Search.Administration.SiteRestriction> sites;

	public Content Parent => parent;

	public int Count => sites.Count;

	public Microsoft.Office.Server.Search.Administration.SiteRestriction this[string name]
	{
		get
		{
			foreach (Microsoft.Office.Server.Search.Administration.SiteRestriction site in sites)
			{
				if (site.Name == name)
				{
					return site;
				}
			}
			ULS.SendTraceTag(1684813428u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Site restriction '{0}' not found.", name);
			throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { name }));
		}
	}

	internal SiteRestrictionCollection(Content parent)
	{
		this.parent = parent;
		sites = new List<Microsoft.Office.Server.Search.Administration.SiteRestriction>();
		SiteRestrictionInternal[] siteRestrictionList = this.parent.SearchApplication.SearchApi.GetSiteRestrictionList();
		for (int i = 0; i < siteRestrictionList.Length; i++)
		{
			Microsoft.Office.Server.Search.Administration.SiteRestriction siteRestriction = new Microsoft.Office.Server.Search.Administration.SiteRestriction(this, siteRestrictionList[i].name);
			for (int j = 0; j < siteRestrictionList[i].paths.Length; j++)
			{
				Microsoft.Office.Server.Search.Administration.SitePath rule = new Microsoft.Office.Server.Search.Administration.SitePath(siteRestriction, siteRestrictionList[i].paths[j].path, siteRestrictionList[i].paths[j].contentClass);
				siteRestriction.AddPathRule(rule);
			}
			sites.Add(siteRestriction);
		}
	}

	internal void Remove(Microsoft.Office.Server.Search.Administration.SiteRestriction site)
	{
		parent.SearchApplication.SearchApi.RemoveSiteRestriction(site.Name);
		sites.Remove(site);
	}

	public IEnumerator GetEnumerator()
	{
		return sites.GetEnumerator();
	}

	public Microsoft.Office.Server.Search.Administration.SiteRestriction Create(string name)
	{
		name = parent.SearchApplication.SearchApi.AddSiteRestriction(name);
		Microsoft.Office.Server.Search.Administration.SiteRestriction siteRestriction = new Microsoft.Office.Server.Search.Administration.SiteRestriction(this, name);
		sites.Add(siteRestriction);
		return siteRestriction;
	}
}
