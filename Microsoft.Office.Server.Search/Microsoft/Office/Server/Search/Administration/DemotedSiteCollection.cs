using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.Office.Server.Search.Administration.DemotedSite" /> objects.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class DemotedSiteCollection : IEnumerable<DemotedSite>, IEnumerable
{
	private List<DemotedSite> demotedSites;

	internal RankingManager parent;

	/// <summary>Gets the number of <see cref="T:Microsoft.Office.Server.Search.Administration.DemotedSite" /> objects in the collection.</summary>
	/// <returns>A 32-bit integer containing the number of DemotedSite objects in the collection.</returns>
	public int Count => demotedSites.Count;

	/// <summary>Gets the demoted site at the specified index in the collection.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.DemotedSite" /> object.</returns>
	/// <param name="index">A 32-bit integer that specifies the position in the index.</param>
	public DemotedSite this[int index] => demotedSites[index];

	/// <summary>Gets the demoted site from the collection based on the specified URL.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.DemotedSite" /> object.</returns>
	/// <param name="url">A System.Uri object representing the URL.</param>
	public DemotedSite this[Uri url]
	{
		get
		{
			string message;
			if (url != null)
			{
				foreach (DemotedSite demotedSite in demotedSites)
				{
					if (string.Equals(url.AbsoluteUri, demotedSite.Url.AbsoluteUri, StringComparison.OrdinalIgnoreCase))
					{
						return demotedSite;
					}
				}
				ULS.SendTraceTag(1684878137u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "DemotedSite not found: {0}", url);
				message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { url.ToString() });
			}
			else
			{
				ULS.SendTraceTag(1684878177u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "(null) is not a valid url for a Demoted Site");
				message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { string.Empty });
			}
			throw new KeyNotFoundException(message);
		}
	}

	internal DemotedSiteCollection(RankingManager parent)
	{
		demotedSites = new List<DemotedSite>();
		this.parent = parent;
		RefreshDemotedSitesList();
	}

	private void RefreshDemotedSitesList()
	{
		List<DemotedSite> list = parent.GetDemotedSites();
		List<DemotedSite> list2 = new List<DemotedSite>();
		foreach (DemotedSite newDemotedSite in list)
		{
			newDemotedSite.parent = this;
			List<DemotedSite> list3 = demotedSites;
			Predicate<DemotedSite> match = (DemotedSite s) => s.Url == newDemotedSite.Url;
			DemotedSite demotedSite = list3.Find(match);
			if (demotedSite != null)
			{
				list2.Add(demotedSite);
			}
			else
			{
				list2.Add(newDemotedSite);
			}
		}
		demotedSites = list2;
	}

	internal void Remove(DemotedSite demotedSite)
	{
		parent.DeleteDemotedSite(demotedSite.Url.ToString());
		demotedSites.Remove(demotedSite);
	}

	IEnumerator<DemotedSite> IEnumerable<DemotedSite>.GetEnumerator()
	{
		return demotedSites.GetEnumerator();
	}

	/// <summary>Returns an enumerator that iterates through the demoted sites in the collection.</summary>
	/// <returns>An IEnumerator object that can be used to iterate through the collection.</returns>
	public IEnumerator GetEnumerator()
	{
		return demotedSites.GetEnumerator();
	}

	/// <summary>Creates a demoted site.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.DemotedSite" /> object.</returns>
	/// <param name="url">A System.Uri object representing the URL.</param>
	public DemotedSite Create(Uri url)
	{
		string url2 = ((url != null) ? url.ToString().ToLower() : null);
		parent.AddDemotedSite(url2);
		DemotedSite demotedSite = new DemotedSite(url2, this);
		demotedSites.Add(demotedSite);
		return demotedSite;
	}
}
