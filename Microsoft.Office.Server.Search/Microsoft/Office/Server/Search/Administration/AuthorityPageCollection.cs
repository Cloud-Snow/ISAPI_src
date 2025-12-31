using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.Office.Server.Search.Administration.AuthorityPage" /> objects.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class AuthorityPageCollection : IEnumerable<AuthorityPage>, IEnumerable
{
	private Dictionary<Uri, AuthorityPage> authorityPages;

	internal RankingManager parent;

	/// <summary>Gets the number of <see cref="T:Microsoft.Office.Server.Search.Administration.AuthorityPage" /> objects in the collection.</summary>
	/// <returns>A 32-bit integer containing the number of AuthorityPage objects in the collection.</returns>
	public int Count => authorityPages.Count;

	/// <summary>Gets the authoritative page at the specified index in the collection.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.AuthorityPage" /> object.</returns>
	/// <param name="index">A 32-bit integer that specifies the position in the index.</param>
	public AuthorityPage this[int index]
	{
		get
		{
			int num = 0;
			foreach (AuthorityPage value in authorityPages.Values)
			{
				if (num == index)
				{
					return value;
				}
				num++;
			}
			throw new IndexOutOfRangeException(num.ToString());
		}
	}

	/// <summary>Gets the authoritative page from the collection based on the specified URL.</summary>
	/// <returns>An <see cref="T:Microsoft.Office.Server.Search.Administration.AuthorityPage" /> object.</returns>
	/// <param name="url">A System.Uri object representing the URL.</param>
	public AuthorityPage this[Uri url]
	{
		get
		{
			AuthorityPage authorityPage = Find(url);
			if (authorityPage != null)
			{
				return authorityPage;
			}
			ULS.SendTraceTag(1684878136u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "AuthorityPage not found: {0}", url);
			string message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { url.ToString() });
			throw new KeyNotFoundException(message);
		}
	}

	internal AuthorityPageCollection(RankingManager parent)
	{
		authorityPages = new Dictionary<Uri, AuthorityPage>();
		this.parent = parent;
		RefreshAuthorityPagesList();
	}

	private static string NormalizeDisplayUrl(Uri url)
	{
		return url.AbsoluteUri;
	}

	internal void Remove(AuthorityPage authorityPage)
	{
		parent.DeleteAuthorityPage(NormalizeDisplayUrl(authorityPage.Url));
		authorityPages.Remove(authorityPage.Url);
	}

	private AuthorityPage Find(Uri url)
	{
		AuthorityPage value = null;
		if (authorityPages.TryGetValue(url, out value))
		{
			return value;
		}
		return null;
	}

	private void RefreshAuthorityPagesList()
	{
		List<AuthorityPage> list = parent.GetAuthorityPages();
		Dictionary<Uri, AuthorityPage> dictionary = new Dictionary<Uri, AuthorityPage>();
		foreach (AuthorityPage item in list)
		{
			item.parent = this;
			AuthorityPage authorityPage = Find(item.Url);
			if (authorityPage != null)
			{
				authorityPage.UpdateInternal(item.Level, item.Status);
				dictionary.Add(authorityPage.Url, authorityPage);
			}
			else
			{
				dictionary.Add(item.Url, item);
			}
		}
		authorityPages = dictionary;
	}

	IEnumerator<AuthorityPage> IEnumerable<AuthorityPage>.GetEnumerator()
	{
		return authorityPages.Values.GetEnumerator();
	}

	/// <summary>Returns an enumerator that iterates through the authoritative pages in the collection.</summary>
	/// <returns>An IEnumerator object that can be used to iterate through the collection.</returns>
	public IEnumerator GetEnumerator()
	{
		return authorityPages.Values.GetEnumerator();
	}

	/// <summary>Creates an authoritative page.</summary>
	/// <returns>An <see cref="T:Microsoft.Office.Server.Search.Administration.AuthorityPage" /> object.</returns>
	/// <param name="url">A System.Uri object representing the URL of the authoritative page.</param>
	/// <param name="level">A floating-point number specifying the level value for the authoritative page. Must be 0, 1, or 2. </param>
	public AuthorityPage Create(Uri url, float level)
	{
		string text = NormalizeDisplayUrl(url);
		int level2 = (int)Math.Floor(level * 100f + 0.5f);
		parent.AddAuthorityPage(text, level2);
		AuthorityPage authorityPage = new AuthorityPage(this, text, level);
		authorityPages.Add(authorityPage.Url, authorityPage);
		return authorityPage;
	}

	public bool UpdateUrl(AuthorityPage oldPage, Uri newUri)
	{
		if (oldPage == null || newUri == null)
		{
			return false;
		}
		string text = NormalizeDisplayUrl(newUri);
		if (Find(newUri) != null)
		{
			parent.DeleteAuthorityPage(text);
		}
		parent.UpdateAuthorityPageUrl(NormalizeDisplayUrl(oldPage.Url), text);
		return true;
	}

	/// <summary>Refreshes the collection of authoritative pages.</summary>
	public void Refresh()
	{
		RefreshAuthorityPagesList();
	}
}
