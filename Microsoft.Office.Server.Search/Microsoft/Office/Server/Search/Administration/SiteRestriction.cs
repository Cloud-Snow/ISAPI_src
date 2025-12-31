using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Search.Administration;

internal class SiteRestriction : IEnumerable
{
	private Microsoft.Office.Server.Search.Administration.SiteRestrictionCollection parent;

	private string name;

	private List<Microsoft.Office.Server.Search.Administration.SitePath> paths;

	private bool hasBeenDeleted;

	internal bool HasBeenDeleted => hasBeenDeleted;

	public Microsoft.Office.Server.Search.Administration.SiteRestrictionCollection Parent
	{
		get
		{
			ThrowIfDeleted();
			return parent;
		}
	}

	public string Name
	{
		get
		{
			ThrowIfDeleted();
			return name;
		}
	}

	public Microsoft.Office.Server.Search.Administration.SitePath[] Paths
	{
		get
		{
			ThrowIfDeleted();
			return paths.ToArray();
		}
	}

	public int Count
	{
		get
		{
			ThrowIfDeleted();
			return paths.Count;
		}
	}

	public Microsoft.Office.Server.Search.Administration.SitePath this[string path]
	{
		get
		{
			ThrowIfDeleted();
			foreach (Microsoft.Office.Server.Search.Administration.SitePath path2 in paths)
			{
				if (path2.Path == path)
				{
					return path2;
				}
			}
			ULS.SendTraceTag(1684813431u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Site path rule '{0}' not found.", path);
			throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { path }));
		}
	}

	internal SiteRestriction(Microsoft.Office.Server.Search.Administration.SiteRestrictionCollection parent, string name)
	{
		this.parent = parent;
		this.name = name;
		paths = new List<Microsoft.Office.Server.Search.Administration.SitePath>();
		hasBeenDeleted = false;
	}

	private void ThrowIfDeleted()
	{
		if (hasBeenDeleted)
		{
			ULS.SendTraceTag(1684813429u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Site restriciton '{0}' already deleted.", name);
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectDeletedExceptionMessage), new object[1] { name }));
		}
	}

	public void Delete()
	{
		ThrowIfDeleted();
		parent.Remove(this);
		hasBeenDeleted = true;
	}

	public Microsoft.Office.Server.Search.Administration.SitePath Add(string path, string contentClass)
	{
		ThrowIfDeleted();
		path = parent.Parent.SearchApplication.SearchApi.AddSitePath(name, path, contentClass);
		Microsoft.Office.Server.Search.Administration.SitePath sitePath = new Microsoft.Office.Server.Search.Administration.SitePath(this, path, contentClass);
		paths.Add(sitePath);
		return sitePath;
	}

	public IEnumerator GetEnumerator()
	{
		ThrowIfDeleted();
		return paths.GetEnumerator();
	}

	internal void Remove(Microsoft.Office.Server.Search.Administration.SitePath rule)
	{
		parent.Parent.SearchApplication.SearchApi.RemoveSitePath(name, rule.Path);
		paths.Remove(rule);
	}

	internal void AddPathRule(Microsoft.Office.Server.Search.Administration.SitePath rule)
	{
		paths.Add(rule);
	}
}
