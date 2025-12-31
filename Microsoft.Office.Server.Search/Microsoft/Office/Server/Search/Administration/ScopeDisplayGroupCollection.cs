using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeDisplayGroup" /> objects.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class ScopeDisplayGroupCollection : IEnumerable
{
	internal IDictionary<int, ScopeDisplayGroup> displayGroups;

	private ScopesManager parentScopes;

	private bool isPopulated;

	/// <summary>Gets the specified display group from the collection.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeDisplayGroup" /> object.</returns>
	/// <param name="id"></param>
	public ScopeDisplayGroup this[int id]
	{
		get
		{
			if (displayGroups.ContainsKey(id))
			{
				return displayGroups[id];
			}
			ScopeDisplayGroup scopeDisplayGroup;
			try
			{
				scopeDisplayGroup = new ScopeDisplayGroup(parentScopes, id);
			}
			catch (DeletedConcurrencyException)
			{
				throw new KeyNotFoundException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundException_FormatMessage), new object[2]
				{
					Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ScopeDisplayGroup_Name),
					id.ToString(CultureInfo.CurrentCulture)
				}));
			}
			displayGroups.Add(scopeDisplayGroup.ID, scopeDisplayGroup);
			return scopeDisplayGroup;
		}
	}

	/// <summary>Gets the number of <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeDisplayGroup" /> objects in the collection.</summary>
	/// <returns>A 32-bit integer representing the number of display groups in the collection.</returns>
	public int Count
	{
		get
		{
			if (!isPopulated)
			{
				return parentScopes.GetDisplayGroupsCount();
			}
			return displayGroups.Count;
		}
	}

	private string LogPrefix => $"'{parentScopes.SearchApplicationDisplayName}', all display groups: ";

	/// <summary>Creates a display group in the collection.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeDisplayGroup" /> object.</returns>
	/// <param name="name">A string specifying the display group name.</param>
	/// <param name="description">A string specifying the display group description.</param>
	/// <param name="owningSiteUrl">A System.Uri object that contains the URL of the site that owns the display group.</param>
	/// <param name="displayInAdminUI">true if the display group is displayed; otherwise, false.</param>
	public ScopeDisplayGroup Create(string name, string description, Uri owningSiteUrl, bool displayInAdminUI)
	{
		if (name != null)
		{
			name = name.Trim();
		}
		Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(name, "name", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, ScopesManager.MaxCharactersInName);
		Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(description, "description", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, ScopesManager.MaxCharactersInDescription);
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owningSiteUrl, "owningSiteUrl");
		using (SPSite site = new SPSite(owningSiteUrl.ToString()))
		{
			Microsoft.Office.Server.Search.Query.UserVerification.ThrowIfNotSiteAdmin(site);
			SiteSettings.ThrowIfUpgraded(site, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ScopeOperationObsolete));
		}
		return UnprotectedCreate(name, description, owningSiteUrl, displayInAdminUI, isUndeletable: false);
	}

	internal ScopeDisplayGroup UnprotectedCreate(string name, string description, Uri owningSiteUrl, bool displayInAdminUI, bool isUndeletable)
	{
		ULS.SendTraceTag(1684878388u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, LogPrefix + "creating new group '{0}'", name);
		ScopeDisplayGroup scopeDisplayGroup = new ScopeDisplayGroup(parentScopes, name, description, owningSiteUrl, !displayInAdminUI, isUndeletable);
		parentScopes.AddDisplayGroup(scopeDisplayGroup);
		displayGroups.Add(scopeDisplayGroup.id, scopeDisplayGroup);
		return scopeDisplayGroup;
	}

	/// <summary>Returns an enumerator that can be used to access the items in the display group collection.</summary>
	/// <returns>A System.Collections.IEnumerator object.</returns>
	public IEnumerator GetEnumerator()
	{
		return new ScopeDisplayGroupsEnumerator(this);
	}

	internal ScopeDisplayGroupCollection(ScopesManager parentScopes)
	{
		this.parentScopes = parentScopes;
		displayGroups = new Dictionary<int, ScopeDisplayGroup>();
	}

	internal IEnumerator<KeyValuePair<int, ScopeDisplayGroup>> GetEnumeratorInternal()
	{
		EnsurePopulated();
		return displayGroups.GetEnumerator();
	}

	internal void Remove(ScopeDisplayGroup displayGroup)
	{
		displayGroups.Remove(displayGroup.id);
	}

	internal void RemoveScope(Scope scope)
	{
		foreach (ScopeDisplayGroup value in displayGroups.Values)
		{
			value.Remove(scope);
		}
	}

	private void EnsurePopulated()
	{
		if (!isPopulated)
		{
			Populate();
		}
	}

	private void Populate()
	{
		ULS.SendTraceTag(1684878389u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "populating");
		displayGroups = parentScopes.GetDisplayGroupsInfo();
		isPopulated = true;
	}
}
