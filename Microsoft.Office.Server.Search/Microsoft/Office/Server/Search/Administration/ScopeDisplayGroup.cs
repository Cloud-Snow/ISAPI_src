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

/// <summary>Represents a scope display group.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class ScopeDisplayGroup : IEnumerable
{
	internal int id;

	internal string name;

	internal string description;

	internal Microsoft.Office.Server.Search.Administration.Consumer owner;

	internal bool isHidden;

	internal bool isUndeletable;

	internal DateTime lastModifiedTime;

	internal string lastModifiedBy;

	internal List<int> scopeIDs;

	internal int defaultScopeID;

	internal ScopesManager parentScopes;

	internal bool isDeleted;

	private bool isChanged;

	private bool isListPopulated;

	private bool isListChanged;

	/// <summary>Gets the specified scope from the display group's scope collection.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.Scope" /> object.</returns>
	/// <param name="index">A 32-bit integer that specifies the index.</param>
	public Scope this[int index]
	{
		get
		{
			ThrowIfDeleted();
			EnsureListPopulated();
			return parentScopes.AllScopes[scopeIDs[index]];
		}
	}

	/// <summary>Gets the scope display group ID.</summary>
	/// <returns>A 32-bit integer that contains the ID.</returns>
	public int ID
	{
		get
		{
			ThrowIfDeleted();
			return id;
		}
	}

	/// <summary>Gets or sets the display group name.</summary>
	/// <returns>A string that contains the display group name.</returns>
	public string Name
	{
		get
		{
			ThrowIfDeleted();
			return name;
		}
		set
		{
			if (value != null)
			{
				value = value.Trim();
			}
			ThrowIfNotAdmin();
			ThrowIfDeleted();
			Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(value, "Name", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, ScopesManager.MaxCharactersInName);
			ULS.SendTraceTag(1684878194u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "setting name to '{0}'", value);
			if (value != name)
			{
				isChanged = true;
				name = value;
			}
		}
	}

	/// <summary>Gets or sets the description for the display group.</summary>
	/// <returns>A string containing the description.</returns>
	public string Description
	{
		get
		{
			ThrowIfDeleted();
			return description;
		}
		set
		{
			ThrowIfNotAdmin();
			ThrowIfDeleted();
			Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(value, "Description", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, ScopesManager.MaxCharactersInDescription);
			ULS.SendTraceTag(1684878195u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "setting description to '{0}'", value);
			if (value != description)
			{
				isChanged = true;
				description = value;
			}
		}
	}

	/// <summary>Gets the site that owns the display group.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the site that owns the scope.</returns>
	public SPSite OwningSite
	{
		get
		{
			ThrowIfDeleted();
			return owner.SPSite;
		}
	}

	/// <summary>Gets or sets a Boolean value that indicates whether a scope is displayed in the scope Administration user interface.</summary>
	/// <returns>true if the scope is displayed; otherwise, false.</returns>
	public bool DisplayInAdminUI
	{
		get
		{
			ThrowIfDeleted();
			return !isHidden;
		}
		set
		{
			ThrowIfNotAdmin();
			ThrowIfDeleted();
			ULS.SendTraceTag(1684878196u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "setting hidden state to '{0}'", (!value).ToString(CultureInfo.InvariantCulture));
			if (!value != isHidden)
			{
				isChanged = true;
				isHidden = !value;
			}
		}
	}

	/// <summary>Gets the time when the display group was last modified.</summary>
	/// <returns>A System.DateTime value that specifies when the display group was last modified.</returns>
	public DateTime LastModifiedTime
	{
		get
		{
			ThrowIfDeleted();
			return lastModifiedTime;
		}
	}

	/// <summary>Gets the name of the user who last modified the display group.</summary>
	/// <returns>A string containing the name of the last user to modify the display group.</returns>
	public string LastModifiedBy
	{
		get
		{
			ThrowIfDeleted();
			return lastModifiedBy;
		}
	}

	/// <summary>Gets or sets the default scope for the display group.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.Scope" /> object representing the display group's default scope.</returns>
	public Scope Default
	{
		get
		{
			ThrowIfDeleted();
			if (-1 == defaultScopeID)
			{
				return null;
			}
			return parentScopes.AllScopes[defaultScopeID];
		}
		set
		{
			ThrowIfNotAdmin();
			UnprotectedSetDefault(value);
		}
	}

	/// <summary>Specifies the number of scopes that are part of this display group.</summary>
	/// <returns>A 32-bit integer representing the number of scopes in the display group.</returns>
	public int Count
	{
		get
		{
			ThrowIfDeleted();
			EnsureListPopulated();
			return scopeIDs.Count;
		}
	}

	internal bool IsUndeletable => isUndeletable;

	private string LogPrefix => $"'{parentScopes.SearchApplicationDisplayName}', scope display group '{Name}': ";

	internal void UnprotectedSetDefault(Scope scope)
	{
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(scope, "scope");
		ThrowIfDeleted();
		ULS.SendTraceTag(1684878197u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "setting default scope to '{0}'", scope.Name);
		if (scope.ID != defaultScopeID)
		{
			isChanged = true;
			defaultScopeID = scope.ID;
		}
	}

	/// <summary>Returns an enumerator that can be used to access the items in the display group's scope collection.</summary>
	/// <returns>A System.Collections.IEnumerator object.</returns>
	public IEnumerator GetEnumerator()
	{
		return new ScopeDisplayGroupEnumerator(this);
	}

	/// <summary>Adds a scope to the display group's scope collection.</summary>
	/// <param name="scope">A <see cref="T:Microsoft.Office.Server.Search.Administration.Scope" /> object.</param>
	public void Add(Scope scope)
	{
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(scope, "scope");
		ThrowIfNotAdmin();
		UnprotectedAdd(scope);
	}

	internal void UnprotectedAdd(Scope scope)
	{
		ThrowIfDeleted();
		ULS.SendTraceTag(1684878198u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "adding scope '{0}'", scope.Name);
		EnsureListPopulated();
		scopeIDs.Add(scope.ID);
		if (-1 == defaultScopeID)
		{
			defaultScopeID = scope.ID;
			isChanged = true;
		}
		isListChanged = true;
	}

	/// <summary>Removes all the scopes from the display group's scope collection.</summary>
	public void Clear()
	{
		ThrowIfNotAdmin();
		ThrowIfDeleted();
		ULS.SendTraceTag(1684878199u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "clearing");
		EnsureListPopulated();
		scopeIDs.Clear();
		isListChanged = true;
	}

	/// <summary>Gets a Boolean value indicating whether the display group's scope collection contains the specified scope.</summary>
	/// <returns>true indicates the display group's scope collection includes the specified scope; otherwise, false.</returns>
	/// <param name="scope">A <see cref="T:Microsoft.Office.Server.Search.Administration.Scope" /> object.</param>
	public bool Contains(Scope scope)
	{
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(scope, "scope");
		ThrowIfDeleted();
		EnsureListPopulated();
		return scopeIDs.Contains(scope.ID);
	}

	/// <summary>Gets the index for a specified scope.</summary>
	/// <returns>A 32-bit integer that contains the index of the scope in the display group's scope collection.</returns>
	/// <param name="scope">A <see cref="T:Microsoft.Office.Server.Search.Administration.Scope" /> object.</param>
	public int IndexOf(Scope scope)
	{
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(scope, "scope");
		ThrowIfDeleted();
		EnsureListPopulated();
		return scopeIDs.IndexOf(scope.ID);
	}

	/// <summary>Adds a scope to the display group's scope collection, at the specified index.</summary>
	/// <param name="index">A 32-bit integer that specifies the index position at which to insert the scope.</param>
	/// <param name="scope">A <see cref="T:Microsoft.Office.Server.Search.Administration.Scope" /> object.</param>
	public void Insert(int index, Scope scope)
	{
		Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange(index, "index", 0, Count);
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(scope, "scope");
		ThrowIfNotAdmin();
		ThrowIfDeleted();
		ULS.SendTraceTag(1684878200u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "inserting scope '{0}' at index '{1}'", scope.Name, index.ToString(CultureInfo.InvariantCulture));
		EnsureListPopulated();
		scopeIDs.Insert(index, scope.ID);
		isListChanged = true;
	}

	/// <summary>Removes the specified scope from the display group's scope collection.</summary>
	/// <param name="scope">A <see cref="T:Microsoft.Office.Server.Search.Administration.Scope" /> object.</param>
	public void Remove(Scope scope)
	{
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(scope, "scope");
		ThrowIfNotAdmin();
		ThrowIfDeleted();
		ULS.SendTraceTag(1684878201u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "removing scope '{0}'", scope.Name);
		EnsureListPopulated();
		scopeIDs.Remove(scope.ID);
		if (scope.ID == defaultScopeID)
		{
			defaultScopeID = -1;
		}
		isListChanged = true;
	}

	/// <summary>Removes the scope at the specified index position from the display group's scope collection.</summary>
	/// <param name="index">A 32-bit integer that specifies the index position of the scope to remove.</param>
	public void RemoveAt(int index)
	{
		Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange(index, "index", 0, Count - 1);
		ThrowIfNotAdmin();
		ThrowIfDeleted();
		ULS.SendTraceTag(1684878202u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "removing scope at index '{0}'", index.ToString(CultureInfo.InvariantCulture));
		EnsureListPopulated();
		scopeIDs.RemoveAt(index);
		isListChanged = true;
	}

	/// <summary>Deletes the display group.</summary>
	public void Delete()
	{
		ThrowIfNotAdmin();
		if (isUndeletable)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CannotBeDeletedException_FormatMessage), new object[2]
			{
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ScopeDisplayGroup_Name),
				name
			}));
		}
		InternalDelete();
	}

	internal void InternalDelete()
	{
		ThrowIfDeleted();
		ULS.SendTraceTag(1684878384u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, LogPrefix + "deleting");
		parentScopes.AllDisplayGroups.Remove(this);
		parentScopes.DropDisplayGroup(this);
		isDeleted = true;
	}

	/// <summary>Updates the scope display group with the specified changes.</summary>
	public void Update()
	{
		ThrowIfNotAdmin();
		UnprotectedUpdate();
	}

	internal void UnprotectedUpdate()
	{
		ThrowIfDeleted();
		ULS.SendTraceTag(1684878385u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "updating");
		if (isChanged)
		{
			parentScopes.SetDisplayGroupInfo(this);
			isChanged = false;
		}
		if (isListChanged)
		{
			parentScopes.SetDisplayGroupListInfo(this);
			isListChanged = false;
		}
	}

	internal ScopeDisplayGroup(ScopesManager parentScopes, string name, string description, Uri owningSiteUrl, bool isHidden, bool isUndeletable)
	{
		this.parentScopes = parentScopes;
		this.name = name;
		this.description = description;
		string asConsumerName = Microsoft.Office.Server.Search.Administration.Consumer.GetAsConsumerName(owningSiteUrl);
		owner = this.parentScopes.Consumers[asConsumerName];
		this.isHidden = isHidden;
		this.isUndeletable = isUndeletable;
		scopeIDs = new List<int>();
		defaultScopeID = -1;
		lastModifiedTime = DateTime.Now.ToUniversalTime();
		lastModifiedBy = Environment.UserName;
	}

	internal ScopeDisplayGroup(ScopesManager parentScopes, int id)
	{
		this.parentScopes = parentScopes;
		this.id = id;
		this.parentScopes.GetDisplayGroupInfo(this);
	}

	internal IEnumerator<int> GetEnumeratorInternal()
	{
		EnsureListPopulated();
		return scopeIDs.GetEnumerator();
	}

	private void EnsureListPopulated()
	{
		if (!isListPopulated)
		{
			PopulateList();
		}
	}

	private void PopulateList()
	{
		ULS.SendTraceTag(1684878386u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "populating scope list");
		scopeIDs = parentScopes.GetDisplayGroupListInfo(this);
		isListPopulated = true;
		isListChanged = false;
	}

	private void ThrowIfNotAdmin()
	{
		using SPSite sPSite = owner.SPSite;
		if (sPSite == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ScopeOperationObsolete));
		}
		Microsoft.Office.Server.Search.Query.UserVerification.ThrowIfNotSiteAdmin(sPSite);
		SiteSettings.ThrowIfUpgraded(sPSite, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ScopeOperationObsolete));
	}

	private void ThrowIfDeleted()
	{
		if (isDeleted)
		{
			ULS.SendTraceTag(1684878387u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Using deleted object {0}", name);
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectDeletedException_FormatMessage), new object[2]
			{
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ScopeDisplayGroup_Name),
				name
			}));
		}
	}
}
