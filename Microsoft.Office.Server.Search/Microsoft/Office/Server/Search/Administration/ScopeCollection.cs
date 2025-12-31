using System;
using System.Collections;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.Office.Server.Search.Administration.Scope" /> objects.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class ScopeCollection : IEnumerable
{
	private ConcurrentDictionary<int, Scope> concurrentScopes;

	private ScopesManager scopesManager;

	private bool isPopulated;

	internal IDictionary<int, Scope> scopes => concurrentScopes;

	/// <summary>Gets the specified scope from the collection.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.Scope" /> object that represents the specified scope.</returns>
	/// <param name="id">A 32-bit integer that specifies the scope ID.</param>
	public Scope this[int id]
	{
		get
		{
			Scope scope = null;
			if (!concurrentScopes.TryGetValue(id, out scope))
			{
				try
				{
					scope = new Scope(scopesManager, id);
				}
				catch (DeletedConcurrencyException)
				{
					throw new KeyNotFoundException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundException_FormatMessage), new object[2]
					{
						Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Scope_Name),
						id.ToString(CultureInfo.CurrentCulture)
					}));
				}
				concurrentScopes.AddOrUpdate(scope.ID, scope, (int key, Scope oldValue) => scope);
			}
			if (!scopesManager.CheckViewRights(scope))
			{
				return null;
			}
			return scope;
		}
	}

	/// <summary>Gets the number of <see cref="T:Microsoft.Office.Server.Search.Administration.Scope" /> objects in the collection.</summary>
	/// <returns>A 32-bit integer representing the number of scopes in the collection.</returns>
	public int Count
	{
		get
		{
			scopesManager.CheckSearchAdministrationRights();
			if (!isPopulated)
			{
				return scopesManager.GetScopesCount();
			}
			return scopes.Count;
		}
	}

	internal int VisibleCount
	{
		get
		{
			scopesManager.CheckSearchAdministrationRights();
			if (!isPopulated)
			{
				return scopesManager.GetVisibleScopesCount();
			}
			int num = 0;
			IEnumerator enumerator = GetEnumerator();
			try
			{
				while (enumerator.MoveNext())
				{
					Scope scope = (Scope)enumerator.Current;
					if (scope.DisplayInAdminUI)
					{
						num++;
					}
				}
				return num;
			}
			finally
			{
				IDisposable disposable = enumerator as IDisposable;
				if (disposable != null)
				{
					disposable.Dispose();
				}
			}
		}
	}

	private string LogPrefix => $"'{scopesManager.SearchApplicationDisplayName}', all scopes: ";

	/// <summary>Creates a new scope.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.Scope" /> object.</returns>
	/// <param name="name">A string specifying the scope name.</param>
	/// <param name="description">A string specifying the scope description.</param>
	/// <param name="owningSiteUrl">A System.Uri object representing the owning site URL.</param>
	/// <param name="displayInAdminUI">true to display the scope in the Shared Service Provider Administrator user interface; otherwise, false.</param>
	/// <param name="alternateResultsPage">A string specifying the alternate results page for the scope.</param>
	/// <param name="compilationType">A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeCompilationType" />  enumeration specifying the type of scope compilation.</param>
	public Scope Create(string name, string description, Uri owningSiteUrl, bool displayInAdminUI, string alternateResultsPage, ScopeCompilationType compilationType)
	{
		return Create(name, description, owningSiteUrl, displayInAdminUI, alternateResultsPage, compilationType, null);
	}

	public Scope Create(string name, string description, Uri owningSiteUrl, bool displayInAdminUI, string alternateResultsPage, ScopeCompilationType compilationType, string filter)
	{
		if (name != null)
		{
			name = name.Trim();
		}
		if (owningSiteUrl != null)
		{
			using (SPSite site = new SPSite(owningSiteUrl.ToString()))
			{
				Microsoft.Office.Server.Search.Query.UserVerification.ThrowIfNotSiteAdmin(site);
				SiteSettings.ThrowIfUpgraded(site, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ScopeOperationObsolete));
			}
			Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(name, "name", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong | Microsoft.Office.Server.Search.StringRestrictions.MustNotContainIllegalKeywordQueryCharacters, ScopesManager.MaxCharactersInName);
			Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(description, "description", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, ScopesManager.MaxCharactersInDescription);
			if (alternateResultsPage != null)
			{
				Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(alternateResultsPage, "alternateResultsPage", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, ScopesManager.MaxCharactersInUrl);
			}
			if (filter != null)
			{
				Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(filter, "filter", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, ScopesManager.MaxCharactersInFilter);
			}
			Scope.ThrowIfInvalidScopeCompilationType(compilationType, "compilationType");
			ULS.SendTraceTag(1684878458u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, LogPrefix + "creating new scope '{0}'", name);
			Scope scope = new Scope(scopesManager, name, description, owningSiteUrl, !displayInAdminUI, alternateResultsPage, compilationType, filter);
			scopesManager.AddScope(scope);
			scopes.Add(scope.id, scope);
			return scope;
		}
		scopesManager.CheckSearchAdministrationRights();
		throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ScopeOperationObsolete));
	}

	/// <summary>Returns an enumerator that can be used to access the items in the scope collection.</summary>
	/// <returns>A System.Collections.IEnumerator object.</returns>
	public IEnumerator GetEnumerator()
	{
		scopesManager.CheckSearchAdministrationRights();
		return new Microsoft.Office.Server.Search.Administration.ScopesEnumerator(this);
	}

	internal ScopeCollection(ScopesManager scopesManager)
	{
		this.scopesManager = scopesManager;
		concurrentScopes = new ConcurrentDictionary<int, Scope>();
	}

	internal IEnumerator<KeyValuePair<int, Scope>> GetEnumeratorInternal()
	{
		EnsurePopulated();
		return scopes.GetEnumerator();
	}

	internal void Remove(Scope scope)
	{
		scopes.Remove(scope.id);
	}

	internal void RemoveById(int id)
	{
		scopes.Remove(id);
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
		ULS.SendTraceTag(1684878640u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "populating");
		concurrentScopes = new ConcurrentDictionary<int, Scope>(scopesManager.GetScopesInfo());
		isPopulated = true;
	}
}
