using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a collection of scope rules.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class ScopeRuleCollection : IEnumerable
{
	private IDictionary<int, ScopeRule> rules;

	private Scope parentScope;

	private bool isPopulated;

	/// <summary>Gets the specified scope rule from the collection.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeRule" /> object.</returns>
	/// <param name="id">A 32-bit integer that specifies the scope rule ID.</param>
	public ScopeRule this[int id]
	{
		get
		{
			if (rules.ContainsKey(id))
			{
				return rules[id];
			}
			ScopeRule ruleInfo = parentScope.GetRuleInfo(id);
			if (ruleInfo == null)
			{
				throw new KeyNotFoundException();
			}
			rules.Add(ruleInfo.ID, ruleInfo);
			return ruleInfo;
		}
	}

	/// <summary>Gets the number of <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeRule" /> objects in the collection.</summary>
	/// <returns>A 32-bit integer representing the number of scope rules in the collection.</returns>
	public int Count
	{
		get
		{
			if (!isPopulated)
			{
				return parentScope.Parent.GetRulesCount(parentScope);
			}
			return rules.Count;
		}
	}

	private string LogPrefix => $"'{parentScope.Parent.SearchApplicationDisplayName}', scope '{parentScope.Name}': ";

	/// <summary>Creates a scope rule that matches all the content.</summary>
	/// <returns>An <see cref="Microsoft.Office.Server.Search.Administration.AllContentScopeRule" /> object.</returns>
	public AllContentScopeRule CreateAllContentRule()
	{
		parentScope.ThrowIfNotAdmin(sspAdminAlwaysAllowed: false);
		ULS.SendTraceTag(1684878440u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, LogPrefix + "creating all content rule");
		AllContentScopeRule allContentScopeRule = new AllContentScopeRule(parentScope);
		ThrowIfDupRuleExists(allContentScopeRule);
		parentScope.ScopesManager.AddRule(allContentScopeRule);
		rules.Add(allContentScopeRule.ID, allContentScopeRule);
		parentScope.OnRulesChanged();
		return allContentScopeRule;
	}

	/// <summary>Creates a scope rule based on the display URL of the content item.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.UrlScopeRule" /> object.</returns>
	/// <param name="filterBehavior">A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeRuleFilterBehavior" /> enumeration specifying the filter behavior for the scope rule.</param>
	/// <param name="urlRuleType">A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.UrlScopeRuleType" /> enumeration specifying the URL scope rule type.</param>
	/// <param name="matchingText">A string containing the text to match to the display URL for the scope rule.</param>
	public UrlScopeRule CreateUrlRule(ScopeRuleFilterBehavior filterBehavior, UrlScopeRuleType urlRuleType, string matchingText)
	{
		parentScope.ThrowIfNotAdmin(sspAdminAlwaysAllowed: false);
		ScopeRule.ThrowIfInvalidScopeRuleFilterBehavior(filterBehavior, "filterBehavior");
		UrlScopeRule.ThrowIfInvalidUrlScopeRuleType(urlRuleType, "urlRuleType");
		Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(matchingText, "matchingText", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, ScopesManager.MaxCharactersInUrl);
		ULS.SendTraceTag(1684878441u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, LogPrefix + "creating URL rule");
		UrlScopeRule urlScopeRule = new UrlScopeRule(parentScope, filterBehavior, urlRuleType, matchingText);
		ThrowIfDupRuleExists(urlScopeRule);
		parentScope.ScopesManager.AddRule(urlScopeRule);
		rules.Add(urlScopeRule.ID, urlScopeRule);
		parentScope.OnRulesChanged();
		return urlScopeRule;
	}

	/// <summary>Creates a scope rule based on a managed property value.</summary>
	/// <param name="filterBehavior">A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeRuleFilterBehavior" /> enumeration specifying the filter behavior for the scope rule.</param>
	/// <param name="property">A <see cref="T:Microsoft.Office.Server.Search.Administration.ManagedProperty" /> object representing the managed property for the scope rule.</param>
	/// <param name="value">A string containing the managed property value for the scope rule.</param>
	public PropertyQueryScopeRule CreatePropertyQueryRule(ScopeRuleFilterBehavior filterBehavior, ManagedProperty property, string value)
	{
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(property, "property");
		return CreatePropertyQueryRule(filterBehavior, new ManagedPropertyInfo(property), value);
	}

	public PropertyQueryScopeRule CreatePropertyQueryRule(ScopeRuleFilterBehavior filterBehavior, ManagedPropertyInfo property, string value)
	{
		parentScope.ThrowIfNotAdmin(sspAdminAlwaysAllowed: false);
		ScopeRule.ThrowIfInvalidScopeRuleFilterBehavior(filterBehavior, "filterBehavior");
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(property, "property");
		ScopeRule.ThrowIfUnscopifiedProperty(property, "property");
		Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(value, "value", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, ScopesManager.MaxCharactersInUrl);
		ULS.SendTraceTag(1684878442u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, LogPrefix + "creating property query rule");
		PropertyQueryScopeRule propertyQueryScopeRule = new PropertyQueryScopeRule(parentScope, filterBehavior, property, value);
		ThrowIfDupRuleExists(propertyQueryScopeRule);
		parentScope.ScopesManager.AddRule(propertyQueryScopeRule);
		rules.Add(propertyQueryScopeRule.ID, propertyQueryScopeRule);
		parentScope.OnRulesChanged();
		return propertyQueryScopeRule;
	}

	/// <summary>Returns an enumerator that can be used to access the items in the scope rule collection.</summary>
	/// <returns>A System.Collections.IEnumerator object.</returns>
	public IEnumerator GetEnumerator()
	{
		return new ScopeRulesEnumerator(this);
	}

	internal ScopeRuleCollection(Scope parentScope)
	{
		this.parentScope = parentScope;
		rules = new Dictionary<int, ScopeRule>();
	}

	internal IEnumerator<KeyValuePair<int, ScopeRule>> GetEnumeratorInternal()
	{
		EnsurePopulated();
		return rules.GetEnumerator();
	}

	internal void Remove(ScopeRule rule)
	{
		rules.Remove(rule.id);
		parentScope.OnRulesChanged();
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
		ULS.SendTraceTag(1684878443u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "populating");
		rules = parentScope.GetRulesInfo();
		isPopulated = true;
	}

	internal void ThrowIfDupRuleExists(ScopeRule newrule)
	{
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(newrule, "newrule");
		IEnumerator enumerator = GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				ScopeRule scopeRule = (ScopeRule)enumerator.Current;
				if ((newrule.id == -1 || newrule.id != scopeRule.ID) && scopeRule.IsEqualRule(newrule))
				{
					throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ScopeRuleDuplicated)));
				}
			}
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
