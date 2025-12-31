using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a scope rule that matches content items based on the display URL of the item.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class UrlScopeRule : ScopeRule
{
	/// <summary>Gets or sets the behavior of the URL scope rule filter.</summary>
	/// <returns>A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeRuleFilterBehavior" /> enumeration specifying the filter behavior for the scope rule.</returns>
	public override ScopeRuleFilterBehavior FilterBehavior
	{
		get
		{
			return filterBehavior;
		}
		set
		{
			ThrowIfNotBacked();
			ScopeRule.ThrowIfInvalidScopeRuleFilterBehavior(value, "FilterBehavior");
			ULS.SendTraceTag(1684878434u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, base.LogPrefix + "changing filter behavior to '{0}'", Enum.GetName(typeof(ScopeRuleFilterBehavior), value));
			if (value != filterBehavior)
			{
				isChanged = true;
				filterBehavior = value;
			}
		}
	}

	/// <summary>Gets the URL scope rule type.</summary>
	/// <returns>A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.UrlScopeRuleType" /> enumeration specifying the type of URL scope rule.</returns>
	public UrlScopeRuleType UrlRuleType
	{
		get
		{
			return urlRuleType;
		}
		set
		{
			ThrowIfNotBacked();
			ThrowIfInvalidUrlScopeRuleType(value, "UrlScopeRuleType");
			ULS.SendTraceTag(1684878435u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, base.LogPrefix + "changing URL rule type to '{0}'", Enum.GetName(typeof(UrlScopeRuleType), value));
			if (value != urlRuleType)
			{
				isChanged = true;
				urlRuleType = value;
			}
		}
	}

	/// <summary>Gets or sets the string to match with the content item's display URL.</summary>
	/// <returns>A string that contains the string to match for the URL scope rule.</returns>
	public string MatchingString
	{
		get
		{
			return userValue;
		}
		set
		{
			ThrowIfNotBacked();
			ULS.SendTraceTag(1684878436u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, base.LogPrefix + "changing matching string to '{0}'", value);
			if (value != userValue)
			{
				Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(value, "MatchingString", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, ScopesManager.MaxCharactersInUrl);
				isChanged = true;
				userValue = value;
			}
		}
	}

	/// <summary>Gets the number of items in the content index that match the URL scope rule.</summary>
	/// <returns>A 32-bit integer representing the number of content items that match the URL scope rule.</returns>
	public override int Count
	{
		get
		{
			ThrowIfNotBacked();
			return parentScope.Parent.GetUrlRuleCount(this);
		}
	}

	internal UrlScopeRule(Scope parentScope, ScopeRuleFilterBehavior filterBehavior, UrlScopeRuleType urlRuleType, string matchingString)
		: base(parentScope, filterBehavior, ScopeRuleType.Url, urlRuleType, null, matchingString)
	{
	}

	internal static void AssertValidUrlRuleType(UrlScopeRuleType type)
	{
	}

	internal static void ThrowIfInvalidUrlScopeRuleType(UrlScopeRuleType type, string parameterName)
	{
		Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange((int)type, parameterName, 0, 2);
	}
}
