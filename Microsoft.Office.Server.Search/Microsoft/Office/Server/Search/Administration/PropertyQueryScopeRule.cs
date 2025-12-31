using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a scope rule that matches content items based on a property/value comparison.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class PropertyQueryScopeRule : ScopeRule
{
	/// <summary>Gets or sets the behavior of the scope rule filter.</summary>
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
			ULS.SendTraceTag(1684878437u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, base.LogPrefix + "changing filter behavior to '{0}'", Enum.GetName(typeof(ScopeRuleFilterBehavior), value));
			if (value != filterBehavior)
			{
				isChanged = true;
				filterBehavior = value;
			}
		}
	}

	/// <summary>Gets or sets the managed property to use for the scope rule.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.ManagedProperty" /> object.</returns>
	public ManagedPropertyInfo Property
	{
		get
		{
			return property;
		}
		set
		{
			ThrowIfNotBacked();
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(value, "Property");
			ULS.SendTraceTag(1684878438u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, base.LogPrefix + "changing property to '{0}'", value.Name);
			if (property == null || value.Pid != property.Pid)
			{
				isChanged = true;
				property = value;
			}
		}
	}

	/// <summary>Gets or sets the managed property value to use for the scope rule.</summary>
	/// <returns>A string specifying the managed property value.</returns>
	public string Value
	{
		get
		{
			return userValue;
		}
		set
		{
			ThrowIfNotBacked();
			Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(value, "Value", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, ScopesManager.MaxCharactersInUrl);
			string normalizedValue = GetNormalizedValue(property, value);
			ULS.SendTraceTag(1684878439u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, base.LogPrefix + "setting value to '{0}'", normalizedValue);
			if (normalizedValue != userValue)
			{
				isChanged = true;
				userValue = normalizedValue;
			}
		}
	}

	/// <summary>Gets the number of items in the content index that match the scope rule.</summary>
	/// <returns>A 32-bit integer representing the number of content items that match the scope rule.</returns>
	public override int Count
	{
		get
		{
			ThrowIfNotBacked();
			return parentScope.Parent.GetPropertyQueryRuleCount(this);
		}
	}

	internal PropertyQueryScopeRule(Scope parentScope, ScopeRuleFilterBehavior filterBehavior, ManagedPropertyInfo property, string value)
		: base(parentScope, filterBehavior, ScopeRuleType.PropertyQuery, UrlScopeRuleType.Folder, property, GetNormalizedValue(property, value))
	{
	}

	private static string GetNormalizedValue(ManagedPropertyInfo property, string value)
	{
		if (property.ManagedType == ManagedDataType.YesNo)
		{
			if (string.Equals(value, "true", StringComparison.OrdinalIgnoreCase) || string.Equals(value, "yes", StringComparison.OrdinalIgnoreCase) || string.Equals(value, "1", StringComparison.Ordinal))
			{
				return "1";
			}
			return "0";
		}
		return value;
	}
}
