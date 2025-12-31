using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a scope rule that includes all items in the content index.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class AllContentScopeRule : ScopeRule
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
			string text = string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ReadOnlyPropertyMessage), new object[1] { "FilterBehavior" });
			ULS.SendTraceTag(1684878433u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, base.LogPrefix + "{0}", text);
			throw new InvalidOperationException(text);
		}
	}

	/// <summary>Gets the number of items in the content index that match the scope rule.</summary>
	/// <returns>A 32-bit integer representing the number of content items that match the scope rule.</returns>
	public override int Count => -1;

	internal AllContentScopeRule(Scope parentScope)
		: base(parentScope, ScopeRuleFilterBehavior.Include, ScopeRuleType.AllContent, UrlScopeRuleType.Folder, null, string.Empty)
	{
	}
}
