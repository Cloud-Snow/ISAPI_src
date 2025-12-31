using System;
using System.ComponentModel;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a site hit rule, which is used by the Enterprise Search index engine to determine how many simultaneous requests are allowed, and the time interval between sequential requests, for a specified server.</summary>
[Guid("BFEE3BC8-94EA-47CB-BE44-5A9ED7660535")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SiteHitRule
{
	private bool bDeleted;

	private string site;

	private int hitRate;

	private SiteHitRulesCollection parent;

	private SiteHitRuleBehavior behavior;

	/// <summary>Gets the site that the hit rule applies to.</summary>
	/// <returns>A string that contains the name of the site the rule applies to.</returns>
	public string Site => site;

	/// <summary>Gets or sets the hit rate, which represents the number of simultaneous requests allowed or the interval between sequential requests, for a specified server.</summary>
	/// <returns> A 32-bit integer representing the hit rate.</returns>
	public int HitRate
	{
		get
		{
			return hitRate;
		}
		set
		{
			ValidateState();
			Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange(value, "HitRate", 1, int.MaxValue);
			hitRate = value;
		}
	}

	/// <summary>Gets or sets the site hit rule type.</summary>
	/// <returns>A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.SiteHitRuleBehavior" /> enumeration specifying the rule type.</returns>
	public SiteHitRuleBehavior Behavior
	{
		get
		{
			return behavior;
		}
		set
		{
			if (!Enum.IsDefined(typeof(SiteHitRuleBehavior), value))
			{
				throw new InvalidEnumArgumentException("Behavior", (int)value, typeof(SiteHitRuleBehavior));
			}
			ValidateState();
			behavior = value;
		}
	}

	internal SiteHitRule(string site, int hitRate, SiteHitRuleBehavior behavior, SiteHitRulesCollection parent)
	{
		if (!Enum.IsDefined(typeof(SiteHitRuleBehavior), behavior))
		{
			throw new InvalidEnumArgumentException("behavior", (int)behavior, typeof(SiteHitRuleBehavior));
		}
		this.site = site;
		this.hitRate = hitRate;
		this.parent = parent;
		this.behavior = behavior;
		bDeleted = false;
	}

	private void ValidateState()
	{
		if (bDeleted)
		{
			ULS.SendTraceTag(1684760888u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Site hit rule {0} already deleted.", site);
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectDeletedExceptionMessage), new object[1] { site }));
		}
	}

	/// <summary>Deletes the site hit rule.</summary>
	public void Delete()
	{
		ValidateState();
		parent.Remove(this);
		bDeleted = true;
	}

	/// <summary>Updates the site hit rule.</summary>
	public void Update()
	{
		ValidateState();
		parent.UpdateConfigDb();
		ULS.SendMappedEventTag(1718052145u, ULSEvent.eventAdminAudit_SiteHitRuleModified, site, Microsoft.Office.Server.Search.Administration.SearchApi.GetCurrentUserForAudit());
	}
}
