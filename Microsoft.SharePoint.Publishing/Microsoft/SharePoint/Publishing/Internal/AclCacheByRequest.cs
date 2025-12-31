using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;

namespace Microsoft.SharePoint.Publishing.Internal;

internal class AclCacheByRequest : IAclCache
{
	private IDictionary<Guid, SPReusableAcl> aclForScope = new Dictionary<Guid, SPReusableAcl>();

	private bool containsAllAcls;

	private bool tooManyAcls;

	private ICacheManager CacheManager { get; set; }

	public SPReusableAcl this[Guid key]
	{
		get
		{
			aclForScope.TryGetValue(key, out var value);
			return value;
		}
		set
		{
			aclForScope[key] = value;
		}
	}

	public bool ContainsAllAcls => containsAllAcls;

	public bool TooManyAcls => tooManyAcls;

	public AclCacheByRequest(ICacheManager cacheManager)
	{
		CacheManager = cacheManager;
	}

	public SPBasePermissions GetEffectivePermissions(Guid scopeId, SPWeb contextWeb)
	{
		IDictionary<Guid, SPBasePermissions> dictionary = CacheManagerUtils.EffectivePermissionsCacheForCurrentUser(contextWeb);
		if (!dictionary.TryGetValue(scopeId, out var value))
		{
			SPReusableAcl sPReusableAcl = GetAclForScope(scopeId);
			if (sPReusableAcl != null)
			{
				value = (dictionary[scopeId] = contextWeb.Site.GetEffectiveRightsForAcl(sPReusableAcl, contextWeb));
			}
		}
		return value;
	}

	public SPReusableAcl GetAclForScope(Guid scopeId, bool disposeOfSite = false)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("PublishingAclCacheByRequest_GetAclForScope", TaggingUtilities.ReserveTag(7615317u), TaggingUtilities.ReserveTag(7615318u), TaggingUtilities.ReserveTag(7615319u));
		SPReusableAcl sPReusableAcl = this[scopeId];
		if (sPReusableAcl == null)
		{
			try
			{
				SPSite elevatedSite = CacheManager.ObjectFactory.ElevatedSite;
				sPReusableAcl = elevatedSite.GetReusableAclForScope(scopeId);
				if (sPReusableAcl != null)
				{
					this[scopeId] = sPReusableAcl;
				}
				else
				{
					ULS.SendTraceTag(6369484u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Failed to find ACL for ScopeId: {0}", scopeId.ToString());
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7615324u), "Object doesn't have an ACL in the WSS store");
				}
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(6369485u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Failed to find ACL for ScopeId: {0}", scopeId.ToString());
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7615325u), ex);
			}
			catch (UnauthorizedAccessException ex2)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7615326u), ex2);
				throw;
			}
		}
		if (sPReusableAcl != null)
		{
			sPReliabilityMonitor.Success();
		}
		return sPReusableAcl;
	}

	public bool UserHasRights(Guid scopeId, SPBasePermissions requiredPermissions, SPWeb contextWeb)
	{
		SPBasePermissions effectivePermissions = GetEffectivePermissions(scopeId, contextWeb);
		return (effectivePermissions & requiredPermissions) == requiredPermissions;
	}

	public void LoadAllAcls(SPSite site)
	{
		if (containsAllAcls || tooManyAcls)
		{
			return;
		}
		try
		{
			IDictionary<Guid, SPReusableAcl> allReusableAcls = site.GetAllReusableAcls();
			aclForScope.Clear();
			foreach (KeyValuePair<Guid, SPReusableAcl> item in allReusableAcls)
			{
				this[item.Key] = item.Value;
			}
			containsAllAcls = true;
		}
		catch (SPException)
		{
			tooManyAcls = true;
		}
	}

	public Dictionary<Guid, SPBasePermissions> GetEffectiveRightsForAllAcls(SPSite site, SPWeb web)
	{
		Dictionary<Guid, SPBasePermissions> dictionary = new Dictionary<Guid, SPBasePermissions>();
		foreach (KeyValuePair<Guid, SPReusableAcl> item in aclForScope)
		{
			dictionary.Add(item.Key, site.GetEffectiveRightsForAcl(item.Value, web));
		}
		return dictionary;
	}
}
