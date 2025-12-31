using System;
using System.Collections;
using System.Collections.Generic;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Publishing.Internal;

namespace Microsoft.SharePoint.Publishing;

internal class AclCache : ObjectCache<Guid, SPReusableAcl>, IAclCache
{
	private const int MaxAclEntries = 10000;

	private CacheManager cacheManager;

	private bool containsAllAcls;

	private bool tooManyAcls;

	public bool ContainsAllAcls => containsAllAcls;

	public bool TooManyAcls => tooManyAcls;

	public AclCache(string cacheName, CacheManager cacheManager)
		: base(cacheName)
	{
		base.MaximumCacheSize = 10000;
		this.cacheManager = cacheManager;
	}

	public void AddAclIfNecessary(Guid scopeId, SPSecurableObject o)
	{
		if (scopeId == Guid.Empty)
		{
			throw new ArgumentException(Resources.GetFormattedString("ErrorInvalidScopeId"));
		}
		if (!ContainsKey(scopeId))
		{
			this[scopeId] = o.ReusableAcl;
		}
	}

	public SPReusableAcl GetAclForScope(Guid scopeId, bool disposeOfSite = false)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("PublishingAclCache_GetAclForScope", TaggingUtilities.ReserveTag(7615327u), TaggingUtilities.ReserveTag(7615328u), TaggingUtilities.ReserveTag(7615329u));
		SPReusableAcl sPReusableAcl = this[scopeId];
		if (sPReusableAcl == null)
		{
			SPSite superReaderSite = cacheManager.ObjectFactory.SuperReaderSite;
			try
			{
				sPReusableAcl = superReaderSite.GetReusableAclForScope(scopeId);
				if (sPReusableAcl != null)
				{
					this[scopeId] = sPReusableAcl;
				}
				else
				{
					ULS.SendTraceTag(6369551u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Failed to find ACL for ScopeId: {0}", scopeId.ToString());
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7615330u), "Object doesn't have an ACL in the WSS store");
				}
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(6369552u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Failed to find ACL for ScopeId: {0}", scopeId.ToString());
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7615331u), ex);
			}
			catch (UnauthorizedAccessException ex2)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7615360u), ex2);
				throw;
			}
			finally
			{
				if (disposeOfSite)
				{
					superReaderSite.Close();
				}
				else
				{
					CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(superReaderSite);
				}
			}
		}
		if (sPReusableAcl != null)
		{
			sPReliabilityMonitor.Success();
		}
		return sPReusableAcl;
	}

	public override void UpdateGlobalVersion(long value)
	{
		if (globalVersionNumber < value)
		{
			containsAllAcls = false;
		}
		base.UpdateGlobalVersion(value);
	}

	public void LoadAllAcls(SPSite site)
	{
		if (containsAllAcls || tooManyAcls)
		{
			return;
		}
		using (AcquireWriterLock())
		{
			try
			{
				IDictionary<Guid, SPReusableAcl> allReusableAcls = site.GetAllReusableAcls();
				base.HashTable.Clear();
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
	}

	public Dictionary<Guid, SPBasePermissions> GetEffectiveRightsForAllAcls(SPSite site, SPWeb web)
	{
		Dictionary<Guid, SPBasePermissions> dictionary = new Dictionary<Guid, SPBasePermissions>();
		using (AcquireReaderLock())
		{
			foreach (DictionaryEntry item in base.HashTable)
			{
				CacheEntry<Guid, SPReusableAcl> cacheEntry = item.Value as CacheEntry<Guid, SPReusableAcl>;
				dictionary.Add((Guid)item.Key, site.GetEffectiveRightsForAcl(cacheEntry.Value, web));
			}
			return dictionary;
		}
	}

	public SPBasePermissions GetEffectivePermissions(Guid scopeId, SPWeb contextWeb)
	{
		SPBasePermissions value = SPBasePermissions.EmptyMask;
		Dictionary<Guid, SPBasePermissions> dictionary = CacheManagerUtils.EffectivePermissionsCacheForCurrentUser(contextWeb);
		if (!dictionary.TryGetValue(scopeId, out value))
		{
			SPReusableAcl aclForScope = GetAclForScope(scopeId);
			if (aclForScope != null)
			{
				value = (dictionary[scopeId] = contextWeb.Site.GetEffectiveRightsForAcl(aclForScope, contextWeb));
			}
		}
		return value;
	}

	public bool UserHasRights(Guid scopeId, SPBasePermissions requiredPermissions, SPWeb contextWeb)
	{
		SPBasePermissions effectivePermissions = GetEffectivePermissions(scopeId, contextWeb);
		return (effectivePermissions & requiredPermissions) == requiredPermissions;
	}
}
