using System;
using System.Collections;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Allows the user to update the site-wide cache settings.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SiteCacheSettingsWriter : SiteCacheSettings
{
	private SPSite currentSite;

	private Hashtable properties;

	private bool updateWebApp;

	/// <summary>Gets or sets a value that indicates whether or not a new cache should be created for each request. This property should only be used for testing purposes.</summary>
	public new bool CreateCachePerRequest
	{
		get
		{
			return base.CreateCachePerRequest;
		}
		set
		{
			SetBooleanProperty("CreateCachePerRequest", value);
		}
	}

	/// <summary>Gets or sets a value that indicates whether or not to enble the cache. </summary>
	public new bool EnableCache
	{
		get
		{
			return base.EnableCache;
		}
		set
		{
			SetBooleanProperty("EnableCache", value);
		}
	}

	/// <summary>Gets or sets a value that indicates whether the cross-list query cache is invalidated when data in the site changes.</summary>
	public new bool CbqFlushOnSiteChange
	{
		get
		{
			return base.CbqFlushOnSiteChange;
		}
		set
		{
			SetBooleanProperty("CBQFlushOnSiteChange", value);
		}
	}

	/// <summary>Gets or sets a value that indicates whether the cross-list query cache is invalidated after a fixed amount of time.</summary>
	public new bool CbqFlushOnTimeChange
	{
		get
		{
			return base.CbqFlushOnTimeChange;
		}
		set
		{
			SetBooleanProperty("CBQFlushOnTimeChange", value);
		}
	}

	/// <summary>Gets or sets a value that indicates the multiplication factor that should be applied to the result sets for a cross-list query. This allows for security trimming and other options to take place while still returning a full result set.</summary>
	public new int CbqMultiplier
	{
		get
		{
			return base.CbqMultiplier;
		}
		set
		{
			if (value < 1)
			{
				value = 1;
			}
			SetIntProperty("CBQMultiplier", value);
		}
	}

	/// <summary>Gets or sets an integer that indicates the number of seconds to keep the cross-list query result cached if the FlushOnTimeChange option is enabled.</summary>
	public new int CbqTimeToLive
	{
		get
		{
			return base.CbqTimeToLive;
		}
		set
		{
			if (value < 1)
			{
				value = 1;
			}
			SetIntProperty("CBQTimeToLive", value);
		}
	}

	/// <summary>Gets or sets a value that indicates whether to enable debugging output.</summary>
	public new bool EnableDebuggingOutput
	{
		get
		{
			return base.EnableDebuggingOutput;
		}
		set
		{
			SetBooleanProperty("EnableDebuggingOutput", value);
		}
	}

	/// <summary>Gets or sets a value that indicates whether or not areas can override page cache profile settings.</summary>
	public new bool AllowPublishingWebPageOverrides
	{
		get
		{
			return base.AllowPublishingWebPageOverrides;
		}
		set
		{
			SetBooleanProperty("AllowAreaPageOverrides", value);
		}
	}

	/// <summary>Gets or sets a value that indicates whether or not page layouts can override page cache profile settings.</summary>
	public new bool AllowLayoutPageOverrides
	{
		get
		{
			return base.AllowLayoutPageOverrides;
		}
		set
		{
			SetBooleanProperty("AllowLayoutPageOverrides", value);
		}
	}

	/// <summary>Gets or sets a value that indicates the maximum amount of memory that can be allocated to the object cache (in megabytes).</summary>
	public new int ObjectCacheSize
	{
		get
		{
			return base.ObjectCacheSize;
		}
		set
		{
			if (value < 1)
			{
				value = 1;
			}
			SetIntProperty("MaxObjectCacheSize", value);
		}
	}

	internal new int FarmCacheFlushCount
	{
		get
		{
			return base.FarmCacheFlushCount;
		}
		private set
		{
			SetIntProperty("ObjectCacheFlushCount", value);
		}
	}

	internal new int FarmBlobCacheFlushCount
	{
		get
		{
			return base.FarmBlobCacheFlushCount;
		}
		private set
		{
			SetIntProperty("blobcacheflushcount", value);
		}
	}

	internal new bool IsImportInProgress
	{
		get
		{
			return base.IsImportInProgress;
		}
		private set
		{
			SetBooleanProperty("IsImportInProgress", value);
		}
	}

	internal new long LastImportStatusUpdateTicks
	{
		get
		{
			return base.LastImportStatusUpdateTicks;
		}
		private set
		{
			SetLongProperty("LastImportStatusUpdateTicks", value);
		}
	}

	/// <summary>Creates a SiteCacheSettingsWriter object for the specified site.</summary>
	/// <param name="site">The site whose cache settings will be updated.</param>
	public SiteCacheSettingsWriter(SPSite site)
		: base(site)
	{
		CommonUtilities.ConfirmNotNull(site, "site");
		CommonUtilities.ConfirmNotNull(site.RootWeb, "site.RootWeb");
		currentSite = site;
		properties = site.RootWeb.AllProperties;
	}

	/// <summary>Saves the changes to the root web.</summary>
	public void Update()
	{
		currentSite.RootWeb.Update();
		if (updateWebApp)
		{
			currentSite.WebApplication.Update();
		}
		try
		{
			if (currentSite.RootWeb.AllProperties["__CacheProfileListId"] is string g)
			{
				SPList list = currentSite.RootWeb.Lists[new Guid(g)];
				ContentIterator.GetAnyListItemInList(list)?.Update();
			}
		}
		catch (SPException ex)
		{
			if (ex.ErrorCode != -2130575322)
			{
				throw;
			}
		}
		catch (ArgumentException)
		{
		}
	}

	/// <summary>Set the anonymous cache profile id for the page output cache.</summary>
	/// <param name="site"></param>
	/// <param name="value"></param>
	public void SetAnonymousPageCacheProfileId(SPSite site, int value)
	{
		string text = null;
		if (value == -1)
		{
			text = "";
		}
		else
		{
			ICacheProfile cacheProfile = CacheProfileFactory.GetCacheProfile(site, value);
			if (cacheProfile != null)
			{
				text = cacheProfile.Url;
			}
		}
		if (text != null)
		{
			SetStringProperty("AnonymousPageCacheProfileUrl", text);
			return;
		}
		throw new ArgumentException(Resources.GetFormattedString("ErrorInvalidCacheProfileId", value));
	}

	/// <summary>Sets the anonymous cache profile id for the page output cache.</summary>
	/// <param name="site">The site from which to gather the profile information.</param>
	/// <param name="value">An integer representing the ID of the cache profile. This is the ID of the list item in the Cache Profiles list.</param>
	public void SetAuthenticatedPageCacheProfileId(SPSite site, int value)
	{
		string text = null;
		if (value == -1)
		{
			text = "";
		}
		else
		{
			ICacheProfile cacheProfile = CacheProfileFactory.GetCacheProfile(site, value);
			if (cacheProfile != null)
			{
				text = cacheProfile.Url;
			}
		}
		if (text != null)
		{
			SetStringProperty("AuthenticatedPageCacheProfileUrl", text);
			return;
		}
		throw new ArgumentException(Resources.GetFormattedString("ErrorInvalidCacheProfileId", value));
	}

	/// <summary>Causes all servers in the server farm to flush the object cache for this site.</summary>
	public void SetFarmCacheFlushFlag()
	{
		int intProperty = GetIntProperty("ObjectCacheFlushCount", 0);
		SetIntProperty("ObjectCacheFlushCount", checked(intProperty + 1));
	}

	/// <summary>Causes all servers in the server farm to flush the binary large object (BLOB) cache for this site.</summary>
	public void SetFarmBlobCacheFlushFlag()
	{
		string s = "0";
		if (currentSite.WebApplication.Properties.ContainsKey("blobcacheflushcount"))
		{
			s = currentSite.WebApplication.Properties["blobcacheflushcount"] as string;
		}
		int num = int.Parse(s, CultureInfo.InvariantCulture);
		num = checked(num + 1);
		currentSite.WebApplication.Properties["blobcacheflushcount"] = num.ToString(CultureInfo.InvariantCulture);
		updateWebApp = true;
	}

	/// <summary>Sets the value for the IsImportInProgress setting.</summary>
	/// <param name="value">New value for the IsImportInProgress property.</param>
	public void SetIsImportInProgress(bool value)
	{
		SetBooleanProperty("IsImportInProgress", value);
	}

	/// <summary>Sets the LastImportStatusUpdateTicks value for an ImportInProgress operation.</summary>
	/// <param name="value">New value that should be used for the ImportInProgress cache thrashing-prevention logic.</param>
	public void SetLastImportStatusUpdateTicks(long value)
	{
		SetLongProperty("LastImportStatusUpdateTicks", value);
	}

	private int GetIntProperty(string propName, int defaultValue)
	{
		return CommonUtilities.GetIntProperty(properties, propName, defaultValue);
	}

	private void SetIntProperty(string propName, int currentValue)
	{
		CommonUtilities.SetIntProperty(properties, propName, currentValue);
	}

	private void SetStringProperty(string propName, string currentValue)
	{
		CommonUtilities.SetStringProperty(properties, propName, currentValue);
	}

	private void SetLongProperty(string propName, long currentValue)
	{
		CommonUtilities.SetLongProperty(properties, propName, currentValue);
	}

	private void SetBooleanProperty(string propName, bool currentValue)
	{
		CommonUtilities.SetBooleanProperty(properties, propName, currentValue);
	}

	/// <summary>Updates the siteCacheSetting to indicate that an import operation is or is not currently in progress. </summary>
	/// <param name="importSiteUrl">Import Site URL.</param>
	/// <param name="isImportInProgress">Whether an import is in progress.</param>
	public static void UpdateCacheSettingsDuringImport(string importSiteUrl, bool isImportInProgress)
	{
		using SPSite site = new SPSite(importSiteUrl);
		SiteCacheSettingsWriter siteCacheSettingsWriter = new SiteCacheSettingsWriter(site);
		siteCacheSettingsWriter.SetIsImportInProgress(isImportInProgress);
		long num = (isImportInProgress ? DateTime.UtcNow.Ticks : 0);
		siteCacheSettingsWriter.SetLastImportStatusUpdateTicks(num);
		siteCacheSettingsWriter.Update();
	}

	/// <summary>Save the caching related properties to be restored prior to doing the import operation.</summary>
	/// <param name="importSiteUrl">A string that specifies the import site URL.</param>
	public static SavedCacheSettings SaveCacheSettingsBeforeImport(string importSiteUrl)
	{
		using SPSite site = new SPSite(importSiteUrl);
		ULS.SendTraceTag(959931705u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "Saving CachingSettings for SiteUrl '{0}'", importSiteUrl);
		SiteCacheSettingsWriter siteCacheSettingsWriter = new SiteCacheSettingsWriter(site);
		SavedCacheSettings result = new SavedCacheSettings
		{
			enableDebuggingOutput = siteCacheSettingsWriter.EnableDebuggingOutput,
			objectCacheSize = siteCacheSettingsWriter.ObjectCacheSize,
			createCachePerRequest = siteCacheSettingsWriter.CreateCachePerRequest,
			farmBlobCacheFlushCount = siteCacheSettingsWriter.FarmBlobCacheFlushCount,
			farmCacheFlushCount = siteCacheSettingsWriter.FarmCacheFlushCount,
			isImportInProgress = siteCacheSettingsWriter.IsImportInProgress,
			lastImportStatusUpdateTicks = siteCacheSettingsWriter.LastImportStatusUpdateTicks,
			cbqFlushOnSiteChange = siteCacheSettingsWriter.CbqFlushOnSiteChange,
			cbqFlushOnTimeChange = siteCacheSettingsWriter.CbqFlushOnTimeChange,
			cbqTimeToLive = siteCacheSettingsWriter.CbqTimeToLive,
			cbqMultiplier = siteCacheSettingsWriter.CbqMultiplier
		};
		ULS.SendTraceTag(959931745u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "Saved CachingSettings for SiteUrl '{0}'", importSiteUrl);
		return result;
	}

	/// <summary>Restores the previously saved caching related properties prior to doing the import operation.</summary>
	/// <param name="importSiteUrl">A string that specifies the import site URL.</param>
	/// <param name="savedCacheSettings">An object that represents previously saved cache settings.</param>
	public static void RestoreCacheSettingsOnImport(string importSiteUrl, SavedCacheSettings savedCacheSettings)
	{
		using SPSite site = new SPSite(importSiteUrl);
		ULS.SendTraceTag(959931746u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "Restoring CachingSettings for SiteUrl '{0}'", importSiteUrl);
		SiteCacheSettingsWriter siteCacheSettingsWriter = new SiteCacheSettingsWriter(site);
		siteCacheSettingsWriter.EnableDebuggingOutput = savedCacheSettings.enableDebuggingOutput;
		siteCacheSettingsWriter.ObjectCacheSize = savedCacheSettings.objectCacheSize;
		siteCacheSettingsWriter.CreateCachePerRequest = savedCacheSettings.createCachePerRequest;
		siteCacheSettingsWriter.FarmBlobCacheFlushCount = savedCacheSettings.farmBlobCacheFlushCount;
		siteCacheSettingsWriter.FarmCacheFlushCount = savedCacheSettings.farmCacheFlushCount;
		siteCacheSettingsWriter.IsImportInProgress = savedCacheSettings.isImportInProgress;
		siteCacheSettingsWriter.LastImportStatusUpdateTicks = savedCacheSettings.lastImportStatusUpdateTicks;
		siteCacheSettingsWriter.CbqFlushOnSiteChange = savedCacheSettings.cbqFlushOnSiteChange;
		siteCacheSettingsWriter.CbqFlushOnTimeChange = savedCacheSettings.cbqFlushOnTimeChange;
		siteCacheSettingsWriter.CbqTimeToLive = savedCacheSettings.cbqTimeToLive;
		siteCacheSettingsWriter.CbqMultiplier = savedCacheSettings.cbqMultiplier;
		siteCacheSettingsWriter.Update();
		ULS.SendTraceTag(959931747u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "Restored CachingSettings for SiteUrl '{0}'", importSiteUrl);
	}
}
