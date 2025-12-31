using System;
using System.Configuration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.ApplicationRuntime;

internal class SafeModeSettings
{
	private static bool s_safeModeSettingsInitialized;

	private static Exception s_configException;

	private static SafeModeDefaults s_safeModeDefaults;

	private static PageParserPathDirectoryNode s_pageParserPathDirectoryRootNode;

	internal static SafeModeDefaults SafeModeDefaults
	{
		get
		{
			EnsureSafeModeSettingsInitialized();
			return s_safeModeDefaults;
		}
	}

	internal static PageParserSettings GetPageParserSettings(string virtualPath)
	{
		EnsureSafeModeSettingsInitialized();
		PageParserSettings result = null;
		if (s_pageParserPathDirectoryRootNode != null)
		{
			result = s_pageParserPathDirectoryRootNode.GetPageParserSettings(virtualPath);
		}
		return result;
	}

	internal static void ResetSafeModeSettings()
	{
		if (s_safeModeSettingsInitialized)
		{
			using (SPInitializeOnceLock.AcquireWriterLock())
			{
				s_configException = null;
				s_safeModeDefaults = null;
				s_pageParserPathDirectoryRootNode = null;
				s_safeModeSettingsInitialized = false;
			}
		}
	}

	private static void EnsureSafeModeSettingsInitialized()
	{
		if (s_safeModeSettingsInitialized)
		{
			return;
		}
		using (SPInitializeOnceLock.AcquireWriterLock())
		{
			if (!s_safeModeSettingsInitialized)
			{
				try
				{
					SafeModeConfiguration safeModeConfiguration = ConfigurationManager.GetSection("SharePoint/SafeMode") as SafeModeConfiguration;
					if (safeModeConfiguration == null)
					{
						safeModeConfiguration = new SafeModeConfiguration();
					}
					s_safeModeDefaults = new SafeModeDefaults(safeModeConfiguration);
					s_pageParserPathDirectoryRootNode = safeModeConfiguration.PageParserPathDirectoryRootNode;
				}
				catch (Exception ex)
				{
					if (s_configException == null)
					{
						Exception ex2 = ex;
						while (ex2 != null && !(ex2 is WebPartPageUserException))
						{
							ex2 = ex2.InnerException;
						}
						if (ex2 == null)
						{
							ex2 = ex;
						}
						string @string = SPResource.GetString("SafeModeCriticalEventHeader", ex2.Message);
						ULSEvent.eventULS6614.Send(@string);
					}
					s_configException = new WebPartPageUserException(SPResource.GetString("SafeModeFailedInitialize"));
					throw s_configException;
				}
				s_safeModeSettingsInitialized = true;
			}
		}
		if (s_safeModeDefaults != null)
		{
			ULS.SendTraceTag(5845835u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "SafeMode ControlCompatMode is set to {0}", s_safeModeDefaults.ControlCompatMode);
		}
	}
}
