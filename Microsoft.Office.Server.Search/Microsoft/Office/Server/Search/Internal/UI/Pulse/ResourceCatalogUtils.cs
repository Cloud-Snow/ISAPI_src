using System;
using System.Web;
using Microsoft.O365.ResourceCatalog;
using Microsoft.O365.ResourceDiscovery;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI.Pulse;

internal class ResourceCatalogUtils
{
	internal static ResourceCatalogPackage GetResourceCatalogPackage(HttpRequest request)
	{
		using (new SPMonitoredScope("Fetching Resource Catalog resources", TraceSeverity.Medium))
		{
			ResourceCatalogPackage resourceCatalogPackage = null;
			SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveMeAspx-GetResourceCatalogPackage", TaggingUtilities.ReserveTag(8394258u), TaggingUtilities.ReserveTag(8394259u), TaggingUtilities.ReserveTag(8394260u));
			try
			{
				try
				{
					resourceCatalogPackage = ResourceCatalog.GetPackage(GetResourceCatalogConfiguration(request), delegate(Exception e)
					{
						ULS.SendTraceTag(8394261u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Fell back to embedded resources: " + e.ToString());
						monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8394262u), "Fell back to embedded resources: " + e.ToString());
					}, delegate(Exception e)
					{
						ULS.SendTraceTag(8394263u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Lazy initialization failed" + e.ToString());
						monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8394264u), "Lazy initialization failed" + e.ToString());
					});
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(8394265u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, ex.ToString());
					monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8394266u), ex);
					throw;
				}
				if (resourceCatalogPackage == null)
				{
					ULS.SendTraceTag(8394267u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "ResourceCatalogPackage is null");
					monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8394268u), "ResourceCatalogPackage is null");
				}
				monitor.Success();
			}
			finally
			{
				if (monitor != null)
				{
					((IDisposable)monitor).Dispose();
				}
			}
			return resourceCatalogPackage;
		}
	}

	private static IResourceCatalogConfiguration GetResourceCatalogConfiguration(HttpRequest request)
	{
		if (SPRequestParameterUtility.HasParameter(request, "rc_cb"))
		{
			string text = SPRequestParameterUtility.GetValue<string>(request, "rc_cb");
			if (text.Length == 3)
			{
				text = "16.00.0" + text + ".latest";
			}
			return new ResourceCatalogConfiguration(ResourceCatalogWorkload.Pulse, text, ResourceCatalogCdnType.WorldWide);
		}
		if (SPRequestParameterUtility.HasParameter(request, "rc_adc") && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.PulseWebResourceCatalogAllowAzure))
		{
			string customResourcesXmlPath = "https://spowexdevrc.azurewebsites.net/rc//PulseResourceCatalog._" + SPRequestParameterUtility.GetValue<string>(request, "rc_adc") + ".xml";
			return new ResourceCatalogConfiguration(customResourcesXmlPath, "https://spowexdevrc.azurewebsites.net/rc/");
		}
		if (SPRequestParameterUtility.HasParameter(request, "rc_lb"))
		{
			return new ResourceCatalogConfiguration(ResourceCatalogWorkload.Pulse, "16.00.latest", ResourceCatalogCdnType.WorldWide);
		}
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.PulseWebForceFallback) || SPRequestParameterUtility.HasParameter(request, "rc_er"))
		{
			return new ResourceCatalogConfiguration(ResourceCatalogWorkload.Pulse, typeof(PulsePackage));
		}
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.PulseWebResourceCatalogUseLatest))
		{
			return new ResourceCatalogConfiguration(ResourceCatalogWorkload.Pulse, "16.00.latest", ResourceCatalogCdnType.WorldWide);
		}
		try
		{
			SPFarm farm = SPContext.Current.Site.WebApplication.Farm;
			if (farm.Properties.Contains("DelveWebVersion"))
			{
				string text2 = farm.Properties["DelveWebVersion"].ToString();
				if (text2.Length == 3)
				{
					text2 = "16.00.0" + text2 + ".latest";
				}
				return new ResourceCatalogConfiguration(ResourceCatalogWorkload.Pulse, text2, ResourceCatalogCdnType.WorldWide, typeof(PulsePackage));
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8394269u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to get delve version from farm:" + ex);
		}
		return new ResourceCatalogConfiguration(ResourceCatalogWorkload.Pulse, typeof(PulsePackage));
	}
}
