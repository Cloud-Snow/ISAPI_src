using System;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal class SPCrossFarmUtility
{
	public static TimeSpan DefaultRefreshTimeout = new TimeSpan(0, 15, 0);

	public static Microsoft.Office.Server.UserProfiles.FeatureCompatibilityStatus TryGetCompatibilityLevelAndFeatureActivationStatus(Uri webUrl, SPFeatureScope scope, Guid featureId, TimeSpan refreshTimeout)
	{
		string name = string.Format(CultureInfo.InvariantCulture, "TryGetCompatibilityLevelAndFeatureActivationStatus({0},{1},{2})", new object[3] { webUrl, scope, featureId });
		using (new SPMonitoredScope(name))
		{
			if (scope != SPFeatureScope.Site && scope != SPFeatureScope.Web)
			{
				throw new ArgumentOutOfRangeException("scope");
			}
			Microsoft.Office.Server.UserProfiles.FeatureCompatibilityStatus featureCompatibilityStatus;
			try
			{
				using Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContext sPS2SAppExecutionContext = new Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContext(webUrl);
				sPS2SAppExecutionContext.IsAppOnly = true;
				if (sPS2SAppExecutionContext.IsLocal)
				{
					SPFeature sPFeature = ((scope != SPFeatureScope.Site) ? sPS2SAppExecutionContext.Web.Features[featureId] : sPS2SAppExecutionContext.Site.Features[featureId]);
					featureCompatibilityStatus = Microsoft.Office.Server.UserProfiles.FeatureCompatibilityStatus.CreateForResultWithTTL(sPFeature != null, sPS2SAppExecutionContext.Site.CompatibilityLevel, refreshTimeout);
				}
				else
				{
					using (Microsoft.Office.Server.UserProfiles.SPS2SAppContext.Current.AllowRecursionScope())
					{
						using ClientContext clientContext = sPS2SAppExecutionContext.ClientContext;
						Feature feature = ((scope != SPFeatureScope.Site) ? clientContext.Web.Features.GetById(featureId) : clientContext.Site.Features.GetById(featureId));
						clientContext.Load(feature);
						Site site = clientContext.Site;
						clientContext.Load(site, (Site s) => s.CompatibilityLevel);
						clientContext.ExecuteQuery();
						featureCompatibilityStatus = Microsoft.Office.Server.UserProfiles.FeatureCompatibilityStatus.CreateForResultWithTTL(!feature.ServerObjectIsNull.Value, site.CompatibilityLevel, refreshTimeout);
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2396932u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "SPCrossFarmUtility.TryGetCompatibilityLevelAndFeatureActivationStatus({0}). Unable to open site. Exception: {1}", webUrl, ex);
				featureCompatibilityStatus = Microsoft.Office.Server.UserProfiles.FeatureCompatibilityStatus.GetDefaultWithTTL(refreshTimeout);
			}
			ULS.SendTraceTag(2396933u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SPCrossFarmUtility.TryGetCompatibilityLevelAndFeatureActivationStatus({0}). CompatibilityLevel: {1}, FeatureEnabled({2}): {3}", webUrl, featureCompatibilityStatus.CompatibilityLevel, featureId, featureCompatibilityStatus.FeatureActivationStatus);
			return featureCompatibilityStatus;
		}
	}
}
