using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server;

internal sealed class FeaturePushdownManager
{
	internal static void ActivateWebApplicationScopedFeature(SPWebApplication webApplication, Guid featureId)
	{
		if (null == webApplication)
		{
			throw new ArgumentNullException("webApplication");
		}
		if (Guid.Empty.Equals(featureId))
		{
			throw new ArgumentNullException("featureId");
		}
		SPFeatureCollection features = webApplication.Features;
		if (features[featureId] == null)
		{
			ULS.SendTraceTag(913336680u, ULSCat.msoulscat_featurepushdownmanager_cs, ULSTraceLevel.Verbose, "Activating feature {{{0}}} on the web application {{{1}}}", featureId.ToString(), webApplication.Name);
			features.Add(featureId, force: true);
		}
		else
		{
			ULS.SendTraceTag(913336681u, ULSCat.msoulscat_featurepushdownmanager_cs, ULSTraceLevel.Verbose, "The feature {{{0}}} is already activated on the web application {{{1}}}", featureId.ToString(), webApplication.Name);
		}
	}

	internal static bool ActivateWebApplicationScopedFeature(SPWebApplication webApplication, Guid[] featureIds, bool eatException)
	{
		bool result = true;
		foreach (Guid guid in featureIds)
		{
			try
			{
				ActivateWebApplicationScopedFeature(webApplication, guid);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(913336682u, ULSCat.msoulscat_featurepushdownmanager_cs, ULSTraceLevel.High, "Unable to activate feature {{{0}}} on web application {{{1}}}. Exception thrown: {{{2}}}", guid, webApplication.Name, ex.ToString());
				if (eatException)
				{
					result = false;
					continue;
				}
				throw;
			}
		}
		return result;
	}

	internal static void ActivateSiteScopedFeature(SPSite site, Guid featureId)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (Guid.Empty.Equals(featureId))
		{
			throw new ArgumentNullException("featureId");
		}
		SPFeatureCollection features = site.Features;
		if (features[featureId] == null)
		{
			ULS.SendTraceTag(913336683u, ULSCat.msoulscat_featurepushdownmanager_cs, ULSTraceLevel.Verbose, "Activating feature {{{0}}} on the site {{{1}}}", featureId.ToString(), site.Url);
			features.Add(featureId, force: true);
		}
		else
		{
			ULS.SendTraceTag(913336684u, ULSCat.msoulscat_featurepushdownmanager_cs, ULSTraceLevel.Verbose, "The feature {{{0}}} is already activated on the site {{{1}}}", featureId.ToString(), site.Url);
		}
	}

	internal static bool ActivateSiteScopedFeature(SPSite site, Guid[] featureIds, bool eatException)
	{
		bool result = true;
		foreach (Guid guid in featureIds)
		{
			try
			{
				ActivateSiteScopedFeature(site, guid);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(913336685u, ULSCat.msoulscat_featurepushdownmanager_cs, ULSTraceLevel.High, "Unable to activate feature {{{0}}} on site {{{1}}}. Exception thrown: {{{2}}}", guid, site.Url, ex.ToString());
				if (eatException)
				{
					result = false;
					continue;
				}
				throw;
			}
		}
		return result;
	}

	internal static bool FeatureStaplingAllowed(SPSite site, SPWeb rootWeb)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (rootWeb == null)
		{
			throw new ArgumentNullException("rootWeb");
		}
		try
		{
			ULS.SendTraceTag(946418034u, ULSCat.msoulscat_OSRV_SetupUpgrade, ULSTraceLevel.Verbose, "Checking if feature stapling is allowed on site {{{0}}}", rootWeb.Url);
			SPWebTemplateCollection sPWebTemplateCollection = null;
			try
			{
				sPWebTemplateCollection = site.GetWebTemplates(rootWeb.Language);
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(845376357u, ULSCat.msoulscat_OSRV_SetupUpgrade, ULSTraceLevel.High, "Unable to retrieve web templates for site {{{0}}} and LCID {{{1}}}. Exception thrown was: {2}", rootWeb.Url, rootWeb.Language, ex.ToString());
			}
			if (sPWebTemplateCollection != null)
			{
				SPWebTemplate sPWebTemplate = null;
				try
				{
					sPWebTemplate = sPWebTemplateCollection[rootWeb.WebTemplate];
				}
				catch (ArgumentException)
				{
				}
				if (sPWebTemplate != null)
				{
					if (sPWebTemplate.AllowGlobalFeatureAssociations)
					{
						return true;
					}
					ULS.SendTraceTag(930050673u, ULSCat.msoulscat_OSRV_SetupUpgrade, ULSTraceLevel.Medium, "Feature stapling is not allowed on site {0}", rootWeb.Url);
					return false;
				}
			}
			SPWebTemplateCollection sPWebTemplateCollection2 = null;
			try
			{
				sPWebTemplateCollection2 = site.GetCustomWebTemplates(rootWeb.Language);
			}
			catch (SPException ex3)
			{
				ULS.SendTraceTag(845376358u, ULSCat.msoulscat_OSRV_SetupUpgrade, ULSTraceLevel.High, "Unable to retrieve custom web templates for site {{{0}}} and LCID {{{1}}}. Exception thrown was: {2}", rootWeb.Url, rootWeb.Language, ex3.ToString());
			}
			if (sPWebTemplateCollection2 != null)
			{
				SPWebTemplate sPWebTemplate2 = null;
				try
				{
					sPWebTemplate2 = sPWebTemplateCollection2[rootWeb.WebTemplate];
				}
				catch (ArgumentException)
				{
				}
				if (sPWebTemplate2 != null)
				{
					if (sPWebTemplate2.AllowGlobalFeatureAssociations)
					{
						return true;
					}
					ULS.SendTraceTag(930050674u, ULSCat.msoulscat_OSRV_SetupUpgrade, ULSTraceLevel.Medium, "Feature stapling is not allowed on site {0}", rootWeb.Url);
					return false;
				}
			}
			ULS.SendTraceTag(930050675u, ULSCat.msoulscat_OSRV_SetupUpgrade, ULSTraceLevel.High, "Unable to locate web template {0} for site {1}", rootWeb.WebTemplate, rootWeb.Url);
			ULSEvent.eventOsrvFeaturePushdownMissingSiteTemplate.Send(rootWeb.Url, rootWeb.WebTemplate);
		}
		catch (Exception ex5)
		{
			ULS.SendTraceTag(845376359u, ULSCat.msoulscat_OSRV_SetupUpgrade, ULSTraceLevel.High, "Unable to determine if feature stapling is allowed on site {{{0}}} - so skipping it. Exception thrown was: {1}", rootWeb.Url, ex5.ToString());
		}
		return false;
	}

	internal static void ActivateWebScopedFeature(SPWeb web, Guid featureId)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (Guid.Empty.Equals(featureId))
		{
			throw new ArgumentNullException("featureId");
		}
		SPFeatureCollection features = web.Features;
		if (features[featureId] == null)
		{
			ULS.SendTraceTag(913336686u, ULSCat.msoulscat_featurepushdownmanager_cs, ULSTraceLevel.Verbose, "Activating feature {{{0}}} on the web {{{1}}}", featureId.ToString(), web.Url);
			features.Add(featureId, force: true);
		}
		else
		{
			ULS.SendTraceTag(913336687u, ULSCat.msoulscat_featurepushdownmanager_cs, ULSTraceLevel.Verbose, "The feature {{{0}}} is already activated on the web {{{1}}}", featureId.ToString(), web.Url);
		}
	}

	internal static bool ActivateWebScopedFeature(SPWeb web, Guid[] featureIds, bool eatException)
	{
		bool result = true;
		foreach (Guid guid in featureIds)
		{
			try
			{
				ActivateWebScopedFeature(web, guid);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(913336688u, ULSCat.msoulscat_featurepushdownmanager_cs, ULSTraceLevel.High, "Unable to activate feature {{{0}}} on web {{{1}}}. Exception thrown: {{{2}}}", guid, web.Url, ex.ToString());
				if (eatException)
				{
					result = false;
					continue;
				}
				throw;
			}
		}
		return result;
	}
}
