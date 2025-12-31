using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing.Navigation;

namespace Microsoft.SharePoint.Publishing.Administration;

internal static class ContentDeploymentSourceStatus
{
	internal static ContentDeploymentSourceError[] CheckSourceStatus(SPSite site, int maxErrors)
	{
		List<ContentDeploymentSourceError> list = new List<ContentDeploymentSourceError>();
		if (maxErrors == 0)
		{
			return null;
		}
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (site.CompatibilityLevel < 15)
		{
			return null;
		}
		try
		{
			FeatureManifest instance = FeatureManifest.GetInstance();
			bool flag = false;
			foreach (SPFeature item in (IEnumerable<SPFeature>)site.Features)
			{
				if (item.DefinitionId == FeatureIds.ContentDeploymentSource)
				{
					flag = true;
				}
				if (instance.ContainsFeature(item.DefinitionId, webScope: false))
				{
					list.Add(new ContentDeploymentSourceError(site, null, ContentDeploymentSourceErrorType.Feature, item.DefinitionId, item.Definition.DisplayName, item.Definition.Hidden));
					if (list.Count >= maxErrors)
					{
						return list.ToArray();
					}
				}
			}
			if (!flag)
			{
				return new ContentDeploymentSourceError[1]
				{
					new ContentDeploymentSourceError(site, null, ContentDeploymentSourceErrorType.NoContentDeploymentSource)
				};
			}
			foreach (SPWeb allWeb in site.AllWebs)
			{
				try
				{
					foreach (SPFeature item2 in (IEnumerable<SPFeature>)allWeb.Features)
					{
						if (instance.ContainsFeature(item2.DefinitionId, webScope: true))
						{
							list.Add(new ContentDeploymentSourceError(site, allWeb, ContentDeploymentSourceErrorType.Feature, item2.DefinitionId, item2.Definition.DisplayName, item2.Definition.Hidden));
							if (list.Count >= maxErrors)
							{
								return list.ToArray();
							}
						}
					}
					if (TaxonomyNavigation.AreFriendlyUrlsEnabledForWeb(allWeb))
					{
						list.Add(new ContentDeploymentSourceError(site, allWeb, ContentDeploymentSourceErrorType.MetadataNavigation));
						if (list.Count >= maxErrors)
						{
							return list.ToArray();
						}
					}
					IEnumerable<SPAppInstance> appInstances = SPAppCatalog.GetAppInstances(allWeb);
					foreach (SPAppInstance item3 in appInstances)
					{
						list.Add(new ContentDeploymentSourceError(site, allWeb, ContentDeploymentSourceErrorType.App, item3.Id, item3.Title, isFeatureHidden: false));
						if (list.Count >= maxErrors)
						{
							return list.ToArray();
						}
					}
				}
				finally
				{
					allWeb.Dispose();
				}
			}
			return list.ToArray();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1900895u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "ContentDeploymentSourceStatus.CheckSourceStatus failed with exception {0}", ex.ToString());
			return new ContentDeploymentSourceError[1]
			{
				new ContentDeploymentSourceError(site, null, ContentDeploymentSourceErrorType.UnknownError)
			};
		}
	}
}
