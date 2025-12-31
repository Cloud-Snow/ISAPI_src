using System;
using System.Data.SqlClient;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing.Internal;

namespace Microsoft.SharePoint.Publishing.Administration;

internal class SPSitemapJobDefinition : SPAllSitesJobDefinition
{
	protected const string SearchQuerySleepTimeKey = "SearchQuerySleepTime";

	protected const int defaultQuerySleepTime = 5;

	public const string JobName = "SPSitemapJobDefinition";

	private static int searchQuerySleepTime = 5;

	public static int SearchQuerySleepTime => searchQuerySleepTime;

	public override string DisplayName => Resources.GetString("SitemapTimerJobTitle");

	public override string Description => Resources.GetString("SitemapJobDescription");

	public SPSitemapJobDefinition()
	{
		LoadQuerySleepTime();
	}

	public SPSitemapJobDefinition(SPWebApplication webApp)
		: base("SPSitemapJobDefinition", webApp)
	{
		base.Title = "SPSitemapJobDefinition";
		LoadQuerySleepTime();
	}

	private void LoadQuerySleepTime()
	{
		try
		{
			if (base.Properties.Contains("SearchQuerySleepTime"))
			{
				searchQuerySleepTime = int.Parse(base.Properties["SearchQuerySleepTime"].ToString(), CultureInfo.InvariantCulture);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceWithCallStackTag(1594837u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "SitemapJobDefinition.LoadQuerySleepTime(): Exception occured while loading SearchQuerySleep time: '{0}'", ex.Message);
		}
	}

	public override void Update()
	{
		ULS.SendTraceWithCallStackTag(1594838u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "SitemapJobDefinition.Update(): Begin. JobDefName: '{0}'.", base.Name);
		base.Update();
		ULS.SendTraceTag(1594839u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "SitemapJobDefinition.Update(): End. JobDefName: '{0}'.", base.Name);
	}

	public override void ProcessSite(SPSite site, SPJobState jobState)
	{
		ULS.SendTraceTag(2433425u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Processing site for sitemap generation: '{0}'", site.Url);
		try
		{
			if (site.Features[FeatureIds.XmlSitemap] != null)
			{
				ULS.SendTraceTag(2433426u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Start generating sitemap for site: '{0}'", site.Url);
				using (SeoSettings seoSettings = SeoSettingsFactory.CreateSeoSettings(site))
				{
					GenerateSitemap(site, seoSettings);
				}
				ULS.SendTraceTag(2433427u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Completed generating sitemap for site: '{0}'", site.Url);
			}
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(5793554u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "SQL Failure while generating sitemap for site: '{0}'. Exception: '{1}'", site.Url, ex.ToString());
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(2433428u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Failed generating sitemap for site: '{0}'. Exception: '{1}'", site.Url, ex2.ToString());
		}
	}

	internal static bool GenerateSitemap(SPSite site, SeoSettings seoSettings)
	{
		bool flag = false;
		try
		{
			if (site.RootWeb.AllowAnonymousAccess)
			{
				Sitemap sitemap = new Sitemap(site, seoSettings);
				flag = sitemap.GenerateSitemap();
				RobotsTxtWriter robotsTxtWriter = new RobotsTxtWriter(site);
				robotsTxtWriter.SitemapGenerated = flag;
				robotsTxtWriter.WriteRobotsTxt();
			}
			else
			{
				ULS.SendTraceTag(4531866u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "SitemapJobDefinition.GenerateSitemap(): Skipping site:'{0}' , anonymous access not enabled on rootweb.", site.Url);
			}
			return flag;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1594847u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "SitemapJobDefinition.GenerateSitemap(): Failed generating sitemap for site:{0} , due to: {1}", site.Url, ex);
			return flag;
		}
	}
}
