using System;
using System.DirectoryServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Internal.Administration;

[DirectoryServicesPermission(SecurityAction.LinkDemand, Unrestricted = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class ContentMigration
{
	internal const string MigratedSitePropertyKey = "__CMS2002MigratedSite";

	internal const string FileExtension = ".aspx";

	internal const string SourceChannelPrefix = "/Channels";

	private ContentMigration()
	{
	}

	internal static void DisableUrlRedirection(string destinationSiteUrl)
	{
		CommonUtilities.ConfirmNotNullOrEmptyString(destinationSiteUrl, "destinationSiteUrl");
		ULS.SendTraceTag(909260140u, ULSCat.msoulscat_CMS_Migration, ULSTraceLevel.Verbose, "UrlRedirection: start");
		CleanUpUrlRedirectionList(destinationSiteUrl);
		RemoveModuleFromWebConfig(destinationSiteUrl);
		ULS.SendTraceTag(909260141u, ULSCat.msoulscat_CMS_Migration, ULSTraceLevel.Verbose, "UrlRedirection: end");
	}

	private static void CleanUpUrlRedirectionList(string destinationSiteUrl)
	{
		ULS.SendTraceTag(909260144u, ULSCat.msoulscat_CMS_Migration, ULSTraceLevel.Verbose, "CleanUpUrlRedirectionList: start");
		using (SPSite sPSite = new SPSite(destinationSiteUrl))
		{
			SPWeb rootWeb = sPSite.RootWeb;
			SPList sPList = null;
			try
			{
				sPList = rootWeb.Lists[MigrationUrlRedirection.UrlRedirectListName];
			}
			catch (ArgumentException)
			{
				sPList = null;
			}
			sPList?.Delete();
		}
		ULS.SendTraceTag(909260145u, ULSCat.msoulscat_CMS_Migration, ULSTraceLevel.Verbose, "CleanUpUrlRedirectionList: end");
	}

	private static void RemoveModuleFromWebConfig(string destinationSiteUrl)
	{
		SPWebApplication sPWebApplication = SPWebApplication.Lookup(new Uri(destinationSiteUrl));
		if (!(sPWebApplication != null))
		{
			return;
		}
		SPWebConfigModification sPWebConfigModification = null;
		foreach (SPWebConfigModification webConfigModification in sPWebApplication.WebConfigModifications)
		{
			if (webConfigModification.Name.Equals("add[@name='MigrationHttpModule']", StringComparison.OrdinalIgnoreCase))
			{
				sPWebConfigModification = webConfigModification;
				break;
			}
		}
		if (sPWebConfigModification != null)
		{
			sPWebApplication.WebConfigModifications.Remove(sPWebConfigModification);
		}
		SPWebService value = SPFarm.Local.Services.GetValue<SPWebService>();
		value.ApplyWebConfigModifications();
	}
}
