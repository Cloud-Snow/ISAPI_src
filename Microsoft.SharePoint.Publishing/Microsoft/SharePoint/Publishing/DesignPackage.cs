using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Internal.Packaging;
using Microsoft.SharePoint.Publishing.Mobile;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ClientCallableType(ServerTypeId = "D21214D9-63F5-488b-A665-2B7F9ABC1604", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public static class DesignPackage
{
	internal static readonly Guid SolutionIdColumnGuid = new Guid("C863F755-23CE-4423-A4BF-5C873B39CCE1");

	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public static void Install(SPSite site, DesignPackageInfo info, string path)
	{
		CommonUtility.ConfirmNotNull(path, "Path to package missing");
		SPFile file = site.RootWeb.GetFile(path);
		if (!file.Exists)
		{
			string strMessage = Microsoft.SharePoint.Publishing.Internal.Resources.GetString("PackageNotFound");
			ULS.SendTraceTag(2373453u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "A package could not be found at {0}", path);
			throw new SPException(strMessage);
		}
		using Stream data = file.OpenBinaryStream();
		Install(site, info, data);
	}

	internal static void Install(SPSite site, DesignPackageInfo info, Stream data)
	{
		CommonUtility.ConfirmNotNull(site, "Site missing");
		CommonUtility.ConfirmNotNull(info, "Package information missing");
		CommonUtility.ConfirmNotNull(data, "Package stream missing");
		ULS.SendTraceTag(1356241u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Installing Package: {0}", info);
		SPWeb rootWeb = site.RootWeb;
		DesignPackageUtilities.CheckDesignRights(rootWeb);
		if (site.IsSmallBusinessWebsite())
		{
			try
			{
				DesignPackageValidator.ValidateSolution(data);
			}
			catch (InvalidOperationException ex)
			{
				string strMessage = Microsoft.SharePoint.Publishing.Internal.Resources.GetString("PackageValidationFailed");
				ULS.SendExceptionTag(1667590u, ULSCat.msoulscat_CMS_Publishing, ex, string.Format(CultureInfo.InvariantCulture, "A package was rejected. Package Guid: {0}.", new object[1] { info.PackageGuid }));
				throw new SPException(strMessage, ex);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(2142815u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Validating Solution encountered exception: {0}", ex2);
				throw new SPException(Microsoft.SharePoint.Publishing.Internal.Resources.GetString("PackageValidationFailed"), ex2);
			}
		}
		if (!site.IsSmallBusinessWebsite())
		{
			DeleteNonDefaultMobileChannels(rootWeb, info);
			DeleteDesignGalleryListItems(rootWeb, info);
		}
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(site.ID);
			using SPWeb sPWeb = sPSite.RootWeb;
			sPSite.AllowUnsafeUpdates = true;
			sPWeb.AllowUnsafeUpdates = true;
			sPWeb.Lists.EnsureSiteAssetsLibrary();
			if (!site.IsSmallBusinessWebsite())
			{
				EnsureSearchConfigFeatureActivated(sPWeb);
			}
			string packageSolutionFileName = DesignPackageUtilities.GetPackageSolutionFileName(info);
			SPList catalog = sPWeb.GetCatalog(SPListTemplateType.SolutionCatalog);
			SPFile sPFile = catalog.RootFolder.Files.Add(packageSolutionFileName, data, overwrite: true);
			ULS.SendTraceTag(1356242u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Added Package: {0} to solution gallery", info);
			SPUserSolutionCollection solutions = sPSite.Solutions;
			SPUserSolution sPUserSolution = solutions.Add(sPFile.Item.ID);
			ULS.SendTraceTag(1356243u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Activated Solution Package: {0}", info);
			DesignPackageUtilities.ActivateOrDeactivateFeaturesFromSolution(sPSite, info, sPUserSolution.SolutionId);
		});
	}

	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public static void UnInstall(SPSite site, DesignPackageInfo info)
	{
		CommonUtilities.ConfirmNotNull(site, "Site missing");
		CommonUtilities.ConfirmNotNull(info, "Info missing");
		if (info.IsEnterprise(site))
		{
			ULS.SendTraceTag(1406675u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "You cannot uninstall a package on an enterprise site");
			throw new SPException(Microsoft.SharePoint.Publishing.Internal.Resources.GetString("PackageUninstallOnEnterprise"));
		}
		ULS.SendTraceTag(1406674u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Uninstall Package: {0} v{1}.{2} ", info.PackageGuid, info.MajorVersion, info.MinorVersion);
		SPWeb rootWeb = site.RootWeb;
		DesignPackageUtilities.CheckDesignRights(rootWeb);
		DesignPackageInfo currentlyAppliedPackage = DesignPackageUtilities.GetCurrentlyAppliedPackage(site);
		if (currentlyAppliedPackage.Equals(info))
		{
			ULS.SendTraceTag(2373454u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Tried to uninstall applied package: {0} v{1}.{2} ", info.PackageGuid, info.MajorVersion, info.MinorVersion);
			throw new SPException(Microsoft.SharePoint.Publishing.Internal.Resources.GetString("PackageUninstallCurrentPackage"));
		}
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(site.ID);
			using SPWeb sPWeb = sPSite.RootWeb;
			sPSite.AllowUnsafeUpdates = true;
			sPWeb.AllowUnsafeUpdates = true;
			string urlOfFile = ((!sPSite.IsSmallBusinessWebsite()) ? DesignPackageUtilities.GetPackageSolutionFileName(info) : DesignPackageUtilities.GetCreatedPackageFileName(info));
			SPList catalog = sPWeb.GetCatalog(SPListTemplateType.SolutionCatalog);
			try
			{
				SPFile sPFile = catalog.RootFolder.Files[urlOfFile];
				Guid solutionId = new Guid((string)sPFile.Item[SolutionIdColumnGuid]);
				SPUserSolutionCollection solutions = sPSite.Solutions;
				SPUserSolution sPUserSolution = solutions[solutionId];
				if (sPUserSolution != null)
				{
					solutions.Remove(sPUserSolution);
				}
				if (sPFile.Exists)
				{
					catalog.RootFolder.Files.Delete(urlOfFile);
				}
			}
			catch (ArgumentException ex)
			{
				ULS.SendTraceTag(2392482u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "Attempt to remove solution failed: Exception {0}", ex);
			}
			try
			{
				SPFolder masterPageGalleryPackageFolder = DesignPackageUtilities.GetMasterPageGalleryPackageFolder(rootWeb, info);
				if (masterPageGalleryPackageFolder != null && masterPageGalleryPackageFolder.Exists)
				{
					DesignPackageUtilities.DeletePackageFolder(masterPageGalleryPackageFolder);
					ULS.SendTraceTag(1406676u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "deleted package folder from MPG package: {0} v{1}.{2} ", info.PackageGuid, info.MajorVersion, info.MinorVersion);
				}
			}
			catch (ArgumentException)
			{
				ULS.SendTraceTag(1581890u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "package folder in MPG does not exist for package: {0} v{1}.{2} ", info.PackageGuid, info.MajorVersion, info.MinorVersion);
			}
			SPFolder styleLibPackageFolder = DesignPackageUtilities.GetStyleLibPackageFolder(rootWeb, info);
			if (styleLibPackageFolder != null && styleLibPackageFolder.Exists)
			{
				DesignPackageUtilities.DeletePackageFolder(styleLibPackageFolder);
				ULS.SendTraceTag(1406677u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "deleted package folder from Style library. package: {0} v{1}.{2} ", info.PackageGuid, info.MajorVersion, info.MinorVersion);
			}
			SPFolder themeGalleryPackageFolder = DesignPackageUtilities.GetThemeGalleryPackageFolder(rootWeb, info);
			if (themeGalleryPackageFolder != null && themeGalleryPackageFolder.Exists)
			{
				DesignPackageUtilities.DeletePackageFolder(themeGalleryPackageFolder);
				ULS.SendTraceTag(1406678u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "deleted package folder from theme gallery. package: {0} v{1}.{2} ", info.PackageGuid, info.MajorVersion, info.MinorVersion);
			}
			SPFolder internalThemePackageFolder = DesignPackageUtilities.GetInternalThemePackageFolder(rootWeb, info);
			if (internalThemePackageFolder != null && internalThemePackageFolder.Exists)
			{
				DesignPackageUtilities.DeletePackageFolder(internalThemePackageFolder);
				ULS.SendTraceTag(1406679u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "deleted package folder from internal theme folder. package: {0} v{1}.{2} ", info.PackageGuid, info.MajorVersion, info.MinorVersion);
			}
			SPList catalog2 = rootWeb.GetCatalog(SPListTemplateType.DesignCatalog);
			SPListItemCollection items = catalog2.Items;
			IList list = new List<SPListItem>(items.Count);
			foreach (SPListItem item in items)
			{
				string text = item[FieldId.SBWPackageGuid] as string;
				if (!string.IsNullOrEmpty(text) && new Guid(text).Equals(info.PackageGuid))
				{
					string text2 = item[FieldId.SBWPackageVersion] as string;
					if (!string.IsNullOrEmpty(text2) && text2.Equals(DesignPackageUtilities.GetPackageVersionFolderName(info)))
					{
						list.Add(item);
					}
				}
			}
			foreach (SPListItem item2 in list)
			{
				ULS.SendTraceTag(1444058u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Deleting item: {0} from composed looks", item2.Title);
				item2.Delete();
			}
			catalog2.Update();
		});
		ULS.SendTraceTag(1406680u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Uninstalled package: {0} v{1}.{2} ", info.PackageGuid, info.MajorVersion, info.MinorVersion);
	}

	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public static void Apply(SPSite site, DesignPackageInfo info)
	{
		CommonUtility.ConfirmNotNull(site, "Site missing");
		CommonUtility.ConfirmNotNull(info, "Package info missing");
		ULS.SendTraceTag(1356244u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Applying Package: {0}", info);
		SPWeb rootWeb = site.RootWeb;
		DesignPackageUtilities.CheckDesignRights(rootWeb);
		if (info != null && !info.IsEnterprise(site))
		{
			DesignPackageUtilities.SetCurrentlyAppliedPackage(site, info);
			ULS.SendTraceTag(1578524u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Invalidate property bag settings for currently applied package.");
			InvalidatePackagePropertyBagSettings(site);
		}
		else
		{
			MasterPageMappingsFile masterPageMappingsFile = new MasterPageMappingsFile(rootWeb);
			masterPageMappingsFile.Update(forceUpdate: true);
			DefaultChannelMappings defaultChannelMappings = masterPageMappingsFile.DefaultChannelMappings;
			PushDownDefaultChannels(info, site, defaultChannelMappings);
			ReapplyTheme(rootWeb, defaultChannelMappings);
		}
		ULS.SendTraceTag(1356247u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Applied Package: {0}", info);
	}

	private static void InvalidatePackagePropertyBagSettings(SPSite site)
	{
		if (DesignPackageUtilities.GetItemFromPropertyBag(site, "AppliedPageLayoutsAssociatedCt") is Dictionary<string, SPContentTypeId>)
		{
			DesignPackageUtilities.SetItemFromPropertyBag(site, "AppliedPageLayoutsAssociatedCt", null);
		}
		site.RootWeb.Update();
	}

	internal static void ReapplyTheme(SPWeb rootWeb, DefaultChannelMappings defaultChannelMappings)
	{
		string serverRelativeUrl = rootWeb.ServerRelativeUrl;
		ULS.SendTraceTag(1356248u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "Start Reapplying theme on web '{0}'.", serverRelativeUrl);
		if (defaultChannelMappings != null && !string.IsNullOrEmpty(defaultChannelMappings.themedCssFolderUrl))
		{
			string strUrl = CommonUtilities.ConcatUrls(defaultChannelMappings.themedCssFolderUrl, "theme.sptheme");
			SPFile file = rootWeb.GetFile(strUrl);
			if (file != null && file.Exists)
			{
				SPTheme sPTheme = SPTheme.OpenFromXml(file, readPublishedVersion: true);
				sPTheme.ApplyTo(rootWeb, defaultChannelMappings.isThemeShared);
				ULS.SendTraceTag(1356250u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Reapplied design theme on web '{0}'.", serverRelativeUrl);
			}
			else
			{
				ULS.SendTraceTag(1356251u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "Theme file is missing in themed css folder '{0}'. Theme is not applied to web '{1}'.", defaultChannelMappings.themedCssFolderUrl, serverRelativeUrl);
			}
		}
		else if (rootWeb.ThemedCssFolderUrl != null)
		{
			ThmxTheme.RemoveThemeFromWeb(rootWeb, !ThmxTheme.IsThemeShared(rootWeb));
			ULS.SendTraceTag(1980614u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Found no theme to apply as part of package import, removing the current theme from web '{0}'.", serverRelativeUrl);
		}
		else
		{
			ULS.SendTraceTag(1356252u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Found no theme to apply as part of package import on web '{0}'.", serverRelativeUrl);
		}
	}

	internal static void BackupMappingsFile(SPWeb rootWeb, SPList masterPageCatalog)
	{
		string strUrl = CommonUtilities.ConcatUrls(masterPageCatalog.RootFolder.Url, "__DeviceChannelMappings.aspx");
		string strNewUrl = CommonUtilities.ConcatUrls(masterPageCatalog.RootFolder.Url, "__BackupMobileChannelMappings.aspx");
		ULS.SendTraceTag(1356253u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "Start Backing up mappings file.");
		try
		{
			SPFile file = rootWeb.GetFile(strUrl);
			ULS.SendTraceTag(1356254u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "Backing up mappings file.");
			file.CopyTo(strNewUrl, bOverWrite: true);
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(1356255u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Could not back up mappings file: {0}", ex.Message);
		}
		ULS.SendTraceTag(1356256u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Backed up mappings file.");
	}

	internal static void RestoreBackupOfMappingsFile(SPWeb rootWeb, SPList masterPageCatalog)
	{
		string strNewUrl = CommonUtilities.ConcatUrls(masterPageCatalog.RootFolder.Url, "__DeviceChannelMappings.aspx");
		string strUrl = CommonUtilities.ConcatUrls(masterPageCatalog.RootFolder.Url, "__BackupMobileChannelMappings.aspx");
		ULS.SendTraceTag(1356257u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "Retrieving Backup Mapping file.");
		try
		{
			SPFile file = rootWeb.GetFile(strUrl);
			ULS.SendTraceTag(1356258u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "Restoring mappings file.");
			file.CopyTo(strNewUrl, bOverWrite: true);
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(1356259u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Could not restore mappings file: {0}", ex.Message);
		}
		ULS.SendTraceTag(1356288u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Restoring mappings file.");
	}

	internal static void CopyPackageMappingsFile(DesignPackageInfo info, SPWeb rootWeb, SPList masterPageCatalog)
	{
		SPFolder masterPageGalleryPackageFolder = DesignPackageUtilities.GetMasterPageGalleryPackageFolder(rootWeb, info);
		string strNewUrl = CommonUtilities.ConcatUrls(masterPageCatalog.RootFolder.Url, "__DeviceChannelMappings.aspx");
		ULS.SendTraceTag(1356289u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "Retrieving Mapping file for Package: {0}", info);
		try
		{
			SPFile sPFile = masterPageGalleryPackageFolder.Files["__DeviceChannelMappings.aspx"];
			ULS.SendTraceTag(1356290u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "Start Copying mappings file for Package: {0}", info);
			sPFile.CopyTo(strNewUrl, bOverWrite: true);
		}
		catch (ArgumentException)
		{
			ULS.SendTraceTag(1356291u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "Did not find a mappings file for Package: {0}", info);
		}
		ULS.SendTraceTag(1356292u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Copied mappings file for Package: {0}", info);
	}

	internal static DefaultChannelMappings GetDefaultChannelMappings(SPWeb web)
	{
		MasterPageMappingsFile masterPageMappingsFile = new MasterPageMappingsFile(web);
		return masterPageMappingsFile.DefaultChannelMappings;
	}

	internal static void PushDownDefaultChannels(DesignPackageInfo info, SPSite site, DefaultChannelMappings defaultChannelMappings)
	{
		ULS.SendTraceTag(1356293u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "Start pushing down default channels settings for Package: {0}", info);
		if (defaultChannelMappings != null)
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite sPSite = new SPSite(site.ID);
				sPSite.AllowUnsafeUpdates = true;
				sPSite.RootWeb.AllowUnsafeUpdates = true;
				PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(sPSite.RootWeb);
				if (!string.IsNullOrEmpty(defaultChannelMappings.siteMasterUrl))
				{
					publishingWeb.CustomMasterUrl.SetValue(defaultChannelMappings.siteMasterUrl, forceAllSubWebInherit: true);
					ULS.SendTraceTag(1356294u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "Pushed down CustomMasterUrl {1} for Package: {0}", info, defaultChannelMappings.siteMasterUrl);
				}
				if (!string.IsNullOrEmpty(defaultChannelMappings.systemMasterUrl))
				{
					publishingWeb.MasterUrl.SetValue(defaultChannelMappings.systemMasterUrl, forceAllSubWebInherit: true);
					ULS.SendTraceTag(1356295u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "Pushed down SystemMasterUrl {1} for Package: {0}", info, defaultChannelMappings.systemMasterUrl);
				}
				if (!string.IsNullOrEmpty(defaultChannelMappings.alternateCssUrl))
				{
					publishingWeb.AlternateCssUrl.SetValue(defaultChannelMappings.alternateCssUrl, forceAllSubWebInherit: true);
					ULS.SendTraceTag(1356296u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "Pushed down AlternateCssUrl {1} for Package: {0}", info, defaultChannelMappings.alternateCssUrl);
				}
				ULS.SendTraceTag(1356297u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Pushed down default channels settings for Package: {0}", info);
			});
		}
		else
		{
			ULS.SendTraceTag(1356298u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Could not find default for Package: {0}", info);
		}
	}

	[ClientCallableMethod(Name = "ExportEnterprise", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public static DesignPackageInfo Export(SPSite site, bool includeSearchConfiguration)
	{
		return Export(site, null, includeSearchConfiguration);
	}

	[ClientCallableMethod(Name = "ExportSmallBusiness", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public static DesignPackageInfo Export(SPSite site, string packageName, bool includeSearchConfiguration)
	{
		CommonUtilities.ConfirmNotNull(site, "site");
		SPWeb rootWeb = site.RootWeb;
		DesignPackageUtilities.CheckDesignRights(rootWeb);
		ULS.SendTraceTag(1411165u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "[Design Package Export] Exporting Package on '{0}'.", rootWeb.ServerRelativeUrl);
		SaveDefaultChannelMappings(rootWeb);
		ULS.SendTraceTag(1411166u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "[Design Package Export] Default channel mappings are saved to the mappings file.");
		DesignPackageInfo designPackageInfo = DesignPackageUtilities.DetermineNewPackageInfo(rootWeb, packageName);
		ULS.SendTraceTag(1411167u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "[Design Package Export] Package info is loaded from the web..");
		string appliedThemeFolderWebRelativeUrl = DesignPackageUtilities.GetAppliedThemeFolderWebRelativeUrl(rootWeb);
		string fileName = DesignPackageUtilities.GetCreatedPackageFileName(designPackageInfo);
		string title = Path.GetFileNameWithoutExtension(fileName);
		string description = string.Empty;
		DesignPackageContext context = CreateContext(site, designPackageInfo, appliedThemeFolderWebRelativeUrl, includeSearchConfiguration);
		Action<string> solutionPostProcessor = delegate(string stagingAreaRootFolderPath)
		{
			PostProcessSolutionContent(site, context, stagingAreaRootFolderPath);
		};
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(site.ID);
			if (sPSite.IsSmallBusinessWebsite())
			{
				CommonUtilities.SetBooleanProperty(sPSite.RootWeb.AllProperties, "__LockDeviceChannels", newValue: false);
				sPSite.RootWeb.Update();
			}
			bool saveSiteAsTemplateEnabled = sPSite.RootWeb.SaveSiteAsTemplateEnabled;
			sPSite.RootWeb.SaveSiteAsTemplateEnabled = true;
			try
			{
				AddOrRemoveDontSaveInTemplateToNonExportableLists(sPSite.RootWeb, context, isAddOperation: true);
				ULS.SendTraceTag(2208661u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "[Design Package Export] Lists not to be exported are marked as DontSaveInTemplate on site '{0}'.", sPSite.ServerRelativeUrl);
				SPSolutionExporter.ExportWebToGallery(sPSite.RootWeb, fileName, title, description, SPSolutionExporter.ExportMode.FullReuse, includeContent: true, solutionPostProcessor, activateSolution: false);
			}
			finally
			{
				sPSite.RootWeb.SaveSiteAsTemplateEnabled = saveSiteAsTemplateEnabled;
				if (sPSite.IsSmallBusinessWebsite())
				{
					CommonUtilities.SetBooleanProperty(sPSite.RootWeb.AllProperties, "__LockDeviceChannels", newValue: true);
					sPSite.RootWeb.Update();
				}
				ULS.SendTraceTag(2208662u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "[Design Package Export] Removing DontSaveInTemplate mark from lists that are not exported on site '{0}'.", sPSite.ServerRelativeUrl);
				AddOrRemoveDontSaveInTemplateToNonExportableLists(sPSite.RootWeb, context, isAddOperation: false);
			}
		});
		ULS.SendTraceTag(1411168u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "[Design Package Export] Package is generated.");
		DesignPackageUtilities.SavePackageInfo(rootWeb, designPackageInfo);
		ULS.SendTraceTag(1411169u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "[Design Package Export] New package info is saved to the web.");
		ULS.SendTraceTag(1411170u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "[Design Package Export] Package '{0}' is successfully created.", fileName);
		return designPackageInfo;
	}

	private static void PostProcessSolutionContent(SPSite site, DesignPackageContext context, string stagingAreaRootFolderPath)
	{
		string text = site.ServerRelativeUrl ?? string.Empty;
		string text2 = (context.SolutionFilePath = CommonUtilities.ConcatFileSystemPaths(stagingAreaRootFolderPath, "manifest.xml"));
		ULS.SendTraceTag(1411171u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "[Design Package Export] Start of post processing solution content on site '{0}'.", text);
		ManifestElementProcessorBase manifestElementProcessorBase;
		using (new SPMonitoredScope("Design Packaging: Creating manifest trees.", 1000u, new SPSqlQueryCounter(0)))
		{
			manifestElementProcessorBase = ManifestElementProcessorFactory.CreateProcessorTree(context, text2);
			ULS.SendTraceTag(1411200u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "[Design Package Export] Solution content processors are created for site '{0}'.", text);
		}
		using (new SPMonitoredScope("Design Packaging: validating manifest element for export.", 500u, new SPSqlQueryCounter(0)))
		{
			if (!manifestElementProcessorBase.ShouldBeExported)
			{
				ULS.SendTraceTag(1411201u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "[Design Package Export] No design assets found to export on site '{0}'.", text);
				throw new SPException(Microsoft.SharePoint.Publishing.Internal.Resources.GetString("HtmlDesignDesignPackageErrorNoDesignAssetFound"));
			}
			ULS.SendTraceTag(1411202u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "[Design Package Export] Solution content is validated for site '{0}'.", text);
		}
		using (new SPMonitoredScope("Design Packaging: Trimming and updating manifest trees.", 500u, new SPSqlQueryCounter(0)))
		{
			manifestElementProcessorBase.TrimAndUpdateManifestTrees();
			ULS.SendTraceTag(1411203u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "[Design Package Export] Solution content is trimmed and fixed for site '{0}'.", text);
		}
		using (new SPMonitoredScope("Design Packaging: Updating files/folders on the local file system.", 500u, new SPSqlQueryCounter(0)))
		{
			DesignPackageUtilities.DeleteEmptyFoldersEvenIfContainsGuidFiles(Path.GetDirectoryName(text2));
			ULS.SendTraceTag(1411204u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "[Design Package Export] Redundant solution folders are deleted for site '{0}'.", text);
			UpdateManifestFiles(context);
			ULS.SendTraceTag(1411205u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "[Design Package Export] End of post processing solution content for site '{0}'.", text);
		}
	}

	private static DesignPackageContext CreateContext(SPSite site, DesignPackageInfo packageInfo, string appliedThemeFolderUrl, bool includeSearchConfiguration)
	{
		DesignPackageContext designPackageContext = new DesignPackageContext(site, packageInfo);
		if (!string.IsNullOrEmpty(appliedThemeFolderUrl))
		{
			string text = site.ServerRelativeUrl ?? string.Empty;
			ULS.SendTraceTag(1411206u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "[Design Package Export] Applied themes is found at '{0}' on site '{1}'. Saving to package context.", appliedThemeFolderUrl, text);
			designPackageContext.AppliedThemeFolderWebRelativeUrl = appliedThemeFolderUrl;
		}
		List<string> librariesToExportList = PackagingContextData.LibrariesToExportList;
		if (includeSearchConfiguration)
		{
			librariesToExportList.Add("Lists/SearchConfig");
		}
		if (site.IsSmallBusinessWebsite())
		{
			librariesToExportList.Remove("Style Library");
		}
		designPackageContext.LibrariesToExport = librariesToExportList.ToArray();
		List<string> list = new List<string>();
		list.Add("Forms");
		list.Add("Installed Designs");
		list.Add("TaxonomyLocalData");
		List<string> list2 = list;
		if (site.IsSmallBusinessWebsite())
		{
			list2.Add("Themed");
		}
		designPackageContext.LibraryFoldersNotToExport = list2.ToArray();
		if (site.IsSmallBusinessWebsite())
		{
			designPackageContext.ListsToExport = new string[2] { "_catalogs/design", "Site Elements" };
		}
		else
		{
			designPackageContext.ListsToExport = new string[2] { "_catalogs/design", "DeviceChannels" };
		}
		designPackageContext.FieldTypesNotToExport = new string[4]
		{
			SPFieldType.Lookup.ToString(),
			"LookupMulti",
			SPFieldType.WorkflowEventType.ToString(),
			SPFieldType.WorkflowStatus.ToString()
		};
		return designPackageContext;
	}

	internal static void UpdateManifestFiles(DesignPackageContext context)
	{
		foreach (RootElementProcessor manifestRootElement in context.ManifestRootElements)
		{
			manifestRootElement.SaveToFileIfNotDeleted();
		}
	}

	private static void SaveDefaultChannelMappings(SPWeb web)
	{
		MasterPageMappingsFile masterPageMappingsFile = new MasterPageMappingsFile(web);
		masterPageMappingsFile.Update();
	}

	private static void DeleteNonDefaultMobileChannels(SPWeb web, DesignPackageInfo info)
	{
		SPList mobileChannelsList = Microsoft.SharePoint.Publishing.Mobile.Utilities.GetMobileChannelsList(web);
		if (mobileChannelsList != null)
		{
			ULS.SendTraceTag(1861378u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "Start deleting existing device channels prior to installing package '{0}'.", info);
			DeleteItems(mobileChannelsList, (SPListItem item) => item.ID != Microsoft.SharePoint.Publishing.Mobile.Utilities.DefaultChannelListItemId);
			ULS.SendTraceTag(1861379u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Existing non-default device channels are deleted prior to installing package '{0}'.", info);
		}
	}

	private static void DeleteDesignGalleryListItems(SPWeb web, DesignPackageInfo info)
	{
		SPList catalog = web.GetCatalog(SPListTemplateType.DesignCatalog);
		if (catalog != null)
		{
			ULS.SendTraceTag(1861380u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "Start deleting existing design gallery list items prior to installing package '{0}'.", info);
			DeleteItems(catalog);
			ULS.SendTraceTag(1861381u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Existing design gallery items are deleted prior to installing package '{0}'.", info);
		}
	}

	private static void DeleteItems(SPList list, Func<SPListItem, bool> shouldDelete = null)
	{
		if (shouldDelete == null)
		{
			shouldDelete = (SPListItem item) => true;
		}
		SPQuery sPQuery = new SPQuery();
		sPQuery.ViewFields = "<FieldRef Name='ID'/>";
		sPQuery.ViewFieldsOnly = true;
		sPQuery.RowLimit = 200u;
		ContentIterator contentIterator = new ContentIterator();
		contentIterator.ProcessListItems(list, sPQuery, delegate(SPListItem item)
		{
			if (shouldDelete(item))
			{
				SPListItem itemById = list.GetItemById(item.ID);
				itemById.Delete();
			}
		}, null);
	}

	private static void EnsureSearchConfigFeatureActivated(SPWeb web)
	{
		Guid searchConfig = SearchFeatureIds.SearchConfig;
		SPFeatureCollection features = web.Features;
		if (features[searchConfig] == null)
		{
			ULS.SendTraceTag(2175574u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Search config settings feature was not activated. Activating ...");
			try
			{
				features.Add(searchConfig);
				ULS.SendTraceTag(2175575u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Search config settings feature activated.");
				return;
			}
			catch (InvalidOperationException ex)
			{
				ULS.SendTraceTag(2175576u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "An error occurred while activating Search config settings feature: {0}", ex.ToString());
				return;
			}
		}
		ULS.SendTraceTag(2175577u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Search config settings feature was already activated.");
	}

	private static void AddOrRemoveDontSaveInTemplateToNonExportableLists(SPWeb web, DesignPackageContext context, bool isAddOperation)
	{
		CommonUtilities.ConfirmNotNull(web, "web");
		foreach (SPList list in web.Lists)
		{
			if (list is SPDocumentLibrary)
			{
				SPFolder rootFolder = list.RootFolder;
				if (!context.LibrariesToExport.Any((string url) => url.Equals(rootFolder.Url, StringComparison.OrdinalIgnoreCase)))
				{
					DesignPackageUtilities.AddOrRemoveDontSaveInTemplate(rootFolder, isAddOperation);
				}
			}
		}
	}
}
