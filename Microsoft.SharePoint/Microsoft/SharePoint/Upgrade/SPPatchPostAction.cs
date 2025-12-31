using System;
using System.Collections.Generic;
using System.DirectoryServices;
using System.Globalization;
using System.Security;
using System.Xml;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Upgrade;

internal class SPPatchPostAction
{
	internal static readonly string s_W3SVC = "IIS://localhost/w3svc";

	public static void ExecuteAll()
	{
		ULS.SendTraceTag(963013473u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "Patch Post Actions: executing ApplyApplicationContentToLocalServerNoDatabaseAccess");
		ApplyApplicationContentToLocalServerNoDatabaseAccess();
		ULS.SendTraceTag(1635202157u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "Patch Post Actions: executing SecureResources");
		SecureResources();
		ULS.SendTraceTag(1635202158u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "Patch Post Actions: Successfully finished.");
	}

	private static List<SPIisWebSite> GetLocalIisWebSitesNoDatabaseAccess()
	{
		List<SPIisWebSite> list = new List<SPIisWebSite>();
		ULS.SendTraceTag(963013474u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "Searching for local SharePoint IIS web sites.");
		using DirectoryEntry directoryEntry = new DirectoryEntry(s_W3SVC);
		foreach (DirectoryEntry child in directoryEntry.Children)
		{
			if (child.SchemaClassName != SPConstants.IisWebSiteSchemaClassName)
			{
				continue;
			}
			int num = int.Parse(child.Name, NumberFormatInfo.InvariantInfo);
			if (num != -1)
			{
				Version buildVersionOnIisWebSite = SPProvisioningAssistant.GetBuildVersionOnIisWebSite(num);
				if (buildVersionOnIisWebSite != null && buildVersionOnIisWebSite.Major == 16)
				{
					string text = (string)child.Properties["ServerComment"].Value;
					ULS.SendTraceTag(963013475u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "Found local SharePoint IIS web site, instance = [{0}] and comment = [{1}].", num, text);
					SPIisWebSite sPIisWebSite = new SPIisWebSite(num);
					sPIisWebSite.ServerComment = text;
					list.Add(sPIisWebSite);
				}
			}
		}
		return list;
	}

	private static void ApplyApplicationContentToLocalServerNoDatabaseAccess()
	{
		if (!SPAdministrationServiceUtilities.IsCurrentUserMachineAdmin())
		{
			throw new SecurityException(SPResource.GetString("AccessDenied"));
		}
		foreach (SPIisWebSite item in GetLocalIisWebSitesNoDatabaseAccess())
		{
			using SPIisVirtualDirectory sPIisVirtualDirectory = item.RootVirtualDirectory;
			if (SPUtilityInternal.StsCompareStrings(item.ServerComment, SPConstants.AdminSiteName))
			{
				ULS.SendTraceTag(963013476u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "Copying admin application content to local SharePoint IIS web site [{0}].", item.ServerComment);
				SPAdministrationWebApplication.CopyAdminAppDomainDirectories(sPIisVirtualDirectory.Path, SPProvisioningAssistant.OverwriteSetting.IfOlder);
			}
			ULS.SendTraceTag(963013477u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "Copying application content to local SharePoint IIS web site [{0}].", item.ServerComment);
			SPWebApplication.CopyAppDomainDirectories(sPIisVirtualDirectory.Path, SPProvisioningAssistant.OverwriteSetting.IfOlder);
			string text = string.Concat(sPIisVirtualDirectory.Path, "\\web.config");
			ULS.SendTraceTag(963013478u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "Merging web.config file at [{0}].", text);
			XmlDocument xmlDocument = new XmlDocument();
			xmlDocument.Load(text);
			ULS.SendTraceTag(4318938u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "SPPatchPostAction.ApplyApplicationContentToLocalServerNoDatabaseAccess: Merging web.config for file '{0}'.", text);
			SPAspConfigurationFile.MergeWebConfig(xmlDocument);
			xmlDocument.Save(text);
		}
	}

	internal static void ProgressUpdateEvent(object sender, SPResourceAccessUpdateArgs args)
	{
		ULS.SendTraceTag(1635202159u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, args.Message);
	}

	private static void SecureResources()
	{
		SPResourceAccess.SecureResources(SPServer.LocalServerRole == SPServerRole.SingleServer, ProgressUpdateEvent);
	}
}
