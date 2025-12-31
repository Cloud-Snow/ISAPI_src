using System;
using System.DirectoryServices;
using System.Globalization;

namespace Microsoft.SharePoint.Administration;

internal static class SPUpgradeAssistant
{
	private const string STS_FILTER_NAME = "stsfltr";

	public static void CustomHeaderFixup(int nInstanceId)
	{
		using SPIisWebSite sPIisWebSite = new SPIisWebSite(nInstanceId);
		using SPIisVirtualDirectory sPIisVirtualDirectory = sPIisWebSite.RootVirtualDirectory;
		SPProvisioningAssistant.AddCustomHeaders(sPIisVirtualDirectory, enableClientIntegration: true);
		sPIisVirtualDirectory.Update();
	}

	public static void MajorIisWebSiteFixUp(int nInstanceId, bool adminSite)
	{
		using SPIisWebSite sPIisWebSite = new SPIisWebSite(nInstanceId);
		string strB = "SharePoint Central Administration v3";
		string serverComment = "SharePoint Central Administration v4";
		if (adminSite && string.Compare(sPIisWebSite.ServerComment, strB, StringComparison.OrdinalIgnoreCase) == 0)
		{
			sPIisWebSite.ServerComment = serverComment;
			sPIisWebSite.Update();
		}
		string[] names = new string[3] { "_vti_bin", "_layouts", "_controltemplates" };
		string[] names2 = new string[2] { "inc", "images" };
		string[] names3 = new string[2] { "_vti_adm", "_admin" };
		foreach (DirectoryEntry child in sPIisWebSite.RootVirtualDirectory.Children)
		{
			FixMajorVersionInVirtualDirectory(child, names);
			if (adminSite)
			{
				FixMajorVersionInVirtualDirectory(child, names3);
			}
			if (string.Compare("_layouts", child.Name, StringComparison.InvariantCultureIgnoreCase) != 0)
			{
				continue;
			}
			foreach (DirectoryEntry child2 in child.Children)
			{
				FixMajorVersionInVirtualDirectory(child2, names2);
			}
		}
	}

	private static void FixMajorVersionInVirtualDirectory(DirectoryEntry dir, string[] names)
	{
		foreach (string strA in names)
		{
			if (string.Compare(strA, dir.Name, StringComparison.InvariantCultureIgnoreCase) == 0 && dir != null)
			{
				string text = (string)dir.Properties["Path"].Value;
				if (text != null && text.Contains("12"))
				{
					text = text.Replace("12", 16.ToString(CultureInfo.InvariantCulture));
					dir.Properties["Path"].Value = text;
					dir.CommitChanges();
				}
			}
		}
	}
}
