using System;
using System.Collections.Generic;
using System.IO;
using System.Web.Configuration;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration;

internal abstract class PrimaryGathererProject : Microsoft.Office.Server.Search.Administration.GathererProject
{
	internal static readonly string SSS_PROPKEY_DEFAULT_CATALOG = "gatherer:default-catalog";

	protected PrimaryGathererProject(string stringCatalogName, Microsoft.Office.Server.Search.Administration.GathererApplication objGathererApplication)
		: this(stringCatalogName, objGathererApplication, isIndex: true)
	{
	}

	protected PrimaryGathererProject(string stringCatalogName, Microsoft.Office.Server.Search.Administration.GathererApplication objGathererApplication, bool isIndex)
		: base(stringCatalogName, objGathererApplication, isIndex)
	{
	}

	protected override void ProvisionGathererProject()
	{
		base.ProvisionGathererProject();
		object obj = null;
		try
		{
			obj = base.GatherAdminObject.GetProperty(SSS_PROPKEY_DEFAULT_CATALOG);
		}
		catch (FileNotFoundException)
		{
		}
		if (obj == null || !(obj is int) || (int)obj != 1)
		{
			base.GatherAdminObject.SetProperty(SSS_PROPKEY_DEFAULT_CATALOG, 1);
			base.GathererApplication.IsDirty = true;
		}
	}

	protected static SPObjectStatus GetWebApplicationStatus(SPWebApplication wssWebApplication)
	{
		return wssWebApplication.Status;
	}

	protected static Uri GetWebApplicationStartAddress(SPWebApplication webapp)
	{
		SPUrlZone sPUrlZone = SPUrlZone.Default;
		if (sPUrlZone < SPUrlZone.Default)
		{
			return null;
		}
		return webapp.GetResponseUri(sPUrlZone);
	}

	internal static SPUrlZone FindZoneToCrawl(SPWebApplication webapp)
	{
		SPUrlZone result = SPUrlZone.Default;
		if (webapp.IisSettings.ContainsKey(SPUrlZone.Default) && webapp.IisSettings[SPUrlZone.Default].AuthenticationMode == AuthenticationMode.Windows)
		{
			return result;
		}
		foreach (KeyValuePair<SPUrlZone, SPIisSettings> iisSetting in webapp.IisSettings)
		{
			if (iisSetting.Value.AuthenticationMode == AuthenticationMode.Windows)
			{
				return iisSetting.Key;
			}
		}
		return (SPUrlZone)(-1);
	}
}
