using System;
using System.Collections.Specialized;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class SPSWebPartAdderFeatureReceiver : SPFeatureReceiver
{
	private const string QuickAddGroupGuid = "{5DD0612C-2EFB-4d1b-9A85-AB2C170B2B75}";

	private string[] GroupsToBeAdded = new string[3] { "Filters", "Dashboard", "My Site" };

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		try
		{
			SPDocumentLibrary webPartCatalog = getWebPartCatalog(properties);
			if (webPartCatalog == null)
			{
				return;
			}
			SPFieldMultiChoice sPFieldMultiChoice = (SPFieldMultiChoice)webPartCatalog.Fields[new Guid("{5DD0612C-2EFB-4d1b-9A85-AB2C170B2B75}")];
			StringCollection choices = sPFieldMultiChoice.Choices;
			for (int i = 0; i < GroupsToBeAdded.Length; i = checked(i + 1))
			{
				if (!choices.Contains(GroupsToBeAdded[i]))
				{
					choices.Add(GroupsToBeAdded[i]);
				}
			}
			sPFieldMultiChoice.Update();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(946433328u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Failed to set groups in quickaddgroup column.  Exception: {0}", ex.ToString());
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		try
		{
			SPDocumentLibrary webPartCatalog = getWebPartCatalog(properties);
			if (webPartCatalog == null)
			{
				return;
			}
			SPFieldMultiChoice sPFieldMultiChoice = (SPFieldMultiChoice)webPartCatalog.Fields[new Guid("{5DD0612C-2EFB-4d1b-9A85-AB2C170B2B75}")];
			StringCollection choices = sPFieldMultiChoice.Choices;
			for (int i = 0; i < GroupsToBeAdded.Length; i = checked(i + 1))
			{
				if (choices.Contains(GroupsToBeAdded[i]))
				{
					choices.Remove(GroupsToBeAdded[i]);
				}
			}
			sPFieldMultiChoice.Update();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(946433329u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Failed to set groups in quickaddgroup column.  Exception: {0}", ex.ToString());
		}
	}

	private SPDocumentLibrary getWebPartCatalog(SPFeatureReceiverProperties properties)
	{
		SPDocumentLibrary result = null;
		try
		{
			SPSite sPSite = properties.Feature.Parent as SPSite;
			SPWeb rootWeb = sPSite.RootWeb;
			foreach (SPList list in rootWeb.Lists)
			{
				if (list.BaseTemplate == SPListTemplateType.WebPartCatalog)
				{
					result = (SPDocumentLibrary)list;
					break;
				}
			}
			return result;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(946433330u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Cannot find the webpart gallery in the site.  Exception: {0}", ex);
			return null;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public SPSWebPartAdderFeatureReceiver()
	{
	}
}
