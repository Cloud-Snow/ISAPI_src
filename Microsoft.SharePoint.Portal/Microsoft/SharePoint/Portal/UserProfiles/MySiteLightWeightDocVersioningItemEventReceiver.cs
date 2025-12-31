using System;
using System.Collections.Generic;
using System.IO;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class MySiteLightWeightDocVersioningItemEventReceiver : SPItemEventReceiver
{
	public static void RegisterEventReceiver(SPList myDocLib, SPEventReceiverType eventReceiverType, SPEventReceiverSynchronization eventReceiverSynchronization)
	{
		ULS.SendTraceTag(1680979u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "Register My Site Document Library Light Weight Doc Versioning List Item Event Receiver");
		SPEventReceiverDefinition sPEventReceiverDefinition = myDocLib.EventReceivers.Add();
		Type typeFromHandle = typeof(MySiteLightWeightDocVersioningItemEventReceiver);
		sPEventReceiverDefinition.Type = eventReceiverType;
		sPEventReceiverDefinition.Assembly = typeFromHandle.Assembly.FullName;
		sPEventReceiverDefinition.Class = typeFromHandle.FullName;
		sPEventReceiverDefinition.Synchronization = eventReceiverSynchronization;
		sPEventReceiverDefinition.Update();
	}

	public override void ItemUpdating(SPItemEventProperties properties)
	{
		try
		{
			if (properties.List.EnableVersioning || properties.ListItem == null || properties.ListItem.File == null)
			{
				return;
			}
			string userDoingTheUpdate = GetUserDoingTheUpdate(properties);
			string mySiteOwner = GetMySiteOwner(properties);
			if (!SPSUserUtils.AreLoginNamesEqual(userDoingTheUpdate, mySiteOwner))
			{
				string lastModifiedBy = GetLastModifiedBy(properties);
				if (SPSUserUtils.AreLoginNamesEqual(lastModifiedBy, mySiteOwner))
				{
					properties.SetForceCreateDocumentVersion();
					ULS.SendTraceTag(144192u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "MyVersion created for {0}", properties.BeforeUrl);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1680980u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:MySiteLightWeightDocVersioningManager.ItemUpdating:Exception", ex.ToString());
			throw;
		}
	}

	public override void ItemUpdated(SPItemEventProperties properties)
	{
		checked
		{
			try
			{
				if (properties.List.EnableVersioning || properties.ListItem == null || properties.ListItem.File == null)
				{
					return;
				}
				SPFile file = properties.ListItem.File;
				SPFileVersionCollection versions = file.Versions;
				int count = versions.Count;
				string mySiteOwner = GetMySiteOwner(properties);
				List<int> list = new List<int>();
				bool flag = false;
				for (int num = count - 1; num >= 0; num--)
				{
					if (!versions[num].IsCurrentVersion)
					{
						if (SPSUserUtils.AreLoginNamesEqual(versions[num].CreatedBy.LoginName, mySiteOwner))
						{
							if (flag)
							{
								list.Add(versions[num].ID);
							}
							flag = true;
						}
						else
						{
							list.Add(versions[num].ID);
						}
					}
				}
				foreach (int item in list)
				{
					try
					{
						versions.DeleteByID(item);
						ULS.SendTraceTag(144193u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "FileVersion for {0} with version ID {1} successfully deleted", properties.AfterUrl, item);
					}
					catch (FileNotFoundException ex)
					{
						ULS.SendTraceTag(144194u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "Swallowed FileNotFoundException: FileVersion for {0} with version ID {1} already deleted: {2}", properties.AfterUrl, item, ex.Message);
					}
					catch (SPException ex2)
					{
						ULS.SendTraceTag(144195u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "Swallowed SPException: FileVersion for {0} with version ID {1} gave the following exception {2}", properties.AfterUrl, item, ex2.Message);
					}
				}
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(1680981u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:MySiteLightWeightDocVersioningManager.ItemUpdated:Exception", ex3.ToString());
				throw;
			}
		}
	}

	private static string GetLastModifiedBy(SPItemEventProperties properties)
	{
		return (string)properties.BeforeProperties["vti_modifiedby"];
	}

	private static string GetMySiteOwner(SPItemEventProperties properties)
	{
		return SPSUserUtils.GetSiteOwnerLoginName(properties.Web.Site.ID, properties.Web.Site.SystemAccount.UserToken);
	}

	private static string GetUserDoingTheUpdate(SPItemEventProperties properties)
	{
		return properties.Web.CurrentUser.LoginName;
	}
}
