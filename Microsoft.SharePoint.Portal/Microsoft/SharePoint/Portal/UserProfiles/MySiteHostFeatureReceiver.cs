using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class MySiteHostFeatureReceiver : SPFeatureReceiver
{
	private SPLog m_log;

	private SPLog Log
	{
		get
		{
			if (m_log == null)
			{
				m_log = SPLog.GetInstance(GetType());
			}
			return m_log;
		}
	}

	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		Log.InfoTag(2454791u, "Activating My Site Host Feature");
		if (properties != null && properties.Feature != null && properties.Feature.Parent is SPSite { RootWeb: var rootWeb } sPSite)
		{
			rootWeb.NoCrawl = true;
			rootWeb.AllProperties["SRCH_TRAGET_RESULTS_PAGE"] = UrlUtility.EnsureTrailingSlash(SPUtility.GetLayoutsFolder(sPSite)) + "OSSSearchResults.aspx";
			Log.InfoTag(2454792u, "Granting all users read access permission My Site host.");
			SPRoleDefinition byType = rootWeb.RoleDefinitions.GetByType(SPRoleType.Reader);
			string allUsersLoginName = MySiteDocumentLibraryUtil.GetAllUsersLoginName(rootWeb);
			SPRoleAssignment sPRoleAssignment = new SPRoleAssignment(allUsersLoginName, null, null, null);
			sPRoleAssignment.RoleDefinitionBindings.Add(byType);
			rootWeb.RoleAssignments.Add(sPRoleAssignment);
			rootWeb.HideSiteContentsLink = true;
			DoMySiteHost_CreateMySiteRedirectPageDefaultPage(sPSite, rootWeb, Log);
			rootWeb.Update();
		}
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
	}

	internal static void DoMySiteHost_CreateMySiteRedirectPageDefaultPage(SPSite site, SPWeb web, SPLog log)
	{
		SPFile file = web.GetFile("MySiteRedirect.aspx");
		if (file.Exists)
		{
			if (web.WebTemplateId == MySiteConstants.MySiteHostWebTemplateId)
			{
				SPFolder rootFolder = web.RootFolder;
				if (rootFolder != null)
				{
					rootFolder.WelcomePage = "mysiteredirect.aspx";
					rootFolder.Update();
					log.InfoTag(0u, "WelcomePage successfully updated for SPSite Url=" + site.Url + ".");
				}
				else
				{
					log.InfoTag(5572678u, "Root folder is null for SPSite Url=" + site.Url + ".");
				}
			}
			else
			{
				log.InfoTag(5572679u, "Web template is not " + MySiteConstants.MySiteHostWebTemplateId + " for SPSite Url=" + site.Url + ".");
			}
		}
		else
		{
			log.InfoTag(5572680u, "MySiteRedirect.aspx does not exist for SPSite Url=" + site.Url + ".");
		}
	}
}
