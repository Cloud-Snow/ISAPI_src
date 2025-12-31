using Microsoft.SharePoint.Administration.Backup;

namespace Microsoft.SharePoint.Deployment;

internal class DeploymentStreamingContext
{
	private DataFileManager m_fileManager;

	private ObjectManager m_objectManager;

	private ViewFormsList m_viewFormsList;

	private int m_defaultUserId;

	private bool m_isSiteAdmin;

	private bool m_isSiteAdminOrAuditor;

	private bool m_hasAddAndCustomizePagesPermission;

	internal SPSite Site => m_objectManager.Site;

	internal ViewFormsList ViewForms => m_viewFormsList;

	internal DataFileManager FileManager => m_fileManager;

	internal ObjectManager ObjectManager => m_objectManager;

	internal int CurrentUserId => m_defaultUserId;

	internal bool IsCurrentUserSiteAdmin => m_isSiteAdmin;

	internal bool IsCurrentUserSiteAdminOrAuditor => m_isSiteAdminOrAuditor;

	internal bool HasAddAndCustomizePagesPermission => m_hasAddAndCustomizePagesPermission;

	public DeploymentStreamingContext()
	{
	}

	public DeploymentStreamingContext(ObjectManager objectManager, DataFileManager fileManager, ViewFormsList viewForms)
	{
		m_fileManager = fileManager;
		m_objectManager = objectManager;
		m_viewFormsList = viewForms;
		if (Site.RootWeb.CurrentUser == null)
		{
			throw new SPException(SPResource.GetString("UserCouldNotBeFound", SPBackupRestore.GetRequestedBy()));
		}
		m_defaultUserId = Site.RootWeb.CurrentUser.ID;
		m_isSiteAdmin = Site.RootWeb.CurrentUser.IsSiteAdmin;
		m_isSiteAdminOrAuditor = Site.RootWeb.CurrentUser.IsSiteAdmin || Site.RootWeb.CurrentUser.IsSiteAuditor;
		m_hasAddAndCustomizePagesPermission = Site.RootWeb.DoesUserHavePermissions(SPBasePermissions.AddAndCustomizePages);
	}
}
