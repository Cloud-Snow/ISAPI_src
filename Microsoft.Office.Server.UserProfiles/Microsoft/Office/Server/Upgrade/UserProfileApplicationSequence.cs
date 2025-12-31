using System.Runtime.InteropServices;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[ActionBaseType(typeof(Microsoft.Office.Server.Upgrade.UserProfileApplicationAction))]
[Guid("D7716A87-B18C-4705-8CE1-A70F2DBACCF1")]
[TargetSchemaVersion("15.0.1.1")]
[TargetUpgradableObject(typeof(Microsoft.Office.Server.Administration.UserProfileApplication))]
internal class UserProfileApplicationSequence : SPPersistedObjectSequence
{
	private Microsoft.Office.Server.Administration.UserProfileApplication m_userProfileApplication;

	private Microsoft.Office.Server.Administration.UserProfileApplication UserProfileApplication
	{
		get
		{
			if (m_userProfileApplication == null)
			{
				m_userProfileApplication = base.UpgradableObject as Microsoft.Office.Server.Administration.UserProfileApplication;
			}
			return m_userProfileApplication;
		}
	}

	public override bool PlaceHolderSequence => 0 == base.Actions.Count;

	public override void AddNextLevelObjects()
	{
		base.AddNextLevelObjects();
		base.HierarchyManager.AddNextLevelObject(UserProfileApplication, UserProfileApplication.ProfileDatabase);
		base.HierarchyManager.AddNextLevelObject(UserProfileApplication, UserProfileApplication.SocialDatabase);
		base.HierarchyManager.AddNextLevelObject(UserProfileApplication, UserProfileApplication.SynchronizationDatabase);
	}
}
