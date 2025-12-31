using System.Runtime.InteropServices;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[ActionBaseType(typeof(Microsoft.Office.Server.Upgrade.UserProfileApplicationProxyAction))]
[Guid("D80C9B78-F914-4CDE-9175-AD19F269F69D")]
[TargetSchemaVersion("15.0.1.0")]
[TargetUpgradableObject(typeof(Microsoft.Office.Server.Administration.UserProfileApplicationProxy))]
internal class UserProfileApplicationProxySequence : SPPersistedObjectSequence
{
	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_userProfileApplicationProxy;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy UserProfileApplicationProxy
	{
		get
		{
			if (m_userProfileApplicationProxy == null)
			{
				m_userProfileApplicationProxy = base.UpgradableObject as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
			}
			return m_userProfileApplicationProxy;
		}
	}

	public override bool PlaceHolderSequence => 0 == base.Actions.Count;
}
