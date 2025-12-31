namespace Microsoft.Office.Server.UserProfiles;

internal class ProfileTree : Microsoft.Office.Server.UserProfiles.ProfileTreeBase
{
	private Microsoft.Office.Server.UserProfiles.ProfileTreeCache m_profileTreeCache;

	public override Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase this[long recordId] => (Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase)m_htProfileTreeNodes[recordId];

	public ProfileTree(Microsoft.Office.Server.UserProfiles.ProfileTreeCache profileTreeCache)
	{
		m_profileTreeCache = profileTreeCache;
		Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase value = m_profileTreeCache[-1L].Clone(this);
		m_htProfileTreeNodes.Add(-1L, value);
	}

	public override bool Add(long recordId)
	{
		if (m_htProfileTreeNodes.ContainsKey(recordId))
		{
			return false;
		}
		Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase profileTreeNodeBase = null;
		Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase profileTreeNodeBase2 = null;
		profileTreeNodeBase = m_profileTreeCache[recordId].Clone(this);
		profileTreeNodeBase2 = ((!(profileTreeNodeBase is Microsoft.Office.Server.UserProfiles.ProfileTreeNodeOrganization { ParentType: ProfileType.User })) ? this[profileTreeNodeBase.ParentRecordId] : this[-1L]);
		if (profileTreeNodeBase2 == null)
		{
			Add(profileTreeNodeBase.ParentRecordId);
			profileTreeNodeBase2 = this[profileTreeNodeBase.ParentRecordId];
		}
		profileTreeNodeBase2.AddChild(profileTreeNodeBase);
		m_htProfileTreeNodes.Add(profileTreeNodeBase.RecordId, profileTreeNodeBase);
		return true;
	}
}
