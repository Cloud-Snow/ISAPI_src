using System;
using System.Collections;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal class ProfileTreeCache : Microsoft.Office.Server.UserProfiles.ProfileTreeBase
{
	private ProfileManagerBase m_profileManager;

	public override Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase this[long recordId]
	{
		get
		{
			if (recordId > 0)
			{
				Add(recordId);
			}
			return (Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase)m_htProfileTreeNodes[recordId];
		}
	}

	private Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase CreateProfileTreeNode(ProfileBase profile, long parentRecordId)
	{
		if (parentRecordId == -1)
		{
			ULS.SendTraceTag(2214080u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}::CreateProfileTreeNode() takes a -1 parentRecordId argument:{1}", GetType(), profile.DisplayName);
		}
		Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase profileTreeNodeBase = GetNodeFromTree(profile.RecordId);
		if (profileTreeNodeBase == null)
		{
			if (m_profileManager is UserProfileManager)
			{
				profileTreeNodeBase = new Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase(this, profile.RecordId, parentRecordId, profile.DisplayName);
				profileTreeNodeBase.ProfileId = (profile as UserProfile)["AccountName"].Value.ToString();
			}
			else
			{
				if (!(m_profileManager is OrganizationProfileManager))
				{
					throw new ArgumentException(StringResourceManager.GetString("Exception_ProfileTreeCache_ProfileManagerInvalid"));
				}
				ProfileType parentType;
				string displayName;
				if (profile != null)
				{
					parentType = ((profile.Parent == null) ? ProfileType.Organization : profile.Parent.ProfileType);
					displayName = profile.DisplayName;
				}
				else
				{
					displayName = StringResourceManager.GetString("UnknownOrganization_DisplayName_Text");
					parentType = ProfileType.Organization;
				}
				profileTreeNodeBase = new Microsoft.Office.Server.UserProfiles.ProfileTreeNodeOrganization(this, profile.RecordId, parentRecordId, displayName, parentType);
			}
			if (profileTreeNodeBase != null)
			{
				try
				{
					m_htProfileTreeNodes.Add(profileTreeNodeBase.RecordId, profileTreeNodeBase);
				}
				catch (ArgumentException ex)
				{
					ULS.SendTraceTag(2214081u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "{0}::CreateProfileTreeNode():{1}:RecordId-{2}:{3}:{4}", GetType(), profile.DisplayName, profileTreeNodeBase.RecordId, ex.Message, ex.ToString());
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(2214082u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}.CreateProfileTreeNode:{1}:{2}", GetType(), profile.DisplayName, ex2.Message, ex2.ToString());
					throw;
				}
			}
			else
			{
				ULS.SendTraceTag(2214083u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}::CreateProfileTreeNode():Profile Node not created for {1}", GetType(), profile.DisplayName);
			}
		}
		return profileTreeNodeBase;
	}

	private static void AddChildToParent(Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase parent, Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase child)
	{
		if (parent != null && child != null)
		{
			parent.AddChild(child);
		}
	}

	public bool DoesNodeExist(long recordId)
	{
		return m_htProfileTreeNodes.Contains(recordId);
	}

	public ProfileTreeCache(ProfileManagerBase profileManager)
	{
		m_profileManager = profileManager;
		m_htProfileTreeNodes = new Hashtable();
		Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase value = new Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase(this, -1L, -1L, "Root Node");
		m_htProfileTreeNodes.Add(-1L, value);
	}

	public override bool Add(long recordId)
	{
		uint startTag = TaggingUtilities.ReserveTag(5592910u);
		uint successTag = TaggingUtilities.ReserveTag(5592911u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(5592912u);
		string scenarioName = "GetUserProfile_ProfileTreeCache_Add";
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag);
		if (recordId == -1)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5592913u), "ProfileTreeCache.Add recordId == -1");
			ULS.SendTraceTag(2214084u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}::Add() takes a -1 recordId argument", GetType());
			return false;
		}
		Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase profileTreeNodeBase = GetNodeFromTree(recordId);
		if (profileTreeNodeBase != null)
		{
			bool wasAlreadyFullyCached = false;
			profileTreeNodeBase.SetIsFullyCached(out wasAlreadyFullyCached);
			if (wasAlreadyFullyCached)
			{
				sPReliabilityMonitor.Success();
				return false;
			}
		}
		ProfileBase[] array = new ProfileBase[0];
		ProfileBase[] array2 = new ProfileBase[0];
		ProfileBase[] array3 = new ProfileBase[0];
		ProfileBase profileBase;
		if (m_profileManager is UserProfileManager)
		{
			profileBase = (m_profileManager as UserProfileManager).GetUserProfile(recordId);
			if (profileBase is UserProfile userProfile)
			{
				if (profileTreeNodeBase == null)
				{
					array = userProfile.GetManagers();
				}
				array2 = userProfile.GetPeers();
				array3 = userProfile.GetDirectReports();
			}
			else
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5592914u), "user profile not found");
				ULS.SendTraceTag(2214085u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}::Add() user profile not found for recordId: ", GetType(), recordId);
			}
		}
		else
		{
			if (!(m_profileManager is OrganizationProfileManager))
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5592915u), "Invalid ProfileManager");
				throw new ArgumentException(StringResourceManager.GetString("Exception_ProfileTreeCache_ProfileManagerInvalid"));
			}
			profileBase = (m_profileManager as OrganizationProfileManager).GetOrganizationProfile(recordId);
			if (profileBase is OrganizationProfile organizationProfile)
			{
				if (profileTreeNodeBase == null)
				{
					array = organizationProfile.GetAncestors();
				}
				array2 = organizationProfile.GetSiblings();
				array3 = organizationProfile.GetChildren();
			}
		}
		Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase profileTreeNodeBase2 = null;
		ProfileBase[] array4 = array;
		foreach (ProfileBase profile in array4)
		{
			Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase profileTreeNodeBase3 = CreateProfileTreeNode(profile, profileTreeNodeBase2?.RecordId ?? (-1));
			AddChildToParent(profileTreeNodeBase2, profileTreeNodeBase3);
			profileTreeNodeBase2 = profileTreeNodeBase3;
		}
		if (profileTreeNodeBase == null)
		{
			profileTreeNodeBase = CreateProfileTreeNode(profileBase, profileTreeNodeBase2?.RecordId ?? (-1));
			bool wasAlreadyFullyCached2 = false;
			profileTreeNodeBase.SetIsFullyCached(out wasAlreadyFullyCached2);
		}
		AddChildToParent(profileTreeNodeBase2, profileTreeNodeBase);
		ProfileBase[] array5 = array2;
		foreach (ProfileBase profile2 in array5)
		{
			Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase child = CreateProfileTreeNode(profile2, profileTreeNodeBase.ParentRecordId);
			AddChildToParent(profileTreeNodeBase2, child);
		}
		ProfileBase[] array6 = array3;
		foreach (ProfileBase profile3 in array6)
		{
			Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase child2 = CreateProfileTreeNode(profile3, profileTreeNodeBase.RecordId);
			AddChildToParent(profileTreeNodeBase, child2);
		}
		sPReliabilityMonitor.Success();
		return true;
	}
}
