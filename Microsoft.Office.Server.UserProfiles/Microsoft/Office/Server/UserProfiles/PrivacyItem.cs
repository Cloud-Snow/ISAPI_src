using System;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.SocialData;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Provides methods and properties to add, delete, retrieve, set, change, and manage an item that is a privacy item.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public abstract class PrivacyItem
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal UserProfile m_objOwnerProfile;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal bool m_bIsNewLink;

	private long m_nLinkId;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected string m_strUrl;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal string m_strTitle;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal string m_strGroup;

	private Privacy m_Privacy;

	private Microsoft.Office.Server.UserProfiles.PrivacyItemGroupType m_GroupType;

	protected internal Guid PartitionID => m_objOwnerProfile.PartitionID;

	/// <summary>Returns a Boolean value that specifies whether a privacy item URL can be edited.</summary>
	/// <returns>If a privacy item URL is editable, true; otherwise, false.</returns>
	public virtual bool IsUrlEditable => false;

	internal virtual bool IsUrlRequired => false;

	/// <summary>Returns a Boolean value that specifies whether a privacy item can be edited.</summary>
	/// <returns>If a privacy item is editable, true; otherwise, false.</returns>
	public virtual bool IsEditable
	{
		get
		{
			if (!m_bIsNewLink)
			{
				return ID >= 0;
			}
			return true;
		}
	}

	/// <summary>Gets or sets the URL for the privacy item.</summary>
	/// <returns>The URL for the privacy item.</returns>
	public string Url
	{
		get
		{
			return ServerApplication.GetMappedUrl(ServerApplication.GetCanonicalUrl(m_strUrl));
		}
		set
		{
			Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForWrite(m_objOwnerProfile);
			m_strUrl = ValidatedUrl(value);
		}
	}

	/// <summary>Gets or sets the title of the privacy item.</summary>
	/// <returns>The title of the privacy item.</returns>
	public string Title
	{
		get
		{
			return m_strTitle;
		}
		set
		{
			Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForWrite(m_objOwnerProfile);
			if (!IsTitleEditable && !m_bIsNewLink)
			{
				throw new PrivacyItemFieldNotEditableException(StringResourceManager.GetString("Exception_mylinks_cs23"));
			}
			m_strTitle = ValidatedString(value, 500, IsTitleRequired);
		}
	}

	/// <summary>Returns a Boolean value that specifies whether a privacy item title can be edited.</summary>
	/// <returns>If a privacy item title is editable, true; otherwise, false.</returns>
	public virtual bool IsTitleEditable => false;

	internal virtual bool IsTitleRequired => false;

	/// <summary>Gets or sets the group for the privacy item.</summary>
	/// <returns>The group for the privacy item.</returns>
	public string Group
	{
		get
		{
			if (m_GroupType != Microsoft.Office.Server.UserProfiles.PrivacyItemGroupType.UserSpecified && string.IsNullOrEmpty(m_strGroup))
			{
				m_strGroup = GetLocalizedGroupNameFromGroupType(m_GroupType);
			}
			return m_strGroup;
		}
		set
		{
			Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForWrite(m_objOwnerProfile);
			m_strGroup = ValidatedString(value, 50, bIsRequired: true);
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal abstract Type ValidGroupEnumType { get; }

	internal object GroupTypeInternal
	{
		get
		{
			return m_GroupType;
		}
		set
		{
			Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForWrite(m_objOwnerProfile);
			ValidatedGroupType(value);
			m_GroupType = (Microsoft.Office.Server.UserProfiles.PrivacyItemGroupType)value;
			if (m_GroupType != Microsoft.Office.Server.UserProfiles.PrivacyItemGroupType.UserSpecified)
			{
				m_strGroup = GetLocalizedGroupNameFromGroupType(m_GroupType);
			}
		}
	}

	/// <summary>Gets the owner of the privacy item.</summary>
	/// <returns>The user profile object of the privacy item owner. </returns>
	public UserProfile ItemOwner => m_objOwnerProfile;

	/// <summary>Gets the unique identifier (ID) of the privacy item.</summary>
	/// <returns>The unique identifier (ID) of the privacy item.</returns>
	public long ID => m_nLinkId;

	/// <summary>Gets the policy for a privacy item.</summary>
	/// <returns>The PrivacyPolicyItem object for a privacy item.</returns>
	public abstract PrivacyPolicyItem Policy { get; }

	/// <summary>Gets and sets the privacy level of an item. </summary>
	/// <returns>The <see cref="T:Microsoft.Office.Server.UserProfiles.Privacy" /> object.</returns>
	public Privacy PrivacyLevel
	{
		get
		{
			PrivacyPolicyItem policy = Policy;
			if (policy.FilterPrivacyItems)
			{
				Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForRead(m_objOwnerProfile);
			}
			if (policy.UserOverridePrivacy)
			{
				return m_Privacy;
			}
			return policy.DefaultPrivacy;
		}
		set
		{
			Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForWrite(m_objOwnerProfile);
			if (m_Privacy != value)
			{
				if (!IsPrivacyLevelEditable)
				{
					throw new PrivacyItemFieldNotEditableException(StringResourceManager.GetString("Exception_mylinks_cs24"));
				}
				PrivacyPolicyItem policy = Policy;
				if (value != policy.DefaultPrivacy && !policy.UserOverridePrivacy)
				{
					throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_mylinks_cs25"));
				}
				m_Privacy = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.ValidatedPrivacy(value);
			}
		}
	}

	/// <summary>Returns a Boolean value that specifies whether a privacy level can be edited.</summary>
	/// <returns>If a privacy level is editable, true; otherwise, false.</returns>
	public virtual bool IsPrivacyLevelEditable
	{
		get
		{
			if (!m_bIsNewLink)
			{
				return ID >= 0;
			}
			return true;
		}
	}

	internal PrivacyItem()
	{
	}

	internal PrivacyItem(UserProfile ownerProfile)
	{
		m_objOwnerProfile = ownerProfile;
		Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForRead(m_objOwnerProfile);
		m_nLinkId = -1L;
		m_bIsNewLink = true;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="strTitle"></param>
	/// <param name="strUrl"></param>
	/// <param name="groupType"></param>
	/// <param name="strGroup"></param>
	/// <param name="privacyLevel"></param>
	protected internal void InitializeNewPrivacyItem(string strTitle, string strUrl, object groupType, string strGroup, Privacy privacyLevel)
	{
		Url = strUrl;
		Title = strTitle;
		if ((Microsoft.Office.Server.UserProfiles.PrivacyItemGroupType)groupType == Microsoft.Office.Server.UserProfiles.PrivacyItemGroupType.UserSpecified)
		{
			Group = strGroup;
		}
		GroupTypeInternal = groupType;
		PrivacyLevel = privacyLevel;
	}

	internal PrivacyItem(UserProfile ownerProfile, SqlDataReader dataReader)
	{
		m_objOwnerProfile = ownerProfile;
		SetPropertyValues(dataReader);
	}

	/// <summary>Sets the property values of a privacy item.</summary>
	/// <param name="dataReader">A SqlDataReader object with columns that contain the properties of a privacy item.</param>
	protected virtual void SetPropertyValues(SqlDataReader dataReader)
	{
		try
		{
			m_nLinkId = dataReader.GetInt64(0);
			m_GroupType = (Microsoft.Office.Server.UserProfiles.PrivacyItemGroupType)dataReader.GetByte(2);
			m_strGroup = dataReader.GetString(3);
			m_Privacy = (Privacy)dataReader.GetInt32(1);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1069987u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "PrivacyItem.SetPropertyValues: Error loading quick links row for user {0}, ignored: {1}.", m_objOwnerProfile.ID.ToString(), ex);
			throw;
		}
	}

	internal void SetPropertyValues(long linkId, Microsoft.Office.Server.UserProfiles.PrivacyItemGroupType groupType, string strGroup, Privacy privacyLevel)
	{
		m_nLinkId = linkId;
		m_GroupType = groupType;
		m_strGroup = strGroup;
		m_Privacy = privacyLevel;
	}

	/// <summary>Deletes a privacy item.</summary>
	public virtual void Delete()
	{
		Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForWrite(m_objOwnerProfile);
		Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateCanPersonalize(m_objOwnerProfile);
		SPUtility.ValidateFormDigest();
		if (ID == -1)
		{
			ULS.SendTraceTag(7079130u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Invalid ID of -1 for when deleting link for user with RecordId '{0}', PartitionId '{1}'", m_objOwnerProfile.RecordId, PartitionID);
			return;
		}
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_objOwnerProfile.UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "QuickLinksDelete");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@RecordId", SqlDbType.BigInt).Value = m_objOwnerProfile.RecordId;
		sqlCommand.Parameters.Add("@LinkID", SqlDbType.BigInt).Value = ID;
		sqlCommand.Parameters.Add("@PolicyId", SqlDbType.UniqueIdentifier).Value = Policy.Id;
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@RemoveCount", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.Output;
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			m_objOwnerProfile.PrivacyItemLoader.Refresh();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869375339u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error deleting one link '{0}' for user '{1}': {2}.", m_nLinkId.ToString(CultureInfo.InvariantCulture), m_objOwnerProfile.ID.ToString(), ex);
			throw new PrivacyItemDataException(StringResourceManager.GetString("Exception_mylinks_cs14"));
		}
		if (sqlParameter.Value == DBNull.Value || (int)sqlParameter.Value != 1)
		{
			throw new PrivacyItemNotFoundException(StringResourceManager.GetString("Exception_mylinks_cs15"));
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="cmd"></param>
	protected internal virtual void AddCustomCommitFields(SqlCommand cmd)
	{
	}

	/// <summary>Commits changes made to the privacy item.</summary>
	public virtual void Commit()
	{
		Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForWrite(m_objOwnerProfile);
		Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateCanPersonalize(m_objOwnerProfile);
		SPUtility.ValidateFormDigest();
		if (!m_bIsNewLink && ID == -1)
		{
			ULS.SendTraceTag(7079131u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Invalid ID of -1 for when committing link for user with RecordId '{0}', PartitionId '{1}'", m_objOwnerProfile.RecordId, PartitionID);
			return;
		}
		using (new SPMonitoredScope(GetType().Name + ".Commit()"))
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_objOwnerProfile.UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			if (m_bIsNewLink)
			{
				sqlCommand.SetCommandText(dbSchema, "QuickLinksAdd");
				sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
				sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				sqlCommand.Parameters.Add("returnVal", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
			}
			else
			{
				sqlCommand.SetCommandText(dbSchema, "QuickLinksEdit");
				sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
				sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				sqlCommand.Parameters.Add("@LinkID", SqlDbType.BigInt).Value = m_nLinkId;
			}
			string text = m_strGroup;
			if (m_GroupType == Microsoft.Office.Server.UserProfiles.PrivacyItemGroupType.BestBet)
			{
				text = string.Empty;
			}
			sqlCommand.Parameters.Add("@RecordId", SqlDbType.BigInt).Value = m_objOwnerProfile.RecordId;
			sqlCommand.Parameters.Add("@Group", SqlDbType.NVarChar, 400).Value = ((m_GroupType == Microsoft.Office.Server.UserProfiles.PrivacyItemGroupType.UserSpecified) ? text : string.Empty);
			sqlCommand.Parameters.Add("@GroupType", SqlDbType.Int).Value = m_GroupType;
			sqlCommand.Parameters.Add("@PolicyId", SqlDbType.UniqueIdentifier).Value = Policy.Id;
			sqlCommand.Parameters.Add("@ItemSecurity", SqlDbType.Int).Value = m_Privacy;
			AddCustomCommitFields(sqlCommand);
			try
			{
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
				m_objOwnerProfile.PrivacyItemLoader.Refresh();
				if (m_bIsNewLink)
				{
					int num = (int)sqlCommand.Parameters["returnVal"].Value;
					if (num == -1)
					{
						throw new PrivacyItemExistsException(StringResourceManager.GetString("Exception_mylinks_cs17"));
					}
					m_nLinkId = num;
					m_bIsNewLink = false;
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1869375340u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error saving link '{0}' for user '{1}': {2}.", m_nLinkId.ToString(CultureInfo.InvariantCulture), m_objOwnerProfile.ID.ToString(), ex);
				throw new PrivacyItemDataException(StringResourceManager.GetString("Exception_mylinks_cs16"));
			}
		}
	}

	internal virtual void CopyToTag()
	{
		SocialTagManager socialTagManager = new SocialTagManager();
		Uri url = new Uri(Url);
		socialTagManager.AddTag(url, new Guid("22222222-2222-2222-2222-222222222222"), Group, Title, PrivacyLevel != Privacy.Public);
	}

	internal void ValidatedGroupType(object value)
	{
		if (!Enum.IsDefined(ValidGroupEnumType, value))
		{
			throw new PrivacyItemInvalidValueException(StringResourceManager.GetString("Exception_mylinks_cs18"));
		}
	}

	internal static string ValidatedString(string strInput, int iMaxLen, bool bIsRequired)
	{
		if (strInput == null)
		{
			strInput = string.Empty;
		}
		strInput = strInput.Trim();
		if (strInput.Length == 0 && bIsRequired)
		{
			throw new PrivacyItemFieldRequiredException(StringResourceManager.GetString("Exception_mylinks_cs19"));
		}
		if (strInput.Length > iMaxLen)
		{
			throw new PrivacyItemInvalidValueException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_mylinks_cs20"), new object[1] { iMaxLen }));
		}
		return strInput;
	}

	internal static string ValidatedUrl(string strInput, PrivacyItem objLink)
	{
		try
		{
			if (objLink != null && !objLink.m_bIsNewLink && !objLink.IsUrlEditable)
			{
				throw new PrivacyItemFieldNotEditableException(StringResourceManager.GetString("Exception_mylinks_cs21"));
			}
			SPFarm.Local.AlternateUrlCollections.SerializeUrlForStorage(strInput);
			string value = ValidatedString(strInput, 2048, objLink?.IsUrlRequired ?? true);
			return string.IsNullOrEmpty(value) ? null : Microsoft.Office.Server.UserProfiles.UserProfileGlobal.ValidatedUrl(value);
		}
		catch (Exception)
		{
			throw new PrivacyItemInvalidValueException(StringResourceManager.GetString("Exception_mylinks_cs22"));
		}
	}

	private string ValidatedUrl(string strInput)
	{
		return ValidatedUrl(strInput, this);
	}

	internal bool IsItemFilteredOutDueToPrivacy(int viewerRights, int requestedPrivacyLevel)
	{
		return IsItemFilteredOutDueToPrivacy(viewerRights, requestedPrivacyLevel, Policy, m_Privacy);
	}

	internal static bool IsItemFilteredOutDueToPrivacy(int viewerRights, int requestedPrivacyLevel, PrivacyPolicyItem policyItem, Privacy privacy)
	{
		Privacy privacy2 = ((!policyItem.UserOverridePrivacy) ? policyItem.DefaultPrivacy : privacy);
		if ((int)privacy2 > requestedPrivacyLevel)
		{
			return true;
		}
		if (((uint)privacy2 & (uint)viewerRights) == 0)
		{
			return true;
		}
		return false;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="policyId"></param>
	protected internal PrivacyPolicyItem GetPrivacyPolicy(Guid policyId)
	{
		return GetPrivacyPolicy(policyId, m_objOwnerProfile);
	}

	internal static PrivacyPolicyItem GetPrivacyPolicy(Guid policyId, UserProfile ownerProfile)
	{
		PrivacyPolicyManager instance = PrivacyPolicyManager.GetInstance(ownerProfile.ProfileManager);
		return (PrivacyPolicyItem)instance[policyId];
	}

	internal static string GetLocalizedGroupNameFromGroupType(Microsoft.Office.Server.UserProfiles.PrivacyItemGroupType groupType)
	{
		return groupType switch
		{
			Microsoft.Office.Server.UserProfiles.PrivacyItemGroupType.General => Microsoft.Office.Server.UserProfiles.QuickLinksConstants.LocString_DefaultGroup, 
			Microsoft.Office.Server.UserProfiles.PrivacyItemGroupType.BestBet => Microsoft.Office.Server.UserProfiles.QuickLinksConstants.LocString_BestBetGroup, 
			Microsoft.Office.Server.UserProfiles.PrivacyItemGroupType.DocumentLibrary => Microsoft.Office.Server.UserProfiles.QuickLinksConstants.LocString_DocLibsGroup, 
			Microsoft.Office.Server.UserProfiles.PrivacyItemGroupType.AssetLibrary => Microsoft.Office.Server.UserProfiles.QuickLinksConstants.LocString_AssetLibsGroup, 
			Microsoft.Office.Server.UserProfiles.PrivacyItemGroupType.ProcessRepository => Microsoft.Office.Server.UserProfiles.QuickLinksConstants.LocString_ProcRepsGroup, 
			Microsoft.Office.Server.UserProfiles.PrivacyItemGroupType.DistributionList => Microsoft.Office.Server.UserProfiles.QuickLinksConstants.LocString_DistributionListsGroup, 
			Microsoft.Office.Server.UserProfiles.PrivacyItemGroupType.SharePointSite => Microsoft.Office.Server.UserProfiles.QuickLinksConstants.LocString_TeamSitesGroup, 
			Microsoft.Office.Server.UserProfiles.PrivacyItemGroupType.Peer => Microsoft.Office.Server.UserProfiles.QuickLinksConstants.LocString_PeersGroup, 
			_ => null, 
		};
	}
}
