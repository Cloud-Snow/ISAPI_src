using System;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Provides methods and properties to add, delete, retrieve, set, change, and manage a privacy policy item.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PrivacyPolicyItem : IPrivacyPolicyItem
{
	private PrivacyPolicyManager m_Parent;

	private Guid m_Id = Guid.Empty;

	private string m_strDisplayName;

	private string m_strGroup;

	private Privacy m_DefaultPrivacy;

	private PrivacyPolicy m_Policy;

	private bool m_bCanUserOverridePrivacy;

	private bool m_bFilterPrivacyItems;

	/// <summary>Gets the globally unique identifier (GUID) of the privacy policy item.</summary>
	/// <returns>The GUID of the privacy policy item.</returns>
	public Guid Id => m_Id;

	/// <summary>Returns a Boolean value that specifies whether a privacy policy item is allowed to be overridden.</summary>
	/// <returns>If a privacy policy item is allowed to be overridden, true; otherwise false.</returns>
	public bool AllowPolicyOverride => true;

	/// <summary>Returns a Boolean value that specifies whether a user can change the privacy level to a level that is different than the default privacy policy level.</summary>
	/// <returns>If a user can change the privacy level to a level that is different than the default privacy policy level, true; otherwise, false.</returns>
	public bool UserOverridePrivacy
	{
		get
		{
			return m_bCanUserOverridePrivacy;
		}
		set
		{
			Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsAdmin(m_Parent.UserProfileApplicationProxy);
			m_bCanUserOverridePrivacy = value;
		}
	}

	/// <summary>Gets and sets the display name of the privacy policy item.</summary>
	/// <returns>The display name of the privacy policy item.</returns>
	public string DisplayName
	{
		get
		{
			return m_strDisplayName;
		}
		set
		{
			Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsAdmin(m_Parent.UserProfileApplicationProxy);
			if (value != null && value.Length > 256)
			{
				throw new PropertyInvalidValueException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfileGlobal_cs24"), new object[1] { "DisplayName" }));
			}
			m_strDisplayName = value;
		}
	}

	/// <summary>Gets and sets the group for the privacy policy item.</summary>
	/// <returns>The group for the privacy policy item.</returns>
	public string Group
	{
		get
		{
			return m_strGroup;
		}
		set
		{
			Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsAdmin(m_Parent.UserProfileApplicationProxy);
			if (value != null && value.Length > 256)
			{
				throw new PropertyInvalidValueException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfileGlobal_cs24"), new object[1] { "Group" }));
			}
			m_strGroup = value;
		}
	}

	/// <summary>Gets and sets the default privacy policy for the privacy policy item.</summary>
	/// <returns>The default privacy policy for the privacy policy item.</returns>
	public Privacy DefaultPrivacy
	{
		get
		{
			return m_DefaultPrivacy;
		}
		set
		{
			Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsAdmin(m_Parent.UserProfileApplicationProxy);
			m_DefaultPrivacy = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.ValidatedPrivacy(value);
		}
	}

	/// <summary>Gets or sets the privacy policy.</summary>
	/// <returns>The privacy policy.</returns>
	public PrivacyPolicy PrivacyPolicy
	{
		get
		{
			return m_Policy;
		}
		set
		{
			Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsAdmin(m_Parent.UserProfileApplicationProxy);
			m_Policy = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.ValidatedPrivacyPolicy(value);
		}
	}

	/// <summary>Gets the parent of the privacy policy item.</summary>
	/// <returns>The parent of the privacy policy item.</returns>
	public object Parent => m_Parent;

	/// <summary>Returns a Boolean value that specifies whether privacy policy items can be filtered.</summary>
	/// <returns>If privacy policy items can be filtered, true; otherwise, false.</returns>
	public bool FilterPrivacyItems => m_bFilterPrivacyItems;

	internal PrivacyPolicyItem(PrivacyPolicyManager parent, SqlDataReader dataReader)
	{
		try
		{
			m_Parent = parent;
			m_Id = (Guid)dataReader["Id"];
			m_strGroup = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(dataReader["GroupName"]);
			m_strDisplayName = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(dataReader["DisplayName"]);
			m_Policy = (PrivacyPolicy)dataReader["Policy"];
			m_DefaultPrivacy = (Privacy)dataReader["DefaultItemSecurity"];
			m_bCanUserOverridePrivacy = (bool)dataReader["IsItemSecurityOverridable"];
			m_bFilterPrivacyItems = (bool)dataReader["FilterPrivacyItems"];
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869049199u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error loading privacy policy item '{0}': {1}.", m_Id.ToString(), ex);
			throw new PrivacyPolicyException(StringResourceManager.GetString("Exception_PrivacyPolicy_cs0"));
		}
	}

	/// <summary>Deletes the privacy policy item.</summary>
	public void Delete()
	{
		Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsAdmin(m_Parent.UserProfileApplicationProxy);
		SPUtility.ValidateFormDigest();
		FieldInfo[] fields = typeof(PrivacyPolicyIdConstants).GetFields(BindingFlags.Static | BindingFlags.Public);
		FieldInfo[] array = fields;
		foreach (FieldInfo fieldInfo in array)
		{
			if (m_Id == (Guid)fieldInfo.GetValue(null))
			{
				throw new PrivacyPolicyException(StringResourceManager.GetString("Exception_PrivacyPolicy_cs1"));
			}
		}
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_Parent.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(m_Parent.PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "privacy_deletePolicy");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_Parent.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@Id", SqlDbType.UniqueIdentifier).Value = m_Id;
			try
			{
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1869049200u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error deleting privacy policy item '{0}': {1}.", m_Id.ToString(), ex);
				throw new PrivacyPolicyException(StringResourceManager.GetString("Exception_PrivacyPolicy_cs2"));
			}
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy.IncrementDataCacheVersion(m_Parent.UserProfileApplicationProxy, m_Parent.PartitionID);
	}

	/// <summary>Commits changes made to a privacy policy item.</summary>
	public void Commit()
	{
		Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsAdmin(m_Parent.UserProfileApplicationProxy);
		SPUtility.ValidateFormDigest();
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_Parent.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(m_Parent.PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "privacy_updatePolicy");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_Parent.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@DisplayName", SqlDbType.NVarChar, 256).Value = m_strDisplayName;
			sqlCommand.Parameters.Add("@GroupName", SqlDbType.NVarChar, 256).Value = m_strGroup;
			sqlCommand.Parameters.Add("@Policy", SqlDbType.Int).Value = (int)m_Policy;
			sqlCommand.Parameters.Add("@DefaultItemSecurity", SqlDbType.Int).Value = (int)m_DefaultPrivacy;
			sqlCommand.Parameters.Add("@IsItemSecurityOverridable", SqlDbType.Bit).Value = m_bCanUserOverridePrivacy;
			if (m_Id != Guid.Empty)
			{
				sqlCommand.Parameters.Add("@Id", SqlDbType.UniqueIdentifier).Value = m_Id;
			}
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@NewId", SqlDbType.UniqueIdentifier);
			sqlParameter.Direction = ParameterDirection.Output;
			try
			{
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1869049201u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error loading privacy policy item: {0}.", ex);
				throw new PrivacyPolicyException(StringResourceManager.GetString("Exception_PrivacyPolicy_cs3"));
			}
			if (m_Id == Guid.Empty)
			{
				m_Id = (Guid)sqlParameter.Value;
			}
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy.IncrementDataCacheVersion(m_Parent.UserProfileApplicationProxy, m_Parent.PartitionID);
	}
}
