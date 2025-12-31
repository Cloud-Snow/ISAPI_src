using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Defines a profile subtype.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ProfileSubtype
{
	private const int MaxLengthProfileName = 250;

	private const int MaxLengthProfileDisplayName = 400;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UserProfileApplicationProxy;

	private Guid m_partitionID;

	private ProfileType m_ProfileTypeID;

	private int m_ProfileSubtypeID;

	private string m_ProfileName;

	private string m_ProfileDisplayName;

	private ProfileSubtypePropertyManager m_Properties;

	private ProfilePropertyManager PropertyManager => ProfilePropertyManager.Get(m_UserProfileApplicationProxy, m_partitionID);

	/// <summary>Gets the name of this profile subtype.</summary>
	public string Name => m_ProfileName;

	/// <summary>Gets or sets the display name of this profile subtype.</summary>
	public string DisplayName
	{
		get
		{
			return m_ProfileDisplayName;
		}
		set
		{
			Update(value);
			m_ProfileDisplayName = value;
		}
	}

	public ProfileType ProfileType => m_ProfileTypeID;

	/// <summary>Gets the identifier for this profile subtype.</summary>
	public int SubtypeID => m_ProfileSubtypeID;

	/// <summary>Gets the properties, not including section properties, associated with this profile subtype.</summary>
	public ProfileSubtypePropertyManager Properties => m_Properties;

	/// <summary>Gets the properties, including section properties, associated with this profile subtype.</summary>
	public ArrayList PropertiesWithSection => m_Properties.PropertiesWithSection;

	internal ProfileSubtype(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, IDataRecord record)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		m_UserProfileApplicationProxy = userProfileApplicationProxy;
		m_partitionID = partitionID;
		m_ProfileTypeID = (ProfileType)(short)record["ProfileTypeID"];
		m_ProfileSubtypeID = (int)record["ProfileSubtypeID"];
		m_ProfileName = (string)record["ProfileName"];
		m_ProfileDisplayName = ((record["ProfileDisplayName"] is DBNull) ? string.Empty : ((string)record["ProfileDisplayName"]));
		m_Properties = PropertyManager.GetProfileSubtypeProperties(m_ProfileName);
	}

	internal ProfileSubtype(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, ProfileType typeID, string name, string displayName)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		m_UserProfileApplicationProxy = userProfileApplicationProxy;
		m_partitionID = partitionID;
		m_ProfileTypeID = typeID;
		m_ProfileName = ((name.Length > 250) ? name.Substring(0, 250) : name);
		m_ProfileDisplayName = ((displayName.Length > 400) ? displayName.Substring(0, 400) : displayName);
		if (typeID == ProfileType.Group)
		{
			m_ProfileSubtypeID = 3;
			return;
		}
		m_ProfileSubtypeID = -1;
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(m_partitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_AddProfile");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_partitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@ProfileName", SqlDbType.NVarChar, 250).Value = m_ProfileName;
		sqlCommand.Parameters.Add("@ProfileDisplayName", SqlDbType.NVarChar, 400).Value = m_ProfileDisplayName;
		sqlCommand.Parameters.Add("@ProfileTypeID", SqlDbType.SmallInt).Value = m_ProfileTypeID;
		sqlCommand.Parameters.Add("@ProfileSubtypeID", SqlDbType.Int).Direction = ParameterDirection.Output;
		sqlCommand.Parameters.Add("@Error", SqlDbType.Int).Direction = ParameterDirection.Output;
		profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		if ((int)sqlCommand.Parameters["@Error"].Value == 0)
		{
			m_ProfileSubtypeID = (int)sqlCommand.Parameters["@ProfileSubtypeID"].Value;
			m_Properties = PropertyManager.GetProfileSubtypeProperties(m_ProfileName);
			return;
		}
		throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfile_Cannot_Create_ProfileSubtype"));
	}

	private void Update(string displayName)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(m_partitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_UpdateProfileSubtype");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_partitionID;
		sqlCommand.Parameters.Add("@ProfileName", SqlDbType.NVarChar, 250).Value = m_ProfileName;
		sqlCommand.Parameters.Add("@ProfileDisplayName", SqlDbType.NVarChar, 400).Value = displayName;
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException)
		{
			throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfile_Cannot_Update_ProfileSubtype"));
		}
	}

	/// <summary>Deletes this profile subtype from the user profile database.</summary>
	public void Delete()
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(m_partitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_RemoveProfile");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_partitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@ProfileName", SqlDbType.NVarChar, 250).Value = m_ProfileName;
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException)
		{
			throw new UserProfileException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfile_Cannot_Delete_ProfileSubtype"), new object[1] { m_ProfileName }));
		}
		m_UserProfileApplicationProxy = null;
		m_partitionID = Guid.Empty;
		m_ProfileTypeID = (ProfileType)(-1);
		m_ProfileSubtypeID = -1;
		m_ProfileName = null;
		m_ProfileDisplayName = null;
		m_Properties = null;
	}
}
