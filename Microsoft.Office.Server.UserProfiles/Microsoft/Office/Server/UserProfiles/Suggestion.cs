using System;
using System.Data;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a single suggestion for a user.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class Suggestion
{
	internal const int c_MaxSuggestionLength = 256;

	private long? m_id;

	private long m_userRecordId;

	private double m_weight;

	private string m_suggestion;

	private SuggestionType m_type;

	private SuggestionStatus m_status;

	private SuggestionManager m_suggestionManager;

	private DateTime m_created;

	private Guid PartitionID => m_suggestionManager.PartitionID;

	/// <summary>Gets the record identifier of the user profile at whom this suggestion is targeted.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Int64" />
	/// .</returns>
	public long OwnerRecordId => m_userRecordId;

	/// <summary>Gets the value of this suggestion, typically an account name or a keyword.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string Value => m_suggestion;

	/// <summary>Gets or sets the relative weighting for this suggestion.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Double" />
	/// .</returns>
	public double Weight
	{
		get
		{
			return m_weight;
		}
		set
		{
			if (value < 0.0)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_weight = value;
		}
	}

	/// <summary>Gets the DateTime representing when this suggestion was created.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.DateTime" />
	/// .</returns>
	public DateTime Created => m_created;

	/// <summary>Gets or sets the status of this suggestion.</summary>
	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.UserProfiles.SuggestionStatus" />
	/// .</returns>
	public SuggestionStatus Status
	{
		get
		{
			return m_status;
		}
		set
		{
			m_status = value;
		}
	}

	internal Suggestion(SuggestionManager suggestionManager, long recordId, SuggestionType type, string suggestion, double weight, SuggestionStatus status)
	{
		m_suggestionManager = suggestionManager;
		m_userRecordId = recordId;
		m_suggestion = suggestion;
		m_type = type;
		m_weight = weight;
		m_status = status;
		m_created = DateTime.UtcNow;
		Commit();
	}

	internal Suggestion(SuggestionManager suggestionManager, long recordId, long id, SuggestionType type, string suggestion, double weight, SuggestionStatus status, DateTime created)
	{
		m_id = id;
		m_suggestionManager = suggestionManager;
		m_userRecordId = recordId;
		m_suggestion = suggestion;
		m_type = type;
		m_weight = weight;
		m_status = status;
		m_created = created;
	}

	/// <summary>Saves all changes to the suggestion to the database.</summary>
	public void Commit()
	{
		checked
		{
			using (SqlCommand sqlCommand = new SqlCommand())
			{
				string dbSchema;
				SqlSession profileDatabaseSqlSession = m_suggestionManager.m_userProfile.UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.SetCommandText(dbSchema, "profile_suggestions_update");
				SqlParameter sqlParameter = new SqlParameter("@Id", SqlDbType.BigInt);
				sqlParameter.Direction = ParameterDirection.InputOutput;
				sqlParameter.Value = m_id;
				sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
				sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				sqlCommand.Parameters.Add(sqlParameter);
				sqlCommand.Parameters.Add("@RecordId", SqlDbType.BigInt).Value = m_userRecordId;
				sqlCommand.Parameters.Add("@Type", SqlDbType.TinyInt).Value = (byte)m_type;
				sqlCommand.Parameters.Add("@Status", SqlDbType.TinyInt).Value = (byte)m_status;
				sqlCommand.Parameters.Add("@Suggestion", SqlDbType.NVarChar, 256).Value = Value;
				sqlCommand.Parameters.Add("@Weight", SqlDbType.Float).Value = m_weight;
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
				m_id = (long)sqlParameter.Value;
			}
			m_suggestionManager.ResetArrayCache();
		}
	}

	/// <summary>Deletes this suggestion from the database.</summary>
	public void Delete()
	{
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_suggestionManager.m_userProfile.UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_suggestions_delete");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@Id", SqlDbType.BigInt).Value = m_id;
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		m_suggestionManager.ResetArrayCache();
	}
}
