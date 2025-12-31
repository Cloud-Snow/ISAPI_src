using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Audience;

/// <summary> Represents a collection of audiences for a portal site.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class AudienceCollection : ICollection, IEnumerable
{
	/// <summary>Represents the enumerator for <see cref="T:Microsoft.Office.Server.Audience.Audience" /> objects in the <see cref="T:Microsoft.Office.Server.Audience.AudienceCollection" /> object.</summary>
	[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public class AudienceEnumerator : IEnumerator
	{
		private AudienceCollection m_AudienceCollection;

		private int m_AudienCount;

		private int m_Index;

		/// <summary>Gets the current element in the collection.</summary>
		/// <returns>An object that represents the current element in the collection.</returns>
		public object Current => m_AudienceCollection[m_Index];

		internal AudienceEnumerator(AudienceCollection AudienceCollection)
		{
			m_AudienceCollection = AudienceCollection;
			m_Index = -1;
			m_AudienCount = AudienceCollection.Count;
		}

		/// <summary>Advances the enumerator to the next element of this collection.</summary>
		/// <returns>true if the enumerator is successfully advanced to the next element; false if the enumerator is passed the end of the collection.</returns>
		public bool MoveNext()
		{
			checked
			{
				m_Index++;
				if (m_Index >= m_AudienCount)
				{
					return false;
				}
				return true;
			}
		}

		/// <summary>Sets the enumerator to its initial position, which is before the first element in the collection.</summary>
		public void Reset()
		{
			m_Index = -1;
		}
	}

	private AudienceManager m_AudienceManager;

	private AudienceSiteInfo m_AudienceSiteInfo;

	private bool m_DataLoad;

	private ArrayList m_Audiences;

	private Hashtable m_AudienceIDHash;

	private Hashtable m_AudienceNameHash;

	private DateTime m_LastCompileStartTime;

	private DateTime m_LastCompileFinishTime;

	private DateTime m_LastContentUpdateTime;

	private int m_AudineceChangeSinceCompile;

	private bool m_bCompileInProgress;

	private int m_RuleCompiledSofar;

	private string m_LastError;

	private Guid PartitionID => m_AudienceManager.PartitionID;

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.Audience.Audience" /> object with the specified name from the collection.</summary>
	/// <returns>An object that represents the Audience object from the <see cref="T:Microsoft.Office.Server.Audience.AudienceCollection" /> with the specified name.</returns>
	/// <param name="AudienceName">A string that specifies the name of the Audience object.</param>
	public Audience this[string AudienceName]
	{
		get
		{
			if (AudienceName == null)
			{
				return null;
			}
			if (!m_DataLoad)
			{
				_LoadData();
			}
			string key = Microsoft.Office.Server.Audience.AudienceGlobal.TrimSpace(AudienceName);
			if (m_AudienceNameHash.Contains(key))
			{
				return new Audience(m_AudienceManager, (Microsoft.Office.Server.Audience.AudienceInfo)m_AudienceNameHash[key], m_AudienceSiteInfo);
			}
			throw new AudienceArgumentException(StringResourceManager.GetString("Exception_Audiences_cs4"));
		}
	}

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.Audience.Audience" /> object with the specified index from the collection.</summary>
	/// <returns>An object with the specified index. </returns>
	/// <param name="Index">A 32-bit integer that specifies the index.</param>
	public Audience this[int Index]
	{
		get
		{
			if (!m_DataLoad)
			{
				_LoadData();
			}
			if (Index < m_Audiences.Count)
			{
				return new Audience(m_AudienceManager, (Microsoft.Office.Server.Audience.AudienceInfo)m_Audiences[Index], m_AudienceSiteInfo);
			}
			throw new AudienceArgumentException(StringResourceManager.GetString("Exception_Audiences_cs5"));
		}
	}

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.Audience.Audience" /> object with the specified globally unique identifier (GUID) from the collection.</summary>
	/// <returns>An  object with the specified GUID.</returns>
	/// <param name="AudienceID">A GUID that specifies the required Audience object.</param>
	public Audience this[Guid AudienceID]
	{
		get
		{
			if (!m_DataLoad)
			{
				_LoadData();
			}
			if (m_AudienceIDHash.Contains(AudienceID))
			{
				return new Audience(m_AudienceManager, (Microsoft.Office.Server.Audience.AudienceInfo)m_AudienceIDHash[AudienceID], m_AudienceSiteInfo);
			}
			throw new AudienceArgumentException(StringResourceManager.GetString("Exception_Audiences_cs6"));
		}
	}

	/// <summary>Gets the number of audiences in the collection.</summary>
	/// <returns>A 32-bit integer that represents the number of audiences in the collection.</returns>
	public int Count
	{
		get
		{
			if (!m_DataLoad)
			{
				_LoadData();
			}
			if (m_Audiences == null)
			{
				return 0;
			}
			return m_Audiences.Count;
		}
	}

	/// <summary>Gets a Boolean value indicating whether access to the <see cref="T:Microsoft.Office.Server.Audience.AudienceCollection" /> is synchronized (thread safe).</summary>
	/// <returns>true if the collection is synchronized (thread safe); otherwise, false.</returns>
	public bool IsSynchronized => false;

	/// <summary>Returns the object that can be used to synchronize access to this collection.</summary>
	/// <returns>The SyncRoot object for this collection.</returns>
	public object SyncRoot => m_Audiences.SyncRoot;

	/// <summary>Gets the date and time when the last rules compilation started.</summary>
	/// <returns>An  object that contains the date and time when the last rules compilation started.</returns>
	public DateTime LastCompileStartTime
	{
		get
		{
			if (!m_DataLoad)
			{
				_LoadData();
			}
			return m_LastCompileStartTime;
		}
	}

	/// <summary>Gets the date and time when the last rules compilation completed.</summary>
	/// <returns>An object that contains the date and time of rules compilation.</returns>
	public DateTime LastCompileFinishTime
	{
		get
		{
			if (!m_DataLoad)
			{
				_LoadData();
			}
			return m_LastCompileFinishTime;
		}
	}

	/// <summary>Gets a flag that indicates that audience membership might be out of date.</summary>
	/// <returns>true if the audience membership information might be out of date; otherwise, false.</returns>
	public bool MembershipCouldBeInvalid
	{
		get
		{
			if (!m_DataLoad)
			{
				_LoadData();
			}
			if (m_LastContentUpdateTime > m_LastCompileStartTime)
			{
				return true;
			}
			return false;
		}
	}

	/// <summary>Gets the number of audience rules that changed since the last compilation.</summary>
	/// <returns>A 32-bit integer that represents the number of rules that changed since the last rule compilation.</returns>
	public int AudienceRuleChangeSinceLastCompile
	{
		get
		{
			if (!m_DataLoad)
			{
				_LoadData();
			}
			return m_AudineceChangeSinceCompile;
		}
	}

	/// <summary>Gets a flag that indicates whether rule compilation is in progress.</summary>
	/// <returns>A Boolean flag that indicates whether rule compilation is in progress.</returns>
	public bool CompileInProgress
	{
		get
		{
			if (!m_DataLoad)
			{
				_LoadData();
			}
			return m_bCompileInProgress;
		}
	}

	/// <summary>Contains the progress for <see cref="T:Microsoft.Office.Server.Audience.Audience" /> rule compilation as the number of audiences for which rules are compiled since compilation started.</summary>
	/// <returns>A 32-bit integer that represents the number of audiences for which rules are compiled since compilation started.</returns>
	public int AudienceCompiledSofar
	{
		get
		{
			if (!m_DataLoad)
			{
				_LoadData();
			}
			return m_RuleCompiledSofar;
		}
	}

	/// <summary>Contains the last error to occur during rules compilation.</summary>
	/// <returns>A string that represents the description of the last error to occur during rules compilation.</returns>
	public string LastCompileError
	{
		get
		{
			if (!m_DataLoad)
			{
				_LoadData();
			}
			return m_LastError;
		}
	}

	internal AudienceCollection(AudienceManager manager, AudienceSiteInfo AudienceSiteInfo)
	{
		m_AudienceManager = manager;
		m_AudienceSiteInfo = AudienceSiteInfo;
		_Reset();
	}

	private void _Reset()
	{
		m_DataLoad = false;
		m_Audiences = null;
		m_AudienceIDHash = null;
		m_AudienceNameHash = null;
		m_AudineceChangeSinceCompile = 0;
		m_bCompileInProgress = false;
		m_RuleCompiledSofar = 0;
	}

	private void _LoadData()
	{
		string ownerAccountName = string.Empty;
		string text = null;
		bool flag = true;
		if (m_DataLoad)
		{
			return;
		}
		_LoadOverallStats();
		text = null;
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_AudienceSiteInfo.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceGlobal.ORGLE_GetOrgleList);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@Collation", SqlDbType.NVarChar, 60).Value = Microsoft.Office.Server.Audience.AudienceGlobal.GetCollation(m_AudienceSiteInfo.UserProfileApplicationProxy);
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			while (sqlDataReader.Read())
			{
				AudienceGroupOperation groupOperation = AudienceGroupOperation.AUDIENCE_NOGROUP_OPERATION;
				DateTime lastRuleUpdate = new DateTime(0L);
				DateTime lastPropertyUpdate = new DateTime(0L);
				DateTime lastCompilation = new DateTime(0L);
				DateTime createTime = new DateTime(0L);
				int memberShipCount = 0;
				string lastError = null;
				if (flag)
				{
					m_Audiences = new ArrayList();
					m_AudienceIDHash = new Hashtable(StringComparer.OrdinalIgnoreCase);
					m_AudienceNameHash = new Hashtable(StringComparer.OrdinalIgnoreCase);
					flag = false;
				}
				if (sqlDataReader["GroupType"] != DBNull.Value)
				{
					groupOperation = (AudienceGroupOperation)(short)sqlDataReader["GroupType"];
				}
				if (sqlDataReader["LastRuleUpdate"] != DBNull.Value)
				{
					lastRuleUpdate = (DateTime)sqlDataReader["LastRuleUpdate"];
				}
				if (sqlDataReader["LastPropertyUpdate"] != DBNull.Value)
				{
					lastPropertyUpdate = (DateTime)sqlDataReader["LastPropertyUpdate"];
				}
				if (sqlDataReader["CreateTime"] != DBNull.Value)
				{
					createTime = (DateTime)sqlDataReader["CreateTime"];
				}
				if (sqlDataReader["LastUpdate"] != DBNull.Value)
				{
					lastCompilation = (DateTime)sqlDataReader["LastUpdate"];
				}
				if (sqlDataReader["MembershipCount"] != DBNull.Value)
				{
					memberShipCount = (int)sqlDataReader["MembershipCount"];
				}
				if (sqlDataReader["LocalizedMsg"] != DBNull.Value)
				{
					lastError = (string)sqlDataReader["LocalizedMsg"];
				}
				if (sqlDataReader["OwnerAccountName"] != DBNull.Value)
				{
					ownerAccountName = (string)sqlDataReader["OwnerAccountName"];
				}
				Microsoft.Office.Server.Audience.AudienceInfo value = new Microsoft.Office.Server.Audience.AudienceInfo((Guid)sqlDataReader["OrgleID"], (string)sqlDataReader["OrgleName"], (string)sqlDataReader["OrgleNameDescription"], ownerAccountName, groupOperation, lastRuleUpdate, lastCompilation, memberShipCount, lastError, lastPropertyUpdate, createTime);
				m_Audiences.Add(value);
				m_AudienceIDHash.Add((Guid)sqlDataReader["OrgleID"], value);
				m_AudienceNameHash.Add(((string)sqlDataReader["OrgleName"]).ToLower(CultureInfo.InvariantCulture), value);
			}
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1869313401u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception in Audiences._LoadData(): {0}.", ex);
			text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audiences_cs2"), new object[1] { ex.Number.ToString(NumberFormatInfo.InvariantInfo) });
			throw new AudienceExecutionException(text);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1869313402u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception in Audiences._LoadData(): {0}.", ex2);
			text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audiences_cs3"), new object[1] { ex2.Message });
			throw new AudienceExecutionException(text);
		}
		finally
		{
			if (text != null)
			{
				Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("AudienceOM : " + text, null);
			}
		}
		m_DataLoad = true;
	}

	private void _LoadOverallStats()
	{
		string text = null;
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_AudienceSiteInfo.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceGlobal.ORGLE_GetOverallStats);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			while (sqlDataReader.Read())
			{
				if (sqlDataReader["LastCompileStartTime"] != DBNull.Value)
				{
					m_LastCompileStartTime = DateTime.SpecifyKind((DateTime)sqlDataReader["LastCompileStartTime"], DateTimeKind.Utc);
				}
				if (sqlDataReader["LastCompileFinishTime"] != DBNull.Value)
				{
					m_LastCompileFinishTime = DateTime.SpecifyKind((DateTime)sqlDataReader["LastCompileFinishTime"], DateTimeKind.Utc);
				}
				if (sqlDataReader["LastContentUpdateTime"] != DBNull.Value)
				{
					m_LastContentUpdateTime = DateTime.SpecifyKind((DateTime)sqlDataReader["LastContentUpdateTime"], DateTimeKind.Utc);
				}
				m_AudineceChangeSinceCompile = (int)sqlDataReader["AudienceRuleChangeSinceLastCompile"];
				m_bCompileInProgress = (bool)sqlDataReader["CompileInProgress"];
				m_AudineceChangeSinceCompile = (int)sqlDataReader["AudienceRuleChangeSinceLastCompile"];
				m_RuleCompiledSofar = (int)sqlDataReader["AudienceCompiledSofar"];
				if (sqlDataReader["LastCompileError"] != DBNull.Value)
				{
					m_LastError = (string)sqlDataReader["LastCompileError"];
				}
			}
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1869313399u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception in Audiences._LoadData(): {0}.", ex);
			text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audiences_cs0"), new object[1] { ex.Number.ToString(NumberFormatInfo.InvariantInfo) });
			throw new AudienceExecutionException(text);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1869313400u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception in Audiences._LoadData(): {0}.", ex2);
			text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audiences_cs1"), new object[1] { ex2.Message });
			throw new AudienceExecutionException(text);
		}
		finally
		{
			if (text != null)
			{
				Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("AudienceOM : " + text, null);
			}
		}
	}

	/// <summary>Checks for the existence of an <see cref="T:Microsoft.Office.Server.Audience.Audience" /> object with the specified name.</summary>
	/// <returns>true if the audience exists; otherwise, false.</returns>
	/// <param name="AudienceName">The name for an audience.</param>
	public bool AudienceExist(string AudienceName)
	{
		if (!m_DataLoad)
		{
			_LoadData();
		}
		if (m_AudienceNameHash.Contains(Microsoft.Office.Server.Audience.AudienceGlobal.TrimSpace(AudienceName)))
		{
			return true;
		}
		return false;
	}

	/// <summary>Indicates whether the audience with the specified globally unique identifier (GUID) exists for the current site.</summary>
	/// <returns>true if the audience exists for the current site; otherwise, false.</returns>
	/// <param name="AudienceID">The GUID for an audience.</param>
	public bool AudienceExist(Guid AudienceID)
	{
		if (!m_DataLoad)
		{
			_LoadData();
		}
		if (m_AudienceIDHash.Contains(AudienceID))
		{
			return true;
		}
		return false;
	}

	/// <summary>Copies the elements of the <see cref="T:Microsoft.Office.Server.Audience.AudienceCollection" /> to an array, starting at a specified index.</summary>
	/// <param name="array">A one-dimensional array to which the property elements are copied.</param>
	/// <param name="index">The zero-based index in the array at which copying begins.
	/// </param>
	public void CopyTo(Array array, int index)
	{
		checked
		{
			if (array == null || array.Rank != 1 || Count + index > array.Length)
			{
				throw new ArgumentException(StringResourceManager.GetString("AudiencesInvalidArrayError"), "array");
			}
			for (int i = 0; i < Count; i++)
			{
				array.SetValue(this[i], index + i);
			}
		}
	}

	/// <summary>Creates an instance of the <see cref="T:Microsoft.Office.Server.Audience.Audience" /> object.</summary>
	/// <returns>An instance of Audience with the specified name and description.</returns>
	/// <param name="AudienceName">A string that contains the Audience name.</param>
	/// <param name="AdienceDescription">A string that contains the Audience description.</param>
	public Audience Create(string AudienceName, string AdienceDescription)
	{
		return Create(AudienceName, AdienceDescription, AudienceGroupOperation.AUDIENCE_NOGROUP_OPERATION);
	}

	/// <summary>Creates an instance of the <see cref="T:Microsoft.Office.Server.Audience.Audience" /> object.</summary>
	/// <returns>An instance of Audience with the specified name, description, and AudienceGroupOperation.</returns>
	/// <param name="AudienceName">A string that contains the Audience name.</param>
	/// <param name="AdienceDescription"></param>
	/// <param name="GroupOperation">A member of the <see cref="T:Microsoft.Office.Server.Audience.AudienceGroupOperation" /> enumeration that indicates the allowable group operation for this audience.</param>
	public Audience Create(string AudienceName, string AdienceDescription, AudienceGroupOperation GroupOperation)
	{
		return Create(AudienceName, AdienceDescription, string.Empty, GroupOperation);
	}

	/// <summary>Validates the input parameters and creates an instance of the <see cref="T:Microsoft.Office.Server.Audience.Audience" /> object.</summary>
	/// <returns>An instance of Audience with the specified name, description, owner, and AudienceGroupOperation.</returns>
	/// <param name="AudienceNameOrg">A string that contains the Audience name.</param>
	/// <param name="AudienceDescriptionOrg">A string that contains the Audience description.</param>
	/// <param name="OwnerAccountNameOrg">A string that contains the Audience account name of the Audience owner.</param>
	/// <param name="GroupOperation">A member of the <see cref="T:Microsoft.Office.Server.Audience.AudienceGroupOperation" /> enumeration that indicates the allowable group operation for the new Audience.</param>
	public Audience Create(string AudienceNameOrg, string AudienceDescriptionOrg, string OwnerAccountNameOrg, AudienceGroupOperation GroupOperation)
	{
		SPUtility.ValidateFormDigest();
		Microsoft.Office.Server.Audience.AudienceGlobal.CanAccess(m_AudienceSiteInfo.UserProfileApplicationProxy);
		string text = Microsoft.Office.Server.Audience.AudienceGlobal.VerifyAudienceName(AudienceNameOrg);
		string text2 = Microsoft.Office.Server.Audience.AudienceGlobal.VerifyAudienceDescription(AudienceDescriptionOrg);
		string text3 = Microsoft.Office.Server.Audience.AudienceGlobal.VerifyOwnerAccountName(OwnerAccountNameOrg);
		string text4 = null;
		string text5 = null;
		if (m_DataLoad && m_AudienceNameHash.Contains(text))
		{
			text4 = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audiences_cs7"), new object[1] { text });
			Microsoft.Office.Server.Audience.AudienceJobClass._Log("AudienceOM : " + text4, null);
			throw new AudienceDuplicateNameException(text4);
		}
		int num = -1;
		Microsoft.Office.Server.Audience.AudienceInfo audienceInfo = null;
		DateTime dateTime = new DateTime(0L);
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_AudienceSiteInfo.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceGlobal.ORGLE_AddRemoveOrgleName);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@OrgleName", SqlDbType.NVarChar, 500).Value = text;
			sqlCommand.Parameters.Add("@OrgleDescription", SqlDbType.NVarChar, 1500).Value = text2;
			sqlCommand.Parameters.Add("@OwnerAccountName", SqlDbType.NVarChar, 400).Value = text3;
			sqlCommand.Parameters.Add("@GroupType", SqlDbType.SmallInt).Value = checked((short)GroupOperation);
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			while (sqlDataReader.Read())
			{
				num = (int)sqlDataReader["Error"];
				if (num == 3)
				{
					text5 = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audiences_cs7"), new object[1] { text });
					throw new AudienceDuplicateNameException(text5);
				}
				if (num > 0)
				{
					text4 = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audiences_cs8"), new object[2]
					{
						text,
						num.ToString(NumberFormatInfo.InvariantInfo)
					});
					throw new AudienceExecutionException(text4);
				}
				audienceInfo = new Microsoft.Office.Server.Audience.AudienceInfo((Guid)sqlDataReader["OrgleID"], text, text2, text3, AudienceGroupOperation.AUDIENCE_OR_OPERATION, dateTime, dateTime, 0, null, dateTime, dateTime);
			}
		}
		catch (AudienceDuplicateNameException)
		{
			throw;
		}
		catch (AudienceExecutionException)
		{
			throw;
		}
		catch (SqlException ex3)
		{
			text4 = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audiences_cs9"), new object[2]
			{
				AudienceNameOrg,
				ex3.Number.ToString(NumberFormatInfo.InvariantInfo)
			});
			throw new AudienceExecutionException(text4);
		}
		catch (Exception ex4)
		{
			text4 = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audiences_cs10"), new object[2] { AudienceNameOrg, ex4.Message });
			throw new AudienceExecutionException(text4);
		}
		finally
		{
			if (text4 != null)
			{
				Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("AudienceOM : " + text4, null);
			}
			if (text5 != null)
			{
				Microsoft.Office.Server.Audience.AudienceJobClass._Log("AudienceOM : " + text5, null);
			}
		}
		_Reset();
		return new Audience(m_AudienceManager, audienceInfo, m_AudienceSiteInfo);
	}

	/// <summary>Removes the <see cref="T:Microsoft.Office.Server.Audience.Audience" /> object with the specified globally unique identifier (GUID) from the collection.</summary>
	/// <param name="AudienceGuid">The GUID for an audience.</param>
	public void Remove(Guid AudienceGuid)
	{
		SPUtility.ValidateFormDigest();
		if (object.Equals(AudienceGuid, new Guid(Microsoft.Office.Server.Audience.AudienceGlobal.AUDIENCEGUID_EVERYONE)))
		{
			throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_Audiences_cs11"));
		}
		Microsoft.Office.Server.Audience.AudienceGlobal.CanAccess(m_AudienceSiteInfo.UserProfileApplicationProxy);
		string text = null;
		string text2 = null;
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_AudienceSiteInfo.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceGlobal.ORGLE_RemoveOrgle);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@OrgleID", SqlDbType.UniqueIdentifier).Value = AudienceGuid;
			sqlCommand.Parameters.Add("returnVal", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			int num = (int)sqlCommand.Parameters["returnVal"].Value;
			if (num != 0)
			{
				if (1 == num)
				{
					text2 = string.Concat("The Audience ", AudienceGuid, " that you try to remove doesn't exist in system.");
					Microsoft.Office.Server.Audience.AudienceJobClass._Log("AudienceOM : " + text2, null);
					throw new AudienceNotExistException(text);
				}
				if (2 == num)
				{
					text2 = string.Concat("The Audience ", AudienceGuid, " that you try to remove can't be removed, it is being used.");
					Microsoft.Office.Server.Audience.AudienceJobClass._Log("AudienceOM : " + text2, null);
					throw new AudienceInCompilationException(text);
				}
				text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audiences_cs14"), new object[2]
				{
					AudienceGuid,
					num.ToString(NumberFormatInfo.InvariantInfo)
				});
				Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("AudienceOM : " + text, null);
				throw new AudienceExecutionException(text);
			}
		}
		catch (SqlException ex)
		{
			text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audiences_cs12"), new object[2]
			{
				AudienceGuid,
				ex.Number.ToString(NumberFormatInfo.InvariantInfo)
			});
			throw new AudienceExecutionException(text);
		}
		catch (Exception ex2)
		{
			text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audiences_cs13"), new object[2] { AudienceGuid, ex2.Message });
			throw new AudienceExecutionException(text);
		}
		finally
		{
			if (text != null)
			{
				Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("AudienceOM : " + text, null);
			}
		}
		_Reset();
	}

	/// <summary>Removes the audience with the specified name from the collection.</summary>
	/// <param name="AudienceName">The name for an Audience.</param>
	public void Remove(string AudienceName)
	{
		SPUtility.ValidateFormDigest();
		if (StringSupport.StringCompareInvariantCulture(AudienceName, Microsoft.Office.Server.Audience.AudienceGlobal.AUDIENCENAME_EVERYONE, ignoreCase: true) == 0)
		{
			throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_Audiences_cs11"));
		}
		Microsoft.Office.Server.Audience.AudienceGlobal.CanAccess(m_AudienceSiteInfo.UserProfileApplicationProxy);
		int num = -1;
		string text = null;
		string text2 = null;
		if (AudienceName == null)
		{
			return;
		}
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_AudienceSiteInfo.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceGlobal.ORGLE_AddRemoveOrgleName);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@OrgleName", SqlDbType.NVarChar, 500).Value = AudienceName;
			sqlCommand.Parameters.Add("@OrgleDescription", SqlDbType.NVarChar, 1500).Value = DBNull.Value;
			sqlCommand.Parameters.Add("@OwnerAccountName", SqlDbType.NVarChar, 400).Value = DBNull.Value;
			sqlCommand.Parameters.Add("@bRemove", SqlDbType.Bit).Value = 1;
			using (SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand))
			{
				while (sqlDataReader.Read())
				{
					num = (int)sqlDataReader["Error"];
					if (num != 0)
					{
						break;
					}
				}
			}
			switch (num)
			{
			case 1:
				text2 = "The Audience named " + AudienceName + " that you try to remove doesn't exist in system. ";
				Microsoft.Office.Server.Audience.AudienceJobClass._Log("AudienceOM : " + text2, null);
				throw new AudienceNotExistException(text);
			default:
				if (2 == num)
				{
					text2 = "The Audience " + AudienceName + " that you try to remove can't be removed, it is being used.";
					Microsoft.Office.Server.Audience.AudienceJobClass._Log("AudienceOM : " + text2, null);
					throw new AudienceInCompilationException(text);
				}
				text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audiences_cs17"), new object[2]
				{
					AudienceName,
					num.ToString(NumberFormatInfo.InvariantInfo)
				});
				Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("AudienceOM : " + text, null);
				throw new AudienceExecutionException(text);
			case 0:
				break;
			}
		}
		catch (SqlException ex)
		{
			text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audiences_cs15"), new object[2]
			{
				AudienceName,
				ex.Number.ToString(NumberFormatInfo.InvariantInfo)
			});
			throw new AudienceExecutionException(text);
		}
		catch (Exception ex2)
		{
			text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audiences_cs16"), new object[2] { AudienceName, ex2.Message });
			throw;
		}
		finally
		{
			if (text != null)
			{
				Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("AudienceOM : " + text, null);
			}
		}
		_Reset();
	}

	/// <summary>Returns an enumerator that iterates through the <see cref="T:Microsoft.Office.Server.Audience.AudienceCollection" /> object.</summary>
	/// <returns>A System.Collections.IEnumerator that represents an enumerator that iterates through the collection.</returns>
	public IEnumerator GetEnumerator()
	{
		if (!m_DataLoad)
		{
			_LoadData();
		}
		return new AudienceEnumerator(this);
	}
}
