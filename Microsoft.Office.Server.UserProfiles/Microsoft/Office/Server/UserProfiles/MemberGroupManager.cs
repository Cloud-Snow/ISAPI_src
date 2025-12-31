using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the member group manager.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class MemberGroupManager : ProfileManagerBase, IEnumerable
{
	private class MemberGroupEnumerator : IEnumerator
	{
		private const int m_nPageSize = 25;

		private MemberGroupManager m_Parent;

		private Queue m_MemberGroupQueue;

		private long m_nCurrentId;

		private bool m_bMoreItemsExist;

		private bool IncludeAllDSGroups;

		private bool deltaImport;

		private object m_objCurrent;

		private Guid PartitionID => m_Parent.PartitionID;

		public object Current => m_objCurrent;

		internal MemberGroupEnumerator(MemberGroupManager parent)
		{
			m_Parent = parent;
			IncludeAllDSGroups = true;
			deltaImport = false;
			m_MemberGroupQueue = new Queue();
			Reset();
		}

		internal MemberGroupEnumerator(MemberGroupManager parent, bool includeAll, bool deltaImport)
		{
			m_Parent = parent;
			IncludeAllDSGroups = includeAll;
			this.deltaImport = deltaImport;
			m_MemberGroupQueue = new Queue();
			Reset();
		}

		public bool MoveNext()
		{
			PopulateQueue();
			if (m_MemberGroupQueue.Count > 0)
			{
				m_objCurrent = m_MemberGroupQueue.Dequeue();
				return true;
			}
			return false;
		}

		public void Reset()
		{
			m_MemberGroupQueue.Clear();
			m_nCurrentId = long.MinValue;
			m_bMoreItemsExist = true;
		}

		private void PopulateQueue()
		{
			checked
			{
				while (m_MemberGroupQueue.Count == 0 && m_bMoreItemsExist)
				{
					using SqlCommand sqlCommand = new SqlCommand();
					string dbSchema;
					SqlSession profileDatabaseSqlSession = m_Parent.m_UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
					sqlCommand.CommandType = CommandType.StoredProcedure;
					sqlCommand.SetCommandText(dbSchema, "membership_enumerateGroups");
					sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
					sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
					sqlCommand.Parameters.Add("@BeginId", SqlDbType.BigInt).Value = m_nCurrentId;
					sqlCommand.Parameters.Add("@EndId", SqlDbType.BigInt).Value = m_nCurrentId + 25;
					sqlCommand.Parameters.Add("@IncludeAllDSGroups", SqlDbType.Bit).Value = IncludeAllDSGroups;
					sqlCommand.Parameters.Add("@DeltaImport", SqlDbType.Bit).Value = deltaImport;
					m_nCurrentId += 26L;
					SqlParameter sqlParameter = sqlCommand.Parameters.Add("@MINID", SqlDbType.BigInt);
					sqlParameter.Direction = ParameterDirection.Output;
					SqlParameter sqlParameter2 = sqlCommand.Parameters.Add("@MAXID", SqlDbType.BigInt);
					sqlParameter2.Direction = ParameterDirection.Output;
					try
					{
						using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
						while (sqlDataReader.Read())
						{
							try
							{
								m_MemberGroupQueue.Enqueue(new MemberGroup(m_Parent.m_UserProfileManager, (long)sqlDataReader["Id"]));
							}
							catch (MemberGroupNotFoundException)
							{
							}
						}
					}
					catch (SqlException ex2)
					{
						ULS.SendTraceTag(1869375095u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error enumerating MemberGroups: {0}.", ex2);
						throw new MembershipException(StringResourceManager.GetString("Exception_MemberGroupManager_cs4"));
					}
					if (sqlParameter.Value == DBNull.Value || sqlParameter2.Value == DBNull.Value)
					{
						m_bMoreItemsExist = false;
					}
					else if (sqlParameter.Value != null && sqlParameter2.Value != null)
					{
						if (m_nCurrentId < (long)sqlParameter.Value)
						{
							m_nCurrentId = (long)sqlParameter.Value;
						}
						if (m_nCurrentId > (long)sqlParameter2.Value)
						{
							m_bMoreItemsExist = false;
						}
					}
				}
			}
		}
	}

	private UserProfileManager m_UserProfileManager;

	/// <summary>Gets an item by using the specified unique identifier (ID).</summary>
	/// <returns>The MemberGroup object that corresponds to the unique identifier that you passed in.</returns>
	/// <param name="id">The unique identifier of a member group.</param>
	public MemberGroup this[long id] => new MemberGroup(m_UserProfileManager, id);

	/// <summary>Gets the total number of member groups.</summary>
	/// <returns>The number of member groups that the member group manager is managing.</returns>
	public override long Count
	{
		get
		{
			if (!m_UserProfileManager.IsProfileAdmin)
			{
				throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_MemberGroupManager_cs1"));
			}
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "membership_getGroupCount");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				sqlDataReader.Read();
				return Convert.ToInt64((int)sqlDataReader[0]);
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1869375094u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error retrieving MemberGroup count from database: {0}.", ex);
				throw new MembershipException(StringResourceManager.GetString("Exception_MemberGroupManager_cs2"));
			}
		}
	}

	internal MemberGroupManager(UserProfileManager profileManager)
		: base(profileManager.UserProfileApplicationProxy, profileManager.PartitionID)
	{
		m_UserProfileManager = profileManager;
	}

	internal MemberGroupManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
		: base(userProfileApplicationProxy, partitionID)
	{
	}

	internal MemberGroupManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, bool ignorePrivacy, bool isWithinProfileSync)
		: base(userProfileApplicationProxy, partitionID, ignorePrivacy, isWithinProfileSync)
	{
	}

	/// <summary>Creates a member group.</summary>
	/// <returns>The MemberGroup object.</returns>
	/// <param name="source">The globally unique identifier (GUID) for the new member group.</param>
	/// <param name="displayName">The display name for the new member group.</param>
	/// <param name="mailNickname">The mail nick name for the new member group.</param>
	/// <param name="description">The description for the new member group.</param>
	/// <param name="url">The URL for the new member group.</param>
	/// <param name="sourceReference">The membership source unique reference for the member group.</param>
	public MemberGroup CreateMemberGroup(Guid source, string displayName, string mailNickname, string description, string url, string sourceReference)
	{
		return CreateMemberGroup(source, 0L, displayName, mailNickname, description, url, sourceReference, null, null, userCreated: true);
	}

	internal MemberGroup CreateMemberGroup(Guid source, long groupType, string displayName, string mailNickname, string description, string url, string sourceReference, string dataSource, byte[] sid, bool userCreated)
	{
		if (!m_UserProfileManager.IsProfileAdmin)
		{
			throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_MemberGroupManager_cs0"));
		}
		return new MemberGroup(m_UserProfileManager, source, groupType, displayName, mailNickname, description, url, sourceReference, sid, userCreated, dataSource);
	}

	/// <summary>Gets a member group by using the <paramref name="source" /> and <paramref name="sourceReference" /> parameters.</summary>
	/// <returns>The MemberGroup object.</returns>
	/// <param name="source">The globally unique identifier (GUID) for the member group.</param>
	/// <param name="sourceReference">The membership source unique reference for the member group.</param>
	public MemberGroup GetMemberGroupBySourceAndSourceReference(Guid source, string sourceReference)
	{
		return new MemberGroup(m_UserProfileManager, source, sourceReference);
	}

	/// <summary>Returns an enumerator that can iterate through the <see cref="T:Microsoft.Office.Server.UserProfiles.MemberGroupManager" /> instance.</summary>
	/// <returns>An IEnumerator interface that is used to iterate through the MemberGroupManager object.</returns>
	public override IEnumerator GetEnumerator()
	{
		return new MemberGroupEnumerator(this);
	}

	[Obsolete("This method will be removed in future relases. Use the default IEnumerable implementation of GetEnumerator which now returns all groups.")]
	public IEnumerator GetEnumerator(bool includeAll, bool deltaImport)
	{
		return new MemberGroupEnumerator(this, includeAll, deltaImport);
	}

	public override ProfileBase GetProfile(long recordId)
	{
		return new MemberGroup(this, m_UserProfileManager, recordId);
	}

	internal override ProfileBase GetSafeProfile(SqlDataReader dr)
	{
		return new MemberGroup(m_UserProfileManager, dr, useGenericColumnNames: false);
	}

	public override void RemoveProfile(ProfileBase profile)
	{
		throw new NotImplementedException();
	}

	internal override ProfileBase CreateProfileWithBulkProperties(long importExportId, string sourceReference, Hashtable properties)
	{
		try
		{
			return GetMemberGroupBySourceAndSourceReference(PrivacyPolicyIdConstants.MembershipsFromDistributionLists, sourceReference);
		}
		catch (MemberGroupNotFoundException)
		{
		}
		return new MemberGroup(m_UserProfileManager);
	}

	public override UserProfileChangeCollection GetChanges()
	{
		throw new NotImplementedException();
	}

	public override UserProfileChangeCollection GetChanges(UserProfileChangeToken changeToken)
	{
		throw new NotImplementedException();
	}

	public override UserProfileChangeCollection GetChanges(ProfileBaseChangeQuery changeQuery)
	{
		throw new NotImplementedException();
	}
}
