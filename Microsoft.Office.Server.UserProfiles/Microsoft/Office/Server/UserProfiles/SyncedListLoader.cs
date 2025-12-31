using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Audience;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a synchronized list of personalization sites and global personal site locations.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SyncedListLoader
{
	private ArrayList m_ListItems = new ArrayList();

	private Guid m_listId;

	private bool m_hasFetchedItems;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UserProfileApplicationProxy;

	private Guid m_partitionID;

	[Obsolete("ServerContext  is obsolete.")]
	protected ServerContext m_serverContext;

	public virtual ArrayList Items
	{
		get
		{
			if (!m_hasFetchedItems)
			{
				LoadListItems();
			}
			return m_ListItems;
		}
	}

	internal Microsoft.Office.Server.Administration.UserProfileApplicationProxy UserProfileApplicationProxy => m_UserProfileApplicationProxy;

	internal Guid PartitionID => m_partitionID;

	public virtual ArrayList GetTargetedItems()
	{
		ArrayList arrayList = new ArrayList();
		foreach (ServerLink item in Items)
		{
			if (AudienceManager.IsCurrentUserInAudienceOf(item.TargetTo, showUntargetedAudience: true))
			{
				arrayList.Add(item);
			}
		}
		return arrayList;
	}

	internal SyncedListLoader(SPServiceContext serviceContext, Guid listId)
	{
		if (serviceContext == null)
		{
			throw new ArgumentNullException("serviceContext");
		}
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		Initialize(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext), partitionID, listId);
	}

	internal SyncedListLoader(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, Guid listId)
	{
		Initialize(userProfileApplicationProxy, partitionID, listId);
	}

	private void Initialize(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, Guid listId)
	{
		if (userProfileApplicationProxy == null)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		m_listId = listId;
		m_UserProfileApplicationProxy = userProfileApplicationProxy;
		m_partitionID = partitionID;
	}

	private void LoadListItems()
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(m_partitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetSharedListSync");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_partitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@ListId", SqlDbType.UniqueIdentifier).Value = m_listId;
		try
		{
			using (SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand))
			{
				while (sqlDataReader.Read())
				{
					long itemId = (long)sqlDataReader["ItemId"];
					string safeString = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlDataReader["Title"]);
					string safeString2 = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlDataReader["Url"]);
					string safeString3 = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlDataReader["TargetTo"]);
					long exInt = 0L;
					if (sqlDataReader["Int1"] != DBNull.Value)
					{
						exInt = (long)sqlDataReader["Int1"];
					}
					m_ListItems.Add(GetOneListItem(itemId, safeString, safeString2, exInt, safeString3));
				}
			}
			m_hasFetchedItems = true;
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1869050484u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error loading profile sync list items for list '{0}': {1}.", m_listId.ToString(), ex);
		}
	}

	/// <param name="itemId"></param>
	/// <param name="strTitle"></param>
	/// <param name="uri"></param>
	/// <param name="exInt1"></param>
	/// <param name="strTargetTo"></param>
	protected abstract object GetOneListItem(long itemId, string strTitle, string uri, long exInt1, string strTargetTo);
}
