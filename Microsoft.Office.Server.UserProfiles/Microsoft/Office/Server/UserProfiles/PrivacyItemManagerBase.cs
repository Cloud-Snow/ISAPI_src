using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using System.Threading;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Provides methods and properties to add, delete, retrieve, set, change, and manage an item that is a privacy item.</summary>
/// <typeparam name="T"></typeparam>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public abstract class PrivacyItemManagerBase<T> where T : PrivacyItem
{
	protected internal UserProfile m_objOwnerProfile;

	private Microsoft.Office.Server.UserProfiles.InternalQueryType m_queryType;

	protected internal Guid PartitionID => m_objOwnerProfile.PartitionID;

	/// <param name="itemId"></param>
	public T this[long itemId]
	{
		get
		{
			T[] items = GetItems();
			for (int i = 0; i < items.Length; i++)
			{
				T result = items[i];
				if (result.ID == itemId)
				{
					return result;
				}
			}
			throw new PrivacyItemNotFoundException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_mylinks_cs1"), new object[1] { itemId.ToString(CultureInfo.InvariantCulture) }));
		}
	}

	public abstract PrivacyPolicyItem DefaultPolicy { get; }

	internal bool HasRightsToPrivacy
	{
		get
		{
			if (!m_objOwnerProfile.IsSelf && !m_objOwnerProfile.ProfileManager.IsProfileAdmin)
			{
				if (m_queryType != Microsoft.Office.Server.UserProfiles.InternalQueryType.Memberships)
				{
					return !DefaultPolicy.FilterPrivacyItems;
				}
				return false;
			}
			return true;
		}
	}

	internal PrivacyItemManagerBase(UserProfile objProfile, Microsoft.Office.Server.UserProfiles.InternalQueryType queryType)
	{
		if (objProfile == null)
		{
			throw new ArgumentNullException("objProfile");
		}
		m_objOwnerProfile = objProfile;
		m_queryType = queryType;
	}

	public DataSet GetDataSet()
	{
		return GetDataSet(Privacy.Private);
	}

	/// <param name="privacyLevel"></param>
	public DataSet GetDataSet(Privacy privacyLevel)
	{
		return GetDataSet(privacyLevel, null);
	}

	internal DataSet GetDataSet(Privacy privacyLevel, Comparison<T> sortOperator)
	{
		Microsoft.Office.Server.UserProfiles.UserProfileGlobal.ValidatedPrivacyArgument(privacyLevel);
		DataSet dataSet = new DataSet();
		dataSet.Locale = Thread.CurrentThread.CurrentCulture;
		DataTable dataTable = dataSet.Tables.Add("QuickLinks");
		dataTable.Columns.Add("UserID", typeof(Guid));
		dataTable.Columns.Add("LinkID", typeof(int));
		dataTable.Columns.Add("PageURL", typeof(string));
		dataTable.Columns.Add("Title", typeof(string));
		dataTable.Columns.Add("Group", typeof(string));
		dataTable.Columns.Add("PolicyId", typeof(Guid));
		dataTable.Columns.Add("ItemSecurity", typeof(int));
		dataTable.Columns.Add("Privacy");
		ModifyDataTable(dataTable);
		try
		{
			bool hasRightsToPrivacy = HasRightsToPrivacy;
			T[] items = GetItems(privacyLevel, sortOperator);
			for (int i = 0; i < items.Length; i++)
			{
				T privacyItem = items[i];
				DataRow dataRow = dataTable.NewRow();
				dataRow["UserID"] = m_objOwnerProfile.ID;
				dataRow["LinkID"] = privacyItem.ID;
				dataRow["PageURL"] = privacyItem.Url;
				dataRow["Title"] = privacyItem.Title;
				dataRow["Group"] = privacyItem.Group;
				dataRow["PolicyId"] = privacyItem.Policy.Id;
				if (hasRightsToPrivacy)
				{
					dataRow["ItemSecurity"] = privacyItem.PrivacyLevel;
					if (SPUtility.IsCompatibilityLevel15Up)
					{
						dataRow["Privacy"] = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetPublicOrPrivateLocalizedString(privacyItem.PrivacyLevel);
					}
					else
					{
						dataRow["Privacy"] = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetPrivacyLocalizedString(privacyItem.PrivacyLevel);
					}
				}
				ModifyDataRow(dataRow, privacyItem);
				dataTable.Rows.Add(dataRow);
			}
			return dataSet;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869375330u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error loading {0} dataset for user '{1}': {2}.", m_queryType.ToString(), m_objOwnerProfile.ID.ToString(), ex);
			throw new PrivacyItemDataException(StringResourceManager.GetString("Exception_mylinks_cs0"));
		}
	}

	/// <param name="dataRow"></param>
	/// <param name="privacyItem"></param>
	protected internal virtual void ModifyDataRow(DataRow dataRow, T privacyItem)
	{
	}

	/// <param name="dataTable"></param>
	protected internal virtual void ModifyDataTable(DataTable dataTable)
	{
	}

	public virtual T[] GetItems()
	{
		return GetItems(Privacy.Private);
	}

	/// <param name="privacyLevel"></param>
	public T[] GetItems(Privacy privacyLevel)
	{
		return GetItems(privacyLevel, null);
	}

	/// <param name="privacyLevel"></param>
	/// <param name="sortOperator"></param>
	protected internal T[] GetItems(Privacy privacyLevel, Comparison<T> sortOperator)
	{
		Microsoft.Office.Server.UserProfiles.UserProfileGlobal.ValidatedPrivacyArgument(privacyLevel);
		if (privacyLevel != Privacy.Private)
		{
			Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForRead(m_objOwnerProfile);
		}
		Microsoft.Office.Server.UserProfiles.PrivacyItemLoader privacyItemLoader = m_objOwnerProfile.PrivacyItemLoader;
		T[] itemsFromPrivacyItemLoader = GetItemsFromPrivacyItemLoader(privacyItemLoader, privacyLevel);
		if (sortOperator != null)
		{
			Array.Sort(itemsFromPrivacyItemLoader, sortOperator);
		}
		return itemsFromPrivacyItemLoader;
	}

	internal static int CompareByGroupAndTitle(T item1, T item2)
	{
		int num = string.Compare(item1.Group, item2.Group, ignoreCase: true, Thread.CurrentThread.CurrentCulture);
		if (num != 0)
		{
			return num;
		}
		return string.Compare(item1.m_strTitle, item2.m_strTitle, ignoreCase: true, Thread.CurrentThread.CurrentCulture);
	}

	internal List<T> MergeJoin(T[] dataset1, T[] dataset2)
	{
		Hashtable hashtable = new Hashtable();
		foreach (T item in dataset1)
		{
			hashtable.Add(RepresentedObjectUniqueIdentifier(item), null);
		}
		List<T> list = new List<T>();
		foreach (T item2 in dataset2)
		{
			if (hashtable.ContainsKey(RepresentedObjectUniqueIdentifier(item2)))
			{
				list.Add(item2);
			}
		}
		return list;
	}

	/// <param name="item"></param>
	protected internal virtual object RepresentedObjectUniqueIdentifier(T item)
	{
		return null;
	}

	/// <param name="item1"></param>
	/// <param name="item2"></param>
	protected internal virtual bool RepresentedObjectEquals(T item1, T item2)
	{
		return false;
	}

	internal abstract T[] GetItemsFromPrivacyItemLoader(Microsoft.Office.Server.UserProfiles.PrivacyItemLoader privacyItemLoader, Privacy privacyLevel);

	public virtual StringCollection GetGroupList()
	{
		Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForRead(m_objOwnerProfile);
		StringCollection stringCollection = new StringCollection();
		stringCollection.Add(Microsoft.Office.Server.UserProfiles.QuickLinksConstants.LocString_DefaultGroup);
		return stringCollection;
	}

	/// <param name="strCollection"></param>
	protected internal void AppendUniqueGroupList(StringCollection strCollection)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_objOwnerProfile.UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "QuickLinksRetrieveGroupList");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@RecordId", SqlDbType.BigInt).Value = m_objOwnerProfile.RecordId;
		if (m_queryType == Microsoft.Office.Server.UserProfiles.InternalQueryType.Memberships)
		{
			sqlCommand.Parameters.Add("@PolicyId", SqlDbType.UniqueIdentifier).Value = PrivacyPolicyIdConstants.MembershipsFromDistributionLists;
		}
		else
		{
			sqlCommand.Parameters.Add("@PolicyId", SqlDbType.UniqueIdentifier).Value = DefaultPolicy.Id;
		}
		try
		{
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand, CommandBehavior.CloseConnection);
			while (sqlDataReader.Read())
			{
				string value = sqlDataReader.GetString(0);
				if (!strCollection.Contains(value))
				{
					strCollection.Add(value);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869375331u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error getting link group list for user '{0}': {1}.", m_objOwnerProfile.ID.ToString(), ex);
			throw new PrivacyItemDataException(StringResourceManager.GetString("Exception_mylinks_cs2"));
		}
	}

	public void DeleteAll()
	{
		if (m_queryType == Microsoft.Office.Server.UserProfiles.InternalQueryType.Memberships)
		{
			Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsAdmin(m_objOwnerProfile.ProfileManager.UserProfileApplicationProxy);
		}
		else
		{
			Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForWrite(m_objOwnerProfile);
		}
		SPUtility.ValidateFormDigest();
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_objOwnerProfile.UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "QuickLinksDeleteUser");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@RecordId", SqlDbType.BigInt).Value = m_objOwnerProfile.RecordId;
		sqlCommand.Parameters.Add("@PolicyId", SqlDbType.UniqueIdentifier).Value = ((m_queryType == Microsoft.Office.Server.UserProfiles.InternalQueryType.Memberships) ? PrivacyPolicyIdConstants.MembershipsFromDistributionLists : DefaultPolicy.Id);
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			m_objOwnerProfile.PrivacyItemLoader.Refresh();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869375332u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error deleting all items for user '{0}': {1}.", m_objOwnerProfile.ID.ToString(), ex);
			throw new PrivacyItemDataException(StringResourceManager.GetString("Exception_mylinks_cs3"));
		}
	}
}
