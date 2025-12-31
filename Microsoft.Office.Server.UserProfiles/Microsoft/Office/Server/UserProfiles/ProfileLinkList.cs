using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Xml;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal abstract class ProfileLinkList
{
	protected const string itemIdField = "ItemId";

	private const string partitionIdField = "PartitionID";

	private const string listIdField = "ListId";

	private const string titleField = "Title";

	private const string descriptionField = "Description";

	private const string imageUrlField = "ImageUrl";

	private const string urlField = "Url";

	private const string targetToField = "TargetTo";

	private const string typeField = "Int1";

	private const string ownerField = "Owner";

	protected DataTable m_Data;

	private Guid m_listId;

	protected bool m_hasFetchedItems;

	internal Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_userProfileApplicationProxy;

	protected Guid m_partitionID;

	internal ProfileLinkList(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, Guid listId)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		if (Guid.Empty == listId)
		{
			throw new ArgumentNullException("listId");
		}
		m_listId = listId;
		m_userProfileApplicationProxy = userProfileApplicationProxy;
		m_partitionID = partitionID;
	}

	internal virtual DataTable GetListData()
	{
		if (!m_hasFetchedItems)
		{
			LoadListItems();
		}
		return m_Data;
	}

	protected void LoadListItems()
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_userProfileApplicationProxy.GetProfileDatabaseSqlSession(m_partitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetSharedListSync");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_partitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@ListId", SqlDbType.UniqueIdentifier).Value = m_listId;
		m_Data = new DataTable();
		m_Data.Locale = CultureInfo.InvariantCulture;
		using SqlDataReader reader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
		m_Data.Load(reader);
		m_hasFetchedItems = true;
	}

	internal virtual Hashtable GetTypeChoices()
	{
		Hashtable hashtable = new Hashtable();
		checked
		{
			hashtable.Add(1L, SPUtility.GetLocalizedString("$Resources:osrvcore,ProfileStore_PublishedLinks_Choice1;", null, (uint)CultureInfo.CurrentUICulture.LCID));
			hashtable.Add(4L, SPUtility.GetLocalizedString("$Resources:osrvcore,ProfileStore_PublishedLinks_Choice2;", null, (uint)CultureInfo.CurrentUICulture.LCID));
			hashtable.Add(16777216L, SPUtility.GetLocalizedString("$Resources:osrvcore,ProfileStore_PublishedLinks_Choice3;", null, (uint)CultureInfo.CurrentUICulture.LCID));
			hashtable.Add(8L, SPUtility.GetLocalizedString("$Resources:osrvcore,ProfileStore_PublishedLinks_Choice4;", null, (uint)CultureInfo.CurrentUICulture.LCID));
			hashtable.Add(33554432L, SPUtility.GetLocalizedString("$Resources:osrvcore,ProfileStore_PublishedLinks_Choice5;", null, (uint)CultureInfo.CurrentUICulture.LCID));
			hashtable.Add(1152921504640401408L, SPUtility.GetLocalizedString("$Resources:osrvcore,ProfileStore_PublishedLinks_Choice5_and_a_half;", null, (uint)CultureInfo.CurrentUICulture.LCID));
			hashtable.Add(67108864L, SPUtility.GetLocalizedString("$Resources:osrvcore,ProfileStore_PublishedLinks_Choice6;", null, (uint)CultureInfo.CurrentUICulture.LCID));
			hashtable.Add(134217728L, SPUtility.GetLocalizedString("$Resources:osrvcore,ProfileStore_PublishedLinks_Choice7;", null, (uint)CultureInfo.CurrentUICulture.LCID));
			hashtable.Add(1152921504875282432L, SPUtility.GetLocalizedString("$Resources:osrvcore,ProfileStore_PublishedLinks_Choice8;", null, (uint)CultureInfo.CurrentUICulture.LCID));
			hashtable.Add(1152921505143717888L, SPUtility.GetLocalizedString("$Resources:osrvcore,ProfileStore_PublishedLinks_Choice9;", null, (uint)CultureInfo.CurrentUICulture.LCID));
			return hashtable;
		}
	}

	internal virtual void AddListData(string url, string title, string description, string imageUrl, string owner, string targetTo, long type)
	{
		if (!m_hasFetchedItems)
		{
			LoadListItems();
		}
		long num = 0L;
		foreach (DataRow row in m_Data.Rows)
		{
			long num2 = (long)row["ItemId"];
			if (num2 > num)
			{
				num = num2;
			}
		}
		long num3 = checked(num + 1);
		DataRow dataRow2 = m_Data.NewRow();
		dataRow2["PartitionID"] = m_partitionID;
		dataRow2["ListId"] = m_listId;
		dataRow2["ItemId"] = num3;
		dataRow2["Title"] = title;
		dataRow2["Description"] = description;
		dataRow2["ImageUrl"] = imageUrl;
		dataRow2["Url"] = url;
		dataRow2["Owner"] = owner;
		dataRow2["TargetTo"] = targetTo;
		dataRow2["Int1"] = type;
		m_Data.Rows.Add(dataRow2);
		WriteListData();
	}

	internal void UpdateListData(long itemId, string url, string title, string description, string imageUrl, string owner, string targetTo, long type)
	{
		if (!m_hasFetchedItems)
		{
			LoadListItems();
		}
		foreach (DataRow row in m_Data.Rows)
		{
			if ((long)row["ItemId"] == itemId)
			{
				row["Title"] = title;
				row["Description"] = description;
				row["ImageUrl"] = imageUrl;
				row["Url"] = url;
				row["Owner"] = owner;
				row["TargetTo"] = targetTo;
				row["Int1"] = type;
				break;
			}
		}
		WriteListData();
	}

	internal void DeleteListData(long[] itemIds)
	{
		if (!m_hasFetchedItems)
		{
			LoadListItems();
		}
		foreach (long num in itemIds)
		{
			foreach (DataRow row in m_Data.Rows)
			{
				if ((long)row["ItemId"] == num)
				{
					m_Data.Rows.Remove(row);
					break;
				}
			}
		}
		WriteListData();
	}

	private void WriteListData()
	{
		StringBuilder stringBuilder = null;
		stringBuilder = new StringBuilder(checked(m_Data.Rows.Count * 256));
		XmlTextWriter xmlTextWriter = new XmlTextWriter(new StringWriter(stringBuilder, CultureInfo.InvariantCulture));
		xmlTextWriter.Formatting = Formatting.Indented;
		xmlTextWriter.WriteStartDocument();
		xmlTextWriter.WriteStartElement("List");
		foreach (DataRow row in m_Data.Rows)
		{
			xmlTextWriter.WriteStartElement("Item");
			xmlTextWriter.WriteAttributeString("ItemId", row["ItemId"].ToString());
			xmlTextWriter.WriteAttributeString("Title", row["Title"].ToString());
			xmlTextWriter.WriteAttributeString("Description", row["Description"].ToString());
			xmlTextWriter.WriteAttributeString("ImageUrl", row["ImageUrl"].ToString());
			xmlTextWriter.WriteAttributeString("Url", row["Url"].ToString());
			xmlTextWriter.WriteAttributeString("Owner", row["Owner"].ToString());
			xmlTextWriter.WriteAttributeString("TargetTo", row["TargetTo"].ToString());
			xmlTextWriter.WriteAttributeString("Int1", row["Int1"].ToString());
			xmlTextWriter.WriteEndElement();
		}
		xmlTextWriter.WriteEndElement();
		xmlTextWriter.WriteEndDocument();
		if (stringBuilder != null)
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_userProfileApplicationProxy.GetProfileDatabaseSqlSession(m_partitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_UpdateSharedListSync");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_partitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@ListId", SqlDbType.UniqueIdentifier).Value = m_listId;
			sqlCommand.Parameters.Add("@ItemsXml", SqlDbType.Xml).Value = stringBuilder.ToString();
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy.IncrementDataCacheVersion(m_userProfileApplicationProxy, m_partitionID);
	}
}
