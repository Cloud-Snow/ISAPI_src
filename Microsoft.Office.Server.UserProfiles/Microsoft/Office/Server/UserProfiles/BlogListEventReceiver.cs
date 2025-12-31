using System;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Xml;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class BlogListEventReceiver : SPItemEventReceiver
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void ItemAdded(SPItemEventProperties properties)
	{
		UpdateItem(properties, fItemAdd: true);
		base.ItemAdded(properties);
	}

	private static void UpdateItem(SPItemEventProperties properties, bool fItemAdd)
	{
		if (properties == null)
		{
			return;
		}
		using SPSite sPSite = new SPSite(properties.SiteId);
		if (sPSite.CompatibilityLevel >= 15)
		{
			return;
		}
		SPServiceContext context = SPServiceContext.GetContext(sPSite);
		UserProfileManager userProfileManager = new UserProfileManager(context);
		UserProfile userProfile = userProfileManager.GetUserProfile(sPSite.Owner.LoginName);
		SPItemEventDataCollection afterProperties = properties.AfterProperties;
		SPItemEventDataCollection beforeProperties = properties.BeforeProperties;
		if (afterProperties == null)
		{
			return;
		}
		string text = (string)afterProperties["_ModerationStatus"];
		SPModerationStatusType status = properties.ListItem.ModerationInformation.Status;
		_ = (string)beforeProperties["_ModerationStatus"];
		Guid gWebId = new Guid(sPSite.RootWeb.Properties["urn:schemas-microsoft-com:sharepoint:portal:profile:BlogWebId"]);
		using SPWeb sPWeb = sPSite.OpenWeb(gWebId);
		SPList sPList = sPWeb.Lists[properties.ListId];
		string title = sPList.GetItemById(properties.ListItemId).Title;
		string text2 = (string)afterProperties["Title"];
		if (string.IsNullOrEmpty(text2))
		{
			text2 = title;
		}
		string permaLink = GetPermaLink(sPList, properties.ListItemId);
		if (string.IsNullOrEmpty(text))
		{
			return;
		}
		switch (int.Parse(text, CultureInfo.InvariantCulture))
		{
		case 0:
			if (fItemAdd || status != SPModerationStatusType.Approved)
			{
				if (sPSite.Owner.LoginName.Equals(properties.UserLoginName, StringComparison.OrdinalIgnoreCase))
				{
					userProfile.CreateUserProfileChangeUnValidated(ChangeTypes.Add, ObjectTypes.WebLog, MakeXml(text2, permaLink), Privacy.Public);
				}
			}
			else if (!title.Equals(text2, StringComparison.OrdinalIgnoreCase))
			{
				userProfile.UpdateUserProfileChange(ChangeTypes.Modify, ObjectTypes.WebLog, MakeXml(text2, permaLink), MakeXml(text2, permaLink));
			}
			break;
		case 2:
			RemoveEntry(userProfileManager.UserProfileApplicationProxy, userProfileManager.PartitionID, userProfile.RecordId, title, permaLink);
			break;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void ItemUpdating(SPItemEventProperties properties)
	{
		UpdateItem(properties, fItemAdd: false);
		base.ItemUpdating(properties);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void ItemDeleting(SPItemEventProperties properties)
	{
		if (properties == null)
		{
			return;
		}
		using (SPSite sPSite = new SPSite(properties.SiteId))
		{
			if (sPSite.CompatibilityLevel < 15)
			{
				SPServiceContext context = SPServiceContext.GetContext(sPSite);
				UserProfileManager userProfileManager = new UserProfileManager(context);
				UserProfile userProfile = userProfileManager.GetUserProfile(sPSite.Owner.LoginName);
				Guid gWebId = new Guid(sPSite.RootWeb.Properties["urn:schemas-microsoft-com:sharepoint:portal:profile:BlogWebId"]);
				using SPWeb sPWeb = sPSite.OpenWeb(gWebId);
				SPList sPList = sPWeb.Lists[properties.ListId];
				string title = sPList.GetItemById(properties.ListItemId).Title;
				RemoveEntry(userProfileManager.UserProfileApplicationProxy, userProfileManager.PartitionID, userProfile.RecordId, title, GetPermaLink(sPList, properties.ListItemId));
			}
		}
		base.ItemAdded(properties);
	}

	private static string GetPermaLink(SPList postList, int listItemId)
	{
		if (postList == null)
		{
			throw new ArgumentNullException("postList");
		}
		return string.Format(CultureInfo.InvariantCulture, "{0}?ID={1}", new object[2]
		{
			postList.ParentWeb.Site.MakeFullUrl(postList.DefaultDisplayFormUrl),
			listItemId
		});
	}

	private static string MakeXml(string subject, string permaLink)
	{
		StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		XmlTextWriter xmlTextWriter = new XmlTextWriter(stringWriter);
		xmlTextWriter.WriteStartDocument();
		xmlTextWriter.WriteStartElement("WebLog");
		xmlTextWriter.WriteElementString("Title", subject);
		xmlTextWriter.WriteElementString("PermaLink", permaLink);
		xmlTextWriter.WriteEndElement();
		xmlTextWriter.WriteEndDocument();
		xmlTextWriter.Close();
		return stringWriter.ToString();
	}

	private static void RemoveEntry(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy, Guid partitionID, long userID, string subject, string permaLink)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = proxy.GetProfileDatabaseSqlSession(partitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_RemoveWebLogEvent");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@RecordId", SqlDbType.BigInt).Value = userID;
		sqlCommand.Parameters.Add("@Data", SqlDbType.Variant).Value = MakeXml(subject, permaLink);
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1869047411u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "BlogListEventReceiver::RemoveEntry(): {0}.", ex);
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public BlogListEventReceiver()
	{
	}
}
