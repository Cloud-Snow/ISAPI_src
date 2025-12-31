using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.IO;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Infrastructure;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.SocialData;

/// <summary>Contains methods and properties that allow you to add, delete, retrieve, and manage social comments.</summary>
[Obsolete("this class is deprecated")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class SocialCommentManager : SocialDataManager
{
	private class CommentData
	{
		internal long CommentID { get; private set; }

		internal Uri Url { get; private set; }

		internal DateTime LastModifiedTime { get; private set; }

		internal string Comment { get; private set; }

		internal bool IsHighPriority { get; private set; }

		internal string Title { get; private set; }

		internal CommentData(long commentID, Uri url, DateTime lastModifiedTime, string comment, bool isHighPriority, string title)
		{
			CommentID = commentID;
			Url = url;
			LastModifiedTime = lastModifiedTime;
			Comment = comment;
			IsHighPriority = isHighPriority;
			Title = title;
		}
	}

	internal bool AddCommentWebServiceDisabled => base.UserProfileApplicationProxy.DisableAddCommentWebService;

	[Obsolete("this method is deprecated")]
	public SocialCommentManager()
	{
		Microsoft.Office.Server.SocialData.SocialDataGlobal.LogCallStack();
	}

	/// <summary>Instantiates a SocialCommentManager from the specified ServerContext.</summary>
	/// <param name="serviceContext"></param>
	[Obsolete("this method is deprecated")]
	public SocialCommentManager(SPServiceContext serviceContext)
		: base(serviceContext)
	{
		Microsoft.Office.Server.SocialData.SocialDataGlobal.LogCallStack();
	}

	internal SocialCommentManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
		: base(userProfileApplicationProxy, partitionID)
	{
		Microsoft.Office.Server.SocialData.SocialDataGlobal.LogCallStack();
	}

	internal SocialComment[] GetComments(DateTime startTime, DateTime endTime)
	{
		return GetComments(startTime, endTime, 0, 0);
	}

	internal SocialComment[] GetComments(DateTime startTime, DateTime endTime, int maximumItemsToReturn)
	{
		return GetComments(startTime, endTime, maximumItemsToReturn, 0);
	}

	internal SocialComment[] GetComments(DateTime startTime, DateTime endTime, int maximumItemsToReturn, int startIndex)
	{
		List<CommentData> list = new List<CommentData>();
		List<long> list2 = new List<long>();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialComments_GetByTime"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@startTime", SqlDbType.DateTime).Value = startTime;
			sqlCommand.Parameters.Add("@endTime", SqlDbType.DateTime).Value = endTime;
			if (maximumItemsToReturn > 0)
			{
				sqlCommand.Parameters.Add("@max", SqlDbType.Int).Value = checked(maximumItemsToReturn + startIndex);
			}
			using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
			SocialDataManager.SkipRows(sqlDataReader, startIndex);
			if (sqlDataReader.HasRows)
			{
				int ordinal = sqlDataReader.GetOrdinal("CommentID");
				int ordinal2 = sqlDataReader.GetOrdinal("User_RecordID");
				int ordinal3 = sqlDataReader.GetOrdinal("Url");
				int ordinal4 = sqlDataReader.GetOrdinal("LastModifiedTime");
				int ordinal5 = sqlDataReader.GetOrdinal("Comment");
				int ordinal6 = sqlDataReader.GetOrdinal("IsHighPriority");
				int ordinal7 = sqlDataReader.GetOrdinal("Title");
				while (sqlDataReader.Read())
				{
					list2.Add(sqlDataReader.GetInt64(ordinal2));
					list.Add(new CommentData(sqlDataReader.GetInt64(ordinal), Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(new Uri(sqlDataReader.GetString(ordinal3))), sqlDataReader.GetDateTime(ordinal4), sqlDataReader.GetString(ordinal5), sqlDataReader.GetBoolean(ordinal6), sqlDataReader.IsDBNull(ordinal7) ? null : sqlDataReader.GetString(ordinal7)));
				}
			}
		}
		List<SocialComment> list3 = CreateSocialComments(list, list2);
		return list3.ToArray();
	}

	internal SocialComment[] GetCommentsForReplication(UserProfile owner)
	{
		if (!base.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		if (owner == null)
		{
			throw new ArgumentNullException("owner");
		}
		List<CommentData> list = new List<CommentData>();
		List<long> list2 = new List<long>();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialComments_GetForReplicationByUser"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = owner.RecordId;
			using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.HasRows)
			{
				int ordinal = sqlDataReader.GetOrdinal("CommentID");
				int ordinal2 = sqlDataReader.GetOrdinal("User_RecordID");
				int ordinal3 = sqlDataReader.GetOrdinal("Url");
				int ordinal4 = sqlDataReader.GetOrdinal("LastModifiedTime");
				int ordinal5 = sqlDataReader.GetOrdinal("Comment");
				int ordinal6 = sqlDataReader.GetOrdinal("IsHighPriority");
				int ordinal7 = sqlDataReader.GetOrdinal("Title");
				while (sqlDataReader.Read())
				{
					list2.Add(sqlDataReader.GetInt64(ordinal2));
					list.Add(new CommentData(sqlDataReader.GetInt64(ordinal), Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(new Uri(sqlDataReader.GetString(ordinal3))), sqlDataReader.GetDateTime(ordinal4), sqlDataReader.GetString(ordinal5), sqlDataReader.GetBoolean(ordinal6), sqlDataReader.IsDBNull(ordinal7) ? null : sqlDataReader.GetString(ordinal7)));
				}
			}
		}
		List<SocialComment> list3 = CreateSocialComments(list, list2);
		return list3.ToArray();
	}

	internal SocialComment[] GetCommentsForReplication(DateTime startTime, DateTime endTime)
	{
		if (!base.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		List<CommentData> list = new List<CommentData>();
		List<long> list2 = new List<long>();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialComments_GetForReplicationByTime"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@startTime", SqlDbType.DateTime).Value = startTime;
			sqlCommand.Parameters.Add("@endTime", SqlDbType.DateTime).Value = endTime;
			using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.HasRows)
			{
				int ordinal = sqlDataReader.GetOrdinal("CommentID");
				int ordinal2 = sqlDataReader.GetOrdinal("User_RecordID");
				int ordinal3 = sqlDataReader.GetOrdinal("Url");
				int ordinal4 = sqlDataReader.GetOrdinal("LastModifiedTime");
				int ordinal5 = sqlDataReader.GetOrdinal("Comment");
				int ordinal6 = sqlDataReader.GetOrdinal("IsHighPriority");
				int ordinal7 = sqlDataReader.GetOrdinal("Title");
				while (sqlDataReader.Read())
				{
					list2.Add(sqlDataReader.GetInt64(ordinal2));
					list.Add(new CommentData(sqlDataReader.GetInt64(ordinal), Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(new Uri(sqlDataReader.GetString(ordinal3))), sqlDataReader.GetDateTime(ordinal4), sqlDataReader.GetString(ordinal5), sqlDataReader.GetBoolean(ordinal6), sqlDataReader.IsDBNull(ordinal7) ? null : sqlDataReader.GetString(ordinal7)));
				}
			}
		}
		List<SocialComment> list3 = CreateSocialComments(list, list2);
		return list3.ToArray();
	}

	internal DeletedSocialComment[] GetDeletedComments(DateTime startTime, DateTime endTime)
	{
		if (!base.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		List<long> list = new List<long>();
		List<Uri> list2 = new List<Uri>();
		List<DateTime> list3 = new List<DateTime>();
		List<DateTime> list4 = new List<DateTime>();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialComments_GetDeletes"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@startTime", SqlDbType.DateTime).Value = startTime;
			sqlCommand.Parameters.Add("@endTime", SqlDbType.DateTime).Value = endTime;
			using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.HasRows)
			{
				int ordinal = sqlDataReader.GetOrdinal("User_RecordID");
				int ordinal2 = sqlDataReader.GetOrdinal("Url");
				int ordinal3 = sqlDataReader.GetOrdinal("DeletedTime");
				int ordinal4 = sqlDataReader.GetOrdinal("LastModifiedTime");
				while (sqlDataReader.Read())
				{
					list.Add(sqlDataReader.GetInt64(ordinal));
					list2.Add(Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(new Uri(sqlDataReader.GetString(ordinal2))));
					list3.Add(sqlDataReader.GetDateTime(ordinal3));
					list4.Add(sqlDataReader.GetDateTime(ordinal4));
				}
			}
		}
		List<DeletedSocialComment> list5 = new List<DeletedSocialComment>();
		if (list.Count > 0)
		{
			List<UserProfile> bulkUserProfiles = GetBulkUserProfiles(list);
			for (int i = 0; i < bulkUserProfiles.Count; i = checked(i + 1))
			{
				if (bulkUserProfiles[i] == null)
				{
					ULS.SendTraceTag(1714973031u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "UserProfile not found for Recordid: {0}", list[i]);
				}
				else
				{
					list5.Add(new DeletedSocialComment(bulkUserProfiles[i], list2[i], list3[i], list4[i]));
				}
			}
		}
		return list5.ToArray();
	}

	internal void ReplicateLiveComment(SocialComment liveComment)
	{
		if (!base.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		if (liveComment == null)
		{
			throw new ArgumentNullException("liveComment");
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialComments_ReplicateForLive");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = liveComment.Owner.RecordId;
		sqlCommand.Parameters.Add("@userID", SqlDbType.UniqueIdentifier).Value = liveComment.Owner.ID;
		sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = liveComment.Url.AbsoluteUri;
		sqlCommand.Parameters.Add("@comment", SqlDbType.NVarChar, 4000).Value = liveComment.Comment;
		sqlCommand.Parameters.Add("@isHighPriority", SqlDbType.Bit).Value = liveComment.IsHighPriority;
		sqlCommand.Parameters.Add("@title", SqlDbType.NVarChar, 500).Value = liveComment.Title;
		sqlCommand.Parameters.Add("@lastModifiedTime", SqlDbType.DateTime).Value = liveComment.LastModifiedTime;
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
	}

	internal void ReplicateDeletedComment(DeletedSocialComment deletedComment)
	{
		if (!base.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		if (deletedComment == null)
		{
			throw new ArgumentNullException("deletedComment");
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialComments_ReplicateForDelete");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = deletedComment.Owner.RecordId;
		sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = deletedComment.Url.AbsoluteUri;
		sqlCommand.Parameters.Add("@deletedTime", SqlDbType.DateTime).Value = deletedComment.DeletedTime;
		sqlCommand.Parameters.Add("@lastModifiedTime", SqlDbType.DateTime).Value = deletedComment.LastModifiedTime;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
	}

	internal void DeleteComment(long commentID, bool fRequireCredential)
	{
		UserProfile userProfile = null;
		if (fRequireCredential)
		{
			userProfile = GetCurrentUserProfile();
			if (userProfile == null)
			{
				throw new UnauthorizedAccessException();
			}
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialComments_Delete");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@commentID", SqlDbType.BigInt).Value = commentID;
		if (fRequireCredential)
		{
			sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = userProfile.RecordId;
		}
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
	}

	internal void DeleteComment(long commentID)
	{
		DeleteComment(commentID, fRequireCredential: false);
	}

	internal void DeleteComment(Uri url, DateTime lastModifiedTime)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		UserProfile currentUserProfile = GetCurrentUserProfile();
		if (currentUserProfile == null)
		{
			throw new UnauthorizedAccessException();
		}
		url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialComments_Delete");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = currentUserProfile.RecordId;
		sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url.AbsoluteUri;
		sqlCommand.Parameters.Add("@lastModifiedTime", SqlDbType.DateTime).Value = lastModifiedTime;
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
	}

	internal DateTime UpdateComment(long commentID, string comment, bool isHighPriority)
	{
		if (comment == null)
		{
			throw new ArgumentNullException("comment");
		}
		if (comment.Length == 0)
		{
			throw new ArgumentException(null, "comment");
		}
		string value = SafeHtmlWrapper.MakeSafe(comment);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialComments_Update");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@commentID", SqlDbType.BigInt).Value = commentID;
		sqlCommand.Parameters.Add("@comment", SqlDbType.NVarChar, 4000).Value = value;
		sqlCommand.Parameters.Add("@isHighPriority", SqlDbType.Bit).Value = isHighPriority;
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@lastModifiedTime", SqlDbType.DateTime);
		sqlParameter.Direction = ParameterDirection.Output;
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
		DateTime result = DateTime.MinValue;
		if (sqlParameter.Value != null && sqlParameter.Value != DBNull.Value)
		{
			result = (DateTime)sqlParameter.Value;
		}
		return result;
	}

	internal DateTime UpdateComment(Uri url, DateTime lastModifiedTime, string comment, bool isHighPriority)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		if (comment == null)
		{
			throw new ArgumentNullException("comment");
		}
		if (comment.Length == 0)
		{
			throw new ArgumentException(null, "comment");
		}
		string value = SafeHtmlWrapper.MakeSafe(comment);
		UserProfile currentUserProfile = GetCurrentUserProfile();
		if (currentUserProfile == null)
		{
			throw new UnauthorizedAccessException();
		}
		url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialComments_Update");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = currentUserProfile.RecordId;
		sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url.AbsoluteUri;
		sqlCommand.Parameters.Add("@comment", SqlDbType.NVarChar, 4000).Value = value;
		sqlCommand.Parameters.Add("@isHighPriority", SqlDbType.Bit).Value = isHighPriority;
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@lastModifiedTime", SqlDbType.DateTime);
		sqlParameter.Direction = ParameterDirection.InputOutput;
		sqlParameter.Value = lastModifiedTime;
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
		DateTime result = DateTime.MinValue;
		if (sqlParameter.Value != null && sqlParameter.Value != DBNull.Value)
		{
			result = (DateTime)sqlParameter.Value;
		}
		return result;
	}

	private List<SocialComment> CreateSocialComments(List<CommentData> commentDataList, List<long> userRecordIDs)
	{
		List<SocialComment> list = new List<SocialComment>();
		if (commentDataList == null || commentDataList.Count == 0)
		{
			return list;
		}
		if (commentDataList.Count != userRecordIDs.Count)
		{
			ULS.SendTraceTag(1681221218u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "Count of data passed to do not match");
			throw new ArgumentException(StringResourceManager.GetString("SocialTag_Exception_2"));
		}
		List<UserProfile> bulkUserProfiles = GetBulkUserProfiles(userRecordIDs);
		for (int i = 0; i < bulkUserProfiles.Count; i = checked(i + 1))
		{
			if (bulkUserProfiles[i] != null && commentDataList[i] != null)
			{
				SocialComment item = new SocialComment(this, commentDataList[i].CommentID, bulkUserProfiles[i], commentDataList[i].Url, commentDataList[i].LastModifiedTime, commentDataList[i].Comment, commentDataList[i].IsHighPriority, commentDataList[i].Title);
				list.Add(item);
			}
		}
		return list;
	}

	internal void ExportComments(Stream stream)
	{
		if (stream == null)
		{
			return;
		}
		using StreamWriter streamWriter = new StreamWriter(stream, Encoding.UTF8);
		string[] urls = GetUrls();
		int num = 0;
		string[] array = urls;
		foreach (string uriString in array)
		{
			Uri url = new Uri(uriString);
			SocialComment[] comments = GetComments(url, 0, 0, DateTime.MinValue, needSecurityTrim: false);
			num = checked(num + comments.Length);
			SocialComment[] array2 = comments;
			foreach (SocialComment socialComment in array2)
			{
				streamWriter.WriteLine($"{socialComment.Owner.AccountName}; {socialComment.LastModifiedTime}; {socialComment.Url.ToString()}; {socialComment.Comment}");
			}
		}
		SPUserEngagement.WriteLog("TagsAndNotesExportNotes", new Dictionary<string, object> { { "NotesCount", num } });
		ULS.SendTraceTag(6354386u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "Export {0} comments on the tenant {1}.", num, base.PartitionID.ToString());
	}

	internal string[] GetUrls()
	{
		string[] array = null;
		string cmdText = $"\r\n                SELECT PartitionID, Url\r\n                FROM [dbo].[Urls]\r\n                WHERE PartitionID = '{base.PartitionID.ToString()}'";
		using SqlCommand command = new SqlCommand(cmdText);
		using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(command);
		List<string> list = new List<string>();
		if (sqlDataReader.HasRows)
		{
			int ordinal = sqlDataReader.GetOrdinal("Url");
			while (sqlDataReader.Read())
			{
				string item = sqlDataReader.GetString(ordinal);
				list.Add(item);
			}
		}
		return list.ToArray();
	}

	/// <summary>Gets a count of all social comments created by the specified user.</summary>
	/// <param name="user"></param>
	[Obsolete("this method is deprecated")]
	public int GetCount(UserProfile user)
	{
		if (user == null)
		{
			throw new ArgumentNullException("user");
		}
		return GetCountInternal(user, null);
	}

	/// <summary>Gets a count of all social comments created for the specified URL.</summary>
	/// <param name="url"></param>
	[Obsolete("this method is deprecated")]
	public int GetCount(Uri url)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		return GetCountInternal(null, url);
	}

	/// <summary>Gets a count of all social comments created by the specified user for the specified URL.</summary>
	/// <param name="user"></param>
	/// <param name="url"></param>
	[Obsolete("this method is obsolete")]
	public int GetCount(UserProfile user, Uri url)
	{
		if (user == null)
		{
			throw new ArgumentNullException("user");
		}
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		return GetCountInternal(user, url);
	}

	internal int GetCountInternal(UserProfile user, Uri url)
	{
		if (null != url)
		{
			url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url);
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialComments_Count");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		if (user != null)
		{
			sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = user.RecordId;
		}
		if (null != url)
		{
			sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url.AbsoluteUri;
		}
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@count", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.Output;
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
		int result = 0;
		if (sqlParameter.Value != null && sqlParameter.Value != DBNull.Value)
		{
			result = (int)sqlParameter.Value;
		}
		return result;
	}

	/// <summary>Retrieves all of the social comments created by the specified user.</summary>
	/// <param name="user"></param>
	[Obsolete("this method is deprecated")]
	public SocialComment[] GetComments(UserProfile user)
	{
		return GetComments(user, 0, 0);
	}

	/// <summary>Retrieves social comments created by the specified user, up to the specified maximum number to retrieve.</summary>
	/// <param name="user"></param>
	/// <param name="maximumItemsToReturn"></param>
	[Obsolete("this method is deprecated")]
	public SocialComment[] GetComments(UserProfile user, int maximumItemsToReturn)
	{
		return GetComments(user, maximumItemsToReturn, 0);
	}

	/// <summary>Retrieves social comments created by the specified user, up to the specified maximum number to retrieve, and starting at the specified zero-based index.</summary>
	/// <param name="user"></param>
	/// <param name="maximumItemsToReturn"></param>
	/// <param name="startIndex"></param>
	[Obsolete("this method is deprecated")]
	public SocialComment[] GetComments(UserProfile user, int maximumItemsToReturn, int startIndex)
	{
		return GetComments(user, maximumItemsToReturn, startIndex, null, null);
	}

	internal SocialComment[] GetComments(UserProfile user, int maximumItemsToReturn, int startIndex, DateTime? fromDate, DateTime? toDate)
	{
		if (user == null)
		{
			throw new ArgumentNullException("user");
		}
		if (maximumItemsToReturn < 0 || maximumItemsToReturn > 1000)
		{
			throw new ArgumentOutOfRangeException("maximumItemsToReturn");
		}
		if (startIndex < 0)
		{
			throw new ArgumentOutOfRangeException("startIndex");
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialComments_GetForUser");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = user.RecordId;
		if (maximumItemsToReturn > 0)
		{
			sqlCommand.Parameters.Add("@max", SqlDbType.Int).Value = checked(maximumItemsToReturn + startIndex);
		}
		if (fromDate.HasValue)
		{
			sqlCommand.Parameters.Add("@fromDate", SqlDbType.DateTime).Value = fromDate.Value;
		}
		if (toDate.HasValue)
		{
			sqlCommand.Parameters.Add("@toDate", SqlDbType.DateTime).Value = toDate.Value;
		}
		using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
		SocialDataManager.SkipRows(sqlDataReader, startIndex);
		List<SocialComment> list = new List<SocialComment>();
		if (sqlDataReader.HasRows)
		{
			int ordinal = sqlDataReader.GetOrdinal("CommentID");
			int ordinal2 = sqlDataReader.GetOrdinal("Url");
			int ordinal3 = sqlDataReader.GetOrdinal("LastModifiedTime");
			int ordinal4 = sqlDataReader.GetOrdinal("Comment");
			int ordinal5 = sqlDataReader.GetOrdinal("IsHighPriority");
			int ordinal6 = sqlDataReader.GetOrdinal("Title");
			while (sqlDataReader.Read())
			{
				SocialComment item = new SocialComment(this, sqlDataReader.GetInt64(ordinal), user, Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(new Uri(sqlDataReader.GetString(ordinal2))), sqlDataReader.GetDateTime(ordinal3), sqlDataReader.GetString(ordinal4), sqlDataReader.GetBoolean(ordinal5), sqlDataReader.IsDBNull(ordinal6) ? null : sqlDataReader.GetString(ordinal6));
				list.Add(item);
			}
			if (!user.IsSelf)
			{
				list = SecurityTrim(list);
			}
		}
		return list.ToArray();
	}

	internal SocialComment[] GetComments(Uri url, UserProfile owner, DateTime? fromDate, DateTime? toDate)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url);
		if (!base.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		UserProfile currentUserProfile = GetCurrentUserProfile();
		if (currentUserProfile == null)
		{
			throw new UnauthorizedAccessException();
		}
		List<CommentData> list = new List<CommentData>();
		List<long> list2 = new List<long>();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialComments_GetForUrlByTime"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url.OriginalString;
			if (owner != null)
			{
				sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = owner.RecordId;
			}
			if (fromDate.HasValue)
			{
				sqlCommand.Parameters.Add("@fromDate", SqlDbType.DateTime).Value = fromDate.Value;
			}
			if (toDate.HasValue)
			{
				sqlCommand.Parameters.Add("@toDate", SqlDbType.DateTime).Value = toDate.Value;
			}
			using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.HasRows)
			{
				int ordinal = sqlDataReader.GetOrdinal("CommentID");
				int ordinal2 = sqlDataReader.GetOrdinal("User_RecordID");
				int ordinal3 = sqlDataReader.GetOrdinal("LastModifiedTime");
				int ordinal4 = sqlDataReader.GetOrdinal("Comment");
				int ordinal5 = sqlDataReader.GetOrdinal("IsHighPriority");
				int ordinal6 = sqlDataReader.GetOrdinal("Title");
				int ordinal7 = sqlDataReader.GetOrdinal("Url");
				while (sqlDataReader.Read())
				{
					list2.Add(sqlDataReader.GetInt64(ordinal2));
					list.Add(new CommentData(sqlDataReader.GetInt64(ordinal), Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(new Uri(sqlDataReader.GetString(ordinal7))), sqlDataReader.GetDateTime(ordinal3), sqlDataReader.GetString(ordinal4), sqlDataReader.GetBoolean(ordinal5), sqlDataReader.IsDBNull(ordinal6) ? null : sqlDataReader.GetString(ordinal6)));
				}
			}
		}
		List<SocialComment> list3 = CreateSocialComments(list, list2);
		return list3.ToArray();
	}

	/// <summary>Retrieves all of the social comments created for the specified URL.</summary>
	/// <param name="url"></param>
	[Obsolete("this method is deprecated")]
	public SocialComment[] GetComments(Uri url)
	{
		return GetComments(url, 0);
	}

	/// <summary>Retrieves all of the social comments created for the specified URL, up to the specified maximum number.</summary>
	/// <param name="url"></param>
	/// <param name="maximumItemsToReturn"></param>
	[Obsolete("this method is deprecated")]
	public SocialComment[] GetComments(Uri url, int maximumItemsToReturn)
	{
		return GetComments(url, maximumItemsToReturn, 0);
	}

	/// <summary>Retrieves all of the social comments created for the specified URL, up to the specified maximum number and starting at the specified zero-based index.</summary>
	/// <param name="url"></param>
	/// <param name="maximumItemsToReturn"></param>
	/// <param name="startIndex"></param>
	[Obsolete("this method is deprecated")]
	public SocialComment[] GetComments(Uri url, int maximumItemsToReturn, int startIndex)
	{
		return GetComments(url, maximumItemsToReturn, startIndex, DateTime.MinValue);
	}

	/// <summary>Retrieves all of the social comments created for the specified URL and last modified after the specified time, up to the specified maximum number and starting at the specified zero-based index.</summary>
	/// <param name="url"></param>
	/// <param name="maximumItemsToReturn"></param>
	/// <param name="startIndex"></param>
	/// <param name="excludeItemsTime"></param>
	[Obsolete("this method is deprecated")]
	public SocialComment[] GetComments(Uri url, int maximumItemsToReturn, int startIndex, DateTime excludeItemsTime)
	{
		return GetComments(url, maximumItemsToReturn, startIndex, excludeItemsTime, needSecurityTrim: true);
	}

	internal SocialComment[] GetComments(Uri url, int maximumItemsToReturn, int startIndex, DateTime excludeItemsTime, bool needSecurityTrim)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		if (maximumItemsToReturn < 0)
		{
			throw new ArgumentOutOfRangeException("maximumItemsToReturn");
		}
		if (startIndex < 0)
		{
			throw new ArgumentOutOfRangeException("startIndex");
		}
		url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url);
		List<CommentData> list = new List<CommentData>();
		List<long> list2 = new List<long>();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialComments_GetForUrl"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url.AbsoluteUri;
			if (maximumItemsToReturn > 0)
			{
				sqlCommand.Parameters.Add("@max", SqlDbType.Int).Value = checked(maximumItemsToReturn + startIndex);
			}
			if (excludeItemsTime > DateTime.MinValue)
			{
				sqlCommand.Parameters.Add("@excludeItemsTime", SqlDbType.DateTime).Value = excludeItemsTime;
			}
			using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
			SocialDataManager.SkipRows(sqlDataReader, startIndex);
			if (sqlDataReader.HasRows)
			{
				int ordinal = sqlDataReader.GetOrdinal("CommentID");
				int ordinal2 = sqlDataReader.GetOrdinal("User_RecordID");
				int ordinal3 = sqlDataReader.GetOrdinal("LastModifiedTime");
				int ordinal4 = sqlDataReader.GetOrdinal("Comment");
				int ordinal5 = sqlDataReader.GetOrdinal("IsHighPriority");
				int ordinal6 = sqlDataReader.GetOrdinal("Title");
				while (sqlDataReader.Read())
				{
					list2.Add(sqlDataReader.GetInt64(ordinal2));
					list.Add(new CommentData(sqlDataReader.GetInt64(ordinal), Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(url), sqlDataReader.GetDateTime(ordinal3), sqlDataReader.GetString(ordinal4), sqlDataReader.GetBoolean(ordinal5), sqlDataReader.IsDBNull(ordinal6) ? null : sqlDataReader.GetString(ordinal6)));
				}
			}
		}
		List<SocialComment> list3 = CreateSocialComments(list, list2);
		if (needSecurityTrim)
		{
			list3 = SecurityTrim(list3);
		}
		return list3.ToArray();
	}

	/// <summary>Retrieves all of the social comments created by the specified user for the specified URL.</summary>
	/// <param name="user"></param>
	/// <param name="url"></param>
	[Obsolete("this method is deprecated")]
	public SocialComment[] GetComments(UserProfile user, Uri url)
	{
		if (user == null)
		{
			throw new ArgumentNullException("user");
		}
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialComments_Get");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = user.RecordId;
		sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url.AbsoluteUri;
		using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
		List<SocialComment> list = new List<SocialComment>();
		if (sqlDataReader.HasRows)
		{
			int ordinal = sqlDataReader.GetOrdinal("CommentID");
			int ordinal2 = sqlDataReader.GetOrdinal("LastModifiedTime");
			int ordinal3 = sqlDataReader.GetOrdinal("Comment");
			int ordinal4 = sqlDataReader.GetOrdinal("IsHighPriority");
			int ordinal5 = sqlDataReader.GetOrdinal("Title");
			while (sqlDataReader.Read())
			{
				SocialComment item = new SocialComment(this, sqlDataReader.GetInt64(ordinal), user, Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(url), sqlDataReader.GetDateTime(ordinal2), sqlDataReader.GetString(ordinal3), sqlDataReader.GetBoolean(ordinal4), sqlDataReader.IsDBNull(ordinal5) ? null : sqlDataReader.GetString(ordinal5));
				list.Add(item);
			}
		}
		if (!user.IsSelf)
		{
			list = SecurityTrim(list);
		}
		return list.ToArray();
	}

	internal SocialComment[] GetComments(UserProfile user, Guid termID)
	{
		if (user == null)
		{
			throw new ArgumentNullException("user");
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialComments_GetForUserWithTag");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = user.RecordId;
		sqlCommand.Parameters.Add("@termID", SqlDbType.UniqueIdentifier).Value = termID;
		using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
		List<SocialComment> list = new List<SocialComment>();
		if (sqlDataReader.HasRows)
		{
			int ordinal = sqlDataReader.GetOrdinal("CommentID");
			int ordinal2 = sqlDataReader.GetOrdinal("Url");
			int ordinal3 = sqlDataReader.GetOrdinal("LastModifiedTime");
			int ordinal4 = sqlDataReader.GetOrdinal("Comment");
			int ordinal5 = sqlDataReader.GetOrdinal("IsHighPriority");
			int ordinal6 = sqlDataReader.GetOrdinal("Title");
			while (sqlDataReader.Read())
			{
				SocialComment item = new SocialComment(this, sqlDataReader.GetInt64(ordinal), user, Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(new Uri(sqlDataReader.GetString(ordinal2))), sqlDataReader.GetDateTime(ordinal3), sqlDataReader.GetString(ordinal4), sqlDataReader.GetBoolean(ordinal5), sqlDataReader.IsDBNull(ordinal6) ? null : sqlDataReader.GetString(ordinal6));
				list.Add(item);
			}
			if (!user.IsSelf)
			{
				list = SecurityTrim(list);
			}
		}
		return list.ToArray();
	}

	/// <summary>Adds the specified comment to the specified URL. </summary>
	/// <param name="url"></param>
	/// <param name="comment"></param>
	[Obsolete("this method is deprecated")]
	public SocialComment AddComment(Uri url, string comment)
	{
		return AddComment(url, comment, isHighPriority: false);
	}

	/// <summary>Adds the specified comment to the specified URL and assigns the comment the specified priority. </summary>
	/// <param name="url"></param>
	/// <param name="comment"></param>
	/// <param name="isHighPriority"></param>
	[Obsolete("this method is deprecated")]
	public SocialComment AddComment(Uri url, string comment, bool isHighPriority)
	{
		return AddComment(url, comment, isHighPriority, null);
	}

	/// <summary>Adds the specified comment to the specified URL and gives the comment the specified priority and title.</summary>
	/// <param name="url"></param>
	/// <param name="comment"></param>
	/// <param name="isHighPriority"></param>
	/// <param name="title"></param>
	[Obsolete("this method is deprecated")]
	public SocialComment AddComment(Uri url, string comment, bool isHighPriority, string title)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		if (comment == null)
		{
			throw new ArgumentNullException("comment");
		}
		if (comment.Length == 0)
		{
			throw new ArgumentException(null, "comment");
		}
		SPUtility.ValidateFormDigest();
		string text = SafeHtmlWrapper.MakeSafe(comment);
		UserProfile currentUserProfile = GetCurrentUserProfile();
		if (currentUserProfile == null)
		{
			throw new UnauthorizedAccessException();
		}
		url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialComments_Add");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = currentUserProfile.RecordId;
		sqlCommand.Parameters.Add("@userID", SqlDbType.UniqueIdentifier).Value = currentUserProfile.ID;
		sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url.AbsoluteUri;
		sqlCommand.Parameters.Add("@comment", SqlDbType.NVarChar, 4000).Value = text;
		sqlCommand.Parameters.Add("@isHighPriority", SqlDbType.Bit).Value = isHighPriority;
		if (!string.IsNullOrEmpty(title))
		{
			sqlCommand.Parameters.Add("@title", SqlDbType.NVarChar, 500).Value = title;
		}
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@commentID", SqlDbType.BigInt);
		sqlParameter.Direction = ParameterDirection.Output;
		SqlParameter sqlParameter2 = sqlCommand.Parameters.Add("@lastModifiedTime", SqlDbType.DateTime);
		sqlParameter2.Direction = ParameterDirection.Output;
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
		long commentID = long.MinValue;
		if (sqlParameter.Value != null && sqlParameter.Value != DBNull.Value)
		{
			commentID = (long)sqlParameter.Value;
		}
		DateTime lastModifiedTime = DateTime.MinValue;
		if (sqlParameter2.Value != null && sqlParameter2.Value != DBNull.Value)
		{
			lastModifiedTime = (DateTime)sqlParameter2.Value;
		}
		url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(url);
		ULS.SendTraceTag(3552219u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "FeatureUsageEvent: New Noteboard comment: size {0}", comment.Length);
		return new SocialComment(this, commentID, currentUserProfile, url, lastModifiedTime, text, isHighPriority, title);
	}
}
