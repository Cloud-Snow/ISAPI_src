using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedPostDefinition", ServerTypeId = "10A05D41-C862-4394-A454-4624419B2D59", ValueObject = true)]
[Obsolete("This class is for internal use only", false)]
public class SPMFPDefinition
{
	private const string SProc_MFPD_CreateDefinition = "MFPD_CreateDefinition";

	private const string SProc_MFPD_DeleteDefinition = "MFPD_DeleteDefinition";

	private const string SProc_MFPD_FetchDefinition = "MFPD_FetchDefinition";

	private const string SProc_MFPD_FetchDefinitionById = "MFPD_FetchDefinitionById";

	private const string SProc_MFPD_UpdateDefinition = "MFPD_UpdateDefinition";

	internal const string SProc_MFPD_FetchAllDefinitions = "MFPD_FetchAllDefinitions";

	internal const string ColName_PartionId = "PartitionID";

	internal const string ColName_DefinitionId = "DefinitionId";

	internal const string ColName_DefinitionName = "DefinitionName";

	internal const string ColName_DefinitionVersion = "DefinitionVersion";

	private const string ColName_PostAttributes = "PostAttributes";

	private const string ColName_SecurityAttributes = "SecurityAttributes";

	private const string ColName_ReferenceReplyPostName = "ReferenceReplyPostName";

	private const string ColName_ReferenceMentionPostName = "ReferenceMentionPostName";

	private const string ColName_ReferenceLikePostName = "ReferenceLikePostName";

	private const string ColName_CreationTime = "CreationTime";

	private const string ColName_LastUpdateTime = "LastUpdateTime";

	private const string ColName_ResourceFileName = "ResourceFileName";

	internal const string ColName_CorrelationId = "CorrelationId";

	private const string m_SearchTitleFormat = "{0}_SearchTitle";

	private const string m_SearchReplyTitleFormat = "{0}_SearchReplyTitle";

	private const string m_ContentFormat = "{0}_Content";

	private const string m_ReplyContentFormat = "{0}_ReplyContent";

	private const string m_PictureFormat = "{0}_ImageFileName";

	private const string OSRVResourceFileName = "osrvcore";

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UPAProxy;

	private Dictionary<string, string> m_ResourceStringCache = new Dictionary<string, string>();

	[ClientCallableProperty(SetProperty = false)]
	public Guid PartitionId { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public long DefinitionId { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public string DefinitionName { get; internal set; }

	[ClientCallableProperty]
	public int DefinitionVersion { get; set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool IsDefault { get; private set; }

	[ClientCallableProperty]
	public bool IsUserPost { get; set; }

	[ClientCallableProperty]
	public bool IsEnabled { get; set; }

	[ClientCallableProperty]
	public bool CanReply { get; set; }

	[ClientCallableProperty]
	public bool CanDelete { get; set; }

	[ClientCallableProperty]
	public bool CanLike { get; set; }

	[ClientCallableProperty]
	public bool CanFollowUp { get; set; }

	[ClientCallableProperty]
	public bool EnablePeopleList { get; set; }

	[ClientCallableProperty]
	public bool CanLock { get; set; }

	[ClientCallableProperty]
	public bool IsPrivate { get; set; }

	[ClientCallableProperty]
	public bool CanHaveAttachments { get; set; }

	[ClientCallableProperty]
	public bool RenderPostAuthorImage { get; set; }

	[ClientCallableProperty]
	public bool SmallImageSizePreferred { get; set; }

	[ClientCallableProperty]
	public bool PersistToPublishedFeed { get; set; }

	[ClientCallableProperty]
	public bool PersistToCache { get; set; }

	[ClientCallableProperty]
	public string ReferenceReplyPostName { get; set; }

	[ClientCallableProperty]
	public string ReferenceMentionPostName { get; set; }

	[ClientCallableProperty]
	public string ReferenceLikePostName { get; set; }

	[ClientCallableProperty]
	public string ResourceFileName { get; set; }

	[ClientCallableProperty(SetProperty = false)]
	public DateTime CreationTime { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public DateTime LastUpdateTime { get; private set; }

	[ClientCallableProperty]
	public bool IsNotification { get; set; }

	[ClientCallableProperty]
	public bool PersistToPrivateFolder { get; set; }

	[ClientCallableProperty]
	public bool SecurityTrimContentUrl { get; set; }

	internal SPMFPDefinition(SPServiceContext serviceContext, string definitionName)
		: this(serviceContext)
	{
		FetchDefinition(definitionName);
	}

	internal SPMFPDefinition(SPServiceContext serviceContext, SqlDataReader sqlRecord)
		: this(serviceContext)
	{
		PopulateFromSqlRecord(sqlRecord);
	}

	internal SPMFPDefinition(SPServiceContext serviceContext, long definitionId)
		: this(serviceContext)
	{
		FetchDefinition(definitionId);
	}

	internal SPMFPDefinition(SPServiceContext serviceContext)
	{
		Initialize();
		m_UPAProxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext);
		PartitionId = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
	}

	private void Create_or_Update_Definition(string sprocName)
	{
		ValidateDefinition();
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_UPAProxy.GetProfileDatabaseSqlSession(PartitionId, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, sprocName);
			sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = PartitionId;
			if (sprocName == "MFPD_UpdateDefinition")
			{
				sqlCommand.Parameters.Add("DefinitionId", SqlDbType.BigInt).Value = DefinitionId;
			}
			sqlCommand.Parameters.Add("@DefinitionName", SqlDbType.NVarChar).Value = DefinitionName;
			sqlCommand.Parameters.Add("@DefinitionVersion", SqlDbType.Int).Value = DefinitionVersion;
			sqlCommand.Parameters.Add("@PostAttributes", SqlDbType.Int).Value = GetPostAttributes();
			sqlCommand.Parameters.Add("@SecurityAttributes", SqlDbType.Int).Value = GetPostSecurityAttributes();
			sqlCommand.Parameters.Add("@ReferenceReplyPostName", SqlDbType.NVarChar).Value = ReferenceReplyPostName;
			sqlCommand.Parameters.Add("@ReferenceMentionPostName", SqlDbType.NVarChar).Value = ReferenceMentionPostName;
			sqlCommand.Parameters.Add("@ReferenceLikePostName", SqlDbType.NVarChar).Value = ReferenceLikePostName;
			sqlCommand.Parameters.Add("@ResourceFileName", SqlDbType.NVarChar).Value = ResourceFileName;
			sqlCommand.Parameters.Add("@CorrelationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.HasRows && sqlDataReader.Read())
			{
				DefinitionId = sqlDataReader.GetInt64(sqlDataReader.GetOrdinal("DefinitionId"));
				if (!sqlDataReader.IsDBNull(sqlDataReader.GetOrdinal("CreationTime")))
				{
					CreationTime = sqlDataReader.GetDateTime(sqlDataReader.GetOrdinal("CreationTime"));
				}
				if (!sqlDataReader.IsDBNull(sqlDataReader.GetOrdinal("LastUpdateTime")))
				{
					LastUpdateTime = sqlDataReader.GetDateTime(sqlDataReader.GetOrdinal("LastUpdateTime"));
				}
			}
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(865544u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "Microfeed post definition : dataBase exception: {0}: {1}", sprocName, ex.ToString());
			throw new MicrofeedException(SPMicrofeedStatusCode.SP_MFPD_DataBase_Exception, ex);
		}
	}

	private void ValidateDefinition()
	{
		if (string.IsNullOrWhiteSpace(DefinitionName))
		{
			throw new MicrofeedException(SPMicrofeedStatusCode.SP_MFPD_Invalid_Value, StringResourceManager.GetString("MicrofeedPost_PostDefinition_NameNotDefined"));
		}
		if (CanLike && !PersistToCache && !PersistToPublishedFeed)
		{
			throw new MicrofeedException(SPMicrofeedStatusCode.SP_MFPD_Invalid_Value, StringResourceManager.GetString("MicrofeedPost_PostDefinition_InvalidCanLikeOption"));
		}
		if (EnablePeopleList && !PersistToCache && !PersistToPublishedFeed)
		{
			throw new MicrofeedException(SPMicrofeedStatusCode.SP_MFPD_Invalid_Value, StringResourceManager.GetString("MicrofeedPost_PostDefinition_InvalidEnablePeopleListOption"));
		}
		if (CanLike && EnablePeopleList)
		{
			throw new MicrofeedException(SPMicrofeedStatusCode.SP_MFPD_Invalid_Value, StringResourceManager.GetString("MicrofeedPost_PostDefinition_InvalidCanLikeAndEnablePeopleList"));
		}
		if (CanReply && !PersistToPublishedFeed)
		{
			throw new MicrofeedException(SPMicrofeedStatusCode.SP_MFPD_Invalid_Value, StringResourceManager.GetString("MicrofeedPost_PostDefinition_InvalidCanReplyOption"));
		}
		if (CanHaveAttachments && !PersistToPublishedFeed)
		{
			throw new MicrofeedException(SPMicrofeedStatusCode.SP_MFPD_Invalid_Value, StringResourceManager.GetString("MicrofeedPost_PostDefinition_InvalidAttachmentOption"));
		}
		if (DefinitionVersion < 1)
		{
			throw new MicrofeedException(SPMicrofeedStatusCode.SP_MFPD_Invalid_Value, StringResourceManager.GetString("MicrofeedPost_PostDefinition_InvalidVersion"));
		}
	}

	internal void CreateDefinition()
	{
		if (DefinitionId != 0)
		{
			throw new InvalidOperationException("Definition already created.");
		}
		Create_or_Update_Definition("MFPD_CreateDefinition");
	}

	internal void UpdateDefinition()
	{
		if (DefinitionId == 0)
		{
			throw new InvalidOperationException("Cannot update a new definition.");
		}
		Create_or_Update_Definition("MFPD_UpdateDefinition");
	}

	internal bool DeleteDefinition()
	{
		if (DefinitionId == 0)
		{
			throw new InvalidOperationException("Cannot delete a new definition.");
		}
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_UPAProxy.GetProfileDatabaseSqlSession(PartitionId, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "MFPD_DeleteDefinition");
			sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = PartitionId;
			sqlCommand.Parameters.Add("@DefinitionId", SqlDbType.BigInt).Value = DefinitionId;
			sqlCommand.Parameters.Add("@CorrelationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(865545u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "Microfeed post definition: database exception: {0}: {1}", "MFPD_DeleteDefinition", ex.ToString());
			throw new MicrofeedException(SPMicrofeedStatusCode.SP_MFPD_DataBase_Exception, ex);
		}
		return true;
	}

	internal bool FetchDefinition(long definitionId)
	{
		Initialize();
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_UPAProxy.GetProfileDatabaseSqlSession(PartitionId, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "MFPD_FetchDefinitionById");
			sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = PartitionId;
			sqlCommand.Parameters.Add("@DefinitionId", SqlDbType.BigInt).Value = definitionId;
			sqlCommand.Parameters.Add("@CorrelationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.HasRows && sqlDataReader.Read())
			{
				PopulateFromSqlRecord(sqlDataReader);
			}
			else
			{
				ULS.SendTraceTag(865546u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "Microfeed post definition : {0} definition not found in partition : {1}.", definitionId, PartitionId);
			}
		}
		return true;
	}

	internal bool FetchDefinition(string definitionName)
	{
		Initialize();
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_UPAProxy.GetProfileDatabaseSqlSession(PartitionId, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "MFPD_FetchDefinition");
			sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = PartitionId;
			sqlCommand.Parameters.Add("@DefinitionName", SqlDbType.NVarChar).Value = definitionName;
			sqlCommand.Parameters.Add("@CorrelationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			if (!sqlDataReader.HasRows || !sqlDataReader.Read())
			{
				ULS.SendTraceTag(1050143u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "Microfeed post definition : {0} definition not found in partition : {1}.", definitionName, PartitionId);
				throw new MicrofeedException(SPMicrofeedStatusCode.SP_MFPD_DataBase_DefinitionNotFound, string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Microfeed_PostDefinition_NotFound"), new object[2] { definitionName, PartitionId }));
			}
			PopulateFromSqlRecord(sqlDataReader);
		}
		return true;
	}

	private void PopulateFromSqlRecord(SqlDataReader sqlRecords)
	{
		try
		{
			DefinitionId = sqlRecords.GetInt64(sqlRecords.GetOrdinal("DefinitionId"));
			DefinitionName = sqlRecords.GetString(sqlRecords.GetOrdinal("DefinitionName"));
			SetPostAttributes((SPMicrofeedPostAttributes)sqlRecords.GetInt32(sqlRecords.GetOrdinal("PostAttributes")));
			SetSecurityAttributes((SPMicrofeedPostSecurityAttributes)sqlRecords.GetInt32(sqlRecords.GetOrdinal("SecurityAttributes")));
			if (!sqlRecords.IsDBNull(sqlRecords.GetOrdinal("ReferenceReplyPostName")))
			{
				ReferenceReplyPostName = sqlRecords.GetString(sqlRecords.GetOrdinal("ReferenceReplyPostName"));
			}
			if (!sqlRecords.IsDBNull(sqlRecords.GetOrdinal("ReferenceMentionPostName")))
			{
				ReferenceMentionPostName = sqlRecords.GetString(sqlRecords.GetOrdinal("ReferenceMentionPostName"));
			}
			if (!sqlRecords.IsDBNull(sqlRecords.GetOrdinal("ReferenceLikePostName")))
			{
				ReferenceLikePostName = sqlRecords.GetString(sqlRecords.GetOrdinal("ReferenceLikePostName"));
			}
			if (!sqlRecords.IsDBNull(sqlRecords.GetOrdinal("ResourceFileName")))
			{
				ResourceFileName = sqlRecords.GetString(sqlRecords.GetOrdinal("ResourceFileName"));
			}
			if (!sqlRecords.IsDBNull(sqlRecords.GetOrdinal("CreationTime")))
			{
				CreationTime = sqlRecords.GetDateTime(sqlRecords.GetOrdinal("CreationTime"));
			}
			if (!sqlRecords.IsDBNull(sqlRecords.GetOrdinal("LastUpdateTime")))
			{
				LastUpdateTime = sqlRecords.GetDateTime(sqlRecords.GetOrdinal("LastUpdateTime"));
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1127562u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "Microfeed.SPMFPDefinition.PopulateFromSqlRecord. Exception while retrieving values for Post Definition. Exception :[{0}]", ex.ToString());
			throw new MicrofeedException(SPMicrofeedStatusCode.SP_MFPD_DataBase_Exception, ex);
		}
	}

	internal string SearchTitleTemplateString(CultureInfo culture = null, bool isReply = false)
	{
		if (isReply)
		{
			return GetResourceString(culture, string.Format(CultureInfo.InvariantCulture, isReply ? "{0}_SearchReplyTitle" : "{0}_SearchTitle", new object[1] { DefinitionName }));
		}
		return GetResourceString(culture, string.Format(CultureInfo.InvariantCulture, isReply ? "{0}_SearchReplyTitle" : "{0}_SearchTitle", new object[1] { DefinitionName }));
	}

	internal string ContentTemplateString(CultureInfo culture = null, bool isReply = false)
	{
		if (isReply)
		{
			return GetResourceString(culture, string.Format(CultureInfo.InvariantCulture, isReply ? "{0}_ReplyContent" : "{0}_Content", new object[1] { DefinitionName }));
		}
		return GetResourceString(culture, string.Format(CultureInfo.InvariantCulture, isReply ? "{0}_ReplyContent" : "{0}_Content", new object[1] { DefinitionName }));
	}

	internal string ResourceString(string resourceName, CultureInfo culture = null)
	{
		return GetResourceString(culture, resourceName);
	}

	internal string PostImageUri(CultureInfo culture = null)
	{
		return GetResourceString(culture, string.Format(CultureInfo.InvariantCulture, "{0}_ImageFileName", new object[1] { DefinitionName }));
	}

	private void Initialize()
	{
		DefinitionId = 0L;
		DefinitionName = string.Empty;
		DefinitionVersion = 1;
		IsDefault = false;
		IsEnabled = true;
		CanReply = true;
		CanDelete = true;
		CanLike = true;
		CanLock = true;
		IsPrivate = true;
		CanHaveAttachments = false;
		RenderPostAuthorImage = true;
		SmallImageSizePreferred = false;
		PersistToPublishedFeed = true;
		PersistToCache = true;
		ReferenceReplyPostName = string.Empty;
		ReferenceMentionPostName = string.Empty;
		ReferenceLikePostName = string.Empty;
		ResourceFileName = string.Empty;
		CreationTime = DateTime.MinValue;
		LastUpdateTime = DateTime.MinValue;
		PersistToPrivateFolder = false;
		SecurityTrimContentUrl = false;
		IsUserPost = true;
		EnablePeopleList = false;
		IsNotification = false;
		CanFollowUp = true;
	}

	private int GetPostAttributes()
	{
		SPMicrofeedPostAttributes sPMicrofeedPostAttributes = SPMicrofeedPostAttributes.None;
		if (IsPrivate)
		{
			sPMicrofeedPostAttributes |= SPMicrofeedPostAttributes.IsPrivate;
		}
		if (IsDefault)
		{
			sPMicrofeedPostAttributes |= SPMicrofeedPostAttributes.IsDefault;
		}
		if (IsEnabled)
		{
			sPMicrofeedPostAttributes |= SPMicrofeedPostAttributes.IsEnabled;
		}
		if (CanReply)
		{
			sPMicrofeedPostAttributes |= SPMicrofeedPostAttributes.CanReply;
		}
		if (CanDelete)
		{
			sPMicrofeedPostAttributes |= SPMicrofeedPostAttributes.CanDelete;
		}
		if (CanLike)
		{
			sPMicrofeedPostAttributes |= SPMicrofeedPostAttributes.CanLike;
		}
		if (CanLock)
		{
			sPMicrofeedPostAttributes |= SPMicrofeedPostAttributes.CanLock;
		}
		if (CanHaveAttachments)
		{
			sPMicrofeedPostAttributes |= SPMicrofeedPostAttributes.CanHaveAttachments;
		}
		if (RenderPostAuthorImage)
		{
			sPMicrofeedPostAttributes |= SPMicrofeedPostAttributes.RenderPostAuthorImage;
		}
		if (SmallImageSizePreferred)
		{
			sPMicrofeedPostAttributes |= SPMicrofeedPostAttributes.SmallImageSizePreferred;
		}
		if (PersistToPublishedFeed)
		{
			sPMicrofeedPostAttributes |= SPMicrofeedPostAttributes.PersistToPublishedFeed;
		}
		if (PersistToCache)
		{
			sPMicrofeedPostAttributes |= SPMicrofeedPostAttributes.PersistToCache;
		}
		if (EnablePeopleList)
		{
			sPMicrofeedPostAttributes |= SPMicrofeedPostAttributes.EnablePeopleList;
		}
		if (IsUserPost)
		{
			sPMicrofeedPostAttributes |= SPMicrofeedPostAttributes.IsUserPost;
		}
		if (IsNotification)
		{
			sPMicrofeedPostAttributes |= SPMicrofeedPostAttributes.IsNotification;
		}
		if (CanFollowUp)
		{
			sPMicrofeedPostAttributes |= SPMicrofeedPostAttributes.CanFollowUp;
		}
		return (int)sPMicrofeedPostAttributes;
	}

	private int GetPostSecurityAttributes()
	{
		SPMicrofeedPostSecurityAttributes sPMicrofeedPostSecurityAttributes = SPMicrofeedPostSecurityAttributes.None;
		if (PersistToPrivateFolder)
		{
			sPMicrofeedPostSecurityAttributes |= SPMicrofeedPostSecurityAttributes.PersistToPrivateFolder;
		}
		if (SecurityTrimContentUrl)
		{
			sPMicrofeedPostSecurityAttributes |= SPMicrofeedPostSecurityAttributes.SecurityTrimContentUrl;
		}
		return (int)sPMicrofeedPostSecurityAttributes;
	}

	private void SetPostAttributes(SPMicrofeedPostAttributes postAttributes)
	{
		IsPrivate = (postAttributes & SPMicrofeedPostAttributes.IsPrivate) != 0;
		IsDefault = (postAttributes & SPMicrofeedPostAttributes.IsDefault) != 0;
		IsEnabled = (postAttributes & SPMicrofeedPostAttributes.IsEnabled) != 0;
		CanReply = (postAttributes & SPMicrofeedPostAttributes.CanReply) != 0;
		CanDelete = (postAttributes & SPMicrofeedPostAttributes.CanDelete) != 0;
		CanLike = (postAttributes & SPMicrofeedPostAttributes.CanLike) != 0;
		CanLock = (postAttributes & SPMicrofeedPostAttributes.CanLock) != 0;
		CanHaveAttachments = (postAttributes & SPMicrofeedPostAttributes.CanHaveAttachments) != 0;
		RenderPostAuthorImage = (postAttributes & SPMicrofeedPostAttributes.RenderPostAuthorImage) != 0;
		SmallImageSizePreferred = (postAttributes & SPMicrofeedPostAttributes.SmallImageSizePreferred) != 0;
		PersistToPublishedFeed = (postAttributes & SPMicrofeedPostAttributes.PersistToPublishedFeed) != 0;
		PersistToCache = (postAttributes & SPMicrofeedPostAttributes.PersistToCache) != 0;
		EnablePeopleList = (postAttributes & SPMicrofeedPostAttributes.EnablePeopleList) != 0;
		IsUserPost = (postAttributes & SPMicrofeedPostAttributes.IsUserPost) != 0;
		IsNotification = (postAttributes & SPMicrofeedPostAttributes.IsNotification) != 0;
		CanFollowUp = (postAttributes & SPMicrofeedPostAttributes.CanFollowUp) != 0;
	}

	private void SetSecurityAttributes(SPMicrofeedPostSecurityAttributes secAttributes)
	{
		PersistToPrivateFolder = (secAttributes & SPMicrofeedPostSecurityAttributes.PersistToPrivateFolder) != 0;
		SecurityTrimContentUrl = (secAttributes & SPMicrofeedPostSecurityAttributes.SecurityTrimContentUrl) != 0;
	}

	private string GetResourceString(CultureInfo culture, string resourceKey)
	{
		return GetResourceString(culture, resourceKey, ResourceFileName);
	}

	private string GetResourceString(CultureInfo culture, string resourceKey, string resourceFileName)
	{
		string text = string.Empty;
		culture = ((culture == null) ? CultureInfo.CurrentUICulture : culture);
		string key = string.Format(CultureInfo.InvariantCulture, "{0}_{1}", new object[2] { resourceKey, culture.LCID });
		try
		{
			if (m_ResourceStringCache.ContainsKey(key))
			{
				text = m_ResourceStringCache[key];
			}
			else
			{
				m_ResourceStringCache[key] = string.Empty;
				if (!string.IsNullOrWhiteSpace(resourceFileName))
				{
					resourceKey = resourceKey.Replace('.', '_');
					string text2 = string.Format(culture, "$Resources:{0},{1};", new object[2] { ResourceFileName, resourceKey });
					ULS.SendTraceTag(2488091u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMFPDefinition.GetResourceString, Fetching resource string for {0}.", text2);
					text = SPUtility.GetLocalizedString(text2, ResourceFileName, checked((uint)culture.LCID));
					if (text.StartsWith("$Resources:", StringComparison.OrdinalIgnoreCase))
					{
						text = string.Empty;
					}
					m_ResourceStringCache[key] = text;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2488092u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMFPDefinition.GetResourceString, Exception : {0}.", ex.ToString());
		}
		return text;
	}
}
