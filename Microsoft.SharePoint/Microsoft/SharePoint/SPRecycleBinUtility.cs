using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Text;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

internal static class SPRecycleBinUtility
{
	private interface ISPScopedRecycleBinAccessor
	{
		SqlSession SqlSession { get; }

		SPSqlCommand GetRecycleBinItemsByIdsCommand(out SPStoredProceduresContent.tvpDeleteTransactionData tvpDeleteTransactionData);

		SPRecycleBinItemCollection CreateRecycleBinItemCollection(object[,] recycleBinData, int rowCount);

		void CheckGetRecycleBinItemsPerms();
	}

	private class SPAdminScopedRecycleBinAccessor : ISPScopedRecycleBinAccessor
	{
		private SPSite m_site;

		public SqlSession SqlSession => m_site.SqlSession;

		internal SPAdminScopedRecycleBinAccessor(SPSite site)
		{
			if (site == null)
			{
				throw new ArgumentNullException("site");
			}
			m_site = site;
		}

		public SPSqlCommand GetRecycleBinItemsByIdsCommand(out SPStoredProceduresContent.tvpDeleteTransactionData tvpDeleteTransactionData)
		{
			return SPStoredProceduresContent.proc_GetAdminRecycleBinItemsByIds(m_site.ID, out tvpDeleteTransactionData);
		}

		public SPRecycleBinItemCollection CreateRecycleBinItemCollection(object[,] recycleBinData, int rowCount)
		{
			return new SPRecycleBinItemCollection(m_site, recycleBinData, rowCount, null);
		}

		public void CheckGetRecycleBinItemsPerms()
		{
			m_site.Request.CheckPermGetAdminRecycleBinItems(m_site.Url);
		}
	}

	private class SPUserScopedRecycleBinAccessor : ISPScopedRecycleBinAccessor
	{
		private SPWeb m_web;

		public SqlSession SqlSession => m_web.Site.SqlSession;

		internal SPUserScopedRecycleBinAccessor(SPWeb web)
		{
			if (web == null)
			{
				throw new ArgumentNullException("web");
			}
			m_web = web;
		}

		public SPSqlCommand GetRecycleBinItemsByIdsCommand(out SPStoredProceduresContent.tvpDeleteTransactionData tvpDeleteTransactionData)
		{
			return SPStoredProceduresContent.proc_GetRecycleBinItemsByIds(m_web.Site.ID, m_web.ID, m_web.CurrentUser.ID, out tvpDeleteTransactionData);
		}

		public SPRecycleBinItemCollection CreateRecycleBinItemCollection(object[,] recycleBinData, int rowCount)
		{
			return new SPRecycleBinItemCollection(m_web, recycleBinData, rowCount, null);
		}

		public void CheckGetRecycleBinItemsPerms()
		{
			m_web.Request.CheckPermGetRecycleBinItems(m_web.Url);
		}
	}

	public const int ERROR_DISK_FULL = 112;

	public const int ERROR_NOT_FOUND = 1168;

	public static int Delete(SPSite site, SPWeb web, Guid id)
	{
		if (web == null)
		{
			site.Request.ManageAdminRecycleBin(site.Url);
		}
		else
		{
			web.Request.ManageRecycleBin(web.Url);
		}
		return DeleteSingle(site, web, id);
	}

	private static int DeleteSingle(SPSite site, SPWeb web, Guid id)
	{
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_DeleteRecycleBinItem(site.ID, web?.ID ?? Guid.Empty, web?.CurrentUser.ID ?? 0, web?.CurrentSiteAppPrincipalId ?? 0, GetEffectiveRBThresholdRowCount(site), id.ToByteArray());
		sPSqlCommand.CommandTimeout = 1000;
		SqlSession sqlSession = site.SqlSession;
		sqlSession.ExecuteNonQuery(sPSqlCommand);
		return sPSqlCommand.ReturnValue;
	}

	public static void Delete(SPSite site, SPWeb web, Guid[] ids, bool ignoreNotFound, out int returnValue, out Guid failedItem)
	{
		if (web == null)
		{
			site.Request.ManageAdminRecycleBin(site.Url);
		}
		else
		{
			web.Request.ManageRecycleBin(web.Url);
		}
		DeleteMultiple(site, web, ids, ignoreNotFound, out returnValue, out failedItem);
	}

	private static void DeleteMultiple(SPSite site, SPWeb web, Guid[] ids, bool ignoreNotFound, out int returnValue, out Guid failedItem)
	{
		returnValue = 0;
		failedItem = Guid.Empty;
		if (ids.Length == 0)
		{
			return;
		}
		if (ids.Length == 1)
		{
			returnValue = DeleteSingle(site, web, ids[0]);
			if (ignoreNotFound && returnValue == 1168)
			{
				returnValue = 0;
			}
			else if (returnValue != 0)
			{
				failedItem = ids[0];
			}
			return;
		}
		int result;
		int num = Math.DivRem(ids.Length, 10, out result);
		if (result > 0)
		{
			num++;
		}
		for (int i = 0; i < num; i++)
		{
			DeleteHelper(site, web, ids, i * 10, i * 10 + 10, ignoreNotFound, out returnValue, out failedItem);
			if (returnValue != 0)
			{
				break;
			}
		}
	}

	private static void DeleteHelper(SPSite site, SPWeb web, Guid[] ids, int startIndex, int endIndex, bool ignoreNotFound, out int returnValue, out Guid failedItem)
	{
		SPStoredProceduresContent.tvpDeleteTransactionData DeleteTransactionData;
		SqlParameter FailedDeleteTransactionId;
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_DeleteRecycleBinItemTVP(site.ID, web?.ID ?? Guid.Empty, web?.CurrentUser.ID ?? 0, web?.CurrentSiteAppPrincipalId ?? 0, GetEffectiveRBThresholdRowCount(site), ignoreNotFound, out DeleteTransactionData, out FailedDeleteTransactionId);
		sPSqlCommand.CommandTimeout = 1000;
		for (int i = startIndex; i < ids.Length && i < endIndex; i++)
		{
			if (!(ids[i] == Guid.Empty))
			{
				DeleteTransactionData.Add(ids[i].ToByteArray());
			}
		}
		SqlSession sqlSession = site.SqlSession;
		sqlSession.ExecuteNonQuery(sPSqlCommand);
		returnValue = sPSqlCommand.ReturnValue;
		if (returnValue == 0)
		{
			failedItem = Guid.Empty;
		}
		else
		{
			failedItem = (Guid)FailedDeleteTransactionId.Value;
		}
	}

	private static int AttemptToMoveToSecondStage(SPSite site, SPWeb web, Guid id, out long spaceRequired)
	{
		SqlParameter SpaceRequired;
		SqlParameter DiskUsedBefore;
		SqlParameter DiskUsedAfter;
		SqlParameter MaxSSDiskSpace;
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_MoveRecycleBinItemToSecondStage(site.ID, web?.ID ?? Guid.Empty, web?.CurrentUser.ID ?? 0, web?.CurrentSiteAppPrincipalId ?? 0, GetEffectiveRBThresholdRowCount(site), id.ToByteArray(), site.WebApplication.SecondStageRecycleBinQuota, out SpaceRequired, out DiskUsedBefore, out DiskUsedAfter, out MaxSSDiskSpace);
		SqlSession sqlSession = site.SqlSession;
		sqlSession.ExecuteNonQuery(sPSqlCommand);
		if (sPSqlCommand.ReturnValue == 112)
		{
			spaceRequired = (long)SpaceRequired.Value;
		}
		else
		{
			spaceRequired = 0L;
			double num = Convert.ToDouble(DiskUsedBefore.Value, CultureInfo.InvariantCulture);
			double num2 = Convert.ToDouble(DiskUsedAfter.Value, CultureInfo.InvariantCulture);
			double num3 = Convert.ToDouble(MaxSSDiskSpace.Value, CultureInfo.InvariantCulture);
			if (num2 > 0.0 && num3 > 0.0 && num / num3 < 0.9 && num2 / num3 > 0.9)
			{
				ULSEvent.eventWSSSecondStageRecycleFull.Send(site.Url);
			}
		}
		return sPSqlCommand.ReturnValue;
	}

	public static bool MoveToSecondStage(SPSite site, SPWeb web, Guid id)
	{
		if (web == null)
		{
			site.Request.ManageAdminRecycleBin(site.Url);
		}
		else
		{
			web.Request.ManageRecycleBin(web.Url);
		}
		long spaceRequired;
		switch (AttemptToMoveToSecondStage(site, web, id, out spaceRequired))
		{
		case 112:
			FreeSecondStageQuota(site, spaceRequired);
			AttemptToMoveToSecondStage(site, web, id, out spaceRequired);
			return true;
		case 1168:
			return false;
		default:
			throw new SPException(SPResource.GetString("UnknownRecycleBinError"));
		case 0:
			return true;
		}
	}

	private static void FreeSecondStageQuota(SPSite site, long quota)
	{
		List<Guid> list = new List<Guid>();
		using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_EnumRecycleBinToFreeSecondStageQuota(site.ID))
		{
			SqlSession sqlSession = site.SqlSession;
			long num = 0L;
			using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sPSqlCommand);
			while (sqlDataReader.Read())
			{
				Guid guid = sqlDataReader.GetGuid(0);
				num += sqlDataReader.GetInt64(1);
				list.Add(guid);
				if (num >= quota)
				{
					break;
				}
			}
		}
		DeleteMultiple(site, null, list.ToArray(), ignoreNotFound: true, out var _, out var _);
	}

	private static void GetErrorFieldsInfo(SPRecycleBinRestoreErrorData errorData, out string listTitle, out string invalidFields)
	{
		listTitle = null;
		invalidFields = null;
		if (errorData.ItemType == SPRecycleBinItemType.Web)
		{
			return;
		}
		StringBuilder stringBuilder = new StringBuilder();
		SPWeb lastItemWeb = errorData.LastItemWeb;
		Guid containerId = errorData.ContainerId;
		using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
		{
			try
			{
				SPList sPList = lastItemWeb.Lists[containerId];
				if (!sPList.DoesUserHavePermissions(SPBasePermissions.ViewListItems))
				{
					return;
				}
				bool flag = true;
				foreach (Guid invalidFieldId in errorData.InvalidFieldIds)
				{
					SPField sPField = sPList.Fields[invalidFieldId];
					if (!flag)
					{
						stringBuilder.Append(", ");
					}
					stringBuilder.Append(sPField.Title);
					flag = false;
				}
				listTitle = sPList.Title;
				invalidFields = stringBuilder.ToString();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1664250218u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Exception thrown while accessing fields list. Details: " + ex.Message);
				listTitle = null;
				invalidFields = null;
			}
		}
	}

	internal static SPRecycleBinItemCollection GetRecycleBinItemsByIds(SPSite site, SPWeb web, Guid[] ids)
	{
		ISPScopedRecycleBinAccessor scopedRecycleBinAccessor = GetScopedRecycleBinAccessor(site, web);
		scopedRecycleBinAccessor.CheckGetRecycleBinItemsPerms();
		try
		{
			int num = 0;
			int num2 = 18;
			object[,] array = null;
			SPStoredProceduresContent.tvpDeleteTransactionData tvpDeleteTransactionData;
			using SPSqlCommand sPSqlCommand = scopedRecycleBinAccessor.GetRecycleBinItemsByIdsCommand(out tvpDeleteTransactionData);
			if (tvpDeleteTransactionData == null)
			{
				throw new InvalidOperationException("Unable to fetch tvpDeleteTransactionData");
			}
			foreach (Guid guid in ids)
			{
				tvpDeleteTransactionData.Add(guid.ToByteArray());
			}
			SqlSession sqlSession = scopedRecycleBinAccessor.SqlSession;
			using (SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
			{
				List<object[]> list = new List<object[]>();
				while (sqlDataReader.Read())
				{
					object[] array2 = new object[num2];
					array2[0] = ((!sqlDataReader.IsDBNull(0)) ? sqlDataReader.GetString(0) : null);
					array2[1] = ((!sqlDataReader.IsDBNull(1)) ? sqlDataReader.GetString(1) : null);
					array2[2] = ((!sqlDataReader.IsDBNull(2)) ? sqlDataReader.GetString(2) : null);
					array2[3] = ((!sqlDataReader.IsDBNull(3)) ? sqlDataReader.GetInt32(3) : 0);
					array2[4] = null;
					array2[5] = null;
					array2[6] = SPUtility.CreateSqlStringFromDateTime(default(DateTime));
					array2[7] = 0L;
					array2[8] = ((!sqlDataReader.IsDBNull(8)) ? sqlDataReader.GetInt32(8) : 0);
					array2[9] = null;
					array2[10] = null;
					array2[11] = null;
					if (!sqlDataReader.IsDBNull(11))
					{
						byte[] array3 = new byte[16];
						sqlDataReader.GetBytes(11, 0L, array3, 0, 16);
						array2[11] = array3;
					}
					array2[12] = (byte)((!sqlDataReader.IsDBNull(12)) ? sqlDataReader.GetByte(12) : 0);
					array2[13] = (byte)((!sqlDataReader.IsDBNull(13)) ? sqlDataReader.GetByte(13) : 0);
					array2[14] = (byte)((!sqlDataReader.IsDBNull(14)) ? sqlDataReader.GetByte(14) : 0);
					array2[15] = null;
					array2[16] = null;
					array2[17] = ((!sqlDataReader.IsDBNull(17)) ? sqlDataReader.GetGuid(17).ToByteArray() : null);
					_ = sqlDataReader.FieldCount;
					list.Add(array2);
					num++;
				}
				array = new object[num2, num];
				int num3 = 0;
				foreach (object[] item in list)
				{
					for (int j = 0; j < num2; j++)
					{
						array[j, num3] = item[j];
					}
					num3++;
				}
			}
			return scopedRecycleBinAccessor.CreateRecycleBinItemCollection(array, num);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8943433u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "{0}", ex.ToString());
			throw;
		}
	}

	internal static void ThrowAppropriateRestoreException(SPRecycleBinRestoreErrorData errorData)
	{
		SPRecycleBinItemType sPRecycleBinItemType = errorData.ItemType;
		int exceptionCode = errorData.ExceptionCode;
		string exceptionMessage = errorData.ExceptionMessage;
		string text = null;
		string itemTitle = errorData.ItemTitle;
		string itemDirName = errorData.ItemDirName;
		string itemLeafName = errorData.ItemLeafName;
		switch (exceptionCode)
		{
		case -2147022917:
		{
			string text6 = null;
			if (sPRecycleBinItemType == SPRecycleBinItemType.CascadeParent)
			{
				sPRecycleBinItemType = errorData.CascadeParent.OriginalItemType;
			}
			switch (sPRecycleBinItemType)
			{
			case SPRecycleBinItemType.File:
				text6 = "RecycleBinFileMissingContainerError";
				break;
			case SPRecycleBinItemType.Folder:
				text6 = "RecycleBinFolderMissingContainerError";
				break;
			case SPRecycleBinItemType.FileVersion:
				text6 = "RecycleBinFileVersionMissingContainerError";
				break;
			case SPRecycleBinItemType.ListItem:
				text6 = "RecycleBinListItemMissingContainerError";
				break;
			case SPRecycleBinItemType.Attachment:
				text6 = "RecycleBinAttachmentMissingContainerError";
				break;
			case SPRecycleBinItemType.Web:
				text6 = "RecycleBinWebMissingContainerError";
				break;
			}
			if (text6 != null)
			{
				SQM.DpIncrementOne(SQMDP.DATAID_RECYCLERESTOREOTHERCONFLICTS);
				text = SPResource.GetString(text6, string.IsNullOrEmpty(itemTitle) ? SPRecycleBinItem.GetTitleAlternative(itemLeafName) : itemTitle, itemTitle);
				if (errorData.IsCascadeRestoreOperation)
				{
					text = SPResource.GetString("RecycleBinCascadeRestoreError", string.IsNullOrEmpty(errorData.CascadeParent.Title) ? SPRecycleBinItem.GetTitleAlternative(errorData.CascadeParent.LeafName) : errorData.CascadeParent.Title, text);
				}
				throw new SPException(text, exceptionCode);
			}
			break;
		}
		case -2147024713:
		{
			string text7 = null;
			switch (sPRecycleBinItemType)
			{
			case SPRecycleBinItemType.List:
				text7 = "RecycleBinListNameConflictError";
				break;
			case SPRecycleBinItemType.App:
				text7 = "RecycleBinAppRestoreConflict";
				break;
			}
			if (text7 != null)
			{
				SQM.DpIncrementOne(SQMDP.DATAID_RECYCLERESTORENAMECONFLICTS);
				throw new SPException(SPResource.GetString(text7, itemTitle, itemDirName), exceptionCode);
			}
			break;
		}
		case -2147024816:
		{
			string text2 = null;
			string text3 = itemTitle;
			string text4 = itemDirName;
			switch (sPRecycleBinItemType)
			{
			case SPRecycleBinItemType.File:
				text2 = "RecycleBinFileNameConflictError";
				break;
			case SPRecycleBinItemType.Folder:
				text2 = "RecycleBinFolderNameConflictError";
				break;
			case SPRecycleBinItemType.List:
				try
				{
					string text5 = SPUtility.StoreUrlComponentsToServerUrl(itemDirName, itemLeafName);
					text4 = text5;
					SPWeb lastItemWeb = errorData.LastItemWeb;
					SPList list = lastItemWeb.GetList(text5);
					if (list != null)
					{
						text3 = list.Title;
					}
				}
				catch (Exception)
				{
				}
				text2 = "RecycleBinListFolderNameConflictError";
				break;
			}
			if (text2 != null)
			{
				SQM.DpIncrementOne(SQMDP.DATAID_RECYCLERESTORENAMECONFLICTS);
				text = SPResource.GetString(text2, text3, text4);
				if (errorData.IsCascadeRestoreOperation)
				{
					text = SPResource.GetString("RecycleBinCascadeRestoreError", errorData.CascadeParent.Title, text);
				}
				throw new SPException(text, exceptionCode);
			}
			break;
		}
		}
		SQM.DpIncrementOne(SQMDP.DATAID_RECYCLERESTOREOTHERCONFLICTS);
		switch (exceptionCode)
		{
		case -2130575168:
		{
			string text9 = null;
			string name2 = null;
			switch (sPRecycleBinItemType)
			{
			case SPRecycleBinItemType.ListItem:
				text9 = "RecycleBinItemDuplicateFieldError";
				name2 = "RecycleBinItemDuplicateFieldErrorGeneric";
				break;
			case SPRecycleBinItemType.File:
				text9 = "RecycleBinFileDuplicateFieldError";
				name2 = "RecycleBinFileDuplicateFieldErrorGeneric";
				break;
			case SPRecycleBinItemType.Folder:
				text9 = "RecycleBinFolderDuplicateFieldError";
				name2 = "RecycleBinFolderDuplicateFieldErrorGeneric";
				break;
			}
			if (text9 != null)
			{
				string listTitle2 = null;
				string invalidFields2 = null;
				GetErrorFieldsInfo(errorData, out listTitle2, out invalidFields2);
				text = ((listTitle2 != null && invalidFields2 != null) ? SPResource.GetString(text9, itemTitle, invalidFields2, listTitle2) : SPResource.GetString(name2, itemTitle));
				if (errorData.IsCascadeRestoreOperation)
				{
					text = SPResource.GetString("RecycleBinCascadeRestoreError", string.IsNullOrEmpty(errorData.CascadeParent.Title) ? SPRecycleBinItem.GetTitleAlternative(errorData.CascadeParent.LeafName) : errorData.CascadeParent.Title, text);
				}
				throw new SPException(text, exceptionCode);
			}
			break;
		}
		case -2130575156:
		{
			string text8 = null;
			string name = null;
			switch (sPRecycleBinItemType)
			{
			case SPRecycleBinItemType.ListItem:
				text8 = "RecycleBinItemInvalidLookupParentError";
				name = "RecycleBinItemInvalidLookupParentErrorGeneric";
				break;
			case SPRecycleBinItemType.File:
				text8 = "RecycleBinFileInvalidLookupParentError";
				name = "RecycleBinFileInvalidLookupParentErrorGeneric";
				break;
			case SPRecycleBinItemType.Folder:
				text8 = "RecycleBinFolderInvalidLookupParentError";
				name = "RecycleBinFolderInvalidLookupParentErrorGeneric";
				break;
			}
			if (text8 != null)
			{
				string listTitle = null;
				string invalidFields = null;
				GetErrorFieldsInfo(errorData, out listTitle, out invalidFields);
				text = ((listTitle != null && invalidFields != null) ? SPResource.GetString(text8, itemTitle, invalidFields, listTitle) : SPResource.GetString(name, itemTitle));
				if (errorData.IsCascadeRestoreOperation)
				{
					text = SPResource.GetString("RecycleBinCascadeRestoreError", errorData.CascadeParent.Title, text);
				}
				throw new SPException(text, exceptionCode);
			}
			break;
		}
		}
		string strMessage = ((exceptionCode == -2130575223) ? exceptionMessage : ((exceptionCode != -2147024816 || sPRecycleBinItemType != SPRecycleBinItemType.ListItem) ? SPResource.GetString("GenericRecycleBinRestoreError", itemTitle) : SPResource.GetString("RecycleBinSurveyItemExists")));
		throw new SPException(strMessage, exceptionCode);
	}

	public static SPRecycleBinItemCollection GetRecycleBinItems(SPSite site, SPWeb web, SPRecycleBinQuery query)
	{
		SPRecycleBinOrderBy orderBy = query.OrderBy;
		int rowLimit = query.RowLimit;
		if (query.ItemCollectionPosition == null)
		{
			throw new ArgumentNullException("query.ItemCollectionPosition");
		}
		if (orderBy < SPRecycleBinOrderBy.Min || orderBy > SPRecycleBinOrderBy.None)
		{
			throw new ArgumentOutOfRangeException("query.OrderBy");
		}
		if (rowLimit <= 0)
		{
			throw new ArgumentOutOfRangeException("query.RowLimit");
		}
		if (orderBy == SPRecycleBinOrderBy.None && query.ItemCollectionPosition != SPRecycleBinItemCollectionPosition.FirstPage)
		{
			throw new ArgumentException("SPRecycleBinOrderBy.None can be used only with SPRecycleBinItemCollectionPosition.FirstPage", "query", null);
		}
		Guid guid = Guid.Empty;
		string text = null;
		object varLastValue = null;
		if (query.ItemCollectionPosition != SPRecycleBinItemCollectionPosition.FirstPage)
		{
			string[] array = query.ItemCollectionPosition.PagingInfo.Split(new char[2] { '=', '&' }, 1204);
			int num = array.Length;
			for (int i = 0; i < num - 1; i++)
			{
				string text2 = array[i];
				string text3 = SPHttpUtility.UrlKeyValueDecode(array[i + 1]);
				switch (text2)
				{
				case "id":
					guid = new Guid(text3);
					break;
				case "title":
					text = text3;
					break;
				case "searchValue":
					varLastValue = orderBy switch
					{
						SPRecycleBinOrderBy.DeletedDate => DateTime.Parse(text3, CultureInfo.InvariantCulture), 
						SPRecycleBinOrderBy.Size => Convert.ToInt32(text3, CultureInfo.InvariantCulture), 
						_ => text3, 
					};
					break;
				}
			}
			if (guid == Guid.Empty || text == null)
			{
				throw new ArgumentOutOfRangeException("searchPosition");
			}
		}
		object pvarItems;
		uint pdwNumberOfItems;
		if (site != null)
		{
			site.Request.GetAdminRecycleBinItemsForUI(site.Url, query.ItemState == SPRecycleBinItemState.SecondStageRecycleBin, (uint)query.OrderBy, query.IsAscending, query.ItemCollectionPosition == SPRecycleBinItemCollectionPosition.FirstPage, varLastValue, text, guid, (uint)(rowLimit + 1), out pvarItems, out pdwNumberOfItems);
		}
		else
		{
			if (web == null)
			{
				throw new SPException("Internal Error");
			}
			web.Request.GetRecycleBinItemsForUI(web.Url, (uint)query.OrderBy, query.IsAscending, query.ItemCollectionPosition == SPRecycleBinItemCollectionPosition.FirstPage, varLastValue, text, guid, (uint)(rowLimit + 1), out pvarItems, out pdwNumberOfItems);
		}
		object[,] array2 = (object[,])pvarItems;
		if (pdwNumberOfItems <= rowLimit)
		{
			if (site != null)
			{
				return new SPRecycleBinItemCollection(site, array2, (int)pdwNumberOfItems, null);
			}
			return new SPRecycleBinItemCollection(web, array2, (int)pdwNumberOfItems, null);
		}
		string text4 = null;
		text4 = orderBy switch
		{
			SPRecycleBinOrderBy.Min => null, 
			SPRecycleBinOrderBy.DirName => (string)array2[1, rowLimit], 
			SPRecycleBinOrderBy.Author => (string)array2[4, rowLimit], 
			SPRecycleBinOrderBy.DeletedDate => SPUtility.CreateDateTimeFromSqlString((string)array2[6, rowLimit]).ToString(CultureInfo.InvariantCulture), 
			SPRecycleBinOrderBy.Size => array2[7, rowLimit].ToString(), 
			SPRecycleBinOrderBy.DeletedBy => (string)array2[9, rowLimit], 
			_ => throw new ArgumentOutOfRangeException("query.OrderBy"), 
		};
		text = (string)array2[0, rowLimit];
		guid = new Guid((byte[])array2[11, rowLimit]);
		StringBuilder stringBuilder = new StringBuilder(100);
		stringBuilder.Append("id=");
		stringBuilder.Append(guid);
		stringBuilder.Append("&title=");
		stringBuilder.Append(SPEncode.UrlEncode(text));
		stringBuilder.Append("&searchValue=");
		stringBuilder.Append(SPEncode.UrlEncode(text4));
		SPRecycleBinItemCollectionPosition itemCollectionPosition = new SPRecycleBinItemCollectionPosition(stringBuilder.ToString());
		if (site != null)
		{
			return new SPRecycleBinItemCollection(site, array2, rowLimit, itemCollectionPosition);
		}
		return new SPRecycleBinItemCollection(web, array2, rowLimit, itemCollectionPosition);
	}

	private static int GetEffectiveRBThresholdRowCount(SPSite site)
	{
		int num = 0;
		if (!site.WebApplication.CurrentUserIgnoreThrottle())
		{
			num = (int)site.WebApplication.MaxItemsPerThrottledOperation;
			if (!site.WebApplication.Farm.ServerDebugFlags.Contains(5001))
			{
				int num2 = num * 20;
				if (num2 > num)
				{
					num = num2;
				}
			}
		}
		return num;
	}

	private static ISPScopedRecycleBinAccessor GetScopedRecycleBinAccessor(SPSite site, SPWeb web)
	{
		if (web != null)
		{
			return new SPUserScopedRecycleBinAccessor(web);
		}
		if (site != null)
		{
			return new SPAdminScopedRecycleBinAccessor(site);
		}
		throw new InvalidOperationException("both site and web cannot be null");
	}
}
