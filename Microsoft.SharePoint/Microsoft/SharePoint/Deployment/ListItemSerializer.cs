using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Runtime.Serialization;
using System.Text;
using System.Xml;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Deployment;

internal sealed class ListItemSerializer : DeploymentSerializationSurrogate
{
	protected override void GetDataFromDataSet(object obj, SerializationInfo info, StreamingContext context)
	{
		ExportObject exportObject = obj as ExportObject;
		InitializeExport(info, context.Context as ExportStreamingContext);
		InitializeLoggerObject(SPDeploymentObjectType.ListItem, exportObject);
		SPWeb web = base.ExportObjectManager.GetWeb(exportObject.ParentWebId);
		DataRow dataRow = exportObject.DataSet.Tables[0].Rows[exportObject.DataSetRow];
		if (web == null || !SecurityCheck.OnListItemExport(base.ExportContext, dataRow.ItemArray[31]))
		{
			exportObject.IgnoreForExport = true;
			return;
		}
		if (!(dataRow.ItemArray[23] is DBNull))
		{
			SPContentTypeId sPContentTypeId = new SPContentTypeId(dataRow.ItemArray[23] as byte[]);
			if (sPContentTypeId.IsChildOf(SPBuiltInContentTypeId.WorkflowTask) || sPContentTypeId.IsChildOf(SPBuiltInContentTypeId.WorkflowHistory))
			{
				exportObject.IgnoreForExport = true;
				return;
			}
		}
		base.ExportSettings.Logger.Log(DeploymentLogSeverity.Progress, base.LoggerObject, SPResource.GetString("ListItemImportExport", SPResource.GetString("Exporting"), (string)dataRow.ItemArray[4] + "?id=" + ((int)dataRow.ItemArray[6]).ToString(CultureInfo.InvariantCulture)));
		string url = exportObject.Url;
		string value = SPUtility.ConvertToServiceRelUrl(url, web.ServerRelativeUrl);
		info.AddValue("FileUrl", value);
		switch (int.Parse(dataRow.ItemArray[27].ToString(), CultureInfo.InvariantCulture))
		{
		case 0:
			info.AddValue("DocType", "File");
			break;
		case 1:
			info.AddValue("DocType", "Folder");
			break;
		default:
			info.AddValue("DocType", "Unknown");
			break;
		}
		info.AddValue("ParentFolderId", dataRow.ItemArray[28]);
		if (!(dataRow.ItemArray[17] is DBNull))
		{
			info.AddValue("Order", dataRow.ItemArray[17]);
		}
		if (!(dataRow.ItemArray[24] is DBNull))
		{
			info.AddValue("ThreadIndex", SPUtility.HexStringFromBytes(dataRow.ItemArray[24] as byte[]));
		}
		ProcessUserSolutions(dataRow, info);
		SaveListItem(dataRow, "ListItemRelation", "ListItemMvlRelation", info, web, base.ExportObjectManager);
		Guid listId = (Guid)dataRow.ItemArray[3];
		if (base.ExportSettings.IncludeVersions > SPIncludeVersions.LastMajor || (base.ExportObjectManager.IsNonDocumentLibraryWithModeration(listId) && base.ExportObjectManager.GetEffectiveIncludeVersions(listId) > SPIncludeVersions.LastMajor))
		{
			GetListItemVersionsFromDataSet(exportObject, dataRow, info);
		}
		DataRow[] childRows = dataRow.GetChildRows("AttachmentsRelation");
		if (childRows.Length > 0)
		{
			info.AddValue("Attachments", childRows, typeof(SPAttachmentCollection));
		}
		GetLinksFromDataSet(dataRow, info);
		GetEventReceiversFromDataSet(dataRow, info);
	}

	private static bool IsAuthorInfo(string field)
	{
		if (!field.Equals("Modified_x0020_By") && !field.Equals("Last_x0020_Modified") && !field.Equals("Created_x0020_By"))
		{
			return field.Equals("Created_x0020_Date");
		}
		return true;
	}

	private static void SaveLookupMapInfo(ExportObjectManager objectManager, ListItemLookupField lookupField, int lookupItemId)
	{
		DeploymentLookupList deploymentLookupList;
		if (!objectManager.LookupListMap.ContainsKey(lookupField.LookupListId))
		{
			string text = null;
			if (objectManager.ListToRootFolderMap.ContainsKey(lookupField.LookupListId))
			{
				text = objectManager.ListToRootFolderMap[lookupField.LookupListId];
			}
			deploymentLookupList = new DeploymentLookupList(lookupField.LookupListId, text, text != null);
			objectManager.LookupListMap.Add(lookupField.LookupListId, deploymentLookupList);
		}
		else
		{
			deploymentLookupList = objectManager.LookupListMap[lookupField.LookupListId];
		}
		if (!deploymentLookupList.Items.ContainsKey(lookupItemId))
		{
			deploymentLookupList.Items.Add(lookupItemId, new DeploymentLookupItem(lookupItemId));
		}
	}

	private static void ProcessUserSolutions(DataRow liData, SerializationInfo info)
	{
		DataRow[] childRows = liData.GetChildRows("UserSolutionRelation");
		if (childRows.Length > 0)
		{
			info.AddValue("UserSolutionActivated", childRows[0].ItemArray[1]);
		}
	}

	internal static void SaveListItem(DataRow liData, string relation, string mvlRelation, SerializationInfo info, SPWeb parentWeb, ExportObjectManager objectManager)
	{
		info.AddValue("Id", liData.ItemArray[0]);
		info.AddValue("ParentWebId", parentWeb.ID);
		Guid guid = (Guid)liData.ItemArray[3];
		info.AddValue("ParentListId", guid);
		string text = (string)liData.ItemArray[5];
		info.AddValue("Name", text);
		string text2 = (string)liData.ItemArray[4];
		info.AddValue("DirName", text2);
		int num = (int)liData.ItemArray[6];
		info.AddValue("IntId", num);
		DataRow[] childRows = liData.GetChildRows(relation);
		DataRow[] childRows2 = liData.GetChildRows(mvlRelation);
		if (!(liData.ItemArray[26] is DBNull))
		{
			Guid guid2 = (Guid)liData.ItemArray[26];
			info.AddValue("DocId", guid2);
			if (objectManager.LookupListMap.ContainsKey(guid) && objectManager.LookupListMap[guid].Items.ContainsKey(num))
			{
				DeploymentLookupItem deploymentLookupItem = objectManager.LookupListMap[guid].Items[num];
				deploymentLookupItem.Url = "/" + text2 + "/" + text;
				deploymentLookupItem.DocId = guid2;
				deploymentLookupItem.IncludedInPackage = true;
			}
		}
		if (childRows.Length != 0)
		{
			string value = childRows[0].ItemArray[4].ToString();
			info.AddValue("Version", value);
		}
		info.AddValue("ContentTypeId", new SPContentTypeId(liData.ItemArray[23] as byte[]).ToString());
		ListItemFieldHelper listFieldHelper = objectManager.ListFieldHelper;
		ListItemFieldCollection listItemFieldCollection = new ListItemFieldCollection(listFieldHelper.ListId);
		foreach (ListItemField field in listFieldHelper.Fields)
		{
			ListItemLookupField listItemLookupField = field as ListItemLookupField;
			bool flag = listItemLookupField?.IsMultiValue ?? false;
			bool flag2 = listItemLookupField?.IsUserLookup ?? false;
			if (listItemLookupField != null && listItemLookupField.LookupListId == Guid.Empty)
			{
				listItemLookupField.LookupListId = guid;
			}
			object value2 = DBNull.Value;
			int num2 = -1;
			if (!flag && childRows.Length > field.Row && childRows[field.Row].Table.Columns[field.SqlAlias] != null)
			{
				num2 = childRows[field.Row].Table.Columns[field.SqlAlias].Ordinal;
			}
			if (flag)
			{
				StringBuilder stringBuilder = new StringBuilder();
				bool flag3 = true;
				bool flag4 = false;
				for (int i = 0; i < childRows2.Length; i++)
				{
					if (!((Guid)childRows2[i].ItemArray[2] == listItemLookupField.Id))
					{
						continue;
					}
					object obj = childRows2[i].ItemArray[3];
					if (obj != null && !(obj is DBNull))
					{
						flag4 = true;
						if (!flag2)
						{
							SaveLookupMapInfo(objectManager, listItemLookupField, (int)obj);
						}
						if (flag3)
						{
							stringBuilder.AppendFormat("{0};# ", (int)obj);
							flag3 = false;
						}
						else
						{
							stringBuilder.AppendFormat(";#{0};# ", (int)obj);
						}
						if (flag2)
						{
							objectManager.AddUserGroupLookup((int)obj);
						}
					}
				}
				value2 = ((!flag4) ? ((IConvertible)DBNull.Value) : ((IConvertible)string.Format(CultureInfo.InvariantCulture, "{0};{1}", new object[2]
				{
					stringBuilder.ToString(),
					flag2 ? "UserInfo" : listItemLookupField.LookupListId.ToString()
				})));
			}
			else if (IsAuthorInfo(field.Name) || num2 == -1)
			{
				value2 = DBNull.Value;
			}
			else if (flag2)
			{
				object obj2 = childRows[field.Row].ItemArray[num2];
				if (obj2 == null || obj2 is DBNull)
				{
					value2 = DBNull.Value;
				}
				else
				{
					objectManager.AddUserGroupLookup((int)obj2);
					value2 = string.Format(CultureInfo.InvariantCulture, "{0};{1}", new object[2]
					{
						(int)obj2,
						"UserInfo"
					});
				}
			}
			else if (listItemLookupField != null && listItemLookupField.LookupListId != Guid.Empty)
			{
				if (!(childRows[field.Row].ItemArray[num2] is DBNull) && childRows[field.Row].ItemArray[num2] is int && (int)childRows[field.Row].ItemArray[num2] != 0)
				{
					int lookupItemId = (int)childRows[field.Row].ItemArray[num2];
					SaveLookupMapInfo(objectManager, listItemLookupField, lookupItemId);
					value2 = string.Format(CultureInfo.InvariantCulture, "{0};{1}", new object[2]
					{
						lookupItemId.ToString(CultureInfo.InvariantCulture),
						listItemLookupField.LookupListId.ToString()
					});
				}
				else
				{
					value2 = DBNull.Value;
				}
			}
			else
			{
				value2 = childRows[field.Row].ItemArray[num2];
				if (field.HasSqlColumnName2)
				{
					object obj3 = DBNull.Value;
					if (childRows.Length > field.Row2 && childRows[field.Row2].Table.Columns[field.SqlColumnName2] != null)
					{
						obj3 = childRows[field.Row2].ItemArray[childRows[field.Row2].Table.Columns[field.SqlColumnName2].Ordinal];
					}
					string value3 = null;
					string value4 = null;
					if (!(value2 is DBNull))
					{
						value3 = string.Format(CultureInfo.InvariantCulture, "{0}", new object[1] { value2 });
					}
					if (!(obj3 is DBNull))
					{
						value4 = string.Format(CultureInfo.InvariantCulture, "{0}", new object[1] { obj3 });
					}
					if (!string.IsNullOrEmpty(value3))
					{
						listItemFieldCollection.Add(new ListItemFieldValue(field, value3, value4));
					}
					else
					{
						listItemFieldCollection.Add(new ListItemFieldValue(field, null));
					}
					continue;
				}
			}
			if (value2 is DBNull)
			{
				listItemFieldCollection.Add(new ListItemFieldValue(field, null));
			}
			else if (field.SqlColumnName.StartsWith("geography", StringComparison.OrdinalIgnoreCase))
			{
				if (!SPFieldGeolocation.IsSqlClrTypesAssemblyInstalled())
				{
					throw new SPException(SPResource.GetString("SqlClrTypesAssemblyNotPresentPrime", text2));
				}
				string value5 = SPFieldGeolocation.ConvertHexToWellKnownText(SPUtility.HexStringFromBytes(value2 as byte[]));
				listItemFieldCollection.Add(new ListItemFieldValue(field, value5, null));
			}
			else
			{
				listItemFieldCollection.Add(new ListItemFieldValue(field, string.Format(CultureInfo.InvariantCulture, "{0}", new object[1] { value2 })));
			}
		}
		if (!(liData.ItemArray[18] is DBNull))
		{
			ListItemFieldValue listItemFieldValue = new ListItemFieldValue(new ListItemField("InstanceID", string.Empty), string.Format(CultureInfo.InvariantCulture, "{0}", new object[1] { liData.ItemArray[18] }));
			listItemFieldValue.Id = SPBuiltInFieldId.InstanceID;
			listItemFieldCollection.Add(listItemFieldValue);
		}
		if (!(liData.ItemArray[9] is DBNull))
		{
			info.AddValue("Author", liData.ItemArray[9]);
			objectManager.AddUserGroupLookup((int)liData.ItemArray[9], bIsGroup: false);
		}
		if (!(liData.ItemArray[10] is DBNull))
		{
			info.AddValue("ModifiedBy", liData.ItemArray[10]);
			objectManager.AddUserGroupLookup((int)liData.ItemArray[10], bIsGroup: false);
		}
		info.AddValue("TimeLastModified", liData.ItemArray[11]);
		info.AddValue("TimeCreated", liData.ItemArray[12]);
		if (!(liData.ItemArray[32] is DBNull))
		{
			info.AddValue("UserLoginName", liData.ItemArray[32]);
		}
		if (!(liData.ItemArray[33] is DBNull))
		{
			info.AddValue("GroupName", liData.ItemArray[33]);
		}
		int num3 = (int)liData.ItemArray[15];
		info.AddValue("ModerationStatus", Enum.Parse(typeof(SPModerationStatusType), num3.ToString(CultureInfo.InvariantCulture)));
		info.AddValue("Fields", listItemFieldCollection, typeof(ListItemFieldCollection));
	}

	private void GetListItemVersionsFromDataSet(ExportObject exportObject, DataRow listItemMetaData, SerializationInfo info)
	{
		DataRow[] childRows = listItemMetaData.GetChildRows("ListItemVersionRelation");
		Guid listId = (Guid)listItemMetaData.ItemArray[3];
		int num = (int)listItemMetaData.ItemArray[8];
		if (childRows.Length <= 1)
		{
			return;
		}
		ArrayList arrayList = new ArrayList();
		if (base.ExportObjectManager.IsNonDocumentLibraryWithModeration(listId) && base.ExportObjectManager.GetEffectiveIncludeVersions(listId) != base.ExportSettings.IncludeVersions)
		{
			ExportObject exportObject2 = null;
			for (int num2 = childRows.Length - 1; num2 >= 0; num2--)
			{
				DataRow dataRow = childRows[num2];
				ExportObject exportObject3 = new ExportObject();
				exportObject3.ParentWebId = exportObject.ParentWebId;
				exportObject3.SPObject = dataRow;
				byte b = (byte)dataRow.ItemArray[dataRow.ItemArray.Length - 1];
				if (exportObject2 == null && b == 2 && base.ExportSettings.IncludeVersions == SPIncludeVersions.LastMajorAndMinor)
				{
					exportObject2 = exportObject3;
				}
				else if (b == 1)
				{
					arrayList.Add(exportObject3);
					break;
				}
			}
			if (exportObject2 != null)
			{
				arrayList.Add(exportObject2);
			}
		}
		else
		{
			DataRow[] array = childRows;
			foreach (DataRow dataRow2 in array)
			{
				ExportObject exportObject4 = new ExportObject();
				exportObject4.ParentWebId = exportObject.ParentWebId;
				exportObject4.SPObject = dataRow2;
				if (base.ExportSettings.IncludeVersions == SPIncludeVersions.LastMajorAndMinor)
				{
					int num3 = (int)dataRow2.ItemArray[8];
					if (num >= num3)
					{
						arrayList.Add(exportObject4);
						break;
					}
				}
				else if (base.ExportSettings.IncludeVersions != SPIncludeVersions.CurrentVersion)
				{
					arrayList.Add(exportObject4);
				}
			}
			if (base.ExportSettings.IncludeVersions == SPIncludeVersions.LastMajorAndMinor || base.ExportSettings.IncludeVersions == SPIncludeVersions.CurrentVersion)
			{
				int num4 = (int)childRows[childRows.Length - 1].ItemArray[8];
				if (num4 > num)
				{
					ExportObject exportObject5 = new ExportObject();
					exportObject5.ParentWebId = exportObject.ParentWebId;
					exportObject5.SPObject = childRows[childRows.Length - 1];
					arrayList.Add(exportObject5);
				}
			}
		}
		if (arrayList.Count > 0)
		{
			info.AddValue("Versions", arrayList, typeof(SPListItemVersionCollection));
		}
	}

	private static void GetLinksFromDataSet(DataRow liData, SerializationInfo info)
	{
		DataRow[] childRows = liData.GetChildRows("LinksRelation");
		ArrayList arrayList = null;
		if (childRows.Length > 0)
		{
			arrayList = new ArrayList();
			DataRow[] array = childRows;
			foreach (DataRow value in array)
			{
				arrayList.Add(value);
			}
			if (arrayList.Count > 0)
			{
				info.AddValue("Links", arrayList, typeof(SPLinkCollection));
			}
		}
	}

	private static void GetEventReceiversFromDataSet(DataRow liData, SerializationInfo info)
	{
		DataRow[] childRows = liData.GetChildRows("EventReceiversRelation");
		if (childRows.Length > 0)
		{
			info.AddValue("EventReceivers", childRows, typeof(SPEventReceiverDefinitionCollection));
		}
	}

	public override object SetObjectData(object obj, SerializationInfo info, StreamingContext context, ISurrogateSelector selector)
	{
		InitializeImport(info, context.Context as ImportStreamingContext);
		if (HandleDelete(obj as DeploymentObject))
		{
			return null;
		}
		Guid guid = new Guid(base.InfoHelper.Info.GetString("DocId"));
		if (base.ImportObjectManager.FileInfoCache.ContainsKey(guid))
		{
			SerializationInfoHelper serializationInfoHelper = base.ImportObjectManager.FileInfoCache[guid];
			InitializeLoggerObject(SPDeploymentObjectType.ListItem, guid, serializationInfoHelper.Info.GetString("Url"));
			if (serializationInfoHelper.Contains("FailureMessage"))
			{
				string message = SPResource.GetString("ImportedItemFailedOnExport", serializationInfoHelper.Info.GetString("FailureMessage"));
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, base.LoggerObject, message);
				return null;
			}
		}
		SPListItem sPListItem = null;
		try
		{
			if (base.LoggerObject == null)
			{
				InitializeLoggerObject(SPDeploymentObjectType.ListItem, guid, info.GetString("FileUrl"));
			}
			int key = int.Parse(info.GetString("IntId"), CultureInfo.InvariantCulture);
			SPImportObject deploymentObject = base.LoggerObject.DeploymentObject;
			if (deploymentObject != null)
			{
				deploymentObject.ListItemSourceIntId = key.ToString();
			}
			Guid guidWeb = Guid.Empty;
			Guid guidList = Guid.Empty;
			SPWeb sPWeb = null;
			SPFileSystemObjectType fileSystemObjectType = GetFileSystemObjectType(base.InfoHelper);
			sPWeb = GetParentWeb(ref guidWeb, ref guidList);
			SPList list = GetList(sPWeb, guidList);
			base.ImportSettings.Logger.Log(DeploymentLogSeverity.Verbose, base.LoggerObject, "List URL: " + list.RootFolderUrl);
			if (list.BaseType == SPBaseType.DocumentLibrary && fileSystemObjectType != SPFileSystemObjectType.Folder && !base.ImportObjectManager.FileInfoCache.ContainsKey(guid))
			{
				string message2 = SPResource.GetString("ImportIgnoringItem");
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, base.LoggerObject, message2);
				return null;
			}
			bool bUserInfoList = false;
			bool isDeleted = false;
			string listItemUrl = null;
			bool flag = base.InfoHelper.Contains("Attachments");
			sPListItem = GetListItem(base.InfoHelper, list, out var destDocId, out isDeleted, out var isIdTaken, out bUserInfoList, out listItemUrl, out var listItemId);
			bool flag2 = sPListItem != null;
			if (!ShouldImportListItem(flag2, bUserInfoList, list))
			{
				return isDeleted ? sPListItem : null;
			}
			if (!SecurityCheck.OnListItemImport(base.ImportContext, list, sPListItem))
			{
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.Warning, base.LoggerObject, SPResource.GetString("AccessDenied"));
				return null;
			}
			if (sPListItem == null)
			{
				listItemUrl = null;
				sPListItem = CreateListItem(base.InfoHelper, listItemId, sPWeb, list, isIdTaken, ref listItemUrl);
				if (sPListItem == null)
				{
					SPException ex = new SPException(SPResource.GetString("ListItemNotFound"));
					base.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, base.LoggerObject, ex, throwNewException: false);
					if (base.ImportSettings.HaltOnNonfatalError)
					{
						throw ex;
					}
					return null;
				}
			}
			if (deploymentObject != null)
			{
				deploymentObject.ListItemTargetIntId = sPListItem.ID.ToString();
			}
			bool flag3 = base.InfoHelper.Contains("Versions");
			bool flag4 = base.InfoHelper.Contains("EventReceivers");
			bool bIsPublish = false;
			SPModerationStatusType sPModerationStatusType = SPModerationStatusType.Draft;
			string text = null;
			if (base.InfoHelper.Contains("ModerationStatus"))
			{
				text = info.GetString("ModerationStatus");
				sPModerationStatusType = (SPModerationStatusType)Enum.Parse(typeof(SPModerationStatusType), text);
				if (sPModerationStatusType == SPModerationStatusType.Approved)
				{
					bIsPublish = true;
				}
			}
			if (flag2 && fileSystemObjectType != SPFileSystemObjectType.Folder && list.BaseType == SPBaseType.DocumentLibrary && sPListItem.File != null)
			{
				if (!FileSerializer.CheckInFile(sPListItem.File, base.LoggerObject, 0, base.ImportSettings))
				{
					return null;
				}
				if (!flag3 && !UnPublishDocument(list, sPListItem))
				{
					return null;
				}
			}
			FixBrokenLookups(sPListItem, base.InfoHelper);
			if (!flag3)
			{
				SPContentTypeId sPContentTypeId = default(SPContentTypeId);
				if (base.InfoHelper.Contains("ContentTypeId"))
				{
					sPContentTypeId = new SPContentTypeId(info.GetString("ContentTypeId"));
					sPListItem["ContentTypeId"] = sPContentTypeId;
				}
				UpdateFieldData(sPListItem, base.LoggerObject, destDocId, out var bCreated, sPContentTypeId, base.ImportObjectManager, info.GetValue("Fields", typeof(string)));
				if (!flag2 && bCreated)
				{
					flag2 = true;
				}
				if (base.InfoHelper.Contains("ThreadIndex"))
				{
					sPListItem["ThreadIndex"] = info.GetString("ThreadIndex");
				}
				if (base.InfoHelper.Contains("Order"))
				{
					sPListItem["Order"] = info.GetString("Order");
				}
				SetAuthorEditorInfo(sPWeb, sPListItem);
				bool flag5 = false;
				sPListItem.UnrestrictedUpdate = base.ImportSettings.IsTrusted;
				if (list != null && list.EnableModeration && sPListItem.ModerationInformation != null)
				{
					SPModerationInformation moderationInformation = sPListItem.ModerationInformation;
					bool flag6 = list.BaseType == SPBaseType.DocumentLibrary;
					if (!flag6 && flag2 && list.EnableModeration)
					{
						flag5 = !string.IsNullOrEmpty(text);
					}
					else if (base.InfoHelper.Contains("ModerationStatus"))
					{
						if (flag6 || moderationInformation.Status != sPModerationStatusType)
						{
							moderationInformation.Status = sPModerationStatusType;
						}
					}
					else if (flag2 && flag6)
					{
						moderationInformation.Status = moderationInformation.Status;
					}
					else if (list.EnableVersioning && list.EnableMinorVersions)
					{
						moderationInformation.Status = SPModerationStatusType.Draft;
					}
					else
					{
						moderationInformation.Status = SPModerationStatusType.Pending;
					}
				}
				if (list.BaseType == SPBaseType.DocumentLibrary && fileSystemObjectType != SPFileSystemObjectType.Folder)
				{
					bool flag7 = list.BaseTemplate == SPListTemplateType.SolutionCatalog && (list.Flags & 0x10) != 0;
					if (flag7 && DoesActiveSolutionExist(base.InfoHelper, context, sPWeb.Site, listItemUrl))
					{
						return null;
					}
					try
					{
						AddOrUpdateDoclibItem(base.InfoHelper, ref sPListItem, base.LoggerObject, sPWeb, destDocId, ref listItemUrl, bIsPublish, flag2, context, selector);
					}
					catch (Exception ex2)
					{
						base.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, base.LoggerObject, ex2, throwNewException: false);
						if (base.ImportSettings.HaltOnNonfatalError || DeploymentLogger.IsCatastrophicSystemError(ex2))
						{
							throw;
						}
					}
					if (base.ImportSettings.ActivateSolutions && base.InfoHelper.Contains("UserSolutionActivated") && flag7)
					{
						base.ImportSettings.Logger.Log(DeploymentLogSeverity.Verbose, base.LoggerObject, SPResource.GetString("ActivatingUserSolution", sPListItem.ID));
						try
						{
							sPWeb.Site.Solutions.Add(sPListItem.ID);
						}
						catch (Exception exception)
						{
							base.ImportSettings.Logger.Log(DeploymentLogSeverity.Warning, base.LoggerObject, exception, throwNewException: true);
						}
					}
				}
				else if (!flag2)
				{
					bool flag8 = SetSurveyMultipleResponses(list, enable: true);
					sPListItem.MigrationAddOrUpdate(bAddNew: true, bIsPublish, destDocId, bNoVersion: false, base.ImportSettings.SuppressAfterEvents);
					if (flag8)
					{
						SetSurveyMultipleResponses(list, enable: false);
					}
				}
				else
				{
					sPListItem.MigrationAddOrUpdate(bAddNew: false, bIsPublish, Guid.Empty, bNoVersion: false, base.ImportSettings.SuppressAfterEvents);
					if (flag5)
					{
						SetAuthorEditorInfo(sPWeb, sPListItem);
						SetModerationStatus(sPListItem, text, out bIsPublish);
						sPListItem.MigrationAddOrUpdate(bAddNew: false, bIsPublish, Guid.Empty, bNoVersion: false, base.ImportSettings.SuppressAfterEvents);
					}
				}
			}
			else
			{
				UpdateListItemVersionData(base.InfoHelper, sPWeb, ref sPListItem, destDocId, flag2, list.BaseType == SPBaseType.DocumentLibrary, ref listItemUrl, context, selector);
				if (sPListItem == null)
				{
					return null;
				}
			}
			if (!flag2 && list.BaseType == SPBaseType.DocumentLibrary && fileSystemObjectType != SPFileSystemObjectType.Folder)
			{
				try
				{
					if (sPListItem.File == null || !sPListItem.File.Exists)
					{
						return null;
					}
				}
				catch (SPException)
				{
					return null;
				}
				catch (NullReferenceException)
				{
					return null;
				}
			}
			if (flag)
			{
				UpdateAttachmentsData(sPListItem, info.GetString("Attachments"), context, selector);
			}
			if (flag4)
			{
				UpdateEventReceivers(sPListItem, base.InfoHelper, context, selector);
			}
			if (listItemUrl == null)
			{
				listItemUrl = base.ImportObjectManager.CombineUrl(sPWeb.ServerRelativeUrl, sPListItem.Url);
			}
			if (base.InfoHelper.Contains("Links"))
			{
				UpdateLinks(listItemUrl, sPWeb, fileSystemObjectType, info.GetString("Links"), context, selector);
			}
			Guid guid2 = new Guid(base.InfoHelper.Info.GetString("DocId"));
			base.ImportObjectManager.MapObjectUrl(guid2, listItemUrl);
			base.ImportObjectManager.FixBrokenLinksForFile(guid2, sPWeb.GetWebRelativeUrlFromUrl(listItemUrl));
			if (list.BaseType == SPBaseType.DocumentLibrary && fileSystemObjectType != SPFileSystemObjectType.Folder && !base.ImportObjectManager.ShouldRetry())
			{
				DeleteFileInfoFromCache(base.InfoHelper);
			}
			if (isIdTaken)
			{
				Dictionary<Guid, Dictionary<int, int>> listItemIdMap = base.ImportObjectManager.ListItemIdMap;
				if (!listItemIdMap.TryGetValue(sPListItem.ParentList.ID, out var value))
				{
					value = new Dictionary<int, int>();
					listItemIdMap[sPListItem.ParentList.ID] = value;
				}
				value[key] = sPListItem.ID;
			}
			if (!base.ImportSettings.RetainObjectIdentity && sPListItem.Fields.Contains(SPBuiltInFieldId.RelatedItems) && sPListItem[SPBuiltInFieldId.RelatedItems] != null)
			{
				base.ImportObjectManager.ItemsWithRelatedItems.Add(new ImportObjectManager.RelatedItemsItemInfo
				{
					ItemId = sPListItem.ID,
					ListId = sPListItem.ParentList.ID,
					WebId = sPListItem.Web.ID
				});
			}
		}
		catch (UnauthorizedAccessException innerEx)
		{
			SPException ex5 = new SPException(SPResource.GetString("AccessDenied"), innerEx);
			base.ImportSettings.Logger.Log(DeploymentLogSeverity.Warning, base.LoggerObject, ex5, throwNewException: false);
			if (base.ImportSettings.HaltOnWarning)
			{
				throw ex5;
			}
			sPListItem = null;
		}
		return sPListItem;
	}

	private bool SetSurveyMultipleResponses(SPList list, bool enable)
	{
		try
		{
			if (list != null && list.BaseType == SPBaseType.Survey && ((!list.AllowMultiResponses && enable) || (list.AllowMultiResponses && !enable)))
			{
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.ExtendedVerbose, base.LoggerObject, string.Format(CultureInfo.InvariantCulture, "Turning {0} allowing multiple responses on the list.", new object[1] { enable ? "on" : "off" }));
				list.AllowMultiResponses = enable;
				list.Update(bFromMigration: true);
				return true;
			}
		}
		catch
		{
			if (!enable)
			{
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.Warning, base.LoggerObject, SPResource.GetString("ListItemImporErrorUpdatingSurvey"));
			}
		}
		return false;
	}

	private bool DoesActiveSolutionExist(SerializationInfoHelper infoHelper, StreamingContext context, SPSite site, string listItemServerRelativeUrl)
	{
		ImportStreamingContext importStreamingContext = context.Context as ImportStreamingContext;
		ImportObjectManager objectManager = importStreamingContext.ObjectManager;
		Guid key = new Guid(infoHelper.Info.GetString("DocId"));
		SerializationInfoHelper serializationInfoHelper = objectManager.FileInfoCache[key];
		SPUserSolution sPUserSolution = null;
		string fileName = Path.GetFileName(listItemServerRelativeUrl);
		foreach (SPUserSolution solution in site.Solutions)
		{
			if (string.Compare(fileName, solution.Name, StringComparison.OrdinalIgnoreCase) == 0)
			{
				sPUserSolution = solution;
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.Verbose, base.LoggerObject, SPResource.GetString("FoundActivatedUserSolution", fileName));
				break;
			}
		}
		if (sPUserSolution == null)
		{
			return false;
		}
		string text = serializationInfoHelper.Info.GetString("FileValue");
		FileInfo fileInfo = FileSerializer.GetFileInfo(importStreamingContext, text);
		byte[] array;
		using (SPFileStream sPFileStream = FileSerializer.GetTargetFileStream(base.ImportSettings, fileInfo, text, site.RootWeb, base.LoggerObject))
		{
			array = new byte[sPFileStream.Length];
			sPFileStream.Read(array, 0, array.Length);
		}
		string solutionSignatureFromFile = SPUserCodeService.GetSolutionSignatureFromFile(array);
		if (string.CompareOrdinal(solutionSignatureFromFile, sPUserSolution.Signature) != 0)
		{
			SPException ex = new SPException(SPResource.GetString("SolutionAlreadyExists", sPUserSolution.Name, sPUserSolution.SolutionId.ToString()));
			base.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, base.LoggerObject, ex, throwNewException: false);
			if (base.ImportSettings.HaltOnNonfatalError)
			{
				throw ex;
			}
		}
		return true;
	}

	private void SetAuthorEditorInfo(SPWeb web, SPListItem listItem)
	{
		if (!base.ImportObjectManager.ShouldImportAuthorEditorInfo())
		{
			return;
		}
		listItem.ListItems.QueryInternal.DatesInUtc = true;
		bool useSecurityMappingDirectly = base.ImportObjectManager.ImportSettings.UseSecurityMappingDirectly;
		bool preserveDeletedUserMetadataReferences = base.ImportObjectManager.ImportSettings.PreserveDeletedUserMetadataReferences;
		try
		{
			if (preserveDeletedUserMetadataReferences)
			{
				ImportObjectManager.ImportUser importUser = null;
				importUser = base.ImportObjectManager.GetImportUser(base.InfoHelper, web, "Author");
				if (importUser != null)
				{
					listItem["Author"] = new SPFieldUserValue(web, importUser.DestId, null);
				}
			}
			else
			{
				SPUser sPUser = null;
				sPUser = base.ImportObjectManager.GetUser(base.InfoHelper, web, "Author");
				if (sPUser != null)
				{
					listItem["Author"] = sPUser;
				}
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(2885659u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Exception getting user for Author field. UseSecurityMappingDirectly = {0}. {1}", useSecurityMappingDirectly.ToString(), ex.ToString());
			if (!useSecurityMappingDirectly)
			{
				throw;
			}
			string value = base.InfoHelper.Info.GetString("Author");
			int lookupId = Convert.ToInt32(value, CultureInfo.InvariantCulture);
			listItem["Author"] = new SPFieldUserValue(web, lookupId, null);
		}
		try
		{
			if (preserveDeletedUserMetadataReferences)
			{
				ImportObjectManager.ImportUser importUser2 = null;
				importUser2 = base.ImportObjectManager.GetImportUser(base.InfoHelper, web, "ModifiedBy");
				if (importUser2 != null)
				{
					listItem["Editor"] = new SPFieldUserValue(web, importUser2.DestId, null);
				}
			}
			else
			{
				SPUser sPUser2 = null;
				sPUser2 = base.ImportObjectManager.GetUser(base.InfoHelper, web, "ModifiedBy");
				if (sPUser2 != null)
				{
					listItem["Editor"] = sPUser2;
				}
			}
		}
		catch (SPException ex2)
		{
			ULS.SendTraceTag(2885660u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Exception getting user for Editor field. UseSecurityMappingDirectly = {0}. {1}", useSecurityMappingDirectly.ToString(), ex2.ToString());
			if (!useSecurityMappingDirectly)
			{
				throw;
			}
			string value2 = base.InfoHelper.Info.GetString("ModifiedBy");
			int lookupId2 = Convert.ToInt32(value2, CultureInfo.InvariantCulture);
			listItem["Editor"] = new SPFieldUserValue(web, lookupId2, null);
		}
		if (base.InfoHelper.Contains("TimeLastModified"))
		{
			listItem["Modified"] = base.InfoHelper.Info.GetDateTime("TimeLastModified");
		}
		if (base.InfoHelper.Contains("TimeCreated"))
		{
			listItem["Created"] = base.InfoHelper.Info.GetDateTime("TimeCreated");
		}
	}

	internal static void SetModerationStatus(SPListItem listItem, string strModStatus, out bool bIsPublish)
	{
		SPModerationStatusType sPModerationStatusType = (SPModerationStatusType)Enum.Parse(typeof(SPModerationStatusType), strModStatus);
		SPModerationInformation moderationInformation = listItem.ModerationInformation;
		if (moderationInformation != null)
		{
			moderationInformation.Status = sPModerationStatusType;
			bIsPublish = sPModerationStatusType == SPModerationStatusType.Approved;
		}
		else
		{
			bIsPublish = false;
		}
	}

	internal static void AddOrUpdateDoclibItem(SerializationInfoHelper infoHelper, ref SPListItem listItem, SPLoggerObject loggerObject, SPWeb web, Guid newId, ref string listItemServerRelativeUrl, bool bIsPublish, bool exists, StreamingContext context, ISurrogateSelector selector)
	{
		ImportStreamingContext importStreamingContext = context.Context as ImportStreamingContext;
		ImportObjectManager objectManager = importStreamingContext.ObjectManager;
		Guid guid = new Guid(infoHelper.Info.GetString("DocId"));
		SerializationInfoHelper infoHelper2 = objectManager.FileInfoCache[guid];
		object objAttachmentNames = null;
		object objAttachmentContents = null;
		objectManager.MapObjectId(guid, newId);
		listItem.PrepareItemForUpdate(web, bMigration: true, out var _, ref bIsPublish, ref objAttachmentNames, ref objAttachmentContents);
		SPFile sPFile = FileSerializer.CreateOrUpdateFileAndAssocData(listItem, loggerObject, web, newId, ref listItemServerRelativeUrl, exists, infoHelper2, infoHelper, context, selector);
		if (sPFile != null && listItem != null && listItem.ID == 0)
		{
			listItem = sPFile.Item;
		}
		listItem.DirtyListItemAfterUpdate(failed: false, !exists, bMigration: true, listItem.ID);
	}

	internal static void AddOrUpdateDoclibItemVersion(SerializationInfoHelper infoHelper, ref SPListItem listItem, SPLoggerObject loggerObject, SPWeb web, Guid newId, ref string listItemServerRelativeUrl, bool bIsPublish, bool exists, string version, bool isFirstVersion, bool isLastVersion, StreamingContext context, ISurrogateSelector selector)
	{
		ImportStreamingContext importStreamingContext = context.Context as ImportStreamingContext;
		ImportObjectManager objectManager = importStreamingContext.ObjectManager;
		Guid guid = new Guid(infoHelper.Info.GetString("DocId"));
		SerializationInfoHelper infoHelper2 = objectManager.FileInfoCache[guid];
		object objAttachmentNames = null;
		object objAttachmentContents = null;
		if (isFirstVersion)
		{
			objectManager.MapObjectId(guid, newId);
		}
		listItem.PrepareItemForUpdate(web, bMigration: true, out var _, ref bIsPublish, ref objAttachmentNames, ref objAttachmentContents);
		SPFile sPFile = FileSerializer.CreateOrUpdateFileVersion(listItem, loggerObject, web, newId, ref listItemServerRelativeUrl, exists, version, isFirstVersion, infoHelper2, infoHelper, context, selector);
		if (sPFile != null && listItem != null && listItem.ID == 0)
		{
			listItem = sPFile.Item;
		}
		if (isLastVersion)
		{
			if (sPFile == null)
			{
				sPFile = new SPFile(web, web.GetWebRelativeUrlFromUrl(listItemServerRelativeUrl));
			}
			FileSerializer.UpdateFileAssocData(sPFile, loggerObject, web, newId, listItemServerRelativeUrl, infoHelper2, context, selector);
		}
		listItem.DirtyListItemAfterUpdate(failed: false, !exists, bMigration: true, listItem.ID);
	}

	private bool ShouldImportListItem(bool exists, bool bUserInfoList, SPList list)
	{
		bool flag = true;
		if (bUserInfoList && !exists)
		{
			flag = false;
		}
		if (exists && base.ImportSettings.UpdateVersions == SPUpdateVersions.Ignore)
		{
			base.ImportSettings.Logger.Log(DeploymentLogSeverity.Verbose, base.LoggerObject, SPResource.GetString("IgnoringItem"));
			flag = false;
		}
		if (flag && list.AllowContentTypes && base.InfoHelper.Contains("ContentTypeId"))
		{
			SPContentTypeId sPContentTypeId = new SPContentTypeId(base.InfoHelper.Info.GetString("ContentTypeId"));
			flag = !sPContentTypeId.IsChildOf(SPBuiltInContentTypeId.WorkflowTask) && !sPContentTypeId.IsChildOf(SPBuiltInContentTypeId.WorkflowHistory);
		}
		if (flag && list.RestrictUserUpdates && !base.ImportSettings.IsTrusted && !list.UnrestrictedUpdate)
		{
			base.ImportSettings.Logger.Log(DeploymentLogSeverity.Verbose, base.LoggerObject, string.Format(CultureInfo.CurrentCulture, SPResource.GetString("IgnoringItemInRestrictedList"), new object[1] { list.ID }));
			flag = false;
		}
		return flag;
	}

	private bool UnPublishDocument(SPList list, SPListItem listItem)
	{
		if (base.ExportSettings.IncludeVersions != SPIncludeVersions.LastMajorAndMinor || base.ExportSettings.ExportMethod != SPExportMethodType.ExportChanges)
		{
			return true;
		}
		new Guid(base.InfoHelper.Info.GetString("DocId"));
		int versionFromVersionString = FileSerializer.GetVersionFromVersionString(base.InfoHelper.Info.GetString("Version"));
		if (versionFromVersionString % SPFile.MAX_MINORVERSION == 0)
		{
			return true;
		}
		if (list.EnableMinorVersions)
		{
			try
			{
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.Verbose, base.LoggerObject, SPResource.GetString("UnPublish"));
				listItem.File.TakeOffline();
			}
			catch (SPException ex)
			{
				if (ex.ErrorCode == -2130245370 || -2147024893 == ex.ErrorCode)
				{
					base.ImportSettings.Logger.Log(DeploymentLogSeverity.ExtendedVerbose, base.LoggerObject, string.Format(CultureInfo.InvariantCulture, "Document already unpublished."));
					return true;
				}
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, base.LoggerObject, ex, throwNewException: false);
				if (base.ImportSettings.HaltOnNonfatalError)
				{
					throw;
				}
				return false;
			}
			catch (DirectoryNotFoundException)
			{
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.ExtendedVerbose, base.LoggerObject, string.Format(CultureInfo.InvariantCulture, "Document already unpublished."));
				return true;
			}
			catch (Exception exception)
			{
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, base.LoggerObject, exception, throwNewException: false);
				if (base.ImportSettings.HaltOnNonfatalError)
				{
					throw;
				}
				return false;
			}
		}
		return true;
	}

	private string GetFileUrl(SerializationInfoHelper infoHelper, SPWeb web)
	{
		Guid key = new Guid(infoHelper.Info.GetString("DocId"));
		SerializationInfoHelper infoHelper2 = base.ImportObjectManager.FileInfoCache[key];
		Guid listItemGuid = new Guid(infoHelper.Info.GetString("Id"));
		return FileSerializer.GetFileUrl(infoHelper2, listItemGuid, web, base.ImportObjectManager);
	}

	private void DeleteFileInfoFromCache(SerializationInfoHelper infoHelper)
	{
		Guid key = new Guid(infoHelper.Info.GetString("DocId"));
		if (base.ImportObjectManager.FileInfoCache.ContainsKey(key))
		{
			base.ImportObjectManager.FileInfoCache.Remove(key);
		}
	}

	private SPListItem CreateListItem(SerializationInfoHelper infoHelper, int listItemId, SPWeb web, SPList list, bool isIdTaken, ref string listItemServerRelativeUrl)
	{
		SPListItem sPListItem = null;
		SPFileSystemObjectType fileSystemObjectType = GetFileSystemObjectType(infoHelper);
		if (list.BaseType == SPBaseType.DocumentLibrary)
		{
			if (string.IsNullOrEmpty(listItemServerRelativeUrl))
			{
				listItemServerRelativeUrl = GetFileUrl(infoHelper, web);
			}
			string dirName = null;
			string leafName = null;
			Utility.SplitUrl(listItemServerRelativeUrl, out dirName, out leafName);
			sPListItem = new SPListItem(list.GetItems(SPQuery.TrivialQuery), dirName, fileSystemObjectType, leafName);
			if (!isIdTaken)
			{
				sPListItem.SetIDForMigration(listItemId);
			}
		}
		else
		{
			string text = null;
			string text2 = null;
			text = GenerateFullUrl(infoHelper, web);
			if (fileSystemObjectType == SPFileSystemObjectType.Folder)
			{
				string text3 = infoHelper.Info.GetString("Name");
				sPListItem = list.GetItems(SPQuery.TrivialQuery).Add(text, fileSystemObjectType, text3);
				text2 = text3;
			}
			else
			{
				sPListItem = list.GetItems(SPQuery.TrivialQuery).Add(text, fileSystemObjectType);
				sPListItem.SetIDForMigration(listItemId);
				text2 = string.Format(CultureInfo.InvariantCulture, "{0}_.000", new object[1] { listItemId.ToString(CultureInfo.InvariantCulture) });
			}
			if (!string.IsNullOrEmpty(text2))
			{
				listItemServerRelativeUrl = base.ImportObjectManager.CombineUrl(text, text2);
			}
		}
		return sPListItem;
	}

	private static SPFileSystemObjectType GetFileSystemObjectType(SerializationInfoHelper infoHelper)
	{
		SPFileSystemObjectType result = SPFileSystemObjectType.Invalid;
		if (infoHelper.Contains("DocType"))
		{
			string text = infoHelper.Info.GetString("DocType");
			if (text == "Folder")
			{
				result = SPFileSystemObjectType.Folder;
			}
			else if (text == "File")
			{
				result = SPFileSystemObjectType.File;
			}
		}
		return result;
	}

	private string GenerateFullUrl(SerializationInfoHelper infoHelper, SPWeb web)
	{
		if (!infoHelper.Contains("ParentFolderId"))
		{
			SPException ex = new SPException(SPResource.GetString("ListItemNeedsParentFolderId"));
			base.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, base.LoggerObject, ex, throwNewException: false);
			throw ex;
		}
		Guid guid = new Guid(infoHelper.Info.GetString("ParentFolderId"));
		Guid objectId = new Guid(infoHelper.Info.GetString("Id"));
		string text = base.ImportObjectManager.GetTargetParentUrl(objectId, guid);
		if (text == null)
		{
			if (!base.ImportObjectManager.IsSystemObject(guid, SPObjectType.Folder) && base.ImportSettings.RetainObjectIdentity)
			{
				SPFolder folder = web.GetFolder(guid);
				text = folder.ServerRelativeUrl;
			}
			else
			{
				text = infoHelper.Info.GetString("DirName");
				if (!text.StartsWith("/", StringComparison.OrdinalIgnoreCase))
				{
					text = "/" + text;
				}
				text = base.ImportObjectManager.ConvertToDestinationServerRelativeUrl(text);
			}
		}
		if (!text.StartsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			text = "/" + text;
		}
		if (!text.StartsWith(web.ServerRelativeUrl, StringComparison.OrdinalIgnoreCase))
		{
			text = web.ServerRelativeUrl + text;
		}
		if (text.EndsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			text = text.Substring(0, text.Length - 1);
		}
		return text;
	}

	private void UpdateLinks(string fileUrl, SPWeb parentWeb, SPFileSystemObjectType listItemType, string linksXml, StreamingContext context, ISurrogateSelector selector)
	{
		if (linksXml != null)
		{
			XmlDocument xmlDocument = new XmlDocument();
			using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(linksXml)))
			{
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				xmlDocument.Load(xmlTextReader);
			}
			LinkSerializer linkSerializer = new LinkSerializer();
			SerializationInfo serializationInfo = new SerializationInfo(typeof(SPLinkCollection), new FormatterConverter());
			serializationInfo.AddValue("Links", xmlDocument);
			serializationInfo.AddValue("SPLoggerObject", base.LoggerObject);
			object obj = null;
			obj = ((listItemType != SPFileSystemObjectType.Folder) ? ((object)parentWeb.GetFile(fileUrl.ToString())) : ((object)parentWeb.GetFolder(fileUrl.ToString())));
			base.ImportSettings.Logger.Log(DeploymentLogSeverity.Progress, base.LoggerObject, string.Format(CultureInfo.InvariantCulture, "{0} {1}", new object[2]
			{
				SPResource.GetString("Importing"),
				SPResource.GetString("ListItemTypeLinks")
			}));
			linkSerializer.SetObjectData(obj, serializationInfo, context, selector);
			base.LoggerObject.Indention--;
		}
	}

	private void UpdateAttachmentsData(SPListItem listItem, string attachmentXml, StreamingContext context, ISurrogateSelector selector)
	{
		bool flag = false;
		if (attachmentXml == null || listItem == null)
		{
			return;
		}
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(attachmentXml)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		AttachmentsSerializer attachmentsSerializer = new AttachmentsSerializer();
		base.ImportSettings.Logger.Log(DeploymentLogSeverity.Progress, base.LoggerObject, SPResource.GetString("ImportingAttachments"));
		foreach (XmlNode childNode in xmlDocument.DocumentElement.ChildNodes)
		{
			XmlElement value = (XmlElement)childNode;
			SerializationInfo serializationInfo = new SerializationInfo(typeof(XmlElement), new FormatterConverter());
			serializationInfo.AddValue("Attachment", value);
			serializationInfo.AddValue("SPLoggerObject", base.LoggerObject);
			attachmentsSerializer.SetObjectData(listItem, serializationInfo, context, selector);
			flag = true;
		}
		if (flag)
		{
			try
			{
				listItem.SystemUpdate();
			}
			catch (Exception ex)
			{
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.Warning, base.LoggerObject, string.Format(CultureInfo.InvariantCulture, "Cannot add attachments because: {0}", new object[1] { ex.Message }));
				if (base.ImportSettings.HaltOnWarning)
				{
					throw;
				}
			}
		}
		base.LoggerObject.Indention--;
	}

	private void UpdateEventReceivers(SPListItem listItem, SerializationInfoHelper infoHelper, StreamingContext context, ISurrogateSelector selector)
	{
		if (listItem == null || infoHelper == null || !infoHelper.Contains("EventReceivers"))
		{
			return;
		}
		string s = infoHelper.Info.GetString("EventReceivers");
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(s)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		EventReceiverSerializer eventReceiverSerializer = new EventReceiverSerializer();
		foreach (XmlNode childNode in xmlDocument.DocumentElement.ChildNodes)
		{
			XmlElement value = (XmlElement)childNode;
			SerializationInfo serializationInfo = new SerializationInfo(typeof(XmlElement), new FormatterConverter());
			serializationInfo.AddValue("EventReceiver", value);
			try
			{
				eventReceiverSerializer.SetObjectData(listItem, serializationInfo, context, selector);
			}
			catch (Exception ex)
			{
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.Warning, base.LoggerObject, string.Format(CultureInfo.InvariantCulture, "Cannot update event receiver because: {0}", new object[1] { ex.Message }));
				if (base.ImportSettings.HaltOnWarning)
				{
					throw;
				}
			}
		}
	}

	private void UpdateListItemVersionData(SerializationInfoHelper infoHelper, SPWeb web, ref SPListItem listItem, Guid newId, bool existsInDb, bool isDocLib, ref string listItemServerRelativeUrl, StreamingContext context, ISurrogateSelector selector)
	{
		string text = infoHelper.Info.GetString("Versions");
		if (text == null || listItem == null)
		{
			return;
		}
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(text)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		bool isFirstVersion = true;
		bool isLast = false;
		bool flag = false;
		if (!isDocLib)
		{
			FileSerializer.CheckUpdateVersion(base.ImportSettings, isSystemObject: false, ref existsInDb, ref isFirstVersion, out var delete);
			if (!flag && delete)
			{
				int iD = listItem.ID;
				SPList parentList = listItem.ParentList;
				listItem.Delete();
				listItem = CreateListItem(infoHelper, iD, web, parentList, isIdTaken: true, ref listItemServerRelativeUrl);
				if (listItem == null)
				{
					SPException ex = new SPException(SPResource.GetString("ListItemNotFound"));
					base.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, base.LoggerObject, ex, throwNewException: false);
					if (base.ImportSettings.HaltOnNonfatalError)
					{
						throw ex;
					}
					return;
				}
			}
		}
		int num = 0;
		foreach (XmlNode childNode in xmlDocument.FirstChild.ChildNodes)
		{
			if (xmlDocument.FirstChild.ChildNodes.Count - 1 == num)
			{
				isLast = true;
			}
			XmlElement listItemData = (XmlElement)childNode;
			try
			{
				listItem = ListItemVersionSerializer.AddListItemVersion(web, listItem, base.LoggerObject, newId, flag, existsInDb, isFirstVersion, isLast, isDocLib, context, listItemData, infoHelper, ref listItemServerRelativeUrl, selector);
			}
			catch (Exception exception)
			{
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, base.LoggerObject, exception, throwNewException: false);
				if (base.ImportSettings.HaltOnNonfatalError)
				{
					throw;
				}
			}
			existsInDb = true;
			isFirstVersion = false;
			num++;
		}
	}

	internal static bool UpdateFieldData(SPListItem listItem, SPLoggerObject loggerObject, ImportObjectManager objectManager, Guid docId, string fieldName, string value, string value2, Guid gFieldId, out bool bCreated, Dictionary<string, DeploymentLookupField> brokenFields)
	{
		bool result = false;
		bCreated = false;
		if (IsAuthorInfo(fieldName))
		{
			return false;
		}
		listItem.ListItems.QueryInternal.DatesInUtc = true;
		if (brokenFields != null && brokenFields.TryGetValue(fieldName, out var value3) && !value3.IsFixed && value != null)
		{
			int lookupItemId = 0;
			Guid lookupListId = Guid.Empty;
			bool isUserLookup = false;
			string userLogin = null;
			string mvlVal = null;
			if (GetLookupInfoFromFieldData(value, out lookupListId, out lookupItemId, out isUserLookup, out userLogin, out mvlVal))
			{
				if (isUserLookup)
				{
					return false;
				}
				if (mvlVal != null)
				{
					objectManager.AddBrokenMvl(listItem, fieldName, value3.LookupListId, docId, isUserLookup, userLogin, mvlVal);
				}
				else
				{
					objectManager.AddBrokenLookup(docId, fieldName, new ListItemLookup(listItem.ParentList.ParentWeb.ID, listItem.ParentList.ID, listItem.ID, fieldName, value3.LookupListId, lookupItemId, isUserLookup, userLogin));
				}
			}
		}
		else
		{
			SPField sPField = null;
			if (gFieldId != Guid.Empty && objectManager.ImportSettings.RetainObjectIdentity)
			{
				sPField = listItem.ParentList.Fields.GetFieldById(gFieldId, bThrowException: false);
			}
			if (sPField == null)
			{
				sPField = listItem.ParentList.Fields.GetFieldByInternalName(fieldName, bThrowException: false);
			}
			if (sPField == null)
			{
				if (!string.IsNullOrEmpty(value))
				{
					objectManager.Settings.Logger.Log(DeploymentLogSeverity.Warning, loggerObject, SPResource.GetString("ImportFieldNotFound", fieldName));
				}
				return false;
			}
			SPFieldLookup sPFieldLookup = sPField as SPFieldLookup;
			if (value == null)
			{
				try
				{
					listItem[sPField.Id] = null;
					result = true;
				}
				catch (ArgumentException)
				{
				}
			}
			else if (ImportObjectManager.IsLookupField(sPField) || sPField.Type == SPFieldType.User)
			{
				bool flag = sPFieldLookup.AllowMultipleValues;
				int lookupItemId2 = 0;
				Guid lookupListId2 = Guid.Empty;
				bool isUserLookup2 = false;
				string userLogin2 = null;
				string mvlVal2 = null;
				if (GetLookupInfoFromFieldData(value, out lookupListId2, out lookupItemId2, out isUserLookup2, out userLogin2, out mvlVal2))
				{
					int targetItemId = 0;
					bool flag2 = false;
					string text = null;
					if (!flag && mvlVal2 != null)
					{
						flag = true;
					}
					if (isUserLookup2)
					{
						text = (flag ? objectManager.ResolveMultipleUserId(mvlVal2) : objectManager.ResolveSingleUserId(userLogin2));
						try
						{
							result = true;
							if (!string.IsNullOrEmpty(text))
							{
								listItem[fieldName] = text;
							}
							else
							{
								listItem[fieldName] = listItem.GetValue(fieldName, bThrowException: false);
							}
						}
						catch (SPFieldValidationException exception)
						{
							objectManager.ImportSettings.Logger.Log(DeploymentLogSeverity.Warning, loggerObject, exception, throwNewException: false);
							if (objectManager.ImportSettings.HaltOnWarning)
							{
								throw;
							}
						}
					}
					else if ((!flag) ? objectManager.CheckLookupItemExists(lookupItemId2, lookupListId2, isUserLookup2, userLogin2, new Guid(sPFieldLookup.LookupList), ref targetItemId) : objectManager.CheckLookupItemsExist(targetLookupListId: new Guid(sPFieldLookup.LookupList), lookupListId: lookupListId2, isUserLookup: isUserLookup2, userLogin: userLogin2, mvlVal: ref mvlVal2))
					{
						try
						{
							if (!flag)
							{
								listItem[fieldName] = targetItemId;
								result = true;
							}
							else
							{
								listItem[fieldName] = mvlVal2;
								result = true;
							}
						}
						catch (SPFieldValidationException exception2)
						{
							objectManager.ImportSettings.Logger.Log(DeploymentLogSeverity.Warning, loggerObject, exception2, throwNewException: false);
							if (objectManager.ImportSettings.HaltOnWarning)
							{
								throw;
							}
						}
					}
					else if (flag)
					{
						objectManager.AddBrokenMvl(listItem, fieldName, lookupListId2, docId, isUserLookup2, userLogin2, mvlVal2);
					}
					else
					{
						objectManager.AddBrokenLookup(docId, fieldName, new ListItemLookup(listItem.ParentList.ParentWeb.ID, listItem.ParentList.ID, listItem.ID, fieldName, lookupListId2, lookupItemId2, isUserLookup2, userLogin2));
					}
				}
			}
			else if (sPField.Type != SPFieldType.Computed)
			{
				string value4 = (string.IsNullOrEmpty(value2) ? value : (value.Replace(",", ",,") + ", " + value2));
				try
				{
					if (sPField is SPFieldMultiLineText { WikiLinking: not false })
					{
						SPField sPField2 = listItem.Fields[sPField.Id];
						if (sPField2 == null)
						{
							throw new ArgumentException();
						}
						listItem.SetValue(null, value4, sPField2, protectFields: true, skipValidation: true);
					}
					else
					{
						listItem[sPField.Id] = value4;
					}
					result = true;
				}
				catch (ArgumentException)
				{
				}
				catch (SPFieldValidationException exception3)
				{
					objectManager.ImportSettings.Logger.Log(DeploymentLogSeverity.Warning, loggerObject, exception3, throwNewException: false);
					if (objectManager.ImportSettings.HaltOnWarning)
					{
						throw;
					}
				}
			}
		}
		return result;
	}

	internal static bool UpdateFieldData(SPListItem listItem, SPLoggerObject loggerObject, Guid docId, out bool bCreated, SPContentTypeId contentTypeId, ImportObjectManager objectManager, object data)
	{
		bool result = false;
		bCreated = false;
		if (data == null)
		{
			return result;
		}
		if (!objectManager.BrokenLookupMap.TryGetValue(listItem.ParentList.ID, out var value))
		{
			objectManager.BrokenLookupMap.TryGetValue(contentTypeId, out value);
		}
		XmlTextReader xmlTextReader = null;
		XmlParserContext context = new XmlParserContext(null, null, null, XmlSpace.None);
		listItem.ListItems.QueryInternal.DatesInUtc = true;
		try
		{
			xmlTextReader = new XmlTextReader(data.ToString(), XmlNodeType.Element, context);
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			while (xmlTextReader.Read())
			{
				if (!xmlTextReader.IsStartElement("Field"))
				{
					continue;
				}
				string value2 = null;
				string value3 = null;
				string text = null;
				xmlTextReader.MoveToAttribute("Name");
				string value4 = xmlTextReader.Value;
				if (xmlTextReader.MoveToAttribute("Value"))
				{
					value2 = xmlTextReader.Value;
				}
				if (xmlTextReader.MoveToAttribute("Value2"))
				{
					value3 = xmlTextReader.Value;
				}
				if (xmlTextReader.MoveToAttribute("FieldId"))
				{
					text = xmlTextReader.Value;
				}
				Guid gFieldId = Guid.Empty;
				if (!string.IsNullOrEmpty(text))
				{
					try
					{
						gFieldId = new Guid(text);
					}
					catch
					{
					}
				}
				if (UpdateFieldData(listItem, loggerObject, objectManager, docId, value4, value2, value3, gFieldId, out bCreated, value))
				{
					result = true;
				}
			}
			return result;
		}
		finally
		{
			xmlTextReader?.Close();
		}
	}

	private static bool GetLookupInfoFromFieldData(object value, out Guid lookupListId, out int lookupItemId, out bool isUserLookup, out string userLogin, out string mvlVal)
	{
		string text = (string)value;
		int num = text.LastIndexOf(';');
		mvlVal = null;
		lookupItemId = 0;
		string text2 = null;
		string text3 = null;
		if (num >= 0)
		{
			text2 = text.Substring(num + 1);
			text3 = text.Substring(0, num);
		}
		else if (num < 0)
		{
			lookupListId = Guid.Empty;
			isUserLookup = false;
			userLogin = null;
			return false;
		}
		if (text2 == "UserInfo")
		{
			isUserLookup = true;
			userLogin = text3;
			lookupListId = Guid.Empty;
		}
		else if (!ContentTypeSerializer.IsPossibleListGuidLookup(text2))
		{
			isUserLookup = false;
			userLogin = null;
			lookupListId = Guid.Empty;
		}
		else
		{
			isUserLookup = false;
			userLogin = null;
			lookupListId = new Guid(text2);
		}
		if (string.IsNullOrEmpty(text3))
		{
			return false;
		}
		if (!isUserLookup)
		{
			if (text3.IndexOf(";", StringComparison.OrdinalIgnoreCase) >= 0)
			{
				mvlVal = text3;
			}
			else
			{
				lookupItemId = int.Parse(text3, CultureInfo.InvariantCulture);
			}
		}
		else if (text3.IndexOf(";", StringComparison.OrdinalIgnoreCase) >= 0)
		{
			mvlVal = text3;
		}
		else
		{
			userLogin = text3;
		}
		return true;
	}

	private SPWeb GetParentWeb(ref Guid guidWeb, ref Guid guidList)
	{
		SerializationInfo info = base.InfoHelper.Info;
		Guid targetId = base.ImportObjectManager.GetTargetId(new Guid(info.GetString("ParentWebId")));
		Guid listItemId = new Guid(info.GetString("Id"));
		Guid parentId = Guid.Empty;
		if (base.InfoHelper.Contains("ParentFolderId"))
		{
			parentId = new Guid(base.InfoHelper.Info.GetString("ParentFolderId"));
		}
		string dirName = null;
		if (base.InfoHelper.Contains("DirName"))
		{
			dirName = info.GetString("DirName");
		}
		string text = null;
		text = info.GetString("Name");
		return GetParentWeb(targetId, listItemId, parentId, dirName, text, ref guidWeb, ref guidList);
	}

	private SPWeb GetParentWeb(Guid parentWebId, Guid listItemId, Guid parentId, string dirName, string fileName, ref Guid guidWeb, ref Guid guidList)
	{
		SPWeb sPWeb = null;
		string text = null;
		if (!base.ImportObjectManager.IsSystemObject(parentWebId, SPObjectType.Web) && base.ImportSettings.RetainObjectIdentity)
		{
			sPWeb = base.ImportObjectManager.GetWeb(base.ImportObjectManager.GetTargetId(parentWebId));
		}
		else
		{
			text = base.ImportObjectManager.GetTargetParentUrl(listItemId, parentId);
			if (text != null)
			{
				sPWeb = base.ImportObjectManager.GetParentWeb(text, typeof(SPList));
			}
			else
			{
				sPWeb = base.ImportObjectManager.GetWeb(base.ImportObjectManager.GetTargetId(parentWebId));
				if (sPWeb == null && dirName != null)
				{
					text = base.ImportObjectManager.ConvertToDestinationServerRelativeUrl(dirName);
					base.ImportObjectManager.GetParentWebIdAndListId(text, typeof(SPListItem), ref guidWeb, ref guidList);
					sPWeb = base.ImportObjectManager.GetWeb(guidWeb);
					if (sPWeb != null && base.ImportObjectManager.GetTargetId(parentWebId) == parentWebId && parentWebId != sPWeb.ID)
					{
						base.ImportObjectManager.MapObjectId(parentWebId, sPWeb.ID);
					}
				}
			}
		}
		if (sPWeb == null)
		{
			throw new SPException(SPResource.GetString("ParentWebNotFound", SPResource.GetString("ListItemObject"), text + fileName, string.Empty));
		}
		return sPWeb;
	}

	private SPList GetList(SPWeb parentWeb, Guid guidList)
	{
		Guid origListId = new Guid(base.InfoHelper.Info.GetString("ParentListId"));
		Guid listItemId = new Guid(base.InfoHelper.Info.GetString("Id"));
		Guid origFolderId = Guid.Empty;
		if (base.InfoHelper.Contains("ParentFolderId"))
		{
			origFolderId = new Guid(base.InfoHelper.Info.GetString("ParentFolderId"));
		}
		return GetList(origListId, origFolderId, listItemId, parentWeb, guidList);
	}

	private SPList GetList(Guid origListId, Guid origFolderId, Guid listItemId, SPWeb parentWeb, Guid guidList)
	{
		SPList sPList = null;
		if (!base.ImportObjectManager.IsSystemObject(origListId, SPObjectType.List) && base.ImportSettings.RetainObjectIdentity)
		{
			sPList = base.ImportObjectManager.GetList(parentWeb, origListId);
		}
		else if (!guidList.Equals(Guid.Empty))
		{
			sPList = parentWeb.Lists.GetList(guidList, fetchMetadata: false);
		}
		else
		{
			string text = base.ImportObjectManager.GetTargetParentUrl(listItemId, origFolderId);
			if (text == null && base.ImportObjectManager.IsSystemObject(origListId, SPObjectType.List))
			{
				text = base.ImportObjectManager.SystemObjectMap[origListId].Url;
				text = base.ImportObjectManager.ConvertToDestinationServerRelativeUrl(text);
			}
			SPFolder sPFolder = null;
			Guid guid;
			if (text != null)
			{
				if (!text.StartsWith("/", StringComparison.OrdinalIgnoreCase))
				{
					text = "/" + text;
				}
				string strUrl = SPUtility.ConvertToServiceRelUrl(text, parentWeb.ServerRelativeUrl);
				sPFolder = parentWeb.GetFolder(strUrl);
				guid = sPFolder.ParentListId;
			}
			else
			{
				guid = base.ImportObjectManager.GetTargetId(origListId);
			}
			if (guid != Guid.Empty)
			{
				sPList = base.ImportObjectManager.GetList(parentWeb, guid);
			}
		}
		if (sPList != null)
		{
			sPList.Items.AvoidUserLookupForSelect = true;
		}
		return sPList;
	}

	private static bool IsUserInfoList(SerializationInfoHelper infoHelper, out string strName)
	{
		bool result = false;
		string text = infoHelper.Info.GetString("DirName");
		if (text.EndsWith("_catalogs/users", StringComparison.OrdinalIgnoreCase))
		{
			result = true;
		}
		strName = string.Empty;
		if (infoHelper.Contains("UserLoginName"))
		{
			strName = infoHelper.Info.GetString("UserLoginName");
		}
		else if (infoHelper.Contains("GroupName"))
		{
			strName = infoHelper.Info.GetString("GroupName");
		}
		return result;
	}

	private SPListItem GetListItem(SerializationInfoHelper infoHelper, SPList list, out Guid destDocId, out bool isDeleted, out bool isIdTaken, out bool bUserInfoList, out string listItemUrl, out int listItemId)
	{
		SPListItem sPListItem = null;
		destDocId = Guid.Empty;
		bool flag = false;
		isIdTaken = false;
		bUserInfoList = false;
		isDeleted = false;
		listItemId = 0;
		int num = int.Parse(infoHelper.Info.GetString("IntId"), CultureInfo.InvariantCulture);
		Guid objectId = new Guid(infoHelper.Info.GetString("DocId"));
		objectId = base.ImportObjectManager.GetTargetId(objectId);
		SPFileSystemObjectType fileSystemObjectType = GetFileSystemObjectType(infoHelper);
		string strName = null;
		listItemUrl = null;
		bUserInfoList = infoHelper != null && IsUserInfoList(infoHelper, out strName);
		bool isListItem = true;
		if (!bUserInfoList)
		{
			if ((base.ImportObjectManager.IsSystemObject(objectId, SPObjectType.DocLibFile) || base.ImportObjectManager.IsSystemObject(objectId, SPObjectType.File) || !base.ImportSettings.RetainObjectIdentity) && list.BaseType == SPBaseType.DocumentLibrary && fileSystemObjectType != SPFileSystemObjectType.Folder)
			{
				listItemUrl = GetFileUrl(infoHelper, list.ParentWeb);
			}
			if (list.BaseType == SPBaseType.DocumentLibrary || fileSystemObjectType == SPFileSystemObjectType.Folder || fileSystemObjectType == SPFileSystemObjectType.Web)
			{
				isListItem = false;
			}
			bool flag2 = !base.ImportObjectManager.IsSystemObject(objectId, SPObjectType.DocLibFile) && !base.ImportObjectManager.IsSystemObject(objectId, SPObjectType.File) && base.ImportSettings.RetainObjectIdentity;
			flag = base.ImportObjectManager.FindListItemAndReserveId(list.ID, objectId, list.ParentWeb.ID, num, isListItem, flag2, ref listItemUrl, out destDocId, out isDeleted, out listItemId, out isIdTaken);
			if (isDeleted && !flag2)
			{
				isIdTaken = true;
			}
			if (!flag && !isIdTaken && listItemId == 0)
			{
				listItemId = num;
			}
		}
		else
		{
			listItemId = num;
			destDocId = objectId;
		}
		if (!flag && infoHelper == null)
		{
			return null;
		}
		SPQuery sPQuery = new SPQuery();
		sPQuery.DatesInUtc = true;
		if (bUserInfoList)
		{
			if (listItemId == 1073741823 || listItemId == 1073741822)
			{
				return null;
			}
			if (string.IsNullOrEmpty(strName) || listItemId > 1073741823)
			{
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.Verbose, base.LoggerObject, string.Format(CultureInfo.InvariantCulture, "Skipping list item from user info list during import. ListItemId = [{0}], Name=[{1}]. This looks like data corruption.", new object[2] { listItemId, strName }));
				return null;
			}
			sPQuery.Query = "<Where><Eq><FieldRef Name=\"Name\" /><Value Type=\"Text\">" + strName + "</Value></Eq></Where>";
		}
		else
		{
			sPQuery.ViewAttributes = "Scope=\"RecursiveAll\"";
			sPQuery.Query = "<Where><Eq><FieldRef Name=\"ID\" /><Value Type=\"Integer\">" + listItemId.ToString(CultureInfo.InvariantCulture) + "</Value></Eq></Where>";
			sPQuery.MeetingInstanceId = -1;
		}
		sPQuery.ViewFields = "<FieldRef Name=\"ID\"/><FieldRef Name=\"PermMask\"/>";
		if (list.EnableAttachments)
		{
			sPQuery.ViewFields += "<FieldRef Name=\"Attachments\"/>";
		}
		if ((list.BaseTemplate == SPListTemplateType.DocumentLibrary || list.BaseTemplate == SPListTemplateType.PictureLibrary) && fileSystemObjectType == SPFileSystemObjectType.File)
		{
			sPQuery.ViewFields += "<FieldRef Name=\"ImageHeight\"/><FieldRef Name=\"ImageWidth\"/>";
		}
		sPQuery.RowLimit = 1u;
		sPQuery.IncludeAllUserPermissions = false;
		sPQuery.IncludeMandatoryColumns = false;
		sPQuery.IndividualProperties = false;
		sPQuery.RecurrenceOrderBy = false;
		SPListItemCollection sPListItemCollection = new SPListItemCollection(list, sPQuery);
		sPListItemCollection.AvoidUserLookupForSelect = true;
		if (bUserInfoList)
		{
			if (sPListItemCollection.Count == 1)
			{
				sPListItem = new SPListItem(sPListItemCollection, 0);
				isIdTaken = false;
			}
			if (!isIdTaken && !isDeleted)
			{
				ReserveId(list.ParentWeb.Site.ID, list.ParentWeb.ID, list.ID, listItemId);
			}
		}
		else if (flag)
		{
			sPListItem = new SPListItem(sPListItemCollection, 0, listItemId);
		}
		if (sPListItem == null)
		{
			destDocId = (base.ImportSettings.RetainObjectIdentity ? objectId : Guid.NewGuid());
		}
		if (destDocId != objectId)
		{
			base.ImportObjectManager.MapObjectId(objectId, destDocId);
		}
		return sPListItem;
	}

	private SPListItem GetListItemForDelete(DeploymentObject deployObject, SPList list, out bool isDeleted, out bool bUserInfoList)
	{
		SPListItem result = null;
		bool flag = false;
		int listItemId = 0;
		isDeleted = false;
		bUserInfoList = false;
		if (!deployObject.Id.Equals(Guid.Empty) && base.ImportSettings.RetainObjectIdentity && !base.ImportObjectManager.IsSystemObject(deployObject.Id, SPObjectType.ListItem))
		{
			flag = base.ImportObjectManager.FindListItemInDatabase(list.ID, deployObject.Id, out isDeleted, out listItemId);
		}
		else
		{
			string text = null;
			string targetParentUrl = base.ImportObjectManager.GetTargetParentUrl(deployObject.Id, deployObject.ParentId);
			text = ((targetParentUrl == null) ? base.ImportObjectManager.ConvertToDestinationServerRelativeUrl(deployObject.Url) : Path.Combine(targetParentUrl, Path.GetFileName(deployObject.Url)));
			flag = base.ImportObjectManager.FindListItemInDatabase(list.ID, text, out isDeleted, out listItemId);
		}
		if (flag)
		{
			SPQuery sPQuery = new SPQuery();
			string text2 = listItemId.ToString(CultureInfo.InvariantCulture);
			sPQuery.Query = "<Where><Eq><FieldRef Name=\"ID\" /><Value Type=\"Integer\">" + text2 + "</Value></Eq></Where>";
			sPQuery.DatesInUtc = true;
			sPQuery.ViewAttributes = "Scope=\"RecursiveAll\"";
			sPQuery.MeetingInstanceId = -1;
			sPQuery.RowLimit = 1u;
			sPQuery.IncludeAllUserPermissions = false;
			sPQuery.IncludeMandatoryColumns = false;
			sPQuery.IndividualProperties = false;
			sPQuery.RecurrenceOrderBy = false;
			SPListItemCollection sPListItemCollection = new SPListItemCollection(list, sPQuery);
			sPListItemCollection.AvoidUserLookupForSelect = true;
			result = new SPListItem(sPListItemCollection, 0, listItemId);
		}
		return result;
	}

	protected override void DeleteObject(DeploymentObject deployObject)
	{
		Guid guidWeb = Guid.Empty;
		Guid guidList = Guid.Empty;
		SPListItem sPListItem = null;
		bool bUserInfoList = false;
		bool isDeleted = false;
		Utility.SplitUrl(deployObject.Url, out var dirName, out var leafName);
		base.ImportObjectManager.EnsureParentWebIdAndListId(deployObject);
		if (deployObject.ParentWebId != Guid.Empty)
		{
			SPWeb parentWeb = GetParentWeb(deployObject.ParentWebId, deployObject.Id, deployObject.ParentId, dirName, leafName, ref guidWeb, ref guidList);
			SPList list = GetList(deployObject.ParentId, Guid.Empty, deployObject.Id, parentWeb, guidList);
			sPListItem = GetListItemForDelete(deployObject, list, out isDeleted, out bUserInfoList);
		}
		if (sPListItem != null && !bUserInfoList && !isDeleted)
		{
			base.ImportSettings.Logger.Log(DeploymentLogSeverity.Verbose, base.LoggerObject, SPResource.GetString("DeletingItem"));
			sPListItem.UnrestrictedUpdate = base.ImportSettings.IsTrusted;
			try
			{
				sPListItem.Delete();
				return;
			}
			catch (SPException ex)
			{
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, base.LoggerObject, ex.Message);
				if (base.ImportSettings.HaltOnNonfatalError)
				{
					throw;
				}
				return;
			}
		}
		if (!bUserInfoList)
		{
			base.ImportSettings.Logger.Log(DeploymentLogSeverity.Verbose, base.LoggerObject, SPResource.GetString("CannotDeleteObject", SPResource.GetString("ListItemObject"), deployObject.Id.ToString()));
		}
	}

	private void FixBrokenLookups(SPListItem listItem, SerializationInfoHelper infoHelper)
	{
		Guid key = new Guid(infoHelper.Info.GetString("ParentListId"));
		int @int = infoHelper.Info.GetInt32("IntId");
		DeploymentLookupList value = null;
		if (base.ImportObjectManager.LookupListMap.TryGetValue(key, out value))
		{
			DeploymentLookupItem value2 = null;
			if (value.Items.TryGetValue(@int, out value2))
			{
				base.ImportObjectManager.SourceIdToLookupItemMap.Add(value2.DocId, new DeploymentLookupItem(listItem.ID, listItem.ParentList.ID));
				base.ImportObjectManager.FixBrokenLookupsForListItem(value2.DocId);
			}
		}
	}

	private void ReserveId(Guid siteId, Guid webId, Guid listId, int itemId)
	{
		SqlSession readOnlySqlSession = base.ImportObjectManager.ReadOnlySqlSession;
		using SqlCommand sqlCommand = new SqlCommand();
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.CommandText = "proc_DeplReserveNextAvailableId ";
		sqlCommand.Parameters.Add(new SqlParameter("@SiteId", SqlDbType.UniqueIdentifier));
		sqlCommand.Parameters.Add(new SqlParameter("@WebId", SqlDbType.UniqueIdentifier));
		sqlCommand.Parameters.Add(new SqlParameter("@ListId", SqlDbType.UniqueIdentifier));
		sqlCommand.Parameters.Add(new SqlParameter("@ListItemId", SqlDbType.Int));
		sqlCommand.Parameters["@SiteId"].Value = siteId;
		sqlCommand.Parameters["@WebId"].Value = webId;
		sqlCommand.Parameters["@ListId"].Value = listId;
		sqlCommand.Parameters["@ListItemId"].Value = itemId;
		readOnlySqlSession.ExecuteNonQuery(sqlCommand);
	}
}
