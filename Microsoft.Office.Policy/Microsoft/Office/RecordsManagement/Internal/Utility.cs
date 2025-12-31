using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net.Mail;
using System.Reflection;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using Microsoft.Office.DocumentManagement;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.RecordsManagement.Holds;
using Microsoft.Office.RecordsManagement.RecordsRepository;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Discovery.Internal;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Deployment;
using Microsoft.SharePoint.Email;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.RecordsManagement.Internal;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
internal sealed class Utility : Microsoft.Office.DocumentManagement.CommonUtility
{
	[Flags]
	internal enum FieldFlags
	{
		Required = 1,
		ReadOnly = 2,
		Sealed = 4,
		Hidden = 8,
		ClientHidden = 0x10,
		DefaultView = 0x20,
		ShowInProps = 0x40
	}

	internal sealed class UniqueListManager
	{
		internal static SPList EnsureSetupList(string strSaveName, SPWeb web, string strListTitle, string strListDescription, EcmCommonUrls.Id urlId, SPListTemplateType listTemplateType, bool fOnQuickLaunch, bool fHidden)
		{
			SPList sPList = GetList(strSaveName, web, fThrowIfNotFound: false);
			if (sPList == null)
			{
				sPList = Utility.EnsureSetupList(web, strListTitle, strListDescription, urlId, listTemplateType, fOnQuickLaunch, fHidden);
				SaveList(strSaveName, web, sPList);
				Hold.AllowListDeletion(sPList, fAllow: false);
			}
			return sPList;
		}

		internal static void SaveList(string strSaveName, SPWeb webSaveLocation, SPList list)
		{
			SPPropertyBag properties = webSaveLocation.Properties;
			properties[strSaveName] = list.ID.ToString();
			properties.Update();
		}

		internal static SPList GetList(string strSaveName, SPWeb webSaveLocation, bool fThrowIfNotFound)
		{
			return GetList(strSaveName, webSaveLocation, fThrowIfNotFound, PolicyResourceManager.Ids.IDS_Null);
		}

		internal static SPList GetList(string strSaveName, SPWeb webSaveLocation, PolicyResourceManager.Ids messageOnError)
		{
			return GetList(strSaveName, webSaveLocation, fThrowIfNotFound: true, messageOnError);
		}

		internal static SPList GetList(string strSaveName, SPWeb webSaveLocation, bool fThrowIfNotFound, PolicyResourceManager.Ids messageOnError)
		{
			SPList sPList = null;
			Exception ex = null;
			using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
			{
				try
				{
					if (webSaveLocation.Properties.ContainsKey(strSaveName))
					{
						sPList = webSaveLocation.Lists[new Guid(webSaveLocation.Properties[strSaveName])];
					}
				}
				catch (Exception ex2)
				{
					sPList = null;
					ex = ex2;
				}
			}
			if (sPList == null && fThrowIfNotFound)
			{
				UnauthorizedAccessException ex3 = ex as UnauthorizedAccessException;
				if (ex3 != null)
				{
					if (messageOnError != PolicyResourceManager.Ids.IDS_Null)
					{
						ex3 = new UnauthorizedAccessException(GetResourceString(messageOnError), ex3);
					}
					SPUtility.HandleAccessDenied(ex3);
				}
				if (messageOnError != PolicyResourceManager.Ids.IDS_Null)
				{
					throw new SPException(GetResourceString(messageOnError), ex);
				}
				throw new ArgumentException(strSaveName);
			}
			return sPList;
		}

		internal static void DeleteList(string strSaveName, SPWeb webSaveLocation, bool fThrowIfNotFound, PolicyResourceManager.Ids messageOnError)
		{
			SPList list = GetList(strSaveName, webSaveLocation, fThrowIfNotFound, messageOnError);
			if (list != null)
			{
				Hold.AllowListDeletion(list, fAllow: true);
				list.Delete();
				webSaveLocation.Properties.Remove(strSaveName);
			}
		}
	}

	internal delegate bool IntervalProcessing();

	internal const int MaxLeafName = 128;

	internal const string LongComplianceJobIntervalKey = "dlc_LongComplianceJobInterval";

	internal const int LongComplianceJobInvervalDefault = 156;

	internal const string FieldXmlTemplate = "<Field ID=\"{0}\" SourceID=\"http://schemas.microsoft.com/sharepoint/v3\" \r\n                  Name=\"{1}\" \r\n                  StaticName=\"{1}\" \r\n                  Group=\"{2}\" \r\n                  DisplayName=\"{3}\" \r\n                  Type=\"{4}\" \r\n                  CanToggleHidden=\"{5}\" \r\n                  Sealed=\"{6}\" \r\n                  MaxLength=\"{7}\"\r\n                  Required=\"{8}\"\r\n                  Hidden=\"{9}\"\r\n             ></Field>";

	private const string SystemAccountSidKeyName = "SystemAccountSid";

	internal const char SubstituteChar = '_';

	internal const string IllegalCharsInGroupName = "/\\[]:|<>+=;,?*'\"@";

	public const string IsDialogQueryParameter = "IsDlg";

	public const string IsDialogQueryParameterTrue = "1";

	internal const string Discovery_FederationSettings_Keys = "Discovery_FederationSettings_Keys";

	internal const string Discovery_FederationSettings_Key_Prefix = "Discovery_FederationSettings_Prefix";

	private static ThreadSafeDictionary<string, object> s_objCache = new ThreadSafeDictionary<string, object>(50);

	internal static string AttributeTrueValue = bool.TrueString.ToLowerInvariant();

	internal static string AttributeFalseValue = bool.FalseString.ToLowerInvariant();

	public static readonly string PolicyAssemblyFullyQualifiedName = Assembly.GetExecutingAssembly().FullName;

	internal static string RouterMarkedRecord = "_dlc_router_declared_record";

	private static string[] s_aspNetSuffixes = new string[4] { ".aspx", ".svc", ".ashx", ".asmx" };

	private static bool[] legalUrlChars = new bool[160]
	{
		false, false, false, false, false, false, false, false, false, false,
		false, false, false, false, false, false, false, false, false, false,
		false, false, false, false, false, false, false, false, false, false,
		false, false, true, true, false, false, true, false, false, true,
		true, true, false, true, true, true, true, true, true, true,
		true, true, true, true, true, true, true, true, false, true,
		false, true, false, false, true, true, true, true, true, true,
		true, true, true, true, true, true, true, true, true, true,
		true, true, true, true, true, true, true, true, true, true,
		true, true, false, true, true, true, true, true, true, true,
		true, true, true, true, true, true, true, true, true, true,
		true, true, true, true, true, true, true, true, true, true,
		true, true, true, false, false, false, false, false, false, false,
		false, false, false, false, false, false, false, false, false, false,
		false, false, false, false, false, false, false, false, false, false,
		false, false, false, false, false, false, false, false, false, false
	};

	internal static bool IsPolicyIntervalNoOpEnabled
	{
		get
		{
			VariantConfigurationSnapshot globalSnapshot = VariantConfiguration.GetGlobalSnapshot();
			return globalSnapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.IPPolicyIntervalNoOp, new KeyValuePair<string, string>[0])?.Enabled ?? false;
		}
	}

	private Utility()
	{
	}

	private static string GetResourceStringCore(CultureInfo culture, string resourceId, params object[] values)
	{
		string text = PolicyResourceManager.GetString(resourceId, culture);
		if (values != null && values.Length > 0)
		{
			text = string.Format(CultureInfo.InvariantCulture, text, values);
		}
		return text;
	}

	internal static string GetResourceString(string strResourceId, params object[] values)
	{
		return GetResourceStringCore(CultureInfo.CurrentUICulture, strResourceId, values);
	}

	internal static string GetResourceString(string strResourceId)
	{
		return GetResourceString(strResourceId, null);
	}

	private static string GetResourceStringCore(CultureInfo culture, PolicyResourceManager.Ids ids, params object[] values)
	{
		string text = PolicyResourceManager.GetString(ids, culture);
		if (values != null && values.Length > 0)
		{
			text = string.Format(CultureInfo.InvariantCulture, text, values);
		}
		return text;
	}

	internal static string GetResourceString(PolicyResourceManager.Ids ids, params object[] values)
	{
		return GetResourceStringCore(CultureInfo.CurrentUICulture, ids, values);
	}

	internal static string GetResourceString(PolicyResourceManager.Ids ids)
	{
		return GetResourceString(ids, null);
	}

	internal static string GetWebLangResourceString(SPWeb web, PolicyResourceManager.Ids ids, params object[] values)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		return GetResourceStringCore(web.UICulture, ids, values);
	}

	internal static string GetWebLangResourceString(SPWeb web, PolicyResourceManager.Ids ids)
	{
		return GetWebLangResourceString(web, ids, null);
	}

	internal static string GetResxResourceString(string resourceId)
	{
		return SPUtility.GetLocalizedString(resourceId, null, (uint)CultureInfo.CurrentUICulture.LCID);
	}

	internal static string GetFormatedResxResourceString(SPWeb web, string resourceId, params object[] values)
	{
		return string.Format(web.UICulture, SPUtility.GetLocalizedString(resourceId, null, (uint)CultureInfo.CurrentUICulture.LCID), values);
	}

	internal static string GetWebPageResxResourceString(string resourceFile, string resourceId)
	{
		return (string)HttpContext.GetGlobalResourceObject(resourceFile, resourceId, CultureInfo.CurrentUICulture);
	}

	internal static string GetSharePointResourceString(string resourceId, params object[] values)
	{
		if (string.IsNullOrEmpty(resourceId))
		{
			throw new ArgumentException("resourceId");
		}
		return SPResource.GetString(CultureInfo.CurrentUICulture, resourceId, values);
	}

	internal static string GetSharePointResourceString(string resourceId)
	{
		return GetSharePointResourceString(resourceId, null);
	}

	internal static void AddField(SPContentType ct, SPField fld)
	{
		if (ct == null)
		{
			throw new ArgumentNullException("ct");
		}
		if (fld == null)
		{
			throw new ArgumentNullException("fld");
		}
		try
		{
			if (ct.FieldLinks[fld.Id] == null)
			{
				ct.FieldLinks.Add(new SPFieldLink(fld));
				ULS.SendTraceTag(959870569u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Field Ref {0} was added to content type {1}", fld.Title, ct.Name);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(959870570u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Field Ref {0} was not added to content type {1} since it might already exist: {2}", fld.Title, ct.Name, ex.Message);
		}
	}

	internal static SPField AddFieldToWebAsXml(SPWeb web, Guid id, string internalName, string xmlDefinition)
	{
		ULS.SendTraceTag(930177593u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Adding Field to web as xml.  Field ID={0}, Field Name={1}", id.ToString("B"), internalName);
		SPFieldCollection fields = web.Fields;
		SPField result = null;
		if (web.AvailableFields.ContainsField(internalName) || fields.ContainsField(internalName))
		{
			result = web.AvailableFields.GetFieldByInternalName(internalName);
		}
		else
		{
			try
			{
				string strName = fields.AddFieldAsXml(xmlDefinition);
				result = fields.GetFieldByInternalName(strName);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(959870571u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Could not create field ID={0}, Field Name={1}. Exception: {2}", id, internalName, ex.Message);
			}
		}
		return result;
	}

	internal static SPField AddFieldToWebAsXml(SPWeb web, Guid fieldId, string fieldInternalName, string fieldGroup, string fieldDisplayName, string type, bool canToggleHidden, bool isSealed, string maxLength, bool required, bool hidden)
	{
		string xmlDefinition = string.Format(CultureInfo.InvariantCulture, "<Field ID=\"{0}\" SourceID=\"http://schemas.microsoft.com/sharepoint/v3\" \r\n                  Name=\"{1}\" \r\n                  StaticName=\"{1}\" \r\n                  Group=\"{2}\" \r\n                  DisplayName=\"{3}\" \r\n                  Type=\"{4}\" \r\n                  CanToggleHidden=\"{5}\" \r\n                  Sealed=\"{6}\" \r\n                  MaxLength=\"{7}\"\r\n                  Required=\"{8}\"\r\n                  Hidden=\"{9}\"\r\n             ></Field>", fieldId.ToString("B"), fieldInternalName, fieldGroup, fieldDisplayName, type, canToggleHidden ? "TRUE" : "FALSE", isSealed ? "TRUE" : "FALSE", string.IsNullOrEmpty(maxLength) ? "255" : maxLength, required ? "TRUE" : "FALSE", hidden ? "TRUE" : "FALSE");
		return AddFieldToWebAsXml(web, fieldId, fieldInternalName, xmlDefinition);
	}

	internal static void DeleteField(SPContentType ct, string fieldInternalName)
	{
		if (ct != null && !string.IsNullOrEmpty(fieldInternalName))
		{
			ct.FieldLinks.Delete(fieldInternalName);
		}
	}

	internal static void DeleteField(SPContentType ct, Guid fieldId)
	{
		ct?.FieldLinks.Delete(fieldId);
	}

	internal static bool? MarkFieldAsIndexedAndPushChanges(SPWeb web, Guid fieldId, bool fForce)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		try
		{
			SPField sPField = web.Fields[fieldId];
			if (fForce || !sPField.Indexed)
			{
				sPField.Indexed = true;
				sPField.Update(pushChangesToLists: true);
				return true;
			}
			return null;
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(1647406641u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Monitorable, "MarkFieldAsIndexedAndPushChanges: Unable to index field {0} - SPException ({1}): {2}", fieldId.ToString("B"), ex.ErrorCode, ex.Message);
		}
		catch (ArgumentException ex2)
		{
			ULS.SendTraceTag(1630812278u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Monitorable, "MarkFieldAsIndexedAndPushChanges: Unable to index field {0}: {1}", fieldId.ToString("B"), ex2.Message);
		}
		return false;
	}

	internal static SPList GetListFromWeb(SPWeb web, string listUrl)
	{
		return web.GetList(SPUrlUtility.CombineUrl(web.ServerRelativeUrl, listUrl));
	}

	internal static bool TryGetFolderByID(SPList list, int itemId, out SPFolder folder)
	{
		folder = null;
		try
		{
			SPListItem itemById = list.GetItemById(itemId);
			if (itemById != null)
			{
				folder = itemById.Folder;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1953855864u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "TryGetFolderByID: ArgumentOutOfRangeException get folder from id {0} {1} {2}", itemId.ToString(CultureInfo.InvariantCulture), ex.Message, ex.StackTrace);
			folder = null;
		}
		return folder != null;
	}

	internal static bool TryGetFolderByID(SPList list, Guid itemId, out SPFolder folder)
	{
		folder = null;
		try
		{
			SPListItem itemByUniqueId = list.GetItemByUniqueId(itemId);
			if (itemByUniqueId != null)
			{
				folder = itemByUniqueId.Folder;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1953856104u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "TryGetFolderByID: Exception get folder from ID {0} {1} {2}", itemId.ToString(), ex.Message, ex.StackTrace);
			folder = null;
		}
		return folder != null;
	}

	internal static string GetSystemAccountSid(SPSite site)
	{
		string text;
		if (s_objCache.TryGetValue("SystemAccountSid", out var value))
		{
			text = (string)value;
		}
		else
		{
			text = site.SystemAccount.Sid;
			s_objCache["SystemAccountSid"] = text;
		}
		return text;
	}

	internal static T CreateInstanceOfType<T>(string strAssemblyName, string strClassName, bool fThrowOnError, bool fCacheInstances)
	{
		if (string.IsNullOrEmpty(strClassName))
		{
			throw new ArgumentNullException("strClassName");
		}
		object value = null;
		try
		{
			if (fCacheInstances && s_objCache.TryGetValue(strClassName, out value))
			{
				if (!(value is T))
				{
					if (fThrowOnError)
					{
						throw new InvalidCastException(strClassName);
					}
					value = null;
				}
				return (T)value;
			}
			Type type;
			if (string.IsNullOrEmpty(strAssemblyName))
			{
				type = Type.GetType(strClassName, fThrowOnError, ignoreCase: false);
			}
			else
			{
				Assembly assembly = Assembly.Load(strAssemblyName);
				type = assembly.GetType(strClassName, fThrowOnError, ignoreCase: false);
			}
			value = Activator.CreateInstance(type, nonPublic: true);
			if (fCacheInstances)
			{
				s_objCache[strClassName] = value;
			}
			if (!(value is T))
			{
				if (fThrowOnError)
				{
					throw new InvalidCastException(strClassName);
				}
				value = null;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(963010937u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Unable to instantiate type class '{0}' from assembly '{1}'.  Error:\n\n{2}", strClassName, strAssemblyName, ex.Message);
			value = null;
			if (fThrowOnError)
			{
				throw;
			}
		}
		return (T)value;
	}

	[Obsolete("Provisioning occurs as part of activating the RecordsManagement feature.")]
	public static bool Provision()
	{
		return true;
	}

	internal static byte[] RgbFromString(string str)
	{
		return Encoding.UTF8.GetBytes(str);
	}

	internal static SPList EnsureSetupList(SPWeb web, string strListTitle, string strListDescription, EcmCommonUrls.Id urlId, SPListTemplateType listTemplateType, bool fOnQuickLaunch, bool fHidden)
	{
		ULS.SendTraceTag(930177634u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Setting up list.  List name={0}", strListTitle);
		string listTitle = ((!strListTitle.Contains("$Resources:")) ? strListTitle : SPUtility.GetLocalizedString(strListTitle, null, web.Language));
		SPList list = web.Lists.TryGetList(listTitle);
		if (list == null && !EcmCommonUrls.TryGetList(web, urlId, out list))
		{
			Guid guid = listTemplateType switch
			{
				SPListTemplateType.DocumentLibrary => WssFeatureIds.DocumentLibrary, 
				SPListTemplateType.GenericList => WssFeatureIds.CustomList, 
				SPListTemplateType.Announcements => WssFeatureIds.AnnouncementsList, 
				_ => throw new ArgumentException("listTemplateType"), 
			};
			string url = EcmCommonUrls.GetUrl(web, urlId);
			Guid uniqueID = web.Lists.Add(strListTitle, strListDescription, url, guid.ToString(), (int)listTemplateType, null);
			list = web.Lists[uniqueID];
		}
		if (list != null)
		{
			bool flag = false;
			if (list.OnQuickLaunch != fOnQuickLaunch)
			{
				list.OnQuickLaunch = fOnQuickLaunch;
				flag = true;
			}
			if (list.Hidden != fHidden)
			{
				list.Hidden = fHidden;
				flag = true;
			}
			if (flag)
			{
				list.Update();
			}
		}
		return list;
	}

	internal static SPFolder EnsureListSubFolder(SPFolder parentFolder, string strFolder)
	{
		return EnsureListSubFolder(parentFolder, strFolder, convertToValidUrl: false, approveFolderOnCreate: false);
	}

	internal static SPFolder EnsureListSubFolder(SPFolder parentFolder, string strFolder, bool convertToValidUrl, bool approveFolderOnCreate)
	{
		if (parentFolder == null)
		{
			throw new ArgumentNullException("parentFolder");
		}
		if (string.IsNullOrEmpty(strFolder))
		{
			throw new ArgumentException();
		}
		string text = strFolder;
		if (EndsWithAspNetSuffix(text))
		{
			if (!convertToValidUrl)
			{
				ULS.SendTraceTag(1668118066u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Folder {0} cannot be created in {1}: Folder name contains Asp Net extensions \".aspx\", \".svc\", \".ashx\", \".asmx\" and is invalid", strFolder, parentFolder.ServerRelativeUrl);
				return null;
			}
			text = Path.GetFileNameWithoutExtension(strFolder);
		}
		if (!SPUrlUtility.IsLegalFileName(strFolder))
		{
			if (!convertToValidUrl)
			{
				ULS.SendTraceTag(1668118067u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Folder {0} cannot be created in {1}: Folder name containsinvalid characters", strFolder, parentFolder.ServerRelativeUrl);
				return null;
			}
			text = ConvertToValidUrlFileName(strFolder, ' ');
			if (text.Length > 128)
			{
				text = text.Substring(0, 128);
			}
		}
		SPFolder sPFolder = null;
		try
		{
			sPFolder = parentFolder.ParentWeb.GetFolder(SPUrlUtility.CombineUrl(parentFolder.ServerRelativeUrl, text));
		}
		catch (InvalidCastException ex)
		{
			ULS.SendTraceTag(946236018u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "InvalidCastException was thrown: {0}. File exists of the same name {1} in {2}", ex.StackTrace, text, parentFolder.Url);
			return null;
		}
		catch (ArgumentException ex2)
		{
			ULS.SendTraceTag(959870572u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Exception was thrown: {0}. Folder {1} already exists in {2}", ex2.StackTrace, text, parentFolder.Url);
			return null;
		}
		catch (SPException ex3)
		{
			ULS.SendTraceTag(959870573u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Exception was thrown: {0}. Folder {1} already exists in {2}", ex3.StackTrace, text, parentFolder.Url);
		}
		catch (FileNotFoundException ex4)
		{
			ULS.SendTraceTag(959870574u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Exception was thrown: {0}. Folder {1} already exists in {2}", ex4.StackTrace, text, parentFolder.Url);
		}
		catch (Exception ex5)
		{
			ULS.SendTraceTag(830043703u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Exception was thrown: {0}. Folder {1} may not exist in {2}", ex5.Message, text, parentFolder.Url);
		}
		if (sPFolder == null || !sPFolder.Exists)
		{
			ULS.SendTraceTag(830043704u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Creating subfolder for folder={0} named={1}.", parentFolder.Url, text);
			bool allowUnsafeUpdates = parentFolder.ParentWeb.AllowUnsafeUpdates;
			try
			{
				parentFolder.ParentWeb.AllowUnsafeUpdates = true;
				sPFolder = parentFolder.SubFolders.Add(text);
				if (approveFolderOnCreate)
				{
					ApproveFolder(sPFolder);
				}
			}
			finally
			{
				parentFolder.ParentWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
			}
		}
		return sPFolder;
	}

	internal static void ApproveFolder(SPFolder newFolder)
	{
		if (newFolder == null || !newFolder.Exists)
		{
			return;
		}
		try
		{
			if (newFolder.Item != null && newFolder.Item.ParentList.EnableModeration)
			{
				SPModerationInformation moderationInformation = newFolder.Item.ModerationInformation;
				if (moderationInformation.Status != SPModerationStatusType.Approved)
				{
					moderationInformation.Status = SPModerationStatusType.Approved;
					newFolder.Item.Update();
				}
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(1701144881u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Exception thrown on fixing moderation status: {0}. Folder {1} was created", ex.Message, newFolder.ServerRelativeUrl);
		}
	}

	internal static SPView EnsureSetupListDefaultView(SPList list, string[] rgstrColumns, bool fTryType)
	{
		ULS.SendTraceTag(930177638u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Setting default view for list={0}.", list.ID.ToString());
		SPView defaultView = list.DefaultView;
		defaultView.ViewFields.DeleteAll();
		if (fTryType)
		{
			try
			{
				defaultView.ViewFields.Add("Type");
			}
			catch
			{
			}
		}
		for (int i = 0; i < rgstrColumns.Length; i++)
		{
			defaultView.ViewFields.Add(rgstrColumns[i]);
		}
		defaultView.Update();
		return defaultView;
	}

	internal static SPView EnsureSetupListDefaultView(SPList list, Guid[] rgguidColumns)
	{
		ULS.SendTraceTag(930177639u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Setting default view for list={0}.", list.ID.ToString());
		SPView defaultView = list.DefaultView;
		defaultView.ViewFields.DeleteAll();
		SPFieldCollection fields = list.Fields;
		for (int i = 0; i < rgguidColumns.Length; i++)
		{
			defaultView.ViewFields.Add(fields[rgguidColumns[i]]);
		}
		try
		{
			defaultView.Update();
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(1700949298u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "The following error occurred during the update:\n\n{0}.", ex.ToString());
		}
		return defaultView;
	}

	internal static Microsoft.SharePoint.WebPartPages.WebPart EnsureSetupWebPart(SPWeb web, SPList list, string strZoneId, int nPartOrder)
	{
		ULS.SendTraceTag(930177640u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Setting web part for list={0} in zone={1}.", list.ID.ToString(), strZoneId);
		SPLimitedWebPartManager limitedWebPartManager = web.GetLimitedWebPartManager("default.aspx", PersonalizationScope.Shared);
		ArrayList arrayList = new ArrayList();
		foreach (System.Web.UI.WebControls.WebParts.WebPart webPart4 in limitedWebPartManager.WebParts)
		{
			if (webPart4 is ListViewWebPart listViewWebPart && listViewWebPart.ZoneID == strZoneId && (listViewWebPart.Title == list.Title || listViewWebPart.ListName.ToUpper(CultureInfo.InvariantCulture) == list.ID.ToString("B").ToUpper(CultureInfo.InvariantCulture)))
			{
				arrayList.Add(listViewWebPart);
			}
			else if (webPart4 is XsltListViewWebPart xsltListViewWebPart && xsltListViewWebPart.ZoneID == strZoneId && (xsltListViewWebPart.Title == list.Title || xsltListViewWebPart.ListName.ToUpper(CultureInfo.InvariantCulture) == list.ID.ToString("B").ToUpper(CultureInfo.InvariantCulture)))
			{
				arrayList.Add(xsltListViewWebPart);
			}
		}
		foreach (System.Web.UI.WebControls.WebParts.WebPart item in arrayList)
		{
			limitedWebPartManager.DeleteWebPart(item);
		}
		Microsoft.SharePoint.WebPartPages.WebPart webPart3 = SPWebPartManager.CreateWebPartFromList(list);
		limitedWebPartManager.AddWebPart(webPart3, strZoneId, nPartOrder);
		return webPart3;
	}

	internal static string FixSharePointGroupName(string name)
	{
		char[] array = name.ToCharArray();
		for (int i = 0; i < array.Length; i++)
		{
			if ("/\\[]:|<>+=;,?*'\"@".IndexOf(array[i]) >= 0)
			{
				array[i] = '_';
			}
		}
		return new string(array);
	}

	internal static void SetSecurablePermissions(SPSecurableObject iso, SPRoleAssignment spra, SPRoleDefinition sprd, bool inheritPerms)
	{
		if (iso != null && spra != null && sprd != null)
		{
			SPRoleDefinitionBindingCollection sPRoleDefinitionBindingCollection = new SPRoleDefinitionBindingCollection();
			sPRoleDefinitionBindingCollection.Add(sprd);
			spra.ImportRoleDefinitionBindings(sPRoleDefinitionBindingCollection);
			if (!iso.HasUniqueRoleAssignments)
			{
				iso.BreakRoleInheritance(inheritPerms);
			}
			iso.RoleAssignments.Add(spra);
		}
	}

	internal static SPUserInfo GetUserInfoFromUser(SPUser currentUser)
	{
		SPUserInfo result = default(SPUserInfo);
		if (currentUser != null)
		{
			result.Email = currentUser.Email;
			result.LoginName = currentUser.LoginName;
			result.Name = currentUser.Name;
			result.Notes = currentUser.Notes;
		}
		return result;
	}

	internal static SPUserInfo UserInfoFromLoginName(string strUserLoginName, SPWeb m_web, bool resolveUser)
	{
		SPUserInfo result = new SPUserInfo
		{
			LoginName = strUserLoginName,
			Name = "",
			Email = "",
			Notes = ""
		};
		if (!resolveUser || string.IsNullOrEmpty(strUserLoginName))
		{
			return result;
		}
		bool flag = false;
		if (m_web.IsADAccountCreationMode)
		{
			flag = true;
		}
		else
		{
			string email = null;
			string displayName = null;
			try
			{
				SPUtility.GetFullNameandEmailfromLogin(m_web, strUserLoginName, out displayName, out email);
			}
			catch (Exception)
			{
				try
				{
					displayName = SPUtility.GetFullNameFromLoginEx(m_web.Site, strUserLoginName, out var bIsDL);
					if (bIsDL)
					{
						flag = true;
					}
					email = "";
				}
				catch
				{
					flag = !SPUtility.IsLoginValid(m_web.Site, strUserLoginName);
				}
			}
			result.Name = displayName;
			result.Email = email;
		}
		if (flag)
		{
			throw new SPException();
		}
		return result;
	}

	internal static void SendEmail(SPWebApplication webApp, string strTo, string strFrom, string strSubject, string strBody, bool bIsBodyHtml)
	{
		if (webApp.OutboundMailServiceInstance == null || string.IsNullOrEmpty(webApp.OutboundMailServiceInstance.Server.Name) || string.IsNullOrEmpty(strTo))
		{
			return;
		}
		Encoding uTF = Encoding.UTF8;
		try
		{
			uTF = Encoding.GetEncoding(webApp.OutboundMailCodePage);
		}
		catch (Exception)
		{
			uTF = Encoding.UTF8;
		}
		using System.Net.Mail.MailMessage mailMessage = new System.Net.Mail.MailMessage();
		mailMessage.Body = strBody;
		mailMessage.BodyEncoding = uTF;
		mailMessage.IsBodyHtml = bIsBodyHtml;
		mailMessage.Subject = strSubject;
		mailMessage.SubjectEncoding = uTF;
		mailMessage.To.Add(new MailAddress(strTo));
		if (!string.IsNullOrWhiteSpace(strFrom))
		{
			mailMessage.From = new MailAddress(strFrom);
		}
		if (SPMailMessageHelper.TrySendMailMessage(webApp, mailMessage))
		{
			ULS.SendTraceTag(9188382u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Mail sent");
		}
		else
		{
			ULS.SendTraceTag(9188383u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Failure sending email");
		}
	}

	internal static bool TryDeserializeFileSubmissionProperty(string propertyName, out string[] propertyIdentifiers)
	{
		bool result = false;
		propertyIdentifiers = null;
		if (string.IsNullOrEmpty(propertyName))
		{
			return result;
		}
		if (propertyName.IndexOf(Microsoft.Office.DocumentManagement.CommonUtility.LookUpFieldDelimiter, StringComparison.OrdinalIgnoreCase) >= 0)
		{
			propertyIdentifiers = propertyName.Split(Microsoft.Office.DocumentManagement.CommonUtility.LookUpFieldDelimiters, StringSplitOptions.RemoveEmptyEntries);
			if (propertyIdentifiers.Length != 2)
			{
				ULS.SendTraceTag(1634088498u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Unexpected recordsrepositoryproperty name {0} in Official file submission properties", propertyName);
			}
			else
			{
				result = true;
			}
		}
		return result;
	}

	internal static SPFieldType SPFieldTypeFromString(string strFieldName)
	{
		SPFieldType result = SPFieldType.Invalid;
		switch (strFieldName)
		{
		case "Integer":
			result = SPFieldType.Integer;
			break;
		case "Text":
			result = SPFieldType.Text;
			break;
		case "Note":
			result = SPFieldType.Note;
			break;
		case "DateTime":
			result = SPFieldType.DateTime;
			break;
		case "Counter":
			result = SPFieldType.Counter;
			break;
		case "Choice":
			result = SPFieldType.Choice;
			break;
		case "Lookup":
			result = SPFieldType.Lookup;
			break;
		case "Boolean":
			result = SPFieldType.Boolean;
			break;
		case "Number":
			result = SPFieldType.Number;
			break;
		case "Currency":
			result = SPFieldType.Currency;
			break;
		case "URL":
			result = SPFieldType.URL;
			break;
		case "Computed":
			result = SPFieldType.Computed;
			break;
		case "Threading":
			result = SPFieldType.Threading;
			break;
		case "Guid":
			result = SPFieldType.Guid;
			break;
		case "MultiChoice":
			result = SPFieldType.MultiChoice;
			break;
		case "GridChoice":
			result = SPFieldType.GridChoice;
			break;
		case "Calculated":
			result = SPFieldType.Calculated;
			break;
		case "File":
			result = SPFieldType.File;
			break;
		case "Attachments":
			result = SPFieldType.Attachments;
			break;
		case "User":
			result = SPFieldType.User;
			break;
		case "Recurrence":
			result = SPFieldType.Recurrence;
			break;
		case "CrossProjectLink":
			result = SPFieldType.CrossProjectLink;
			break;
		case "ModStat":
			result = SPFieldType.ModStat;
			break;
		case "Error":
			result = SPFieldType.Error;
			break;
		case "ContentTypeId":
			result = SPFieldType.ContentTypeId;
			break;
		case "PageSeparator":
			result = SPFieldType.PageSeparator;
			break;
		case "ThreadIndex":
			result = SPFieldType.ThreadIndex;
			break;
		case "WorkflowStatus":
			result = SPFieldType.WorkflowStatus;
			break;
		case "AllDayEvent":
			result = SPFieldType.AllDayEvent;
			break;
		case "WorkflowEventType":
			result = SPFieldType.WorkflowEventType;
			break;
		case "MaxItems":
			result = SPFieldType.MaxItems;
			break;
		}
		return result;
	}

	internal static bool WriteAuditEvent(SPAudit audit, PolicyResourceManager.Ids eventName, PolicyResourceManager.Ids eventSource, string xmlData)
	{
		if (audit == null)
		{
			throw new ArgumentNullException("audit");
		}
		return audit.WriteAuditEvent(GetResourceString(eventName), GetResourceString(eventSource), xmlData);
	}

	internal static bool WriteAuditEvent(SPAudit audit, PolicyResourceManager.Ids eventName, PolicyResourceManager.Ids eventSource, int userId, string xmlData)
	{
		if (audit == null)
		{
			throw new ArgumentNullException("audit");
		}
		return audit.WriteAuditEvent(GetResourceString(eventName), GetResourceString(eventSource), userId, xmlData);
	}

	internal static bool WriteAuditEventUnlimitedData(SPAudit audit, PolicyResourceManager.Ids eventName, PolicyResourceManager.Ids eventSource, string xmlData)
	{
		if (audit == null)
		{
			throw new ArgumentNullException("audit");
		}
		return audit.WriteAuditEventUnlimitedData(GetResourceString(eventName), GetResourceString(eventSource), xmlData);
	}

	internal static bool WriteItemCustomAuditEvent(SPList list, string itemUrl, PolicyResourceManager.Ids eventName, PolicyResourceManager.Ids eventSource, string xmlData)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		SPAuditItemType itemType = ((list.BaseType == SPBaseType.DocumentLibrary) ? SPAuditItemType.Document : SPAuditItemType.ListItem);
		return SPAudit.WriteAuditEvent(list.ParentWeb, itemUrl, itemType, SPAuditEventType.Custom, GetResourceString(eventName), GetResourceString(eventSource), xmlData);
	}

	internal static string LoadEmailStyles(string strPath, string strResourceFile, uint webLanguage)
	{
		StreamReader streamReader = null;
		try
		{
			streamReader = new StreamReader(strPath);
			StringBuilder stringBuilder = new StringBuilder();
			string value;
			while ((value = streamReader.ReadLine()) != null)
			{
				stringBuilder.Append(value);
			}
			string text = stringBuilder.ToString();
			if (!string.IsNullOrEmpty(strResourceFile))
			{
				return SPUtility.GetLocalizedString(text, strResourceFile, webLanguage);
			}
			return text;
		}
		catch
		{
		}
		finally
		{
			streamReader?.Close();
		}
		return string.Empty;
	}

	internal static string GetValidatedServerRelativeUrlForTrace(SPWeb web)
	{
		string result = "<web null>";
		if (web != null)
		{
			try
			{
				result = web.ServerRelativeUrl;
			}
			catch
			{
				result = "<no web url>";
			}
		}
		return result;
	}

	internal static string GetValidatedServerRelativeUrlForTrace(SPListItem item)
	{
		string result = "<item null>";
		if (item != null)
		{
			try
			{
				result = item.Url;
			}
			catch
			{
				result = "<no item url>";
			}
		}
		return result;
	}

	internal static string GetValidatedServerRelativeUrlForTrace(SPList list)
	{
		string result = "<list null>";
		if (list != null)
		{
			try
			{
				result = list.Title;
			}
			catch
			{
				result = "<no list url>";
			}
		}
		return result;
	}

	internal static void AddEmailTitle(StringBuilder sbBodyStart, string strEmailTitle)
	{
		sbBodyStart.Append("<TABLE class=headertop1 cellSpacing=0 width='100%'>");
		sbBodyStart.Append("<TR><TD class=leftcol>&nbsp;</TD></TR><TR><TD class=headercontent colSpan=4>");
		sbBodyStart.Append(strEmailTitle);
		sbBodyStart.Append("</TD></TR></TABLE>");
	}

	internal static StringBuilder EmailBodyStart(string strStyles, SPWeb web)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<HTML>");
		stringBuilder.Append(strStyles);
		stringBuilder.Append("<BODY>");
		if (IsWebRtl(web))
		{
			OpenDiv(stringBuilder, "dir=rtl");
		}
		return stringBuilder;
	}

	internal static void EmailBodyClose(StringBuilder sbEmailBody, SPWeb web)
	{
		if (IsWebRtl(web))
		{
			CloseDiv(sbEmailBody);
		}
		sbEmailBody.Append("</BODY>");
		sbEmailBody.Append("</HTML>");
	}

	internal static void EmailInsertTableText(StringBuilder sbEmailBody, string strText)
	{
		sbEmailBody.Append("<TR><TD class=toolbarplain>");
		sbEmailBody.Append(strText);
		sbEmailBody.Append("</TD></TR>");
	}

	internal static void EmailInsertTableBulletedText(StringBuilder sbEmailBody, string[] bulletStrings)
	{
		sbEmailBody.Append("<TR><TD class=toolbarplain>");
		sbEmailBody.Append("<UL>");
		foreach (string value in bulletStrings)
		{
			sbEmailBody.Append("<LI>");
			sbEmailBody.Append(value);
		}
		sbEmailBody.Append("</UL>");
		sbEmailBody.Append("</TD></TR>");
	}

	internal static void EmailBodyFrameStart(StringBuilder sbBodyFrame)
	{
		sbBodyFrame.Append("<TABLE class=content cellSpacing=0>");
	}

	internal static void EmailBodyFrameEnd(StringBuilder sbBodyFrame)
	{
		sbBodyFrame.Append("</Table>");
	}

	internal static void EmailBodyHeaderFrameStart(StringBuilder sbBodyHeaderFrame)
	{
		sbBodyHeaderFrame.Append("<TR><TD class=leftcol>&nbsp;</TD><TD colSpan=4>");
		sbBodyHeaderFrame.Append("<TABLE class=toolbar cellSpacing=0 cellPadding=0 width='100%' border=0>");
		sbBodyHeaderFrame.Append("<TR><TD><TABLE cellSpacing=0 cellPadding=0 border=0>");
	}

	internal static void EmailBodyHeaderFrameEnd(StringBuilder sbBodyHeaderFrame)
	{
		sbBodyHeaderFrame.Append("</TABLE></TD></TR></TABLE></TD>");
		sbBodyHeaderFrame.Append("<TD class=rightcol>&nbsp;</TD></TR>");
	}

	internal static void EmailBodyTableRowStart(StringBuilder sbBody)
	{
		sbBody.Append("<TR>");
	}

	internal static void EmailBodyTableRowEnd(StringBuilder sbBody)
	{
		sbBody.Append("</TR>");
	}

	internal static void EmailBodyTableAddCol(StringBuilder sbBody, string strAttrs, string strText)
	{
		EmailBodyTableAddCol(sbBody, strAttrs, strText, null);
	}

	internal static void EmailBodyTableAddCol(StringBuilder sbBody, string strAttrs, string strText, SPWeb web)
	{
		if (IsWebRtl(web))
		{
			OpenDiv(sbBody, "dir=ltr align=right");
			EmailBodyTableAddColCore(sbBody, strAttrs, strText);
			CloseDiv(sbBody);
		}
		else
		{
			EmailBodyTableAddColCore(sbBody, strAttrs, strText);
		}
	}

	internal static void EmailBodyTableAddColCore(StringBuilder sbBody, string strAttrs, string strText)
	{
		sbBody.Append("<TD ");
		sbBody.Append(strAttrs);
		sbBody.Append(" >");
		sbBody.Append(strText);
		sbBody.Append("</TD>");
	}

	internal static void EmailBodyHeaderAddField(StringBuilder sbBodyHeader, string strFieldName, string strFieldValue)
	{
		sbBodyHeader.Append("<TR><TD class=toolbarplain>");
		sbBodyHeader.Append(strFieldName);
		sbBodyHeader.Append("</TD><TD class=toolbarsep>:</TD>");
		sbBodyHeader.Append("<TD class=toolbarplain>");
		sbBodyHeader.Append(strFieldValue);
		sbBodyHeader.Append("</TD></TR>");
	}

	internal static void EmailBodyErrorMsg(StringBuilder sbBody, string strMessage)
	{
		sbBody.Append("<TR><TD class=leftcol>&nbsp;</TD><TD colSpan=4>");
		sbBody.Append("<TABLE class=toolbar cellSpacing=0 cellPadding=0 width='100%' border=0>");
		sbBody.Append("<TR><TD>");
		sbBody.Append(strMessage);
		sbBody.Append("</TD></TR></TABLE></TD>");
		sbBody.Append("<TD class=rightcol>&nbsp;</TD></TR>");
	}

	internal static void OpenDiv(StringBuilder sbEmailSection, string strAttrib)
	{
		sbEmailSection.Append("<DIV ");
		sbEmailSection.Append(strAttrib);
		sbEmailSection.Append(" >");
	}

	internal static void CloseDiv(StringBuilder sbEmailSection)
	{
		sbEmailSection.Append("</DIV>");
	}

	internal static bool IsWebRtl(SPWeb web)
	{
		return web?.RegionalSettings.IsUIRightToLeft ?? false;
	}

	internal static TimeSpan GetIntervalTimeSpan(SPWebApplication webApplication, string key, int maximumHours)
	{
		int num = maximumHours;
		object obj = webApplication.Properties[key];
		if (obj is int)
		{
			num = (int)obj;
			if (num < 0 || num > maximumHours)
			{
				num = maximumHours;
			}
		}
		return new TimeSpan(num, 0, 0);
	}

	internal static void ProcessAtInterval(string propertyKey, SPSite site, TimeSpan minimumInterval, IntervalProcessing codeToRun)
	{
		if (site.RootWeb.Properties.ContainsKey(propertyKey))
		{
			try
			{
				site.RootWeb.Properties[propertyKey] = null;
				site.RootWeb.Properties.Update();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(4297346u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Utility.ProcessAtInterval: Unable to clean up RootWeb.Properties[\"{0}\"] of site [{1}].  Exception: {2}", propertyKey, site.Url, ex);
			}
		}
		DateTime lastRun = DateTime.MinValue;
		object obj = site.RootWeb.AllProperties[propertyKey];
		if (obj is DateTime)
		{
			lastRun = (DateTime)obj;
		}
		if (ProcessAtIntervalCore(propertyKey, lastRun, minimumInterval, codeToRun))
		{
			try
			{
				site.RootWeb.AllProperties[propertyKey] = DateTime.UtcNow;
				site.RootWeb.Update();
				return;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(4206855u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Utility.ProcessAtInterval: Unable to update property of site [{0}].  Exception: {1}", site.Url, ex2);
				return;
			}
		}
		ULS.SendTraceTag(4206856u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Utility.ProcessAtInterval: skipping processing of site [{0}]", site.Url);
	}

	private static bool ProcessAtIntervalCore(string lastRunKey, DateTime lastRun, TimeSpan minimumInterval, IntervalProcessing codeToRun)
	{
		bool result = false;
		ULS.SendTraceTag(4206857u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Utility.ProcessAtInterval: lastRun :: {0} = [{1}]  interval :: [{2}]", lastRunKey, lastRun, minimumInterval);
		if (DateTime.UtcNow >= lastRun + minimumInterval)
		{
			result = codeToRun();
		}
		return result;
	}

	internal static bool IsValidFolderName(string folderName)
	{
		bool result = false;
		if (!string.IsNullOrEmpty(folderName))
		{
			result = SPUrlUtility.IsLegalFileName(folderName);
		}
		return result;
	}

	internal static string TrimInvalidCharsFromUrl(string urlFileName)
	{
		return ConvertToValidUrlFileName(urlFileName, '\0');
	}

	private static bool EndsWithAspNetSuffix(string str)
	{
		if (string.IsNullOrEmpty(str))
		{
			return false;
		}
		for (int i = 0; i < s_aspNetSuffixes.Length; i++)
		{
			if (str.EndsWith(s_aspNetSuffixes[i], StringComparison.OrdinalIgnoreCase))
			{
				return true;
			}
		}
		return false;
	}

	internal static string ConvertToValidUrlFileName(string leafName, char charToReplaceInvalidChar)
	{
		if (string.IsNullOrEmpty(leafName))
		{
			throw new ArgumentNullException("leafName");
		}
		StringBuilder stringBuilder = new StringBuilder();
		if (charToReplaceInvalidChar != 0 && !SPUrlUtility.IsLegalCharInUrl(charToReplaceInvalidChar))
		{
			ULS.SendTraceTag(959870575u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "DLC Utility - ConvertToValidUrlFileName: Ignoring replacement character {0} since it is illegal", charToReplaceInvalidChar);
			charToReplaceInvalidChar = '\0';
		}
		bool flag = charToReplaceInvalidChar != '\0';
		string text = leafName.Trim().Trim('.');
		char c = '\0';
		bool flag2 = false;
		char[] array = text.ToCharArray();
		foreach (char c2 in array)
		{
			if (!SPUrlUtility.IsLegalCharInUrl(c2) || (c2 == '.' && c == '.'))
			{
				flag2 = true;
				continue;
			}
			if (flag2 && flag)
			{
				stringBuilder.Append(charToReplaceInvalidChar);
				flag2 = false;
			}
			stringBuilder.Append(c2);
			c = c2;
		}
		return stringBuilder.ToString();
	}

	internal static void ParseSubmissionResult(string resultXml, out string finalUrl)
	{
		finalUrl = string.Empty;
		if (string.IsNullOrEmpty(resultXml))
		{
			return;
		}
		using XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(resultXml));
		xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
		xmlTextReader.MoveToContent();
		if (xmlTextReader.ReadToFollowing("Url") && !xmlTextReader.EOF)
		{
			finalUrl = xmlTextReader.ReadString();
		}
	}

	public static void StringNodeNameValue(StringBuilder sb, string strName, object oValue)
	{
		StringNodeNameValue(sb, strName, oValue, bHtmlEncode: true);
	}

	public static void StringNodeNameValue(StringBuilder sb, string strName, object oValue, bool bHtmlEncode)
	{
		if (strName == null)
		{
			throw new ArgumentNullException("strName");
		}
		if (sb == null)
		{
			throw new ArgumentNullException("sb");
		}
		if (oValue != null)
		{
			StringNodeOpen(sb, strName);
			if (bHtmlEncode)
			{
				sb.Append(HttpUtility.HtmlEncode(oValue.ToString()));
			}
			else
			{
				sb.Append(oValue.ToString());
			}
			StringNodeClose(sb, strName);
		}
	}

	public static void StringNodeOpen(StringBuilder sb, string strName)
	{
		if (strName == null)
		{
			throw new ArgumentNullException("strName");
		}
		if (sb == null)
		{
			throw new ArgumentNullException("sb");
		}
		sb.Append("<");
		sb.Append(strName);
		sb.Append(">");
	}

	public static void StringNodeClose(StringBuilder sb, string strName)
	{
		if (strName == null)
		{
			throw new ArgumentNullException("strName");
		}
		if (sb == null)
		{
			throw new ArgumentNullException("sb");
		}
		sb.Append("</");
		sb.Append(strName);
		sb.Append(">");
	}

	public static T EnumParse<T>(string value)
	{
		return (T)Enum.Parse(typeof(T), value);
	}

	public static bool TryParse<T>(string value, out T t)
	{
		t = default(T);
		if (!string.IsNullOrEmpty(value))
		{
			try
			{
				t = EnumParse<T>(value);
				return true;
			}
			catch (ArgumentException)
			{
				return false;
			}
		}
		return false;
	}

	public static string GetItemEditUrl(SPListItem item)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		SPList parentList = item.ParentList;
		StringBuilder stringBuilder = new StringBuilder(256);
		stringBuilder.Append("listform.aspx?PageType=");
		stringBuilder.Append(4.ToString(CultureInfo.InvariantCulture));
		stringBuilder.Append("&ListId=");
		stringBuilder.Append(parentList.ID.ToString());
		stringBuilder.Append("&Id=");
		stringBuilder.Append(item.ID.ToString(CultureInfo.InvariantCulture));
		return stringBuilder.ToString();
	}

	internal static bool HasCheckedInVersion(SPFile file)
	{
		if (file == null)
		{
			return false;
		}
		if (file.CheckOutType == SPFile.SPCheckOutType.None || !IsFileCheckedOutByUser(file, file.Web.CurrentUser.ID))
		{
			return true;
		}
		if (file.MajorVersion + file.MinorVersion > 1)
		{
			return true;
		}
		if (file.MajorVersion == 0)
		{
			return false;
		}
		return file.Versions.Count > 0;
	}

	internal static bool HasDeclareRecordButton(Page page, out SPRibbon rb)
	{
		rb = SPRibbon.GetCurrent(page);
		if (rb == null)
		{
			return false;
		}
		if ((rb.IsTabAvailable("Ribbon.Document") || rb.IsTabAvailable("Ribbon.ListItem")) && SPContext.Current.Web.UIVersion >= 4)
		{
			return true;
		}
		return false;
	}

	internal static bool IsTargetLibraryElevated(string listUrl, SPWeb web)
	{
		bool isTarget = false;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(web.Site.ID);
			using SPWeb web2 = sPSite.OpenWeb(web.ServerRelativeUrl);
			EcmDocumentRoutingWeb ecmDocumentRoutingWeb = new EcmDocumentRoutingWeb(web2);
			isTarget = ecmDocumentRoutingWeb.RoutingRuleCollection.IsTargetLibrary(listUrl);
		});
		return isTarget;
	}

	private static SPUser SafeGetUser(SPFile file, string fieldName)
	{
		SPUser result = null;
		try
		{
			if (fieldName == SPBuiltInFieldNames.CheckoutUser)
			{
				result = file.CheckedOutByUser;
			}
			else if (fieldName == SPBuiltInFieldNames.CreatedBy)
			{
				result = file.Author;
			}
			else if (fieldName == SPBuiltInFieldNames.ModifiedBy)
			{
				result = file.ModifiedBy;
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(1718970166u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Error getting user for file {0}: {1}", file.Url, ex.Message);
			result = null;
		}
		return result;
	}

	internal static SPUser GetFileCheckedOutByUser(SPFile file)
	{
		if (file == null || file.CheckOutType == SPFile.SPCheckOutType.None)
		{
			return null;
		}
		return SafeGetUser(file, SPBuiltInFieldNames.CheckoutUser);
	}

	internal static SPUser GetFileAuthor(SPFile file)
	{
		if (file == null)
		{
			return null;
		}
		return SafeGetUser(file, SPBuiltInFieldNames.CreatedBy);
	}

	internal static SPUser GetFileModifiedBy(SPFile file)
	{
		if (file == null)
		{
			return null;
		}
		return SafeGetUser(file, SPBuiltInFieldNames.ModifiedBy);
	}

	internal static bool IsFileCheckedOutByUser(SPFile file, int userId)
	{
		SPUser fileCheckedOutByUser = GetFileCheckedOutByUser(file);
		if (fileCheckedOutByUser == null)
		{
			return false;
		}
		return fileCheckedOutByUser.ID == userId;
	}

	internal static bool IsFileCheckedOutByUser(SPFile file, string userSid)
	{
		SPUser fileCheckedOutByUser = GetFileCheckedOutByUser(file);
		if (fileCheckedOutByUser == null)
		{
			return false;
		}
		return string.Equals(fileCheckedOutByUser.Sid, userSid, StringComparison.OrdinalIgnoreCase);
	}

	internal static bool IsInContentDeploymentContext()
	{
		if (SPImportContext.Current.IsRunning)
		{
			return SPImportContext.Current.RetainObjectIdentity;
		}
		return false;
	}

	internal static void SortIList<T>(ref IList<T> ilist, Comparison<T> comparer)
	{
		List<T> list = ilist as List<T>;
		if (list == null)
		{
			list = (List<T>)(ilist = new List<T>(ilist));
		}
		list.Sort(comparer);
	}

	internal static TProperty GetCachedWebApplicationProperty<TProperty>(SPWebApplication webapp, string propertyName, Func<SPWebApplication, string, TProperty> fetchWebApplicationProperty)
	{
		if (webapp == null)
		{
			throw new ArgumentNullException("webapp");
		}
		if (string.IsNullOrEmpty(propertyName))
		{
			throw new ArgumentNullException("propertyName");
		}
		string key = webapp.Id.ToString("B") + ";" + propertyName;
		if (s_objCache.TryGetValue(key, out var value))
		{
			return (TProperty)value;
		}
		TProperty val = fetchWebApplicationProperty(webapp, propertyName);
		s_objCache[key] = val;
		return val;
	}

	internal static bool GetWebApplicationFlag(SPWebApplication webapp, string propertyName)
	{
		if (webapp == null)
		{
			throw new ArgumentNullException("webapp");
		}
		if (string.IsNullOrEmpty(propertyName))
		{
			throw new ArgumentNullException("propertyName");
		}
		object obj = webapp.Properties[propertyName];
		if (obj != null)
		{
			string value = obj as string;
			if (!string.IsNullOrEmpty(value))
			{
				return bool.Parse(value);
			}
			return (bool)obj;
		}
		return false;
	}

	internal static bool GetCachedWebApplicationFlag(SPWebApplication webapp, string propertyName)
	{
		return GetCachedWebApplicationProperty(webapp, propertyName, GetWebApplicationFlag);
	}

	public static SPRegionalSettings GetUserRegionalSettings(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		SPUser currentUser = web.CurrentUser;
		if (currentUser.RegionalSettings != null)
		{
			return currentUser.RegionalSettings;
		}
		return web.RegionalSettings;
	}

	public static DateTime GetUserLocalTime(SPWeb web, DateTime date)
	{
		SPRegionalSettings userRegionalSettings = GetUserRegionalSettings(web);
		return userRegionalSettings.TimeZone.UTCToLocalTime(date);
	}

	public static DateTime GetUserCurrentLocalTime(SPWeb web)
	{
		return GetUserLocalTime(web, DateTime.UtcNow);
	}

	private static bool IsLegalCharInUrl(char ch)
	{
		if (ch < '\u00a0')
		{
			if (ch != '/')
			{
				return legalUrlChars[(uint)ch];
			}
			return false;
		}
		return true;
	}

	internal static string GetValidUrlName(string name)
	{
		StringBuilder stringBuilder = new StringBuilder();
		char[] trimChars = new char[1] { '.' };
		string text = name.Trim().Trim(trimChars);
		char c = '\0';
		char[] array = text.ToCharArray();
		foreach (char c2 in array)
		{
			if (IsLegalCharInUrl(c2) && (c2 != '.' || c != '.'))
			{
				stringBuilder.Append(c2);
			}
			c = c2;
		}
		return stringBuilder.ToString();
	}

	public static void SetExchangeSettings(DataProviderScriptWebPart exchangeDataProvider)
	{
		Dictionary<string, string> exchangeSettingsPropertyBag = GetExchangeSettingsPropertyBag();
		exchangeDataProvider.Properties["Discovery_FederationSettings_Keys"] = true;
		foreach (KeyValuePair<string, string> item in exchangeSettingsPropertyBag)
		{
			exchangeDataProvider.Properties["Discovery_FederationSettings_Prefix" + item.Key] = item.Value;
		}
	}

	public static void SetExchangeSettings(KeywordQuery exchangeQuery)
	{
		Dictionary<string, string> exchangeSettingsPropertyBag = GetExchangeSettingsPropertyBag();
		exchangeQuery.Properties["Discovery_FederationSettings_Keys"] = true;
		foreach (KeyValuePair<string, string> item in exchangeSettingsPropertyBag)
		{
			exchangeQuery.Properties["Discovery_FederationSettings_Prefix" + item.Key] = item.Value;
		}
	}

	private static Dictionary<string, string> GetExchangeSettingsPropertyBag()
	{
		ExchangeSettings exchangeSettings = ExchangeUtility.GetExchangeSettings(SPServiceContext.Current, SPContext.Current.Site.WebApplication, "EDiscovery");
		return exchangeSettings.GetPropertyBag();
	}

	internal static bool IsSpoFarm(SPFarm farm)
	{
		if (farm != null)
		{
			return farm.FeatureDefinitions[Microsoft.Office.DocumentManagement.Internal.DlcFeatureIds.SPOMarker] != null;
		}
		return false;
	}

	internal static bool IsViewAuditingDisabled(SPWebApplication currentWebApp)
	{
		return GetCachedWebApplicationProperty(currentWebApp, "dlc_viewauditingdisabled", (SPWebApplication webapp, string propertyName) => webapp != null && (GetWebApplicationFlag(webapp, propertyName) || IsSpoFarm(webapp.Farm)));
	}

	internal static bool GetSPGlobalIsSPO()
	{
		return SPGlobal.IsSPO;
	}

	public static bool IsSPOOrDlpEnableHybrid()
	{
		bool isSPO = SPGlobal.IsSPO;
		bool? flag = SPFarm.LocalOrThrow.Properties["IsHybridUnifiedPolicyEnabled"] as bool?;
		if (!isSPO)
		{
			if (flag.HasValue)
			{
				return flag.Value;
			}
			return false;
		}
		return true;
	}

	public static bool IsMossEnterpriseEnabled()
	{
		return SetupLicensing.IsProductInstalled(SetupLicensingConstants.Acid.OfficeServerPremiumTrial, SetupLicensingConstants.Acid.OfficeServerPremium);
	}
}
