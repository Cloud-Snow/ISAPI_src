using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.Serialization;
using System.Security;
using System.Security.Permissions;
using System.Security.Principal;
using System.ServiceModel;
using System.Text;
using System.Web;
using System.Xml;
using Microsoft.IdentityModel.Claims;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.ApplicationRuntime;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.Win32;

namespace Microsoft.SharePoint.Utilities;

[SubsetCallableType]
internal class SPUtilityInternal
{
	internal const int MajorBuildVersion = 16;

	internal const string WSSv2RTM = "6.0.2.5530";

	internal const string VNAME_Version = "Version";

	internal const string HTTP_VTI_SCRIPT_NAME = "HTTP_VTI_SCRIPT_NAME";

	internal const string VTI_SCRIPT_NAME = "VTI_SCRIPT_NAME";

	internal const string VTI_REQUEST_METHOD = "VTI_REQUEST_METHOD";

	internal const string VTI_TRANSLATE = "VTI_TRANSLATE";

	internal const string VTI_IS_INCLUDED_PATH = "VTI_IS_INCLUDED_PATH";

	internal const string VTI_USE_OWSSVR = "VTI_USE_OWSSVR";

	internal const string VTI_ANONSVC_PATH = "VTI_ANONSVC_PATH";

	internal const string VTI_IS_CRAWLER = "VTI_IS_CRAWLER";

	internal const string VTI_IS_ACCESSIBILITY_MODE = "VTI_IS_ACCESSIBILITY_MODE";

	internal const string USE_ISAPI_MODULE = "USE_ISAPI_MODULE";

	internal const string HttpHandlerSPSiteKey = "HttpHandlerSPSite";

	internal const string HttpHandlerSPRequestContextKey = "HttpHandlerSPRequestContext";

	internal const string HttpHandlerSPWebKey = "HttpHandlerSPWeb";

	internal const string HttpHandlerSPListKey = "HttpHandlerSPList";

	internal const string HttpHandlerSPListItemKey = "HttpHandlerSPListItem";

	internal const string HttpHandlerSPFieldControlKey = "HttpHandlerSPFieldControl";

	internal const string HttpHandlerException = "HttpHandlerException";

	internal const string ContextSPRequestAnySPWebKey = "ContextSPRequestAnyWeb";

	internal const string StreamFieldName = "_vti_copyfieldstreamname";

	internal const string ResponseEndedKey = "ResponseEnded";

	private const string strLayoutsKey = "Layouts";

	internal const string FormDigestName = "__REQUESTDIGEST";

	internal const string FormDigestHeader = "X-RequestDigest";

	internal const string CanaryValidationFailure = "CanaryValidationFailure";

	internal const string CanaryValidationDescription = "FORBIDDEN";

	internal const int CanaryResponseCode = 403;

	internal const string MKEY_VirusStatus = "vti_virusstatus";

	internal const string MKEY_VirusInfo = "vti_virusinfo";

	internal const string MKEY_VirusInfoEx = "vti_virusinfoex";

	internal const string MKEY_VirusVendorId = "vti_virusvendorid";

	internal const string MKEY_Title = "vti_title";

	internal const string MKEY_FileSize = "vti_filesize";

	internal const string MKEY_TotalSize = "vti_totalsize";

	internal const string MKEY_Author = "vti_author";

	internal const string MKEY_TimeCreated = "vti_timecreated";

	internal const string MKEY_TimeLastWritten = "vti_timelastwritten";

	internal const string MKEY_ModifiedBy = "vti_modifiedby";

	internal const string MKEY_TimeLastModified = "vti_timelastmodified";

	internal const string MKEY_CheckinComment = "vti_sourcecontrolcheckincomment";

	internal const string MKEY_CheckedOutBy = "vti_sourcecontrolcheckedoutby";

	internal const string MKEY_FileNotFoundPage = "vti_filenotfoundpage";

	internal const string MKEY_TimeCheckedOut = "vti_sourcecontroltimecheckedout";

	internal const string MKEY_LockExpiresValue = "vti_sourcecontrollockexpiresvalue";

	internal const string MKEY_LockType = "vti_sourcecontrollocktype";

	internal const string MKEY_LockId = "vti_sourcecontrollockid";

	internal const string MKEY_ETag = "vti_etag";

	internal const string MKEY_Generator = "vti_generator";

	internal const string MKEY_Language = "vti_language";

	internal const string MKEY_CharSetName = "vti_charset";

	internal const string MKEY_ProgID = "vti_progid";

	internal const string MKEY_SourceControlVersion = "vti_sourcecontrolversion";

	internal const string MKEY_DocStoreVersion = "vti_docstoreversion";

	internal const string MKEY_MetaInfoVersion = "vti_metainfoversion";

	internal const string MKEY_ContentTag = "vti_contenttag";

	internal const string MKEY_ContentVersionIsDirty = "vti_contentversionisdirty";

	internal const string MKEY_NextBSN = "vti_nextbsn";

	internal const string MKEY_NextBSNAllocated = "vti_nextbsnallocated";

	internal const string MKEY_MetadataNextBSN = "vti_metadatanextbsn";

	internal const string MKEY_StreamSchema = "vti_streamschema";

	internal const string MKEY_StreamHash = "vti_streamhash";

	internal const string MKEY_InternalVersion = "vti_internalversion";

	internal const string MKEY_ContentVersion = "vti_contentversion";

	internal const string MKEY_WelcomePage = "vti_welcomepage";

	internal const string MKEY_ContentTypeOrder = "vti_contenttypeorder";

	internal const string MKEY_ListVersioned = "vti_listenableversioning";

	internal const string MKEY_ListRequireCheckout = "vti_listrequirecheckout";

	internal const string MKEY_ListMinorVersioned = "vti_listenableminorversions";

	internal const string MKEY_ListModerated = "vti_listenablemoderation";

	internal const string MKEY_CopyDestinations = "vti_copydestinations";

	internal const string MKEY_HasCopyDests = "vti_HasCopyDests";

	internal const string MKEY_CopyMaskedOutFieldNames = "vti_copymaskedoutfieldnames";

	internal const string MKEY_SuggestedCopyLocations = "vti_suggestedcopylocations";

	internal const string MKEY_LinkInfo = "vti_linkinfo";

	internal const string MKEY_BackLinkInfo = "vti_backlinkinfo";

	internal const string MKEY_CreatedFromEmail = "vti_createdfromemail";

	internal const string MKEY_EmailUseSecurity = "vti_emailusesecurity";

	internal const string MKEY_EmailSaveAttachments = "vti_emailsaveattachments";

	internal const string MKEY_EmailSaveMeetings = "vti_emailsavemeetings";

	internal const string MKEY_EmailAttachmentFolders = "vti_emailattachmentfolders";

	internal const string MKEY_EmailOverwrite = "vti_emailoverwrite";

	internal const string MKEY_EmailSaveOriginal = "vti_emailsaveoriginal";

	internal const string MKEY_EmailAutoApprove = "vti_emailautoapprove";

	internal const string MKEY_UniqueId = "vti_replid";

	internal const string MKEY_ParentId = "vti_parentid";

	internal const string MKEY_CurrentVersion = "vti_currentversion";

	internal const string MKEY_Level = "vti_level";

	internal const string MKEY_FolderItemCount = "vti_folderitemcount";

	internal const string MKEY_SetupPath = "vti_setuppath";

	internal const string MKEY_HasDefaultContent = "vti_hasdefaultcontent";

	internal const string MKEY_AssociateGroups = "vti_associategroups";

	internal const string MKEY_CreatedAssociateGroups = "vti_createdassociategroups";

	internal const string MKEY_AssociateVisitorGroup = "vti_associatevisitorgroup";

	internal const string MKEY_AssociateMemberGroup = "vti_associatemembergroup";

	internal const string MKEY_AssociateOwnerGroup = "vti_associateownergroup";

	internal const char AssociateGroupSeparator = ';';

	internal const string MKEY_WorkflowUserGroup = "vti_workflowusergroup";

	internal const string UserInfoListName = "UserInfo";

	internal const string SolutionsListName = "Solutions";

	internal const string MKEY_CheckoutToLocal = "vti_sourcecontrolcheckouttolocal";

	internal const string MKEY_DTParentVersion = "vti_dtparentversion";

	internal const string MKEY_DTTransformerId = "vti_dttransformerid";

	internal const string MKEY_DTParentLeafName = "vti_dtparentleafname";

	internal const string MKEY_FileDialogPostProcessorId = "vti_filedialogpostprocessorid";

	internal const string MKEY_CustomUploadPage = "vti_customuploadpage";

	internal const string MKEY_ContentChangeUnit = "vti_contentchangeunit";

	internal const string MKEY_SyncUpdateHiddenVersion = "vti_syncupdatehiddenversion";

	internal const string MKEY_ClientId = "vti_clientid";

	internal const string MKEY_BitsStubFile = "vti_bitsstubfile";

	internal const string MKEY_LastBitsSessionId = "vti_lastbitssessionid";

	internal const string MKEY_LastBITSCommit = "vti_lastbitscommit";

	internal const string MKEY_PrivateListExempt = "vti_privatelistexempt";

	internal const string MKEY_ForceCreateDocumentVersion = "vti_forcecreatedocumentversion";

	internal const string MKEY_DoNotTrimVersions = "vti_donottrimversions";

	internal const string MKEY_BackgroundSave = "vti_backgroundsave";

	internal const string MKEY_IndexedPropertyKeys = "vti_indexedpropertykeys";

	internal const string MKEY_SearchVersion = "vti_searchversion";

	internal const string MKEY_SiteMasterId = "vti_sitemasterid";

	internal const string MKEY_UserIrmEnabledOnFile = "vti_irm_IrmEnabled";

	internal const string MKEY_StorageMetricsTotalSize = "vti_storagemetricstotalsize";

	internal const string MKEY_StorageMetricsLastModified = "vti_storagemetricslastmodified";

	internal const string MKEY_StorageMetricsTotalFileStreamSize = "vti_storagemetricstotalfilestreamsize";

	internal const string MKEY_StorageMetricsTotalFileCount = "vti_storagemetricstotalfilecount";

	internal const string RequestAccessDeniedHeader = "Access-Denied";

	internal const string RequestThrottledRetryAfterHeader = "Retry-After";

	internal const int RequestThrottledRetryAfterIntervalDefault = 120;

	internal const string RequestAccessDeniedResponse = "REQUEST_ACCESS_DENIED_RESPONSE";

	internal const string HttpResponseContentTypeTextPlain = "text/plain";

	internal const string HttpResponseContentTypeTextHtml = "text/html";

	internal const string HttpStrictTransportSecurityHeader = "Strict-Transport-Security";

	internal static readonly Version WSSv2RTMVersion = new Version("6.0.2.5530");

	internal static readonly string VKEY_FPSE = "SOFTWARE\\Microsoft\\Shared Tools\\Web Server Extensions";

	internal static readonly string VKEY_FPSE12 = VKEY_FPSE + "\\12.0";

	internal static readonly string VKEY_FPSE6 = VKEY_FPSE + "\\6.0";

	internal static readonly string VKEY_FPSEHeapSettings = VKEY_FPSE + "\\HeapSettings";

	internal static readonly string VKEY_FPSEVer = SPAdministrationServiceUtilities.VKEY_FPSEVer;

	internal static readonly string VKEY_Secure = "\\Secure";

	internal static readonly string VKEY_FPSESecureGlobal = VKEY_FPSE + VKEY_Secure;

	internal static readonly string VKEY_FPSEVerSecureGlobal = VKEY_FPSEVer + VKEY_Secure;

	internal static readonly string VKEY_FPSEV3ConfigDb = VKEY_FPSE12 + VKEY_Secure + "\\ConfigDB";

	internal static readonly string VKEY_FPSEV2ConfigDb = VKEY_FPSE6 + VKEY_Secure + "\\ConfigDB";

	internal static readonly string VKEY_FPSEConfigDb = VKEY_FPSEVerSecureGlobal + "\\ConfigDB";

	internal static readonly string VKEY_FPSEConfigDbNonSecure = VKEY_FPSEVer + "\\Config";

	internal static readonly string VKEY_FPSECredentials = VKEY_FPSEVerSecureGlobal + "\\Credentials";

	internal static readonly string VKEY_FPSEFarmCredentials = VKEY_FPSEVerSecureGlobal + "\\FarmCredentials";

	internal static readonly string VKEY_FPSEFarmAdmin = VKEY_FPSEVerSecureGlobal + "\\FarmAdmin";

	internal static readonly string VKEY_FPSEV3FarmAdmin = VKEY_FPSE12 + VKEY_Secure + "\\FarmAdmin";

	private static bool[] s_LegalUrlChars = new bool[160]
	{
		false, false, false, false, false, false, false, false, false, false,
		false, false, false, false, false, false, false, false, false, false,
		false, false, false, false, false, false, false, false, false, false,
		false, false, true, true, false, false, true, false, true, true,
		true, true, false, true, true, true, true, true, true, true,
		true, true, true, true, true, true, true, true, false, true,
		false, true, false, false, true, true, true, true, true, true,
		true, true, true, true, true, true, true, true, true, true,
		true, true, true, true, true, true, true, true, true, true,
		true, true, false, true, true, true, true, true, true, true,
		true, true, true, true, true, true, true, true, true, true,
		true, true, true, true, true, true, true, true, true, true,
		true, true, true, true, false, true, true, false, false, false,
		false, false, false, false, false, false, false, false, false, false,
		false, false, false, false, false, false, false, false, false, false,
		false, false, false, false, false, false, false, false, false, false
	};

	internal static bool IsClaimsServiceRequest
	{
		get
		{
			bool flag = false;
			try
			{
				return ServiceSecurityContext.Current != null && ServiceSecurityContext.Current.PrimaryIdentity is IClaimsIdentity && OperationContext.Current != null && OperationContext.Current.RequestContext.RequestMessage.Headers.FindHeader("ServiceContext", "http://schemas.microsoft.com/sharepoint/servicecontext") >= 0;
			}
			catch (Exception)
			{
				return false;
			}
		}
	}

	internal static IIdentity CurrentUserIdentity
	{
		[SecurityPermission(SecurityAction.Assert, Flags = SecurityPermissionFlag.ControlPrincipal)]
		get
		{
			if (SPSecurity.ApplicationPrincipal != null)
			{
				throw new InvalidOperationException();
			}
			if (IsClaimsServiceRequest && !SPSecurity.ImpersonatingSelf)
			{
				return ServiceSecurityContext.Current.PrimaryIdentity;
			}
			if (HttpContext.Current != null && !SPSecurity.ImpersonatingSelf)
			{
				if (HttpContext.Current.User != null)
				{
					return HttpContext.Current.User.Identity;
				}
				return new GenericIdentity(string.Empty);
			}
			return WindowsIdentity.GetCurrent();
		}
	}

	internal static bool IsUserAuthenticated
	{
		get
		{
			if (SPSecurity.ApplicationPrincipal != null)
			{
				return SPSecurity.ApplicationPrincipal.DelegatedUserToken.BinaryToken != null;
			}
			return CurrentUserIdentity.IsAuthenticated;
		}
	}

	[SubsetCallableIncludeInternalMember]
	internal static bool IsLegalCharInUrl(char ch, bool fAllowSlash)
	{
		bool result = ch >= '\u00a0' || s_LegalUrlChars[(uint)ch];
		if (!fAllowSlash && ch == '/')
		{
			result = false;
		}
		return result;
	}

	[SubsetCallableIncludeInternalMember]
	internal static int IndexOfIllegalCharInUrlLeafName(string strLeafName)
	{
		if (strLeafName == null)
		{
			throw new ArgumentNullException();
		}
		if (strLeafName.Length > 0)
		{
			if (strLeafName[0] == '.' && SPFarm.CheckFlag(ServerDebugFlags.DisallowLeadingDotInFileNames))
			{
				return 0;
			}
			if (strLeafName[strLeafName.Length - 1] == '.')
			{
				return strLeafName.Length - 1;
			}
			for (int i = 0; i < strLeafName.Length; i++)
			{
				if (!IsLegalCharInUrl(strLeafName[i], fAllowSlash: false))
				{
					return i;
				}
			}
		}
		return -1;
	}

	[SubsetCallableIncludeInternalMember]
	internal static int IndexOfIllegalCharInUrlPath(string strPath)
	{
		if (strPath == null)
		{
			throw new ArgumentNullException();
		}
		if (strPath.Length > 0)
		{
			char c = '\0';
			for (int i = 0; i < strPath.Length; i++)
			{
				if ((strPath[i] < '\u00a0' && !IsLegalCharInUrl(strPath[i], fAllowSlash: true)) || (strPath[i] == '/' && c == '/'))
				{
					return i;
				}
				c = strPath[i];
			}
		}
		return -1;
	}

	internal static void ValidateString(string stringToValidate, char[] illegalCharacters)
	{
		int num = stringToValidate.IndexOfAny(illegalCharacters);
		if (num != -1)
		{
			throw new ArgumentException(SPResource.GetString("ContainsIllegalChar", stringToValidate, stringToValidate[num]));
		}
	}

	internal static IEnumerable<char> GetIllegalCharacters()
	{
		for (int i = 0; i < s_LegalUrlChars.Length; i++)
		{
			if (!s_LegalUrlChars[i])
			{
				yield return (char)i;
			}
		}
	}

	internal static bool IsLogLocationValid(string path, int maxLength)
	{
		string text = ((!string.IsNullOrEmpty(path)) ? Environment.ExpandEnvironmentVariables(path) : null);
		if (string.IsNullOrEmpty(text) || text[0] == '\\' || text.Length > maxLength || !Path.IsPathRooted(text))
		{
			return false;
		}
		string pathRoot = Path.GetPathRoot(text);
		if (string.IsNullOrEmpty(pathRoot) || !Directory.Exists(pathRoot))
		{
			return false;
		}
		return true;
	}

	internal static void ValidateServerRelativeUrl(string strUrl)
	{
		if (strUrl == null)
		{
			throw new ArgumentNullException();
		}
		if (strUrl.Length < 1 || strUrl[0] != '/')
		{
			throw new SPException(SPResource.GetString("InvalidUrl", strUrl));
		}
		int index;
		if ((index = IndexOfIllegalCharInUrlPath(strUrl)) >= 0)
		{
			throw new SPException(SPResource.GetString("ContainsIllegalChar", strUrl, strUrl[index]));
		}
	}

	internal static string ReduceToSafeChars(string urlProposed, bool fAllowSlash)
	{
		if (string.IsNullOrEmpty(urlProposed))
		{
			return string.Empty;
		}
		StringBuilder stringBuilder = new StringBuilder(urlProposed);
		int length = 0;
		for (int i = 0; i < urlProposed.Length; i++)
		{
			if ((urlProposed[i] >= '\u00a0' || IsLegalCharInUrl(urlProposed[i], fAllowSlash)) && urlProposed[i] != '+')
			{
				stringBuilder[length++] = urlProposed[i];
			}
		}
		stringBuilder.Length = length;
		if (stringBuilder.Length > 0 && stringBuilder[0] == '.')
		{
			stringBuilder.Remove(0, 1);
		}
		if (stringBuilder.Length > 0 && stringBuilder[stringBuilder.Length - 1] == '.')
		{
			stringBuilder.Remove(stringBuilder.Length - 1, 1);
		}
		return stringBuilder.ToString();
	}

	internal static void EnsureNTAuthentication(HttpContext context)
	{
		if (!(context.User.Identity is WindowsIdentity))
		{
			Send403(context);
		}
		WindowsIdentity windowsIdentity = (WindowsIdentity)context.User.Identity;
		if (windowsIdentity.IsAnonymous || !windowsIdentity.IsAuthenticated)
		{
			Send401(context);
		}
	}

	internal static void SendThrottledResponse(HttpContext context, int retryAfterInterval, Dictionary<string, string> extraheaders = null)
	{
		Dictionary<string, string> dictionary = extraheaders ?? new Dictionary<string, string>();
		dictionary.Add("Retry-After", retryAfterInterval.ToString(CultureInfo.InvariantCulture));
		SendResponse(context, 503, "503 SERVICE UNAVAILABLE", "text/plain", dictionary);
	}

	internal static void SendResourceThrottledResponse(HttpContext context, int retryAfterInterval = 120)
	{
		bool flag = true;
		try
		{
			if (SPUtility.ShouldRedirectToResourceThrottledPage(context))
			{
				SPUtility.RedirectToResourceThrottledPage(context);
				flag = false;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6825484u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Unexpected, "Error redirecting to Resource Throttled page: {0}", ex);
		}
		if (flag)
		{
			Send429(context, retryAfterInterval);
		}
	}

	internal static void SendResponse(HttpContext context, int code, string strBody, string strContentType, Dictionary<string, string> headers = null)
	{
		HttpResponse response = context.Response;
		object obj = context.Items["ResponseEnded"];
		if (obj != null && (bool)obj)
		{
			return;
		}
		context.Items["ResponseEnded"] = true;
		ULS.SendTraceTag(1647734834u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Sending HTTP response {0} - {1}:{2}.", code, strContentType, strBody);
		if (!string.IsNullOrEmpty(strContentType))
		{
			response.ContentType = strContentType;
		}
		context.ClearError();
		response.StatusCode = code;
		response.Clear();
		if (headers != null)
		{
			foreach (KeyValuePair<string, string> header in headers)
			{
				response.Headers[header.Key] = header.Value;
			}
		}
		if (strBody != null)
		{
			response.Write(strBody);
		}
		response.End();
	}

	internal static void Send401(HttpContext context)
	{
		SendResponse(context, 401, "401 UNAUTHORIZED", "text/plain");
	}

	internal static void Send403(HttpContext context)
	{
		SendResponse(context, 403, "403 FORBIDDEN", "text/plain");
	}

	internal static void Send404(HttpContext context)
	{
		SPStringCallback sPStringCallback = new SPStringCallback();
		SPStringCallback sPStringCallback2 = new SPStringCallback();
		string bstrRequestUrl = SPAlternateUrl.ContextUri.ToString();
		string strBody = "404 FILE NOT FOUND";
		string strContentType = null;
		try
		{
			using SPRequest sPRequest = SPFarm.RequestNoAuth;
			sPRequest.RenderErrorPage(404, bstrRequestUrl, sPStringCallback, sPStringCallback2);
			strBody = sPStringCallback.StringResult;
			strContentType = sPStringCallback2.StringResult;
		}
		catch (Exception)
		{
			strBody = "404 FILE NOT FOUND";
			strContentType = "text/plain";
		}
		SendResponse(context, 404, strBody, strContentType);
	}

	internal static void Send429(HttpContext context, int retryAfterInterval = 120)
	{
		Dictionary<string, string> dictionary = new Dictionary<string, string>();
		dictionary.Add("Retry-After", retryAfterInterval.ToString(CultureInfo.InvariantCulture));
		SendResponse(context, 429, "429 TOO MANY REQUESTS", "text/plain", dictionary);
	}

	internal static void Send500(HttpContext context)
	{
		SendResponse(context, 500, "500 INTERNAL SERVER ERROR", "text/plain");
	}

	internal static void Send500Empty(HttpContext context)
	{
		SendResponse(context, 500, null, null);
	}

	internal static bool ValidString(string strIn)
	{
		return ValidString(strIn, 2048u);
	}

	internal static bool ValidString(string strIn, uint nMaxLength)
	{
		if (strIn != null && strIn.Length > 0)
		{
			return strIn.Length <= nMaxLength;
		}
		return false;
	}

	internal static string GetServerRelUrlFromFullUrl(string strUrl)
	{
		int num = strUrl.IndexOf("//");
		if (num < 0 || num == strUrl.Length - 2)
		{
			throw new ArgumentException();
		}
		int num2 = strUrl.IndexOf('/', num + 2);
		string text;
		if (num2 < 0)
		{
			text = "/";
		}
		else
		{
			text = strUrl.Substring(num2);
			if (text.Length > 1 && text[text.Length - 1] == '/')
			{
				text = text.Substring(0, text.Length - 1);
			}
		}
		return text;
	}

	internal static string GetNormalizedDataSource(string server, string instance)
	{
		if (server != null && instance != null && instance.Length != 0)
		{
			int num = server.IndexOf('\\');
			if (0 <= num)
			{
				server = server.Substring(0, num);
			}
			num = instance.IndexOf('\\');
			if (0 > num)
			{
				server = server + '\\' + instance;
			}
			else if (num <= instance.Length)
			{
				server += instance.Substring(num);
			}
		}
		return server;
	}

	internal static bool StsCompareStrings(string str1, string str2)
	{
		CompareInfo compareInfo = CultureInfo.InvariantCulture.CompareInfo;
		return 0 == compareInfo.Compare(str1, str2, CompareOptions.IgnoreCase);
	}

	internal static int StsBinaryCompareIndexOf(string str1, string str2)
	{
		CompareInfo compareInfo = CultureInfo.InvariantCulture.CompareInfo;
		return compareInfo.IndexOf(str1, str2, CompareOptions.Ordinal);
	}

	internal static bool StsContains(string str1, string str2)
	{
		CompareInfo compareInfo = CultureInfo.InvariantCulture.CompareInfo;
		return compareInfo.IndexOf(str1, str2, CompareOptions.IgnoreCase) != -1;
	}

	internal static bool StsStartsWith(string strMain, string strBegining)
	{
		CompareInfo compareInfo = CultureInfo.InvariantCulture.CompareInfo;
		return compareInfo.IsPrefix(strMain, strBegining, CompareOptions.IgnoreCase);
	}

	internal static string ArrayToDelimitedString(string[] array, string delimiter)
	{
		if (array.Length == 0)
		{
			return string.Empty;
		}
		StringBuilder stringBuilder = new StringBuilder(500);
		stringBuilder.Append(array[0]);
		for (int i = 1; i < array.Length; i++)
		{
			stringBuilder.Append(delimiter);
			stringBuilder.Append(array[i]);
		}
		return stringBuilder.ToString();
	}

	internal static bool StsEndsWith(string strMain, string strEnd)
	{
		CompareInfo compareInfo = CultureInfo.InvariantCulture.CompareInfo;
		return compareInfo.IsSuffix(strMain, strEnd, CompareOptions.IgnoreCase);
	}

	internal static string StsUrlValidation(string strUrl)
	{
		if (strUrl == null)
		{
			throw new ArgumentNullException();
		}
		if (strUrl[0] != '/' && !StsStartsWith(strUrl, "http:") && !StsStartsWith(strUrl, "https:"))
		{
			throw new ArgumentException();
		}
		return strUrl;
	}

	internal static string AppendQueryStringParameterToUrl(string strUrl, string key, int value)
	{
		return AppendQueryStringParameterToUrl(strUrl, key, value.ToString(CultureInfo.InvariantCulture));
	}

	internal static string AppendQueryStringParameterToUrl(string strUrl, string key, Guid value)
	{
		return AppendQueryStringParameterToUrl(strUrl, key, value.ToString("B").ToUpper(CultureInfo.InvariantCulture));
	}

	internal static string AppendQueryStringParameterToUrl(string strUrl, string key, string value)
	{
		strUrl = ((strUrl.IndexOf('?') != -1) ? (strUrl + "&") : (strUrl + "?"));
		strUrl = strUrl + SPHttpUtility.UrlKeyValueEncode(key) + "=" + SPHttpUtility.UrlKeyValueEncode(value);
		return strUrl;
	}

	internal static string AppendFragmentParameterToUrl(string strUrl, string key, string value, bool encodeKey = true)
	{
		if (string.IsNullOrEmpty(strUrl))
		{
			throw new ArgumentNullException("strUrl");
		}
		if (string.IsNullOrWhiteSpace(key))
		{
			throw new ArgumentNullException("key");
		}
		if (string.IsNullOrWhiteSpace(value))
		{
			throw new ArgumentNullException("value");
		}
		strUrl = ((strUrl.IndexOf('#') != -1) ? (strUrl + "&") : (strUrl + "#"));
		string text = key;
		if (encodeKey)
		{
			text = SPHttpUtility.UrlKeyValueEncode(key);
		}
		strUrl = strUrl + text + "=" + SPHttpUtility.UrlKeyValueEncode(value);
		return strUrl;
	}

	internal static bool GetLayoutsFlag(HttpContext context)
	{
		return context.Items["Layouts"] != null;
	}

	internal static void SetLayoutsFlag(HttpContext context, bool value)
	{
		if (value)
		{
			context.Items["Layouts"] = true;
		}
	}

	internal static string AppendQueryParametersToUrl(string strUrl, IEnumerable<string> parametersToInclude, NameValueCollection src)
	{
		StringBuilder stringBuilder = new StringBuilder();
		foreach (string item in parametersToInclude)
		{
			if (item.EndsWith("?"))
			{
				string text = item.Substring(0, item.Length - 1);
				int num = 1;
				string text2 = null;
				while (!string.IsNullOrEmpty(text2 = src[text + num.ToString(CultureInfo.InvariantCulture)]))
				{
					if (stringBuilder.Length > 0)
					{
						stringBuilder.Append("&");
					}
					stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(text + num.ToString(CultureInfo.InvariantCulture), text2));
					num++;
				}
				continue;
			}
			string text3 = src[item];
			if (!string.IsNullOrEmpty(text3))
			{
				if (stringBuilder.Length > 0)
				{
					stringBuilder.Append("&");
				}
				stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(item, text3));
			}
		}
		if (stringBuilder.Length > 0)
		{
			int num2 = strUrl.IndexOf('?');
			strUrl = ((num2 < 0) ? (strUrl + "?" + stringBuilder.ToString()) : ((num2 != strUrl.Length - 1) ? (strUrl + "&" + stringBuilder.ToString()) : (strUrl + stringBuilder.ToString())));
		}
		return strUrl;
	}

	internal static void CreateDefaultSharePointGroups(SPWeb web)
	{
		CreateDefaultSharePointGroups(web, null, null, null);
	}

	private static string GetUniqueGroupName(string baseGroupName, SPWeb web)
	{
		int num = -1;
		SPGroup sPGroup = null;
		string text;
		do
		{
			text = ((++num != 0) ? (baseGroupName + num.ToString(CultureInfo.CurrentCulture)) : baseGroupName);
			try
			{
				sPGroup = web.SiteGroups.GetByNameNoThrow(text);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6108751u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Unexpected, "Cannot get existing permission group {0} for url {1}, exception: {2}", text, web.Url, ex);
				throw;
			}
		}
		while (sPGroup != null);
		return text;
	}

	internal static bool ShouldUseEditRole(SPWeb web)
	{
		if (web.RoleDefinitions.GetByTypeNoThrow(SPRoleType.Editor) != null)
		{
			return web.UseEditRole;
		}
		return false;
	}

	internal static void CreateDefaultSharePointGroups(SPWeb web, string strUserLogin, string strUserLogin2)
	{
		CreateDefaultSharePointGroups(web, strUserLogin, strUserLogin2, null);
	}

	internal static void CreateDefaultSharePointGroups(SPWeb web, string strUserLogin, string strUserLogin2, string strGroupNameSeed)
	{
		ULS.SendTraceTag(6108752u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "Creating Default Sharepoint Permission Groups ");
		if (!web.HasUniqueRoleAssignments)
		{
			throw new ArgumentException();
		}
		if (string.IsNullOrEmpty(strGroupNameSeed))
		{
			strGroupNameSeed = web.Title;
		}
		string name = SPResource.GetString(web.LanguageCulture, "DefaultVisitorGroupName", strGroupNameSeed);
		string name2 = SPResource.GetString(web.LanguageCulture, "DefaultMemberGroupName", strGroupNameSeed);
		string name3 = SPResource.GetString(web.LanguageCulture, "DefaultOwnerGroupName", strGroupNameSeed);
		string text = SPResource.GetString(web.LanguageCulture, "DefaultVisitorGroupDescription", web.Title);
		string text2 = SPResource.GetString(web.LanguageCulture, "DefaultMemberGroupDescription", web.Title);
		string text3 = SPResource.GetString(web.LanguageCulture, "DefaultOwnerGroupDescription", web.Title);
		string text4 = SPResource.GetString(web.LanguageCulture, "DefaultVisitorGroupDescriptionRichText", SPHttpUtility.HtmlEncode(web.Title), SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.UrlPathEncode(web.ServerRelativeUrl, allowHashParameter: false)));
		string text5 = SPResource.GetString(web.LanguageCulture, "DefaultMemberGroupDescriptionRichText", SPHttpUtility.HtmlEncode(web.Title), SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.UrlPathEncode(web.ServerRelativeUrl, allowHashParameter: false)));
		string text6 = SPResource.GetString(web.LanguageCulture, "DefaultOwnerGroupDescriptionRichText", SPHttpUtility.HtmlEncode(web.Title), SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.UrlPathEncode(web.ServerRelativeUrl, allowHashParameter: false)));
		name = NormalizeSharePointGroupName(name, strGroupNameSeed);
		name2 = NormalizeSharePointGroupName(name2, strGroupNameSeed);
		name3 = NormalizeSharePointGroupName(name3, strGroupNameSeed);
		bool flag = false;
		bool flag2 = false;
		bool flag3 = false;
		StringBuilder stringBuilder = new StringBuilder((!(web.AllProperties["vti_createdassociategroups"] is string text7)) ? "" : text7);
		SPUser sPUser = null;
		sPUser = ((!string.IsNullOrEmpty(strUserLogin)) ? web.SiteUsers[strUserLogin] : web.CurrentUser);
		SPGroup sPGroup;
		if (web.AssociatedOwnerGroup == null)
		{
			ULS.SendTraceTag(6108753u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "Getting unique name for the owner group");
			string uniqueGroupName = GetUniqueGroupName(name3, web);
			ULS.SendTraceTag(6108754u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "Adding owner group {0}", uniqueGroupName);
			web.SiteGroups.Add(uniqueGroupName, sPUser, sPUser, text3);
			sPGroup = web.SiteGroups[uniqueGroupName];
			if (web.Site.CompatibilityLevel >= 15)
			{
				sPGroup.OnlyAllowMembersViewMembership = false;
			}
			sPGroup.Owner = sPGroup;
			sPGroup.RequestToJoinLeaveEmailSetting = sPUser.Email;
			sPGroup.Update();
			if (stringBuilder.Length > 0)
			{
				stringBuilder.Append(';');
			}
			stringBuilder.Append(sPGroup.ID.ToString(CultureInfo.InvariantCulture));
			flag3 = true;
		}
		else
		{
			sPGroup = web.AssociatedOwnerGroup;
			sPGroup.AddUser(sPUser);
		}
		SPGroup sPGroup2;
		if (web.AssociatedVisitorGroup == null)
		{
			ULS.SendTraceTag(6108755u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "Getting unique name for the visitor group");
			string uniqueGroupName2 = GetUniqueGroupName(name, web);
			ULS.SendTraceTag(6108756u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "Adding visitor group {0}", uniqueGroupName2);
			web.SiteGroups.Add(uniqueGroupName2, sPGroup, null, text);
			sPGroup2 = web.SiteGroups[uniqueGroupName2];
			sPGroup2.RequestToJoinLeaveEmailSetting = sPUser.Email;
			if (web.Site.CompatibilityLevel >= 15)
			{
				sPGroup2.OnlyAllowMembersViewMembership = false;
			}
			sPGroup2.Update();
			if (stringBuilder.Length > 0)
			{
				stringBuilder.Append(';');
			}
			stringBuilder.Append(sPGroup2.ID.ToString(CultureInfo.InvariantCulture));
			flag = true;
		}
		else
		{
			sPGroup2 = web.AssociatedVisitorGroup;
		}
		SPGroup sPGroup3;
		if (web.AssociatedMemberGroup == null)
		{
			ULS.SendTraceTag(6108757u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "Getting unique name for the visitor group");
			string uniqueGroupName3 = GetUniqueGroupName(name2, web);
			ULS.SendTraceTag(6108758u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "Adding member group {0}", uniqueGroupName3);
			web.SiteGroups.Add(uniqueGroupName3, sPGroup, null, text2);
			sPGroup3 = web.SiteGroups[uniqueGroupName3];
			sPGroup3.OnlyAllowMembersViewMembership = false;
			sPGroup3.AllowMembersEditMembership = true;
			sPGroup3.RequestToJoinLeaveEmailSetting = sPUser.Email;
			sPGroup3.Update();
			if (stringBuilder.Length > 0)
			{
				stringBuilder.Append(';');
			}
			stringBuilder.Append(sPGroup3.ID.ToString(CultureInfo.InvariantCulture));
			flag2 = true;
		}
		else
		{
			sPGroup3 = web.AssociatedMemberGroup;
		}
		if (!string.IsNullOrEmpty(strUserLogin2))
		{
			SPUser user = web.SiteUsers[strUserLogin2];
			sPGroup.AddUser(user);
		}
		SPRoleType roleType = (ShouldUseEditRole(web) ? SPRoleType.Editor : SPRoleType.Contributor);
		try
		{
			if (flag3)
			{
				GrantPermissionToSharePointGroup(web, sPGroup, SPRoleType.Administrator);
			}
			if (flag)
			{
				GrantPermissionToSharePointGroup(web, sPGroup2, SPRoleType.Reader);
			}
			if (flag2)
			{
				GrantPermissionToSharePointGroup(web, sPGroup3, roleType);
			}
			if (flag3)
			{
				web.RoleAssignments.RemoveById(sPUser.ID);
			}
		}
		catch (ArgumentException)
		{
		}
		SPFieldMultiLineText sPFieldMultiLineText = null;
		try
		{
			SPField sPField = web.SiteUserInfoList.Fields[SPBuiltInFieldId.Notes];
			sPFieldMultiLineText = sPField as SPFieldMultiLineText;
		}
		catch (ArgumentException)
		{
		}
		if (sPFieldMultiLineText != null)
		{
			int[] array = new int[3] { sPGroup.ID, sPGroup2.ID, sPGroup3.ID };
			bool[] array2 = new bool[3] { flag3, flag, flag2 };
			string[] array3 = ((!sPFieldMultiLineText.RichText) ? new string[3] { text3, text, text2 } : new string[3] { text6, text4, text5 });
			for (int i = 0; i < array.Length; i++)
			{
				if (array2[i])
				{
					SPListItem itemByIdSelectedFields = web.SiteUserInfoList.GetItemByIdSelectedFields(array[i]);
					itemByIdSelectedFields[sPFieldMultiLineText.InternalName] = array3[i];
					itemByIdSelectedFields.Update();
				}
			}
		}
		ULS.SendTraceTag(6108759u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "Updating associated group properties");
		web.AssociatedMemberGroup = sPGroup3;
		web.AssociatedVisitorGroup = sPGroup2;
		web.AssociatedOwnerGroup = sPGroup;
		web.AllProperties["vti_createdassociategroups"] = stringBuilder.ToString();
		web.Update();
	}

	internal static string NormalizeSharePointGroupName(string name, string webTitle)
	{
		name = name.Trim();
		int num = name.Length - 255;
		if (num > 0)
		{
			name = name.Replace(webTitle, webTitle.Substring(0, webTitle.Length - num));
			if (name.Length > 255)
			{
				name = name.Substring(0, 255);
			}
		}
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

	internal static void GrantPermissionToSharePointGroup(SPWeb web, SPGroup group, SPRoleType roleType)
	{
		SPRoleDefinitionBindingCollection sPRoleDefinitionBindingCollection = new SPRoleDefinitionBindingCollection();
		sPRoleDefinitionBindingCollection.Add(web.RoleDefinitions.GetByType(roleType));
		SPRoleAssignment sPRoleAssignment = new SPRoleAssignment(group);
		sPRoleAssignment.ImportRoleDefinitionBindings(sPRoleDefinitionBindingCollection);
		web.RoleAssignments.Add(sPRoleAssignment);
	}

	internal static string GetLocalMachineRegistryValue(string path, string keyName)
	{
		return GetLocalMachineRegistryValue<string>(path, keyName, null);
	}

	[RegistryPermission(SecurityAction.Assert, Read = "HKEY_LOCAL_MACHINE\\SOFTWARE\\Microsoft\\Shared Tools\\Web Server Extensions")]
	internal static T GetLocalMachineRegistryValue<T>(string path, string keyName, T defaultValue)
	{
		try
		{
			using (SecurityContext.RevertToSelf())
			{
				using RegistryKey registryKey = Registry.LocalMachine.OpenSubKey(path);
				if (registryKey == null)
				{
					return defaultValue;
				}
				if (!(registryKey.GetValue(keyName) is T result))
				{
					return defaultValue;
				}
				return result;
			}
		}
		catch (Exception)
		{
			throw;
		}
	}

	internal static void SetLocalMachineRegistryValue(string path, string keyName, object value)
	{
		try
		{
			using (SecurityContext.RevertToSelf())
			{
				RegistryKey registryKey = null;
				try
				{
					registryKey = Registry.LocalMachine.OpenSubKey(path, writable: true);
					if (registryKey == null)
					{
						registryKey = Registry.LocalMachine.CreateSubKey(path);
					}
					registryKey.SetValue(keyName, value);
				}
				catch (SecurityException ex)
				{
					ULSEvent.eventWSSCannotWriteRegistry.Send(string.Empty, keyName, path, ex.Message);
					throw;
				}
				catch (UnauthorizedAccessException ex2)
				{
					ULSEvent.eventWSSCannotWriteRegistry.Send(string.Empty, keyName, path, ex2.Message);
					throw;
				}
				finally
				{
					registryKey?.Close();
				}
			}
		}
		catch (Exception)
		{
			throw;
		}
	}

	internal static int RunCommand(string strCommand, string strArguments, TimeSpan tsMaxWait)
	{
		return SPAdministrationServiceUtilities.RunCommand(strCommand, strArguments, tsMaxWait);
	}

	internal static int CombineHashCodes(int h1, int h2)
	{
		return ((h1 << 5) + h1) ^ h2;
	}

	internal static T GetReceiverInstance<T>(string assemblyName, string typeName) where T : class
	{
		Assembly assembly = null;
		Type type = null;
		try
		{
			ULS.SendTraceTag(1970043498u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "Loading receriver assembly {0}...", assemblyName);
			assembly = Assembly.Load(assemblyName);
		}
		catch (Exception ex)
		{
			throw new ArgumentException(SPResource.GetString("FeatureLoadAssemblyFailed", assemblyName) + ": " + ex.ToString());
		}
		T val = null;
		try
		{
			ULS.SendTraceTag(1970043499u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "Getting receiver type {0}...", typeName);
			type = assembly.GetType(typeName);
			ULS.SendTraceTag(1970043500u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "Creating receiver type instance...");
			val = (T)Activator.CreateInstance(type);
		}
		catch (Exception ex2)
		{
			throw new InvalidOperationException(SPResource.GetString("FeatureCreateReceiverFailed", assemblyName, typeName) + ": " + ex2.ToString());
		}
		if (val == null)
		{
			throw new InvalidOperationException(SPResource.GetString("FeatureCreateReceiverFailed", assemblyName, typeName));
		}
		ULS.SendTraceTag(1970043502u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "Receiver type instance created successfully.");
		return val;
	}

	internal static ISet<string> GetIndexedPropertyKeys(Hashtable htProperties)
	{
		ISet<string> set = new HashSet<string>();
		string text = (string)htProperties["vti_indexedpropertykeys"];
		if (text != null)
		{
			string[] array = text.Split(new char[1] { '|' }, StringSplitOptions.RemoveEmptyEntries);
			string[] array2 = array;
			foreach (string s in array2)
			{
				try
				{
					set.Add(Encoding.Unicode.GetString(Convert.FromBase64String(s)));
				}
				catch (FormatException)
				{
				}
			}
		}
		return set;
	}

	internal static void SetIndexedPropertyKeys(Hashtable htProperties, ISet<string> keys)
	{
		StringBuilder stringBuilder = new StringBuilder();
		foreach (string key in keys)
		{
			if (htProperties.ContainsKey(key))
			{
				stringBuilder.Append(Convert.ToBase64String(Encoding.Unicode.GetBytes(key)));
				stringBuilder.Append('|');
			}
		}
		htProperties["vti_indexedpropertykeys"] = stringBuilder.ToString();
	}

	internal static string GetDataContractObjectAsXmlString(object dataContractObject)
	{
		DataContractSerializer dataContractSerializer = new DataContractSerializer(dataContractObject.GetType());
		using MemoryStream memoryStream = new MemoryStream();
		using StreamReader streamReader = new StreamReader(memoryStream);
		dataContractSerializer.WriteObject(memoryStream, dataContractObject);
		memoryStream.Flush();
		memoryStream.Position = 0L;
		return streamReader.ReadToEnd();
	}

	internal static ObjectType GetDataContractObjectFromXmlString<ObjectType>(string xmlString)
	{
		DataContractSerializer dataContractSerializer = new DataContractSerializer(typeof(ObjectType));
		using StringReader input = new StringReader(xmlString);
		using XmlReader reader = XmlReader.Create(input);
		return (ObjectType)dataContractSerializer.ReadObject(reader);
	}

	internal static string GetSharingUrl(SPWeb web, SPList list, SPListItem listItem)
	{
		try
		{
			if (web == null)
			{
				ULS.SendTraceTag(2450270u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Unexpected, "Web cannot be null.");
				return string.Empty;
			}
			if (list == null)
			{
				ULS.SendTraceTag(2450271u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Unexpected, "List cannot be null.");
				return string.Empty;
			}
			if (listItem == null)
			{
				ULS.SendTraceTag(2982171u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Unexpected, "List item cannot be null.");
				return string.Empty;
			}
			int contextCompatibilityLevel = SPRequestModule.ContextCompatibilityLevel;
			if (contextCompatibilityLevel < 15)
			{
				ULS.SendTraceTag(2475096u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Verbose, "No file sharing url for compatibility level {0}.", contextCompatibilityLevel);
				return string.Empty;
			}
			if (!listItem.DoesUserHavePermissions(SPBasePermissions.ManagePermissions) && (!list.RequestAccessEnabled || !web.RequestAccessEnabled || !web.Site.WebApplication.RequestAccessEnabled))
			{
				ULS.SendTraceTag(2982172u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Verbose, "The document cannot be shared, so no sharing url is returned.");
				return string.Empty;
			}
			int iD = listItem.ID;
			string defaultViewUrl = list.DefaultViewUrl;
			string fullUrl = SPUtility.GetFullUrl(list.ParentWeb.Site, defaultViewUrl);
			if (!string.IsNullOrEmpty(fullUrl))
			{
				string empty = string.Empty;
				empty = ((fullUrl.IndexOf("?", StringComparison.OrdinalIgnoreCase) != -1) ? "{0}&sharingDialogForListItemId={1}" : "{0}?sharingDialogForListItemId={1}");
				empty += "&{2}=1";
				return string.Format(CultureInfo.InvariantCulture, empty, new object[3] { fullUrl, iD, "mbypass" });
			}
			return string.Empty;
		}
		catch (Exception ex)
		{
			if (SPUtility.FIsFatalException(ex))
			{
				throw;
			}
			ULS.SendTraceTag(2982173u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Unexpected, "Exception is thrown when generating sharing url. [Exception: {0}]", ex);
			return string.Empty;
		}
	}
}
