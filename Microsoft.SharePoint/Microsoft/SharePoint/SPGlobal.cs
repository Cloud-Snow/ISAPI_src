using System;
using System.Configuration;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Security.Principal;
using System.Text;
using System.Threading;
using System.Web;
using System.Xml;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.ApplicationRuntime;
using Microsoft.SharePoint.ApplicationServices;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.UserCode;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.Win32;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint;

internal class SPGlobal
{
	internal struct HttpRequestInfo
	{
		internal string requestMethod;

		internal string canary;

		internal uint flags;

		internal HttpRequestInfo(string requestMethod, string canary, uint flags)
		{
			this.requestMethod = requestMethod;
			this.canary = canary;
			this.flags = flags;
		}
	}

	internal class FieldNames
	{
		internal const string strID = "ID";

		internal const string strUniqueId = "UniqueId";

		internal const string strProgId = "ProgId";

		internal const string strScopeId = "ScopeId";

		internal const string strClientId = "ClientId";

		internal const string strTitle = "Title";

		internal const string strName = "Name";

		internal const string strBaseName = "BaseName";

		internal const string strBody = "Body";

		internal const string strFileRef = "FileRef";

		internal const string strFileLeafRef = "FileLeafRef";

		internal const string strFileDirRef = "FileDirRef";

		internal const string strLinkFilename = "LinkFilename";

		internal const string strLinkFilenameNoMenu = "LinkFilenameNoMenu";

		internal const string strNameOrTitle = "NameOrTitle";

		internal const string strURL = "URL";

		internal const string strURLwMenu = "URLwMenu";

		internal const string strFSObjType = "FSObjType";

		internal const string strAttachments = "Attachments";

		internal const string strCopySource = "_CopySource";

		internal const string strHasCopies = "_HasCopyDestinations";

		internal const string strPermMask = "PermMask";

		internal const string strUIVersion = "_UIVersion";

		internal const string strHTMLFileType = "HTML_x0020_File_x0020_Type";

		internal const string strFileType = "File_x0020_Type";

		internal const string strCreatedDate = "Created_x0020_Date";

		internal const string strModifiedDate = "Last_x0020_Modified";

		internal const string strOverlayIcon = "IconOverlay";

		internal const string strContentTypeId = "ContentTypeId";

		internal const string strContentType = "ContentType";

		internal const string strNotes = "Notes";

		internal const string strSipAddress = "SipAddress";

		internal const string strJobTitle = "JobTitle";

		internal const string strDepartment = "Department";

		internal const string strTaskGroup = "TaskGroup";

		internal const string strEmailSender = "EmailSender";

		internal const string strEMail = "EMail";

		internal const string strFirstName = "FirstName";

		internal const string strCompany = "Company";

		internal const string strModerationStatus = "_ModerationStatus";

		internal const string strModerationComments = "_ModerationComments";

		internal const string strMobilePhone = "MobilePhone";

		internal const string strWikiField = "WikiField";

		internal const string strParticipantsPicker = "ParticipantsPicker";

		internal const string strResource = "Facilities";

		internal const string strLinkTitle = "LinkTitle";

		internal const string strLinkTitleNoMenu = "LinkTitleNoMenu";

		internal const string strRecurrenceData = "RecurrenceData";

		internal const string strRecurrenceID = "RecurrenceID";

		internal const string strfRecurrence = "fRecurrence";

		internal const string strfAllDayEvent = "fAllDayEvent";

		internal const string strMasterSeriesItemID = "MasterSeriesItemID";

		internal const string strLevel = "_Level";

		internal const string strEdit = "Edit";

		internal const string strOrder = "Order";

		internal const string strParentID = "ParentID";

		internal const string strSelectTitle = "SelectTitle";

		internal const string strFileSize = "File_x0020_Size";

		internal const string strMetaInfo = "MetaInfo";

		internal const string strIsCheckedoutToLocal = "IsCheckedoutToLocal";

		internal const string strDocConcurrencyNumber = "DocConcurrencyNumber";

		internal const string strDocVersion = "owshiddenversion";

		internal const string strDocParentId = "ParentUniqueId";

		internal const string strStreamHash = "StreamHash";

		internal const string strItemChildCount = "ItemChildCount";

		internal const string strFolderChildCount = "FolderChildCount";

		internal const string strRelatedItems = "RelatedItems";

		internal const string strRestricted = "Restricted";

		internal const string strSharedWithUsers = "SharedWithUsers";

		internal const string strSharedWithDetails = "SharedWithDetails";

		internal const string strSharingHintHash = "SharingHintHash";

		internal const string strOriginatorId = "OriginatorId";

		internal const string strLastSharedByUser = "LastSharedByUser";

		internal const string strLastSharedByTime = "LastSharedByTime";
	}

	internal enum DelimiterType
	{
		Internal,
		InternalSub
	}

	internal enum Schema
	{
		Fields = 0,
		Views = 1,
		Forms = 2,
		ListTemplates = 3,
		DocumentTemplates = 5
	}

	internal const int MAX_WEBNAME_LENGTH = 256;

	internal const int MAX_FULL_URL_LENGTH = 256;

	internal const int MAX_PREFIX_LENGTH = 55;

	internal const int MAX_DIRNAME_LENGTH = 256;

	internal const int MAX_WEBTITLE_LENGTH = 255;

	internal const uint STD_VIEW_ROWLIMIT = 30u;

	internal const string ILLEGAL_STORE_CHARS = "\"#%\\*:<>?\\\\|\\x7F";

	private const string SPTlsHeap = "Microsoft.SharePoint.TlsHeap";

	internal const string SharePointHttpContextWorkflows = "Microsoft.SharePoint.Workflow.Workflows";

	internal const string SharePointHttpContextDehydrating = "Microsoft.SharePoint.Workflow.Dehydrating";

	internal const int MinSupportedStpVersion = 3;

	private const string KEY_GETVTIREQUESTURL = "Microsoft.SharePoint.SPGlobal.GetVTIRequestUrl";

	internal const string strAccessToken = "X-SP-AccessToken";

	internal const string strContextToken = "X-SP-ContextToken";

	internal const string strCorrelationId = "X-SP-CorrelationId";

	internal const string strErrorCode = "X-SP-ErrorCode";

	internal const string strErrorMessage = "X-SP-ErrorMessage";

	internal const string strForwardedFor = "X-Forwarded-For";

	internal const string strXFdClientIp = "X-FD-ClientIP";

	internal const string strDefaultSharePointNameSpace = "http://schemas.microsoft.com/sharepoint/";

	internal const string strSchema = "s:Schema";

	internal const string strElementType = "s:ElementType";

	internal const string strAttributeType = "s:AttributeType";

	internal const string strName = "name";

	internal const string strData = "rs:data";

	internal const string strRow = "z:row";

	internal const string strTRUE = "TRUE";

	internal const string strFALSE = "FALSE";

	internal const string strFormBody = "FormBody";

	internal const string strFormHeader = "FormHeader";

	internal const uint iMAX_ROW_LIMIT = 2147483647u;

	internal const string strMAX_ROW_LIMIT_TEXT = "2147483647";

	internal const string strFormFieldDecoration = "urn:schemas-microsoft-com:office:office#";

	internal const string strEventPropertyDecoration = "EventProperty#";

	internal const string strRecurrencePatternDecoration = "RecurrencePattern#";

	internal const string strCrossProjectLinkDecoration = "CPLink#";

	internal const string strNewFormsDecoration = "NewForms#";

	internal const string strAttendeeEmailDecoration = "AttendeeEmail#";

	internal const string strOwsPrefix = "ows_";

	internal const string strTypeHTML = "HTML";

	internal const string strTypeGrid = "GRID";

	internal const string strTypeCalendar = "CALENDAR";

	internal const string strTypeRecurrence = "RECURRENCE";

	internal const string strTypeChart = "CHART";

	internal const string strTypeGantt = "GANTT";

	internal const string strID = "ID";

	internal const string strGUID = "GUID";

	internal const string strTitle = "Title";

	internal const string strVersion = "owshiddenversion";

	internal const string strModerated = "Moderated";

	internal const string strFetchPropertyBag = "FetchPropertyBagForListView";

	internal const string strGmailAssignedTo = "EnableAssignToEmail";

	internal const string strSendToLocationName = "SendToLocationName";

	internal const string strSendToLocationUrl = "SendToLocationUrl";

	internal const string strShowUsernames = "showUsernames";

	internal const string strEnablePeopleSelector = "enablePeopleSelector";

	internal const string strEnableResourceSelector = "enableResourceSelector";

	internal const string strAllowEveryoneViewItems = "AllowEveryoneViewItems";

	internal const string strSyndicationDisabled = "syndicationDisabled";

	internal const string strIrmEnabled = "IrmEnabled";

	internal const string strIrmExpire = "IrmExpire";

	internal const string strIrmReject = "IrmReject";

	internal const string strWriteSecurity = "WriteSecurity";

	internal const string strReadSecurity = "ReadSecurity";

	internal const string strGlobalMtgDataList = "GlobalMtgDataList";

	internal const string strForceDefaultCT = "ForceDefaultContentType";

	internal const string strDateGregorian = "DatesInGregorian";

	internal const string strTimesInUTC = "TimesInUTC";

	internal const string strISO8601Gregorian = "yyyy-MM-dd'T'HH:mm:ss'Z'";

	internal const string strISO8601GregorianMSecs = "yyyy-MM-dd'T'HH:mm:ss.fff'Z'";

	internal const string strValidationFormula = "ValidationFormula";

	internal const string strValidationMessage = "ValidationMessage";

	internal const string strEnforceDataValidation = "EnforceDataValidation";

	internal const string strCurrentUserIdentity = "CurrentUserIdentity";

	internal const string strCatchAccessDeniedType = "CatchAccessDeniedType";

	internal const string strCatchAccessDeniedName = "CatchAccessDeniedName";

	internal const string strAccessDeniedOnDiffWeb = "AccessDeniedOnDiffWeb";

	internal const string strAccessDeniedAgainstExternalWebId = "AccessDeniedAgainstExternalWebId";

	internal const string strAccessDeniedAgainstExternalListId = "AccessDeniedAgainstExternalListId";

	internal const string strFormDigestValidated = "FormDigestValidated";

	internal const string strCSOMMondoSProcList = "CSOMMondoSprocList";

	internal const string strViewDefGroupViewScope = "GroupViewScope";

	internal const string strViewDefGroupViewID = "GroupViewID";

	internal const string strViewDefPermObjType = "PermObjType";

	internal const string strViewDefPermObjID = "PermObjID";

	internal const string strViewDefMembershipViewScope = "MembershipViewScope";

	internal const string strViewDefMembershipViewID = "MembershipViewID";

	internal const string strViewGlobalByID = "GlobalByID";

	internal const string strViewLocalByID = "LocalByID";

	internal const string strViewGlobalByExactName = "GlobalByExactName";

	internal const string strViewLocalByExactName = "LocalByExactName";

	internal const string strViewGlobal = "Global";

	internal const string strViewLocal = "Local";

	internal const string strViewGlobalByMember = "GlobalByMember";

	internal const string strViewLocalByMember = "LocalByMember";

	internal const string strViewGlobalByOwner = "GlobalByOwner";

	internal const string strViewWeb = "Web";

	internal const string strViewList = "List";

	internal const string strViewDoc = "Doc";

	internal const string strViewByID = "ByID";

	internal const string strViewByLogin = "ByLogin";

	internal const string strViewBySID = "BySID";

	internal const string strViewSite = "Site";

	internal const string strViewGlobalGroup = "GlobalGroup";

	internal const string strViewLocalGroup = "LocalGroup";

	internal const string strViewTimelineDueDate = "TimelineDueDate";

	internal const string strViewStrikeThroughPercentComplete = "StrikeThroughPercentComplete";

	internal const string strIMEModeInactive = "inactive";

	internal const string strLastUsedContentTypeId = "LastUsedContentTypeId";

	internal const string strContentTypeName = "EventContentTypeName";

	internal const string strRecentlySharedItemsListName = "Recently Shared Items";

	internal const string strRecentlySharedItemsListDescription = "SharePoint list for recently shared items";

	internal const string strHybridB2BPoliciesListName = "Hybrid B2B Policies";

	internal const string strHybridB2BPoliciesListDescription = "Sharepoint list for hybrid B2B policies";

	internal const string strStrict = "strict";

	internal const string strPermissive = "permissive";

	internal const int verDefaultSetupPathVersion = 16;

	internal const string strAttachmentsToBeRecycled = "attachmentsToBeRecycledFromServer";

	internal const string strAttachmentsToBeDeleted = "attachmentsToBeDeletedFromServer";

	internal const string strAttachmentNamesToBeRecycled = "attachmentNamesToBeRecycledFromServer";

	internal const string strAttachmentNamesToBeDeleted = "attachmentNamesToBeDeletedFromServer";

	internal const string strDisableFolders = "DisableFolders";

	internal const string strFormDigestRegistered = "FormDigestRegistered";

	internal const string strMergeBaseViewID = "7";

	internal const string strRepairBaseViewID = "9";

	internal const string strShowMergeViewFieldID = "{086F2B30-460C-4251-B75A-DA88A5B205C1}";

	internal const string strShowRepairViewFieldID = "{11851948-B05E-41be-9D9F-BC3BF55D1DE3}";

	internal const string strAttendeesBaseViewID = "1";

	internal const string strManageABaseViewID = "2";

	internal const string strHomepagePostBaseViewID = "0";

	internal const string strPostpagePostBaseViewID = "7";

	internal const string strCategorypagePostBaseViewID = "8";

	internal const string strDatepagePostBaseViewID = "9";

	internal const string strCategoryBaseViewID = "0";

	internal const string strCommentsBaseViewID = "0";

	internal const string strLinksBaseViewID = "4";

	internal const string strDefaultSPFieldJSLink = "clienttemplates.js";

	internal const string strRefRecurrence = "Recurrence";

	internal const string strRefEventType = "EventType";

	internal const string strRefUID = "UID";

	internal const string strRefRecurrenceID = "RecurrenceId";

	internal const string strRefEventCancel = "EventCancel";

	internal const string strRefEventDate = "EventDate";

	internal const string strRefStartDate = "StartDate";

	internal const string strRefEndDate = "EndDate";

	internal const string strRefRecurrenceData = "RecurData";

	internal const string strRefDuration = "Duration";

	internal const string strRefTimeZone = "TimeZone";

	internal const string strRefXMLTimeZone = "XMLTZone";

	internal const string strRefCrossProjectLink = "CPLink";

	internal const string strRefCrossProjectLinkUrl = "LinkURL";

	internal const string strRefMasterSeriesID = "MasterSeriesItemID";

	internal const string strNewForms = "NewForms";

	internal const string strRecurrRecurrence = "recurrence";

	internal const string strRecurrRule = "rule";

	internal const string strRecurrFirstDayofWeek = "firstDayOfWeek";

	internal const string strRecurrRepeat = "repeat";

	internal const string strRecurrDaily = "daily";

	internal const string strRecurrDayFrequency = "dayFrequency";

	internal const string strRecurrWeekDay = "weekday";

	internal const string strRecurrWeekly = "weekly";

	internal const string strRecurrWeekFrequency = "weekFrequency";

	internal const string strRecurrMonthly = "monthly";

	internal const string strRecurrMonthFrequency = "monthFrequency";

	internal const string strRecurrMonthlyByDay = "monthlyByDay";

	internal const string strRecurrWeekdayOfMonth = "weekdayOfMonth";

	internal const string strRecurrYearly = "yearly";

	internal const string strRecurrYearFrequency = "yearFrequency";

	internal const string strRecurrYearlyByDay = "yearlyByDay";

	internal const string strRecurrMonth = "month";

	internal const string strRecurrRepeatInstances = "repeatInstances";

	internal const string strRecurrRepeatForever = "repeatForever";

	internal const string strRecurrWindowEnd = "windowEnd";

	internal const string strFormatEventList = "EventList";

	internal const string strInstanceID = "InstanceID";

	internal const string str_ows_ID = "ows_ID";

	internal const string str_ows_Title = "ows_Title";

	internal const string str_ows_MemberID = "ows_MemberID";

	internal const string str_ows_PermMask = "ows_PermMask";

	internal const string str_ows_IsUnique = "ows_IsUnique";

	internal const string str_ows_EMail = "ows_EMail";

	internal const string str_ows_Notes = "ows_Notes";

	internal const string str_ows_Login = "ows_Login";

	internal const string str_ows_Owner = "ows_Owner";

	internal const string str_ows_OwnerIsUser = "ows_OwnerIsUser";

	internal const string str_ows_OwnerName = "ows_OwnerName";

	internal const string str_ows_OwnerGlobal = "ows_OwnerGlobal";

	internal const string str_ows_Description = "ows_Description";

	internal const string str_ows_RoleType = "ows_Type";

	internal const string str_ows_Hidden = "ows_Hidden";

	internal const string str_ows_SID = "ows_SID";

	internal const string str_ows_IsSiteAdmin = "ows_IsSiteAdmin";

	internal const string strCalendarDate = "CalendarDate";

	internal const string strCalendarPeriod = "CalendarPeriod";

	internal const string strExpandedWeeks = "ExpandedWeeks";

	internal const string strCalendarTime = "CalendarTime";

	internal const string strCalendarAllday = "CalendarAllday";

	internal const string strSource = "Source";

	internal const string strMonth = "month";

	internal const string strWeek = "week";

	internal const string strDay = "day";

	internal const string strWeekGroup = "weekgroup";

	internal const string strDayGroup = "daygroup";

	internal const string strYear = "year";

	internal const string strHiddenLabelFormat = "<label for=\"{0}\" style=\"display:none\">{1}</label>";

	internal const string strUser = "User";

	internal const string strUserMulti = "UserMulti";

	internal const string strCalendarViewPresentOnPage = "CalendarViewPresentOnPage";

	internal const string strCalendarViewStyleType = "CalendarViewStyleType";

	internal const string strTelemetryAdminAccount = "TelemetryAdminAccount";

	internal const string strStaticConfigureWebAppAuth = "StaticConfigureWebAppAuth";

	internal const string strConfigureIisInternetSettings = "ConfigureIisInternetSettings";

	internal const string strInitSettingKeyConfigureWindowsAuthProvider = "ConfigureWindowsAuthProvider";

	internal const string strInitSettingKeyWindowsAuthAllowAnonymous = "WindowsAuthAllowAnonymous";

	internal const string strInitSettingKeyWindowsAuthDisableKerberos = "WindowsAuthDisableKerberos";

	internal const string strInitSettingKeyWindowsAuthUseWindowsIntegratedAuthentication = "WindowsAuthUseWindowsIntegratedAuthentication";

	internal const string strInitSettingKeyWindowsAuthUseBasicAuthentication = "WindowsAuthUseBasicAuthentication";

	internal const string strInitSettingKeyConfigureFBAClaimProvider = "ConfigureFBAClaimProvider";

	internal const string strInitSettingKeyFBAClaimProviderName = "FBAClaimProviderName";

	internal const string strInitSettingKeyFBASignInRedirectUrl = "FBASignInRedirectUrl";

	internal const string strInitSettingKeyFBAMembershipProviderName = "FBAMembershipProviderName";

	internal const string strInitSettingKeyFBARoleProviderName = "FBARoleProviderName";

	internal const string strInitSettingKeyDefaultWebApplication = "DefaultWebApplication";

	internal const string strInitSettingKeyPageThrottleThreshold = "PageThrottleThreshold";

	internal const string strInitSettingKeyGridSiteCreationProviderType = "GridSiteCreationProviderType";

	internal const string strInitSettingKeyEnableGridSiteCollectionSchemeBehavior = "EnableGridSiteCollectionSchemeBehavior";

	internal const string strInitSettingKeyGuestSharingUIEnabled = "GuestSharingUIEnabled";

	internal const string strInitSettingKeyFarmNameIdentifier = "FarmNameIdentifier";

	internal const string strInitSettingKeyDiagnosticsULSLocation = "DiagnosticsULSLocation";

	internal const string strInitSettingKeyDiagnosticsLogCutInterval = "DiagnosticsLogCutInterval";

	internal const string strInitSettingKeyDiagnosticsEventLogFloodProtectionEnabled = "DiagnosticsEventLogFloodProtectionEnabled";

	internal const string strInitSettingKeyDiagnosticsLogMaxDiskSpaceUsageEnabled = "DiagnosticsLogMaxDiskSpaceUsageEnabled";

	internal const string strInitSettingKeyDiagnosticsLogDiskSpaceUsageGB = "DiagnosticsLogDiskSpaceUsageGB";

	internal const string strInitSettingKeyDiagnosticsMemoryHeapSizes = "DiagnosticsMemoryHeapSizes";

	internal const string strInitSettingKeyRecycleBinRetentionPeriod = "RecycleBinRetentionPeriod";

	internal const string strInitSettingKeySecondStageRecycleBinQuota = "SecondStageRecycleBinQuota";

	internal const string strInitSettingKeyBrowserCEIPEnabled = "BrowserCEIPEnabled";

	internal const string strInitSettingKeyErrorReportingEnabled = "ErrorReportingEnabled";

	internal const string strInitSettingKeyDownloadErrorReportingUpdates = "DownloadErrorReportingUpdates";

	internal const string strInitSettingKeyErrorReportingAutomaticUpload = "ErrorReportingAutomaticUpload";

	internal const string strInitSettingKeyClientPerformanceMeasurementEnabled = "ClientPerformanceMeasurementEnabled";

	internal const string strInitSettingKeyEnableExchangeOnlineDomain = "EnableExchangeOnlineDomain";

	internal const string strInitSettingKeyEnableExchangeOnlineUserPhotoImport = "EnableExchangeOnlineUserPhotoImport";

	internal const string strInitSettingsKeyCentralAdminNTLM = "CentralAdminNTLM";

	internal const string strInitSettingKeyULSMaxLoggingGapInMilliseconds = "ULSMaxLoggingGapInMilliseconds";

	internal const string strInitSettingKeyULSExpandForcedMessages = "ULSExpandForcedMessages";

	internal const string strInitSettingKeyULSExpandCachedMessages = "ULSExpandCachedMessages";

	internal const string strInitSettingKeyHstsEnabled = "HttpStrictTransportSecurityEnabled";

	internal const string strInitSettingKeyHstsMaxAge = "HttpStrictTransportSecurityMaxAge";

	internal const string strInitSettingKeyDiagnosticsDistributedCacheCounters = "DiagnosticsDistributedCacheCounters";

	internal const string strUpgradeReminderDelay = "UpgradeReminderDelay";

	internal const string strChangeLogRetentionPeriod = "ChangeLogRetentionPeriod";

	internal const string strCreateServiceApplicationUsage = "CreateServiceApplicationUsage";

	internal const string strSharedServiceApplicationPoolName = "SharedServiceApplicationPoolName";

	internal const string strUsageServiceLogDir = "UsageServiceLogDir";

	internal const string strUsageServiceLogMaxSpaceGB = "UsageServiceLogMaxSpaceGB";

	internal const string strUsageServiceLogCutTime = "UsageServiceLogCutTime";

	internal const string strUsageProvidersToEnable = "UsageProvidersToEnable";

	internal const string strUsageProvidersToSetMaxTotalSize = "UsageProvidersToSetMaxTotalSize";

	internal const string strUsageProvidersMaxTotalSizeInBytes = "UsageProvidersMaxTotalSizeInBytes";

	internal const string strRootFolder = "RootFolder";

	internal const string strCtype = "ctype";

	internal const string strSourceUrl = "Source";

	internal const string strLoginAsDifferentUser = "loginasanotheruser";

	internal const string strCorrelationIdUrl = "correlation";

	internal const string strRemoteSiteId = "RemoteSiteId";

	internal const string strRemoteWebId = "RemoteWebId";

	internal const string strRemoteFolderId = "RemoteFolderId";

	internal const string strMPPrefix = "MPPrefix";

	internal const string strGroupSiteUrl = "GroupSiteUrl";

	internal const string strGroupId = "GroupId";

	private const string strReturnUrlDefaultValue = "ReturnUrl";

	private const string strReturnUrlAspnetConfigurationKey = "aspnet:FormsAuthReturnUrlVar";

	internal const string strInternalDelimiter = ";#";

	internal const string strInternalSubDelimiter = ",#";

	internal const string strUnknownUserId = "-1";

	internal const string strUnknownUserPrefix = "-1;#";

	internal const int UnknownUserId = -1;

	internal const string strSecretFieldValue = "***";

	internal const string strMobileFieldSeparator = ", ";

	internal const string strMobileFieldValueSeparator = "; ";

	internal const string strClaimsAuthRoleProviderName = "c";

	internal const string strClaimsAuthMembershipProviderName = "i";

	internal const int i_ProviderName = 50;

	internal const int i_UserAccountName = 249;

	internal const int i_UserLogin = 251;

	internal const int i_UserEmail = 255;

	internal const int i_UserName = 255;

	internal const int i_UserMobilePhone = 127;

	internal const int i_UserNotes = 1023;

	internal const int i_GroupName = 255;

	internal const int i_GroupDescription = 512;

	internal const int i_Guid = 38;

	internal const int i_ViewTitle = 255;

	internal const string DefaultWikiPageLibFolder = "SitePages";

	internal const string DefaultWikiFileLibFolder = "SiteAssets";

	internal const int defaultDiffLimit = 1500;

	internal const int versionDiffUpperLimit = 5000;

	internal const string strRoleName = "RoleName";

	internal const int DefaultSequenceNumber = int.MaxValue;

	internal const string asyncRedirectLocationKey = "System.Web.UI.PageRequestManager:AsyncPostBackRedirectLocation";

	internal const SPBasePermissions DefaultWebAnonRights = SPBasePermissions.ViewListItems | SPBasePermissions.ViewVersions | SPBasePermissions.Open | SPBasePermissions.ViewPages;

	internal const SPBasePermissions MeetingUpdateRightsForInheritedWeb = SPBasePermissions.ViewListItems | SPBasePermissions.AddListItems | SPBasePermissions.EditListItems | SPBasePermissions.DeleteListItems | SPBasePermissions.ManageSubwebs;

	internal const SPBasePermissions MeetingUpdateRightsForUniqueWeb = SPBasePermissions.Open | SPBasePermissions.ViewPages | SPBasePermissions.AddAndCustomizePages | SPBasePermissions.ManageSubwebs | SPBasePermissions.ManagePermissions | SPBasePermissions.BrowseDirectories | SPBasePermissions.ManageWeb;

	private static string[] s_strReservedWebNames = new string[1] { "/wpresources" };

	private static object s_StrReturnUrlLock = new object();

	private static string s_StrReturnUrl = null;

	private static volatile SPWorkflowManager m_workflowManager = null;

	internal static int MAX_LEAFNAME_LENGTH
	{
		get
		{
			if (!SPFarm.CheckFlag(ServerDebugFlags.Disallow256CharLeafNames))
			{
				return 260;
			}
			return 128;
		}
	}

	internal static CultureInfo ServerCulture => SPAdministrationServiceUtilities.ServerCulture;

	internal static bool IsSPO => SPFarm.IsSPO;

	internal static int iMaxLengthOfFileNameNoSuffix
	{
		get
		{
			if (!SPFarm.CheckFlag(ServerDebugFlags.Disallow256CharLeafNames))
			{
				return 255;
			}
			return 123;
		}
	}

	internal static string strReturnUrl
	{
		get
		{
			string text = null;
			if (s_StrReturnUrl == null)
			{
				lock (s_StrReturnUrlLock)
				{
					if (s_StrReturnUrl == null)
					{
						try
						{
							s_StrReturnUrl = ConfigurationManager.AppSettings["aspnet:FormsAuthReturnUrlVar"];
							if (s_StrReturnUrl == null)
							{
								s_StrReturnUrl = "ReturnUrl";
								ULS.SendTraceTag(898121u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Initializing return url query string parameter to default '{0}'", s_StrReturnUrl);
							}
							else
							{
								ULS.SendTraceTag(898122u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Initializing return url query string parameter to '{0}'", s_StrReturnUrl);
							}
						}
						catch (Exception ex)
						{
							s_StrReturnUrl = "ReturnUrl";
							ULS.SendTraceTag(898123u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Initializing return url query string parameter to default '{0}' because of exception '{1}'", s_StrReturnUrl, ex.ToString());
						}
					}
				}
			}
			return s_StrReturnUrl;
		}
	}

	internal static SPWorkflowManager WorkflowManager
	{
		get
		{
			if (m_workflowManager == null)
			{
				using (SPInitializeOnceLock.AcquireWriterLock())
				{
					if (m_workflowManager == null)
					{
						m_workflowManager = new SPWorkflowManager();
					}
				}
			}
			return m_workflowManager;
		}
		set
		{
			using (SPInitializeOnceLock.AcquireWriterLock())
			{
				m_workflowManager = value;
			}
		}
	}

	internal static bool ContainReservedWebNames(string strUrl)
	{
		bool flag = false;
		strUrl = strUrl.ToLower(CultureInfo.InvariantCulture);
		if (!strUrl.StartsWith("/"))
		{
			strUrl = "/" + strUrl;
		}
		if (strUrl.IndexOf("/_") != -1)
		{
			return true;
		}
		for (int i = 0; i < s_strReservedWebNames.Length; i++)
		{
			if (flag)
			{
				break;
			}
			if (strUrl.IndexOf(s_strReservedWebNames[i] + "/") != -1)
			{
				flag = true;
			}
			else if (strUrl.EndsWith(s_strReservedWebNames[i]))
			{
				flag = true;
			}
		}
		return flag;
	}

	internal static int IndexOfIllegalCharInUrlLeafName(string strLeafName)
	{
		return SPUtilityInternal.IndexOfIllegalCharInUrlLeafName(strLeafName);
	}

	internal static int IndexOfIllegalCharInUrlPath(string strPath)
	{
		return SPUtilityInternal.IndexOfIllegalCharInUrlPath(strPath);
	}

	internal static void ValidateWebName(string strWebName, bool bAcceptLeadingTrailingSlash)
	{
		if (strWebName == null)
		{
			throw new ArgumentNullException();
		}
		int num = 0;
		if ((num = IndexOfIllegalCharInUrlPath(strWebName)) >= 0)
		{
			throw new SPException(SPResource.GetString("ContainsIllegalChar", strWebName, strWebName[num]));
		}
		if (!bAcceptLeadingTrailingSlash && (strWebName.EndsWith("/") || strWebName.StartsWith("/")))
		{
			throw new SPException(SPResource.GetString("LeadingTailingSlashNotAcceptable", strWebName));
		}
		if (ContainReservedWebNames(strWebName))
		{
			throw new SPException(SPResource.GetString("ContainsReservedName", strWebName));
		}
	}

	internal static string GetNamedStringItem(XmlNode node, string strName)
	{
		XmlAttributeCollection attributes = node.Attributes;
		return attributes.GetNamedItem(strName)?.Value;
	}

	internal static bool GetNamedBoolItem(XmlNode node, string strName)
	{
		XmlAttributeCollection attributes = node.Attributes;
		XmlNode namedItem = attributes.GetNamedItem(strName);
		if (namedItem != null && (namedItem.Value == "TRUE" || namedItem.Value == "-1"))
		{
			return true;
		}
		return false;
	}

	internal static bool GetNamedIntItem(XmlNode node, string strName, out int iValue)
	{
		XmlAttributeCollection attributes = node.Attributes;
		XmlNode namedItem = attributes.GetNamedItem(strName);
		if (namedItem != null)
		{
			iValue = Convert.ToInt32(namedItem.Value, CultureInfo.InvariantCulture);
			return true;
		}
		iValue = -1;
		return false;
	}

	internal static bool GetNamedDoubleItem(XmlNode node, string strName, out double dblValue)
	{
		dblValue = -1.0;
		XmlAttributeCollection attributes = node.Attributes;
		XmlNode namedItem = attributes.GetNamedItem(strName);
		if (namedItem != null)
		{
			dblValue = Convert.ToDouble(namedItem.Value, CultureInfo.InvariantCulture);
			return true;
		}
		return false;
	}

	internal static string SetNamedStringItem(XmlDocument xdDoc, XmlNode node, string strName, string strValue)
	{
		XmlNode namedItem = node.Attributes.GetNamedItem(strName);
		if (namedItem != null)
		{
			namedItem.Value = strValue;
		}
		else
		{
			XmlAttribute xmlAttribute = xdDoc.CreateAttribute(strName);
			xmlAttribute.Value = strValue;
			node.Attributes.SetNamedItem(xmlAttribute);
		}
		return strValue;
	}

	internal static bool SetNamedBoolItem(XmlDocument xdDoc, XmlNode node, string strName, bool bValue)
	{
		XmlNode namedItem = node.Attributes.GetNamedItem(strName);
		if (namedItem != null)
		{
			namedItem.Value = (bValue ? "TRUE" : "FALSE");
		}
		else
		{
			XmlAttribute xmlAttribute = xdDoc.CreateAttribute(strName);
			xmlAttribute.Value = (bValue ? "TRUE" : "FALSE");
			node.Attributes.SetNamedItem(xmlAttribute);
		}
		return bValue;
	}

	internal static int SetNamedIntItem(XmlDocument xdDoc, XmlNode node, string strName, int iValue)
	{
		XmlNode namedItem = node.Attributes.GetNamedItem(strName);
		if (namedItem != null)
		{
			namedItem.Value = Convert.ToString(iValue, CultureInfo.InvariantCulture);
		}
		else
		{
			XmlAttribute xmlAttribute = xdDoc.CreateAttribute(strName);
			xmlAttribute.Value = Convert.ToString(iValue, CultureInfo.InvariantCulture);
			node.Attributes.SetNamedItem(xmlAttribute);
		}
		return iValue;
	}

	internal static double SetNamedDoubleItem(XmlDocument xdDoc, XmlNode node, string strName, double dblValue)
	{
		XmlNode namedItem = node.Attributes.GetNamedItem(strName);
		if (namedItem != null)
		{
			namedItem.Value = Convert.ToString(dblValue, CultureInfo.InvariantCulture);
		}
		else
		{
			XmlAttribute xmlAttribute = xdDoc.CreateAttribute(strName);
			xmlAttribute.Value = Convert.ToString(dblValue, CultureInfo.InvariantCulture);
			node.Attributes.SetNamedItem(xmlAttribute);
		}
		return dblValue;
	}

	internal static XmlNode CreateNodeAndSetAttrib(XmlDocument xdDoc, string strNodeName, string strAttribName, string strAttribValue)
	{
		XmlElement xmlElement = xdDoc.CreateElement(strNodeName);
		SetNamedStringItem(xdDoc, xmlElement, strAttribName, strAttribValue);
		return xmlElement;
	}

	internal static XmlNode CreateNodeAndSetInnerXml(XmlDocument xdDoc, string strNodeName, string strInnerXml)
	{
		XmlElement xmlElement = xdDoc.CreateElement(strNodeName);
		xmlElement.InnerXml = strInnerXml;
		return xmlElement;
	}

	internal static void HandleException(Exception ex)
	{
		throw ex;
	}

	internal static void HandleUnauthorizedAccessException(UnauthorizedAccessException ex)
	{
		if (SPSecurity.CatchAccessDeniedException)
		{
			SPUtility.HandleAccessDenied(ex);
			return;
		}
		throw ex;
	}

	internal static void HandleComException(COMException comEx)
	{
		if (comEx.ErrorCode == -2147024860 || comEx.ErrorCode == -2147024749)
		{
			HandleThrottleException(comEx);
			return;
		}
		if (comEx.ErrorCode == -2130575251 || comEx.ErrorCode == -2130575252)
		{
			HandleCanaryValidationException(comEx);
			return;
		}
		throw new SPException(comEx);
	}

	internal static void HandleCanaryValidationException(COMException comEx)
	{
		HttpContext current = HttpContext.Current;
		if (current == null || current.Request == null)
		{
			throw comEx;
		}
		SPUtility.IsSOAPOrWECRequest(out var isSOAP, out var isWEC);
		if (!isSOAP && !isWEC && (SPUtility.IsBrowserRequest(current.Request) || SPUtility.IsMobileBrowserRequest(current.Request)))
		{
			throw new SPException(comEx);
		}
		current.Items["CanaryValidationFailure"] = true;
	}

	internal static void HandleThrottleException(COMException comEx)
	{
		HttpContext current = HttpContext.Current;
		if (current != null && current.Request != null && SPControl.GetContextWeb(current) != null)
		{
			SPWeb contextWeb = SPControl.GetContextWeb(current);
			SPWebApplication webApplication = contextWeb.Site.WebApplication;
			if (webApplication.UnthrottledPrivilegedOperationWindowEnabled)
			{
				string message = comEx.Message;
				SPTimeZone timeZone = contextWeb.RegionalSettings.TimeZone;
				DateTime todayStartTime = webApplication.LargeListThrottleSettings.GetTodayStartTime(timeZone);
				DateTime dateTime = todayStartTime.AddHours(webApplication.DailyUnthrottledPrivilegedOperationsDuration);
				message += SPResource.GetString("DataViewThrottleServiceWindow", todayStartTime.ToLongTimeString(), dateTime.ToLongTimeString());
				throw new SPQueryThrottledException(message, comEx.ErrorCode);
			}
			throw new SPQueryThrottledException(comEx);
		}
		throw new SPQueryThrottledException(comEx);
	}

	internal static void LogSPRequestMethodParametersOnException(string methodName, string userPrincipalName, string appPrincipalName, string[] parameterNames, object[] parameterValues, Exception ex)
	{
		if (!SPUtility.FIsFatalException(ex))
		{
			LogSPRequestMethodParameters(ULSTraceLevel.High, methodName, userPrincipalName, appPrincipalName, parameterNames, parameterValues);
			if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium))
			{
				ULS.SendTraceTag(2209172u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "{0}: {1}, StackTrace: {2}", ex.GetType().FullName, ex.Message, SPUtility.StackTraceString(2));
			}
		}
	}

	private static void LogSPRequestMethodParameters(ULSTraceLevel traceLevel, string methodName, string userPrincipalName, string appPrincipalName, string[] parameterNames, object[] parameterValues)
	{
		if (parameterNames == null || parameterValues == null || parameterNames.Length != parameterValues.Length || !ULS.ShouldTrace(ULSCat.msoulscat_WSS_General, traceLevel))
		{
			return;
		}
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("SPRequest.");
		stringBuilder.Append(methodName);
		stringBuilder.Append(": UserPrincipalName=");
		stringBuilder.Append(userPrincipalName);
		stringBuilder.Append(", AppPrincipalName=");
		stringBuilder.Append(appPrincipalName);
		for (int i = 0; i < parameterNames.Length; i++)
		{
			object obj = parameterValues[i];
			if (obj == null)
			{
				stringBuilder.Append(" ,");
				stringBuilder.Append(parameterNames[i]);
				stringBuilder.Append("=<null>");
				continue;
			}
			Type type = obj.GetType();
			if (type == typeof(string))
			{
				string text = (string)obj;
				if (text.Length > 300)
				{
					text = text.Substring(0, 300);
				}
				stringBuilder.Append(" ,");
				stringBuilder.Append(parameterNames[i]);
				stringBuilder.Append("=");
				stringBuilder.Append(text);
			}
			else if (type.IsPrimitive || type.IsEnum || type == typeof(Guid) || type == typeof(DateTime) || type == typeof(decimal) || type == typeof(TimeSpan))
			{
				stringBuilder.Append(" ,");
				stringBuilder.Append(parameterNames[i]);
				stringBuilder.Append("=");
				stringBuilder.Append(obj);
			}
		}
		ULS.SendTraceTag(2193609u, ULSCat.msoulscat_WSS_General, traceLevel, stringBuilder.ToString());
	}

	internal static bool GetIsSPO(bool defaultValue)
	{
		bool flag = defaultValue;
		try
		{
			return SPFarm.IsSPO;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7090438u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Exception loading flag status. Exception: '{0}'.", ex);
			return defaultValue;
		}
	}

	internal static int GetUnmanagedThreadId()
	{
		return SPKernel32.GetCurrentThreadId();
	}

	internal static void HandleSPRequestInvalidCastException(InvalidCastException castEx, ApartmentState apartmentState, int managedThreadId, int unmanagedThreadId, string constructorStackTrace)
	{
		string text = "InvalidCastException in SPRequest: " + castEx.Message + "\n" + castEx.StackTrace;
		ULS.SendTraceTag(926246448u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "{0}", text);
		text = "InvalidCastException: SPRequest_Apartment: {0}, SPRequest_MngThreadId: {1}, SPRequest_ThreadId: 0x{2:X}, Current_Apartment: {3}, Current_MngThreadId: {4}, Current_ThreadId: 0x{5:X} SPRequest_StackTrace: {6}";
		text = string.Format(CultureInfo.InvariantCulture, text, apartmentState, managedThreadId, unmanagedThreadId, Thread.CurrentThread.GetApartmentState(), Thread.CurrentThread.ManagedThreadId, GetUnmanagedThreadId(), constructorStackTrace);
		ULS.SendTraceTag(926246449u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "{0}", text);
	}

	internal static void HandleSPRequestNullReferenceException(NullReferenceException nullEx, string stackTraceOnCreate, string stackTraceOnRelease)
	{
		string output = "NullReferenceException in SPRequest: " + nullEx.Message + "\n" + nullEx.StackTrace;
		ULS.SendTraceTag(946155572u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, output);
		output = "NullReferenceException in SPRequest. stackTrace at create: {0}";
		output = string.Format(CultureInfo.InvariantCulture, output, new object[1] { stackTraceOnCreate });
		ULS.SendTraceTag(946155573u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, output);
		output = "NullReferenceException in SPRequest. stackTrace at release: {0}";
		output = string.Format(CultureInfo.InvariantCulture, output, new object[1] { stackTraceOnRelease });
		ULS.SendTraceTag(946155574u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, output);
	}

	[AspNetHostingPermission(SecurityAction.Assert, Level = AspNetHostingPermissionLevel.Low)]
	public static Uri GetVTIRequestUrl(HttpRequest r, SPRequest req)
	{
		HttpContext current = HttpContext.Current;
		if (current != null)
		{
			object obj = current.Items["Microsoft.SharePoint.SPGlobal.GetVTIRequestUrl"];
			if (obj != null)
			{
				return (Uri)obj;
			}
		}
		Uri uri = ((!SPFarm.Joined) ? r.Url : SPAlternateUrl.ContextUri);
		string originalServerRelativeRequestUrl = SPUtility.OriginalServerRelativeRequestUrl;
		Uri uri2;
		if (originalServerRelativeRequestUrl == null)
		{
			uri2 = uri;
		}
		else
		{
			if (originalServerRelativeRequestUrl.Length >= 2 && originalServerRelativeRequestUrl[1] == '/' && originalServerRelativeRequestUrl[0] == '/')
			{
				SPUtilityInternal.Send404(HttpContext.Current);
				return null;
			}
			uri2 = new Uri(uri, originalServerRelativeRequestUrl);
		}
		if (current != null)
		{
			current.Items["Microsoft.SharePoint.SPGlobal.GetVTIRequestUrl"] = uri2;
		}
		return uri2;
	}

	[AspNetHostingPermission(SecurityAction.Assert, Level = AspNetHostingPermissionLevel.Low)]
	internal static SPRequest CreateSPRequestAndSetIdentity(SPSite site, string name, bool bNotGlobalAdminCode, string strUrl, bool bNotAddToContext, byte[] UserToken, SPAppPrincipalToken appPrincipalToken, string userName, bool bIgnoreTokenTimeout, bool bAsAnonymous)
	{
		if (SPRequestManager.MaxSPRequestsInThread > 0 && SPRequestManager.ActiveSPRequestsInThread + 1 > SPRequestManager.MaxSPRequestsInThread)
		{
			throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "ClientRequestExceedMaxResources"));
		}
		string text = null;
		bool bIsHostHeaderAppPrincipal = false;
		string bstrAppPrincipalPerms = null;
		if (appPrincipalToken != null)
		{
			text = appPrincipalToken.Name;
			bIsHostHeaderAppPrincipal = appPrincipalToken.IsHostHeaderAppPrincipal;
			bstrAppPrincipalPerms = appPrincipalToken.AppPrincipalPerms;
		}
		string bstrOriginalAppPrincipalIdentifier = ((SPAppRequestContext.Current == null) ? null : SPAppRequestContext.Current.OriginalAppIdentifier);
		SPRequest sPRequest = new SPRequest();
		sPRequest.m_Name = name;
		sPRequest.m_AllowCleanupWhenThreadEnds = !bNotAddToContext;
		bool flag = HttpContext.Current != null && !bNotAddToContext;
		try
		{
			if (flag)
			{
				object obj = HttpContext.Current.Items["Microsoft.SharePoint.TlsHeap"];
				IntPtr pTlsHeapPtr = ((obj == null) ? new IntPtr(0) : ((IntPtr)obj));
				sPRequest.InitHeap(ref pTlsHeapPtr);
				if (obj == null)
				{
					HttpContext.Current.Items["Microsoft.SharePoint.TlsHeap"] = pTlsHeapPtr;
				}
			}
			else
			{
				IntPtr pTlsHeapPtr2 = new IntPtr(0);
				sPRequest.InitHeap(ref pTlsHeapPtr2);
			}
			if (HttpContext.Current != null)
			{
				string iPAddr = HttpContext.Current.Request.ServerVariables["REMOTE_ADDR"];
				sPRequest.SetIPAddr(iPAddr);
			}
			Guid currentThreadLockerId = SPUtility.GetCurrentThreadLockerId();
			uint roleCount = 0u;
			string text2 = null;
			string text3 = null;
			bool flag2 = false;
			bool flag3 = true;
			string text4 = string.Empty;
			if (!bAsAnonymous)
			{
				if (UserToken != null)
				{
					flag2 = true;
				}
				else if (SPSecurity.ApplicationPrincipal != null)
				{
					UserToken = SPSecurity.ApplicationPrincipal.DelegatedUserToken.BinaryToken;
					flag2 = UserToken != null;
				}
				else
				{
					IIdentity currentUserIdentity = SPUtilityInternal.CurrentUserIdentity;
					flag3 = currentUserIdentity is WindowsIdentity;
					flag2 = currentUserIdentity.IsAuthenticated;
					if (flag2 && !flag3)
					{
						userName = SPUtility.FormatAccountName(currentUserIdentity.Name).ToLowerInvariant();
						text4 = userName;
						text2 = SPSecurity.GetRolesForUser(out roleCount);
						if (SPSecurity.UseMembershipUserKey)
						{
							using (CreateClaimOperationContextScopeOrDefault(site))
							{
								text3 = SPUtility.GetFullUserKeyFromLoginName(currentUserIdentity.Name);
							}
						}
					}
				}
			}
			uint num = (flag2 ? 8u : 0u);
			if (!bNotGlobalAdminCode)
			{
				num |= 0x10;
			}
			bool isClaimsServiceRequest = SPUtilityInternal.IsClaimsServiceRequest;
			HttpContext current = HttpContext.Current;
			bool flag4 = current != null && !isClaimsServiceRequest;
			string bstrRequestDigest = null;
			string text5 = null;
			if (flag4)
			{
				HttpRequestInfo parametersFromHttpRequest = GetParametersFromHttpRequest(site, flag2);
				text5 = parametersFromHttpRequest.requestMethod;
				bstrRequestDigest = parametersFromHttpRequest.canary;
				num |= parametersFromHttpRequest.flags;
			}
			else if (SPProxyThreadEnabler.InProxyCall)
			{
				text5 = (string)SPThreadContext.Get("REQUESTMETHOD_KEY");
				if (!string.IsNullOrEmpty(text5))
				{
					bstrRequestDigest = (string)SPThreadContext.Get("FORMDIGEST_KEY");
					num |= (uint)SPThreadContext.Get("REQUESTFLAGS_KEY");
				}
				else
				{
					num |= 1;
				}
			}
			else
			{
				num |= 1;
			}
			if (site != null && site.WebApplication.UseClaimsAuthentication && !string.IsNullOrEmpty(userName))
			{
				if (UserToken != null && VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseEnhancedSPRequestUserKeyPipeline))
				{
					SPUserToken sPUserToken = new SPUserToken(UserToken);
					text3 = sPUserToken.GetClaimsUserKey();
					flag3 = false;
				}
				else
				{
					using (CreateClaimOperationContextScopeOrDefault(site))
					{
						text3 = SPUtility.GetFullUserKeyFromFullName(userName);
						flag3 = false;
					}
				}
			}
			if (flag2 && !flag3 && string.IsNullOrEmpty(text4))
			{
				try
				{
					IIdentity currentUserIdentity2 = SPUtilityInternal.CurrentUserIdentity;
					if (currentUserIdentity2 != null && !(currentUserIdentity2 is WindowsIdentity) && currentUserIdentity2.IsAuthenticated)
					{
						text4 = SPUtility.FormatAccountName(currentUserIdentity2.Name).ToLowerInvariant();
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(4837894u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Exception getting claims current user identity. Exception: '{0}'. Stack: '{1}'.", ex, ex.StackTrace);
				}
			}
			string bstrClaimsUserEmail = string.Empty;
			if (!flag3 && !string.IsNullOrEmpty(text4) && text4 == userName.ToLowerInvariant())
			{
				bstrClaimsUserEmail = SPSecurity.GetClaimsUserEmail();
			}
			SPStringCallback sPStringCallback = null;
			if (current != null)
			{
				sPStringCallback = current.Items["X-RequestDigest"] as SPStringCallback;
				if (sPStringCallback == null)
				{
					sPStringCallback = new SPStringCallback();
					current.Items["X-RequestDigest"] = sPStringCallback;
				}
			}
			if (text != null || userName != null || text3 != null || text2 != null)
			{
				ULS.SendTraceTag(2409235u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.VerboseEx, "SPRequestParameterUtilitys: AppPrincipal={0}, UserName={1}, UserKye={2}, RoleCount={3}, Roles={4}", text, userName, text3, roleCount, text2);
			}
			if (SPWebService.s_InvalidateNativeCacheOnNextRequest)
			{
				ULS.SendTraceTag(4997474u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "Something changed a config setting that is cached in native code. Invalidating the native config cache now.");
			}
			string bstrUserAgent = null;
			if (current != null && current.Request != null)
			{
				bstrUserAgent = current.Request.UserAgent;
			}
			Guid gUserSubscriptionId = Guid.Empty;
			if (flag2 && !flag3)
			{
				gUserSubscriptionId = SPSecurity.GetClaimsUserSubscriptionId();
			}
			if (flag4 || isClaimsServiceRequest)
			{
				ApplicationPrincipalInfo pAppUserInfo = ((SPSecurity.ApplicationPrincipal == null) ? default(ApplicationPrincipalInfo) : SPSecurity.ApplicationPrincipal.ConvertToUnmanaged());
				sPRequest.SetHttpParameters(text5, bstrRequestDigest, num, currentThreadLockerId, ref UserToken, bIgnoreTokenTimeout, userName, text3, roleCount, text2, flag3, text, bstrAppPrincipalPerms, bIsHostHeaderAppPrincipal, bstrOriginalAppPrincipalIdentifier, ref pAppUserInfo, SPWebService.s_InvalidateNativeCacheOnNextRequest, AppDomain.CurrentDomain.Id, new SPManagedObjectFactory(), SafeModeSettings.SafeModeDefaults.CallStack, sPStringCallback, gUserSubscriptionId, bstrClaimsUserEmail, bstrUserAgent);
				SPWebService.s_InvalidateNativeCacheOnNextRequest = false;
			}
			else
			{
				if (!SPListEvent.EventsEnabledThisThread)
				{
					num |= 0x20;
				}
				ApplicationPrincipalInfo pAppUserInfo2 = default(ApplicationPrincipalInfo);
				sPRequest.SetHttpParameters(text5, bstrRequestDigest, num, currentThreadLockerId, ref UserToken, bIgnoreTokenTimeout, userName, text3, 0u, null, flag3, text, bstrAppPrincipalPerms, bIsHostHeaderAppPrincipal, bstrOriginalAppPrincipalIdentifier, ref pAppUserInfo2, SPWebService.s_InvalidateNativeCacheOnNextRequest, AppDomain.CurrentDomain.Id, new SPManagedObjectFactory(), bCallstack: true, sPStringCallback, gUserSubscriptionId, bstrClaimsUserEmail, bstrUserAgent);
				SPWebService.s_InvalidateNativeCacheOnNextRequest = false;
			}
			sPRequest.m_AppPrincipalName = text;
			sPRequest.m_UserPrincipalName = ((text3 == null) ? userName : text3);
			SPRequestManager.Add(sPRequest, flag);
			return sPRequest;
		}
		catch (Exception)
		{
			if (sPRequest != null)
			{
				sPRequest.ReleaseResources();
				sPRequest = null;
			}
			throw;
		}
	}

	private static SPClaimsOperationContextScope CreateClaimOperationContextScopeOrDefault(SPSite site)
	{
		SPClaimsOperationContextScope result = null;
		try
		{
			if (!SPClaimProviderManager.IsPassContextUriToClaimProviderFlightEnabled)
			{
				ULS.SendTraceTag(4486040u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Not creating SPClaimsOperationContext since ContextUriInClaimProviders feature is not enabled");
			}
			if (SPClaimsOperationContext.Current != null)
			{
				ULS.SendTraceTag(4486041u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "Not creating SPClaimsOperationContext since there is one on the thread already. Uri: '{0}'", SPClaimsOperationContext.Current.Uri);
			}
			else if (site == null || null == site.PrimaryUri)
			{
				ULS.SendTraceTag(4486042u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "Not creating SPClaimsOperationContext since site uri is null");
			}
			else
			{
				ULS.SendTraceTag(4486043u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Creating Claims Operations Scope for Site Primary Uri: '{0}'", site.PrimaryUri);
				result = new SPClaimsOperationContextScope(SPClaimsOperationContext.Create(site));
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4486044u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Couldn't create claims operation from claims identity. Site: '{0}',  Exception: {1}", (site == null) ? string.Empty : site.ToString(), ex);
		}
		return result;
	}

	internal static SPRequest CreateSPRequestAndSetIdentity(string name, bool bNotGlobalAdminCode, string strUrl)
	{
		return CreateSPRequestAndSetIdentity(null, name, bNotGlobalAdminCode, strUrl, bNotAddToContext: false, null, null, null, bIgnoreTokenTimeout: false, bAsAnonymous: false);
	}

	internal static HttpRequestInfo GetParametersFromHttpRequest(SPSite site, bool bAuthenticated)
	{
		string requestMethod = null;
		string text = null;
		uint num = 0u;
		if (HttpContext.Current != null)
		{
			requestMethod = HttpContext.Current.Request.HttpMethod;
			bool flag = false;
			if (site != null)
			{
				flag = site.WebApplication.RequireDynamicCanary(site.Zone);
			}
			if (HttpContext.Current.Items["FormDigestValidated"] != null || SPApplicationRequestHelper.IsOAuthRequest(HttpContext.Current))
			{
				num |= 1;
			}
			if (string.Compare(HttpContext.Current.Request.HttpMethod, "POST", StringComparison.Ordinal) == 0)
			{
				if (Utility.IsClientQuery(HttpContext.Current))
				{
					num |= 0xC0;
				}
				else
				{
					SPUtility.IsSOAPOrWECRequest(out var isSOAP, out var isWEC);
					if (isWEC && !flag)
					{
						num |= 1;
					}
					else if (isSOAP)
					{
						if (!flag)
						{
							num |= 1;
						}
						num |= 0x40;
					}
				}
				if ((num & 1) == 0 && bAuthenticated)
				{
					text = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "__REQUESTDIGEST", SPRequestParameterSource.Form);
					if (text == null)
					{
						text = HttpContext.Current.Request.Headers["X-RequestDigest"];
					}
				}
			}
			else if (Utility.IsClientQuery(HttpContext.Current))
			{
				num |= 0xC0;
			}
			if (text == null)
			{
				text = HttpContext.Current.Request.Headers["X-RequestDigest"];
			}
			if (SPUtilityInternal.GetLayoutsFlag(HttpContext.Current))
			{
				num |= 2;
			}
			if (HttpContext.Current.Items[SPConstants.RequestFromAdminPort] != null)
			{
				num |= 4;
			}
			if (HttpContext.Current.Items["Microsoft.SharePoint.Linq.DataService"] != null)
			{
				num |= 0x40;
			}
		}
		return new HttpRequestInfo(requestMethod, text, num);
	}

	internal static string HtmlDecode(string encoded)
	{
		return HttpUtility.HtmlDecode(encoded);
	}

	internal static void FilterSize(string InputString, int MaxSize, string ParamName)
	{
		if (InputString != null && InputString.Length > MaxSize)
		{
			throw new SPException(SPResource.GetString("FilterSize", ParamName, MaxSize.ToString()));
		}
	}

	internal static void FilterNullSize(string InputString, int MaxSize, string ParamName)
	{
		if (InputString == null || InputString.Length > MaxSize)
		{
			throw new SPException(SPResource.GetString("FilterNullSize", ParamName, MaxSize.ToString()));
		}
	}

	internal static void FilterBlankSize(string InputString, int MaxSize, string ParamName)
	{
		if (InputString == null || InputString.Trim() == "" || InputString.Length > MaxSize)
		{
			throw new SPException(SPResource.GetString("FilterBlankSize", ParamName, MaxSize.ToString()));
		}
	}

	internal static void FilterInvalidSchemeInUri(Uri uri)
	{
		if (uri.Scheme != Uri.UriSchemeHttp && uri.Scheme != Uri.UriSchemeHttps)
		{
			throw new ArgumentException(SPResource.GetString("InvalidUrl", uri.ToString()));
		}
	}

	internal static string ConvertSidToStringSid(byte[] byteSid)
	{
		if (byteSid == null || byteSid.Length == 0 || byteSid.Length > 128)
		{
			throw new ArgumentException();
		}
		IntPtr intPtr = UnsafeNativeMethods.LocalAlloc(0u, (IntPtr)byteSid.Length);
		Marshal.Copy(byteSid, 0, intPtr, byteSid.Length);
		if (intPtr == IntPtr.Zero)
		{
			throw new ArgumentException();
		}
		if (!UnsafeNativeMethods.ConvertSidToStringSid(intPtr, out var stringSid))
		{
			throw new ArgumentException();
		}
		string result = Marshal.PtrToStringUni(stringSid);
		UnsafeNativeMethods.LocalFree(stringSid);
		if (intPtr != IntPtr.Zero)
		{
			UnsafeNativeMethods.LocalFree(intPtr);
		}
		return result;
	}

	internal static byte[] ConvertStringSidToSid(string stringSid)
	{
		if (!UnsafeNativeMethods.ConvertStringSidToSid(stringSid, out var pSid))
		{
			throw new ArgumentException("stringSid");
		}
		int lengthSid = UnsafeNativeMethods.GetLengthSid(pSid);
		byte[] array = new byte[lengthSid];
		Marshal.Copy(pSid, array, 0, lengthSid);
		UnsafeNativeMethods.LocalFree(pSid);
		return array;
	}

	internal static string GetFieldRefAttrValueByType(XmlNode node, string strAttributeName, string strType)
	{
		if (node == null)
		{
			return string.Empty;
		}
		XmlNodeReader xmlNodeReader = new XmlNodeReader(node);
		while (xmlNodeReader.Read())
		{
			if (xmlNodeReader.NodeType == XmlNodeType.Element && xmlNodeReader.Name == "FieldRef" && xmlNodeReader.HasAttributes)
			{
				string attribute = xmlNodeReader.GetAttribute("RefType");
				if (attribute == strType)
				{
					return xmlNodeReader.GetAttribute(strAttributeName);
				}
			}
		}
		return string.Empty;
	}

	internal static string GetFieldRefValueByType(XmlNode node, string strType)
	{
		if (node == null)
		{
			return string.Empty;
		}
		XmlNodeReader xmlNodeReader = new XmlNodeReader(node);
		while (xmlNodeReader.Read())
		{
			if (xmlNodeReader.NodeType == XmlNodeType.Element && xmlNodeReader.Name == "FieldRef" && xmlNodeReader.HasAttributes)
			{
				string attribute = xmlNodeReader.GetAttribute("RefType");
				if (attribute == strType && xmlNodeReader.Read())
				{
					return SPUtility.GetLocalizedString(xmlNodeReader.Value, "core", (uint)CultureInfo.CurrentUICulture.LCID);
				}
			}
		}
		return string.Empty;
	}

	internal static void ForceDehydrateHttpContextWorkflows(HttpContext context)
	{
		if (m_workflowManager != null)
		{
			using (new SPMonitoredScope("ForceDehydrateHttpContextWorkflows", 500u))
			{
				m_workflowManager.ForceDehydrateHttpContextWorkflows(context);
			}
		}
	}
}
