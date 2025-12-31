using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.Data;
using System.Data.SqlClient;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Security.Cryptography;
using System.Security.Permissions;
using System.Text;
using System.Threading;
using System.Web;
using System.Web.Configuration;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.Office.Server.Directory;
using Microsoft.Office.Server.Directory.Adapter;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.ApplicationRuntime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel.ClientOM;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Meetings;
using Microsoft.SharePoint.Navigation;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;
using Microsoft.SharePoint.Workflow;
using Microsoft.Web.Design.Server;

namespace Microsoft.SharePoint;

/// <summary>Represents a Windows SharePoint Services Web site.</summary>
[ClientCallableType(Name = "Web", ServerTypeId = "{A489ADD2-5D3A-4de8-9445-49259462DCEB}", FactoryType = typeof(SPObjectFactory), ObjectUrlPathPropertyName = "Microsoft.SharePoint.SPObjectUrlPath.GetUrlPath", ObjectIdentityPropertyName = "CanonicalId", EntityKeyPropertyNames = "ID", PatchUpdateMethodClientName = "Update", PutUpdateMethodClientName = "Update", DeleteMethodClientName = "DeleteObject", SampleUrl = "{apiroot}/web")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType(ForcePolymorphicForReturnTypes = true)]
[Upgradable]
public class SPWeb : SPSecurableObject, IDisposable
{
	private class SPWebCollectionProvider : SPWebCollection.ISPWebCollectionProvider
	{
		private SPWeb m_Web;

		private SPBasePermissions m_permissionMaskFilterForUnique;

		private SPBasePermissions m_permissionMaskFilterForInherited;

		private int m_nWebTemplateFilter = -1;

		private short m_nProvisionConfigFilter = -1;

		private SPMeeting.MeetingCountFilter m_meetingCountFilter = SPMeeting.MeetingCountFilter.None;

		private bool m_bFilteredExtendedList;

		public Guid SiteId => m_Web.Site.ID;

		public uint DefaultLanguage => m_Web.Language;

		public string DefaultWebTemplate => m_Web.WebTemplate;

		public string ParentServerRelativeUrl => m_Web.ServerRelativeUrl;

		internal SPWebCollectionProvider(SPWeb web)
		{
			m_Web = web;
		}

		internal SPWebCollectionProvider(SPWeb web, SPBasePermissions permissionMaskFilterForUnique, SPBasePermissions permissionMaskFilterForInherited, int nWebTemplateFilter, short nConfigurationFilter, SPMeeting.MeetingCountFilter meetingCountFilter)
		{
			m_Web = web;
			m_permissionMaskFilterForUnique = permissionMaskFilterForUnique;
			m_permissionMaskFilterForInherited = permissionMaskFilterForInherited;
			m_nWebTemplateFilter = nWebTemplateFilter;
			m_nProvisionConfigFilter = nConfigurationFilter;
			m_meetingCountFilter = meetingCountFilter;
			m_bFilteredExtendedList = true;
		}

		public void GetWebsData(out string[] strNames, out string[] strServiceRelUrls, out Guid[] guidWebIds, out int[] nLanguages, out string[] strTitles, out string[] strDescriptions, out string[] strCreationTimes, out string[] strModifiedTimes, out bool[] bUserIsWebAdmins, out int[] nWebTemplates, out short[] nProvisionConfigs, out short[] nMeetingCounts, out int[] nUIVersions, out int[] nFlags, out string[] strMasterUrls, out string[] strCustomMasterUrls, out Guid[] appInstanceIds)
		{
			nUIVersions = null;
			nFlags = null;
			strMasterUrls = null;
			strCustomMasterUrls = null;
			object pvarSubwebs;
			object pvarSubwebIds;
			object pvarLangs;
			object pvarTitles;
			object pvarAppInstanceIds;
			if (m_bFilteredExtendedList)
			{
				m_Web.Request.GetSubwebsFiltered(m_Web.Url, (uint)m_permissionMaskFilterForUnique, (uint)m_permissionMaskFilterForInherited, m_nWebTemplateFilter, m_nProvisionConfigFilter, (int)m_meetingCountFilter, out pvarSubwebs, out pvarSubwebIds, out pvarLangs, out pvarTitles, out var pvarDescriptions, out var pvarCreationTimes, out var pvarModifiedTimes, out var pvarUserIsWebAdmins, out var pvarWebTemplates, out var pvarProvisionConfigs, out var pvarMeetingCounts, out pvarAppInstanceIds);
				strNames = (string[])pvarSubwebs;
				strServiceRelUrls = (string[])pvarSubwebs;
				guidWebIds = Microsoft.SharePoint.Utilities.SPUtility.ConvertByteArrayToGuidArray(pvarSubwebIds);
				nLanguages = (int[])pvarLangs;
				strTitles = (string[])pvarTitles;
				strDescriptions = (string[])pvarDescriptions;
				strCreationTimes = (string[])pvarCreationTimes;
				strModifiedTimes = (string[])pvarModifiedTimes;
				bUserIsWebAdmins = (bool[])pvarUserIsWebAdmins;
				appInstanceIds = Microsoft.SharePoint.Utilities.SPUtility.ConvertByteArrayToGuidArray(pvarAppInstanceIds);
				nWebTemplates = ((pvarWebTemplates == null) ? null : ((int[])pvarWebTemplates));
				nProvisionConfigs = ((pvarProvisionConfigs == null) ? null : ((short[])pvarProvisionConfigs));
				nMeetingCounts = ((pvarMeetingCounts == null) ? null : ((short[])pvarMeetingCounts));
			}
			else
			{
				m_Web.Request.GetSubwebs(m_Web.Url, out pvarSubwebs, out pvarSubwebIds, out pvarLangs, out pvarTitles, out pvarAppInstanceIds);
				strNames = (string[])pvarSubwebs;
				strServiceRelUrls = (string[])pvarSubwebs;
				guidWebIds = Microsoft.SharePoint.Utilities.SPUtility.ConvertByteArrayToGuidArray(pvarSubwebIds);
				nLanguages = (int[])pvarLangs;
				strTitles = (string[])pvarTitles;
				appInstanceIds = Microsoft.SharePoint.Utilities.SPUtility.ConvertByteArrayToGuidArray(pvarAppInstanceIds);
				strDescriptions = null;
				strCreationTimes = null;
				strModifiedTimes = null;
				bUserIsWebAdmins = null;
				nWebTemplates = null;
				nProvisionConfigs = null;
				nMeetingCounts = null;
			}
		}

		public string GetSubWebTemplateName(int templateID, uint language)
		{
			string result = null;
			if (!string.IsNullOrWhiteSpace(m_Web.Url))
			{
				result = m_Web.Request.WebTemplateNameFromWebTemplateID(m_Web.Url, templateID, language);
			}
			return result;
		}

		public SPWeb OpenWeb(string name)
		{
			return m_Web.OpenWeb(name);
		}

		public SPWeb CreateWeb(string strWebUrl, string strTitle, string strDescription, uint nLCID, string strWebTemplate, bool bCreateUniqueSubweb, bool bConvertIfThere)
		{
			return m_Web.CreateWeb(strWebUrl, strTitle, strDescription, nLCID, strWebTemplate, bCreateUniqueSubweb, bConvertIfThere, Guid.Empty);
		}

		public SPWeb CreateWeb(string strWebUrl)
		{
			return m_Web.CreateWeb(strWebUrl);
		}

		public SPWeb CreateWeb(string strWebUrl, string strTitle, string strDescription, uint nLCID, string strWebTemplate, bool bCreateUniqueSubweb, bool bConvertIfThere, Guid appInstanceId)
		{
			return m_Web.CreateWeb(strWebUrl, strTitle, strDescription, nLCID, strWebTemplate, bCreateUniqueSubweb, bConvertIfThere, appInstanceId);
		}
	}

	private enum UriScheme
	{
		Unknown,
		ServerRelative,
		Http,
		Https
	}

	internal enum AncestorColumn
	{
		Id,
		Nav,
		Url,
		Title
	}

	/// <summary>Specifies settings for anonymous access to a Web site.</summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public enum WebAnonymousState
	{
		/// <summary>Specifies that anonymous users have no access to a Web site.</summary>
		Disabled,
		/// <summary>Specifies that anonymous users can access lists and libraries if the lists and libraries allow anonymous access.</summary>
		Enabled,
		/// <summary>Specifies that anonymous users can access the entire Web site. This setting means that the value of the <see cref="P:Microsoft.SharePoint.SPWeb.AnonymousPermMask64" /> property depends on the permission mask for the Limited Access role.</summary>
		On
	}

	internal const string CustomizedCssFilesSeparator = ";#";

	private const int GuidByteCount = 32;

	private const string ExportedLanguageResourceName = "ExportedLanguage";

	private const string ElementData = "data";

	private const string AttributeName = "name";

	private const string ElementValue = "value";

	private const string ElementComment = "comment";

	private const string CommentSingleLineOfText = "Single line of text";

	private const string CommentMultipleLinesOfText = "Multiple lines of text";

	private const string ResourceFileHeader = "<!-- \r\n    Microsoft ResX Schema \r\n    \r\n    Version 2.0\r\n    \r\n    The primary goals of this format is to allow a simple XML format \r\n    that is mostly human readable. The generation and parsing of the \r\n    various data types are done through the TypeConverter classes \r\n    associated with the data types.\r\n    \r\n    Example:\r\n    \r\n    ... ado.net/XML headers & schema ...\r\n    <resheader name=\"resmimetype\">text/microsoft-resx</resheader>\r\n    <resheader name=\"version\">2.0</resheader>\r\n    <resheader name=\"reader\">System.Resources.ResXResourceReader, System.Windows.Forms, ...</resheader>\r\n    <resheader name=\"writer\">System.Resources.ResXResourceWriter, System.Windows.Forms, ...</resheader>\r\n    <data name=\"Name1\"><value>this is my long string</value><comment>this is a comment</comment></data>\r\n    <data name=\"Color1\" type=\"System.Drawing.Color, System.Drawing\">Blue</data>\r\n    <data name=\"Bitmap1\" mimetype=\"application/x-microsoft.net.object.binary.base64\">\r\n        <value>[base64 mime encoded serialized .NET Framework object]</value>\r\n    </data>\r\n    <data name=\"Icon1\" type=\"System.Drawing.Icon, System.Drawing\" mimetype=\"application/x-microsoft.net.object.bytearray.base64\">\r\n        <value>[base64 mime encoded string representing a byte array form of the .NET Framework object]</value>\r\n        <comment>This is a comment</comment>\r\n    </data>\r\n                \r\n    There are any number of \"resheader\" rows that contain simple \r\n    name/value pairs.\r\n    \r\n    Each data row contains a name, and value. The row also contains a \r\n    type or mimetype. Type corresponds to a .NET class that support \r\n    text/value conversion through the TypeConverter architecture. \r\n    Classes that don't support this are serialized and stored with the \r\n    mimetype set.\r\n    \r\n    The mimetype is used for serialized objects, and tells the \r\n    ResXResourceReader how to depersist the object. This is currently not \r\n    extensible. For a given mimetype the value must be set accordingly:\r\n    \r\n    Note - application/x-microsoft.net.object.binary.base64 is the format \r\n    that the ResXResourceWriter will generate, however the reader can \r\n    read any of the formats listed below.\r\n    \r\n    mimetype: application/x-microsoft.net.object.binary.base64\r\n    value   : The object must be serialized with \r\n            : System.Runtime.Serialization.Formatters.Binary.BinaryFormatter\r\n            : and then encoded with base64 encoding.\r\n    \r\n    mimetype: application/x-microsoft.net.object.soap.base64\r\n    value   : The object must be serialized with \r\n            : System.Runtime.Serialization.Formatters.Soap.SoapFormatter\r\n            : and then encoded with base64 encoding.\r\n\r\n    mimetype: application/x-microsoft.net.object.bytearray.base64\r\n    value   : The object must be serialized into a byte array \r\n            : using a System.ComponentModel.TypeConverter\r\n            : and then encoded with base64 encoding.\r\n    -->\r\n  <xsd:schema id=\"root\" xmlns=\"\" xmlns:xsd=\"http://www.w3.org/2001/XMLSchema\" xmlns:msdata=\"urn:schemas-microsoft-com:xml-msdata\">\r\n    <xsd:import namespace=\"http://www.w3.org/XML/1998/namespace\" />\r\n    <xsd:element name=\"root\" msdata:IsDataSet=\"true\">\r\n      <xsd:complexType>\r\n        <xsd:choice maxOccurs=\"unbounded\">\r\n          <xsd:element name=\"metadata\">\r\n            <xsd:complexType>\r\n              <xsd:sequence>\r\n                <xsd:element name=\"value\" type=\"xsd:string\" minOccurs=\"0\" />\r\n              </xsd:sequence>\r\n              <xsd:attribute name=\"name\" use=\"required\" type=\"xsd:string\" />\r\n              <xsd:attribute name=\"type\" type=\"xsd:string\" />\r\n              <xsd:attribute name=\"mimetype\" type=\"xsd:string\" />\r\n              <xsd:attribute ref=\"xml:space\" />\r\n            </xsd:complexType>\r\n          </xsd:element>\r\n          <xsd:element name=\"assembly\">\r\n            <xsd:complexType>\r\n              <xsd:attribute name=\"alias\" type=\"xsd:string\" />\r\n              <xsd:attribute name=\"name\" type=\"xsd:string\" />\r\n            </xsd:complexType>\r\n          </xsd:element>\r\n          <xsd:element name=\"data\">\r\n            <xsd:complexType>\r\n              <xsd:sequence>\r\n                <xsd:element name=\"value\" type=\"xsd:string\" minOccurs=\"0\" msdata:Ordinal=\"1\" />\r\n                <xsd:element name=\"comment\" type=\"xsd:string\" minOccurs=\"0\" msdata:Ordinal=\"2\" />\r\n              </xsd:sequence>\r\n              <xsd:attribute name=\"name\" type=\"xsd:string\" use=\"required\" msdata:Ordinal=\"1\" />\r\n              <xsd:attribute name=\"type\" type=\"xsd:string\" msdata:Ordinal=\"3\" />\r\n              <xsd:attribute name=\"mimetype\" type=\"xsd:string\" msdata:Ordinal=\"4\" />\r\n              <xsd:attribute ref=\"xml:space\" />\r\n            </xsd:complexType>\r\n          </xsd:element>\r\n          <xsd:element name=\"resheader\">\r\n            <xsd:complexType>\r\n              <xsd:sequence>\r\n                <xsd:element name=\"value\" type=\"xsd:string\" minOccurs=\"0\" msdata:Ordinal=\"1\" />\r\n              </xsd:sequence>\r\n              <xsd:attribute name=\"name\" type=\"xsd:string\" use=\"required\" />\r\n            </xsd:complexType>\r\n          </xsd:element>\r\n        </xsd:choice>\r\n      </xsd:complexType>\r\n    </xsd:element>\r\n  </xsd:schema>\r\n  <resheader name=\"resmimetype\">\r\n    <value>text/microsoft-resx</value>\r\n  </resheader>\r\n  <resheader name=\"version\">\r\n    <value>2.0</value>\r\n  </resheader>\r\n  <resheader name=\"reader\">\r\n    <value>System.Resources.ResXResourceReader, System.Windows.Forms, Version=2.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089</value>\r\n  </resheader>\r\n  <resheader name=\"writer\">\r\n    <value>System.Resources.ResXResourceWriter, System.Windows.Forms, Version=2.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089</value>\r\n  </resheader>";

	private const string propertyKeyAvailableWebTemplates = "__WebTemplates";

	private const string rootWebTemplatesNodeName = "webtemplates";

	private const string lcidNodeName = "lcid";

	private const string lcidNodeIdAttribute = "id";

	private const string webTemplateNodeName = "webtemplate";

	private const string webTemplateNodeNameAttribute = "name";

	private const string crossLanguageLcidNodeId = "all";

	private const string cssFileCacheKey = "vti_mastercssfilecache";

	private const int PortalAncestorIndex = -2;

	private const string PortalNodeId = "Portal";

	private bool m_bRarePropsInited;

	private SPSite m_Site;

	private SPWeb m_ParentWeb;

	private bool m_bParentWebInited;

	private SPListCollection m_Lists;

	private SPAppTileCollection m_AppTiles;

	private string m_strTitle;

	private string m_strDescription;

	private string m_strTitleResourceId;

	private string m_strDescriptionResourceId;

	private string m_strRequestAccessEmail;

	private Guid m_guidId;

	private uint m_AuthorID;

	private string m_strTheme;

	private string m_strThemeCSSUrl;

	private string m_strThemedCssFolderUrl;

	private string m_strAlternateCSSUrl;

	private string m_strCustomizedCssFileList;

	private string m_strCustomJSUrl;

	private string m_strAlternateHeaderUrl;

	private string m_strMasterUrl;

	private bool m_masterUrlChanged;

	private string m_strCustomMasterUrl;

	private string m_strSiteLogoUrl;

	private string m_strSiteLogoDescription;

	private string m_strWelcomePage;

	private int m_uiVersion = -1;

	private short m_clientTag;

	private uint m_nLanguage;

	private CultureInfo m_LanguageCulture;

	private CultureInfo m_Locale;

	private int m_lcid;

	private int m_CurrencyLocaleID;

	private SPRegionalSettings m_spRegionalSettings;

	private short m_nMeetingCount = -2;

	private SPMeeting m_MeetingInformation;

	private int m_lFlags = -1;

	private int m_lDontIgnoreFlagsMask;

	private bool m_bPortalMember;

	private TriState m_tHasExternalSecurityProvider = TriState.NA;

	private string m_strExternalSecurityProviderSetting;

	private string m_strWebTemplate;

	private int m_nWebTemplateId = -1;

	private short? m_nProvisionConfig;

	private short? m_siteClientTag;

	private string m_siteClientTagStr;

	private bool m_HasUniquePerm;

	private bool m_UserIsSiteAdmin;

	private bool m_UserIsSiteAuditor;

	private TriState m_tUserIsWebAdmin = TriState.NA;

	private string m_strDefaultUrl;

	private bool m_bExactWebUrl;

	private string m_Url;

	private string m_appWebUrl;

	private string m_nonAppHostHeaderUrl;

	private string m_strServerRelativeUrl;

	private bool m_bSvrUrlChanged;

	private string m_strName;

	private bool m_bNameChanged;

	private bool m_bInited;

	private bool m_bPublicPropertiesInited;

	private bool m_bSetThreadCultureAfterInit;

	private SPRequest m_Request;

	private bool m_RequestOwnedByThisWeb;

	private SPContext m_Context;

	private bool m_closed;

	private Guid m_RequestId;

	private object m_PropertyArray;

	private Hashtable m_htProperties;

	private ISet<string> m_indexedPropertyKeys;

	private SPPropertyBag m_PropertyBag;

	private SPModuleCollection m_modules;

	private object[,] m_LocaleInfoObj;

	private Guid m_guidScopeId = Guid.Empty;

	private SPAlertCollection m_Alerts;

	private SPListTemplateCollection m_ListTemplates;

	private SPUser m_CurrentUser;

	private uint m_webVersion;

	private SPWebPartManager _webPartManager;

	private bool m_bPortalSettingsInited;

	private string m_strPortalUrl;

	private string m_strPortalName;

	private bool m_bPortalSubInited;

	private string m_strPortalSubUrl;

	private SPWebCollection m_Webs;

	private SPWebInformationCollection m_webInformations;

	private SPFeatureCollection m_Features;

	private SPUserCustomActionCollection m_UserCustomActions;

	private SPWorkflowTemplateCollection m_workflowTemplates;

	private SPWorkflowAssociationCollection m_workflowAssociations;

	private SPWorkflowCollection m_workflows;

	private bool m_bIgnoreLock;

	private WebPartConfiguration m_vsWPInfo;

	private static object s_InternalSyncObject;

	private ListDocsFlags m_ListDocsFlags;

	private SPNavigation m_Navigation;

	private SPCachedNavigation m_CachedNavigation;

	private Guid m_guidUserInfoListId;

	private SPFieldCollection m_flds;

	private SPFieldCollection m_fldsAll;

	private SPFieldTypeDefinitionCollection m_fldTypeCollection;

	private SPFieldTypeDefinitionCollection m_fldTypeCollectionInternal;

	private Dictionary<string, string> m_minFldTypeCollection;

	private bool m_bExtendedProperties;

	private DateTime m_TimeCreated;

	private DateTime m_TimeLastModified;

	private SPListCollection m_catalogs;

	private bool m_bUpdateTimeCreated;

	private bool m_bUpdateTimeLastModified;

	private Guid m_guidParentWebId = Guid.Empty;

	private Guid m_guidNavParentWebId = Guid.Empty;

	private HybridDictionary m_hdPinned;

	private SPAudit m_Audit;

	private SPLocalizationCollection m_locsFlds;

	private string m_strCtoFolderUrl;

	private string m_strContentTypeOrder;

	private SPList m_listWiki;

	private static string s_true = "true";

	private static string s_false = "false";

	private static string s_NoCrawl = "NoCrawl";

	private static string s_SaveSiteAsTemplateEnabled = "SaveSiteAsTemplateEnabled";

	private SPUserResourceCollection m_resources;

	private SPUserResourceCollection m_navParentResources;

	private SPUserResource m_TitleResource;

	private SPUserResource m_DescriptionResource;

	private bool m_bIsDirty;

	private bool m_bThemedCSSFolderUrlChanged;

	private bool m_bOverwriteMUICultures;

	private bool m_bMUIEnabled;

	private string m_strAlternateMUICultures;

	private Guid? m_appInstanceId;

	private Uri m_remoteAppUrl;

	private string m_remoteAppUrlString;

	private string m_oauthAppId;

	private string m_appDatabaseName;

	private Guid m_appDatabaseServerReferenceId;

	private string m_appDatabaseTargetApplicationId;

	private string m_appDatabaseLastAccessedDate;

	private SPAppDatabaseStorageState m_appDatabaseStorageState;

	private string m_appWebDomainId;

	private SPSiteSubscriptionCache m_SubscriptionCache;

	private Dictionary<int, CultureInfo> m_lcidCIMap;

	private SPWebFeatureDefinitionProvider m_WebFeatureDefinitionProvider;

	private SPUserSolutionCollection m_WebSolutions;

	private ExternalSubscriptionStore externalSubscriptions;

	private TriState m_triThemedCssFolderUrlAllowed = TriState.NA;

	private SPPropertyValues m_allProps;

	private Dictionary<string, object> m_webData;

	internal static string[] StringPropertyCopyToInheritWeb = new string[4] { "vti_associategroups", "vti_associatemembergroup", "vti_associateownergroup", "vti_associatevisitorgroup" };

	private SPEventReceiverDefinitionCollection m_eventReceivers;

	private SPContentTypeCollection m_cts;

	private SPContentTypeCollection m_ctsAll;

	private string m_masterCssFile;

	private bool m_masterCssUrlInited;

	private SPThemeInfo m_ThemeInfo;

	private object[,] m_rgAncestors;

	private bool m_bAncestorsInit;

	private int m_ixCachedAncestor = -1;

	private string m_strCachedAncestorId;

	private string m_strWebId;

	private SPUserCollection m_AllUsers;

	private SPUserCollection m_SiteUsers;

	private SPGroupCollection m_SiteGroups;

	private SPUserCollection m_SiteAdmins;

	private SPRoleDefinitionCollection m_RoleDefs;

	private SPSecurableObjectImpl m_SecurableObjectImpl;

	private SPBasePermissions m_AnonymousMask;

	private SPWeb m_FirstUniqueAncestorWeb;

	private bool m_bFirstUniqueAncestorWebInited;

	private SPReusableAcl m_acl;

	private SPListCollection m_userInfoLists;

	private string m_siteUserAccountDirectoryPath;

	private bool m_bFetchedEffectivePermMask;

	private SPBasePermissions m_EffectivePermMask;

	private List<SPGroup> m_associatedGroupList;

	private SPGroup m_ownerGroup;

	private SPGroup m_memberGroup;

	private SPGroup m_visitorGroup;

	private bool m_associatedGroupInited;

	/// <summary>Gets an object that represents the data retrieval service settings for the deployment of Windows SharePoint Services.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPDataRetrievalServicesSettings" /> object that represents the settings.</returns>
	[Obsolete("DataRetrievalServicesSettings is obsolete.")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPDataRetrievalServicesSettings DataRetrievalServicesSettings => new SPDataRetrievalServicesSettings(this);

	/// <summary>Gets the collection of all lists that are contained in the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListCollection" /> object that represents the lists.</returns>
	public SPListCollection Lists
	{
		get
		{
			if (m_Lists == null)
			{
				m_Lists = new SPListCollection(this);
			}
			return m_Lists;
		}
	}

	[ClientCallable(Name = "Lists")]
	internal SPListCollection Lists_Client
	{
		get
		{
			if (m_Lists == null)
			{
				m_Lists = new SPListCollection(this);
				m_Lists.IncludeRootFolder = true;
			}
			return m_Lists;
		}
	}

	[ClientCallableProperty(Name = "AppTiles")]
	internal SPAppTileCollection AppTiles
	{
		get
		{
			if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.TouchAppTeamSiteMode))
			{
				if (m_AppTiles == null)
				{
					m_AppTiles = new SPAppTileCollection(this);
				}
				return m_AppTiles;
			}
			ULS.SendTraceTag(5269151u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "The TouchAppTeamSiteMode flight is not enabled - throwing exception accordingly.");
			throw new NotImplementedException();
		}
	}

	/// <summary>Gets the root folder for the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFolder" /> object that represents the root folder.</returns>
	[ClientCallable]
	public SPFolder RootFolder => new SPFolder(this, "");

	/// <summary>Gets a Boolean value that indicates whether the Web site exists.</summary>
	/// <returns>true if the site exists; otherwise, false.</returns>
	public bool Exists
	{
		get
		{
			bool flag = false;
			try
			{
				InitWebPublic();
				return true;
			}
			catch (FileNotFoundException)
			{
				return false;
			}
		}
	}

	/// <summary>Gets the collection of all files in the root directory of the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFileCollection" /> object that represents the files.</returns>
	public SPFileCollection Files => RootFolder.Files;

	/// <summary>Gets the collection of all first-level folders in the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFolderCollection" /> object that represents the folders.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public SPFolderCollection Folders => RootFolder.SubFolders;

	/// <summary>Gets the collection of modules that are used on the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPModuleCollection" /> object that represents the modules.</returns>
	public SPModuleCollection Modules
	{
		get
		{
			if (m_modules != null)
			{
				return m_modules;
			}
			try
			{
				Request.GetModules(Url, out var pvarNames, out var pvarUrls, out var pvarEnabled);
				string[] array = (string[])pvarNames;
				string[] array2 = (string[])pvarUrls;
				bool[] array3 = (bool[])pvarEnabled;
				int num = array.Length;
				SPModule[] array4 = new SPModule[num];
				for (int i = 0; i < num; i++)
				{
					array4[i] = new SPModule(this, array[i], array2[i], array3[i]);
				}
				return m_modules = new SPModuleCollection(this, array4);
			}
			catch (Exception)
			{
				return m_modules = new SPModuleCollection(this, null);
			}
		}
	}

	/// <summary>Gets a Web site collection object that represents all Web sites immediately beneath the Web site, excluding children of those Web sites.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWebCollection" /> object that represents the child Web sites.</returns>
	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public SPWebCollection Webs
	{
		get
		{
			if (m_Webs == null)
			{
				m_Webs = new SPWebCollection(new SPWebCollectionProvider(this), m_guidId);
			}
			return m_Webs;
		}
	}

	[ClientCallable(Name = "WebInfos", ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	internal SPWebInformationCollection Webs_Client
	{
		get
		{
			if (m_webInformations == null)
			{
				SPWebCollection subwebsForCurrentUser = GetSubwebsForCurrentUser();
				m_webInformations = new SPWebInformationCollection(subwebsForCurrentUser);
				foreach (SPWeb item in subwebsForCurrentUser)
				{
					using (item)
					{
						SPWebInformation wi = new SPWebInformation(item.Created, item.Description, item.ID, item.Language, item.LastItemModifiedDate, item.Title, item.WebTemplateId, item.ServerRelativeUrl, item.WebTemplate, item.Configuration);
						m_webInformations.Add(wi);
					}
				}
			}
			return m_webInformations;
		}
	}

	/// <summary>Gets the collection of Features that are currently activated in the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFeatureCollection" /> object that represents the Features.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public SPFeatureCollection Features
	{
		get
		{
			if (m_Features == null)
			{
				SPFeatureCollection features = new SPFeatureCollection(this);
				m_Features = features;
			}
			return m_Features;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPFeatureDefinitionCollection FeatureDefinitions
	{
		get
		{
			if (null == m_WebFeatureDefinitionProvider)
			{
				m_WebFeatureDefinitionProvider = new SPWebFeatureDefinitionProvider(this);
			}
			return m_WebFeatureDefinitionProvider.FeatureDefinitions;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPUserSolutionCollection Solutions
	{
		get
		{
			if (m_WebSolutions == null)
			{
				m_WebSolutions = new SPUserSolutionCollection(this);
			}
			return m_WebSolutions;
		}
	}

	/// <summary>Gets the collection of workflow templates of the Web site. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWorkflowTemplateCollection" /> object that represents the workflow templates.</returns>
	[ClientCallable]
	public SPWorkflowTemplateCollection WorkflowTemplates
	{
		get
		{
			if (m_workflowTemplates == null)
			{
				m_workflowTemplates = new SPWorkflowTemplateCollection(this);
				SPWorkflowManager.RegisterFeatureTemplates(m_workflowTemplates, this);
				SPWorkflowManager.RegisterNoCodeTemplates(m_workflowTemplates, this);
			}
			return m_workflowTemplates;
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Workflow.SPWorkflowAssociationCollection" />.</returns>
	[ClientCallable]
	public SPWorkflowAssociationCollection WorkflowAssociations
	{
		get
		{
			if (m_workflowAssociations == null)
			{
				EnsureWorkflowInformation();
			}
			return m_workflowAssociations;
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Workflow.SPWorkflowCollection" />.</returns>
	public SPWorkflowCollection Workflows
	{
		get
		{
			if (m_workflows == null)
			{
				EnsureWorkflowInformation();
			}
			return m_workflows;
		}
	}

	/// <summary>Gets the URL of the public folder that is used for e-mail attachments in document libraries.</summary>
	/// <returns>A string that contains the URL, including the public folder server and root path, for example, "http://myexchange/public/".</returns>
	[Obsolete("E-Mail Inserts have been removed from WSS V3.")]
	public string PublicFolderRootUrl => string.Empty;

	/// <summary>Gets a Boolean value that indicates whether document libraries on the virtual server can accept e-mail attachments from public folders.</summary>
	/// <returns>true if e-mail attachments can be accepted in document libraries; otherwise, false.</returns>
	[Obsolete("E-Mail Inserts have been removed from WSS V3.")]
	public bool EmailInsertsEnabled => false;

	/// <summary>Gets a Boolean value that indicates whether Windows SharePoint Services 2.0 event handlers can be used on the site.</summary>
	/// <returns>true if Windows SharePoint Services 2.0 event handlers are enabled; otherwise, false. This value does not correspond to Windows SharePoint Services 3.0 events.</returns>
	[Obsolete("Use V3 style events")]
	public bool EventHandlersEnabled => Site.WebApplication.EventHandlersEnabled;

	/// <summary>Gets the collection of alerts for the site or subsite.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPAlertCollection" /> object that represents the alerts.</returns>
	public SPAlertCollection Alerts
	{
		get
		{
			if (m_Alerts == null)
			{
				m_Alerts = new SPAlertCollection(m_Site, this, null);
			}
			return m_Alerts;
		}
	}

	internal SPAlertCollection AlertsForCurrentUser => new SPAlertCollection(Site, this, CurrentUser);

	/// <summary>Gets the collection of all list definitions and list templates that are available for creating lists on the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListTemplateCollection" /> object that represents all the list definitions and list templates that are available for creating lists. </returns>
	[ClientCallable]
	public SPListTemplateCollection ListTemplates
	{
		get
		{
			if (m_ListTemplates == null)
			{
				m_ListTemplates = new SPListTemplateCollection(this);
			}
			return m_ListTemplates;
		}
	}

	/// <summary>Gets the collection of view styles for the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPViewStyleCollection" /> object that represents the view styles.</returns>
	public SPViewStyleCollection ViewStyles
	{
		get
		{
			InitWeb();
			return new SPViewStyleCollection(this);
		}
	}

	/// <summary>Gets the collection of document templates that are used on the site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPDocTemplateCollection" /> object that represents the document templates.</returns>
	public SPDocTemplateCollection DocTemplates => new SPDocTemplateCollection(this);

	/// <summary>Gets or sets a Boolean value that specifies whether supporting folders for files or folders in the site are included in enumerations of files or folders.</summary>
	/// <returns>true if supporting files are included in enumerations of files and folders.</returns>
	public bool IncludeSupportingFolders
	{
		get
		{
			return (m_ListDocsFlags & ListDocsFlags.ListDocsFlags_Thickets) != 0;
		}
		set
		{
			if (value)
			{
				m_ListDocsFlags |= ListDocsFlags.ListDocsFlags_Thickets;
			}
			else
			{
				m_ListDocsFlags &= (ListDocsFlags)(-8193);
			}
		}
	}

	internal bool ReadCtResourceFolder
	{
		get
		{
			return (m_ListDocsFlags & ListDocsFlags.ListDocsFlags_ReadCtResourceFolder) != 0;
		}
		set
		{
			if (value)
			{
				m_ListDocsFlags |= ListDocsFlags.ListDocsFlags_ReadCtResourceFolder;
			}
			else
			{
				m_ListDocsFlags &= (ListDocsFlags)(-131073);
			}
		}
	}

	public bool IncludeStorageMetrics
	{
		get
		{
			return (m_ListDocsFlags & ListDocsFlags.ListDocsFlags_StorageMetrics) != 0;
		}
		set
		{
			if (value)
			{
				m_ListDocsFlags |= ListDocsFlags.ListDocsFlags_StorageMetrics;
			}
			else
			{
				m_ListDocsFlags &= (ListDocsFlags)(-524289);
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether searching is enabled for the Web site. </summary>
	/// <returns>true if searching is not enabled; otherwise, false.</returns>
	public bool NoCrawl
	{
		get
		{
			if (!(AllProperties[s_NoCrawl] is string text) || !(text.ToLower(CultureInfo.InvariantCulture) == s_true))
			{
				return false;
			}
			return true;
		}
		set
		{
			if (value)
			{
				AllProperties[s_NoCrawl] = s_true;
			}
			else
			{
				AllProperties[s_NoCrawl] = s_false;
			}
		}
	}

	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	public bool SaveSiteAsTemplateEnabled
	{
		get
		{
			if (AllProperties[s_SaveSiteAsTemplateEnabled] is string text)
			{
				if (text.ToLower(CultureInfo.InvariantCulture) == s_true)
				{
					return true;
				}
				return false;
			}
			return true;
		}
		set
		{
			if (value)
			{
				AllProperties[s_SaveSiteAsTemplateEnabled] = s_true;
			}
			else
			{
				AllProperties[s_SaveSiteAsTemplateEnabled] = s_false;
			}
		}
	}

	internal int SearchVersion
	{
		get
		{
			object obj = AllProperties["vti_searchversion"];
			return (obj is int) ? ((int)obj) : 0;
		}
		set
		{
			string text = Guid.Empty.ToString();
			if (Site != null && Site.SiteSubscription != null)
			{
				text = Site.SiteSubscription.Id.Id.ToString();
			}
			AllProperties["vti_searchversion"] = value;
			ULS.SendTraceTag(8155218u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Re-index of Site {0} requested, TenantId: {1}.", Url, text);
		}
	}

	/// <summary>Gets the current user of the site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents the current user</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public SPUser CurrentUser
	{
		get
		{
			InitWebPublic();
			return m_CurrentUser;
		}
	}

	internal int CurrentSiteAppPrincipalId
	{
		get
		{
			InitWebPublic();
			if (Site.AppPrincipalToken != null && Site.AppPrincipalToken.SiteIdAppPrincipalIdDictionary.TryGetValue(Site.ID, out var value))
			{
				return value;
			}
			return 0;
		}
	}

	internal uint WebVersion => m_webVersion;

	/// <summary>Gets or sets the name of the Web site.</summary>
	/// <returns>A string that contains the name.</returns>
	public string Name
	{
		get
		{
			if (m_strName != null)
			{
				return m_strName;
			}
			InitWeb();
			string parentWebUrl = Request.GetParentWebUrl(Url);
			if (parentWebUrl == null)
			{
				m_strName = "";
			}
			else
			{
				m_strName = Microsoft.SharePoint.Utilities.SPUtility.ConvertToServiceRelUrl(ServerRelativeUrl, parentWebUrl);
			}
			return m_strName;
		}
		set
		{
			InitWeb();
			string text = value;
			SPGlobal.ValidateWebName(text, bAcceptLeadingTrailingSlash: false);
			if ((text = text.Trim()) == string.Empty)
			{
				throw new SPException(SPResource.GetString("CannotRenameWebToEmpty"));
			}
			if (!SPUtilityInternal.StsEndsWith(ServerRelativeUrl, "/" + text))
			{
				m_strName = text;
				m_bNameChanged = true;
			}
		}
	}

	internal SPWebPartManager WebPartManager
	{
		get
		{
			return _webPartManager;
		}
		set
		{
			_webPartManager = value;
		}
	}

	internal bool AllowP2P => Site.WebApplication.AllowPartToPartCommunication;

	[SubsetCallableIncludeInternalMember]
	internal bool AllowContributorsToEditScriptableParts => Site.WebApplication.AllowContributorsToEditScriptableParts;

	internal bool AllowGlobalCatalog => Site.WebApplication.AllowAccessToWebPartCatalog;

	internal bool HasRequest => m_Request != null;

	internal SPRequest Request
	{
		get
		{
			Site.CheckImpersonationState();
			EnsureSPRequest();
			return m_Request;
		}
	}

	internal SPContext Context
	{
		get
		{
			return m_Context;
		}
		set
		{
			m_Context = value;
		}
	}

	internal bool IsClosed => m_closed;

	internal bool IsOwnedByWebPartManager { get; set; }

	internal SPLocalizationCollection FieldLocalizations
	{
		get
		{
			if (m_locsFlds == null)
			{
				m_locsFlds = GetFieldLocalizations(LanguageCulture);
			}
			return m_locsFlds;
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPUserResource" />.</returns>
	[ClientCallable]
	public SPUserResource TitleResource
	{
		get
		{
			if (m_TitleResource == null)
			{
				InitWeb();
				bool isDataFetched = false;
				if (CultureInfo.CurrentUICulture.LCID != UICulture.LCID && !m_strTitleResourceId.StartsWith("$Resources", StringComparison.Ordinal))
				{
					m_TitleResource = UserResources["_WebTitle"];
					isDataFetched = true;
				}
				if (m_TitleResource == null)
				{
					m_TitleResource = new SPUserResource("_WebTitle", m_strTitle, SPResourceType.SingleLine, this, m_strTitleResourceId, UICulture, isDataFetched);
				}
				m_TitleResource.Class = SPResourceCategory.WebTitle;
			}
			return m_TitleResource;
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPUserResource" />.</returns>
	[ClientCallable]
	public SPUserResource DescriptionResource
	{
		get
		{
			if (m_DescriptionResource == null)
			{
				InitWeb();
				bool isDataFetched = false;
				if (CultureInfo.CurrentUICulture.LCID != UICulture.LCID && !m_strDescriptionResourceId.StartsWith("$Resources", StringComparison.Ordinal))
				{
					m_DescriptionResource = UserResources["_WebDescription"];
					isDataFetched = true;
				}
				if (m_DescriptionResource == null)
				{
					m_DescriptionResource = new SPUserResource("_WebDescription", m_strDescription, SPResourceType.MultiLine, this, m_strDescriptionResourceId, UICulture, isDataFetched);
				}
				m_DescriptionResource.Class = SPResourceCategory.WebDescription;
			}
			return m_DescriptionResource;
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPUserResourceCollection" />.</returns>
	public SPUserResourceCollection UserResources
	{
		get
		{
			if (m_resources == null)
			{
				m_resources = new SPUserResourceCollection(this);
			}
			return m_resources;
		}
	}

	internal SPUserResourceCollection NavParentUserResources
	{
		get
		{
			if (m_navParentResources == null)
			{
				m_navParentResources = new SPUserResourceCollection(NavParentWebId);
			}
			return m_navParentResources;
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	[ClientCallableProperty]
	public bool IsMultilingual
	{
		get
		{
			InitWebPublic();
			return m_bMUIEnabled;
		}
		set
		{
			InitWeb();
			if (value)
			{
				if (!string.IsNullOrEmpty(m_strCustomizedCssFileList))
				{
					Microsoft.SharePoint.Utilities.SPUtility.ThrowSPExceptionWithTraceTag(1719039543u, ULSCat.msoulscat_WSS_General, "MUIIncompatibleWithCustomCss");
				}
				if (!Site.GetWebTemplates(Language)[WebTemplate].SupportsMultilingualUI)
				{
					Microsoft.SharePoint.Utilities.SPUtility.ThrowSPExceptionWithTraceTag(1714893162u, ULSCat.msoulscat_WSS_General, "WebBasedOnTemplateThatDoesNotSupportMUI");
				}
			}
			m_bMUIEnabled = value;
			m_bIsDirty = true;
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	[ClientCallableProperty]
	public bool OverwriteTranslationsOnChange
	{
		get
		{
			InitWebPublic();
			return m_bOverwriteMUICultures;
		}
		set
		{
			InitWeb();
			m_bOverwriteMUICultures = value;
			m_bIsDirty = true;
		}
	}

	internal string AlternateUICultures
	{
		get
		{
			InitWebPublic();
			return m_strAlternateMUICultures;
		}
		set
		{
			SetAlternateUICultures(value, fClearLcidMap: true);
		}
	}

	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	internal IEnumerable<int> SupportedUILanguageIds
	{
		get
		{
			InitLcidCIMap();
			List<int> list = new List<int>(m_lcidCIMap.Count);
			foreach (CultureInfo value in m_lcidCIMap.Values)
			{
				list.Add(value.LCID);
			}
			return list;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.InterfaceType)]
	public IEnumerable<CultureInfo> SupportedUICultures
	{
		get
		{
			InitLcidCIMap();
			return m_lcidCIMap.Values;
		}
	}

	internal Collection<int> AlternateUILcids
	{
		get
		{
			Collection<int> collection = new Collection<int>();
			if (!string.IsNullOrEmpty(AlternateUICultures))
			{
				string[] array = AlternateUICultures.Split(';');
				for (int i = 0; i < array.Length; i++)
				{
					int item = Convert.ToInt32(array[i], CultureInfo.InvariantCulture);
					if (!collection.Contains(item))
					{
						collection.Add(item);
					}
				}
			}
			return collection;
		}
	}

	internal ExternalSubscriptionStore ExternalSubscriptions
	{
		get
		{
			if (externalSubscriptions == null)
			{
				externalSubscriptions = new ExternalSubscriptionStore(this);
			}
			return externalSubscriptions;
		}
	}

	internal bool HasLanguageSupport
	{
		get
		{
			bool result = false;
			try
			{
				string text = Request.LocalizeText("$Resources:core,Language", Language, null, fIsXml: false);
				result = text == Language.ToString(CultureInfo.InvariantCulture);
			}
			catch
			{
			}
			return result;
		}
	}

	/// <summary>Gets the parent site collection for the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the parent site.</returns>
	public SPSite Site => m_Site;

	[ClientCallableProperty(Name = "ParentWeb", ExcludeFromDefaultRetrieve = true)]
	internal SPWebInformation ParentWeb_Client
	{
		get
		{
			if (ParentWeb == null)
			{
				return null;
			}
			return new SPWebInformation(ParentWeb.Created, ParentWeb.Description, ParentWeb.ID, ParentWeb.Language, ParentWeb.LastItemModifiedDate, ParentWeb.Title, ParentWeb.WebTemplateId, ParentWeb.ServerRelativeUrl, ParentWeb.WebTemplate, ParentWeb.Configuration);
		}
	}

	/// <summary>Gets the parent Web site of the specified Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the parent Web site.</returns>
	public SPWeb ParentWeb
	{
		get
		{
			InitWeb();
			if (!m_bParentWebInited)
			{
				string parentWebUrl = Request.GetParentWebUrl(Url);
				if (parentWebUrl == null)
				{
					m_ParentWeb = null;
				}
				else
				{
					m_ParentWeb = Site.OpenWeb(parentWebUrl);
				}
				m_bParentWebInited = true;
			}
			return m_ParentWeb;
		}
	}

	internal string ParentWebUrl
	{
		get
		{
			InitWeb();
			string parentWebUrl = Request.GetParentWebUrl(Url);
			if (parentWebUrl != null)
			{
				return GetFullUrlFromUrl(parentWebUrl).ToString();
			}
			return null;
		}
	}

	/// <summary>Gets the name of the theme that is applied to the Web site.</summary>
	/// <returns>A string that contains the name of the theme.</returns>
	[Obsolete("This property applies to SharePoint 2007 theming and is no longer functional", false)]
	[SubsetCallableIncludeObsoleteMember]
	public string Theme => null;

	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true, Name = "ThemeData", RequiredRight = ResourceRight.None, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	internal string ThemeData
	{
		get
		{
			string result = null;
			SPBasePermissions permsAdded = SPBasePermissions.Open | SPBasePermissions.UseRemoteAPIs;
			using (new SPSecurity.GrantAdditionalPermissionsInScope(permsAdded))
			{
				SPTheme sPTheme = SPTheme.OpenRequestTheme(this, alreadyElevated: true);
				result = ((sPTheme == null) ? SPThemeInfo.DefaultTheme.ToJson(this) : sPTheme.ToJson(this));
			}
			return result;
		}
	}

	/// <summary>Gets the URL for the cascading style sheets file that is used in the theme for the Web site.</summary>
	/// <returns>A string that contains the URL.</returns>
	[Obsolete("This property applies to SharePoint 2007 theming and is no longer functional", false)]
	[SubsetCallableIncludeObsoleteMember]
	public string ThemeCssUrl => null;

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string ThemedCssFolderUrl
	{
		get
		{
			if (m_strThemedCssFolderUrl == null)
			{
				InitWebPublic();
			}
			if (m_triThemedCssFolderUrlAllowed == TriState.NA)
			{
				m_triThemedCssFolderUrlAllowed = (ThemedFilesAvailableForCurrentLocale(m_strThemedCssFolderUrl) ? TriState.True : TriState.False);
			}
			if (m_triThemedCssFolderUrlAllowed == TriState.False)
			{
				return null;
			}
			return m_strThemedCssFolderUrl;
		}
		set
		{
			InitWeb();
			if (!string.IsNullOrEmpty(value))
			{
				SPUtilityInternal.ValidateServerRelativeUrl(value);
			}
			m_strThemedCssFolderUrl = value;
			m_bIsDirty = true;
			m_bThemedCSSFolderUrlChanged = true;
			if (!string.IsNullOrEmpty(value))
			{
				SQM.DpIncrementOne(SQMDP.DATAID_THEMEAPPLIED);
			}
		}
	}

	internal string ThemeToken => string.Format(CultureInfo.InvariantCulture, "{0}:{1}:{2}:{3}", ServerRelativeUrl, ThemedCssFolderUrl, ClientTag, Microsoft.SharePoint.Utilities.SPUtility.SideBySideToken);

	/// <summary>Gets or sets the URL for an alternate cascading style sheet (CSS) to use in the Web site.</summary>
	/// <returns>A string that contains the URL for an alternate CSS file.</returns>
	[ClientCallable]
	public string AlternateCssUrl
	{
		get
		{
			InitWebPublic();
			if (string.IsNullOrEmpty(m_strAlternateCSSUrl))
			{
				return m_strAlternateCSSUrl;
			}
			return Microsoft.SharePoint.Utilities.SPUtility.GetLocalizedString(m_strAlternateCSSUrl, "core", (uint)CultureInfo.CurrentUICulture.LCID);
		}
		set
		{
			InitWeb();
			string text = value;
			if (text != null && string.Empty != text.Trim())
			{
				try
				{
					text = GetServerRelativeUrlFromUrl(text, includeQueryString: true, canonicalizeUrl: true);
				}
				catch
				{
				}
			}
			m_strAlternateCSSUrl = text;
			m_bIsDirty = true;
		}
	}

	internal string CustomizedCssFiles
	{
		get
		{
			InitWebPublic();
			return m_strCustomizedCssFileList;
		}
	}

	internal string CustomJSUrl
	{
		get
		{
			InitWebPublic();
			if (string.IsNullOrEmpty(m_strCustomJSUrl))
			{
				return m_strCustomJSUrl;
			}
			return Microsoft.SharePoint.Utilities.SPUtility.GetLocalizedString(m_strCustomJSUrl, "core", (uint)CultureInfo.CurrentUICulture.LCID);
		}
		set
		{
			InitWeb();
			m_strCustomJSUrl = value;
			m_bIsDirty = true;
		}
	}

	public string CustomJavaScriptFileUrl
	{
		get
		{
			return CustomJSUrl;
		}
		set
		{
			CustomJSUrl = value;
		}
	}

	/// <summary>Gets or sets the URL for an alternate .aspx page that will be used to render the top navigation area in Windows SharePoint Services pages.</summary>
	/// <returns>A string that contains the URL for the alternate page.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public string AlternateHeader
	{
		get
		{
			InitWebPublic();
			return m_strAlternateHeaderUrl;
		}
		set
		{
			InitWeb();
			m_strAlternateHeaderUrl = value;
			m_bIsDirty = true;
		}
	}

	/// <summary>Gets or sets the URL of the master page that is used for the Web site.</summary>
	/// <returns>A string that contains the URL of the master page.</returns>
	[ClientCallableProperty]
	public string MasterUrl
	{
		get
		{
			if (m_strMasterUrl == null)
			{
				InitWebPublic();
			}
			return m_strMasterUrl;
		}
		set
		{
			InitWeb();
			if (SPFarm.CheckFlag(ServerDebugFlags.EnableAdditionalMasterUrlLogging))
			{
				StackTrace stackTrace = new StackTrace(fNeedFileInfo: true);
				string text = stackTrace.ToString();
				ULS.SendTraceTag(6821329u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Callstack of SPWeb.set_MasterUrl: Url:{0} webTemplateStr:{1} webTemplateId:{2} oldvalue:{3} newvalue:{4} callstack:{5}", Url, (m_strWebTemplate == null) ? "null" : m_strWebTemplate, m_nWebTemplateId, (MasterUrl == null) ? "null" : MasterUrl, (value == null) ? "null" : value, (text == null) ? "null" : text);
			}
			ULS.SendTraceTag(1667641459u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Switching the master page of web url '{0}' from '{1}' to '{2}'", Url, MasterUrl, value);
			SPUtilityInternal.ValidateServerRelativeUrl(value);
			m_strMasterUrl = value;
			m_masterUrlChanged = true;
			m_bIsDirty = true;
		}
	}

	/// <summary>Gets or sets the URL for a custom master page file to apply to the Web site.</summary>
	/// <returns>A string that contains the URL of the custom master page.</returns>
	[ClientCallableProperty]
	public string CustomMasterUrl
	{
		get
		{
			if (m_strCustomMasterUrl == null)
			{
				InitWebPublic();
			}
			return m_strCustomMasterUrl;
		}
		set
		{
			InitWeb();
			if (SPFarm.CheckFlag(ServerDebugFlags.EnableAdditionalMasterUrlLogging))
			{
				StackTrace stackTrace = new StackTrace(fNeedFileInfo: true);
				string text = stackTrace.ToString();
				ULS.SendTraceTag(6821330u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Callstack of SPWeb.set_CustomMasterUrl: Url:{0} webTemplateStr:{1} webTemplateId:{2} oldvalue:{3} newvalue:{4} callstack:{5}", Url, (m_strWebTemplate == null) ? "null" : m_strWebTemplate, m_nWebTemplateId, (CustomMasterUrl == null) ? "null" : CustomMasterUrl, (value == null) ? "null" : value, (text == null) ? "null" : text);
			}
			ULS.SendTraceTag(1667641460u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Switching the custom master page of web url '{0}' from '{1}' to '{2}'", Url, CustomMasterUrl, value);
			SPUtilityInternal.ValidateServerRelativeUrl(value);
			m_strCustomMasterUrl = value;
			m_bIsDirty = true;
		}
	}

	/// <summary>Gets or sets the server-relative URL of the Web site logo.</summary>
	/// <returns>A string that contains the URL of the Web site logo.</returns>
	[ClientCallable]
	public string SiteLogoUrl
	{
		get
		{
			InitWebPublic();
			return m_strSiteLogoUrl;
		}
		set
		{
			InitWeb();
			m_strSiteLogoUrl = ((value == null) ? "" : value);
			m_bIsDirty = true;
		}
	}

	/// <summary>Gets or sets the description of the Web site logo.</summary>
	/// <returns>A string that contains the description of the logo.</returns>
	public string SiteLogoDescription
	{
		get
		{
			InitWebPublic();
			if (m_strSiteLogoDescription == null)
			{
				return "";
			}
			return m_strSiteLogoDescription;
		}
		set
		{
			InitWeb();
			m_strSiteLogoDescription = ((value == null) ? "" : value);
			m_bIsDirty = true;
		}
	}

	/// <summary>Gets or sets the description for the site.</summary>
	/// <returns>A string that contains the description of the site.</returns>
	[ClientCallable]
	public string Description
	{
		get
		{
			if (CultureInfo.CurrentUICulture.LCID == UICulture.LCID)
			{
				if (m_strDescription != null)
				{
					return m_strDescription;
				}
				InitWeb();
				return m_strDescription;
			}
			return DescriptionResource.Value;
		}
		set
		{
			InitWeb();
			if (!Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(Description, value))
			{
				DescriptionResource.Value = value;
			}
			if (CultureInfo.CurrentUICulture.LCID == UICulture.LCID)
			{
				m_strDescription = ((value == null) ? "" : value);
				m_bIsDirty = true;
			}
		}
	}

	internal string WelcomePage
	{
		get
		{
			InitWeb();
			return m_strWelcomePage;
		}
	}

	/// <summary>Gets or sets the e-mail address to which requests for access are sent.</summary>
	/// <returns>A string that contains the e-mail address to which requests for access are sent.</returns>
	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	public string RequestAccessEmail
	{
		get
		{
			CheckPermissions(SPBasePermissions.EnumeratePermissions);
			return GetRequestAccessEmail();
		}
		set
		{
			if (!Site.WebApplication.RequestAccessEnabled)
			{
				throw new NotSupportedException(SPResource.GetString("EmailServiceNotConfigured"));
			}
			if (SPWebService.ContentService.CreateActiveDirectoryAccounts)
			{
				throw new NotSupportedException(SPResource.GetString("RequestAccessNotAllowedOnVirtualServer"));
			}
			if (!HasUniqueRoleAssignments)
			{
				throw new SPException(SPResource.GetString("RequestAccessUniqueWebs"));
			}
			SPGlobal.FilterNullSize(value, 255, "RequestAccessEmail");
			Request.SetRequestAccessInfo(Url, null, 0u, bGrantRequestAccess: true, value.Trim());
		}
	}

	/// <summary>Gets a Boolean value that indicates whether request for access to the Web site is enabled.</summary>
	/// <returns>true if request for access is enabled; otherwise, false.</returns>
	public bool RequestAccessEnabled
	{
		get
		{
			if (!SPUtilityInternal.IsUserAuthenticated)
			{
				SPGlobal.HandleUnauthorizedAccessException(new UnauthorizedAccessException());
			}
			return !string.IsNullOrEmpty(GetRequestAccessEmail());
		}
	}

	public string SiteClientTag
	{
		get
		{
			EnsureSiteClientTag();
			if (string.IsNullOrEmpty(m_siteClientTagStr))
			{
				StringBuilder stringBuilder = new StringBuilder();
				stringBuilder.Append(m_siteClientTag);
				stringBuilder.Append("$$");
				stringBuilder.Append(Microsoft.SharePoint.Upgrade.SPUtility.CurrentBuildVersion);
				m_siteClientTagStr = stringBuilder.ToString();
			}
			return m_siteClientTagStr;
		}
	}

	/// <summary>Gets a date and time value that indicates when the site was created.</summary>
	/// <returns>A System.DateTime object that indicates when the site was created, specified in Coordinated Universal Time (UTC) format and not in system time or time zone settings in Windows SharePoint Services.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallableProperty(SetProperty = false)]
	public DateTime Created
	{
		get
		{
			if (m_TimeCreated == default(DateTime))
			{
				InitWebPublic();
			}
			return m_TimeCreated;
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			m_TimeCreated = value;
			m_bUpdateTimeCreated = true;
			m_bIsDirty = true;
		}
	}

	/// <summary>Gets the date and time that an item was last modified in the site.</summary>
	/// <returns>A System.DateTime object that indicates when an item was last modified.</returns>
	[ClientCallableProperty(SetProperty = false)]
	public DateTime LastItemModifiedDate
	{
		get
		{
			if (!m_bExtendedProperties)
			{
				FetchExtendedProperties();
			}
			return m_TimeLastModified;
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			m_TimeLastModified = value;
			m_bUpdateTimeLastModified = true;
			m_bIsDirty = true;
		}
	}

	[ClientCallable]
	public bool DocumentLibraryCalloutOfficeWebAppPreviewersDisabled => Site.WebApplication.DocumentLibraryCalloutOfficeWebAppPreviewersDisabled;

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	[ClientCallable]
	public bool RecycleBinEnabled => Site.WebApplication.RecycleBinEnabled;

	public bool RequireDynamicCanary
	{
		get
		{
			if (Site != null)
			{
				SPWebApplication webApplication = Site.WebApplication;
				if (webApplication != null)
				{
					return webApplication.RequireDynamicCanary(Site.Zone);
				}
			}
			return false;
		}
	}

	/// <summary>Gets or sets the title for the Web site.</summary>
	/// <returns>A string that contains the title.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 255)]
	[ClientCallable]
	public string Title
	{
		get
		{
			if (CultureInfo.CurrentUICulture.LCID == UICulture.LCID)
			{
				if (m_strTitle != null)
				{
					return m_strTitle;
				}
				InitWeb();
				return m_strTitle;
			}
			return TitleResource.Value;
		}
		set
		{
			InitWeb();
			if (!Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(Title, value))
			{
				TitleResource.Value = value;
			}
			if (CultureInfo.CurrentUICulture.LCID == UICulture.LCID)
			{
				m_strTitle = ((value == null) ? "" : value);
				m_bIsDirty = true;
			}
		}
	}

	/// <summary>Gets a user object that represents the user who created the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents the user who created the Web site.</returns>
	public SPUser Author
	{
		get
		{
			InitWeb();
			return SiteUsers.GetByID((int)m_AuthorID);
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			SetAuthor(value);
		}
	}

	/// <summary>Gets the absolute URL for the Web site.</summary>
	/// <returns>A string that contains the absolute URL.</returns>
	[ClientCallable]
	public string Url
	{
		get
		{
			if (IsAppWeb)
			{
				if (string.IsNullOrEmpty(m_appWebUrl))
				{
					m_appWebUrl = Site.BuildFullAppWebUrl(AppWebDomainId, ServerRelativeUrl);
				}
				return m_appWebUrl;
			}
			if (m_Url == null)
			{
				m_Url = Site.MakeFullUrl(ServerRelativeUrl);
			}
			return m_Url;
		}
	}

	public string NonHostHeaderUrl
	{
		get
		{
			if (m_nonAppHostHeaderUrl == null)
			{
				m_nonAppHostHeaderUrl = Site.MakeNonAppHostHeaderUrl(ServerRelativeUrl);
			}
			return m_nonAppHostHeaderUrl;
		}
	}

	/// <summary>Gets or sets the server-relative URL for the Web site.</summary>
	/// <returns>A string that contains the server-relative URL.</returns>
	[ClientCallableConstraint(FixedId = "illegalchars", Type = ClientCallableConstraintType.Custom, Value = "It MUST NOT contain any of the following characters: ([~\"#%&\\*:<>?\\\\{|}\\x7F])|(\\.\\.)|(//)|(^\\.)|(\\.$)|(^_)")]
	[ClientCallableConstraint(FixedId = "urlReserved", Type = ClientCallableConstraintType.Custom, Value = "It MUST NOT contain any of the reserved Urls.")]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string ServerRelativeUrl
	{
		get
		{
			if (m_strServerRelativeUrl != null)
			{
				return m_strServerRelativeUrl;
			}
			InitWebPublic();
			return m_strServerRelativeUrl;
		}
		set
		{
			InitWeb();
			string text = value;
			SPGlobal.ValidateWebName(text, bAcceptLeadingTrailingSlash: true);
			if ((text = text.Trim()) == string.Empty)
			{
				throw new SPException(SPResource.GetString("CannotRenameWebToEmpty"));
			}
			if (!SPUtilityInternal.StsCompareStrings(m_strServerRelativeUrl, text))
			{
				if (!Site.IsValidWebUrl(text))
				{
					throw new ArgumentException(SPResource.GetString("InvalidUrl", text));
				}
				m_strServerRelativeUrl = text;
				m_bSvrUrlChanged = true;
			}
		}
	}

	internal string DefaultUrl => m_strDefaultUrl;

	/// <summary>Gets a Boolean value that indicates whether the site is the top-level Web site of the site collection.</summary>
	/// <returns>true if the site is the top-level Web site; otherwise, false.</returns>
	public bool IsRootWeb => Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(ServerRelativeUrl, Site.ServerRelativeUrl);

	/// <summary>Gets the GUID for the site.</summary>
	/// <returns>A string that contains the GUID.</returns>
	[ClientCallable(Name = "Id")]
	public Guid ID
	{
		get
		{
			if (m_guidId != Guid.Empty)
			{
				return m_guidId;
			}
			InitWebPublic();
			return m_guidId;
		}
	}

	internal string CanonicalId => SPObjectFactory.GetWebCanonicalId(this);

	/// <summary>Gets property settings for the site, such as the version of Windows SharePoint Services and the language locale. Instead use the new <see cref="P:Microsoft.SharePoint.SPWeb.AllProperties" /> property to return the settings for a Web site, because Properties returns only a subset of these settings.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Utilities.SPPropertyBag" /> object that contains the property settings.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPPropertyBag Properties
	{
		get
		{
			if (m_PropertyBag == null)
			{
				m_PropertyBag = new SPPropertyBag(GetProperties, UpdateProperties);
			}
			return m_PropertyBag;
		}
	}

	/// <summary>Gets a hash table that contains metadata for the Web site.</summary>
	/// <returns>A System.Collections.Hashtable object that contains information such as shown in the following code sample: Copy Codevti_extenderversion  12.0.0.3528vti_approvallevels  Approved Denied Pending\ Reviewvti_associatevisitorgroup  4vti_categories  Business Competition Expense\ Report Goals/Objectives Ideas In\ Process Miscellaneous Planning Schedule Travel VIP Waitingvti_associatemembergroup  5vti_defaultlanguage  en-usvti_associateownergroup  3vti_associategroups  5;4;3vti_createdassociategroups  5;4;3</returns>
	public Hashtable AllProperties
	{
		get
		{
			if (m_htProperties == null)
			{
				if (m_PropertyArray == null)
				{
					m_PropertyArray = Request.GetWebMetainfo(Url);
				}
				m_htProperties = Microsoft.SharePoint.Utilities.SPUtility.HashtableFromArray(m_PropertyArray);
			}
			return m_htProperties;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public ISet<string> IndexedPropertyKeys
	{
		get
		{
			if (m_indexedPropertyKeys == null)
			{
				m_indexedPropertyKeys = SPUtilityInternal.GetIndexedPropertyKeys(AllProperties);
			}
			return m_indexedPropertyKeys;
		}
	}

	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallableProperty(Name = "AllProperties")]
	internal SPPropertyValues AllProperties_Client
	{
		get
		{
			if (m_allProps == null)
			{
				m_allProps = new SPWebPropertyValues(this);
			}
			return m_allProps;
		}
	}

	[ClientCallableProperty]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public Guid AppInstanceId
	{
		get
		{
			if (!m_appInstanceId.HasValue)
			{
				InitWebPublic();
			}
			return m_appInstanceId.Value;
		}
	}

	internal Uri RemoteAppUrl
	{
		get
		{
			InitWebPublic();
			if (null == m_remoteAppUrl && !string.IsNullOrEmpty(m_remoteAppUrlString))
			{
				m_remoteAppUrl = new Uri(m_remoteAppUrlString);
			}
			return m_remoteAppUrl;
		}
	}

	internal string OAuthAppId
	{
		get
		{
			InitWebPublic();
			return m_oauthAppId;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public string AppDatabaseName
	{
		get
		{
			InitWebPublic();
			return m_appDatabaseName;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public Guid AppDatabaseServerReferenceId
	{
		get
		{
			InitWebPublic();
			return m_appDatabaseServerReferenceId;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public string AppDatabaseTargetApplicationId
	{
		get
		{
			InitWebPublic();
			return m_appDatabaseTargetApplicationId;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public DateTime? AppDatabaseLastAccessedDate
	{
		get
		{
			InitWebPublic();
			if (!string.IsNullOrEmpty(m_appDatabaseLastAccessedDate))
			{
				return DateTime.Parse(m_appDatabaseLastAccessedDate, DateTimeFormatInfo.InvariantInfo);
			}
			return null;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPAppDatabaseStorageState AppDatabaseStorageState
	{
		get
		{
			InitWebPublic();
			return m_appDatabaseStorageState;
		}
	}

	/// <returns>This property always returns System.Web.Configuration.AuthenticationMode.Windows.</returns>
	[Obsolete("this property always returns System.Web.Configuration.AuthenticationMode.Windows")]
	public AuthenticationMode AuthenticationMode => AuthenticationMode.Windows;

	/// <summary>Gets a Boolean value that indicates whether user accounts are automatically created in Active Directory Domain Services (AD DS) when users are invited to the Web site.</summary>
	/// <returns>true if user accounts are automatically created in AD DS; false if only local, preexisting accounts can be used and no AD DS account is created.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool IsADAccountCreationMode
	{
		get
		{
			if (Site.WebApplication is SPAdministrationWebApplication)
			{
				return false;
			}
			return Site.WebApplication.Farm.Services.GetValue<SPWebService>().CreateActiveDirectoryAccounts;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether e-mail for Active Directory Domain Services (AD DS)is enabled on the site.</summary>
	/// <returns>true if AD DS e-mail is enabled; otherwise, false.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool IsADEmailEnabled => Site.WebApplication.SendLoginCredentialsByEmail;

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public bool MasterPageReferenceEnabled => Site.WebApplication.MasterPageReferenceEnabled;

	/// <summary>Gets or sets a Boolean value that specifies whether inline presence information is enabled on the Web site.</summary>
	/// <returns>true if inline presence information is enabled; otherwise, false.</returns>
	public bool PresenceEnabled
	{
		get
		{
			if (m_lFlags == -1)
			{
				InitWeb();
			}
			return (m_lFlags & 1) == 1;
		}
		set
		{
			InitWeb();
			if (value)
			{
				m_lFlags |= 1;
			}
			else
			{
				m_lFlags &= -2;
			}
			m_bIsDirty = true;
		}
	}

	internal bool EffectiveExcludeFromOfflineClient
	{
		get
		{
			if (SiteSubscriptionSettingsCache.ExcludeOfflineClient)
			{
				return true;
			}
			return ExcludeFromOfflineClient;
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public bool ExcludeFromOfflineClient
	{
		get
		{
			if (m_lFlags == -1)
			{
				InitWeb();
			}
			return (m_lFlags & 0x80000) != 0;
		}
		set
		{
			InitWeb();
			if (value)
			{
				m_lFlags |= 524288;
			}
			else
			{
				m_lFlags &= -524289;
			}
			m_bIsDirty = true;
		}
	}

	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	public bool ThirdPartyMdmEnabled => SiteSubscriptionSettingsCache.ThirdPartyMdmEnabled;

	public bool OptOutObjectCachePerRequest => SiteSubscriptionSettingsCache.OptOutObjectCachePerRequest;

	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	public bool ContainsConfidentialInfo
	{
		get
		{
			if (UIVersion < 15)
			{
				ULS.SendTraceTag(5566789u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPWeb::ContainsConfidentialInfo_get() Tried to access this property in 14 mode. Returning false.");
				return false;
			}
			if (m_lFlags == -1)
			{
				using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
				{
					try
					{
						InitWeb();
					}
					catch (UnauthorizedAccessException)
					{
						ULS.SendTraceTag(5566790u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPWeb::ContainsConfidentialInfo_get() UnAuthorizedException while performing InitWeb().");
						return false;
					}
				}
			}
			bool flag = 0 != (m_lFlags & 0x4000000);
			if (flag)
			{
				bool allowSiteConfidentialitySetting = false;
				flag = flag && DarkDeploymentUtility.IsFeatureEnabled(ExpFeatureId.DLPLite, SPContext.Current, this) && SPSelfServiceCreateHelper.GetAllowSiteConfidentialityFromTenant(Site.SiteSubscription, out allowSiteConfidentialitySetting) && allowSiteConfidentialitySetting;
			}
			ULS.SendTraceTag(5566791u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "SPWeb::ContainsConfidentialInfo_get(): Return value for ContainsConfidentialInfo was {0}.", flag);
			return flag;
		}
		set
		{
			if (UIVersion < 15)
			{
				ULS.SendTraceTag(5566792u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPWeb::ContainsConfidentialInfo_set() Tried to set this property in 14 mode. Throwing invalid operation exception.");
				throw new InvalidOperationException();
			}
			bool allowSiteConfidentialitySetting = false;
			if (!DarkDeploymentUtility.IsFeatureEnabled(ExpFeatureId.DLPLite, SPContext.Current, this) || !SPSelfServiceCreateHelper.GetAllowSiteConfidentialityFromTenant(Site.SiteSubscription, out allowSiteConfidentialitySetting) || !allowSiteConfidentialitySetting)
			{
				ULS.SendTraceTag(5566793u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "SPWeb::ContainsConfidentialInfo_set(): Since the DLPLite flight is off, or tenant setting does not allow changing this property, this value will not be set for ContainsConfidentialInfo to {0}.", value);
				return;
			}
			InitWeb();
			if (value)
			{
				SPReliabilityMonitorBase.WriteStartTag(5566794u, "DLPLite: [SPWeb::ContainsConfidentialInfo_set()] Site is being marked as having confidential information.");
				m_lFlags |= 67108864;
			}
			else
			{
				m_lFlags &= -67108865;
			}
			ULS.SendTraceTag(5566795u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "SPWeb::ContainsConfidentialInfo_set(): Setting value for ContainsConfidentialInfo to {0}.", value);
			m_bIsDirty = true;
		}
	}

	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPDataLeakagePreventionStatusInfo DataLeakagePreventionStatusInfo
	{
		get
		{
			if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SPX_GU23))
			{
				SPReliabilityMonitorBase.WriteStartTag(8271113u, "DataLeakagePreventionStatusInfo invoked");
			}
			SPDataLeakagePreventionStatusInfo sPDataLeakagePreventionStatusInfo = new SPDataLeakagePreventionStatusInfo();
			sPDataLeakagePreventionStatusInfo.ExternalSharingTipsEnabled = Site.ExternalSharingTipsEnabled;
			sPDataLeakagePreventionStatusInfo.ContainsConfidentialInfo = ContainsConfidentialInfo;
			if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SPX_GU23))
			{
				if (sPDataLeakagePreventionStatusInfo.ExternalSharingTipsEnabled)
				{
					SPReliabilityMonitorBase.WriteStartTag(8271114u, "DataLeakagePreventionStatusInfo ExternalSharingTipsEnabled is true.");
				}
				if (sPDataLeakagePreventionStatusInfo.ContainsConfidentialInfo)
				{
					SPReliabilityMonitorBase.WriteStartTag(8271115u, "DataLeakagePreventionStatusInfo ContainsConfidentialInfo is true.");
				}
			}
			sPDataLeakagePreventionStatusInfo.ExternalSharingTipsLearnMoreUrl = (sPDataLeakagePreventionStatusInfo.ExternalSharingTipsEnabled ? SPCollaborationTypesHelper.GetExternalSharingHelpLinkUrlWithDefault(Site.SiteSubscription) : string.Empty);
			sPDataLeakagePreventionStatusInfo.ContainsConfidentialInfoLearnMoreUrl = (sPDataLeakagePreventionStatusInfo.ContainsConfidentialInfo ? SPSelfServiceCreateHelper.GetAllowSiteConfidentialityHelpLinkUrlWithDefault(Site.SiteSubscription) : string.Empty);
			return sPDataLeakagePreventionStatusInfo;
		}
	}

	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	public bool MembersCanShare
	{
		get
		{
			if (UIVersion < 15)
			{
				ULS.SendTraceTag(3237023u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Aclinv::MembersCanShare_get() Tried to access this property in 14 mode. Throwing invalid operation exception.");
				throw new InvalidOperationException();
			}
			if (!HasUniqueRoleAssignments)
			{
				ULS.SendTraceTag(3237024u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Aclinv::MembersCanShare_get() Returning MembersCanShare value from parent web since current web doesn't have UniqueRoleAssignments.");
				return FirstUniqueAncestorWeb.MembersCanShare;
			}
			if (m_lFlags == -1)
			{
				using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
				{
					try
					{
						InitWeb();
					}
					catch (UnauthorizedAccessException)
					{
						ULS.SendTraceTag(3237025u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Aclinv::MembersCanShare_get() UnAuthorizedException while performing InitWeb().");
						return false;
					}
				}
			}
			bool flag = 0 != (m_lFlags & 0x1000000);
			ULS.SendTraceTag(3237026u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "SPWeb::MembersCanShare_get(): Return value for MembersCanShare was {0}.", flag);
			return flag;
		}
		set
		{
			if (UIVersion < 15)
			{
				ULS.SendTraceTag(3237027u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Aclinv::MembersCanShare_set() Tried to set this property in 14 mode. Throwing invalid operation exception.");
				throw new InvalidOperationException();
			}
			InitWeb();
			if (value)
			{
				m_lFlags |= 16777216;
			}
			else
			{
				m_lFlags &= -16777217;
			}
			ULS.SendTraceTag(3237056u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "SPWeb::MembersCanShare_set(): Setting value for MembersCanShare to {0}.", value);
			m_bIsDirty = true;
		}
	}

	[ClientCallable]
	public bool EnableMinimalDownload
	{
		get
		{
			if (m_lFlags == -1)
			{
				using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
				{
					try
					{
						InitWeb();
					}
					catch (UnauthorizedAccessException)
					{
						return false;
					}
				}
			}
			return 0 != (m_lFlags & 0x100000);
		}
		set
		{
			InitWeb();
			if (value)
			{
				if (UIVersion < 15)
				{
					throw new InvalidOperationException();
				}
				m_lFlags |= 1048576;
			}
			else
			{
				m_lFlags &= -1048577;
			}
			m_bIsDirty = true;
		}
	}

	internal bool HasListScopedUserCustomActions
	{
		get
		{
			if (m_lFlags == -1)
			{
				InitWeb();
			}
			return 0 != (m_lFlags & 0x20000);
		}
		set
		{
			InitWeb();
			if (value)
			{
				m_lFlags |= 131072;
			}
			else
			{
				m_lFlags &= -131073;
			}
			m_bIsDirty = true;
		}
	}

	internal bool HasWebScopedUserCustomActions
	{
		get
		{
			if (m_lFlags == -1)
			{
				InitWeb();
			}
			return 0 != (m_lFlags & 0x10000);
		}
		set
		{
			InitWeb();
			if (value)
			{
				m_lFlags |= 65536;
			}
			else
			{
				m_lFlags &= -65537;
			}
			m_bIsDirty = true;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether effective presence information is enabled on the site.</summary>
	/// <returns>true if effective presence information is enabled; otherwise, false.</returns>
	public bool EffectivePresenceEnabled
	{
		get
		{
			if (PresenceEnabled)
			{
				return Site.WebApplication.PresenceEnabled;
			}
			return false;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether syndication is enabled in the Web site.</summary>
	/// <returns>true to enable syndication in the Web site; otherwise, false.</returns>
	[ClientCallable]
	public bool SyndicationEnabled
	{
		get
		{
			if (m_lFlags == -1)
			{
				InitWeb();
			}
			return (m_lFlags & 8) == 0;
		}
		set
		{
			InitWeb();
			if (!value)
			{
				m_lFlags |= 8;
			}
			else
			{
				m_lFlags &= -9;
			}
			m_bIsDirty = true;
		}
	}

	/// <summary>Gets a Boolean value that specifies whether the Web site allows RSS feeds.</summary>
	/// <returns>true if RSS feeds are allowed; otherwise, false.</returns>
	[ClientCallable]
	public bool AllowRssFeeds
	{
		get
		{
			if (Site.AllowRssFeeds)
			{
				return SyndicationEnabled;
			}
			return false;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the Quick Launch area is enabled on the Web site.</summary>
	/// <returns>true to enable the Quick Launch area on the Web site; otherwise, false.</returns>
	[ClientCallable]
	public bool QuickLaunchEnabled
	{
		get
		{
			if (m_lFlags == -1)
			{
				InitWeb();
			}
			return (m_lFlags & 0x20) != 0;
		}
		set
		{
			InitWeb();
			if (value)
			{
				m_lFlags |= 32;
			}
			else
			{
				m_lFlags &= -33;
			}
			m_bIsDirty = true;
		}
	}

	public bool HideSiteContentsLink
	{
		get
		{
			if (m_lFlags == -1)
			{
				InitWeb();
			}
			return (m_lFlags & 0x400000) != 0;
		}
		set
		{
			InitWeb();
			if (value)
			{
				m_lFlags |= 4194304;
			}
			else
			{
				m_lFlags &= -4194305;
			}
			m_bIsDirty = true;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the Windows SharePoint Services TreeView is enabled in the left navigational area of Web site pages.</summary>
	/// <returns>true to enable the TreeView in the site; otherwise, false.</returns>
	[ClientCallable]
	public bool TreeViewEnabled
	{
		get
		{
			if (m_lFlags == -1)
			{
				InitWeb();
			}
			return (m_lFlags & 0x40) != 0;
		}
		set
		{
			InitWeb();
			if (value)
			{
				m_lFlags |= 64;
				SPReliabilityMonitorBase.WriteStartTag(5251466u, "Navigation_TreeViewEnabled");
			}
			else
			{
				m_lFlags &= -65;
			}
			m_bIsDirty = true;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether parsing is enabled for the Web site. </summary>
	/// <returns>true if parsing is enabled; otherwise, false.</returns>
	public bool ParserEnabled
	{
		get
		{
			if (m_lFlags == -1)
			{
				InitWeb();
			}
			return (m_lFlags & 0x80) == 0;
		}
		set
		{
			InitWeb();
			if (!value)
			{
				m_lFlags |= 128;
			}
			else
			{
				m_lFlags &= -129;
			}
			m_bIsDirty = true;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether caching of all schemas on the Web site is enabled.</summary>
	/// <returns>true if caching is enabled; otherwise, false.</returns>
	public bool CacheAllSchema
	{
		get
		{
			if (m_lFlags == -1)
			{
				InitWeb();
			}
			return (m_lFlags & 0x200) != 0;
		}
		set
		{
			InitWeb();
			if (value)
			{
				m_lFlags |= 512;
			}
			else
			{
				m_lFlags &= -513;
			}
			m_bIsDirty = true;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the Web site is associated with a portal site.</summary>
	/// <returns>true if the Web site is associated with a portal site; otherwise, false.</returns>
	public bool PortalMember
	{
		get
		{
			InitWeb();
			return m_bPortalMember;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the site uses an external security provider.</summary>
	/// <returns>true if the site uses an external security provider; otherwise, false.</returns>
	[Obsolete("External Security Provider is obsolete.")]
	public bool HasExternalSecurityProvider
	{
		get
		{
			if (m_tHasExternalSecurityProvider == TriState.NA)
			{
				Request.GetExternalSecurityProviderConfiguration(Url, out var pbHasExternalSecurityProvider, out m_strExternalSecurityProviderSetting);
				m_tHasExternalSecurityProvider = (pbHasExternalSecurityProvider ? TriState.True : TriState.False);
			}
			return m_tHasExternalSecurityProvider == TriState.True;
		}
	}

	/// <summary>Gets the settings that are used by an external security provider for the site.</summary>
	/// <returns>A string that contains the external security provider settings.</returns>
	[Obsolete("External Security Provider is obsolete.")]
	public string ExternalSecurityProviderSetting
	{
		get
		{
			if (HasExternalSecurityProvider)
			{
				return m_strExternalSecurityProviderSetting;
			}
			return null;
		}
	}

	/// <summary>Gets the locale identifier for the language that is used on the site.</summary>
	/// <returns>A 32-bit unsigned integer that indicates the locale identifier for the language.</returns>
	[ClientCallableProperty(RESTfulPropertyType = typeof(int))]
	public uint Language
	{
		get
		{
			if (m_nLanguage == 0)
			{
				InitWebPublic();
			}
			return m_nLanguage;
		}
	}

	/// <returns>Returns <see cref="T:System.Globalization.CultureInfo" />.</returns>
	public CultureInfo UICulture => LanguageCulture;

	internal CultureInfo LanguageCulture
	{
		get
		{
			if (m_LanguageCulture == null)
			{
				int language = (int)Language;
				try
				{
					m_LanguageCulture = new CultureInfo(language, useUserOverride: false);
				}
				catch (Exception)
				{
				}
			}
			return m_LanguageCulture;
		}
	}

	/// <summary>Gets the name of the site definition that was used to create the site, or gets the name of the site definition from which the site template that was used to create the site is derived.</summary>
	/// <returns>A string that contains the name of the site definition. This value corresponds to the <paramref name="Name" /> attribute of the Template element in Collaborative Application Markup Language (CAML).</returns>
	[ClientCallable]
	public string WebTemplate
	{
		get
		{
			if (m_strWebTemplate != null)
			{
				return m_strWebTemplate;
			}
			InitWeb();
			m_strWebTemplate = Request.WebTemplateName(Url);
			return m_strWebTemplate;
		}
	}

	/// <summary>Gets the identifier (ID) of the site definition that was used to create the site or the ID of the site definition from which the site template that was used to create the site is derived.</summary>
	/// <returns>A 32-bit integer that specifies the ID. This value corresponds to the ID attribute of the Template element in Collaborative Application Markup Language (CAML) (CAML).</returns>
	public int WebTemplateId
	{
		get
		{
			if (m_nWebTemplateId != -1)
			{
				return m_nWebTemplateId;
			}
			InitWeb();
			return m_nWebTemplateId;
		}
	}

	/// <summary>Gets either the identifier (ID) of the site definition configuration that was used to create the site, or the ID of the site definition configuration from which the site template used to create the site was derived.</summary>
	/// <returns>A 16-bit integer that indicates the ID of the configuration. This value corresponds to the <paramref name="ID" /> attribute of the Configuration element in Collaborative Application Markup Language (CAML).</returns>
	[ClientCallable]
	public short Configuration
	{
		get
		{
			if (m_nProvisionConfig.HasValue)
			{
				return m_nProvisionConfig.Value;
			}
			InitWeb();
			return m_nProvisionConfig.Value;
		}
	}

	internal string WebTemplateConfiguration => WebTemplate + "#" + Configuration.ToString(CultureInfo.InvariantCulture);

	/// <summary>Gets a Boolean value that indicates whether the user has administrative rights on the Web site, including ManageSubwebs, ManagePermissions, and ManageWeb permissions.</summary>
	/// <returns>true if the user has administrative rights for the site collection; otherwise, false.</returns>
	public bool UserIsSiteAdmin
	{
		get
		{
			InitWeb();
			return m_UserIsSiteAdmin;
		}
	}

	internal bool UserIsSiteAuditor
	{
		get
		{
			InitWeb();
			if (!m_UserIsSiteAdmin)
			{
				return m_UserIsSiteAuditor;
			}
			return true;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the user is a member of the Administrator site group for the site.</summary>
	/// <returns>true if the user is a member of the Administrator site group for the site; otherwise, false.</returns>
	public bool UserIsWebAdmin
	{
		get
		{
			if (m_tUserIsWebAdmin != TriState.NA)
			{
				return m_tUserIsWebAdmin == TriState.True;
			}
			InitWeb();
			m_tUserIsWebAdmin = (DoesUserHavePermissions(SPBasePermissions.Open | SPBasePermissions.ViewPages | SPBasePermissions.AddAndCustomizePages | SPBasePermissions.ManageSubwebs | SPBasePermissions.ManagePermissions | SPBasePermissions.BrowseDirectories | SPBasePermissions.ManageWeb) ? TriState.True : TriState.False);
			return m_tUserIsWebAdmin == TriState.True;
		}
	}

	internal int LocaleId
	{
		set
		{
			if (value != m_lcid)
			{
				m_Locale = null;
			}
			m_lcid = value;
			m_bIsDirty = true;
		}
	}

	/// <summary>Gets or sets the locale for the Web site.</summary>
	/// <returns>A System.Globalization.CultureInfo object that specifies the locale identifier (ID).</returns>
	public CultureInfo Locale
	{
		get
		{
			if (m_Locale == null)
			{
				InitWebPublic();
				try
				{
					m_Locale = new CultureInfo(m_lcid, useUserOverride: false);
				}
				catch (Exception)
				{
					m_Locale = null;
				}
			}
			return m_Locale;
		}
		set
		{
			InitWeb();
			if (value != null)
			{
				m_Locale = value;
				if (RegionalSettings != null)
				{
					RegionalSettings.LocaleId = (uint)m_Locale.LCID;
				}
				m_bIsDirty = true;
			}
		}
	}

	/// <summary>Gets the locale identifier (ID) that is used for currency in the Web site.</summary>
	/// <returns>A 32-bit integer that specifies the locale ID.</returns>
	public int CurrencyLocaleID
	{
		get
		{
			InitRareProps();
			return m_CurrencyLocaleID;
		}
		set
		{
			InitRareProps();
			m_CurrencyLocaleID = value;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the Web site has been provisioned.</summary>
	/// <returns>true if the Web site has been provisioned; otherwise, false.</returns>
	public bool Provisioned
	{
		get
		{
			try
			{
				if (m_lFlags == -1)
				{
					InitWeb();
				}
				return (m_lFlags & 0x100) == 0;
			}
			catch (DirectoryNotFoundException)
			{
				return false;
			}
		}
		internal set
		{
			InitWeb();
			if (!value)
			{
				m_lFlags |= 256;
			}
			else
			{
				m_lFlags &= -257;
			}
			m_lDontIgnoreFlagsMask |= 256;
			m_bIsDirty = true;
		}
	}

	/// <summary>Gets the regional settings that are currently implemented on the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRegionalSettings" /> object that represents the regional settings.</returns>
	[ClientCallableProperty(SetProperty = false)]
	public SPRegionalSettings RegionalSettings
	{
		get
		{
			InitWeb();
			return m_spRegionalSettings;
		}
		set
		{
			m_spRegionalSettings = value;
			m_bIsDirty = true;
		}
	}

	internal short MeetingCount
	{
		get
		{
			if (m_nMeetingCount != -2)
			{
				return m_nMeetingCount;
			}
			InitWeb();
			return m_nMeetingCount;
		}
	}

	internal SPMeeting MeetingInformation
	{
		get
		{
			if (m_MeetingInformation == null)
			{
				m_MeetingInformation = new SPMeeting(this);
			}
			return m_MeetingInformation;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to allow updates to the database as a result of a GET request or without requiring a security validation. </summary>
	/// <returns>true if unsafe updates are allowed; otherwise, false.</returns>
	public bool AllowUnsafeUpdates
	{
		get
		{
			return Request.GetIgnoreCanary();
		}
		set
		{
			SetAllowUnsafeUpdates(value);
		}
	}

	internal bool IgnoreCheckOutLock
	{
		get
		{
			return m_bIgnoreLock;
		}
		set
		{
			SetIgnoreCheckOutLock(value);
		}
	}

	/// <summary>Gets a navigation object that represents navigation on the Web site, including the Quick Launch area and the top navigation bar.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Navigation.SPNavigation" /> object that represents the Web site navigation.</returns>
	[ClientCallable]
	public SPNavigation Navigation
	{
		get
		{
			if (m_Navigation == null)
			{
				InitWeb();
				m_Navigation = new SPNavigation(this);
			}
			return m_Navigation;
		}
	}

	internal SPCachedNavigation CachedNavigation
	{
		get
		{
			if (m_CachedNavigation == null)
			{
				m_CachedNavigation = new SPCachedNavigation(this);
			}
			return m_CachedNavigation;
		}
	}

	/// <summary>Gets the audit log that is associated with the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPAudit" /> object that represents the audit log.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPAudit Audit
	{
		get
		{
			if (m_Audit == null)
			{
				m_Audit = new SPAudit(this, ServerRelativeUrl, SPAuditItemType.Web, this);
			}
			return m_Audit;
		}
	}

	internal SPSiteSubscriptionCache SiteSubscriptionSettingsCache
	{
		get
		{
			if (m_SubscriptionCache == null)
			{
				InitWebPublic();
			}
			return m_SubscriptionCache;
		}
	}

	internal bool NeedToRunFirstBrowseUpgradeActions
	{
		get
		{
			if (m_lFlags == -1)
			{
				InitWeb();
			}
			return (m_lFlags & 0x40000) == 262144;
		}
		set
		{
			InitWeb();
			if (value)
			{
				m_lFlags |= 262144;
			}
			else
			{
				m_lFlags &= -262145;
			}
			m_bIsDirty = true;
		}
	}

	public virtual Dictionary<string, object> ClientFormWebData
	{
		get
		{
			if (m_webData == null)
			{
				m_webData = new Dictionary<string, object>();
				m_webData["WebUrl"] = ServerRelativeUrl;
				m_webData["EffectivePresenceEnabled"] = EffectivePresenceEnabled;
				m_webData["AllowScriptableWebParts"] = AllowContributorsToEditScriptableParts;
				m_webData["PermissionCustomizePages"] = DoesUserHavePermissions(SPBasePermissions.AddAndCustomizePages);
				m_webData["LCID"] = Thread.CurrentThread.CurrentUICulture.LCID.ToString(CultureInfo.InvariantCulture);
				m_webData["CurrentUserId"] = ((CurrentUser != null) ? CurrentUser.ID : (-1));
			}
			return m_webData;
		}
	}

	internal SPRbsCollectionId RbsCollectionId => new SPRbsCollectionId(Request.GetRbsCollectionId(Url));

	internal bool PublicPropertiesInited
	{
		get
		{
			if (!m_bInited)
			{
				return m_bPublicPropertiesInited;
			}
			return true;
		}
	}

	internal bool PropertiesInited => m_bInited;

	internal SPList SitePagesLibrary
	{
		get
		{
			if (m_listWiki == null)
			{
				try
				{
					string serverRelativeUrl = ServerRelativeUrl;
					serverRelativeUrl = ((!(serverRelativeUrl == "/")) ? (serverRelativeUrl + "/SitePages") : "/SitePages");
					m_listWiki = GetList(serverRelativeUrl);
				}
				catch
				{
					m_listWiki = null;
				}
				if (m_listWiki != null && m_listWiki.BaseTemplate != SPListTemplateType.WebPageLibrary)
				{
					m_listWiki = null;
				}
			}
			return m_listWiki;
		}
	}

	internal SPList SiteAssetsLibrary
	{
		get
		{
			SPList sPList = null;
			try
			{
				string serverRelativeUrl = ServerRelativeUrl;
				serverRelativeUrl = ((!(serverRelativeUrl == "/")) ? (serverRelativeUrl + "/SiteAssets") : "/SiteAssets");
				return GetList(serverRelativeUrl);
			}
			catch
			{
				return null;
			}
		}
	}

	internal string AppWebDomainId
	{
		get
		{
			InitWebPublic();
			return m_appWebDomainId;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the available Web templates that are returned by the <see cref="M:Microsoft.SharePoint.SPWeb.GetAvailableWebTemplates" /> method comprise the complete set of templates.</summary>
	/// <returns>true if all Web templates are available; otherwise, false.</returns>
	public bool AllWebTemplatesAllowed
	{
		get
		{
			bool result = true;
			using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
			{
				try
				{
					result = !AllProperties.ContainsKey("__WebTemplates") || string.IsNullOrEmpty(((string)AllProperties["__WebTemplates"]).Trim());
				}
				catch (UnauthorizedAccessException)
				{
					result = true;
				}
			}
			return result;
		}
	}

	/// <summary>Gets the URL that is called after  the site definition for a business solutions site is instantiated.</summary>
	/// <returns>A string that contains the URL.</returns>
	public string ExecuteUrl
	{
		get
		{
			string text = null;
			return Request.GetExecuteUrl(Url);
		}
	}

	/// <summary>Gets the URL to a portal site that is associated with the site.</summary>
	/// <returns>A string that contains a URL that ends with a forward slash ("/"), as in "http://Portal_Name/".</returns>
	public string PortalUrl
	{
		get
		{
			InitPortalServerSettings();
			return m_strPortalUrl;
		}
	}

	/// <summary>Gets the name of a portal site that is associated with the site.</summary>
	/// <returns>A string that contains the name of the portal site.</returns>
	public string PortalName
	{
		get
		{
			InitPortalServerSettings();
			return m_strPortalName;
		}
	}

	/// <summary>Gets the URL that is used for alerts within a portal.</summary>
	/// <returns>A string that contains the URL.</returns>
	public string PortalSubscriptionUrl
	{
		get
		{
			if (!m_bPortalSubInited)
			{
				Request.GetPortalSubscriptionUrl(Url, out m_strPortalSubUrl);
				m_bPortalSubInited = true;
			}
			return m_strPortalSubUrl;
		}
	}

	private static object InternalSyncObject
	{
		get
		{
			if (s_InternalSyncObject == null)
			{
				object value = new object();
				Interlocked.CompareExchange(ref s_InternalSyncObject, value, null);
			}
			return s_InternalSyncObject;
		}
	}

	internal WebPartConfiguration VSWPInfo
	{
		get
		{
			if (m_vsWPInfo == null)
			{
				m_vsWPInfo = WebPartConfiguration.GetWPInfo(Site.WebApplication, Site.Zone);
			}
			return m_vsWPInfo;
		}
	}

	internal SafeControls SafeControls => VSWPInfo.SafeControls;

	internal TypeCache TypeCache => VSWPInfo.TypeCache;

	internal DateTime ServerNow => Request.GetDbNow(Url);

	/// <summary>Gets the recycle bin of the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRecycleBinItemCollection" /> object that represents the recycle bin.</returns>
	[ClientCallable]
	public SPRecycleBinItemCollection RecycleBin => new SPRecycleBinItemCollection(this);

	/// <summary>Gets the collection of event receiver definitions that are currently available on the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPEventReceiverDefinitionCollection" /> object that represents the event receiver definitions.</returns>
	[ClientCallable]
	public SPEventReceiverDefinitionCollection EventReceivers
	{
		get
		{
			if (m_eventReceivers == null)
			{
				m_eventReceivers = new SPEventReceiverDefinitionCollection(this);
			}
			return m_eventReceivers;
		}
	}

	/// <summary>Gets the change token that is used when the next change is logged to the Web site. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChangeToken" /> object that represents the change token.</returns>
	[ClientCallable]
	public SPChangeToken CurrentChangeToken => new SPChangeToken(this);

	/// <summary>Gets the collection of content types for the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPContentTypeCollection" /> object that represents the content types.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public SPContentTypeCollection ContentTypes
	{
		get
		{
			if (m_cts == null)
			{
				m_cts = new SPContentTypeCollection(this, bAll: false);
			}
			return m_cts;
		}
	}

	/// <summary>Gets the collection of all content type templates that apply to the current scope, including those of the current Web site, as well as any parent Web sites.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPContentTypeCollection" /> object that represents the content types.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public SPContentTypeCollection AvailableContentTypes
	{
		get
		{
			if (m_ctsAll == null)
			{
				m_ctsAll = new SPContentTypeCollection(this, bAll: true);
			}
			return m_ctsAll;
		}
	}

	/// <summary>Gets the collection of field objects that represents all the fields in the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the fields.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public SPFieldCollection Fields
	{
		get
		{
			if (m_flds == null)
			{
				m_flds = new SPFieldCollection(this, bAll: false);
			}
			return m_flds;
		}
	}

	/// <summary>Gets the collection of the available fields of the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the fields.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public SPFieldCollection AvailableFields
	{
		get
		{
			if (m_fldsAll == null)
			{
				m_fldsAll = new SPFieldCollection(this, bAll: true);
			}
			return m_fldsAll;
		}
	}

	internal Dictionary<string, string> MinimalFieldTypeDefinitionCollection
	{
		get
		{
			if (m_minFldTypeCollection == null)
			{
				Request.GetMinFieldTypeInfo(Url, out var pvarTypeNames, out var pvarFieldTypeClasses);
				string[] array = (string[])pvarTypeNames;
				string[] array2 = (string[])pvarFieldTypeClasses;
				int num = array.Length;
				m_minFldTypeCollection = new Dictionary<string, string>(num);
				for (int i = 0; i < num; i++)
				{
					m_minFldTypeCollection.Add(array[i], array2[i]);
				}
			}
			return m_minFldTypeCollection;
		}
	}

	/// <summary>Gets the collection of <see cref="T:Microsoft.SharePoint.SPFieldTypeDefinition" /> objects that represents type definition information for the fields of the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFieldTypeDefinitionCollection" /> object that represents the field type definition information.</returns>
	public SPFieldTypeDefinitionCollection FieldTypeDefinitionCollection
	{
		get
		{
			if (m_fldTypeCollection == null)
			{
				m_fldTypeCollection = new SPFieldTypeDefinitionCollection(this);
			}
			return m_fldTypeCollection;
		}
	}

	internal SPFieldTypeDefinitionCollection FieldTypeDefinitionCollectionInternal
	{
		get
		{
			if (m_fldTypeCollectionInternal == null)
			{
				m_fldTypeCollectionInternal = new SPFieldTypeDefinitionCollection(this, internalCall: true);
			}
			return m_fldTypeCollectionInternal;
		}
	}

	internal Guid NavParentWebId
	{
		get
		{
			return m_guidNavParentWebId;
		}
		set
		{
			m_guidNavParentWebId = value;
		}
	}

	internal string StoreRelativeUrl => ServerRelativeUrl.Substring(1);

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPUserCustomActionCollection" />.</returns>
	[ClientCallable]
	public SPUserCustomActionCollection UserCustomActions
	{
		get
		{
			if (m_UserCustomActions == null)
			{
				SPUserCustomActionCollection userCustomActions = new SPUserCustomActionCollection(this);
				m_UserCustomActions = userCustomActions;
			}
			else
			{
				m_UserCustomActions.UnDirty(rebuildCollection: true);
			}
			return m_UserCustomActions;
		}
	}

	internal bool IsDirty => m_bIsDirty;

	/// <returns>Returns <see cref="T:System.Int32" />.</returns>
	[ClientCallableConstraint(FixedId = "validvalue", Type = ClientCallableConstraintType.Custom, Value = "The value MUST be a defined SPValidUIVersion value. ")]
	[ClientCallable]
	public int UIVersion
	{
		get
		{
			if (m_uiVersion == -1)
			{
				try
				{
					InitWebPublic();
				}
				catch
				{
				}
			}
			int num = Site?.CompatibilityLevel ?? 15;
			if (num < 15)
			{
				return 4;
			}
			return num;
		}
		set
		{
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	[ClientCallable]
	[Obsolete("Deferred site upgrade removes the need for this.")]
	[SubsetCallableIncludeObsoleteMember]
	public bool UIVersionConfigurationEnabled
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	/// <returns>Returns <see cref="T:System.Int16" />.</returns>
	public short ClientTag
	{
		get
		{
			InitWebPublic();
			return m_clientTag;
		}
		set
		{
			InitWeb();
			m_clientTag = value;
			m_bIsDirty = true;
		}
	}

	/// <returns>Returns <see cref="T:System.Guid" />.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public Guid FileDialogPostProcessorId
	{
		get
		{
			if (AllProperties.ContainsKey("vti_filedialogpostprocessorid"))
			{
				return new Guid(AllProperties["vti_filedialogpostprocessorid"] as string);
			}
			return Guid.Empty;
		}
		set
		{
			if (value != Guid.Empty)
			{
				AllProperties["vti_filedialogpostprocessorid"] = value.ToString("B");
			}
			else
			{
				AllProperties.Remove("vti_filedialogpostprocessorid");
			}
		}
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string CustomUploadPage
	{
		get
		{
			if (AllProperties.ContainsKey("vti_customuploadpage"))
			{
				return AllProperties["vti_customuploadpage"] as string;
			}
			return string.Empty;
		}
		set
		{
			if (!string.IsNullOrEmpty(value))
			{
				AllProperties["vti_customuploadpage"] = value;
			}
			else
			{
				AllProperties.Remove("vti_customuploadpage");
			}
		}
	}

	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	public bool AllowDesignerForCurrentUser
	{
		get
		{
			bool bSiteAllowsDesigner = true;
			SPWeb sPWeb = null;
			using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
			{
				bool flag = false;
				try
				{
					sPWeb = Site.RootWeb;
					if (sPWeb.DoesUserHavePermissions(SPBasePermissions.Open))
					{
						bSiteAllowsDesigner = Site.AllowDesigner;
					}
					else
					{
						flag = true;
					}
				}
				catch (UnauthorizedAccessException)
				{
					flag = true;
				}
				if (flag)
				{
					sPWeb = null;
					SPSecurity.RunWithElevatedPrivileges(delegate
					{
						using SPSite sPSite = new SPSite(Site.ID);
						bSiteAllowsDesigner = sPSite.AllowDesigner;
					});
				}
			}
			if (Site.WebApplication.AllowDesigner)
			{
				if (!bSiteAllowsDesigner)
				{
					if (CurrentUser != null && CurrentUser.IsSiteAdmin)
					{
						return DoesUserHavePermissions(SPBasePermissions.AddAndCustomizePages);
					}
					return false;
				}
				return true;
			}
			return false;
		}
	}

	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	public bool AllowRevertFromTemplateForCurrentUser
	{
		get
		{
			bool bSiteAllowsRevertFromTemplateForCurrentUser = true;
			using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
			{
				try
				{
					bSiteAllowsRevertFromTemplateForCurrentUser = Site.AllowRevertFromTemplate;
				}
				catch (UnauthorizedAccessException)
				{
					SPSecurity.RunWithElevatedPrivileges(delegate
					{
						using SPSite sPSite = new SPSite(Site.ID);
						bSiteAllowsRevertFromTemplateForCurrentUser = sPSite.AllowRevertFromTemplate;
					});
				}
			}
			if (Site.WebApplication.AllowRevertFromTemplate)
			{
				if (!bSiteAllowsRevertFromTemplateForCurrentUser)
				{
					if (CurrentUser != null)
					{
						return CurrentUser.IsSiteAdmin;
					}
					return false;
				}
				return true;
			}
			return false;
		}
	}

	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	public bool AllowMasterPageEditingForCurrentUser
	{
		get
		{
			bool bSiteAllowsMasterPageEditingForCurrentUser = true;
			using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
			{
				try
				{
					bSiteAllowsMasterPageEditingForCurrentUser = Site.AllowMasterPageEditing;
				}
				catch (UnauthorizedAccessException)
				{
					SPSecurity.RunWithElevatedPrivileges(delegate
					{
						using SPSite sPSite = new SPSite(Site.ID);
						bSiteAllowsMasterPageEditingForCurrentUser = sPSite.AllowMasterPageEditing;
					});
				}
			}
			if (Site.WebApplication.AllowMasterPageEditing)
			{
				if (!bSiteAllowsMasterPageEditingForCurrentUser)
				{
					if (CurrentUser != null && CurrentUser.IsSiteAdmin)
					{
						return DoesUserHavePermissions(SPBasePermissions.AddAndCustomizePages);
					}
					return false;
				}
				return true;
			}
			return false;
		}
	}

	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	public bool ShowUrlStructureForCurrentUser
	{
		get
		{
			bool bSiteShowsUrlStructureForCurrentUser = true;
			using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
			{
				try
				{
					bSiteShowsUrlStructureForCurrentUser = Site.ShowURLStructure;
				}
				catch (UnauthorizedAccessException)
				{
					SPSecurity.RunWithElevatedPrivileges(delegate
					{
						using SPSite sPSite = new SPSite(Site.ID);
						bSiteShowsUrlStructureForCurrentUser = sPSite.ShowURLStructure;
					});
				}
			}
			if (Site.WebApplication.ShowURLStructure)
			{
				if (!bSiteShowsUrlStructureForCurrentUser)
				{
					if (CurrentUser != null)
					{
						return CurrentUser.IsSiteAdmin;
					}
					return false;
				}
				return true;
			}
			return false;
		}
	}

	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	public string DesignerDownloadUrlForCurrentUser
	{
		get
		{
			string designerDownloadUrlForCurrentUser = string.Empty;
			string language = string.Format(CultureInfo.InvariantCulture, "0x{0:x}", new object[1] { Language });
			using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
			{
				try
				{
					designerDownloadUrlForCurrentUser = Site.WebApplication.DesignerDownloadUrl + "&clcid=" + language;
				}
				catch (UnauthorizedAccessException)
				{
					SPSecurity.RunWithElevatedPrivileges(delegate
					{
						using SPSite sPSite = new SPSite(Site.ID);
						designerDownloadUrlForCurrentUser = sPSite.WebApplication.DesignerDownloadUrl + "&clcid=" + language;
					});
				}
			}
			return designerDownloadUrlForCurrentUser;
		}
	}

	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	public bool AllowCreateDeclarativeWorkflowForCurrentUser
	{
		get
		{
			if (!Site.WebApplication.AllowCreateDeclarativeWorkflow)
			{
				return false;
			}
			return CheckDesignerSettingFromSite((SPSite x) => x.AllowCreateDeclarativeWorkflow);
		}
	}

	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	public bool AllowSavePublishDeclarativeWorkflowForCurrentUser
	{
		get
		{
			if (!Site.WebApplication.AllowSavePublishDeclarativeWorkflow)
			{
				return false;
			}
			return CheckDesignerSettingFromSite((SPSite x) => x.AllowSavePublishDeclarativeWorkflow);
		}
	}

	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	public bool AllowSaveDeclarativeWorkflowAsTemplateForCurrentUser
	{
		get
		{
			if (!Site.WebApplication.AllowSaveDeclarativeWorkflowAsTemplate)
			{
				return false;
			}
			return CheckDesignerSettingFromSite((SPSite x) => x.AllowSaveDeclarativeWorkflowAsTemplate);
		}
	}

	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallableProperty]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPPushNotificationSubscriberCollection PushNotificationSubscribers
	{
		get
		{
			SPPushNotificationSubscriberProvider sPPushNotificationSubscriberProvider = new SPPushNotificationSubscriberProvider(this);
			return sPPushNotificationSubscriberProvider.QuerySubscribers();
		}
	}

	internal string MasterCssUrl => ConstructCorrectCssFileLink(MasterDefaultCss);

	internal string MasterDefaultCss
	{
		get
		{
			if (!m_masterCssUrlInited)
			{
				SPPropertyBag properties = Properties;
				string text = "corev15app.css";
				string text2 = properties["vti_mastercssfilecache"];
				if (text2 != null)
				{
					text = text2;
				}
				else
				{
					string masterUrl = MasterUrl;
					if (!string.IsNullOrEmpty(masterUrl))
					{
						SPWeb sPWeb = this;
						SPSite sPSite = null;
						if (masterUrl.StartsWith("/", StringComparison.OrdinalIgnoreCase))
						{
							sPSite = new SPSite(m_Site.MakeFullUrl(masterUrl));
							sPWeb = sPSite.OpenWeb();
						}
						SPFile file = sPWeb.GetFile(masterUrl);
						if (file.Exists)
						{
							string text3 = (string)file.Item["DefaultCssFile"];
							if (!string.IsNullOrEmpty(text3))
							{
								text = text3;
							}
						}
						if (sPWeb != this)
						{
							sPWeb.Close();
						}
						sPSite?.Close();
						MasterDefaultCss = text;
					}
				}
				m_masterCssFile = text;
				m_masterCssUrlInited = true;
			}
			return m_masterCssFile;
		}
		private set
		{
			SPPropertyBag properties = Properties;
			bool allowUnsafeUpdates = AllowUnsafeUpdates;
			AllowUnsafeUpdates = true;
			properties["vti_mastercssfilecache"] = value;
			properties.Update();
			AllowUnsafeUpdates = allowUnsafeUpdates;
		}
	}

	public bool IsAppWeb => AppInstanceId != Guid.Empty;

	[ClientCallable]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPThemeInfo ThemeInfo
	{
		get
		{
			if (m_ThemeInfo == null)
			{
				m_ThemeInfo = new SPThemeInfo(this);
			}
			return m_ThemeInfo;
		}
	}

	internal bool UseEditRole
	{
		get
		{
			if (Microsoft.SharePoint.Utilities.SPUtility.IsCompatibilityLevel15Up && (WebTemplateId == 64 || (WebTemplateId == 1 && Configuration == 0)))
			{
				return true;
			}
			return false;
		}
	}

	/// <summary>Gets the identifier (ID) of the parent Web site for the site.</summary>
	/// <returns>A GUID that identifies the parent Web site.</returns>
	public Guid ParentWebId
	{
		get
		{
			if (m_guidParentWebId == Guid.Empty)
			{
				EnsureWebAncestry();
				if (m_rgAncestors != null)
				{
					int length = m_rgAncestors.GetLength(1);
					if (length > 0)
					{
						object obj = m_rgAncestors[0, length - 1];
						if (obj != null)
						{
							m_guidParentWebId = new Guid(obj.ToString());
						}
					}
				}
			}
			return m_guidParentWebId;
		}
	}

	internal override SPSecurableObjectImpl SecurableObjectImpl
	{
		get
		{
			if (m_SecurableObjectImpl == null)
			{
				InitWeb();
				m_SecurableObjectImpl = new SPSecurableObjectImpl(this, this, m_guidScopeId, null, m_HasUniquePerm, SPObjectType.Web, null);
			}
			return m_SecurableObjectImpl;
		}
	}

	/// <summary>Gets the collection of user objects that are explicitly assigned permissions in the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUserCollection" /> object that represents the users.</returns>
	public SPUserCollection Users => RoleAssignments.Users;

	/// <summary>Gets the collection of user objects that represents all users who are either members of the site or who have browsed to the site as authenticated members of a domain group in the site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUserCollection" /> object that represents the users.</returns>
	public SPUserCollection AllUsers
	{
		get
		{
			if (m_AllUsers == null)
			{
				m_AllUsers = new SPUserCollection(this, null, this, null, SPUserCollectionType.UCT_WebUsers);
			}
			return m_AllUsers;
		}
	}

	/// <summary>Gets the collection of all users that belong to the site collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUserCollection" /> object that represents the users.</returns>
	[ClientCallable]
	public SPUserCollection SiteUsers
	{
		get
		{
			if (m_SiteUsers == null)
			{
				m_SiteUsers = new SPUserCollection(this, null, null, null, SPUserCollectionType.UCT_SiteUsers);
			}
			return m_SiteUsers;
		}
	}

	/// <summary>Gets the collection of the Web site administrators.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUserCollection" /> object that represents the Web site administrators.</returns>
	public SPUserCollection SiteAdministrators
	{
		get
		{
			if (!UserIsSiteAuditor)
			{
				SPGlobal.HandleUnauthorizedAccessException(new UnauthorizedAccessException());
			}
			if (m_SiteAdmins == null)
			{
				m_SiteAdmins = new SPUserCollection(this, null, null, null, SPUserCollectionType.UCT_SiteAdmins);
			}
			return m_SiteAdmins;
		}
	}

	internal Guid UserInfoListId
	{
		get
		{
			InitWeb();
			return m_guidUserInfoListId;
		}
	}

	/// <summary>Gets the UserInfo list of the site collection that contains the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the UserInfo list.</returns>
	[ClientCallable]
	public SPList SiteUserInfoList
	{
		get
		{
			if (m_userInfoLists == null)
			{
				m_userInfoLists = new SPListCollection(this);
			}
			return m_userInfoLists.GetList(UserInfoListId, fetchMetadata: true);
		}
	}

	/// <summary>Gets the collection of cross-site groups for the site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPGroupCollection" /> object that represents the cross-site groups.</returns>
	public SPGroupCollection Groups => RoleAssignments.Groups;

	/// <summary>Gets the collection of cross-site groups for the site collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPGroupCollection" /> object that represents the groups.</returns>
	[ClientCallable]
	public SPGroupCollection SiteGroups
	{
		get
		{
			if (m_SiteGroups == null)
			{
				m_SiteGroups = new SPGroupCollection(this, null, null, null, ownedGroups: false, SPGroupCollectionType.GRCT_SiteWeb);
			}
			return m_SiteGroups;
		}
	}

	internal string SiteUserAccountDirectoryPath
	{
		get
		{
			if (m_siteUserAccountDirectoryPath == null && (Site.Flags & SPSite.BitField.userAccountRestriction) != 0)
			{
				m_siteUserAccountDirectoryPath = Request.GetUserAccountDirectoryPath(Url, bCheckGlobalAdminPermission: false);
			}
			return m_siteUserAccountDirectoryPath;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether anonymous access is allowed for the Web site.</summary>
	/// <returns>true if anonymous access is allowed; otherwise, false.</returns>
	public bool AllowAnonymousAccess => AnonymousState == WebAnonymousState.On;

	/// <summary>Gets or sets the level of access for anonymous users on the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb.WebAnonymousState" /> value that specifies the level of access. If you set the value to WebAnonymousState.On, the value of the <see cref="P:Microsoft.SharePoint.SPWeb.AnonymousPermMask64" /> property depends on the permission mask for the Limited Access role.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public WebAnonymousState AnonymousState
	{
		get
		{
			SPBasePermissions anonymousPermMask = AnonymousPermMask64;
			if (SPBasePermissions.EmptyMask == anonymousPermMask)
			{
				return WebAnonymousState.Disabled;
			}
			if (SPBasePermissions.Open == anonymousPermMask)
			{
				return WebAnonymousState.Enabled;
			}
			return WebAnonymousState.On;
		}
		set
		{
			SPBasePermissions anonymousPermMask = SPBasePermissions.EmptyMask;
			if (WebAnonymousState.Enabled == value)
			{
				anonymousPermMask = SPBasePermissions.Open;
			}
			else if (WebAnonymousState.On == value)
			{
				anonymousPermMask = (SPBasePermissions)(0x30041 | (0xFFFFFFDFF7FFFFFFuL & (ulong)RoleDefinitions.GetByType(SPRoleType.Guest).BasePermissions));
			}
			AnonymousPermMask64 = anonymousPermMask;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the role definitions are uniquely defined for this Web site or inherited from a parent Web site.</summary>
	/// <returns>true if the Web site has unique role definitions; otherwise, false.</returns>
	public bool HasUniqueRoleDefinitions => RoleDefinitions.WebId == ID;

	/// <summary>Gets the Web site where the role definitions for the current site were defined.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the Web site where the role definitions were defined.</returns>
	public SPWeb FirstUniqueRoleDefinitionWeb => GetFirstUniqueRoleDefinitionWeb(bFetchMetaInfo: false);

	/// <summary>Gets the collection of role definitions for the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRoleDefinitionCollection" /> object that represents the role definitions.</returns>
	[ClientCallable]
	public SPRoleDefinitionCollection RoleDefinitions
	{
		get
		{
			if (m_RoleDefs == null)
			{
				m_RoleDefs = new SPRoleDefinitionCollection(this);
			}
			return m_RoleDefs;
		}
	}

	/// <summary>Gets the first parent Web site that has unique permissions.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the first parent site that has unique permissions.</returns>
	public SPWeb FirstUniqueAncestorWeb => (SPWeb)FirstUniqueAncestorSecurableObject;

	/// <summary>Gets the effective base permissions that are assigned to the current user. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> value that represents the permissions.</returns>
	public override SPBasePermissions EffectiveBasePermissions
	{
		get
		{
			if (!m_bFetchedEffectivePermMask)
			{
				m_EffectivePermMask = (SPBasePermissions)Request.GetWebListPermMask(Url, null);
				m_bFetchedEffectivePermMask = true;
			}
			return m_EffectivePermMask | SPSecurity.PermissionsAdded.Permissions;
		}
	}

	internal bool IsLockedForAppUpgrade
	{
		get
		{
			InitWeb();
			return (m_lFlags & 0x2000000) == 33554432;
		}
	}

	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallableProperty(Name = "EffectiveBasePermissions", ExcludeFromDefaultRetrieve = true)]
	internal SPBasePermissions_Client EffectiveBasePermissions_Client => new SPBasePermissions_Client(EffectiveBasePermissions);

	/// <summary>Gets the base permissions for anonymous users of the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> value that specifies permissions for the Web site.</returns>
	public SPBasePermissions AnonymousPermMask64
	{
		get
		{
			InitWeb();
			return m_AnonymousMask;
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			InitWeb();
			if (!HasUniqueRoleAssignments)
			{
				throw new SPException(SPResource.GetString("InheritedWeb"));
			}
			Request.SetAnonymousAccessMask(Url, null, (ulong)value);
			m_AnonymousMask = value;
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPSecurableObject" />.</returns>
	public override SPSecurableObject FirstUniqueAncestorSecurableObject => GetFirstUniqueAncestorWebSecurableObject(bFetchMetaInfo: false);

	/// <summary>Gets the reusable access control list (ACL) for the Web site. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPReusableAcl" /> object that represents the ACL of the Web site. </returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override SPReusableAcl ReusableAcl => GetReusableAcl(requirePermissionCheck: true, useCache: false);

	/// <summary>Gets or sets a Boolean value that specifies whether the .aspx page within the Web site should be indexed by the search engine.</summary>
	/// <returns>true to specify that the .aspx page within the Web site should be indexed by the search engine; otherwise, false.</returns>
	public bool AllowAutomaticASPXPageIndexing
	{
		get
		{
			InitWeb();
			return (m_lFlags & 0x400) == 0;
		}
		set
		{
			InitWeb();
			if (value)
			{
				m_lFlags &= -1025;
			}
			else
			{
				m_lFlags |= 1024;
			}
			m_bIsDirty = true;
		}
	}

	/// <summary>Gets or sets the .aspx page indexing that is used by the Web site. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.WebASPXPageIndexMode" /> value that specifies the type of page indexing.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public WebASPXPageIndexMode ASPXPageIndexMode
	{
		get
		{
			InitWeb();
			if ((m_lFlags & 0x800) != 0)
			{
				return WebASPXPageIndexMode.Always;
			}
			if ((m_lFlags & 0x1000) != 0)
			{
				return WebASPXPageIndexMode.Never;
			}
			return WebASPXPageIndexMode.Automatic;
		}
		set
		{
			InitWeb();
			switch (value)
			{
			case WebASPXPageIndexMode.Always:
				m_lFlags |= 2048;
				m_lFlags &= -4097;
				break;
			case WebASPXPageIndexMode.Never:
				m_lFlags |= 4096;
				m_lFlags &= -2049;
				break;
			default:
				m_lFlags &= -4097;
				m_lFlags &= -2049;
				break;
			}
			m_bIsDirty = true;
		}
	}

	/// <summary>Gets a Boolean value that specifies whether the .aspx pages of the Web site are automatically indexed.</summary>
	/// <returns>true if ASPX pages are automatically indexed; false otherwise.</returns>
	public bool ASPXPageIndexed
	{
		get
		{
			if (ASPXPageIndexMode == WebASPXPageIndexMode.Automatic)
			{
				return AllowAutomaticASPXPageIndexing;
			}
			return ASPXPageIndexMode == WebASPXPageIndexMode.Always;
		}
	}

	/// <summary>Gets or sets the associated owner groups of the Web site. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPGroup" /> object that represents the associated owner group.</returns>
	[ClientCallable]
	public SPGroup AssociatedOwnerGroup
	{
		get
		{
			if (HasUniqueRoleAssignments)
			{
				EnsureAssociatedGroupInited();
				return m_ownerGroup;
			}
			return FirstUniqueAncestorWeb.AssociatedOwnerGroup;
		}
		set
		{
			if (HasUniqueRoleAssignments)
			{
				EnsureAssociatedGroupInited();
				m_ownerGroup = value;
				AddToAssociatedGroupList(m_ownerGroup, addAtBegin: false);
				return;
			}
			throw new InvalidOperationException(SPResource.GetString("AssociatedGroupsSetterNoUniquePerms"));
		}
	}

	/// <summary>Gets the users who have been given contribute permissions to the Web site. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPGroup" /> object that represents the group of users who have been given contribute permissions to the Web site.</returns>
	[ClientCallable]
	public SPGroup AssociatedMemberGroup
	{
		get
		{
			if (HasUniqueRoleAssignments)
			{
				EnsureAssociatedGroupInited();
				return m_memberGroup;
			}
			return FirstUniqueAncestorWeb.AssociatedMemberGroup;
		}
		set
		{
			if (HasUniqueRoleAssignments)
			{
				EnsureAssociatedGroupInited();
				m_memberGroup = value;
				AddToAssociatedGroupList(m_memberGroup, addAtBegin: true);
				return;
			}
			throw new InvalidOperationException(SPResource.GetString("AssociatedGroupsSetterNoUniquePerms"));
		}
	}

	/// <summary>Gets or sets the associated visitor group of the Web site. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPGroup" /> object that represents the associated visitor group.</returns>
	[ClientCallable]
	public SPGroup AssociatedVisitorGroup
	{
		get
		{
			if (HasUniqueRoleAssignments)
			{
				EnsureAssociatedGroupInited();
				return m_visitorGroup;
			}
			return FirstUniqueAncestorWeb.AssociatedVisitorGroup;
		}
		set
		{
			if (HasUniqueRoleAssignments)
			{
				EnsureAssociatedGroupInited();
				m_visitorGroup = value;
				AddToAssociatedGroupList(m_visitorGroup, addAtBegin: false);
				return;
			}
			throw new InvalidOperationException(SPResource.GetString("AssociatedGroupsSetterNoUniquePerms"));
		}
	}

	/// <summary>Gets a list of the groups that are associated with the Web site.</summary>
	/// <returns>A System.Collections.IList interface that provides a list of the groups that are associated with the Web site.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.InterfaceType)]
	public IList<SPGroup> AssociatedGroups
	{
		get
		{
			if (HasUniqueRoleAssignments)
			{
				EnsureAssociatedGroupInited();
				return m_associatedGroupList;
			}
			return FirstUniqueAncestorWeb.AssociatedGroups;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the site has unique permissions.</summary>
	/// <returns>true if the Web site has unique permissions; otherwise, false.</returns>
	[Obsolete("Use the HasUniqueRoleAssignments property or BreakRoleInheritance() and ResetRoleInheritance() methods instead")]
	public bool HasUniquePerm
	{
		get
		{
			return HasUniqueRoleAssignments;
		}
		set
		{
			if (value)
			{
				SecurableObjectImpl.BreakRoleInheritance(copyRoleAssignments: true, clearSubscopes: false);
			}
			else
			{
				SecurableObjectImpl.ResetRoleInheritance();
			}
		}
	}

	/// <summary>Use the <see cref="P:Microsoft.SharePoint.SPWeb.RoleDefinitions" /> property to get the collection of role definitions for a Web site. In Windows SharePoint Services 2.0, the Roles property was used to get the collection of site groups on the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRoleCollection" /> object that represents the site groups.</returns>
	[Obsolete("Use the RoleDefinitions property instead")]
	public SPRoleCollection Roles => new SPRoleCollection(this);

	/// <summary>Gets the collection of permissions for the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPPermissionCollection" /> object that represents the permissions.</returns>
	[Obsolete("Use the RoleAssignments property instead")]
	public SPPermissionCollection Permissions => new SPPermissionCollection(this, this);

	internal SPWeb(SPSite site, string url)
	{
		SPWebConstructor(site, url, bExactWebUrl: false, null);
	}

	internal SPWeb(SPSite site, string url, bool bExactWebUrl)
	{
		SPWebConstructor(site, url, bExactWebUrl, null);
	}

	internal SPWeb(SPSite site, string url, bool bExactWebUrl, bool bInit)
	{
		SPWebConstructor(site, url, bExactWebUrl, null);
		if (bInit)
		{
			InitWeb();
		}
	}

	internal SPWeb(SPSite site, string url, bool bExactWebUrl, SPRequest request)
	{
		SPWebConstructor(site, url, bExactWebUrl, request);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	private void SPWebConstructor(SPSite site, string url, bool bExactWebUrl, SPRequest request)
	{
		m_Site = site;
		m_strDefaultUrl = url;
		m_Request = request;
		m_bExactWebUrl = bExactWebUrl;
		site.AddToOpenedWebs(this);
		m_RequestOwnedByThisWeb = request == null;
		if (m_Request != null)
		{
			m_RequestId = request.m_AllocationId;
		}
	}

	/// <summary>Closes the Web site at the end of a request and releases resources.</summary>
	public void Close()
	{
		if (m_closed)
		{
			return;
		}
		if (m_bFirstUniqueAncestorWebInited && m_FirstUniqueAncestorWeb != null && !object.ReferenceEquals(m_FirstUniqueAncestorWeb, this))
		{
			m_FirstUniqueAncestorWeb.Dispose();
			m_bFirstUniqueAncestorWebInited = false;
			m_FirstUniqueAncestorWeb = null;
		}
		if (m_Site != null && this == m_Site.m_rootWeb)
		{
			m_Site.ResetRootWebOnDispose();
		}
		if (m_ctsAll != null)
		{
			foreach (SPContentType item in m_ctsAll)
			{
				item.CloseWebAsNecessary();
			}
		}
		Invalidate(SPContentTypeClass.Field);
		Invalidate(SPContentTypeClass.Type);
		if (m_Site != null)
		{
			m_Site.RemoveFromOpenedWebs(this);
		}
		if (m_AppTiles != null)
		{
			((IDisposable)m_AppTiles).Dispose();
			m_AppTiles = null;
		}
		Invalidate();
		m_closed = true;
	}

	/// <summary>Releases all unmanaged resources that are used by the Web site object.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Dispose()
	{
		Close();
	}

	internal void ClearFeatures()
	{
		ClearFeatureSessionCache(SPFeatureScope.Web);
		m_Features = null;
	}

	internal void ClearFeatureSessionCache(SPFeatureScope scope)
	{
		Request.ClearFeatureSessionCache(Url, (int)scope);
	}

	internal SPFeatureQueryResultCollection QueryFeatures(bool needsUpgrade)
	{
		SPFeatureScope featureScope = SPFeatureScope.Web;
		GetFeaturesState state = new GetFeaturesState(featureScope, SPSolutionLevel.Active, needsUpgrade);
		IEnumerator<SPFeature> enumerator = new SPWebFeatureEnumerator(state, this);
		return new SPFeatureQueryResultCollection(enumerator);
	}

	internal void FlushFeatureDefinitions()
	{
		m_WebFeatureDefinitionProvider = null;
	}

	internal void EnsureWorkflowInformation()
	{
		EnsureWorkflowInformation(retrieveAssociations: true, retrieveWorkflows: true);
	}

	internal void EnsureWorkflowInformation(bool retrieveAssociations, bool retrieveWorkflows)
	{
		SPListItem.GWFDI gWFDI = SPListItem.GWFDI.None;
		if (retrieveAssociations && (m_workflowAssociations == null || m_workflowAssociations.IsDirty))
		{
			gWFDI |= SPListItem.GWFDI.WebAssoc;
		}
		if (retrieveWorkflows && (m_workflows == null || m_workflows.IsDirty))
		{
			gWFDI |= SPListItem.GWFDI.Workflows;
		}
		if (gWFDI == SPListItem.GWFDI.None)
		{
			return;
		}
		uint pdwColCountSiteAssoc = 0u;
		uint pdwRowCountSiteAssoc = 0u;
		object pvarDataSetSiteAssoc = null;
		uint pdwColCountWorkflows = 0u;
		uint pdwRowCountWorkflows = 0u;
		object pvarDataSetWorkflows = null;
		Request.GetWorkflowDataForSiteAsSafeArrays(Url, (int)gWFDI, 4095, 0, out pdwColCountSiteAssoc, out pdwRowCountSiteAssoc, out pvarDataSetSiteAssoc, out pdwColCountWorkflows, out pdwRowCountWorkflows, out pvarDataSetWorkflows);
		if ((gWFDI & SPListItem.GWFDI.WebAssoc) != SPListItem.GWFDI.None)
		{
			if (m_workflowAssociations == null)
			{
				m_workflowAssociations = new SPWebWorkflowAssociationCollection(this);
			}
			m_workflowAssociations.InitFromArrData(pdwColCountSiteAssoc, pdwRowCountSiteAssoc, pvarDataSetSiteAssoc);
		}
		if ((gWFDI & SPListItem.GWFDI.Workflows) != SPListItem.GWFDI.None)
		{
			if (m_workflows == null)
			{
				m_workflows = new SPWorkflowCollection(this);
			}
			m_workflows.InitFromArrData(pdwColCountWorkflows, pdwRowCountWorkflows, pvarDataSetWorkflows);
		}
	}

	internal void InvalidateWorkflowTemplates()
	{
		m_workflowTemplates = null;
	}

	internal void InvalidateListTemplates()
	{
		m_ListTemplates = null;
	}

	/// <summary>Returns the collection of localizations for the Web site for the specified culture. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPLocalizationCollection" /> object that represents the localizations.</returns>
	/// <param name="cultureInfo">A CultureInfo object that represents culture information. </param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPLocalizationCollection GetFieldLocalizations(CultureInfo cultureInfo)
	{
		if (cultureInfo == null)
		{
			throw new ArgumentNullException("cultureInfo");
		}
		if (cultureInfo.LCID == Language && m_locsFlds != null)
		{
			return m_locsFlds;
		}
		using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
		{
			try
			{
				SPFile file = Site.RootWeb.GetFile("_fields/resources/_fields." + cultureInfo.Name + ".resx");
				SPLocalizationCollection sPLocalizationCollection = new SPLocalizationCollection(file);
				if (file.Exists)
				{
					sPLocalizationCollection.Load(file);
				}
				if (cultureInfo == Locale)
				{
					m_locsFlds = sPLocalizationCollection;
				}
				return sPLocalizationCollection;
			}
			catch (UnauthorizedAccessException)
			{
				return null;
			}
		}
	}

	private void SetAlternateUICultures(string strAlternateMUICultures, bool fClearLcidMap)
	{
		InitWeb();
		m_strAlternateMUICultures = strAlternateMUICultures;
		m_bIsDirty = true;
		if (fClearLcidMap)
		{
			m_lcidCIMap = null;
		}
	}

	[ClientCallable(Name = "AddSupportedUILanguage")]
	internal void AddSupportedUILanguage_Client(int lcid)
	{
		CultureInfo cultureInfo = new CultureInfo(lcid);
		AddSupportedUICulture(cultureInfo);
	}

	[ClientCallable(Name = "RemoveSupportedUILanguage")]
	internal void RemoveSupportedUILanguage_Client(int lcid)
	{
		CultureInfo cultureInfo = new CultureInfo(lcid);
		RemoveSupportedUICulture(cultureInfo);
	}

	public void AddSupportedUICulture(CultureInfo cultureInfo)
	{
		InitLcidCIMap();
		if (!m_lcidCIMap.ContainsKey(cultureInfo.LCID))
		{
			m_lcidCIMap.Add(cultureInfo.LCID, cultureInfo);
			SetAlternateUICultures(IntArrayToMUICulturesString(m_lcidCIMap.Keys), fClearLcidMap: false);
		}
	}

	public void RemoveSupportedUICulture(CultureInfo cultureInfo)
	{
		if (cultureInfo.LCID != (int)Language)
		{
			InitLcidCIMap();
			if (m_lcidCIMap.ContainsKey(cultureInfo.LCID))
			{
				m_lcidCIMap.Remove(cultureInfo.LCID);
				SetAlternateUICultures(IntArrayToMUICulturesString(m_lcidCIMap.Keys), fClearLcidMap: false);
			}
		}
	}

	private void InitLcidCIMap()
	{
		if (m_lcidCIMap != null)
		{
			return;
		}
		m_lcidCIMap = new Dictionary<int, CultureInfo>();
		m_lcidCIMap.Add((int)Language, LanguageCulture);
		if (string.IsNullOrEmpty(AlternateUICultures))
		{
			return;
		}
		string[] array = AlternateUICultures.Split(';');
		for (int i = 0; i < array.Length; i++)
		{
			int num = Convert.ToInt32(array[i], CultureInfo.InvariantCulture);
			if (!m_lcidCIMap.ContainsKey(num))
			{
				m_lcidCIMap.Add(num, new CultureInfo(num, useUserOverride: false));
			}
		}
	}

	private string IntArrayToMUICulturesString(IEnumerable<int> array)
	{
		bool flag = true;
		StringBuilder stringBuilder = new StringBuilder(500);
		foreach (int item in array)
		{
			if (item != (int)Language)
			{
				if (!flag)
				{
					stringBuilder.Append(';');
				}
				stringBuilder.Append(item.ToString(CultureInfo.InvariantCulture));
				flag = false;
			}
		}
		return stringBuilder.ToString();
	}

	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	[ClientCallableExceptionConstraint(FixedId = "a", ErrorType = typeof(UnauthorizedAccessException), Condition = "Access is denied. User does not have permission to send notifications.")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	internal string ProcessExternalNotification(Stream stream)
	{
		HttpContext current = HttpContext.Current;
		if (current == null)
		{
			ULS.SendTraceTag(1454492u, ULSCat.msoulscat_WSS_BusinessData, ULSTraceLevel.Verbose, "ExternalSubscription feature is not activated in web ");
			throw new InvalidOperationException(SPResource.GetString("ProcessExternalNotificationContext"));
		}
		ULS.SendTraceTag(2111638u, ULSCat.msoulscat_WSS_BusinessData, ULSTraceLevel.Medium, "Inside SPWeb.ProcessExternalNotification");
		ExternalNotification externalNotification = new ExternalNotification(this, SPAlternateUrl.ContextUri, stream);
		return externalNotification.Process();
	}

	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	internal Stream ExecuteRemoteLOB(Stream inputStream)
	{
		return HybridService.ExecuteRemoteLOB(inputStream);
	}

	/// <param name="language"></param>
	/// <param name="allResources"></param>
	/// <param name="outputFile"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	public void ExportUserResources(CultureInfo language, bool allResources, Stream outputFile)
	{
		if (language == null)
		{
			throw new ArgumentNullException("language");
		}
		if (outputFile == null)
		{
			throw new ArgumentNullException("outputFile");
		}
		ValidateForExportImport(language, isExport: true);
		using SPChunkedStream sPChunkedStream = ExportUserResources(language.LCID, !allResources);
		byte[] buffer = new byte[sPChunkedStream.ChunkSize];
		int num = 0;
		do
		{
			num = sPChunkedStream.Read(buffer, 0, sPChunkedStream.ChunkSize);
			outputFile.Write(buffer, 0, num);
		}
		while (num > 0);
	}

	/// <param name="language"></param>
	/// <param name="inputFile"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	public void ImportUserResources(CultureInfo language, Stream inputFile)
	{
		if (language == null)
		{
			throw new ArgumentNullException("language");
		}
		if (inputFile == null)
		{
			throw new ArgumentNullException("inputFile");
		}
		ValidateForExportImport(language, isExport: false);
		ImportUserResources(language.LCID, inputFile);
	}

	private void ValidateForExportImport(CultureInfo language, bool isExport)
	{
		if (!IsMultilingual)
		{
			throw new InvalidOperationException(SPResource.GetString("TranslationsNonMultilingual"));
		}
		SPRegionalSettings regionalSettings = RegionalSettings;
		if (CurrentUser != null && CurrentUser.RegionalSettings != null)
		{
			regionalSettings = CurrentUser.RegionalSettings;
		}
		SPLanguageCollection installedLanguages = regionalSettings.InstalledLanguages;
		if (installedLanguages.Count <= 1)
		{
			throw new InvalidOperationException(SPResource.GetString("TranslationsNonMultilingual"));
		}
		bool flag = false;
		foreach (SPLanguage item in installedLanguages)
		{
			if (item.LCID == language.LCID)
			{
				flag = true;
				break;
			}
		}
		if (!flag)
		{
			throw new InvalidOperationException(SPResource.GetString("TranslationsNonInstalledLanguage"));
		}
		bool flag2 = false;
		foreach (int alternateUILcid in AlternateUILcids)
		{
			if (language.LCID == alternateUILcid)
			{
				flag2 = true;
				break;
			}
		}
		if (!((!isExport) ? flag2 : (flag2 || language.LCID == Language)))
		{
			throw new InvalidOperationException(SPResource.GetString("TranslationsInvalidLanguage"));
		}
	}

	internal SPChunkedStream ExportUserResources(int selectedLcid, bool onlyUntranslated)
	{
		using (new SPSecurityOnOperationScope(SPSecurity.SPOperationCode.ExportWebUserResources, this))
		{
			SqlSession sqlSession = Site.SqlSession;
			XmlTextWriter xmlTextWriter = null;
			SPChunkedStream sPChunkedStream = new SPChunkedStream();
			xmlTextWriter = new XmlTextWriter(sPChunkedStream, Encoding.UTF8);
			xmlTextWriter.WriteStartDocument();
			xmlTextWriter.WriteStartElement("root");
			xmlTextWriter.WriteRaw("<!-- \r\n    Microsoft ResX Schema \r\n    \r\n    Version 2.0\r\n    \r\n    The primary goals of this format is to allow a simple XML format \r\n    that is mostly human readable. The generation and parsing of the \r\n    various data types are done through the TypeConverter classes \r\n    associated with the data types.\r\n    \r\n    Example:\r\n    \r\n    ... ado.net/XML headers & schema ...\r\n    <resheader name=\"resmimetype\">text/microsoft-resx</resheader>\r\n    <resheader name=\"version\">2.0</resheader>\r\n    <resheader name=\"reader\">System.Resources.ResXResourceReader, System.Windows.Forms, ...</resheader>\r\n    <resheader name=\"writer\">System.Resources.ResXResourceWriter, System.Windows.Forms, ...</resheader>\r\n    <data name=\"Name1\"><value>this is my long string</value><comment>this is a comment</comment></data>\r\n    <data name=\"Color1\" type=\"System.Drawing.Color, System.Drawing\">Blue</data>\r\n    <data name=\"Bitmap1\" mimetype=\"application/x-microsoft.net.object.binary.base64\">\r\n        <value>[base64 mime encoded serialized .NET Framework object]</value>\r\n    </data>\r\n    <data name=\"Icon1\" type=\"System.Drawing.Icon, System.Drawing\" mimetype=\"application/x-microsoft.net.object.bytearray.base64\">\r\n        <value>[base64 mime encoded string representing a byte array form of the .NET Framework object]</value>\r\n        <comment>This is a comment</comment>\r\n    </data>\r\n                \r\n    There are any number of \"resheader\" rows that contain simple \r\n    name/value pairs.\r\n    \r\n    Each data row contains a name, and value. The row also contains a \r\n    type or mimetype. Type corresponds to a .NET class that support \r\n    text/value conversion through the TypeConverter architecture. \r\n    Classes that don't support this are serialized and stored with the \r\n    mimetype set.\r\n    \r\n    The mimetype is used for serialized objects, and tells the \r\n    ResXResourceReader how to depersist the object. This is currently not \r\n    extensible. For a given mimetype the value must be set accordingly:\r\n    \r\n    Note - application/x-microsoft.net.object.binary.base64 is the format \r\n    that the ResXResourceWriter will generate, however the reader can \r\n    read any of the formats listed below.\r\n    \r\n    mimetype: application/x-microsoft.net.object.binary.base64\r\n    value   : The object must be serialized with \r\n            : System.Runtime.Serialization.Formatters.Binary.BinaryFormatter\r\n            : and then encoded with base64 encoding.\r\n    \r\n    mimetype: application/x-microsoft.net.object.soap.base64\r\n    value   : The object must be serialized with \r\n            : System.Runtime.Serialization.Formatters.Soap.SoapFormatter\r\n            : and then encoded with base64 encoding.\r\n\r\n    mimetype: application/x-microsoft.net.object.bytearray.base64\r\n    value   : The object must be serialized into a byte array \r\n            : using a System.ComponentModel.TypeConverter\r\n            : and then encoded with base64 encoding.\r\n    -->\r\n  <xsd:schema id=\"root\" xmlns=\"\" xmlns:xsd=\"http://www.w3.org/2001/XMLSchema\" xmlns:msdata=\"urn:schemas-microsoft-com:xml-msdata\">\r\n    <xsd:import namespace=\"http://www.w3.org/XML/1998/namespace\" />\r\n    <xsd:element name=\"root\" msdata:IsDataSet=\"true\">\r\n      <xsd:complexType>\r\n        <xsd:choice maxOccurs=\"unbounded\">\r\n          <xsd:element name=\"metadata\">\r\n            <xsd:complexType>\r\n              <xsd:sequence>\r\n                <xsd:element name=\"value\" type=\"xsd:string\" minOccurs=\"0\" />\r\n              </xsd:sequence>\r\n              <xsd:attribute name=\"name\" use=\"required\" type=\"xsd:string\" />\r\n              <xsd:attribute name=\"type\" type=\"xsd:string\" />\r\n              <xsd:attribute name=\"mimetype\" type=\"xsd:string\" />\r\n              <xsd:attribute ref=\"xml:space\" />\r\n            </xsd:complexType>\r\n          </xsd:element>\r\n          <xsd:element name=\"assembly\">\r\n            <xsd:complexType>\r\n              <xsd:attribute name=\"alias\" type=\"xsd:string\" />\r\n              <xsd:attribute name=\"name\" type=\"xsd:string\" />\r\n            </xsd:complexType>\r\n          </xsd:element>\r\n          <xsd:element name=\"data\">\r\n            <xsd:complexType>\r\n              <xsd:sequence>\r\n                <xsd:element name=\"value\" type=\"xsd:string\" minOccurs=\"0\" msdata:Ordinal=\"1\" />\r\n                <xsd:element name=\"comment\" type=\"xsd:string\" minOccurs=\"0\" msdata:Ordinal=\"2\" />\r\n              </xsd:sequence>\r\n              <xsd:attribute name=\"name\" type=\"xsd:string\" use=\"required\" msdata:Ordinal=\"1\" />\r\n              <xsd:attribute name=\"type\" type=\"xsd:string\" msdata:Ordinal=\"3\" />\r\n              <xsd:attribute name=\"mimetype\" type=\"xsd:string\" msdata:Ordinal=\"4\" />\r\n              <xsd:attribute ref=\"xml:space\" />\r\n            </xsd:complexType>\r\n          </xsd:element>\r\n          <xsd:element name=\"resheader\">\r\n            <xsd:complexType>\r\n              <xsd:sequence>\r\n                <xsd:element name=\"value\" type=\"xsd:string\" minOccurs=\"0\" msdata:Ordinal=\"1\" />\r\n              </xsd:sequence>\r\n              <xsd:attribute name=\"name\" type=\"xsd:string\" use=\"required\" />\r\n            </xsd:complexType>\r\n          </xsd:element>\r\n        </xsd:choice>\r\n      </xsd:complexType>\r\n    </xsd:element>\r\n  </xsd:schema>\r\n  <resheader name=\"resmimetype\">\r\n    <value>text/microsoft-resx</value>\r\n  </resheader>\r\n  <resheader name=\"version\">\r\n    <value>2.0</value>\r\n  </resheader>\r\n  <resheader name=\"reader\">\r\n    <value>System.Resources.ResXResourceReader, System.Windows.Forms, Version=2.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089</value>\r\n  </resheader>\r\n  <resheader name=\"writer\">\r\n    <value>System.Resources.ResXResourceWriter, System.Windows.Forms, Version=2.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089</value>\r\n  </resheader>");
			WriteDataElement(xmlTextWriter, "ExportedLanguage", selectedLcid.ToString(CultureInfo.InvariantCulture), null);
			using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetResourcesAtScope(Site.ID, ID, selectedLcid, onlyUntranslated ? true : false))
			{
				using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sPSqlCommand);
				while (sqlDataReader.Read())
				{
					Guid guid = sqlDataReader.GetGuid(0);
					string text = sqlDataReader.GetString(1);
					bool boolean = sqlDataReader.GetBoolean(2);
					string text2 = sqlDataReader.GetString(3);
					string name = guid.ToString("N") + text;
					string value = text2;
					string comment = (boolean ? "Multiple lines of text" : "Single line of text");
					WriteDataElement(xmlTextWriter, name, value, comment);
				}
			}
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteEndDocument();
			xmlTextWriter.Flush();
			sPChunkedStream.Position = 0L;
			return sPChunkedStream;
		}
	}

	internal void ImportUserResources(int lcid, Stream inputFile)
	{
		if (inputFile == null)
		{
			throw new ArgumentNullException("inputFile");
		}
		using (new SPSecurityOnOperationScope(SPSecurity.SPOperationCode.UpdateWebUserResources, this))
		{
			XmlTextReader xmlTextReader = null;
			try
			{
				xmlTextReader = new XmlTextReader(inputFile);
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				TransactionalSqlSession transactionalSqlSession = null;
				try
				{
					transactionalSqlSession = Site.CreateTransactionalSession();
					transactionalSqlSession.MinimumCommandTimeout = 30;
					int num = 0;
					int num2 = 50;
					string text = null;
					string text2 = null;
					string text3 = null;
					bool flag = false;
					using (SPSqlCommand sPSqlCommand = new SPSqlCommand())
					{
						while (xmlTextReader.Read())
						{
							if (xmlTextReader.LocalName.Equals("data", StringComparison.OrdinalIgnoreCase))
							{
								text = null;
								if (xmlTextReader.MoveToAttribute("name"))
								{
									text = xmlTextReader.Value;
								}
								xmlTextReader.MoveToElement();
							}
							else if (xmlTextReader.LocalName.Equals("value", StringComparison.OrdinalIgnoreCase))
							{
								text2 = xmlTextReader.ReadString();
								if (IsDataLanguage(text))
								{
									ValidateImportLanguage(text2, lcid);
									flag = true;
								}
							}
							else if (xmlTextReader.LocalName.Equals("comment", StringComparison.OrdinalIgnoreCase) && !string.IsNullOrEmpty(text) && !IsDataLanguage(text))
							{
								if (!flag)
								{
									throw new InvalidOperationException(SPResource.GetString("TranslationsMissingLanguage"));
								}
								text3 = xmlTextReader.ReadString();
								ProcessImportResourceData(text, text3, out var listId, out var resourceName, out var bitType);
								sPSqlCommand.AppendExecCommand("proc_SetSecondaryResourceAtScope", Site.ID, ID, listId, resourceName, bitType ? 1 : 0, lcid, bitType ? "NULL" : text2, bitType ? text2 : "NULL");
								num++;
								if (num > num2)
								{
									transactionalSqlSession.ExecuteNonQuery(sPSqlCommand);
									sPSqlCommand.SetQuery(string.Empty);
									num = 0;
								}
								text = null;
								text2 = null;
								text3 = null;
							}
						}
						if (num > 0)
						{
							transactionalSqlSession.ExecuteNonQuery(sPSqlCommand);
						}
					}
					transactionalSqlSession.Commit();
					transactionalSqlSession.Dispose();
					transactionalSqlSession = null;
				}
				finally
				{
					if (transactionalSqlSession != null)
					{
						transactionalSqlSession.Rollback();
						transactionalSqlSession.Dispose();
						transactionalSqlSession = null;
					}
				}
			}
			finally
			{
				xmlTextReader?.Close();
			}
		}
	}

	private static void WriteDataElement(XmlTextWriter writer, string name, string value, string comment)
	{
		writer.WriteStartElement("data");
		writer.WriteAttributeString("name", name);
		writer.WriteElementString("value", value);
		writer.WriteElementString("comment", comment);
		writer.WriteEndElement();
	}

	private static bool IsDataLanguage(string dataName)
	{
		return string.Compare(dataName, "ExportedLanguage", StringComparison.OrdinalIgnoreCase) == 0;
	}

	private static void ValidateImportLanguage(string languageString, int selectedLcid)
	{
		int num = int.Parse(languageString, CultureInfo.InvariantCulture);
		if (num != selectedLcid)
		{
			throw new InvalidOperationException(SPResource.GetString("TranslationsMismatchLanguage"));
		}
	}

	private static void ProcessImportResourceData(string name, string comment, out Guid listId, out string resourceName, out bool bitType)
	{
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentOutOfRangeException("name");
		}
		if (string.IsNullOrEmpty(comment))
		{
			throw new ArgumentOutOfRangeException("comment");
		}
		bool flag = false;
		listId = Guid.Empty;
		resourceName = null;
		bitType = false;
		string text = comment.Trim();
		if (text.Equals("Multiple lines of text", StringComparison.OrdinalIgnoreCase))
		{
			bitType = true;
		}
		else if (text.Equals("Single line of text", StringComparison.OrdinalIgnoreCase))
		{
			bitType = false;
		}
		else
		{
			flag = true;
		}
		if (name.Length <= 32)
		{
			flag = true;
		}
		if (!flag)
		{
			try
			{
				listId = new Guid(name.Substring(0, 32));
			}
			catch (FormatException)
			{
				flag = true;
			}
			catch (ArgumentException)
			{
				flag = true;
			}
			catch (OverflowException)
			{
				flag = true;
			}
		}
		if (!flag)
		{
			resourceName = name.Substring(32);
			if (string.IsNullOrEmpty(resourceName))
			{
				flag = true;
			}
		}
		if (flag)
		{
			throw new InvalidOperationException(SPResource.GetString("TranslationsInvalidFormat"));
		}
	}

	private void EnsureSPRequest()
	{
		if (m_Request == null)
		{
			if (m_closed)
			{
				ULS.SendTraceTag(959473782u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "{0}", ("Detected use of SPRequest for previously closed SPWeb object.  Please close SPWeb objects when you are done with all objects obtained from them, but not before.  SPRequest ID: " + m_RequestId == null) ? "(null)" : (m_RequestId.ToString() + " Stack trace: " + Microsoft.SharePoint.Utilities.SPUtility.StackTraceString(2)));
			}
			InitializeSPRequest();
		}
	}

	internal void Invalidate()
	{
		ReleasePinnedResource();
		InvalidateRequest();
		m_bInited = false;
		m_bPublicPropertiesInited = false;
		m_Url = null;
		m_appWebUrl = null;
		m_nonAppHostHeaderUrl = null;
	}

	private void InvalidateRequest()
	{
		if (m_Request != null)
		{
			if (m_RequestOwnedByThisWeb)
			{
				m_Request.Dispose();
			}
			m_Request = null;
		}
	}

	public SPUser AddApplicationPrincipal(string logonName, bool allowBrowseUserInfo, bool requireRequestToken)
	{
		if (CurrentUser == null || !CurrentUser.IsSiteAdmin)
		{
			SPGlobal.HandleUnauthorizedAccessException(new UnauthorizedAccessException());
		}
		SPPrincipalInfo sPPrincipalInfo = Microsoft.SharePoint.Utilities.SPUtility.ResolvePrincipal(this, logonName, SPPrincipalType.User, SPPrincipalSource.Windows | SPPrincipalSource.MembershipProvider | SPPrincipalSource.RoleProvider, null, inputIsEmailOnly: false);
		if (sPPrincipalInfo == null)
		{
			throw new ArgumentOutOfRangeException("logonName");
		}
		SPUser byLoginNoThrow = SiteUsers.GetByLoginNoThrow(sPPrincipalInfo.LoginName);
		if (byLoginNoThrow != null)
		{
			if (byLoginNoThrow.IsApplicationPrincipal)
			{
				return byLoginNoThrow;
			}
			throw new SPException(SPResource.GetString("ApplicationPrincipalUserExistsWithSameLogOnName"));
		}
		USERINFOFLAGS uSERINFOFLAGS = USERINFOFLAGS.USERINFOFLAGS_APPUSER;
		if (!allowBrowseUserInfo)
		{
			uSERINFOFLAGS |= USERINFOFLAGS.USERINFOFLAGS_NOBROWSEUSERINFO;
		}
		if (requireRequestToken)
		{
			uSERINFOFLAGS |= USERINFOFLAGS.USERINFOFLAGS_REQUIREREQUESTTOKEN;
		}
		byte[] ppsaSystemId = null;
		Request.EnsureUserExists(Url, sPPrincipalInfo.LoginName, sPPrincipalInfo.Email, sPPrincipalInfo.DisplayName, string.Empty, sPPrincipalInfo.Mobile, (int)uSERINFOFLAGS, bIsRole: false, bSendEmail: false, bForceAdd: false, ref ppsaSystemId, bImportDeleted: false, out var _);
		SiteUsers.ClearAllVars();
		return SiteUsers[sPPrincipalInfo.LoginName];
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPUserToken" />.</returns>
	/// <param name="userName"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPUserToken GetUserToken(string userName)
	{
		CheckPermissions(SPBasePermissions.EnumeratePermissions);
		return new SPUserToken(Request.GetUserToken(Url, userName));
	}

	/// <summary>Checks whether the specified login name belongs to a valid user of the Web site, and if the login name does not already exist, adds it to the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents the user.</returns>
	/// <param name="logonName">A string that contains the login name.</param>
	[ClientCallableMethod(Name = "EnsureUser", CacheReturnValue = false)]
	public SPUser EnsureUser(string logonName)
	{
		try
		{
			SPUser byLoginNoThrow = SiteUsers.GetByLoginNoThrow(logonName);
			if (byLoginNoThrow != null)
			{
				return byLoginNoThrow;
			}
		}
		catch
		{
		}
		if (!DoesUserHavePermissions(SPBasePermissions.BrowseUserInfo))
		{
			SPGlobal.HandleUnauthorizedAccessException(new UnauthorizedAccessException());
		}
		SPPrincipalInfo sPPrincipalInfo = Microsoft.SharePoint.Utilities.SPUtility.ResolvePrincipalInternal(this, null, null, logonName, SPPrincipalType.User | SPPrincipalType.SecurityGroup, SPPrincipalSource.All, null, inputIsEmailOnly: false, alwaysAddWindowsResolver: true);
		if (sPPrincipalInfo == null)
		{
			throw new SPException(SPResource.GetString("UserCouldNotBeFound", logonName));
		}
		if (sPPrincipalInfo.PrincipalId < 0)
		{
			SiteUsers.Add(sPPrincipalInfo.LoginName, sPPrincipalInfo.Email, sPPrincipalInfo.DisplayName, string.Empty);
		}
		return SiteUsers[sPPrincipalInfo.LoginName];
	}

	private void InitializeSPRequest()
	{
		m_Request = SPGlobal.CreateSPRequestAndSetIdentity(Site, string.Format(CultureInfo.InvariantCulture, "SPWeb: {0}", new object[1] { m_strDefaultUrl }), !Site.AdministratorOperationMode, m_strDefaultUrl, Site.AdministratorOperationMode, Site.ImpersonatedUserToken, Site.AppPrincipalToken, Site.UserFullLoginName, Site.IgnoreTokenTimeout, Site.AsAnonymous);
		Site.PreinitializeServer(m_Request);
		if (m_bExactWebUrl)
		{
			m_Request.SetExactWebUrlFlag(m_bExactWebUrl);
		}
		m_RequestId = m_Request.m_AllocationId;
	}

	[ClientCallableMethod(ClientLibraryTargets = ClientLibraryTargets.RESTful, Name = "GetContextWebThemeData", OperationType = OperationType.Read, RequiredRight = ResourceRight.None)]
	internal static string GetContextWebThemeData()
	{
		if (HttpContext.Current == null)
		{
			throw new InvalidOperationException();
		}
		if (SPContext.Current == null || SPContext.Current.Web == null)
		{
			return null;
		}
		return SPContext.Current.Web.ThemeData;
	}

	/// <summary>Applies a theme to a Web site.</summary>
	/// <param name="strNewTheme">A string that contains the template ID of a theme that is specified in the SPTHEMES.XML file of the \\Program Files\Common Files\Microsoft Shared\Web Server Extensions\12\TEMPLATE\LAYOUTS\Locale_ID folder.</param>
	[Obsolete("This method applies to SharePoint 2007 theming and is no longer functional", false)]
	[SubsetCallableIncludeObsoleteMember]
	public void ApplyTheme(string strNewTheme)
	{
	}

	[ClientCallableMethod]
	public void ApplyTheme([ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)][ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(Type = ClientCallableConstraintType.ServerRelativeUrl)] string colorPaletteUrl, [ClientCallableConstraint(Type = ClientCallableConstraintType.ServerRelativeUrl)] string fontSchemeUrl, [ClientCallableConstraint(Type = ClientCallableConstraintType.ServerRelativeUrl)] string backgroundImageUrl, bool shareGenerated)
	{
		if (string.IsNullOrEmpty(colorPaletteUrl))
		{
			throw new ArgumentNullException("colorPaletteUrl");
		}
		SPFile fileFromThisOrRootWeb = GetFileFromThisOrRootWeb(colorPaletteUrl);
		if (fileFromThisOrRootWeb == null || !fileFromThisOrRootWeb.Exists)
		{
			throw new FileNotFoundException(SPResource.GetString(CultureInfo.CurrentUICulture, "ThemeFileNotFound", "colorPaletteUrl"), colorPaletteUrl);
		}
		SPFile sPFile = null;
		if (!string.IsNullOrEmpty(fontSchemeUrl))
		{
			sPFile = GetFileFromThisOrRootWeb(fontSchemeUrl);
			if (sPFile == null || !sPFile.Exists)
			{
				throw new FileNotFoundException(SPResource.GetString(CultureInfo.CurrentUICulture, "ThemeFileNotFound", "fontSchemeUrl"), fontSchemeUrl);
			}
		}
		Uri result = null;
		if (!string.IsNullOrEmpty(backgroundImageUrl) && !Uri.TryCreate(backgroundImageUrl, UriKind.RelativeOrAbsolute, out result))
		{
			throw new UriFormatException("backgroundImageUrl");
		}
		SPTheme sPTheme = SPTheme.Open(null, fileFromThisOrRootWeb, sPFile, result);
		sPTheme.ApplyTo(this, shareGenerated);
	}

	private bool ThemedFilesAvailableForCurrentLocale(string themedStylesFolderUrl)
	{
		bool result = true;
		if (!string.IsNullOrEmpty(themedStylesFolderUrl) && ThemingUtils.DetectMissingThemedCss)
		{
			string strUrl = themedStylesFolderUrl + "/" + Thread.CurrentThread.CurrentUICulture.LCID.ToString(CultureInfo.InvariantCulture) + ".themedlcid";
			SPBasePermissions permsAdded = SPBasePermissions.Open | SPBasePermissions.UseRemoteAPIs;
			using (new SPSecurity.GrantAdditionalPermissionsInScope(permsAdded))
			{
				result = GetFileFromThisOrRootWeb(strUrl)?.Exists ?? false;
			}
		}
		return result;
	}

	internal string BuildCustomizedCssFileListForExport()
	{
		string customizedCssFiles = CustomizedCssFiles;
		if (string.IsNullOrEmpty(customizedCssFiles))
		{
			return null;
		}
		string[] separator = new string[1] { ";#" };
		string[] array = null;
		array = customizedCssFiles.Split(separator, StringSplitOptions.RemoveEmptyEntries);
		if (array == null || array.Length == 0)
		{
			return null;
		}
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(";#");
		string[] array2 = array;
		foreach (string text in array2)
		{
			stringBuilder.Append(text);
			if (!text.EndsWith(".css", StringComparison.Ordinal))
			{
				stringBuilder.Append(".css");
			}
			stringBuilder.Append(";#");
		}
		return stringBuilder.ToString();
	}

	internal string GetRequestAccessEmail()
	{
		InitWebPublic();
		return m_strRequestAccessEmail;
	}

	internal void SetRequestAccessEmailOnImport(string value)
	{
		SPGlobal.FilterNullSize(value, 255, "RequestAccessEmail");
		Request.SetRequestAccessInfo(Url, null, 0u, bGrantRequestAccess: true, value.Trim());
	}

	private void EnsureSiteClientTag()
	{
		if (!((int?)m_siteClientTag).HasValue)
		{
			m_siteClientTag = Request.GetSiteClientTag(m_strDefaultUrl);
		}
	}

	[ClientCallableMethod(Name = "IncrementSiteClientTag")]
	internal void IncrementSiteClientTag()
	{
		if (UserIsSiteAdmin)
		{
			try
			{
				EnsureSiteClientTag();
				using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_IncrementSiteClientTag(Site.ID))
				{
					Site.SqlSession.ExecuteNonQuery(sPSqlCommand);
				}
				if (((int?)m_siteClientTag).HasValue)
				{
					m_siteClientTag++;
				}
				return;
			}
			catch (Exception ex)
			{
				ULS.SendExceptionTag(7694339u, ULSCat.msoulscat_WSS_General, ex, "IncrementSiteClientTag failed for site: {0} via web: {1}", Site.ID, ID);
				throw;
			}
		}
		SPGlobal.HandleUnauthorizedAccessException(new UnauthorizedAccessException());
	}

	internal void SetAuthor(SPUser author)
	{
		InitWeb();
		if (author != null)
		{
			SPUser sPUser = SiteUsers[author.LoginName];
			if (sPUser != null && sPUser.Sid == author.Sid)
			{
				m_AuthorID = (uint)sPUser.ID;
				m_bIsDirty = true;
			}
		}
	}

	public void AddProperty(object key, object value)
	{
		AllProperties.Add(key, value);
	}

	public void DeleteProperty(object key)
	{
		AllProperties.Remove(key);
	}

	public void SetProperty(object key, object value)
	{
		AllProperties[key] = value;
	}

	public object GetProperty(object key)
	{
		return AllProperties[key];
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool TrySetAppDatabaseStorageState(SPAppDatabaseStorageState expectedState, SPAppDatabaseStorageState newState)
	{
		ULS.SendTraceTag(4257614u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPWeb.TrySetAppDatabaseStorageState: Setting StorageState(expected:'{0}', new:'{1}') for app (id:'{2}', db:'{3}').", expectedState, newState, AppInstanceId, AppDatabaseName);
		EnsureValidDatabaseApp();
		bool flag = Request.CheckSetAppDatabaseStorageState(Url, (int)expectedState, (int)newState);
		ULS.SendTraceTag(4257615u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPWeb.TrySetAppDatabaseStorageState: isSuccess = '{0}'.", flag);
		if (flag)
		{
			m_appDatabaseStorageState = newState;
		}
		return flag;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool TrySetAppDatabaseAsAccessed()
	{
		string text = DateTime.UtcNow.ToString("d", DateTimeFormatInfo.InvariantInfo);
		ULS.SendTraceTag(4257616u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPWeb.TrySetAppDatabaseAsAccessed: Setting LastAccessedDate = '{0}' for app (id:'{1}', db:'{2}').", text, AppInstanceId, AppDatabaseName);
		EnsureValidDatabaseApp();
		bool flag = Request.SetAppDatabaseLastAccessedDate(Url, text);
		ULS.SendTraceTag(4257617u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPWeb.TrySetAppDatabaseAsAccessed: isSuccess = '{0}'.", flag);
		if (flag)
		{
			m_appDatabaseLastAccessedDate = text;
		}
		return flag;
	}

	private void EnsureValidDatabaseApp()
	{
		if (string.IsNullOrWhiteSpace(AppInstanceId.ToString()) || string.IsNullOrWhiteSpace(AppDatabaseName))
		{
			throw new NotSupportedException(SPResource.GetString("UpdatesToThisFieldNotAllowed"));
		}
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPAppInstance GetAppInstanceById(Guid appInstanceId)
	{
		return SPAppCatalog.GetAppInstance(this, appInstanceId);
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public IList<SPAppInstance> GetAppInstancesByProductId(Guid productId)
	{
		return SPAppCatalog.GetAppInstancesByProductId(this, productId);
	}

	[ClientCallableMethod(ReturnObjectIdentity = true)]
	[ClientCallable]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPAppInstance LoadAndInstallAppInSpecifiedLocale(Stream appPackageStream, int installationLocaleLCID)
	{
		if (appPackageStream == null)
		{
			throw new ArgumentNullException("appPackageStream");
		}
		return LoadApp(appPackageStream, doInstall: true, installationLocaleLCID);
	}

	[ClientCallableMethod(ReturnObjectIdentity = true)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPAppInstance LoadApp(Stream appPackageStream, int installationLocaleLCID)
	{
		if (appPackageStream == null)
		{
			throw new ArgumentNullException("appPackageStream");
		}
		SPAppInstance sPAppInstance = LoadApp(appPackageStream, doInstall: false, installationLocaleLCID);
		sPAppInstance.EnsureOAuthAppId(this);
		return sPAppInstance;
	}

	private SPAppInstance LoadApp(Stream appPackageStream, bool doInstall, int installationLocaleLCID)
	{
		CultureInfo installationLocale;
		try
		{
			installationLocale = new CultureInfo(installationLocaleLCID);
		}
		catch (CultureNotFoundException ex)
		{
			throw new ArgumentException(ex.Message, "installationLocaleLCID");
		}
		SPApp sPApp = SPApp.LoadAppWithRemoteChecks(this, appPackageStream);
		Guid appInstanceId = sPApp.CreateAppInstance(this, installationLocale);
		SPAppInstance appInstance = SPAppCatalog.GetAppInstance(this, appInstanceId);
		if (doInstall)
		{
			appInstance.Install();
		}
		return appInstance;
	}

	[ClientCallableMethod(ReturnObjectIdentity = true)]
	[ClientCallable]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPAppInstance LoadAndInstallApp(Stream appPackageStream)
	{
		return LoadAndInstallAppInSpecifiedLocale(appPackageStream, CultureInfo.InvariantCulture.LCID);
	}

	internal bool HasListsWithUniquePermissions()
	{
		SPListCollection sPListCollection = new SPListCollection(this, getFGPLists: true);
		foreach (SPList item in sPListCollection)
		{
			if (item.BaseTemplate != SPListTemplateType.WebTemplateCatalog && item.BaseTemplate != SPListTemplateType.WebPartCatalog && item.BaseTemplate != SPListTemplateType.ListTemplateCatalog && item.BaseTemplate != SPListTemplateType.SolutionCatalog && item.BaseTemplate != SPListTemplateType.UserInformation && item.BaseTemplate != SPListTemplateType.MasterPageCatalog && !item.Hidden && (item.HasUniqueRoleAssignments || item.HasUniqueScopes))
			{
				return true;
			}
		}
		return false;
	}

	/// <summary>Removes the external security provider for the Web site. </summary>
	[Obsolete("External Security Provider is obsolete.")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void RemoveExternalSecurityProvider()
	{
		if (HasExternalSecurityProvider)
		{
			m_tHasExternalSecurityProvider = TriState.False;
			m_strExternalSecurityProviderSetting = null;
			Request.RemoveExternalSecurityProvider(Url);
			m_webVersion++;
		}
	}

	private void InitLocaleAndLanguageCulture()
	{
		if (!m_bInited && !m_bPublicPropertiesInited)
		{
			return;
		}
		try
		{
			if (m_LanguageCulture == null)
			{
				m_LanguageCulture = new CultureInfo((int)m_nLanguage, useUserOverride: false);
			}
			if (m_Locale == null)
			{
				m_Locale = new CultureInfo(m_lcid, useUserOverride: false);
			}
		}
		catch (Exception)
		{
		}
	}

	private string GetLocaleInfoForWeb(ushort LCType)
	{
		if (m_LocaleInfoObj == null)
		{
			m_LocaleInfoObj = SPRegionalSettings.GetLocaleInfo(this);
		}
		int length = m_LocaleInfoObj.GetLength(1);
		int num = 0;
		for (int i = 0; i < length; i++)
		{
			if ((ushort)m_LocaleInfoObj[0, i] == LCType)
			{
				num = i;
				break;
			}
		}
		return (string)m_LocaleInfoObj[1, num];
	}

	[SharePointPermission(SecurityAction.Demand, UnsafeSaveOnGet = true)]
	private void SetAllowUnsafeUpdates(bool allowUnsafeUpdates)
	{
		Request.SetIgnoreCanary(allowUnsafeUpdates);
	}

	[SharePointPermission(SecurityAction.Demand, UnsafeSaveOnGet = true)]
	private void SetIgnoreCheckOutLock(bool bIgnoreCheckoutLock)
	{
		Request.SetIgnoreCheckoutLock(bIgnoreCheckoutLock);
		m_bIgnoreLock = bIgnoreCheckoutLock;
	}

	private string ValidateAndCanonicalizeCssFileName(string cssFile)
	{
		if (string.IsNullOrEmpty(cssFile))
		{
			throw new SPException(SPResource.GetString("InvalidCssReference"));
		}
		string text = cssFile.ToLower(CultureInfo.InvariantCulture);
		int num = text.IndexOf(".css");
		if (num < 0)
		{
			throw new SPException(SPResource.GetString("InvalidCssReference"));
		}
		return cssFile.Substring(0, num);
	}

	internal bool CustomizedCss(string cssFile)
	{
		InitWebPublic();
		if (m_strCustomizedCssFileList != null)
		{
			string text = ValidateAndCanonicalizeCssFileName(cssFile);
			string text2 = ";#";
			text2 += text;
			text2 += ";#";
			return m_strCustomizedCssFileList.IndexOf(text2) >= 0;
		}
		return false;
	}

	/// <summary>Customizes the specified style sheet for the Web site.</summary>
	/// <param name="cssFile">A string that contains the name of the style sheet (.css) file.</param>
	public void CustomizeCss(string cssFile)
	{
		AddCustomizedCssFileToList(cssFile, unghostCssFile: true);
	}

	internal void AddCustomizedCssFileToList(string cssFile, bool unghostCssFile)
	{
		InitWeb();
		if (m_bMUIEnabled)
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowSPExceptionWithTraceTag(1719039544u, ULSCat.msoulscat_WSS_General, "CustomCssIncompatibleWithMUI");
		}
		string text = ValidateAndCanonicalizeCssFileName(cssFile);
		bool flag = CustomizedCss(cssFile);
		if (unghostCssFile)
		{
			Request.CustomizeCssFile(Url, cssFile);
		}
		SQM.DpIncrementOne(SQMDP.DATAID_CSSCUSTOMIZED);
		if (!flag)
		{
			string text2 = m_strCustomizedCssFileList;
			if (string.IsNullOrEmpty(text2))
			{
				text2 = ";#";
			}
			text2 += text;
			text2 += ";#";
			m_strCustomizedCssFileList = text2;
			m_bIsDirty = true;
		}
	}

	/// <summary>Reverts style sheet customization of a file to the default style sheet.</summary>
	/// <param name="cssFile"></param>
	public void RevertCss(string cssFile)
	{
		InitWeb();
		if (!string.IsNullOrEmpty(m_strCustomizedCssFileList))
		{
			string text = ValidateAndCanonicalizeCssFileName(cssFile);
			string text2 = ";#";
			text2 += text;
			string text3 = m_strCustomizedCssFileList.Replace(text2, "");
			if (Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(text3, ";#"))
			{
				text3 = null;
			}
			m_strCustomizedCssFileList = text3;
			m_bIsDirty = true;
			SQM.DpIncrementOne(SQMDP.DATAID_CSSREVERTED);
		}
	}

	/// <summary>Validates the form digest control that is used in the current request.</summary>
	/// <returns>true if the form digest control is valid, otherwise, false.</returns>
	public bool ValidateFormDigest()
	{
		HttpContext current = HttpContext.Current;
		if (current == null)
		{
			return true;
		}
		if (HttpContext.Current.Items["FormDigestValidated"] != null)
		{
			return true;
		}
		if (Request.ValidateFormDigest(Url, null))
		{
			current.Items["FormDigestValidated"] = true;
			return true;
		}
		return false;
	}

	internal void SetSomeProperties(string strParentServerRelativeUrl, string strName, string strServiceRelUrl, Guid guidWebId, uint nLanguage, string strTitle, string strDescription, string strCreated, string strLastModified, TriState tUserIsWebAdmin, int nWebTemplate, string strWebTemplateName, short nProvisionConfig, short nMeetingCount, Guid guidParentWebId, int nUIVersion, int nFlags, string strMasterUrl, string strCustomMasterUrl, Guid? appInstanceId)
	{
		if (strParentServerRelativeUrl == "/")
		{
			m_strServerRelativeUrl = "/" + strServiceRelUrl;
		}
		else if (strServiceRelUrl.Length == 0)
		{
			m_strServerRelativeUrl = strParentServerRelativeUrl;
		}
		else
		{
			m_strServerRelativeUrl = strParentServerRelativeUrl + "/" + strServiceRelUrl;
		}
		m_strName = strName;
		m_guidId = guidWebId;
		m_guidParentWebId = guidParentWebId;
		m_nLanguage = nLanguage;
		m_strTitle = strTitle;
		m_strDescription = strDescription;
		if (strCreated != null && strLastModified != null)
		{
			m_TimeCreated = DateTime.SpecifyKind(Microsoft.SharePoint.Utilities.SPUtility.CreateDateTimeFromSqlString(strCreated), DateTimeKind.Utc);
			m_TimeLastModified = DateTime.SpecifyKind(Microsoft.SharePoint.Utilities.SPUtility.CreateDateTimeFromSqlString(strLastModified), DateTimeKind.Utc);
			m_bExtendedProperties = true;
		}
		m_tUserIsWebAdmin = tUserIsWebAdmin;
		m_nWebTemplateId = nWebTemplate;
		m_strWebTemplate = strWebTemplateName;
		m_nProvisionConfig = nProvisionConfig;
		m_nMeetingCount = nMeetingCount;
		m_uiVersion = nUIVersion;
		m_lFlags = nFlags;
		m_strMasterUrl = strMasterUrl;
		m_strCustomMasterUrl = strCustomMasterUrl;
		m_appInstanceId = appInstanceId;
		m_bIsDirty = true;
	}

	private void FetchExtendedProperties()
	{
		using (new SPSecurityOnOperationScope(SPSecurity.SPOperationCode.GetWebExtendedProperties, this))
		{
			SqlSession sqlSession = Site.ContentDatabase.SqlSession;
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetWebExtendedMetaData(Site.ID, ID);
			SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection);
			if (sqlDataReader.Read())
			{
				m_TimeCreated = (DateTime)sqlDataReader[0];
				m_TimeCreated = DateTime.SpecifyKind(m_TimeCreated, DateTimeKind.Utc);
				if (!sqlDataReader.IsDBNull(1))
				{
					m_TimeLastModified = (DateTime)sqlDataReader[1];
				}
				else
				{
					m_TimeLastModified = m_TimeCreated;
				}
				m_TimeLastModified = DateTime.SpecifyKind(m_TimeLastModified, DateTimeKind.Utc);
				m_bExtendedProperties = true;
			}
			sqlDataReader.Close();
		}
	}

	internal void SetMondoProcHint(int hint)
	{
		Request.SetMondoProcHint(hint);
	}

	internal void SetRequestLCID(uint lcid)
	{
		Request.SetRequestLCID(lcid);
	}

	private void InitWeb()
	{
		if (!m_bInited)
		{
			uint pnLocale = 0u;
			ulong ppermMask = 0uL;
			ushort pnTimeZone = 0;
			bool bTime = false;
			short pnCalendarType = 0;
			short pnAdjustHijriDays = 0;
			short pnCollation = 0;
			uint pnCollationLCID = 0u;
			short pnAltCalendarType = 0;
			bool pbShowWeeks = false;
			short pnFirstWeekOfYear = 0;
			uint pnFirstDayOfWeek = 0u;
			short pnWorkDays = 0;
			short pnWorkDayStartHour = 0;
			short pnWorkDayEndHour = 0;
			object pvarUser = null;
			int plSiteSchemaMajorVersion = 0;
			int plSiteSchemaMinorVersion = 0;
			int plSiteSchemaBuildVersion = 0;
			int plSiteSchemaRevisionVersion = 0;
			bool pfIsEvalSite = false;
			Guid pgSourceSiteId = Guid.Empty;
			Guid pgEvalSiteId = Guid.Empty;
			DateTime pdtExpirationDate = DateTime.MaxValue;
			DateTime pdtReminderDate = DateTime.MinValue;
			Guid pguidAppProductId = Guid.Empty;
			long pllDiskQuota = -1L;
			long pllDiskUsed = -1L;
			long pllDiskWarning = -1L;
			ulong pulCacheFlags = 0uL;
			int pminCacheAge = -1;
			int plRootWebTemplateId = -1;
			long pllSiteFlags = -1L;
			Request.OpenWeb(m_strDefaultUrl, out m_strServerRelativeUrl, out m_strTitle, out m_strDescription, out m_strTitleResourceId, out m_strDescriptionResourceId, out m_guidId, out m_TimeCreated, out m_strRequestAccessEmail, out m_webVersion, out m_guidScopeId, out m_AuthorID, out m_nLanguage, out pnLocale, out pnTimeZone, out bTime, out pnCollation, out pnCollationLCID, out pnCalendarType, out pnAdjustHijriDays, out pnAltCalendarType, out pbShowWeeks, out pnFirstWeekOfYear, out pnFirstDayOfWeek, out pnWorkDays, out pnWorkDayStartHour, out pnWorkDayEndHour, out m_nMeetingCount, out m_lFlags, out m_bPortalMember, out m_strPortalUrl, out m_strPortalName, out m_nWebTemplateId, out var pnProvisionConfig, out m_strTheme, out m_strThemeCSSUrl, out m_strThemedCssFolderUrl, out m_strAlternateCSSUrl, out m_strCustomizedCssFileList, out m_strCustomJSUrl, out m_strAlternateHeaderUrl, out m_strMasterUrl, out m_strCustomMasterUrl, out m_strSiteLogoUrl, out m_strSiteLogoDescription, out pvarUser, out m_UserIsSiteAuditor, out ppermMask, out m_UserIsSiteAdmin, out m_HasUniquePerm, out m_guidUserInfoListId, out m_guidNavParentWebId, out var plSiteFlags, out var pdtLastContentChange, out var pdtLastSecurityChange, out m_strWelcomePage, out m_bOverwriteMUICultures, out m_bMUIEnabled, out m_strAlternateMUICultures, out plSiteSchemaMajorVersion, out plSiteSchemaMinorVersion, out plSiteSchemaBuildVersion, out plSiteSchemaRevisionVersion, out m_uiVersion, out m_clientTag, out pfIsEvalSite, out pgSourceSiteId, out pdtExpirationDate, out pgEvalSiteId, out pguidAppProductId, out m_remoteAppUrlString, out m_oauthAppId, out m_appDatabaseName, out m_appDatabaseServerReferenceId, out m_appDatabaseTargetApplicationId, out m_appDatabaseLastAccessedDate, out var pnAppDatabaseStorageState, out m_appWebDomainId, out var plUpgradeFlags, out pdtReminderDate, out var pmaskDeny, out pllDiskQuota, out pllDiskUsed, out pllDiskWarning, out var pulminutesSinceDenyMaskUpdate, out var pbstrDenyMaskGroupId, out pulCacheFlags, out pminCacheAge, out plRootWebTemplateId, out pllSiteFlags);
			m_appInstanceId = pguidAppProductId;
			m_nProvisionConfig = pnProvisionConfig;
			m_appDatabaseStorageState = (SPAppDatabaseStorageState)pnAppDatabaseStorageState;
			InitCurrentUser(pvarUser, m_UserIsSiteAuditor);
			if (m_Site.ServerRelativeUrl == m_strServerRelativeUrl && m_Site.m_rootWeb == null)
			{
				m_Site.m_rootWeb = this;
			}
			m_Site.SetLastContentModifiedDate(pdtLastContentChange);
			m_Site.SetLastSecurityModifiedDate(pdtLastSecurityChange);
			m_Site.InitSiteUpgradeProperties(plUpgradeFlags, pfIsEvalSite, pgSourceSiteId, pdtExpirationDate, pgEvalSiteId, plSiteSchemaMajorVersion, plSiteSchemaMinorVersion, plSiteSchemaBuildVersion, plSiteSchemaRevisionVersion, pdtReminderDate);
			m_bPortalSettingsInited = true;
			m_Site.InitPortalServerSettings(m_strPortalUrl, m_strPortalName);
			m_lcid = (int)pnLocale;
			m_spRegionalSettings = new SPRegionalSettings(this, m_lcid, pnTimeZone, bTime, pnCalendarType, pnAdjustHijriDays, pnCollation, pnCollationLCID, pnAltCalendarType, pbShowWeeks, pnFirstWeekOfYear, pnFirstDayOfWeek, pnWorkDays, pnWorkDayStartHour, pnWorkDayEndHour, bIsUserRegionalSetting: false);
			m_AnonymousMask = (SPBasePermissions)ppermMask;
			m_bInited = true;
			m_closed = false;
			m_Site.Flags = (SPSite.BitField)plSiteFlags;
			m_Site.Flags2 = (SPSite.SiteFlags2Field)pllSiteFlags;
			m_Site.SetQuota(pllDiskQuota, pllDiskWarning, pllDiskUsed, pulCacheFlags, plRootWebTemplateId);
			if (m_bSetThreadCultureAfterInit)
			{
				InitLocaleAndLanguageCulture();
				Microsoft.SharePoint.WebPartPages.Utility.SetThreadCulture(this);
			}
			SPAppRequestContext.SetResolvedHostHeaderAppIdentifierIfNecessary(m_Site, Request, m_strDefaultUrl);
			ReloadAppSiteDomainPrefixFromLookupSiteInfo();
			if (m_nWebTemplateId == -1)
			{
				ULS.SendTraceTag(5601094u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Invalid WebTemplateId for {0} after initialization.", m_strDefaultUrl);
			}
			bool isTenantStore = m_nWebTemplateId == 10043;
			m_SubscriptionCache = new SPSiteSubscriptionCache(this, pulCacheFlags, pminCacheAge, isTenantStore);
			m_SubscriptionCache.EnsureCache();
			m_Site.CacheDenyMask((SPBasePermissions)pmaskDeny, pulminutesSinceDenyMaskUpdate, pbstrDenyMaskGroupId, isTenantStore);
		}
	}

	private void InitWebPublic()
	{
		if (!m_bInited && !m_bPublicPropertiesInited)
		{
			int plSiteSchemaMajorVersion = 0;
			int plSiteSchemaMinorVersion = 0;
			int plSiteSchemaBuildVersion = 0;
			int plSiteSchemaRevisionVersion = 0;
			object pvarUser = null;
			bool pfIsEvalSite = false;
			Guid pgSourceSiteId = Guid.Empty;
			Guid pgEvalSiteId = Guid.Empty;
			DateTime pdtExpirationDate = DateTime.MaxValue;
			DateTime pdtReminderDate = DateTime.MinValue;
			Guid pguidAppInstanceId = Guid.Empty;
			long pllDiskQuota = -1L;
			long pllDiskUsed = -1L;
			long pllDiskWarning = -1L;
			ulong pulCacheFlags = 0uL;
			int pminCacheAge = -1;
			int plRootWebTemplateId = -1;
			long pllSiteFlags = -1L;
			Request.OpenWebInternal(m_strDefaultUrl, out m_guidId, out m_TimeCreated, out m_strRequestAccessEmail, out m_webVersion, out m_strServerRelativeUrl, out m_nLanguage, out var pnLocale, out m_strTheme, out m_strThemeCSSUrl, out m_strThemedCssFolderUrl, out m_strAlternateCSSUrl, out m_strCustomizedCssFileList, out m_strCustomJSUrl, out m_strAlternateHeaderUrl, out m_strMasterUrl, out m_strCustomMasterUrl, out m_strSiteLogoUrl, out m_strSiteLogoDescription, out pvarUser, out m_UserIsSiteAuditor, out var plSiteFlags, out m_bOverwriteMUICultures, out m_bMUIEnabled, out m_strAlternateMUICultures, out plSiteSchemaMajorVersion, out plSiteSchemaMinorVersion, out plSiteSchemaBuildVersion, out plSiteSchemaRevisionVersion, out m_uiVersion, out m_clientTag, out pfIsEvalSite, out pgSourceSiteId, out pdtExpirationDate, out pgEvalSiteId, out pguidAppInstanceId, out m_remoteAppUrlString, out m_oauthAppId, out m_appDatabaseName, out m_appDatabaseServerReferenceId, out m_appDatabaseTargetApplicationId, out m_appDatabaseLastAccessedDate, out var pnAppDatabaseStorageState, out m_appWebDomainId, out var plUpgradeFlags, out pdtReminderDate, out var pdtLastContentChange, out var pdtLastSecurityChange, out var pmaskDeny, out pllDiskQuota, out pllDiskUsed, out pllDiskWarning, out var pulminutesSinceDenyMaskUpdate, out var pbstrDenyMaskGroupId, out pulCacheFlags, out pminCacheAge, out m_nWebTemplateId, out plRootWebTemplateId, out pllSiteFlags);
			m_appInstanceId = pguidAppInstanceId;
			m_appDatabaseStorageState = (SPAppDatabaseStorageState)pnAppDatabaseStorageState;
			InitCurrentUser(pvarUser, m_UserIsSiteAuditor);
			if (m_Site.ServerRelativeUrl == m_strServerRelativeUrl && m_Site.m_rootWeb == null)
			{
				m_Site.m_rootWeb = this;
			}
			m_Site.SetLastContentModifiedDate(pdtLastContentChange);
			m_Site.SetLastSecurityModifiedDate(pdtLastSecurityChange);
			m_Site.InitSiteUpgradeProperties(plUpgradeFlags, pfIsEvalSite, pgSourceSiteId, pdtExpirationDate, pgEvalSiteId, plSiteSchemaMajorVersion, plSiteSchemaMinorVersion, plSiteSchemaBuildVersion, plSiteSchemaRevisionVersion, pdtReminderDate);
			m_Site.Flags = (SPSite.BitField)plSiteFlags;
			m_Site.Flags2 = (SPSite.SiteFlags2Field)pllSiteFlags;
			m_Site.SetQuota(pllDiskQuota, pllDiskWarning, pllDiskUsed, pulCacheFlags, plRootWebTemplateId);
			m_lcid = (int)pnLocale;
			m_bPublicPropertiesInited = true;
			m_closed = false;
			if (m_bSetThreadCultureAfterInit)
			{
				InitLocaleAndLanguageCulture();
				Microsoft.SharePoint.WebPartPages.Utility.SetThreadCulture(this);
			}
			SPAppRequestContext.SetResolvedHostHeaderAppIdentifierIfNecessary(m_Site, Request, m_strDefaultUrl);
			ReloadAppSiteDomainPrefixFromLookupSiteInfo();
			if (m_nWebTemplateId == -1)
			{
				ULS.SendTraceTag(5601095u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Invalid WebTemplateId for {0} after initialization.", m_strDefaultUrl);
			}
			bool isTenantStore = m_nWebTemplateId == 10043;
			m_SubscriptionCache = new SPSiteSubscriptionCache(this, pulCacheFlags, pminCacheAge, isTenantStore);
			m_SubscriptionCache.EnsureCache();
			m_Site.CacheDenyMask((SPBasePermissions)pmaskDeny, pulminutesSinceDenyMaskUpdate, pbstrDenyMaskGroupId, isTenantStore);
		}
		m_bPublicPropertiesInited = true;
	}

	internal void SetThreadCultureAfterInit()
	{
		m_bSetThreadCultureAfterInit = true;
		if (m_bInited || m_bPublicPropertiesInited)
		{
			InitLocaleAndLanguageCulture();
			Microsoft.SharePoint.WebPartPages.Utility.SetThreadCulture(this);
		}
	}

	private void InitCurrentUser(object user, bool isSiteAuditor)
	{
		if (m_CurrentUser == null && user != null)
		{
			object[,] arrUsersData = (object[,])user;
			m_CurrentUser = new SPUser(this, this, null, arrUsersData, 0u, 0, string.Empty, null, SPUserCollectionType.UCT_SiteUsers, SPUserCollectionFlags.UCF_Nil, isSiteAuditor);
			Site.UpdateTokenForSystemAccount(m_CurrentUser);
		}
	}

	/// <summary>Returns the title of the Web site.</summary>
	/// <returns>A string that contains the title of the Web site.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		return Title;
	}

	internal string UpgradeString()
	{
		return string.Format(CultureInfo.InvariantCulture, "{0} Url={1}", new object[2]
		{
			GetType().Name,
			Url
		});
	}

	/// <summary>Applies the specified site definition object or site template object to the Web site that has no template applied to it.</summary>
	/// <param name="webTemplate">An <see cref="T:Microsoft.SharePoint.SPWebTemplate" /> object that represents the site definition or site template.</param>
	public void ApplyWebTemplate(SPWebTemplate webTemplate)
	{
		ApplyWebTemplate(webTemplate, null, SPFeatureDependencyErrorBehavior.ThrowOnFirstError, out var _);
	}

	internal void ApplyWebTemplate(SPWebTemplate webTemplate, Page page, SPFeatureDependencyErrorBehavior featureDependencyErrorBehavior, out ICollection<SPFeatureDependencyError> featureDependencyErrors)
	{
		if (webTemplate == null)
		{
			throw new ArgumentNullException("webTemplate");
		}
		if (webTemplate.CompatibilityLevel != Site.CompatibilityLevel)
		{
			ULS.SendTraceTag(2446336u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "UI incompatibility! Template('{0}').CompatibilityLevel='{1}', Web('{2}').Site.CompatibilityLevel='{3}'", webTemplate.Name, webTemplate.CompatibilityLevel, Url, Site.CompatibilityLevel);
			string userFriendlyProductVersion = Microsoft.SharePoint.Utilities.SPUtility.GetUserFriendlyProductVersion(webTemplate.CompatibilityLevel);
			string userFriendlyProductVersion2 = Microsoft.SharePoint.Utilities.SPUtility.GetUserFriendlyProductVersion(Site.CompatibilityLevel);
			string strMessage = SPResource.GetString("WebTemplate_IncompatibleUI", userFriendlyProductVersion, userFriendlyProductVersion2);
			throw new SPException(strMessage);
		}
		SPFeatureWebTemplate sPFeatureWebTemplate = webTemplate as SPFeatureWebTemplate;
		string text = null;
		bool bCreateFromSTP = sPFeatureWebTemplate?.IsGeneratedBySaveAsTemplate ?? false;
		text = ((sPFeatureWebTemplate != null) ? sPFeatureWebTemplate.WebTemplateName : webTemplate.Name);
		ULS.SendTraceTag(943025463u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Actual web template to apply to Url '{0}' is '{1}'", Url, text);
		if (IsMultilingual)
		{
			SPWebTemplate sPWebTemplate = ((sPFeatureWebTemplate != null) ? Site.GetWebTemplates(Language)[text] : webTemplate);
			if (!sPWebTemplate.SupportsMultilingualUI)
			{
				Microsoft.SharePoint.Utilities.SPUtility.ThrowSPExceptionWithTraceTag(1714893163u, ULSCat.msoulscat_WSS_General, "TemplateDoesNotSupportMUI");
			}
		}
		using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.AddAndCustomizePages))
		{
			ProvisionWebTemplate(webTemplate, text, sPFeatureWebTemplate, page, featureDependencyErrorBehavior, out featureDependencyErrors);
			m_Lists = null;
			SyncNewLists(bCreateFromSTP);
			SPList sitePagesLibrary = SitePagesLibrary;
			bool flag = sitePagesLibrary != null && 0 == sitePagesLibrary.ItemCount;
			if (Features.Count == 0)
			{
				ClearFeatures();
			}
			Guid featureId = new Guid("15A572C6-E545-4D32-897A-BAB6F5846E18");
			bool flag2 = Features[featureId] != null && Microsoft.SharePoint.Utilities.SPUtility.ShouldUpdateHomePageWithSiteFeed(this);
			if (sPFeatureWebTemplate == null && !webTemplate.IsCustomTemplate)
			{
				if (flag2)
				{
					SPFile file = GetFile("newsfeed.aspx");
					if (file != null && file.Exists)
					{
						file.Delete();
					}
					Features.Add(featureId, force: true);
				}
				else if (sitePagesLibrary != null && Features[new Guid("00BFEA71-D8FE-4FEC-8DAD-01C19A6E4053")] != null)
				{
					string localizedString = Microsoft.SharePoint.Utilities.SPUtility.GetLocalizedString("$Resources:core,WikiPageHomePageName;", "core", Language);
					string strUrl = sitePagesLibrary.RootFolder.ServerRelativeUrl + '/' + localizedString + ".aspx";
					SPFile file2 = GetFile(strUrl);
					if (file2.Exists)
					{
						Microsoft.SharePoint.Utilities.SPUtility.ProvisionWikiPageHomePage(file2);
					}
				}
			}
			if (flag)
			{
				Microsoft.SharePoint.Utilities.SPUtility.AddDefaultWikiContent(sitePagesLibrary);
			}
			m_strWebTemplate = text;
			if (IsRootWeb)
			{
				SPList sPList = null;
				sPList = GetCatalog(SPListTemplateType.SolutionCatalog);
				if (sPList != null)
				{
					sPList.EventReceivers.Add(SPEventReceiverType.ItemDeleting, typeof(SolutionGalleryEventReceiver).Assembly.FullName, typeof(SolutionGalleryEventReceiver).FullName);
					sPList.EventReceivers.Add(SPEventReceiverType.ItemUpdating, typeof(SolutionGalleryEventReceiver).Assembly.FullName, typeof(SolutionGalleryEventReceiver).FullName);
				}
				else
				{
					ULS.SendTraceTag(963012458u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "solution gallery does not exist in the root web");
				}
				sPList = GetCatalog(SPListTemplateType.MasterPageCatalog);
				if (sPList != null)
				{
					sPList.NeedUpdateSiteClientTag = true;
					sPList.Update();
				}
				else
				{
					ULS.SendTraceTag(919184u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "master page gallery does not exist in the root web");
				}
			}
		}
		if (Microsoft.SharePoint.Utilities.SPUtility.IsCompatibilityLevel15Up)
		{
			EnableAccessRequestsIfNeeded();
		}
	}

	private void EnableAccessRequestsIfNeeded()
	{
		if (string.IsNullOrWhiteSpace(RequestAccessEmail) && HasUniqueRoleAssignments && WebTemplateId != 3 && WebTemplateId != 16 && WebTemplateId != 17 && WebTemplateId != 18 && Site.WebApplication.RequestAccessEnabled)
		{
			RequestAccessEmail = "someone@example.com";
		}
	}

	private void ProvisionWebTemplate(SPWebTemplate webTemplate, string webTemplateToUse, SPFeatureWebTemplate featureWebTemplate, Page page, SPFeatureDependencyErrorBehavior featureDependencyErrorBehavior, out ICollection<SPFeatureDependencyError> featureDependencyErrors)
	{
		featureDependencyErrors = null;
		if (!string.IsNullOrEmpty(webTemplate.ProvisionAssembly) && !string.IsNullOrEmpty(webTemplate.ProvisionClass))
		{
			using (new SPMonitoredScope("Applying Custom Web Template: " + webTemplateToUse, 30000u, new SPSqlQueryCounter(), new SPRequestUsageCounter(3)))
			{
				EnsureLongOperation(page);
				DoProvisioningCallback(webTemplate.ProvisionAssembly, webTemplate.ProvisionClass, webTemplate.ProvisionData);
				return;
			}
		}
		using (new SPMonitoredScope("Applying Named Web Template: " + webTemplateToUse, 30000u, new SPSqlQueryCounter(), new SPRequestUsageCounter(3)))
		{
			if (featureWebTemplate != null)
			{
				bool flag = false;
				bool flag2 = false;
				string text = null;
				SPWebTemplateElement sPWebTemplateElement = null;
				text = LoadFeatureWebTemplateContent(featureWebTemplate, featureDependencyErrorBehavior, out featureDependencyErrors);
				if (featureDependencyErrorBehavior != SPFeatureDependencyErrorBehavior.CollectAllErrorsAndWarn || featureDependencyErrors == null)
				{
					EnsureLongOperation(page);
					sPWebTemplateElement = featureWebTemplate.FeatureWebTemplateElement;
					if (sPWebTemplateElement.ContainsDefaultLists.HasValue)
					{
						flag = sPWebTemplateElement.ContainsDefaultLists.Value;
					}
					if (sPWebTemplateElement.Subweb.HasValue)
					{
						flag2 = sPWebTemplateElement.Subweb.Value;
					}
					Request.ApplyWebTemplate(Url, text, flag2 ? 1 : 0, flag ? 1 : 0, (featureDependencyErrorBehavior == SPFeatureDependencyErrorBehavior.IgnoreAllErrors) ? 1 : 0, ref webTemplateToUse, out m_nWebTemplateId);
				}
			}
			else
			{
				EnsureLongOperation(page);
				Request.ApplyWebTemplate(Url, null, 0, 0, 0, ref webTemplateToUse, out m_nWebTemplateId);
			}
		}
	}

	private void EnsureLongOperation(Page page)
	{
		if (page != null)
		{
			SPLongOperation currentLongOperation = SPLongOperation.CurrentLongOperation;
			if (currentLongOperation == null)
			{
				currentLongOperation = new SPLongOperation();
				currentLongOperation.Begin();
			}
		}
	}

	/// <summary>Applies the specified site definition or site template to the Web site that has no template applied to it.</summary>
	/// <param name="strWebTemplate">A string that contains the name of the site definition or the file name of the site template, including the .stp extension.</param>
	[ClientCallableMethod(Name = "ApplyWebTemplate")]
	public void ApplyWebTemplate([ClientCallableParameter(Name = "webTemplate")] string strWebTemplate)
	{
		ApplyWebTemplate(strWebTemplate, null, SPFeatureDependencyErrorBehavior.ThrowOnFirstError, out var _);
	}

	internal void ApplyWebTemplate(string strWebTemplate, Page page, SPFeatureDependencyErrorBehavior featureDependencyErrorBehavior, out ICollection<SPFeatureDependencyError> featureDependencyErrors)
	{
		if (Site.WriteLocked || Site.ReadOnly)
		{
			throw new SPException(SPResource.GetString("FailedToApplyWebTemplateSinceSiteWriteLocked"));
		}
		SPWebTemplateCollection webTemplates = Site.GetWebTemplates(Language);
		SPWebTemplate sPWebTemplate = null;
		ULS.SendTraceTag(943025462u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Applying web template '{0}' on web url '{1}'", strWebTemplate, Url);
		sPWebTemplate = webTemplates[strWebTemplate];
		ApplyWebTemplate(sPWebTemplate, page, featureDependencyErrorBehavior, out featureDependencyErrors);
	}

	private string LoadFeatureWebTemplateContent(SPFeatureWebTemplate featureWebTemplate, SPFeatureDependencyErrorBehavior featureDependencyErrorBehavior, out ICollection<SPFeatureDependencyError> featureDependencyErrors)
	{
		string text = null;
		SPWebTemplateElement sPWebTemplateElement = null;
		SPFeatureDefinition sPFeatureDefinition = null;
		SPFeatureDefinitionContext sPFeatureDefinitionContext = null;
		string text2 = null;
		XmlDocument xmlDocument = null;
		if (featureWebTemplate == null)
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(943025464u, ULSCat.msoulscat_WSS_General, "templates", typeof(ArgumentNullException));
		}
		sPWebTemplateElement = featureWebTemplate.FeatureWebTemplateElement;
		if (sPWebTemplateElement == null)
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(943025465u, ULSCat.msoulscat_WSS_General, "element", typeof(ArgumentNullException));
		}
		sPWebTemplateElement.VerifyFeaturesInWebTemplate(this, featureDependencyErrorBehavior, out featureDependencyErrors);
		sPFeatureDefinition = sPWebTemplateElement.FeatureDefinition;
		if (null == sPFeatureDefinition)
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(943025505u, ULSCat.msoulscat_WSS_General, "definition", typeof(ArgumentNullException));
		}
		sPFeatureDefinitionContext = sPFeatureDefinition.SPFeatureDefinitionContext;
		text = sPWebTemplateElement.Name + Path.DirectorySeparatorChar + "onet.xml";
		xmlDocument = sPFeatureDefinitionContext.LoadFileAsLocalizedXmlDocument(sPFeatureDefinition, text, LanguageCulture);
		text2 = xmlDocument.OuterXml;
		if (string.IsNullOrEmpty(text2))
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowSPExceptionWithTraceTag(943025508u, ULSCat.msoulscat_WSS_General, "CannotFindFeatureWebTemplateXml", text, sPFeatureDefinition.Id.ToString("B"));
		}
		UpdateWebWithFeatureWebTemplateProperties(sPWebTemplateElement);
		return text2;
	}

	private void UpdateWebWithFeatureWebTemplateProperties(SPWebTemplateElement element)
	{
		if (string.IsNullOrEmpty(Title) && !string.IsNullOrEmpty(element.Title))
		{
			Title = element.Title;
		}
		if (string.IsNullOrEmpty(Description) && !string.IsNullOrEmpty(element.Description))
		{
			Description = element.Description;
		}
		if (element.PresenceEnabled.HasValue)
		{
			PresenceEnabled = element.PresenceEnabled.Value;
		}
		if (element.SyndicationEnabled.HasValue)
		{
			SyndicationEnabled = element.SyndicationEnabled.Value;
		}
		if (element.QuickLaunchEnabled.HasValue)
		{
			QuickLaunchEnabled = element.QuickLaunchEnabled.Value;
		}
		if (element.HideSiteContentsLink.HasValue)
		{
			HideSiteContentsLink = element.HideSiteContentsLink.Value;
		}
		if (element.TreeViewEnabled.HasValue)
		{
			TreeViewEnabled = element.TreeViewEnabled.Value;
		}
		if (element.EnableMinimalDownload.HasValue)
		{
			EnableMinimalDownload = element.EnableMinimalDownload.Value;
		}
		if (element.ParserEnabled.HasValue)
		{
			ParserEnabled = element.ParserEnabled.Value;
		}
		if (element.ExcludeFromOfflineClient.HasValue)
		{
			ExcludeFromOfflineClient = element.ExcludeFromOfflineClient.Value;
		}
		SPRegionalSettings sPRegionalSettings = new SPRegionalSettings(this);
		if (element.LocaleId.HasValue)
		{
			sPRegionalSettings.LocaleId = (uint)element.LocaleId.Value;
		}
		if (element.TimeZone.HasValue)
		{
			SPTimeZone timeZone = sPRegionalSettings.TimeZone;
			timeZone.ID = (ushort)element.TimeZone.Value;
		}
		if (element.CalendarType.HasValue)
		{
			sPRegionalSettings.CalendarType = (short)element.CalendarType.Value;
		}
		if (element.AdjustHijriDays.HasValue)
		{
			sPRegionalSettings.AdjustHijriDays = (short)element.AdjustHijriDays.Value;
		}
		if (element.Time24.HasValue)
		{
			sPRegionalSettings.Time24 = element.Time24.Value;
		}
		if (element.Collation.HasValue)
		{
			sPRegionalSettings.Collation = (short)element.Collation.Value;
		}
		if (!string.IsNullOrEmpty(element.AlternateCssUrl))
		{
			AlternateCssUrl = Microsoft.SharePoint.Utilities.SPUtility.UrlFromPrefixedUrlCore(element.AlternateCssUrl, ServerRelativeUrl, Site.ServerRelativeUrl);
		}
		string[] customizedCssFiles = element.CustomizedCssFiles;
		if (customizedCssFiles != null && customizedCssFiles.Length != 0)
		{
			string[] array = customizedCssFiles;
			foreach (string cssFile in array)
			{
				AddCustomizedCssFileToList(cssFile, unghostCssFile: false);
			}
		}
		if (!string.IsNullOrEmpty(element.CustomJSUrl))
		{
			CustomJSUrl = Microsoft.SharePoint.Utilities.SPUtility.UrlFromPrefixedUrlCore(element.CustomJSUrl, ServerRelativeUrl, Site.ServerRelativeUrl);
		}
		if (!string.IsNullOrEmpty(element.AlternateHeader))
		{
			AlternateHeader = element.AlternateHeader;
		}
		if (IsRootWeb && !string.IsNullOrEmpty(element.PortalName) && !string.IsNullOrEmpty(element.PortalUrl))
		{
			Site.PortalUrl = element.PortalUrl;
			Site.PortalName = element.PortalName;
		}
		Update();
	}

	private SPWeb CreateWeb(string strWebUrl)
	{
		InitWeb();
		return CreateWeb(strWebUrl, null, null, Language, WebTemplate, bCreateUniqueSubweb: true, bConvertIfThere: false, Guid.Empty);
	}

	private SPWeb CreateWeb(string strWebUrl, string strTitle, string strDescription, uint nLCID, string strWebTemplate, bool bCreateUniqueSubweb, bool bConvertIfThere, Guid appInstanceId)
	{
		using (new SPMonitoredScope("Creating SPWeb " + ((strTitle == null) ? "(NULL)" : strTitle), TraceSeverity.Medium, new SPSqlQueryCounter(0)))
		{
			SPGlobal.ValidateWebName(strWebUrl, bAcceptLeadingTrailingSlash: false);
			string strPrefix = ((ServerRelativeUrl.Length != 1) ? (ServerRelativeUrl + '/' + strWebUrl) : (ServerRelativeUrl + strWebUrl));
			if (Site.WebApplication.Prefixes.Contains(strPrefix) || Site.WebApplication.WebService.HostHeaderPrefixes.Contains(strPrefix))
			{
				throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "ContainsReservedName", strWebUrl));
			}
			string text = Url + "/" + strWebUrl;
			if (text.EndsWith("/", StringComparison.Ordinal))
			{
				text = text.Substring(0, text.Length - 1);
			}
			SPRequest sPRequest = SPGlobal.CreateSPRequestAndSetIdentity(Site, string.Format(CultureInfo.InvariantCulture, "SPWeb Creation: {0}", new object[1] { text }), !Site.AdministratorOperationMode, null, Site.AdministratorOperationMode, Site.ImpersonatedUserToken, Site.AppPrincipalToken, Site.UserFullLoginName, Site.IgnoreTokenTimeout, Site.AsAnonymous);
			try
			{
				if (AllowUnsafeUpdates)
				{
					sPRequest.SetIgnoreCanary(AllowUnsafeUpdates);
				}
				Guid pgWebId = Guid.Empty;
				Guid pgRootFolderId = Guid.Empty;
				using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.AddAndCustomizePages))
				{
					sPRequest.CreateWeb(text, strTitle, strDescription, nLCID, bCreateUniqueSubweb, ref appInstanceId, null, bConvertIfThere, ref pgWebId, ref pgRootFolderId, bCreateSystemCatalogs: true);
				}
				if (!string.IsNullOrEmpty(strWebTemplate))
				{
					SPWeb sPWeb = new SPWeb(Site, text, bExactWebUrl: true, sPRequest);
					Site.RemoveDuplicateOpenedWebs(sPWeb);
					try
					{
						sPWeb.ApplyWebTemplate(strWebTemplate);
					}
					catch (Exception e)
					{
						HandleWebCreationException(text, sPWeb, e);
						throw;
					}
					finally
					{
						sPWeb.Close();
					}
				}
			}
			finally
			{
				sPRequest.Dispose();
				sPRequest = null;
			}
			SPWeb sPWeb2 = new SPWeb(Site, text, bExactWebUrl: true);
			try
			{
				if (AllowUnsafeUpdates)
				{
					sPWeb2.AllowUnsafeUpdates = AllowUnsafeUpdates;
				}
				using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.AddAndCustomizePages))
				{
					CopyPropertiesFromParentWebToWeb(this, sPWeb2, bCreateUniqueSubweb);
				}
				if (sPWeb2.Site.CompatibilityLevel < 15)
				{
					SPManager.Instance.NeedsUpgradeFalsePreviousVersion(sPWeb2);
				}
				else
				{
					SPManager.Instance.NeedsUpgradeFalse(sPWeb2);
				}
			}
			catch (Exception e2)
			{
				HandleWebCreationException(text, sPWeb2, e2);
				throw;
			}
			finally
			{
				Site.RemoveDuplicateOpenedWebs(sPWeb2);
			}
			return sPWeb2;
		}
	}

	internal static void HandleWebCreationException(string strFullUrl, SPWeb webForApply, Exception e)
	{
		ULS.SendTraceTag(1664694073u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Exception attempting to ApplyWebTemplate to SPWeb {0}:\n{1}\nAttempting to delete the site.", strFullUrl, e.ToString());
		try
		{
			webForApply.Delete();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1664694113u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Exception attempting to delete SPWeb {0} after ApplyWebTemplate failure:\n{1}\n", strFullUrl, ex.ToString());
		}
	}

	private static void MergeWebProperty(SPWeb webFrom, SPWeb webTo, string key)
	{
		string text = webFrom.AllProperties[key] as string;
		string text2 = webTo.AllProperties[key] as string;
		if (string.IsNullOrEmpty(text))
		{
			return;
		}
		if (!string.IsNullOrEmpty(text2) && string.Compare(key, "vti_associategroups", StringComparison.Ordinal) == 0)
		{
			List<int> list = new List<int>();
			string[] array = text.Split(';');
			foreach (string s in array)
			{
				if (int.TryParse(s, out var result) && result > 0 && !list.Contains(result))
				{
					list.Add(result);
				}
			}
			string[] array2 = text2.Split(';');
			foreach (string s2 in array2)
			{
				if (int.TryParse(s2, out var result2) && result2 > 0 && !list.Contains(result2))
				{
					list.Add(result2);
				}
			}
			StringBuilder stringBuilder = new StringBuilder();
			foreach (int item in list)
			{
				stringBuilder.Append(item.ToString(CultureInfo.InvariantCulture));
				stringBuilder.Append(";");
			}
			webTo.AllProperties[key] = stringBuilder.ToString();
		}
		else
		{
			webTo.AllProperties[key] = text;
		}
	}

	internal static void CopyPropertiesFromParentWebToWeb(SPWeb parentWeb, SPWeb web, bool bCreateUniqueSubweb)
	{
		if (!bCreateUniqueSubweb)
		{
			for (int i = 0; i < StringPropertyCopyToInheritWeb.Length; i++)
			{
				MergeWebProperty(parentWeb, web, StringPropertyCopyToInheritWeb[i]);
			}
		}
		web.Update();
	}

	/// <summary>Deletes the Web site.</summary>
	[ClientCallableMethod(Name = "DeleteObject", RemoveThisObjectFromParentCollection = true)]
	public void Delete()
	{
		Delete(forceAppWeb: false);
	}

	internal void Delete(bool forceAppWeb)
	{
		if (IsRootWeb)
		{
			throw new SPException(SPResource.GetString("CannotDeleteRootweb", Url));
		}
		if (IsAppWeb)
		{
			if (!forceAppWeb)
			{
				throw new SPException(SPResource.GetString("CannotDeleteAppWeb", Url));
			}
			ULS.SendTraceTag(2155972u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Forcing the deletion of the app web at {0} .", Url);
		}
		ULS.SendTraceTag(946155876u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Deleting the web at {0} .", Url);
		Request.DeleteWeb(Url, bRecycle: false);
		Close();
	}

	public void Recycle()
	{
		Recycle(forceAppWeb: false);
	}

	internal void Recycle(bool forceAppWeb)
	{
		if (IsRootWeb)
		{
			throw new SPException(SPResource.GetString("CannotRecycleRootweb", Url));
		}
		if (IsAppWeb)
		{
			if (!forceAppWeb)
			{
				throw new SPException(SPResource.GetString("CannotRecycleAppWeb", Url));
			}
			ULS.SendTraceTag(5018337u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Forcing the recycling of the app web at {0} .", Url);
		}
		if (!Site.ContentDatabase.IsSiteRestoreCapable || !RecycleBinEnabled)
		{
			throw new NotSupportedException();
		}
		ULS.SendTraceTag(1832347767u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Recycling the web at {0} .", Url);
		Request.DeleteWeb(Url, bRecycle: true);
		Close();
	}

	/// <summary>Saves the Web site as a site template.</summary>
	/// <param name="strTemplateName">A string that contains the internal name of the site template.</param>
	/// <param name="strTemplateTitle">A string that contains the display name of the site template.</param>
	/// <param name="strTemplateDescription">A string that contains the description of the site template.</param>
	/// <param name="fSaveData">true if data on the Web site is saved as part of the site template; otherwise, false.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void SaveAsTemplate(string strTemplateName, string strTemplateTitle, string strTemplateDescription, bool fSaveData)
	{
		if (!Microsoft.SharePoint.Utilities.SPUtility.StsEndsWith(strTemplateName, ".wsp"))
		{
			strTemplateName += ".wsp";
		}
		InitWeb();
		SPSolutionExporter.ExportWebToGallery(this, strTemplateName, strTemplateTitle, strTemplateDescription, SPSolutionExporter.ExportMode.FullReuse, fSaveData);
	}

	private SPWeb OpenWeb(string strWebUrl)
	{
		SPGlobal.ValidateWebName(strWebUrl, bAcceptLeadingTrailingSlash: false);
		string url = Url + "/" + strWebUrl;
		return new SPWeb(Site, url, bExactWebUrl: true);
	}

	private void TraceWebOperation(string operation, bool recordStack)
	{
		ULSTraceLevel level = ULSTraceLevel.Verbose;
		ULSCat msoulscat_WSS_Database = ULSCat.msoulscat_WSS_Database;
		if (ULS.ShouldTrace(msoulscat_WSS_Database, level))
		{
			string text = string.Empty;
			if (recordStack)
			{
				text = Microsoft.SharePoint.Utilities.SPUtility.StackTraceString(1);
			}
			ULS.SendTraceTag(926246520u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Executing operation ({0}) on web url {1}, version@{2} :\n{3}", operation, Url, m_webVersion, text);
		}
	}

	/// <summary>Updates the database with changes that are made to the Web site.</summary>
	[ClientCallable]
	public void Update()
	{
		bool flag = m_bIsDirty || (m_spRegionalSettings != null && m_spRegionalSettings.IsDirty);
		if (m_bNameChanged || m_bSvrUrlChanged)
		{
			string text = ((!m_bNameChanged) ? m_strServerRelativeUrl : m_strName);
			if (Site.WebApplication.Prefixes.Contains(text) || Site.WebApplication.WebService.HostHeaderPrefixes.Contains(text))
			{
				throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "ContainsReservedName", text));
			}
		}
		if (m_htProperties != null)
		{
			if (flag || m_bNameChanged || m_bSvrUrlChanged)
			{
				CheckPermissions(SPBasePermissions.ManageWeb);
			}
			if (m_indexedPropertyKeys != null)
			{
				SPUtilityInternal.SetIndexedPropertyKeys(m_htProperties, m_indexedPropertyKeys);
			}
			SetAssociatedGroupsToPropertyBag();
			Microsoft.SharePoint.Utilities.SPUtility.UpdateArrayFromHashtable(ref m_PropertyArray, m_htProperties);
			Request.SetWebMetainfo(Url, m_PropertyArray);
		}
		if (flag)
		{
			uint num = 0u;
			InitWeb();
			num = (uint)m_lcid;
			TraceWebOperation("Update", recordStack: true);
			if (m_masterUrlChanged)
			{
				ClientTag++;
			}
			Request.SetWebProps(Url, m_strTitle, m_strDescription, num, m_spRegionalSettings.TimeZone.ID, m_spRegionalSettings.Time24, m_spRegionalSettings.CalendarType, m_spRegionalSettings.AdjustHijriDays, m_spRegionalSettings.AlternateCalendarType, m_spRegionalSettings.ShowWeeks, m_spRegionalSettings.FirstWeekOfYear, (short)m_spRegionalSettings.FirstDayOfWeek, m_spRegionalSettings.WorkDays, m_spRegionalSettings.WorkDayStartHour, m_spRegionalSettings.WorkDayEndHour, m_lFlags, m_lDontIgnoreFlagsMask, m_spRegionalSettings.Collation, m_AuthorID, m_strThemedCssFolderUrl, m_strCustomizedCssFileList, m_strAlternateCSSUrl, m_strAlternateHeaderUrl, m_strMasterUrl, m_strCustomMasterUrl, m_strCustomJSUrl, m_strSiteLogoUrl, m_strSiteLogoDescription, m_bUpdateTimeCreated, m_TimeCreated, m_bUpdateTimeLastModified, m_TimeLastModified, m_bOverwriteMUICultures, m_bMUIEnabled, m_strAlternateMUICultures, m_uiVersion, m_clientTag, out var nCollationLCID);
			m_webVersion++;
			RegionalSettings.SetCollationLCID(nCollationLCID);
			RegionalSettings.IsDirty = false;
			m_bIsDirty = false;
			if (m_bThemedCSSFolderUrlChanged)
			{
				PushDownThemedCSSFolderUrlToAppWebs();
				m_bThemedCSSFolderUrlChanged = false;
			}
			if (m_masterUrlChanged)
			{
				m_masterUrlChanged = false;
				ClearMasterCssUrlCache();
				ClearMasterCssCaches();
			}
		}
		if (m_bNameChanged || m_bSvrUrlChanged)
		{
			if (m_bNameChanged)
			{
				m_strServerRelativeUrl = Request.RenameWeb(Url, m_strName);
			}
			else
			{
				m_strServerRelativeUrl = Request.RenameWeb(Url, m_strServerRelativeUrl);
			}
			m_strDefaultUrl = Site.Protocol + "//" + Site.HostName + ":" + Site.Port + m_strServerRelativeUrl;
			m_bNameChanged = false;
			m_bSvrUrlChanged = false;
			Invalidate();
		}
		if (m_TitleResource != null)
		{
			m_TitleResource.UpdateInternal();
		}
		if (m_DescriptionResource != null)
		{
			m_DescriptionResource.UpdateInternal();
		}
	}

	internal void UpdatePropertiesOnImport()
	{
		if (m_htProperties != null)
		{
			Microsoft.SharePoint.Utilities.SPUtility.UpdateArrayFromHashtable(ref m_PropertyArray, m_htProperties);
			Request.SetWebMetainfo(Url, m_PropertyArray);
		}
	}

	private StringDictionary GetProperties()
	{
		StringDictionary stringDictionary = new StringDictionary();
		if (m_PropertyArray == null)
		{
			m_PropertyArray = Request.GetWebMetainfo(Url);
		}
		object[,] array = (object[,])m_PropertyArray;
		int upperBound = array.GetUpperBound(1);
		for (int i = 0; i <= upperBound; i++)
		{
			string text = (string)array[0, i];
			object obj = array[1, i];
			int num = (int)array[2, i];
			if ((num == 1 || (num == 0 && obj != null && obj.GetType() == typeof(string))) && text.ToLower(CultureInfo.InvariantCulture) == text)
			{
				stringDictionary.Add(text, (string)obj);
			}
		}
		return stringDictionary;
	}

	private void UpdateProperties(StringDictionary data)
	{
		object[,] array = new object[3, data.Count];
		int num = 0;
		IDictionaryEnumerator dictionaryEnumerator = (IDictionaryEnumerator)data.GetEnumerator();
		while (dictionaryEnumerator.MoveNext())
		{
			array[0, num] = dictionaryEnumerator.Key;
			array[1, num] = dictionaryEnumerator.Value;
			array[2, num] = 1;
			num++;
		}
		Request.SetWebMetainfo(Url, array);
		m_PropertyArray = null;
		m_htProperties = null;
	}

	/// <summary>Returns the contents of the file object located at the specified URL as a string.</summary>
	/// <returns>A string that contains the contents of the file.</returns>
	/// <param name="url">A string that specifies the URL for the file.</param>
	public string GetFileAsString(string url)
	{
		string pbstrContent = null;
		string serverRelativeUrlFromUrl = GetServerRelativeUrlFromUrl(url);
		Request.GetFile(serverRelativeUrlFromUrl, out pbstrContent, out var _, out var _);
		return pbstrContent;
	}

	internal void GetFileAndModifiedDateLevelAsString(string url, out string strFile, out DateTime modifiedTime, out byte level)
	{
		Request.GetFile(url, out strFile, out modifiedTime, out level);
	}

	internal void GetFileAndFpMetaInfoAsString(string webRelativeUrl, out string strFile, out string strMetaInfo)
	{
		strFile = null;
		strMetaInfo = null;
		try
		{
			Request.GetFileAndFpMetaInfo(Url, webRelativeUrl, out strFile, out strMetaInfo);
		}
		catch (FileNotFoundException inner)
		{
			throw new WebPartPageUserException(WebPartPageResource.GetString("FileUnavailable"), inner);
		}
	}

	internal Uri GetFullUrlFromUrl(string fullOrRelativeUrl)
	{
		return GetFullUrlFromUrl(fullOrRelativeUrl, includeQueryString: true, canonicalizeUrl: true);
	}

	internal Uri GetFullUrlFromUrl(string fullOrRelativeUrl, bool includeQueryString, bool canonicalizeUrl)
	{
		string webRelativeUrlFromUrl = GetWebRelativeUrlFromUrl(fullOrRelativeUrl, includeQueryString, canonicalizeUrl);
		StringBuilder stringBuilder = new StringBuilder(Url, 200);
		if (webRelativeUrlFromUrl.Length > 0)
		{
			stringBuilder.Append("/");
			stringBuilder.Append(webRelativeUrlFromUrl);
		}
		return new Uri(stringBuilder.ToString());
	}

	public string GetServerRelativeUrlFromUrl(string fullOrRelativeUrl)
	{
		return GetServerRelativeUrlFromUrl(fullOrRelativeUrl, includeQueryString: true, canonicalizeUrl: true);
	}

	internal string GetServerRelativeUrlFromUrl(Uri fullUrl, bool includeQueryString)
	{
		if (null == fullUrl)
		{
			throw new ArgumentNullException("fullUrl");
		}
		if (!includeQueryString)
		{
			fullUrl = Microsoft.SharePoint.WebPartPages.Utility.StripQueryString(fullUrl);
		}
		return GetServerRelativeUrlFromUrl(fullUrl.ToString(), includeQueryString: true, canonicalizeUrl: false);
	}

	[SubsetCallableIncludeInternalMember]
	internal string GetServerRelativeUrlFromUrl(string fullOrRelativeUrl, bool includeQueryString, bool canonicalizeUrl)
	{
		ULS.SendTraceTag(1731424613u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "GetServerRelativeUrlFromUrl(" + fullOrRelativeUrl + "," + includeQueryString + "," + canonicalizeUrl + ")");
		if (fullOrRelativeUrl == null)
		{
			throw new ArgumentNullException();
		}
		if (canonicalizeUrl || !includeQueryString)
		{
			fullOrRelativeUrl = Microsoft.SharePoint.WebPartPages.Utility.CanonicalizeFullOrRelativeUrl(fullOrRelativeUrl, includeQueryString);
			canonicalizeUrl = false;
			includeQueryString = true;
		}
		if (fullOrRelativeUrl.StartsWith("/") && ServerRelativeUrl.Length > 0)
		{
			return fullOrRelativeUrl;
		}
		UriScheme uriScheme = GetUriScheme(fullOrRelativeUrl);
		if (uriScheme == UriScheme.Http || uriScheme == UriScheme.Https)
		{
			ULS.SendTraceTag(1731424614u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Url starts with http or https");
			if (uriScheme == UriScheme.Http && fullOrRelativeUrl.Contains(":80/"))
			{
				fullOrRelativeUrl = fullOrRelativeUrl.Remove(fullOrRelativeUrl.IndexOf(":80/"), ":80/".Length - 1);
			}
			else if (uriScheme == UriScheme.Https && fullOrRelativeUrl.Contains(":443/"))
			{
				fullOrRelativeUrl = fullOrRelativeUrl.Remove(fullOrRelativeUrl.IndexOf(":443/"), ":443/".Length - 1);
			}
			ULS.SendTraceTag(1731424615u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "fullOrRelativeUrl = " + fullOrRelativeUrl);
			ULS.SendTraceTag(1731424616u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Site.Url = {0}. SPWeb.Url = {1}", Site.Url, Url);
			bool flag = false;
			if (!Microsoft.SharePoint.Utilities.SPUtility.StsStartsWith(fullOrRelativeUrl, Site.Url) || (fullOrRelativeUrl.Length > Site.Url.Length && '/' != fullOrRelativeUrl[Site.Url.Length]))
			{
				ULS.SendTraceTag(1731424617u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Checking for alternate urls for normalization");
				using (SPSite sPSite = new SPSite(fullOrRelativeUrl))
				{
					if (sPSite.ID != Site.ID)
					{
						throw new ArgumentException();
					}
					UriBuilder uriBuilder = new UriBuilder(new Uri(fullOrRelativeUrl));
					uriBuilder.Scheme = sPSite.Protocol.TrimEnd(':');
					uriBuilder.Host = sPSite.HostName;
					uriBuilder.Port = sPSite.Port;
					fullOrRelativeUrl = uriBuilder.Uri.ToString();
				}
				flag = Microsoft.SharePoint.Utilities.SPUtility.StsStartsWith(fullOrRelativeUrl, Site.Url);
			}
			else
			{
				ULS.SendTraceTag(1731424618u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "url is in site");
				flag = true;
			}
			if (!flag && IsAppWeb && Microsoft.SharePoint.Utilities.SPUtility.StsStartsWith(fullOrRelativeUrl, Url))
			{
				ULS.SendTraceTag(1713178u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "This SPWeb is an app web and the fullOrRelativeUrl and SPWeb.Url have equivalency");
				flag = true;
			}
			if (flag)
			{
				return SPUtilityInternal.GetServerRelUrlFromFullUrl(fullOrRelativeUrl);
			}
			throw new ArgumentException();
		}
		string webRelativeUrlFromUrl = GetWebRelativeUrlFromUrl(fullOrRelativeUrl, includeQueryString, canonicalizeUrl);
		string serverRelativeUrl = ServerRelativeUrl;
		StringBuilder stringBuilder = new StringBuilder(serverRelativeUrl, 200);
		if (webRelativeUrlFromUrl.Length > 0)
		{
			if (!serverRelativeUrl.EndsWith("/"))
			{
				stringBuilder.Append("/");
			}
			stringBuilder.Append(webRelativeUrlFromUrl);
		}
		ULS.SendTraceTag(1731424619u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "RelativeUrl = " + stringBuilder.ToString());
		return stringBuilder.ToString();
	}

	internal string GetWebRelativeUrlFromUrl(string strUrl)
	{
		return GetWebRelativeUrlFromUrl(strUrl, includeQueryString: true, canonicalizeUrl: true);
	}

	private static UriScheme GetUriScheme(string strUrl)
	{
		ULS.SendTraceTag(1731424620u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "GetUriScheme(" + strUrl + ")");
		if (Microsoft.SharePoint.Utilities.SPUtility.StsStartsWith(strUrl, "/"))
		{
			return UriScheme.ServerRelative;
		}
		if (Microsoft.SharePoint.Utilities.SPUtility.StsStartsWith(strUrl, "http:"))
		{
			return UriScheme.Http;
		}
		if (Microsoft.SharePoint.Utilities.SPUtility.StsStartsWith(strUrl, "https:"))
		{
			return UriScheme.Https;
		}
		return UriScheme.Unknown;
	}

	internal string GetWebRelativeUrlFromUrl(string strUrl, bool includeQueryString, bool canonicalizeUrl)
	{
		bool isFullUrl = false;
		if (strUrl == null)
		{
			throw new ArgumentNullException();
		}
		if (strUrl.Length == 0)
		{
			return strUrl;
		}
		if (canonicalizeUrl || !includeQueryString)
		{
			strUrl = Microsoft.SharePoint.WebPartPages.Utility.CanonicalizeFullOrRelativeUrl(strUrl, includeQueryString, out isFullUrl);
			canonicalizeUrl = false;
			includeQueryString = true;
		}
		UriScheme uriScheme = GetUriScheme(strUrl);
		string text;
		switch (uriScheme)
		{
		case UriScheme.ServerRelative:
		{
			string serverRelativeUrl = ServerRelativeUrl;
			if (!Microsoft.SharePoint.Utilities.SPUtility.StsStartsWith(strUrl, serverRelativeUrl))
			{
				throw new ArgumentException();
			}
			text = strUrl.Substring(serverRelativeUrl.Length);
			if (text.Length > 0 && text[0] == '/')
			{
				text = text.Substring(1);
			}
			break;
		}
		case UriScheme.Http:
		case UriScheme.Https:
		{
			if (uriScheme == UriScheme.Http && strUrl.Contains(":80/"))
			{
				strUrl = strUrl.Remove(strUrl.IndexOf(":80/"), ":80/".Length - 1);
			}
			else if (uriScheme == UriScheme.Https && strUrl.Contains(":443/"))
			{
				strUrl = strUrl.Remove(strUrl.IndexOf(":443/"), ":443/".Length - 1);
			}
			bool flag2 = false;
			if (!Microsoft.SharePoint.Utilities.SPUtility.StsStartsWith(strUrl, Url))
			{
				using (SPSite sPSite = new SPSite(strUrl))
				{
					if (sPSite.ID != Site.ID)
					{
						throw new ArgumentException();
					}
					UriBuilder uriBuilder = new UriBuilder(new Uri(strUrl));
					uriBuilder.Scheme = sPSite.Protocol.TrimEnd(':');
					uriBuilder.Host = sPSite.HostName;
					uriBuilder.Port = sPSite.Port;
					strUrl = uriBuilder.Uri.ToString();
				}
				flag2 = Microsoft.SharePoint.Utilities.SPUtility.StsStartsWith(strUrl, Url);
			}
			else
			{
				flag2 = true;
			}
			if (flag2)
			{
				text = strUrl.Substring(Url.Length);
				if (text.Length > 0 && text[0] == '/')
				{
					text = text.Substring(1);
				}
				break;
			}
			throw new ArgumentException();
		}
		default:
			if (!strUrl.StartsWith("_"))
			{
				bool flag = true;
				try
				{
					if (isFullUrl || (-1 != strUrl.IndexOf(':') && null != new Uri(strUrl)))
					{
						flag = false;
					}
				}
				catch
				{
				}
				if (!flag)
				{
					throw new ArgumentException();
				}
			}
			text = strUrl;
			break;
		}
		return text;
	}

	internal string GetWebRelativeUrl(string strUrl, SPFolder folder, bool includeQueryString, bool canonicalizeUrl)
	{
		if (strUrl == null)
		{
			throw new ArgumentException();
		}
		if (strUrl.Length == 0)
		{
			return strUrl;
		}
		int num = strUrl.IndexOf('/');
		if (num >= 0)
		{
			return GetWebRelativeUrlFromUrl(strUrl, includeQueryString, canonicalizeUrl);
		}
		if (canonicalizeUrl || !includeQueryString)
		{
			strUrl = Microsoft.SharePoint.WebPartPages.Utility.CanonicalizeFullOrRelativeUrl(strUrl, includeQueryString);
		}
		if (folder.Url != "")
		{
			StringBuilder stringBuilder = new StringBuilder(folder.Url);
			stringBuilder.Append("/");
			stringBuilder.Append(strUrl);
			return stringBuilder.ToString();
		}
		return strUrl;
	}

	/// <summary>Returns a view of a list within the site based on the specified URL.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPView" /> object that represents the view of the list</returns>
	/// <param name="listUrl">A string that contains either an absolute URL or a site-relative URL.</param>
	public SPView GetViewFromUrl(string listUrl)
	{
		string serverRelativeUrlFromUrl = GetServerRelativeUrlFromUrl(listUrl);
		Request.MapUrlToListAndView(Url, serverRelativeUrlFromUrl, out var pgListId, out var pgViewId);
		SPList sPList = Lists[pgListId];
		return sPList.GetView(pgViewId);
	}

	/// <summary>Returns the list that is associated with the first Web Part on the specified Web Part page. Beginning in Windows SharePoint Services 3.0, use the <see cref="M:Microsoft.SharePoint.SPWeb.GetListFromWebPartPageUrl(System.String)" /> method instead of the GetListUrl method..</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the list.</returns>
	/// <param name="pageUrl">A string that contains the site-relative URL of a Web Part page, for example, /Lists/Announcements/AllItems.aspx.</param>
	public SPList GetListFromUrl(string pageUrl)
	{
		return GetListFromWebPartPageUrl(pageUrl);
	}

	/// <summary>Returns the list that is associated with the first Web Part on the specified Web Part page. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the list.</returns>
	/// <param name="pageUrl">A string that contains the site-relative URL of a Web Part page, for example, /Lists/Announcements/AllItems.aspx.</param>
	public SPList GetListFromWebPartPageUrl(string pageUrl)
	{
		string serverRelativeUrlFromUrl = GetServerRelativeUrlFromUrl(pageUrl);
		Request.MapUrlToListAndView(Url, serverRelativeUrlFromUrl, out var pgListId, out var _);
		return Lists[pgListId];
	}

	[ClientCallableMethod(Name = "GetFileByServerRelativeUrl", CacheReturnValue = true, CaseInsensitiveCache = true, OperationType = OperationType.Read, ReturnObjectIdentity = true)]
	internal SPFile GetFileByServerRelativeUrl_Client([ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)][ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] string serverRelativeUrl)
	{
		if (serverRelativeUrl == null)
		{
			throw Microsoft.SharePoint.Utilities.SPUtility.GetStandardArgumentNullException("serverRelativeUrl");
		}
		if (!serverRelativeUrl.StartsWith("/", StringComparison.Ordinal))
		{
			throw Microsoft.SharePoint.Utilities.SPUtility.GetStandardArgumentException("serverRelativeUrl");
		}
		SPFile file = GetFile(serverRelativeUrl);
		if (RESTfulOperationContext.Current != null && file != null && !file.Exists)
		{
			throw new SPException(SPResource.GetString("FileNotFoundExceptionMessage", serverRelativeUrl));
		}
		return file;
	}

	[ClientCallableExceptionConstraint(FixedId = "a", ErrorType = typeof(FileNotFoundException), Condition = "Web cannot be found in the given URL", ErrorCode = 0)]
	[ClientCallableMethod(OperationType = OperationType.Read)]
	internal static List<SPDocumentLibraryInformation> GetDocumentLibraries([ClientCallableConstraint(FixedId = "protocoltype", Type = ClientCallableConstraintType.Custom, Value = "It MUST start with \"http://\" or \"https://\"")][ClientCallableConstraint(Type = ClientCallableConstraintType.AbsoluteUrl)] string webFullUrl)
	{
		if (SPContext.Current == null || SPContext.Current.Site == null || SPContext.Current.Web == null)
		{
			ULS.SendTraceTag(4257367u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "There is no context site");
			throw new InvalidOperationException();
		}
		List<SPDocumentLibraryInformation> list = new List<SPDocumentLibraryInformation>();
		using (SPSite sPSite = new SPSite(new Uri(webFullUrl, UriKind.Absolute).OriginalString))
		{
			if (!SPAppContextSite.InSameSubscription(SPContext.Current.Site, sPSite))
			{
				ULS.SendTraceTag(4257368u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "The site for \"{0}\" is not in same subscription as context site", webFullUrl);
				throw new UnauthorizedAccessException();
			}
			using SPWeb sPWeb = sPSite.OpenWeb(SPUtilityInternal.GetServerRelUrlFromFullUrl(webFullUrl));
			SPListCollection lists = sPWeb.Lists;
			foreach (SPList item2 in lists)
			{
				if (item2.EffectiveBasePermissions.HasFlag(SPBasePermissions.ViewListItems) && item2 is SPDocumentLibrary && item2.BaseTemplate == SPListTemplateType.DocumentLibrary && !(item2 is SPPictureLibrary) && !item2.IsPrivate && !item2.IsCatalog_Client && !item2.IsSiteAssetsLibrary && !item2.IsApplicationList && !item2.RootFolder.ServerRelativeUrl.Equals(sPWeb.ServerRelativeUrl + "/FormServerTemplates", StringComparison.OrdinalIgnoreCase))
				{
					SPDocumentLibraryInformation item = new SPDocumentLibraryInformation(item2.Title, item2.RootFolder.ServerRelativeUrl, item2.InternalName, item2.LastItemModifiedDate, SPRelativeDateTime.GetRelativeDateTimeJavaScriptString(sPWeb, DateTime.UtcNow, SPContext.Current.RegionalSettings.TimeZone.UTCToLocalTime(item2.LastItemModifiedDate), bIncludeTime: true));
					list.Add(item);
				}
			}
		}
		ULS.SendTraceTag(4257369u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPWeb.GetDocumentLibraries returned {0} libraries.", list.Count);
		return list;
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public SPList DefaultDocumentLibrary()
	{
		if (WebTemplateId == 21)
		{
			SPListCollection listsOfType = GetListsOfType(SPBaseType.DocumentLibrary);
			foreach (SPList item in listsOfType)
			{
				if (item.BaseTemplate == SPListTemplateType.MySiteDocumentLibrary)
				{
					return item;
				}
			}
			ULS.SendTraceTag(7741855u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Default document library for MySite {0} is not found.", Name);
			throw new SPException(SPResource.GetString("FileNotFoundExceptionMessage"));
		}
		return TryGetDefaultDocumentLibrary();
	}

	private SPList TryGetDefaultDocumentLibrary()
	{
		try
		{
			return GetDefaultDocumentLibraryByUrl(this, "shareddocuments_Folder");
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7741856u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Default Document Library, {0}, not found, fall back to {1}.; Exception: {2}", "shareddocuments_Folder", "documents_Folder", ex.ToString());
			try
			{
				return GetDefaultDocumentLibraryByUrl(this, "documents_Folder");
			}
			catch (Exception ex2)
			{
				if (WebTemplateId == 64)
				{
					ULS.SendTraceTag(7741857u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "No default Document Library found, falling back to federated directory; exception: {0}", ex2.ToString());
					return GetGroupsDefaultLibraryFromFederatedDirectory();
				}
				ULS.SendTraceTag(7935819u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "No default Document Library found. Exception : {0}", ex2.ToString());
				throw new SPException(SPResource.GetString("FileNotFoundExceptionMessage"));
			}
		}
	}

	private SPList GetGroupsDefaultLibraryFromFederatedDirectory()
	{
		try
		{
			string text = AllProperties["GroupId"] as string;
			Guid empty = Guid.Empty;
			if (text != null)
			{
				empty = new Guid(text);
				DirectorySession directorySession = new DirectorySession();
				GroupRequestSchema groupRequestSchema = new GroupRequestSchema();
				groupRequestSchema.Resources.Add(SharePointDirectorySchema.DocumentsUrl);
				Microsoft.Office.Server.Directory.Group obj = directorySession.GetGroup(empty, groupRequestSchema);
				return GetList(obj.DocumentsUrl);
			}
			ULS.SendTraceTag(7935818u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "GroupId property is null");
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8226327u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Federated directory call to get group documents failed; exception: {0}", ex.ToString());
		}
		throw new SPException(SPResource.GetString("FileNotFoundExceptionMessage"));
	}

	private static SPList GetDefaultDocumentLibraryByUrl(SPWeb web, string urlResId)
	{
		string localizedString = Microsoft.SharePoint.Utilities.SPUtility.GetLocalizedString("$Resources:core," + urlResId, "core", web.Language);
		SPList list = web.GetList(GetServerRelativeUrlForDefaultDocumentLibrary(web, localizedString));
		if (list.BaseType != SPBaseType.DocumentLibrary)
		{
			ULS.SendTraceTag(7741858u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Default Document Library with url={0} should be a document library, but it is not: {1}.", localizedString, list);
			throw new FileNotFoundException(SPResource.GetString(CultureInfo.CurrentUICulture, "FileNotFound"), localizedString);
		}
		return list;
	}

	private static string GetServerRelativeUrlForDefaultDocumentLibrary(SPWeb web, string docLibUrl)
	{
		if (web.ServerRelativeUrl == "/")
		{
			return "/" + docLibUrl;
		}
		return SPUrlUtility.CombineUrl(web.ServerRelativeUrl, docLibUrl);
	}

	/// <summary>Returns the file object located at the specified URL.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFile" /> object that represents the file.</returns>
	/// <param name="strUrl">A string that contains the URL for the file.</param>
	public SPFile GetFile(string strUrl)
	{
		string webRelativeUrlFromUrl = GetWebRelativeUrlFromUrl(strUrl);
		if (webRelativeUrlFromUrl.Length == 0)
		{
			throw new ArgumentException();
		}
		return new SPFile(this, webRelativeUrlFromUrl);
	}

	private SPFile GetFileFromThisOrRootWeb(string strUrl)
	{
		if (string.IsNullOrEmpty(strUrl))
		{
			return null;
		}
		SPFile result = null;
		if (Microsoft.SharePoint.Utilities.SPUtility.StsStartsWith(strUrl, ServerRelativeUrl))
		{
			try
			{
				result = GetFile(strUrl);
			}
			catch (ArgumentException)
			{
				return null;
			}
		}
		else if (Microsoft.SharePoint.Utilities.SPUtility.StsStartsWith(strUrl, Site.ServerRelativeUrl))
		{
			try
			{
				result = Site.RootWeb.GetFile(strUrl);
			}
			catch (ArgumentException)
			{
				return null;
			}
		}
		return result;
	}

	internal SPFile GetFileFromWeb(string strUrl)
	{
		if (string.IsNullOrEmpty(strUrl))
		{
			return null;
		}
		SPFile result = null;
		if (Microsoft.SharePoint.Utilities.SPUtility.StsStartsWith(strUrl, ServerRelativeUrl))
		{
			try
			{
				result = GetFile(strUrl);
			}
			catch (ArgumentException)
			{
				return null;
			}
		}
		else
		{
			try
			{
				SPWeb sPWeb = Site.OpenWeb(strUrl, requireExactUrl: false);
				if (sPWeb.Exists)
				{
					result = sPWeb.GetFile(strUrl);
				}
			}
			catch (ArgumentException)
			{
				return null;
			}
		}
		return result;
	}

	internal SPFile GetFile(string strUrl, byte iLevel)
	{
		string webRelativeUrlFromUrl = GetWebRelativeUrlFromUrl(strUrl);
		if (webRelativeUrlFromUrl.Length == 0)
		{
			throw new ArgumentException();
		}
		return new SPFile(this, webRelativeUrlFromUrl, iLevel);
	}

	/// <summary>Returns the file object with the specified GUID.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFile" /> object that represents the file.</returns>
	/// <param name="uniqueId">A GUID that identifies the file object.</param>
	[ClientCallableMethod(Name = "GetFileById", OperationType = OperationType.Read)]
	public SPFile GetFile([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] Guid uniqueId)
	{
		return new SPFile(this, uniqueId);
	}

	/// <summary>Returns the folder object with the specified GUID.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFolder" /> object that represents the folder.</returns>
	/// <param name="uniqueId">A GUID that identifies the folder.</param>
	[ClientCallableMethod(Name = "GetFolderById", OperationType = OperationType.Read)]
	public SPFolder GetFolder([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] Guid uniqueId)
	{
		return new SPFolder(this, uniqueId);
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public SPFile GetFileByLinkingUrl([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] string linkingUrl)
	{
		if (linkingUrl == null)
		{
			throw new ArgumentNullException("linkingUrl");
		}
		Guid uniqueIdFromLinkingUrl = Microsoft.SharePoint.Utilities.SPUtility.GetUniqueIdFromLinkingUrl(linkingUrl);
		if (uniqueIdFromLinkingUrl == Guid.Empty)
		{
			throw new FormatException();
		}
		return GetFile(uniqueIdFromLinkingUrl);
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public SPFile GetFileByGuestUrl([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] string guestUrl)
	{
		if (guestUrl == null)
		{
			throw new ArgumentNullException("guestUrl");
		}
		Guid guid = Guid.Empty;
		using (SPShareByLinkHandler sPShareByLinkHandler = new SPShareByLinkHandler(new Uri(guestUrl), null))
		{
			if (!sPShareByLinkHandler.IsShareByLinkRequest)
			{
				throw new FormatException();
			}
			guid = sPShareByLinkHandler.UniqueId;
		}
		if (guid == Guid.Empty)
		{
			throw new FormatException();
		}
		return GetFile(guid);
	}

	internal string GetServerRelativeUrlFromUniqueId(Guid uniqueId)
	{
		string result = null;
		using (new SPSecurityOnOperationScope(SPSecurity.SPOperationCode.ReadOnlyOpenPermissionCheck, this))
		{
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetUrlDocId(Site.ID, ID, uniqueId);
			using SqlDataReader sqlDataReader = Site.SqlSession.ExecuteReader(sPSqlCommand);
			if (sqlDataReader.Read())
			{
				string text = sqlDataReader.GetString(0);
				string text2 = sqlDataReader.GetString(1);
				result = ((text.Length != 0) ? ("/" + text + "/" + text2) : ("/" + text2));
			}
		}
		return result;
	}

	[ClientCallableExceptionConstraint(FixedId = "ServerRelativeUrlDoesntCorrespondToFolder", Condition = "serverRelativeUrl doesn't correspond to a folder", ErrorType = typeof(FileNotFoundException), ErrorCode = -2147024894)]
	[ClientCallableMethod(Name = "GetFolderByServerRelativeUrl", CacheReturnValue = true, CaseInsensitiveCache = true, OperationType = OperationType.Read, ReturnObjectIdentity = true)]
	internal SPFolder GetFolderByServerRelativeUrl_Client([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] string serverRelativeUrl)
	{
		return GetFolder(serverRelativeUrl);
	}

	/// <summary>Returns the folder object that is located at the specified URL.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFolder" /> object that represents the folder.</returns>
	/// <param name="strUrl">A string that contains the URL for the folder.</param>
	public SPFolder GetFolder(string strUrl)
	{
		string webRelativeUrlFromUrl = GetWebRelativeUrlFromUrl(strUrl);
		return new SPFolder(this, webRelativeUrlFromUrl);
	}

	internal string GenerateHash(byte[] data, Guid type, DateTime expirationUtc)
	{
		byte[] key = (byte[])Request.GetHashKey(Url);
		long value = expirationUtc.ToBinary();
		int num = data.Length + type.ToByteArray().Length + 8;
		byte[] array = new byte[num];
		int num2 = 0;
		Array.Copy(data, 0, array, num2, data.Length);
		num2 += data.Length;
		Array.Copy(type.ToByteArray(), 0, array, num2, type.ToByteArray().Length);
		num2 += type.ToByteArray().Length;
		Array.Copy(BitConverter.GetBytes(value), 0, array, num2, 8);
		num2 += 8;
		byte[] inArray;
		using (HMACSHA256 hMACSHA = new HMACSHA256(key))
		{
			inArray = hMACSHA.ComputeHash(array);
		}
		return Convert.ToBase64String(inArray);
	}

	internal bool ValidateHash(string hash, byte[] data, Guid type, DateTime expirationUtc)
	{
		if (DateTime.UtcNow > expirationUtc)
		{
			ULS.SendTraceTag(7738827u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "Validation fail because hash is expired.");
			return false;
		}
		if (Microsoft.SharePoint.Utilities.SPUtility.CryptSafeEquals(hash, GenerateHash(data, type, expirationUtc)))
		{
			return true;
		}
		return false;
	}

	/// <summary>Restores all files within the Web site to their original uncustomized state so that their logic becomes cached in memory (also known as "ghosted") rather than stored within the database.</summary>
	public void RevertAllDocumentContentStreams()
	{
		string text = null;
		Guid guid = Guid.Empty;
		SQM.DpIncrementOne(SQMDP.DATAID_REGHOSTWEB);
		while (true)
		{
			uint pdwColCount = 0u;
			uint pdwRowCount = 0u;
			object pvarDataSet = null;
			Request.GetCustomizedDocumentsInWeb(Url, guid, out pdwColCount, out pdwRowCount, out pvarDataSet);
			if (pdwRowCount == 0)
			{
				break;
			}
			object[,] array = (object[,])pvarDataSet;
			for (int i = 0; i < pdwRowCount; i++)
			{
				guid = new Guid((byte[])array[0, i]);
				SPFile sPFile = new SPFile(this, guid);
				try
				{
					sPFile.RevertContentStreamInternal();
				}
				catch (Exception ex)
				{
					text = ex.Message;
				}
			}
		}
		if (text != null)
		{
			throw new SPException(SPResource.GetString("WebRevertCustomizedPagesError", text));
		}
	}

	/// <summary>Returns the file level of a specified document as output parameters and also returns a value that specifies whether the document has personalized Web Parts. </summary>
	/// <param name="url">The fully qualified URL of the document.</param>
	/// <param name="hasPersonalizedWebParts">true if the document includes personalized Web Parts; otherwise, false.</param>
	/// <param name="fileLevel">An <see cref="T:Microsoft.SharePoint.SPFileLevel" /> value that specifies the file level. </param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ShimmedTypeOutParam)]
	public void GetFilePersonalizationInformation(string url, out bool hasPersonalizedWebParts, out SPFileLevel fileLevel)
	{
		hasPersonalizedWebParts = false;
		fileLevel = SPFileLevel.Published;
		byte piLevel = 1;
		string bstrUrl = Microsoft.SharePoint.WebPartPages.Utility.CanonicalizeFullOrRelativeUrl(url, includeQueryString: true);
		Request.MiniSproc(bstrUrl, out hasPersonalizedWebParts, out piLevel);
		fileLevel = (SPFileLevel)piLevel;
		InitWeb();
	}

	internal object GetObjectForUrl(string strUrl, out Guid listId)
	{
		return GetObjectForUrl(strUrl, bExpandQuery: false, out listId);
	}

	internal object GetObjectForUrl(string strUrl, bool bExpandQuery, out Guid listId)
	{
		int itemId = 0;
		int typeOfObject = -1;
		listId = Guid.Empty;
		string relUrl = Microsoft.SharePoint.WebPartPages.Utility.CanonicalizeFullOrRelativeUrl(strUrl, includeQueryString: true);
		int mondoProcHint = 59;
		GetMetadataForUrl(relUrl, mondoProcHint, out listId, out itemId, out typeOfObject, out var fileOrFolder);
		if (itemId != 0)
		{
			SPList sPList = Lists[listId];
			return sPList.GetItemById(itemId);
		}
		SPBasePermissions permMask = SPBasePermissions.EmptyMask;
		object[,] array = (object[,])fileOrFolder;
		if (array[2, 0] != null)
		{
			permMask = (SPBasePermissions)array[2, 0];
		}
		if (typeOfObject == 0)
		{
			SPFile file = GetFile(strUrl);
			file.InitializeProperties(array[1, 0], permMask);
			return file;
		}
		SPFolder folder = GetFolder(strUrl);
		folder.InitializeProperties(array[1, 0], permMask);
		return folder;
	}

	/// <summary>Returns a file, folder, or list item that is associated with the specified URL.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFile" />, <see cref="T:Microsoft.SharePoint.SPFolder" />, or <see cref="T:Microsoft.SharePoint.SPListItem" /> object that represents the file, folder, or list item, respectively.</returns>
	/// <param name="strUrl">A string that contains the URL.</param>
	public object GetObject(string strUrl)
	{
		Guid listId;
		return GetObjectForUrl(strUrl, out listId);
	}

	/// <summary>Returns a file or folder on the Web site with the specified URL. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFile" /> or <see cref="T:Microsoft.SharePoint.SPFolder" /> object that represents the file or folder.</returns>
	/// <param name="strUrl">A string that contains the URL of the file or folder. </param>
	public object GetFileOrFolderObject(string strUrl)
	{
		Guid listId = Guid.Empty;
		int itemId = 0;
		int typeOfObject = -1;
		string relUrl = Microsoft.SharePoint.WebPartPages.Utility.CanonicalizeFullOrRelativeUrl(strUrl, includeQueryString: true);
		int mondoProcHint = 14392;
		GetMetadataForUrl(relUrl, mondoProcHint, out listId, out itemId, out typeOfObject, out var fileOrFolder);
		SPBasePermissions permMask = SPBasePermissions.EmptyMask;
		object[,] array = (object[,])fileOrFolder;
		if (array[2, 0] != null)
		{
			permMask = (SPBasePermissions)array[2, 0];
		}
		if (typeOfObject == 0)
		{
			SPFile file = GetFile(strUrl);
			file.InitializeProperties(array[1, 0], permMask);
			return file;
		}
		SPFolder folder = GetFolder(strUrl);
		folder.InitializeProperties(array[1, 0], permMask);
		return folder;
	}

	/// <summary>Returns the list that is associated with the specified site-relative URL.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the list.</returns>
	/// <param name="strUrl">A string that contains the site-relative URL for a list, for example, /Lists/Announcements.</param>
	[ClientCallableMethod(CacheReturnValue = true, OperationType = OperationType.Read)]
	public SPList GetList(string strUrl)
	{
		if (HttpContext.Current != null && HttpContext.Current.Items["CSOMMondoSprocList"] is SPList sPList && string.Compare(sPList.RootFolderUrl, strUrl, StringComparison.OrdinalIgnoreCase) == 0)
		{
			return sPList;
		}
		if (string.IsNullOrEmpty(strUrl))
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(1714971444u, ULSCat.msoulscat_WSS_General, "strUrl", typeof(ArgumentNullException));
		}
		Guid listId = Guid.Empty;
		int itemId = 0;
		int typeOfObject = -1;
		string relUrl = Microsoft.SharePoint.WebPartPages.Utility.CanonicalizeFullOrRelativeUrl(strUrl, includeQueryString: true);
		int mondoProcHint = 59;
		GetMetadataForUrl(relUrl, mondoProcHint, out listId, out itemId, out typeOfObject, out var _);
		if (listId != Guid.Empty)
		{
			return Lists[listId];
		}
		return null;
	}

	internal SPList TryGetListByUrl(string url)
	{
		SPList sPList = null;
		try
		{
			return GetList(url);
		}
		catch (ArgumentException)
		{
			return null;
		}
		catch (SPException)
		{
			return null;
		}
		catch (FileNotFoundException)
		{
			return null;
		}
	}

	/// <summary>Returns the list item that is associated with the specified server-relative URL. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItem" /> object that represents the list item.</returns>
	/// <param name="strUrl">A string that contains the server-relative URL, for example,"/sites/MySite/Shared Documents/MyDocument.docx".</param>
	public SPListItem GetListItem(string strUrl)
	{
		return GetListItem(strUrl, false);
	}

	public SPListItem GetListItemFields(string strUrl, params string[] fields)
	{
		if (fields == null)
		{
			throw new ArgumentNullException("fields");
		}
		return GetListItem(strUrl, bFields: true, fields);
	}

	internal void GetListItemIds(string strUrl, out Guid listId, out int itemId)
	{
		int typeOfObject = -1;
		string relUrl = Microsoft.SharePoint.WebPartPages.Utility.CanonicalizeFullOrRelativeUrl(strUrl, includeQueryString: true);
		int mondoProcHint = 59;
		GetMetadataForUrl(relUrl, mondoProcHint, out listId, out itemId, out typeOfObject, out var _);
	}

	private SPListItem GetListItem(string strUrl, bool bFields, params string[] fields)
	{
		Guid listId = Guid.Empty;
		int itemId = 0;
		GetListItemIds(strUrl, out listId, out itemId);
		if (itemId != 0)
		{
			SPList sPList = Lists[listId];
			if (bFields)
			{
				return sPList.GetItemByIdSelectedFields(itemId, fields);
			}
			return sPList.GetItemById(itemId);
		}
		return null;
	}

	internal SPListItem GetItem(string strUrl, bool bFile, bool cacheRowsetAndId, bool bDatesInUtc, params string[] fields)
	{
		string webRelativeUrlFromUrl = GetWebRelativeUrlFromUrl(strUrl);
		string viewFields = null;
		string containingList = Request.GetContainingList(Url, webRelativeUrlFromUrl, bFile, bIsDocLib: false);
		if (string.IsNullOrEmpty(containingList))
		{
			throw new SPException(SPResource.GetString("NotInList"));
		}
		Guid uniqueID = new Guid(containingList);
		SPList sPList = Lists[uniqueID];
		if (sPList.HasExternalDataSource)
		{
			return null;
		}
		if (fields != null && fields.Length > 0)
		{
			StringBuilder stringBuilder = new StringBuilder();
			foreach (string text in fields)
			{
				if (text != null)
				{
					stringBuilder.Append("<FieldRef Name=\"" + text + "\"/>");
				}
			}
			foreach (SPField field in sPList.Fields)
			{
				bool flag = false;
				foreach (string text2 in fields)
				{
					if (text2 == field.InternalName)
					{
						flag = true;
						break;
					}
				}
				if (!flag && field.MustFetchByDefault)
				{
					stringBuilder.Append("<FieldRef Name=\"");
					stringBuilder.Append(field.InternalName);
					stringBuilder.Append("\"/>");
				}
			}
			viewFields = stringBuilder.ToString();
		}
		Microsoft.SharePoint.WebPartPages.Utility.SplitUrl(GetServerRelativeUrlFromUrl(webRelativeUrlFromUrl), out var dirName, out var leafName);
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = "<Where><And><Eq><FieldRef Name=\"FileLeafRef\"/><Value Type=\"Text\">" + leafName + "</Value></Eq><Eq><FieldRef Name=\"FileDirRef\"/><Value Type=\"Text\">" + dirName + "</Value></Eq></And></Where>";
		sPQuery.ViewAttributes = "Scope=\"RecursiveAll\" ModerationType=\"Moderator\"";
		sPQuery.MeetingInstanceId = -2;
		sPQuery.CacheRowsetAndId = cacheRowsetAndId;
		sPQuery.QueryOpt = SPQuery.SPQueryOpt.IgnoreCollation | SPQuery.SPQueryOpt.FileRef;
		sPQuery.RowLimit = 1u;
		sPQuery.ViewFields = viewFields;
		sPQuery.DatesInUtc = bDatesInUtc;
		SPListItemCollection items = sPList.GetItems(sPQuery);
		if (items.Count == 0)
		{
			return null;
		}
		return items[0];
	}

	internal void GetFileAndFolderProperties(string strStartUrl, ref object[,] files, ref object[,] folders, ref uint dwNumberOfFiles, ref uint dwNumberOfFolders)
	{
		object pvarFiles = null;
		object pvarDirs = null;
		int phrStatus = 0;
		Request.GetFileAndFolderProperties(Url, strStartUrl, m_ListDocsFlags, bThrowException: false, out phrStatus, out pvarFiles, out pvarDirs, out dwNumberOfFiles, out dwNumberOfFolders);
		files = (object[,])pvarFiles;
		folders = (object[,])pvarDirs;
	}

	internal object GetFileOrFolderProperties(string strUrl, ListDocsFlags listDocsFlags, bool throwException, out SPBasePermissions permMask)
	{
		Request.GetFileAndFolderProperties(Url, strUrl, listDocsFlags | m_ListDocsFlags | ListDocsFlags.ListDocsFlags_Single, throwException, out var phrStatus, out var pvarFiles, out var pvarDirs, out var _, out var pdwNumberOfDirs);
		if (!throwException && phrStatus < 0)
		{
			permMask = SPBasePermissions.EmptyMask;
			return null;
		}
		object obj = ((pdwNumberOfDirs == 0) ? pvarFiles : pvarDirs);
		object[,] array = (object[,])obj;
		if (array[2, 0] != null)
		{
			permMask = (SPBasePermissions)array[2, 0];
		}
		else
		{
			permMask = SPBasePermissions.EmptyMask;
		}
		return array[1, 0];
	}

	[ClientCallableExceptionConstraint(FixedId = "argumentnull", ErrorType = typeof(ArgumentNullException), Condition = "Atleast one of the parameters is null")]
	[ClientCallableExceptionConstraint(FixedId = "metadataobjectnotfound", ErrorType = typeof(MetadataObjectNotFoundException), Condition = "Entity with the given parameters cannot be found")]
	[ClientCallableMethod(Name = "GetEntity")]
	internal Microsoft.SharePoint.BusinessData.MetadataModel.ClientOM.Entity GetEntity_Client(string @namespace, string name)
	{
		IMetadataCatalog metadataCatalog = null;
		IEntity entity = null;
		try
		{
			metadataCatalog = BdcClientUtil.GetMetadataCatalog(Site);
			if (metadataCatalog == null)
			{
				ULS.SendTraceTag(83461u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Failed to retrieve the metadata catalog for the site collection at Url \"{0}\"", Site.Url);
				throw new InvalidOperationException(SPResource.GetString("NoBdc"));
			}
			entity = BdcClientUtil.GetEntity(metadataCatalog, @namespace, name);
		}
		catch (Exception ex)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(this, ex.Message);
			throw;
		}
		return new Microsoft.SharePoint.BusinessData.MetadataModel.ClientOM.Entity(entity);
	}

	[ClientCallableExceptionConstraint(FixedId = "invalidoperationexception", ErrorType = typeof(InvalidOperationException), Condition = "App with given id is not installed on the web or the app does not have an app web.")]
	[ClientCallableMethod]
	internal SPAppBdcCatalog GetAppBdcCatalogForAppInstance([ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)] Guid appInstanceId)
	{
		if (appInstanceId == Guid.Empty)
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(1581888u, ULSCat.msoulscat_WSS_General, "appInstanceId", typeof(ArgumentException));
		}
		return new SPAppBdcCatalog(this, appInstanceId);
	}

	[ClientCallableMethod]
	internal SPAppBdcCatalog GetAppBdcCatalog()
	{
		return new SPAppBdcCatalog(this);
	}

	[ClientCallableMethod(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	internal SPWebCollection GetSubwebsForCurrentUser(SPSubwebQuery query)
	{
		int nWebTemplateFilter = -1;
		short nConfigurationFilter = -1;
		if (query != null)
		{
			nWebTemplateFilter = query.WebTemplateFilter;
			nConfigurationFilter = (short)query.ConfigurationFilter;
		}
		return GetSubwebsForCurrentUser(nWebTemplateFilter, nConfigurationFilter);
	}

	/// <summary>Returns the collection of subsites beneath the current site of which the current user is a member.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWebCollection" /> object that represents the collection of subsites.</returns>
	public SPWebCollection GetSubwebsForCurrentUser()
	{
		return GetSubwebsForCurrentUser(-1, -1);
	}

	/// <summary>Returns the collection of subsites beneath the current Web site of which the current user is a member based on the specified site definition.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWebCollection" /> object that represents the collection of subsites.</returns>
	/// <param name="nWebTemplateFilter">A 32-bit integer that specifies the site definition. This parameter corresponds to the <paramref name="ID" /> attribute of the Template element in Collaborative Application Markup Language (CAML).</param>
	public SPWebCollection GetSubwebsForCurrentUser(int nWebTemplateFilter)
	{
		return GetSubwebsForCurrentUser(nWebTemplateFilter, -1);
	}

	/// <summary>Returns the collection of subsites beneath the current Web site in which the current user is a member, based on the specified site definition and configuration.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWebCollection" /> object that represents the collection of subsites.</returns>
	/// <param name="nWebTemplateFilter">A 32-bit integer that specifies the site definition. This parameter corresponds to the <paramref name="ID" /> attribute of the Template element in Collaborative Application Markup Language (CAML).</param>
	/// <param name="nConfigurationFilter">A 16-bit integer that specifies the identifier (ID) of a configuration. This parameter corresponds to the <paramref name="ID" /> attribute of the Configuration element in CAML.</param>
	public SPWebCollection GetSubwebsForCurrentUser(int nWebTemplateFilter, short nConfigurationFilter)
	{
		return GetSubwebsFiltered(SPBasePermissions.ViewPages, SPBasePermissions.ViewPages, nWebTemplateFilter, nConfigurationFilter, SPMeeting.MeetingCountFilter.None);
	}

	[ClientCallableMethod(Name = "GetSubwebsFilteredForCurrentUser", OperationType = OperationType.Read, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	internal SPWebInformationCollection GetSubwebsForCurrentUser_Rest(int nWebTemplateFilter, short nConfigurationFilter)
	{
		SPWebCollection subwebsForCurrentUser = GetSubwebsForCurrentUser(nWebTemplateFilter, nConfigurationFilter);
		SPWebInformationCollection sPWebInformationCollection = new SPWebInformationCollection(subwebsForCurrentUser);
		foreach (SPWeb item in subwebsForCurrentUser)
		{
			using (item)
			{
				SPWebInformation wi = new SPWebInformation(item.Created, item.Description, item.ID, item.Language, item.LastItemModifiedDate, item.Title, item.WebTemplateId, item.ServerRelativeUrl, item.WebTemplate, item.Configuration);
				sPWebInformationCollection.Add(wi);
			}
		}
		return sPWebInformationCollection;
	}

	internal SPWebCollection GetSubwebsFiltered(SPBasePermissions permissionMaskFilterForUnique, SPBasePermissions permissionMaskFilterForInherited, int nWebTemplateFilter, short nConfigurationFilter, SPMeeting.MeetingCountFilter meetingCountFilter)
	{
		return new SPWebCollection(new SPWebCollectionProvider(this, permissionMaskFilterForUnique, permissionMaskFilterForInherited, nWebTemplateFilter, nConfigurationFilter, meetingCountFilter), ID);
	}

	internal SPWebPartCollectionInitialState GetWebPartManagerInternalInitialState(Uri pageUrl, int pageVersion, PageView requestedView, bool forRender, bool includeHidden, out long bytes)
	{
		bytes = 0L;
		SPWebPartCollectionInitialState initialState = null;
		byte level = 1;
		bool ghostedPage;
		string siteRoot;
		Guid siteId;
		Guid docId;
		uint docVersion;
		string timeLastModified;
		object buildDependencySetData;
		uint dependencyCount;
		object buildDependencies;
		object oMultipleMeetingDoclibRootFolders;
		string redirectUrl;
		bool ObjectIsList;
		Guid listId;
		string webPartPageContent = GetWebPartPageContent(pageUrl, pageVersion, requestedView, null, forRender, includeHidden, mainFileRequest: false, fetchDependencyInformation: false, out ghostedPage, out siteRoot, out siteId, out bytes, out docId, out docVersion, out timeLastModified, out level, out buildDependencySetData, out dependencyCount, out buildDependencies, out initialState, out oMultipleMeetingDoclibRootFolders, out redirectUrl, out ObjectIsList, out listId);
		if (webPartPageContent != null && initialState != null)
		{
			if (oMultipleMeetingDoclibRootFolders != null)
			{
				string strPageOwningListId = null;
				if (ObjectIsList)
				{
					strPageOwningListId = listId.ToString("B").ToUpper(CultureInfo.InvariantCulture);
				}
				MeetingInformation.SetMultipleMeetingDoclibRootFolders((object[,])oMultipleMeetingDoclibRootFolders, strPageOwningListId);
			}
			m_Site.ServerRelativeUrlInternal = siteRoot;
			m_Site.SiteId = siteId;
			if (HttpContext.Current != null)
			{
				Microsoft.SharePoint.WebPartPages.Utility.SetThreadCulture(this);
			}
		}
		else
		{
			initialState = null;
		}
		return initialState;
	}

	internal SPWebPartManager GetWebPartManagerInternal(Uri pageUrl, int pageVersion, PageView requestedView, bool forRender, bool includeHidden, out long bytes)
	{
		SPWebPartManager sPWebPartManager = null;
		SPWebPartCollectionInitialState webPartManagerInternalInitialState = GetWebPartManagerInternalInitialState(pageUrl, pageVersion, requestedView, forRender, includeHidden, out bytes);
		if (webPartManagerInternalInitialState != null)
		{
			sPWebPartManager = new SPWebPartManager(webPartManagerInternalInitialState);
		}
		if (sPWebPartManager == null)
		{
			string message = SPResource.GetString("FileNotFoundExceptionMessage", pageUrl.ToString());
			throw new FileNotFoundException(message);
		}
		return sPWebPartManager;
	}

	private string GetCurrentFolderUrlFromContext(HttpContext context)
	{
		string result = null;
		if (context != null)
		{
			result = SPContext.GetRootFolderUrlFromContext(context);
			result = ((result == null || !result.StartsWith("/")) ? string.Empty : SPHttpUtility.UrlPathDecode(result.Substring(1), allowHashParameter: false));
		}
		return result;
	}

	internal void ExecuteVisualUpgrade()
	{
		bool allowUnsafeUpdates = AllowUnsafeUpdates;
		AllowUnsafeUpdates = true;
		SetUIVersion(15, setMasterPage: true);
		Update();
		AllowUnsafeUpdates = allowUnsafeUpdates;
	}

	internal string GetWebPartPageContent(Uri pageUrl, int pageVersion, PageView requestedView, HttpContext context, bool forRender, bool includeHidden, bool mainFileRequest, bool fetchDependencyInformation, out bool ghostedPage, out string siteRoot, out Guid siteId, out long bytes, out Guid docId, out uint docVersion, out string timeLastModified, out byte level, out object buildDependencySetData, out uint dependencyCount, out object buildDependencies, out SPWebPartCollectionInitialState initialState, out object oMultipleMeetingDoclibRootFolders, out string redirectUrl, out bool ObjectIsList, out Guid listId)
	{
		using (new SPMonitoredScope("GetWebPartPageContent", 250u, new SPSqlQueryCounter(1)))
		{
			Guid pgDocScopeId = Guid.Empty;
			ghostedPage = false;
			siteRoot = null;
			siteId = Guid.Empty;
			bytes = 0L;
			initialState = null;
			docId = Guid.Empty;
			docVersion = 0u;
			timeLastModified = null;
			oMultipleMeetingDoclibRootFolders = null;
			redirectUrl = null;
			ObjectIsList = false;
			listId = Guid.Empty;
			long pllListFlags = 0L;
			level = 1;
			buildDependencySetData = null;
			dependencyCount = 0u;
			buildDependencies = null;
			if (mainFileRequest && pageVersion == 0 && context != null)
			{
				int? value = SPRequestParameterUtility.GetValue<int?>(context.Request, "PageVersion");
				if (value.HasValue)
				{
					pageVersion = value.Value;
				}
			}
			PageView pageView = requestedView;
			if (pageView == PageView.Default)
			{
				pageView = PageViewFromUri(pageUrl, context);
			}
			string text = pageUrl.ToString();
			string extension = Path.GetExtension(text);
			SPWebApplication webApplication = Site.WebApplication;
			SPFileExtensionsCollection internalAllowedAspNetExtensions = webApplication.InternalAllowedAspNetExtensions;
			if (!internalAllowedAspNetExtensions.ContainExtension(extension))
			{
				ULS.SendTraceTag(8718545u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "Blocking file request with extension \"{0}\" from ASP.Net VirtualPathProvider", extension);
				if (webApplication.Farm.ServerDebugFlags.Contains(2012))
				{
					return null;
				}
			}
			bool pbCanCustomizePages;
			bool pbCanPersonalizeWebParts;
			bool pbCanAddDeleteWebParts;
			bool pbDefaultToPersonal;
			bool pbIsWebWelcomePage;
			string pbstrContent;
			uint pdwPartCount;
			object pvarMetaData;
			uint pdwItemId;
			ulong ppermMask;
			string pbstrFolderUrl;
			string pbstrContentTypeOrder;
			try
			{
				bool pbAccessDenied;
				using (SPMonitoredScope sPMonitoredScope = new SPMonitoredScope("GetFileAndMetaInfo", 100u, new SPSqlQueryCounter(1)))
				{
					Request.GetFileAndMetaInfo(text, (byte)((pageView == PageView.Default) ? PageView.Personal : pageView), 0, (byte)(fetchDependencyInformation ? 1u : 0u), GetCurrentFolderUrlFromContext(context), pageVersion, (byte)(mainFileRequest ? 1u : 0u), out pbCanCustomizePages, out pbCanPersonalizeWebParts, out pbCanAddDeleteWebParts, out ghostedPage, out pbDefaultToPersonal, out pbIsWebWelcomePage, out siteRoot, out siteId, out docVersion, out timeLastModified, out pbstrContent, out pdwPartCount, out pvarMetaData, out oMultipleMeetingDoclibRootFolders, out redirectUrl, out ObjectIsList, out listId, out pdwItemId, out pllListFlags, out pbAccessDenied, out docId, out level, out ppermMask, out buildDependencySetData, out dependencyCount, out buildDependencies, out pbstrFolderUrl, out pbstrContentTypeOrder, out pgDocScopeId);
					if (mainFileRequest)
					{
						SPFileLevelMonitor monitorRecursive = sPMonitoredScope.GetMonitorRecursive<SPFileLevelMonitor>();
						if (monitorRecursive != null)
						{
							monitorRecursive.Level = (SPFileLevel)level;
						}
					}
				}
				if (pbAccessDenied)
				{
					if (ObjectIsList)
					{
						SPSecurity.SetListInHttpContext(context, listId.ToString("B").ToUpper(CultureInfo.InvariantCulture));
					}
					SPGlobal.HandleUnauthorizedAccessException(new UnauthorizedAccessException());
				}
			}
			catch (FileNotFoundException)
			{
				return null;
			}
			if (pbstrFolderUrl != null && pbstrFolderUrl.Length > 0)
			{
				m_strCtoFolderUrl = "/" + pbstrFolderUrl;
				m_strContentTypeOrder = pbstrContentTypeOrder;
			}
			if (redirectUrl != null)
			{
				return null;
			}
			bytes = pbstrContent.Length;
			if (context != null)
			{
				if (!m_bInited && !m_bPublicPropertiesInited && (listId == Guid.Empty || (pllListFlags & 0x2000000) == 0))
				{
					InitWeb();
				}
				if (mainFileRequest)
				{
					SPContext current = SPContext.Current;
					if (current != null)
					{
						SPContextPageInfo sPContextPageInfo = new SPContextPageInfo();
						sPContextPageInfo.ItemId = (int)pdwItemId;
						if (pdwItemId != 0)
						{
							sPContextPageInfo.BasePermissions = (SPBasePermissions)ppermMask;
						}
						sPContextPageInfo.ListId = listId;
						sPContextPageInfo.IsWebWelcomePage = pbIsWebWelcomePage;
						sPContextPageInfo.GhostedPage = ghostedPage;
						sPContextPageInfo.ListFlags = pllListFlags;
						sPContextPageInfo.DocScopeId = pgDocScopeId;
						current.PageItemId = (int)pdwItemId;
						current.ContextPageInfo = sPContextPageInfo;
						if ((pllListFlags & 0x80000000u) != 0)
						{
							current.ForceUpdateViews = true;
						}
						if (Site.WebApplication.RenderingFromMetainfoEnabled && ParsePageContentForFieldValues(pbstrContent))
						{
							AddAdditionalPageItem("FSObjType", "0");
							AddAdditionalPageItem("ID", pdwItemId.ToString(CultureInfo.InvariantCulture));
							AddAdditionalPageItem("FileRef", context.Request.Url.LocalPath);
							AddAdditionalPageItem("PermMask", "0x" + ppermMask.ToString("x", CultureInfo.InvariantCulture));
							SPDemotedFieldKey key = new SPDemotedFieldKey("ContentTypeId");
							if (current.ItemFromPage.ContainsKey(key))
							{
								AddAdditionalPageItem("ContentType", current.ContentTypeInternal(((SPContentTypeId)current.ItemFromPage[key]/*cast due to .constrained prefix*/).ToString()).Name);
							}
							try
							{
								Microsoft.SharePoint.WebPartPages.Utility.SplitUrl(context.Request.Url, out var _, out var leafName);
								AddAdditionalPageItem("FileLeafRef", leafName);
							}
							catch
							{
								ULS.SendTraceTag(1702179950u, ULSCat.msoulscat_WSS_Performance, ULSTraceLevel.Medium, "Error populating FileLeafRef field: pageContent = \"{0}\"", pbstrContent);
							}
							try
							{
								string fileNameWithoutExtension = Path.GetFileNameWithoutExtension(context.Request.Url.ToString());
								AddAdditionalPageItem("BaseName", fileNameWithoutExtension);
							}
							catch
							{
								ULS.SendTraceTag(1702179951u, ULSCat.msoulscat_WSS_Performance, ULSTraceLevel.Medium, "Error populating BaseName field: pageContent = \"{0}\"", pbstrContent);
							}
						}
					}
				}
				SPAppRequestContext.SetResolvedHostHeaderAppIdentifierIfNecessary(m_Site, Request, text);
			}
			DefaultViewOptions defaultView = (pbDefaultToPersonal ? DefaultViewOptions.Personal : DefaultViewOptions.Shared);
			initialState = new SPWebPartCollectionInitialState(this, pageUrl, requestedView, defaultView, pbCanCustomizePages, pbCanPersonalizeWebParts, pbCanAddDeleteWebParts, (int)pdwPartCount, (object[,])pvarMetaData, includeHidden, forRender, context);
			return pbstrContent;
		}
	}

	private static void AddAdditionalPageItem(string strKey, object objValue)
	{
		SPContext current = SPContext.Current;
		if (current != null)
		{
			SPDemotedFieldKey sPDemotedFieldKey = new SPDemotedFieldKey(strKey);
			AddToItemFromPage(string.Empty, sPDemotedFieldKey, objValue, overwrite: true);
			if (!current.CTFieldRefs.Contains(sPDemotedFieldKey))
			{
				current.CTFieldRefs.Add(sPDemotedFieldKey);
			}
			ULS.SendTraceTag(1731359350u, ULSCat.msoulscat_WSS_Performance, ULSTraceLevel.Verbose, "Append Additional field [{0}] with value {1}:", strKey, objValue);
		}
	}

	private static void AddToItemFromPage(string pageContent, SPDemotedFieldKey key, object objValue)
	{
		AddToItemFromPage(pageContent, key, objValue, overwrite: false);
	}

	private static void AddToItemFromPage(string pageContent, SPDemotedFieldKey decodedKey, object objValue, bool overwrite)
	{
		SPContext current = SPContext.Current;
		if (current == null)
		{
			return;
		}
		if (current.ItemFromPage.ContainsKey(decodedKey))
		{
			if (overwrite)
			{
				current.ItemFromPage[decodedKey] = objValue;
			}
			else if (objValue is string)
			{
				if (current.ItemFromPage[decodedKey] != objValue)
				{
					ULS.SendTraceTag(1702179952u, ULSCat.msoulscat_WSS_Performance, ULSTraceLevel.Medium, "Duplicate field [{0}] with different values: old=[{1}], new=[{2}], pageContent = \"{3}\"", decodedKey.ToString(), current.ItemFromPage[decodedKey], objValue, pageContent);
				}
			}
			else
			{
				ULS.SendTraceTag(1702179953u, ULSCat.msoulscat_WSS_Performance, ULSTraceLevel.Medium, "Duplicate field [{0}]: pageContent = \"{1}\"", decodedKey.ToString(), pageContent);
			}
		}
		else
		{
			current.ItemFromPage.Add(decodedKey, objValue);
		}
	}

	/// <summary>Returns the limited Web Part Manager for the specified Web Part page and view. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.WebPartPages.SPLimitedWebPartManager" /> object that represents the Web Part Manager.</returns>
	/// <param name="fullOrRelativeUrl">A string that contains the URL of the Web Part page that is associated with the Web Part Manager. </param>
	/// <param name="scope">A PersonalizationScope value that specifies how the Web Parts are viewed on the Web Part page. </param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPLimitedWebPartManager GetLimitedWebPartManager(string fullOrRelativeUrl, PersonalizationScope scope)
	{
		if (string.IsNullOrEmpty(fullOrRelativeUrl))
		{
			if (fullOrRelativeUrl == null)
			{
				throw new ArgumentNullException("fullOrRelativeUrl");
			}
			throw new ArgumentException("fullOrRelativeUrl");
		}
		if (PersonalizationScope.Shared != scope && scope != PersonalizationScope.User)
		{
			throw new ArgumentException("scope");
		}
		Uri fullUrlFromUrl = GetFullUrlFromUrl(fullOrRelativeUrl);
		return GetLimitedWebPartManagerInternal(fullUrlFromUrl, (scope == PersonalizationScope.User) ? PageView.Personal : PageView.Shared, forRender: false, includeHidden: true);
	}

	internal SPLimitedWebPartManager GetLimitedWebPartManagerInternal(Uri pageUrl, PersonalizationScope scope, object[,] webPartData, object[,] connectionData, IServerDocumentDesigner documentDesigner, IntPtr pWebPartUpdater)
	{
		if (null == pageUrl)
		{
			throw new ArgumentNullException("pageUrl");
		}
		if (!pageUrl.IsAbsoluteUri)
		{
			throw new ArgumentException(WebPartPageResource.GetString("AbsoluteUriRequired"), "pageUrl");
		}
		string strUrl = pageUrl.ToString();
		EnsureAspx(GetWebRelativeUrlFromUrl(strUrl, includeQueryString: false, canonicalizeUrl: true));
		SPWebPartCollectionInitialState initialState = new SPWebPartCollectionInitialState(this, pageUrl, (scope != PersonalizationScope.Shared) ? PageView.Personal : PageView.Shared, webPartData, connectionData, documentDesigner, pWebPartUpdater, forRender: false, HttpContext.Current);
		SPWebPartManager sPWebPartManager = new SPWebPartManager(initialState);
		return sPWebPartManager.LimitedWebPartManager;
	}

	internal SPLimitedWebPartManager GetLimitedWebPartManagerInternal(Uri pageUrl, PageView requestedView, bool forRender, bool includeHidden)
	{
		return GetLimitedWebPartManagerInternal(pageUrl, 0, requestedView, forRender, includeHidden);
	}

	internal SPLimitedWebPartManager GetLimitedWebPartManagerInternal(Uri pageUrl, int pageVersion, PageView requestedView, bool forRender, bool includeHidden)
	{
		if (null == pageUrl)
		{
			throw new ArgumentNullException("pageUrl");
		}
		if (!pageUrl.IsAbsoluteUri)
		{
			throw new ArgumentException(WebPartPageResource.GetString("AbsoluteUriRequired"), "pageUrl");
		}
		EnsureAspx(GetWebRelativeUrlFromUrl(pageUrl.ToString(), includeQueryString: false, canonicalizeUrl: true));
		SPWeb sPWeb = Site.OpenWeb();
		sPWeb.IsOwnedByWebPartManager = true;
		SPWebPartManager sPWebPartManager = null;
		try
		{
			if (AllowUnsafeUpdates)
			{
				sPWeb.AllowUnsafeUpdates = AllowUnsafeUpdates;
			}
			sPWebPartManager = sPWeb.GetWebPartManagerInternal(pageUrl, pageVersion, requestedView, forRender, includeHidden, out var _);
		}
		catch
		{
			sPWeb.Dispose();
			throw;
		}
		return sPWebPartManager?.LimitedWebPartManager;
	}

	/// <summary>Use the <see cref="M:Microsoft.SharePoint.SPFile.GetLimitedWebPartManager(System.Web.UI.WebControls.WebParts.PersonalizationScope)" /> method of the <see cref="T:Microsoft.SharePoint.SPFile" /> class to return an <see cref="T:Microsoft.SharePoint.WebPartPages.SPLimitedWebPartManager" /> object to manage Web Parts instead. (In Windows SharePoint Services 2.0 the GetWebPartCollection method returned the collection of Web Parts on the page at the specified URL.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWebPartCollection" /> object that represents the Web Parts on the Web Part page.</returns>
	/// <param name="fullOrRelativeUrl">A string that contains the absolute URL or the relative URL for the Web Part page.</param>
	/// <param name="storage">An <see cref="T:Microsoft.SharePoint.WebPartPages.Storage" /> value that specifies the scope of the collection that is returned, according to either all users or individual users of the collection.</param>
	[Obsolete("Use SPWeb.GetLimitedWebPartManager instead.")]
	public SPWebPartCollection GetWebPartCollection(string fullOrRelativeUrl, Storage storage)
	{
		if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose))
		{
			ULS.SendTraceTag(926246709u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "{0}", string.Format(CultureInfo.InvariantCulture, "Obsolete API SPWeb.GetWebPartCollection is being called by {0}.\nUse of this API should be eliminated over time to ensure a smooth upgrade to future versions of  Microsoft SharePoint Foundation that no longer support this API.", new object[1] { Microsoft.SharePoint.Utilities.SPUtility.StackTraceString(1) }));
		}
		SPWebPartCollection sPWebPartCollection = null;
		if (Storage.Personal != storage && Storage.Shared != storage)
		{
			throw new ArgumentException(WebPartPageResource.GetString("InvalidStorage"));
		}
		Uri fullUrlFromUrl = GetFullUrlFromUrl(fullOrRelativeUrl);
		try
		{
			SPLimitedWebPartManager limitedWebPartManagerInternal = GetLimitedWebPartManagerInternal(fullUrlFromUrl, (Storage.Shared != storage) ? PageView.Personal : PageView.Shared, forRender: false, includeHidden: true);
			return limitedWebPartManagerInternal.WebPartManager.SPWebParts;
		}
		catch (FileNotFoundException)
		{
			return null;
		}
	}

	internal void EnsureAspx(string relativeUrl)
	{
		EnsureAspx(relativeUrl, allowMasterPage: false);
	}

	internal void EnsureAspx(string relativeUrl, bool allowMasterPage)
	{
		if (relativeUrl == null)
		{
			throw new ArgumentNullException();
		}
		string text = Path.GetExtension(relativeUrl);
		if (!string.IsNullOrEmpty(text))
		{
			text = text.Substring(1);
		}
		if (text == null || text.Length == 0 || (!Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(text, "aspx") && (!allowMasterPage || (!Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(text, "master") && !Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(text, "ascx")))))
		{
			throw new SPException(WebPartPageResource.GetString("InvalidUrlArgument"));
		}
	}

	internal static PageView PageViewFromUri(Uri uri, HttpContext context)
	{
		PageView pageView = PageView.Default;
		if (uri != null)
		{
			string query = uri.Query;
			int num = query.ToUpper(CultureInfo.InvariantCulture).IndexOf("?PAGEVIEW=");
			if (num == -1)
			{
				num = query.ToUpper(CultureInfo.InvariantCulture).IndexOf("&PAGEVIEW=");
			}
			if (num != -1)
			{
				num += 10;
				int num2 = query.IndexOf('&', num);
				string text = ((num2 == -1) ? query.Substring(num) : query.Substring(num, num2 - num));
				if (text.ToUpper(CultureInfo.InvariantCulture) == "PERSONAL")
				{
					pageView = PageView.Personal;
				}
				else if (text.ToUpper(CultureInfo.InvariantCulture) == "SHARED")
				{
					pageView = PageView.Shared;
				}
			}
			if (pageView == PageView.Default && context != null && SPRequestParameterUtility.HasParameter(context.Request, SPWebPartManager._sharedFieldName, SPRequestParameterSource.Form))
			{
				if (SPRequestParameterUtility.GetValue<string>(context.Request, SPWebPartManager._sharedFieldName, SPRequestParameterSource.Form) == "true")
				{
					pageView = PageView.Shared;
				}
				else if (SPRequestParameterUtility.GetValue<string>(context.Request, SPWebPartManager._sharedFieldName, SPRequestParameterSource.Form) == "false")
				{
					pageView = PageView.Personal;
				}
			}
		}
		return pageView;
	}

	/// <summary>Processes the specified batch string of commands for sending multiple requests to the server per transaction.</summary>
	/// <returns>A string that contains the results.</returns>
	/// <param name="strBatchData">A Collaborative Application Markup Language (CAML) string that contains the batch string of commands, which consists of a Batch element and any number of subordinate Method elements that each specify a Windows SharePoint Services remote procedure call (RPC) method.</param>
	public string ProcessBatchData(string strBatchData)
	{
		using SPChunkedStringBuffer sPChunkedStringBuffer = new SPChunkedStringBuffer();
		using (SPXmlTextWriter sPXmlTextWriter = new SPXmlTextWriter(sPChunkedStringBuffer))
		{
			ProcessBatchData(sPXmlTextWriter, strBatchData);
			sPXmlTextWriter.Flush();
		}
		return sPChunkedStringBuffer.ToString();
	}

	internal void ProcessBatchData(XmlTextWriter w, string strBatchData)
	{
		if (SPMeeting.IsMeetingWorkspaceWeb(this))
		{
			MeetingInformation.InitInstanceInfo();
		}
		SPXmlStringCallback pResultCallback = new SPXmlStringCallback(w);
		Request.ProcessBatchData(Url, strBatchData, pResultCallback);
	}

	/// <summary>Returns a collection of list objects of the specified type from the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListCollection" /> object that represents the lists.</returns>
	/// <param name="baseType">An <see cref="T:Microsoft.SharePoint.SPBaseType" /> value that specifies the base list type.</param>
	public SPListCollection GetListsOfType(SPBaseType baseType)
	{
		return new SPListCollection(this, baseType);
	}

	internal SPListCollection GetListsOfType(SPBaseType baseType, SPBaseType baseTypeAlt, bool bGetRecycleBinCount)
	{
		return new SPListCollection(this, baseType, baseTypeAlt, bGetRecycleBinCount);
	}

	internal SPListCollection GetListsOfTemplate(SPListTemplateType templateType)
	{
		return new SPListCollection(this, templateType);
	}

	/// <summary>Returns the collection of available cross-language Web templates.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWebTemplateCollection" /> object that represents the Web templates.</returns>
	public SPWebTemplateCollection GetAvailableCrossLanguageWebTemplates()
	{
		ArrayList webTemplatesArray = new ArrayList();
		if (!AllWebTemplatesAllowed)
		{
			XmlNode availableWebTemplateRootXmlNode = GetAvailableWebTemplateRootXmlNode();
			XmlNode lcidXmlNode = GetLcidXmlNode(availableWebTemplateRootXmlNode, "all");
			if (lcidXmlNode != null)
			{
				Hashtable webTemplateUniqueIdHash = new Hashtable();
				uint language = Language;
				bool flag = false;
				try
				{
					SPWebTemplateCollection webTemplates = Site.GetWebTemplates(language);
					flag = FindAvailableWebTemplates(lcidXmlNode, "all", webTemplates, webTemplateUniqueIdHash, webTemplatesArray);
				}
				catch (SPException)
				{
				}
				if (!flag)
				{
					SPLanguageCollection installedLanguages = RegionalSettings.InstalledLanguages;
					foreach (SPLanguage item in installedLanguages)
					{
						language = (uint)item.LCID;
						SPWebTemplateCollection webTemplates2 = Site.GetWebTemplates(language);
						if (FindAvailableWebTemplates(lcidXmlNode, "all", webTemplates2, webTemplateUniqueIdHash, webTemplatesArray))
						{
							break;
						}
					}
				}
			}
		}
		return new SPWebTemplateCollection(webTemplatesArray);
	}

	/// <summary>Returns the Web templates that are available for creating subsites beneath the specified subsite, based on the specified locale identifier.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWebTemplateCollection" /> object that represents the Web templates.</returns>
	/// <param name="lcid">An unsigned 32-bit integer that specifies the locale ID.</param>
	public SPWebTemplateCollection GetAvailableWebTemplates(uint lcid)
	{
		return GetAvailableWebTemplates(lcid, doIncludeCrossLanguage: true);
	}

	/// <summary>Returns the site templates that are available for creating subsites beneath the Web site, based on the specified locale identifier; also returns a Boolean value that specifies whether language neutral site templates should also be returned.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWebTemplateCollection" /> object that represents the Web templates.</returns>
	/// <param name="lcid">An unsigned 32-bit integer that specifies the locale ID.</param>
	/// <param name="doIncludeCrossLanguage">true to include language-neutral site templates; otherwise, false.</param>
	[ClientCallableMethod(Name = "GetAvailableWebTemplates", OperationType = OperationType.Read)]
	public SPWebTemplateCollection GetAvailableWebTemplates(uint lcid, bool doIncludeCrossLanguage)
	{
		SPWebTemplateCollection webTemplates = Site.GetWebTemplates(lcid);
		SPWebTemplateCollection sPWebTemplateCollection = null;
		if (AllWebTemplatesAllowed)
		{
			return webTemplates;
		}
		XmlNode availableWebTemplateRootXmlNode = GetAvailableWebTemplateRootXmlNode();
		Hashtable webTemplateUniqueIdHash = new Hashtable();
		ArrayList webTemplatesArray = new ArrayList();
		XmlNode lcidXmlNode = GetLcidXmlNode(availableWebTemplateRootXmlNode, lcid.ToString(CultureInfo.InvariantCulture));
		if (lcidXmlNode != null)
		{
			FindAvailableWebTemplates(lcidXmlNode, lcid.ToString(CultureInfo.InvariantCulture), webTemplates, webTemplateUniqueIdHash, webTemplatesArray);
		}
		if (doIncludeCrossLanguage)
		{
			XmlNode lcidXmlNode2 = GetLcidXmlNode(availableWebTemplateRootXmlNode, "all");
			if (lcidXmlNode2 != null)
			{
				FindAvailableWebTemplates(lcidXmlNode2, lcid.ToString(CultureInfo.InvariantCulture), webTemplates, webTemplateUniqueIdHash, webTemplatesArray);
			}
		}
		return new SPWebTemplateCollection(webTemplatesArray);
	}

	private bool FindAvailableWebTemplates(XmlNode lcidNode, string lcidDisplayValue, SPWebTemplateCollection allWebTemplates, Hashtable webTemplateUniqueIdHash, ArrayList webTemplatesArray)
	{
		bool result = true;
		XmlNode xmlNode = lcidNode.FirstChild;
		while (xmlNode != null)
		{
			if (string.Compare(xmlNode.LocalName, "webtemplate", StringComparison.OrdinalIgnoreCase) == 0)
			{
				string value = xmlNode.Attributes["name"].Value;
				if (!string.IsNullOrEmpty(value) && !webTemplateUniqueIdHash.ContainsKey(value))
				{
					SPWebTemplate sPWebTemplate = null;
					try
					{
						sPWebTemplate = allWebTemplates[value];
					}
					catch (ArgumentException)
					{
					}
					if (sPWebTemplate != null)
					{
						webTemplateUniqueIdHash.Add(value, value);
						webTemplatesArray.Add(sPWebTemplate);
					}
					else
					{
						result = false;
						ULS.SendTraceTag(926246712u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "GetAvailableWebTemplates(uint) invalid web template ignored: LCID ({0}), WebTemplateId ({1})", lcidDisplayValue, value);
					}
				}
				xmlNode = xmlNode.NextSibling;
				continue;
			}
			throw new XmlException();
		}
		return result;
	}

	private XmlNode GetAvailableWebTemplateRootXmlNode()
	{
		string s = (string)AllProperties["__WebTemplates"];
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(s)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		return xmlDocument.DocumentElement;
	}

	/// <summary>Specifies a set of language-neutral Web templates that are available for creating subsites below the Web site, regardless of locale.</summary>
	/// <param name="webTemplates">A collection of <see cref="T:Microsoft.SharePoint.SPWebTemplate" /> objects.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.CollectionOfSPTypesParameter)]
	public void SetAvailableCrossLanguageWebTemplates(Collection<SPWebTemplate> webTemplates)
	{
		SetAvailableWebTemplates(webTemplates, 0u, useLcid: false);
	}

	/// <summary>Specifies the Web templates that are available for creating subsites below the Web site for the specified locale.</summary>
	/// <param name="webTemplates">A collection of <see cref="T:Microsoft.SharePoint.SPWebTemplate" /> objects. </param>
	/// <param name="lcid">An unsigned 32-bit integer that specifies the locale ID. </param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.CollectionOfSPTypesParameter)]
	public void SetAvailableWebTemplates(Collection<SPWebTemplate> webTemplates, uint lcid)
	{
		SetAvailableWebTemplates(webTemplates, lcid, useLcid: true);
	}

	private void SetAvailableWebTemplates(Collection<SPWebTemplate> webTemplates, uint lcid, bool useLcid)
	{
		if (webTemplates == null)
		{
			throw new ArgumentNullException("webTemplates");
		}
		string empty = string.Empty;
		empty = ((!useLcid) ? "all" : lcid.ToString(CultureInfo.InvariantCulture));
		Collection<string> collection = new Collection<string>();
		foreach (SPWebTemplate webTemplate in webTemplates)
		{
			string name = webTemplate.Name;
			if (!collection.Contains(name))
			{
				collection.Add(name);
			}
		}
		string text = (string)AllProperties["__WebTemplates"];
		XmlDocument xmlDocument = null;
		XmlNode xmlNode = null;
		XmlNode xmlNode2 = null;
		if (!string.IsNullOrEmpty(text))
		{
			xmlDocument = new XmlDocument();
			using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(text)))
			{
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				xmlDocument.Load(xmlTextReader);
			}
			xmlNode = xmlDocument.DocumentElement;
			xmlNode2 = GetLcidXmlNode(xmlNode, empty);
		}
		else
		{
			xmlDocument = new XmlDocument();
			xmlNode = SPGlobal.CreateNodeAndSetInnerXml(xmlDocument, "webtemplates", string.Empty);
			xmlDocument.AppendChild(xmlNode);
		}
		if (xmlNode2 == null)
		{
			xmlNode2 = SPGlobal.CreateNodeAndSetAttrib(xmlDocument, "lcid", "id", empty);
			xmlNode.AppendChild(xmlNode2);
		}
		else
		{
			xmlNode2.RemoveAll();
			SPGlobal.SetNamedStringItem(xmlDocument, xmlNode2, "id", empty);
		}
		foreach (string item in collection)
		{
			XmlNode newChild = SPGlobal.CreateNodeAndSetAttrib(xmlDocument, "webtemplate", "name", item);
			xmlNode2.AppendChild(newChild);
		}
		AllProperties["__WebTemplates"] = xmlNode.OuterXml;
	}

	private static XmlNode GetLcidXmlNode(XmlNode parentNode, string lcid)
	{
		XmlNode xmlNode = parentNode.FirstChild;
		XmlNode xmlNode2 = null;
		while (xmlNode != null && xmlNode2 == null)
		{
			if (string.Compare(xmlNode.LocalName, "lcid", StringComparison.OrdinalIgnoreCase) == 0 && string.Compare(xmlNode.Attributes["id"].Value, lcid, StringComparison.OrdinalIgnoreCase) == 0)
			{
				xmlNode2 = xmlNode;
			}
			xmlNode = xmlNode.NextSibling;
		}
		return xmlNode2;
	}

	/// <summary>Resets the available Web templates on the Web site to the complete set of Web templates.</summary>
	public void AllowAllWebTemplates()
	{
		if (AllProperties.ContainsKey("__WebTemplates"))
		{
			AllProperties["__WebTemplates"] = "";
		}
	}

	internal SPWebTemplateCollection GetWebSolutionSpecifiedWebTemplates(uint lcid)
	{
		return new SPWebTemplateCollection(this, lcid);
	}

	[ClientCallableMethod(Name = "GetCatalog", CacheReturnValue = true, OperationType = OperationType.Read)]
	internal SPList GetCatalog_Client(int typeCatalog)
	{
		return GetCatalog((SPListTemplateType)typeCatalog);
	}

	/// <summary>Returns the list template gallery, site template gallery, or Web Part gallery for the Web site. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the gallery.</returns>
	/// <param name="typeCatalog">An <see cref="T:Microsoft.SharePoint.SPListTemplateType" /> value that specifies the type for the gallery</param>
	[ClientCallableMethod(CacheReturnValue = true)]
	public SPList GetCatalog(SPListTemplateType typeCatalog)
	{
		SPList result = null;
		if (m_catalogs == null)
		{
			m_catalogs = new SPListCollection(this, SPListPropertyFlags.IsCatalog);
			m_catalogs.IncludeRootFolder = Lists.IncludeRootFolder;
			m_catalogs.ListsForCurrentUser = SPUtilityInternal.IsUserAuthenticated;
		}
		foreach (SPList catalog in m_catalogs)
		{
			if (catalog.BaseTemplate == typeCatalog)
			{
				result = catalog;
				break;
			}
		}
		return result;
	}

	internal void InvalidateCatalogsCache()
	{
		m_catalogs = null;
	}

	/// <summary>Returns the base URL for the current request.</summary>
	/// <returns>A string that contains the base URL.</returns>
	/// <param name="r">A System.Web.HttpRequest object that represents the request.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static string OriginalBaseUrl(HttpRequest r)
	{
		string text = SPAlternateUrl.ContextUri.GetLeftPart(UriPartial.Authority).ToString() + Microsoft.SharePoint.Utilities.SPUtility.OriginalServerRelativeRequestUrl;
		int num = text.IndexOf("?");
		if (-1 != num)
		{
			return text.Substring(0, num);
		}
		return text;
	}

	/// <summary>Searches list data in the Web site for the specified string.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPSearchResultCollection" /> object that represents the search results.</returns>
	/// <param name="strSearchTerm">The string to search for in the lists.</param>
	public SPSearchResultCollection SearchListItems(string strSearchTerm)
	{
		return SearchListItems(strSearchTerm, 0u, null);
	}

	/// <summary>Searches list data in the Web site for the specified string, based on the specified row limit and page position for the return set.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPSearchResultCollection" /> object that represents the search results.</returns>
	/// <param name="strSearchTerm">The string to search for in the lists.</param>
	/// <param name="nRowLimit">A 32-bit unsigned integer that specifies the row limit.</param>
	/// <param name="pagePos">An <see cref="T:Microsoft.SharePoint.SPSearchResultCollectionPosition" /> object that specifies the position in a paged view of the search results.</param>
	public SPSearchResultCollection SearchListItems(string strSearchTerm, uint nRowLimit, SPSearchResultCollectionPosition pagePos)
	{
		return new SPSearchResultCollection(this, strSearchTerm, SPSiteSearchScope.ListItems, nRowLimit, pagePos);
	}

	/// <summary>Obsolete. For Search, use the Execute method of the <see cref="T:Microsoft.SharePoint.Search.Query.KeywordQuery" /> class or the <see cref="T:Microsoft.SharePoint.Search.Query.FullTextSqlQuery" /> class instead. (In Windows SharePoint Services 2.0, the SearchDocuments method searched documents in the Web site for the specified string.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPSearchResultCollection" /> object that represents the search results.</returns>
	/// <param name="strSearchTerm">The string to search for in the documents.</param>
	public SPSearchResultCollection SearchDocuments(string strSearchTerm)
	{
		return SearchDocuments(strSearchTerm, 0u, null);
	}

	/// <summary>Obsolete. For Search, use the Execute method of the <see cref="T:Microsoft.SharePoint.Search.Query.KeywordQuery" /> class or the <see cref="T:Microsoft.SharePoint.Search.Query.FullTextSqlQuery" /> class instead. (In Windows SharePoint Services 2.0, the SearchDocuments method searched documents in the Web site for the specified string based on the specified row limit and page position for the return set.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPSearchResultCollection" /> object that represents the search results.</returns>
	/// <param name="strSearchTerm">The string to search for in the documents.</param>
	/// <param name="nRowLimit">A 32-bit unsigned integer that specifies the row limit.</param>
	/// <param name="pagePos">An <see cref="T:Microsoft.SharePoint.SPSearchResultCollectionPosition" /> object that specifies the position in a paged view of the search results.</param>
	public SPSearchResultCollection SearchDocuments(string strSearchTerm, uint nRowLimit, SPSearchResultCollectionPosition pagePos)
	{
		return new SPSearchResultCollection(this, strSearchTerm, SPSiteSearchScope.Documents, nRowLimit, pagePos);
	}

	/// <summary>Performs a query for list items across multiple lists, which can be located in multiple Web sites in the same Web site collection.</summary>
	/// <returns>A System.Data.DataTable object that represents the result of the query. Each DataRow object in the DataTable.Rows collection represents a single item that satisfies the query. Each DataColumn object in the DataTable.Columns collection represents a field that is requested in the query fields, and the column name of the field equals the value of the <paramref name="Name" /> attribute for that field. In addition, DataTable.Columns contains a DataColumn named ListId, which identifies the list that contains each item, a DataColumn named WebId, which identifies the Web site that contains each item, and a DataColumn named ID, which identifies each item.</returns>
	/// <param name="query">An <see cref="T:Microsoft.SharePoint.SPSiteDataQuery" /> object that describes the query to perform, as well as specifying which Web sites and lists participate, what fields to return, and the Where and OrderBy sections to apply.</param>
	public DataTable GetSiteData(SPSiteDataQuery query)
	{
		uint num = 0u;
		uint num2 = 0u;
		object[,] array = null;
		object pvarColumns = null;
		SP2DSafeArrayWriter sP2DSafeArrayWriter = null;
		DataTable dataTable = null;
		if (query == null)
		{
			throw new ArgumentNullException();
		}
		using (new SPMonitoredScope("GetSiteData", 1000u, new SPSqlQueryCounter(10)))
		{
			sP2DSafeArrayWriter = new SP2DSafeArrayWriter();
			if (query.QueryThrottleMode != SPQueryThrottleOption.Default)
			{
				Request.SetVar(Url, "ThrottleMode", ((uint)query.QueryThrottleMode).ToString(CultureInfo.InvariantCulture));
			}
			else
			{
				Request.SetVar(Url, "ThrottleMode", null);
			}
			Request.CrossListQuery(Url, query.Webs, query.Lists, query.ViewXml, sP2DSafeArrayWriter, out pvarColumns);
			array = sP2DSafeArrayWriter.DataArray;
			num = Math.Min((uint)sP2DSafeArrayWriter.RowCount, query.RowLimit);
			num2 = (uint)sP2DSafeArrayWriter.ColumnCount;
			num = Math.Min(num, query.RowLimit);
			dataTable = new DataTable();
			dataTable.Locale = CultureInfo.InvariantCulture;
			if (array != null)
			{
				object[] array2 = (object[])pvarColumns;
				for (uint num3 = 0u; num3 < num2; num3++)
				{
					string text = Convert.ToString(array2[num3], CultureInfo.InvariantCulture);
					if (text == "ListProperty.ListId")
					{
						text = "ListId";
					}
					else if (text == "ProjectProperty.WebId")
					{
						text = "WebId";
					}
					if (!dataTable.Columns.Contains(text))
					{
						dataTable.Columns.Add(new DataColumn(text, typeof(string)));
					}
				}
				for (uint num4 = 0u; num4 < num; num4++)
				{
					DataRow dataRow = dataTable.NewRow();
					for (uint num5 = 0u; num5 < num2; num5++)
					{
						string text2 = Convert.ToString(array2[num5], CultureInfo.InvariantCulture);
						if (text2 == "ListProperty.ListId")
						{
							text2 = "ListId";
						}
						else if (text2 == "ProjectProperty.WebId")
						{
							text2 = "WebId";
						}
						dataRow[text2] = Convert.ToString(array[num5, num4], CultureInfo.InvariantCulture);
					}
					dataTable.Rows.Add(dataRow);
				}
			}
		}
		return dataTable;
	}

	private void InitPortalServerSettings()
	{
		if (!m_bPortalSettingsInited)
		{
			Request.GetPortalServerSettings(m_strDefaultUrl, bGetParentWebInfo: false, out m_strPortalUrl, out m_strPortalName);
			m_bPortalSettingsInited = true;
		}
	}

	private void InitRareProps()
	{
		if (!m_bRarePropsInited)
		{
			Request.GetRarelyUsedWebProps(m_strDefaultUrl, out m_CurrencyLocaleID);
			m_bRarePropsInited = true;
		}
	}

	/// <summary>Returns a table that contains information about the usage of a Web site, based on the specified report type and time interval.</summary>
	/// <returns>A System.Data.DataTable object that contains the information.</returns>
	/// <param name="itemType">An <see cref="T:Microsoft.SharePoint.Administration.SPUsageReportType" /> value that specifies the type of report to be created.</param>
	/// <param name="periodType">An <see cref="T:Microsoft.SharePoint.Administration.SPUsagePeriodType" /> value that specifies the time interval to use in the information that is returned.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public DataTable GetUsageData(SPUsageReportType itemType, SPUsagePeriodType periodType)
	{
		return GetUsageData(itemType, periodType, 0, DateTime.Now.Subtract(new TimeSpan(1, 0, 0, 0)));
	}

	/// <summary>Returns a table that contains information about the usage of a Web site based on the specified report type, time interval, number of columns to display, and last day to display.</summary>
	/// <returns>A System.Data.DataTable object that contains the information.</returns>
	/// <param name="itemType">An <see cref="T:Microsoft.SharePoint.Administration.SPUsageReportType" /> value that specifies the type of report to be created.</param>
	/// <param name="periodType">An <see cref="T:Microsoft.SharePoint.Administration.SPUsagePeriodType" /> value that specifies the time interval to use in the information that is returned.</param>
	/// <param name="numColsToDisplay">A 32-bit integer that specifies the number of columns to return in the table.</param>
	/// <param name="lastDayToDisplay">A System.DateTime value that specifies the most recent day to represent in the information that is returned. The value that is passed in this parameter must specify a time that is greater than or equal to the last time usage processing was run for the site.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public DataTable GetUsageData(SPUsageReportType itemType, SPUsagePeriodType periodType, int numColsToDisplay, DateTime lastDayToDisplay)
	{
		SPUsage.UsageDetailsInfo usageDetailsInfo = new SPUsage.UsageDetailsInfo(this, itemType, periodType, numColsToDisplay, lastDayToDisplay);
		return usageDetailsInfo.Dt;
	}

	internal object GetWebContentIndexingTimestamps()
	{
		Request.GetWebsWithTimestamps(Url, out var pvarSubwebs);
		return pvarSubwebs;
	}

	/// <summary>Returns a collection of recycle bin items that are based on the specified query.  </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRecycleBinItemCollection" /> object that represents a collection of recycle bin items.</returns>
	/// <param name="query">An <see cref="T:Microsoft.SharePoint.SPRecycleBinQuery" /> object that represents a query on items in the recycle bin. </param>
	public SPRecycleBinItemCollection GetRecycleBinItems(SPRecycleBinQuery query)
	{
		return SPRecycleBinUtility.GetRecycleBinItems(null, this, query);
	}

	/// <summary>Inserts an event in the events table for the specified custom prematching GUID, event data, event type, and reusable access control list (ACL). </summary>
	/// <param name="key">A System.Guid that represents the prematching identifier.</param>
	/// <param name="eventData">A Collaborative Application Markup Language (CAML) string that contains the event data.</param>
	/// <param name="eventType">A 32-bit integer that specifies the event type.</param>
	/// <param name="reusableAcl">An <see cref="T:Microsoft.SharePoint.SPReusableAcl" /> object that represents the ACL.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public void InsertAlertEvent(Guid key, string eventData, int eventType, SPReusableAcl reusableAcl)
	{
		if (reusableAcl == null)
		{
			throw new ArgumentNullException("reusableAcl");
		}
		InsertAlertEvent(key, eventData, eventType, reusableAcl.Buffer);
	}

	/// <summary>Inserts an event in the events table for the specified custom prematching GUID, event data, event type, and access control list (ACL). </summary>
	/// <param name="key">A System.Guid that represents the prematching identifier.</param>
	/// <param name="eventData">A Collaborative Application Markup Language (CAML) string that contains the event data.</param>
	/// <param name="eventType">A 32-bit integer that specifies the event type.</param>
	/// <param name="acl">A byte array that contains the ACL.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void InsertAlertEvent(Guid key, string eventData, int eventType, byte[] acl)
	{
		eventType &= 0xFFF;
		Request.InsertAlertEvent(Url, eventType, Site.ID, ID, key, 0u, "itemName", CurrentUser.Name, eventData, acl);
	}

	/// <summary>Returns the first 1000 changes listed in the current change log for the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChangeCollection" /> object that represents the changes.</returns>
	public SPChangeCollection GetChanges()
	{
		return GetChanges(new SPChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: true));
	}

	/// <summary>Returns a collection of changes starting from a particular point in the change log.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChangeCollection" /> object that represents the changes that have occurred in the site collection since the date and time specified by the change token.</returns>
	/// <param name="changeToken">An <see cref="T:Microsoft.SharePoint.SPChangeToken" /> object that specifies a starting date and time. An <see cref="T:Microsoft.SharePoint.SPException" /> exception is thrown if the token refers to a time before the start of the current change log. To start at the beginning of the change log, pass a null token.</param>
	public SPChangeCollection GetChanges(SPChangeToken changeToken)
	{
		SPChangeQuery sPChangeQuery = new SPChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: true);
		sPChangeQuery.ChangeTokenStart = changeToken;
		return new SPChangeCollection(this, sPChangeQuery);
	}

	internal SPChangeCollection GetChanges(SPChangeToken changeToken, SPChangeToken changeTokenEnd, bool ignoreStartNotFoundError, long fetchLimit)
	{
		SPChangeQuery sPChangeQuery = new SPChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: true);
		sPChangeQuery.ChangeTokenStart = changeToken;
		sPChangeQuery.ChangeTokenEnd = changeTokenEnd;
		sPChangeQuery.IgnoreStartTokenNotFoundError = ignoreStartNotFoundError;
		sPChangeQuery.FetchLimit = fetchLimit;
		return new SPChangeCollection(this, sPChangeQuery);
	}

	/// <summary>Returns a collection of changes logged over a specified period of time.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChangeCollection" /> object that represents the changes.</returns>
	/// <param name="changeToken">An <see cref="T:Microsoft.SharePoint.SPChangeToken" /> object that specifies the starting date and time.</param>
	/// <param name="changeTokenEnd">An <see cref="T:Microsoft.SharePoint.SPChangeToken" /> object that specifies the ending date and time.</param>
	public SPChangeCollection GetChanges(SPChangeToken changeToken, SPChangeToken changeTokenEnd)
	{
		return GetChanges(changeToken, changeTokenEnd, ignoreStartNotFoundError: false, 1000L);
	}

	/// <summary>Returns a collection of changes from the change log filtered by the specified query.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChangeCollection" /> object that represents the changes recorded for the Web site, filtered by the specified query. The maximum number of changes that can be returned in a single collection is 1000.</returns>
	/// <param name="query">An <see cref="T:Microsoft.SharePoint.SPChangeQuery" /> object that represents the query.</param>
	[ClientCallable]
	public SPChangeCollection GetChanges([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPChangeQuery query)
	{
		return new SPChangeCollection(this, query);
	}

	internal void Invalidate(SPContentTypeClass @class)
	{
		if (@class == SPContentTypeClass.Field)
		{
			m_flds = null;
			m_fldsAll = null;
		}
		else
		{
			m_cts = null;
			m_ctsAll = null;
		}
	}

	internal void InvalidateReadonlyPart(SPContentTypeClass @class)
	{
		if (@class == SPContentTypeClass.Field)
		{
			m_fldsAll = null;
		}
		else
		{
			m_ctsAll = null;
		}
	}

	internal void PinResource(object obj)
	{
		if (m_hdPinned == null)
		{
			m_hdPinned = new HybridDictionary();
		}
		m_hdPinned[obj] = true;
	}

	internal void UnpinResource(object obj)
	{
		if (m_hdPinned != null && m_hdPinned.Contains(obj))
		{
			m_hdPinned.Remove(obj);
		}
	}

	internal void ReleasePinnedResource()
	{
		if (m_hdPinned != null)
		{
			foreach (IReleaseResource key in m_hdPinned.Keys)
			{
				key.Release();
			}
			m_hdPinned = null;
		}
		object obj = SPThreadContext.Get("TotalCoordinatedStreamBufferDiskAllocs");
		if (obj != null)
		{
			long num = (long)obj;
			ULS.SendTraceTag(2229890u, ULSCat.msoulscat_WSS_Files, (num > 100) ? ULSTraceLevel.Medium : ULSTraceLevel.VerboseEx, "Disk allocations made for file operations: {0}.", num);
		}
	}

	private static SPWebProvisioningProvider GetProvisioningProvider(string sProvisionAssembly, string sProvisionClass)
	{
		Assembly assembly = null;
		Type type = null;
		try
		{
			assembly = Assembly.Load(sProvisionAssembly);
			type = assembly.GetType(sProvisionClass, throwOnError: true, ignoreCase: false);
			object obj = Activator.CreateInstance(type);
			return (SPWebProvisioningProvider)obj;
		}
		catch (Exception ex)
		{
			throw new InvalidOperationException(SPResource.GetString("ProvisionFailLoadAssembly", sProvisionClass, sProvisionAssembly) + ": " + ex.Message);
		}
	}

	private void DoProvisioningCallback(string sProvisionAssembly, string sProvisionClass, string sProvisionData)
	{
		SPWebProvisioningProvider provisioningProvider = GetProvisioningProvider(sProvisionAssembly, sProvisionClass);
		SPWebProvisioningProperties sPWebProvisioningProperties = new SPWebProvisioningProperties();
		sPWebProvisioningProperties.Web = this;
		sPWebProvisioningProperties.Data = sProvisionData;
		provisioningProvider.Provision(sPWebProvisioningProperties);
	}

	private void SyncNewLists(bool bCreateFromSTP)
	{
		IDictionary<Guid, bool> dictionary = ListIdsToFixup();
		foreach (SPList list in Lists)
		{
			if (!dictionary.ContainsKey(list.ID))
			{
				dictionary[list.ID] = false;
			}
		}
		foreach (KeyValuePair<Guid, bool> item in dictionary)
		{
			SPList sPList2 = Lists[item.Key];
			if (sPList2.Version > 0)
			{
				Request.ClearListCache();
			}
			if (item.Value)
			{
				sPList2.FixFieldsFromColumnTemplate();
				SPContentType.SyncNewList(sPList2, bCreateFromSTP);
				Lists.FixEventReceivers(sPList2.ID);
			}
			else
			{
				if (sPList2.ContentTypes.Count <= 0)
				{
					continue;
				}
				foreach (SPContentType contentType in sPList2.ContentTypes)
				{
					AvailableContentTypes[contentType.Id.Parent]?.CopyWorkflowAssociationsTo(contentType);
				}
			}
		}
	}

	internal void ResetContentTypeOrderCache()
	{
		m_strCtoFolderUrl = null;
		m_strContentTypeOrder = null;
	}

	internal string GetContentTypeOrder(string serverRelativeUrl)
	{
		if (m_strCtoFolderUrl != null && serverRelativeUrl == m_strCtoFolderUrl)
		{
			if (m_strContentTypeOrder == null)
			{
				return string.Empty;
			}
			return m_strContentTypeOrder;
		}
		return null;
	}

	private IDictionary<Guid, bool> ListIdsToFixup()
	{
		Dictionary<Guid, bool> dictionary = new Dictionary<Guid, bool>();
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetListIdsToSync(Site.ID, ID);
		using SqlDataReader sqlDataReader = Site.SqlSession.ExecuteReader(sPSqlCommand);
		while (sqlDataReader.Read())
		{
			dictionary[(Guid)sqlDataReader[0]] = true;
		}
		return dictionary;
	}

	internal Guid GetWebIdOfList(Guid lid)
	{
		SqlSession sqlSession = Site.SqlSession;
		Guid result = Guid.Empty;
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetWebIdOfListId(Site.ID, lid);
		using (SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sPSqlCommand))
		{
			while (sqlDataReader.Read())
			{
				if (!sqlDataReader.IsDBNull(0))
				{
					result = sqlDataReader.GetGuid(0);
					break;
				}
			}
		}
		return result;
	}

	internal SP2DSafeArrayWriter FetchActiveFeaturesFromRequest(SPFeatureScope scope)
	{
		SP2DSafeArrayWriter sP2DSafeArrayWriter = new SP2DSafeArrayWriter();
		Request.FetchActiveFeaturesFromSessionCache(Url, (int)scope, sP2DSafeArrayWriter);
		return sP2DSafeArrayWriter;
	}

	internal SPUserCustomActionCollection GetUserCustomActionsIfExists()
	{
		if (m_UserCustomActions == null && !HasWebScopedUserCustomActions)
		{
			return null;
		}
		return UserCustomActions;
	}

	internal SP2DSafeArrayWriter GetUserCustomActionsFromSessionCache(Guid scopeId, SPUserCustomActionScope scope)
	{
		SP2DSafeArrayWriter sP2DSafeArrayWriter = new SP2DSafeArrayWriter();
		Request.GetUserCustomActionsFromSessionCache(Url, scopeId, (int)scope, sP2DSafeArrayWriter);
		return sP2DSafeArrayWriter;
	}

	internal void GetMetadataForUrl(string relUrl, int mondoProcHint, out Guid listId, out int itemId, out int typeOfObject, out object fileOrFolder)
	{
		Request.GetMetadataForUrl(relUrl, mondoProcHint, out listId, out itemId, out typeOfObject, out fileOrFolder);
	}

	internal void ForceDeleteList(string url)
	{
		string serverRelativeUrlFromUrl = GetServerRelativeUrlFromUrl(url);
		Request.ForceDeleteList(ServerRelativeUrl, serverRelativeUrlFromUrl);
	}

	internal void SetUIVersion(int value, bool setMasterPage)
	{
		InitWeb();
		if (!Enum.IsDefined(typeof(SPValidUIVersion), value) || value > 255)
		{
			throw new ArgumentOutOfRangeException("value");
		}
		if (setMasterPage)
		{
			ULS.SendTraceTag(1667641461u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Setting UIVersion '{0}' on web url '{1}'", value.ToString(CultureInfo.InvariantCulture), Url);
			m_bIsDirty = true;
			if (setMasterPage)
			{
				if (value == 4)
				{
					if (WebTemplateId == 2)
					{
						SwitchMasterPages("v15master", "v15customMaster", "v4master", "v4customMaster", "mwsdefaultv4.master");
					}
					else
					{
						SwitchMasterPages("v15master", "v15customMaster", "v4master", "v4customMaster", "v4.master");
					}
				}
				else if (WebTemplateId == 2)
				{
					SwitchMasterPages("v4master", "v4customMaster", "v15master", "v15customMaster", "mwsdefaultv15.master");
				}
				else
				{
					SwitchMasterPages("v4master", "v4customMaster", "v15master", "v15customMaster", "seattle.master");
				}
			}
		}
		m_uiVersion = value;
	}

	internal void SwitchMasterPages(string strOldMaster, string strOldCustom, string strNewMaster, string strNewCustom, string strDefault)
	{
		InitWeb();
		string value;
		if (Microsoft.SharePoint.Utilities.SPUtility.StsStartsWith(MasterUrl, ServerRelativeUrl))
		{
			try
			{
				value = GetWebRelativeUrlFromUrl(MasterUrl);
			}
			catch (ArgumentException)
			{
				value = MasterUrl;
			}
		}
		else
		{
			value = MasterUrl;
		}
		string value2;
		if (Microsoft.SharePoint.Utilities.SPUtility.StsStartsWith(CustomMasterUrl, ServerRelativeUrl))
		{
			try
			{
				value2 = GetWebRelativeUrlFromUrl(CustomMasterUrl);
			}
			catch (ArgumentException)
			{
				value2 = CustomMasterUrl;
			}
		}
		else
		{
			value2 = CustomMasterUrl;
		}
		AllProperties[strOldMaster] = value;
		AllProperties[strOldCustom] = value2;
		if (string.IsNullOrEmpty(Properties[strNewMaster]))
		{
			SPList sPList = null;
			sPList = GetCatalog(SPListTemplateType.MasterPageCatalog);
			if (sPList == null)
			{
				StringBuilder stringBuilder = new StringBuilder();
				string serverRelativeUrl = ServerRelativeUrl;
				stringBuilder.Append(serverRelativeUrl);
				if (!serverRelativeUrl.EndsWith("/", StringComparison.Ordinal))
				{
					stringBuilder.Append("/");
				}
				stringBuilder.Append("_catalogs/masterpage");
				throw new SPException(SPResource.GetString("MasterPageGalleryNotFoundError", stringBuilder.ToString()));
			}
			string text = sPList.RootFolder.ServerRelativeUrl + "/" + strDefault;
			SPFile file = GetFile(text);
			if (file == null || !file.Exists)
			{
				throw new SPException(SPResource.GetString("DefaultMasterPageNotFoundError", text));
			}
			MasterUrl = text;
		}
		else
		{
			MasterUrl = GetServerRelativeUrlFromUrl(AllProperties[strNewMaster] as string);
		}
		if (!string.IsNullOrEmpty(AllProperties[strNewCustom] as string))
		{
			CustomMasterUrl = GetServerRelativeUrlFromUrl(AllProperties[strNewCustom] as string);
		}
		else
		{
			CustomMasterUrl = MasterUrl;
		}
	}

	internal void ClearMasterCssCaches()
	{
		Microsoft.SharePoint.Utilities.SPUtility.ValidateFormDigest();
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(Site.ID);
			SPWeb sPWeb = sPSite.OpenWeb(ID);
			SPWebCollection subwebsForCurrentUser = sPWeb.GetSubwebsForCurrentUser();
			foreach (SPWeb item in subwebsForCurrentUser)
			{
				if (!item.IsAppWeb)
				{
					item.Close();
				}
				else
				{
					item.ClientTag++;
					item.Update();
					item.Close();
				}
			}
			sPWeb.Close();
		});
	}

	[ClientCallable(IsBeta = true)]
	internal static SharingResult ShareObject(string url, string peoplePickerInput, string roleValue, int groupId, bool propagateAcl, bool sendEmail, bool includeAnonymousLinkInEmail, string emailSubject, string emailBody)
	{
		if (!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CSRSharingDialogAPI))
		{
			throw new NotImplementedException();
		}
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("Role", roleValue);
		dictionary.Add("propagateAcl", propagateAcl);
		dictionary.Add("sendEmail", sendEmail);
		dictionary.Add("includeAnonymousLinkInEmail", includeAnonymousLinkInEmail);
		Dictionary<string, object> properties = dictionary;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPWeb.ShareObject", TaggingUtilities.ReserveTag(6907906u), TaggingUtilities.ReserveTag(6907907u), TaggingUtilities.ReserveTag(6907908u), SPLogType.Engagement, properties);
		SharingResult sharingResult = null;
		try
		{
			ObjectSharingContext objectSharingContext = GetObjectSharingContext(url, groupId, useSimplifiedRoles: false);
			sharingResult = ShareObjectInternal(objectSharingContext, peoplePickerInput, roleValue, groupId, propagateAcl, sendEmail, includeAnonymousLinkInEmail, emailSubject, emailBody);
			sPReliabilityMonitor.Success();
		}
		catch (SPException ex)
		{
			if (sharingResult == null)
			{
				sharingResult = new SharingResult();
			}
			sharingResult.ErrorMessage = ex.Message;
			switch (ex.ErrorCode)
			{
			case -2130575136:
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6940750u), "SPWeb.ShareObject: No resolved users");
				sharingResult.StatusCode = SharingOperationStatusCode.NoResolvedUsers;
				break;
			case -2130575139:
			case -2130575138:
				sharingResult.StatusCode = SharingOperationStatusCode.CrossSiteRequestNotSupported;
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6940751u), "SPWeb.ShareObject: Unable to use SPRemoteWeb.");
				break;
			case -2130575137:
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6940752u), "SPWeb.ShareObject: Insufficient permissions.");
				sharingResult.StatusCode = SharingOperationStatusCode.AccessDenied;
				break;
			default:
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6940753u), ex);
				sharingResult.StatusCode = SharingOperationStatusCode.UnknowError;
				break;
			}
		}
		catch (Exception ex2)
		{
			if (sharingResult == null)
			{
				sharingResult = new SharingResult();
			}
			sharingResult.StatusCode = SharingOperationStatusCode.UnknowError;
			sharingResult.ErrorMessage = ex2.Message;
			sPReliabilityMonitor.UnexpectedFailure(ex2);
		}
		return sharingResult;
	}

	[ClientCallable(IsBeta = true)]
	internal static SharingResult ForwardObjectLink(string url, string peoplePickerInput, string emailSubject, string emailBody)
	{
		if (!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CSRSharingDialogAPI) || !VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.NoAclsEmailOnlyShareDialog))
		{
			throw new NotImplementedException();
		}
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPWeb.ForwardObjectLink", TaggingUtilities.ReserveTag(7639577u), TaggingUtilities.ReserveTag(7639578u), TaggingUtilities.ReserveTag(7639579u));
		SharingResult sharingResult = null;
		try
		{
			ObjectSharingContext objectSharingContext = GetObjectSharingContext(url, 0, useSimplifiedRoles: false);
			sharingResult = ForwardObjectLinkInternal(objectSharingContext, peoplePickerInput, emailSubject, emailBody);
			sPReliabilityMonitor.Success();
		}
		catch (SPException ex)
		{
			if (sharingResult == null)
			{
				sharingResult = new SharingResult();
			}
			sharingResult.ErrorMessage = ex.Message;
			switch (ex.ErrorCode)
			{
			case -2130575136:
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7639580u), "SPWeb.ForwardObjectLink: No resolved users");
				sharingResult.StatusCode = SharingOperationStatusCode.NoResolvedUsers;
				break;
			case -2130575139:
			case -2130575138:
				sharingResult.StatusCode = SharingOperationStatusCode.CrossSiteRequestNotSupported;
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7639581u), "SPWeb.ForwardObjectLink: Unable to use SPRemoteWeb.");
				break;
			case -2130575137:
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7639582u), "SPWeb.ForwardObjectLink: Insufficient permissions.");
				sharingResult.StatusCode = SharingOperationStatusCode.AccessDenied;
				break;
			default:
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7639583u), ex);
				sharingResult.StatusCode = SharingOperationStatusCode.UnknowError;
				break;
			}
		}
		catch (Exception ex2)
		{
			if (sharingResult == null)
			{
				sharingResult = new SharingResult();
			}
			sharingResult.StatusCode = SharingOperationStatusCode.UnknowError;
			sharingResult.ErrorMessage = ex2.Message;
			sPReliabilityMonitor.UnexpectedFailure(ex2);
		}
		return sharingResult;
	}

	internal static SharingResult ShareObjectInternal(ObjectSharingContext context, string peoplePickerInput, string roleValue, int groupId, bool propagateAcl, bool sendEmail, bool includeAnonymousLinkInEmail, string emailSubject, string emailBody)
	{
		if (!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CSRSharingDialogAPI))
		{
			throw new NotImplementedException();
		}
		ArrayList pickerEntities = SPSharingUtility.GetPickerEntities(context.PickerSettings, peoplePickerInput);
		if (pickerEntities.Count == 0)
		{
			string text = string.Format(CultureInfo.InvariantCulture, "SPWeb.ShareObjectInternal: no resolved users. ShareByEmailEnabled: {0}, CanPickerAcceptAnyEmail: {1} PickerInput: {2}", new object[3]
			{
				context.Settings.ShareByEmailEnabled,
				context.PickerSettings.AcceptAnyEmailAddresses,
				peoplePickerInput
			});
			ULS.SendTraceTag(6890643u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, text);
			SPReliabilityMonitorBase.WriteFailureTag(6890644u, text);
			throw new SPException(text, -2130575136);
		}
		return context.Share(pickerEntities, sendEmail, includeAnonymousLinkInEmail, emailSubject, emailBody, roleValue, propagateAcl);
	}

	[ClientCallable(IsBeta = true)]
	internal static SharingResult UnshareObject(string url)
	{
		if (!SPSharingUtility.IsStopSharingFlightEnabled())
		{
			throw new NotImplementedException();
		}
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPWeb.UnshareObject", TaggingUtilities.ReserveTag(7443343u), TaggingUtilities.ReserveTag(7443344u), TaggingUtilities.ReserveTag(7443345u));
		SharingResult sharingResult = null;
		Exception ex = null;
		try
		{
			ObjectSharingContext objectSharingContext = GetObjectSharingContext(url, 0, useSimplifiedRoles: false);
			sharingResult = objectSharingContext.Unshare();
		}
		catch (Exception ex2)
		{
			if (sharingResult == null)
			{
				sharingResult = new SharingResult();
			}
			sharingResult.StatusCode = SharingOperationStatusCode.UnknowError;
			sharingResult.ErrorMessage = ex2.Message;
			ex = ex2;
		}
		switch (sharingResult.StatusCode)
		{
		case SharingOperationStatusCode.CompletedSuccessfully:
			sPReliabilityMonitor.Success();
			break;
		case SharingOperationStatusCode.AccessDenied:
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7443346u), "SPWeb.UnshareObject: Insufficient permissions.");
			break;
		default:
			sPReliabilityMonitor.UnexpectedFailure(ex);
			break;
		}
		return sharingResult;
	}

	internal static SharingResult ForwardObjectLinkInternal(ObjectSharingContext context, string peoplePickerInput, string emailSubject, string emailBody)
	{
		if (!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CSRSharingDialogAPI) || !VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.NoAclsEmailOnlyShareDialog))
		{
			throw new NotImplementedException();
		}
		ArrayList pickerEntities = SPSharingUtility.GetPickerEntities(context.PickerSettings, peoplePickerInput);
		if (pickerEntities.Count == 0)
		{
			string text = string.Format(CultureInfo.InvariantCulture, "SPWeb.ForwardObjectLinkInternal: no resolved users. ShareByEmailEnabled: {0}, CanPickerAcceptAnyEmail: {1} PickerInput: {2}", new object[3]
			{
				context.Settings.ShareByEmailEnabled,
				context.PickerSettings.AcceptAnyEmailAddresses,
				peoplePickerInput
			});
			ULS.SendTraceTag(7639584u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, text);
			SPReliabilityMonitorBase.WriteFailureTag(7639585u, text);
			throw new SPException(text, -2130575136);
		}
		return context.ShareNoAcl(pickerEntities, emailSubject, emailBody);
	}

	internal static ObjectSharingContext GetObjectSharingContext(string objectUrl, int groupId, bool useSimplifiedRoles)
	{
		if (!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CSRSharingDialogAPI))
		{
			throw new NotImplementedException();
		}
		objectUrl = SPHttpUtility.UrlPathDecode(objectUrl, allowHashParameter: true);
		SharingInput sharingInput = SharingInput.CreateSharingInputFromPath(SPContext.Current.HttpRequestContext, objectUrl, groupId, useSimplifiedRoles);
		if (SPSharingUtility.IsCrossSiteRequest(sharingInput.Web, SPContext.Current.Web))
		{
			SPReliabilityMonitorBase.WriteUsageTag(6890645u, string.Format(CultureInfo.InvariantCulture, "SPWeb.GetObjectSharingContext: Attempting to retrieve contex cross-site for url: {0}", new object[1] { objectUrl }));
			string key = SPRemoteWeb.GenerateCacheKey(objectUrl);
			SPContext.Current.CacheWeb(key, sharingInput.Web);
			try
			{
				SPRemoteWeb sPRemoteWeb = new SPRemoteWeb(objectUrl);
				return sPRemoteWeb.GetObjectSharingContext(sharingInput);
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(6670481u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPWeb.GetObjectSharingContext: Failed to create SPRemoteWeb at {0} Exception: {1}", objectUrl, ex);
				SPReliabilityMonitorBase.WriteFailureTag(6670482u, string.Format(CultureInfo.InvariantCulture, "SPWeb.GetObjectSharingContext: Failed to create SPRemoteWeb at {0} Exception: {1}", new object[2] { objectUrl, ex }));
				throw;
			}
		}
		SPReliabilityMonitorBase.WriteUsageTag(6890646u, string.Format(CultureInfo.InvariantCulture, "SPWeb.GetObjectSharingContext: Fetching site contex for url: {0}", new object[1] { objectUrl }));
		return GetObjectSharingContextInternal(sharingInput);
	}

	internal static ObjectSharingContext GetObjectSharingContextInternal(SharingInput input)
	{
		ObjectSharingContext objectSharingContext = new ObjectSharingContext(input);
		objectSharingContext.ProcessOnLoad();
		objectSharingContext.Initialize();
		return objectSharingContext;
	}

	[ClientCallable(IsBeta = true)]
	internal static ObjectSharingSettings GetObjectSharingSettings(string objectUrl, int groupId, bool useSimplifiedRoles)
	{
		if (!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CSRSharingDialogAPI))
		{
			throw new NotImplementedException();
		}
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("objectUrl", objectUrl);
		dictionary.Add("groupId", groupId);
		dictionary.Add("useSimplifiedRoles", useSimplifiedRoles);
		Dictionary<string, object> properties = dictionary;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPWeb.GetObjectSharingSettings", TaggingUtilities.ReserveTag(7133184u), TaggingUtilities.ReserveTag(7133185u), TaggingUtilities.ReserveTag(7133186u), SPLogType.Engagement, properties);
		ObjectSharingContext objectSharingContext = GetObjectSharingContext(objectUrl, groupId, useSimplifiedRoles);
		sPReliabilityMonitor.Success();
		return objectSharingContext.Settings;
	}

	[ClientCallable(IsBeta = true)]
	internal static string CreateAnonymousLink(string url, bool isEditLink)
	{
		return CreateAnonymousLink(url, isEditLink, null);
	}

	[ClientCallable(IsBeta = true, Name = "CreateAnonymousLinkWithExpiration")]
	internal static string CreateAnonymousLink(string url, bool isEditLink, string expirationString)
	{
		if (!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CSRSharingDialogAPI))
		{
			throw new NotImplementedException();
		}
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("Creating anonymous link", TaggingUtilities.ReserveTag(6907909u), TaggingUtilities.ReserveTag(6907910u), TaggingUtilities.ReserveTag(6907911u), SPLogType.Engagement, new Dictionary<string, object> { { "isEditLink", isEditLink } });
		DateTime? expiration = null;
		if (expirationString != null)
		{
			string[] formats = new string[2] { "yyyy-MM-ddTHH:mm:ssK", "yyyyMMddTHHmmssK" };
			try
			{
				expiration = DateTime.ParseExact(expirationString, formats, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind).ToUniversalTime();
			}
			catch (FormatException ex)
			{
				ULS.SendTraceTag(7451851u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Exception while parsing date/time string for link expiration. An incorrect format was provided in the string: {0} Exception: {1}", expirationString, ex.Message);
				throw new FormatException(ex.Message);
			}
		}
		ObjectSharingContext objectSharingContext = GetObjectSharingContext(url, 0, useSimplifiedRoles: true);
		SPWeb web = objectSharingContext.Web;
		if (web.Site.CompatibilityLevel >= 15)
		{
			string result = objectSharingContext.CreateOrDestroyLink(bCreate: true, isEditLink, expiration);
			sPReliabilityMonitor.Success();
			return result;
		}
		sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7616155u), "Create link called in 14 mode");
		throw new NotImplementedException();
	}

	[ClientCallable(IsBeta = true)]
	internal static void DeleteAllAnonymousLinksForObject(string url)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("Deleting anonymous links", TaggingUtilities.ReserveTag(7616156u), TaggingUtilities.ReserveTag(7616157u), TaggingUtilities.ReserveTag(7616158u));
		ObjectSharingContext objectSharingContext = GetObjectSharingContext(url, 0, useSimplifiedRoles: true);
		SPWeb web = objectSharingContext.Web;
		if (web.Site.CompatibilityLevel >= 15)
		{
			objectSharingContext.RemoveAllGuestLinksIfExists();
			sPReliabilityMonitor.Success();
			return;
		}
		sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7616159u), "Delete all links called in 14 mode");
		throw new NotImplementedException();
	}

	[ClientCallable(IsBeta = true)]
	internal static void DeleteAnonymousLinkForObject(string url, bool isEditLink)
	{
		if (!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CSRSharingDialogAPI))
		{
			throw new NotImplementedException();
		}
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("Deleting anonymous link", TaggingUtilities.ReserveTag(6907912u), TaggingUtilities.ReserveTag(6907913u), TaggingUtilities.ReserveTag(6907914u), SPLogType.Engagement, new Dictionary<string, object> { { "isEditLink", isEditLink } });
		ObjectSharingContext objectSharingContext = GetObjectSharingContext(url, 0, useSimplifiedRoles: true);
		SPWeb web = objectSharingContext.Web;
		if (web.Site.CompatibilityLevel >= 15)
		{
			objectSharingContext.CreateOrDestroyLink(bCreate: false, isEditLink);
			sPReliabilityMonitor.Success();
			return;
		}
		sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7616160u), "Destroy link called in 14 mode");
		throw new NotImplementedException();
	}

	[ClientCallable(IsBeta = true)]
	internal static string CreateOrganizationSharingLink(string url, bool isEditLink)
	{
		if (!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CSRSharingDialogAPI) || !VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CompanyWideSharingLinks))
		{
			throw new NotImplementedException();
		}
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("Creating organization sharing link", TaggingUtilities.ReserveTag(8201733u), TaggingUtilities.ReserveTag(8201734u), TaggingUtilities.ReserveTag(8201735u), SPLogType.Engagement, new Dictionary<string, object> { { "isEditLink", isEditLink } });
		ObjectSharingContext objectSharingContext = GetObjectSharingContext(url, 0, useSimplifiedRoles: true);
		SPWeb web = objectSharingContext.Web;
		if (web.Site.CompatibilityLevel >= 15)
		{
			string result = objectSharingContext.CreateOrDestroyLink(bCreate: true, isEditLink, SPShareByLinkHelper.SharingType.Organization);
			sPReliabilityMonitor.Success();
			return result;
		}
		sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(8201736u), "CreateOrganizationSharingLink called in 14 mode");
		throw new NotImplementedException();
	}

	[ClientCallable(IsBeta = true)]
	internal static void DestroyOrganizationSharingLink(string url, bool isEditLink)
	{
		if (!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CSRSharingDialogAPI) || !VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CompanyWideSharingLinks))
		{
			throw new NotImplementedException();
		}
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("Destroying organization sharing link", TaggingUtilities.ReserveTag(8201737u), TaggingUtilities.ReserveTag(8201738u), TaggingUtilities.ReserveTag(8201739u), SPLogType.Engagement, new Dictionary<string, object> { { "isEditLink", isEditLink } });
		ObjectSharingContext objectSharingContext = GetObjectSharingContext(url, 0, useSimplifiedRoles: true);
		SPWeb web = objectSharingContext.Web;
		if (web.Site.CompatibilityLevel >= 15)
		{
			objectSharingContext.CreateOrDestroyLink(bCreate: false, isEditLink, SPShareByLinkHelper.SharingType.Organization);
			sPReliabilityMonitor.Success();
			return;
		}
		sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(8201740u), "DestroyOrganizationSharingLink called in 14 mode");
		throw new NotImplementedException();
	}

	[ClientCallableMethod(Name = "MapToIcon", OperationType = OperationType.Read)]
	internal string MapToIcon(string fileName, string progId, IconSize size)
	{
		return Microsoft.SharePoint.Utilities.SPUtility.MapToIcon(this, fileName, progId, size);
	}

	[ClientCallableMethod(Name = "GetCustomListTemplates", OperationType = OperationType.Read, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	internal SPListTemplateCollection GetCustomListTemplates()
	{
		return Site.GetCustomListTemplates(this);
	}

	[ClientCallableExceptionConstraint(FixedId = "a", ErrorType = typeof(FileNotFoundException), Condition = "Web cannot be found in the given URL", ErrorCode = 0)]
	[ClientCallableMethod(ClientLibraryTargets = (ClientLibraryTargets.DotNetFramework | ClientLibraryTargets.RESTful), OperationType = OperationType.Read)]
	internal static string GetWebUrlFromPageUrl([ClientCallableConstraint(FixedId = "protocoltype", Type = ClientCallableConstraintType.Custom, Value = "It MUST start with \"http://\" or \"https://\"")][ClientCallableConstraint(Type = ClientCallableConstraintType.AbsoluteUrl)] string pageFullUrl)
	{
		string text = null;
		using SPSite sPSite = new SPSite(new Uri(pageFullUrl).ToString());
		using SPWeb sPWeb = sPSite.OpenWeb();
		return Microsoft.SharePoint.Utilities.SPUtility.GetFullUrl(sPSite, sPWeb.ServerRelativeUrl);
	}

	[ClientCallableMethod(ClientLibraryTargets = ClientLibraryTargets.RESTful, RequiredRight = ResourceRight.None)]
	internal static SPContextWebInformation GetContextWebInformation()
	{
		if (HttpContext.Current == null)
		{
			throw new InvalidOperationException();
		}
		if (SPContext.Current == null || SPContext.Current.Web == null)
		{
			return null;
		}
		SPStringCallback sPStringCallback = new SPStringCallback();
		SPContext.Current.Web.Request.RenderFormDigest(SPContext.Current.Web.Url, sPStringCallback);
		string stringResult = sPStringCallback.StringResult;
		int formDigestTimeoutSeconds = (int)SPContext.Current.Site.WebApplication.FormDigestSettings.Timeout.TotalSeconds;
		SPContextWebInformation sPContextWebInformation = new SPContextWebInformation();
		sPContextWebInformation.WebFullUrl = SPContext.Current.Web.Url;
		sPContextWebInformation.SiteFullUrl = SPContext.Current.Site.Url;
		sPContextWebInformation.FormDigestValue = stringResult;
		sPContextWebInformation.FormDigestTimeoutSeconds = formDigestTimeoutSeconds;
		sPContextWebInformation.LibraryVersion = SPVersion.FullBuildVersion;
		sPContextWebInformation.SupportedSchemaVersions = new string[SchemaVersions.SupportedRequestSchemaVersions.Count];
		for (int i = 0; i < SchemaVersions.SupportedRequestSchemaVersions.Count; i++)
		{
			sPContextWebInformation.SupportedSchemaVersions[i] = SchemaVersions.SupportedRequestSchemaVersions[i].ToString();
		}
		return sPContextWebInformation;
	}

	private bool ParsePageContentForFieldValues(string pageContent)
	{
		string text = null;
		string text2 = null;
		if (HttpContext.Current != null)
		{
			text2 = HttpContext.Current.Request.HttpMethod;
			if (string.Compare(text2, "GET", StringComparison.Ordinal) != 0)
			{
				return false;
			}
		}
		SPContext current = SPContext.Current;
		if (current == null)
		{
			return false;
		}
		try
		{
			int num = pageContent.IndexOf("<SharePoint:CTFieldRefs", StringComparison.Ordinal);
			if (num < 0)
			{
				return false;
			}
			int num2 = pageContent.IndexOf("</SharePoint:CTFieldRefs>", StringComparison.Ordinal) + 25;
			int num3 = pageContent.IndexOf("FieldList=\"", num, StringComparison.Ordinal) + 11;
			if (num3 <= 0 || num3 >= num2)
			{
				return false;
			}
			int num4 = pageContent.IndexOf('"', num3 + 1);
			string text3 = pageContent.Substring(num3, num4 - num3);
			string[] array = text3.Split(',');
			foreach (string key in array)
			{
				current.CTFieldRefs.Add(new SPDemotedFieldKey(key));
			}
			int num5 = pageContent.IndexOf("Prefix=\"", num, StringComparison.Ordinal) + 8;
			if (num5 <= 0 || num5 >= num2)
			{
				return false;
			}
			int num6 = pageContent.IndexOf('"', num5 + 1);
			text = pageContent.Substring(num5, num6 - num5).TrimEnd(':');
			num = pageContent.IndexOf("<title>", StringComparison.Ordinal);
			if (num >= 0)
			{
				num2 = pageContent.IndexOf("</title>", num, StringComparison.Ordinal);
				if (num2 >= 0)
				{
					string valueToDecode = pageContent.Substring(num + 7, num2 - num - 7);
					AddAdditionalPageItem("Title", SPHttpUtility.HtmlDecode(valueToDecode));
				}
			}
			num = pageContent.IndexOf("<html", StringComparison.Ordinal);
			if (num < 0)
			{
				return false;
			}
			num2 = pageContent.IndexOf(">", num, StringComparison.Ordinal);
			if (num2 < 0)
			{
				return false;
			}
			string text4 = "<xml" + pageContent.Substring(num + 5, num2 - num - 4);
			num = pageContent.IndexOf("<xml>", StringComparison.Ordinal);
			num2 = pageContent.IndexOf("</xml>", StringComparison.Ordinal);
			if (num < 0)
			{
				return false;
			}
			string xmlBlob = text4 + pageContent.Substring(num + 5, num2 - num + 1);
			ProcessPageContentXml(pageContent, current, xmlBlob, text);
			SPContext.RenderingFromCurrentMetainfo = true;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1651799856u, ULSCat.msoulscat_WSS_Performance, ULSTraceLevel.Medium, "Unable to parse page for field values: {0}, pageContent = \"{1}\"", ex.Message, pageContent);
			current.ItemFromPage.Clear();
			current.CTFieldRefs = null;
		}
		return SPContext.RenderingFromCurrentMetainfo;
	}

	private static void ProcessPageContentXml(string pageContent, SPContext spctx, string xmlBlob, string prefix)
	{
		using StringReader input = new StringReader(xmlBlob);
		using XmlTextReader xmlTextReader = new XmlTextReader(input);
		xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
		StringBuilder stringBuilder = new StringBuilder(1024);
		StringBuilder stringBuilder2 = new StringBuilder(128);
		while (xmlTextReader.Read())
		{
			if (!xmlTextReader.IsStartElement())
			{
				continue;
			}
			string text = xmlTextReader.Name.Substring(xmlTextReader.Name.StartsWith(prefix, StringComparison.Ordinal) ? (prefix.Length + 1) : 0);
			if (text.Length == 0)
			{
				continue;
			}
			SPDemotedFieldKey sPDemotedFieldKey = new SPDemotedFieldKey(text);
			if (!spctx.CTFieldRefs.Contains(sPDemotedFieldKey))
			{
				continue;
			}
			stringBuilder.Length = 0;
			xmlTextReader.Read();
			while (xmlTextReader.NodeType == XmlNodeType.Text || xmlTextReader.NodeType == XmlNodeType.EntityReference || xmlTextReader.NodeType == XmlNodeType.Whitespace)
			{
				switch (xmlTextReader.NodeType)
				{
				case XmlNodeType.Text:
				case XmlNodeType.Whitespace:
					stringBuilder.Append(xmlTextReader.Value);
					break;
				case XmlNodeType.EntityReference:
					stringBuilder2.Length = 0;
					stringBuilder2.AppendFormat("&{0};", xmlTextReader.Name);
					stringBuilder.Append(SPHttpUtility.HtmlDecode(stringBuilder2.ToString()));
					break;
				}
				xmlTextReader.Read();
			}
			string text2 = stringBuilder.ToString();
			if (text == "PublishingPageLayout" && !Microsoft.SharePoint.Utilities.SPUtility.IsAbsoluteUrl(text2))
			{
				Uri baseUri = new Uri(spctx.Site.Url);
				Uri uri = new Uri(baseUri, text2);
				text2 = uri.ToString();
			}
			string text3;
			if ((text3 = text) != null && text3 == "ContentTypeId")
			{
				AddToItemFromPage(pageContent, sPDemotedFieldKey, new SPContentTypeId(text2));
			}
			else
			{
				AddToItemFromPage(pageContent, sPDemotedFieldKey, text2);
			}
		}
	}

	private void PushDownThemedCSSFolderUrlToAppWebs()
	{
		SPWebCollection webs = Webs;
		for (int i = 0; i < webs.Count; i++)
		{
			using SPWeb sPWeb = webs[i];
			if (sPWeb.IsAppWeb)
			{
				sPWeb.ThemedCssFolderUrl = m_strThemedCssFolderUrl;
				sPWeb.Update();
			}
		}
	}

	private bool CheckDesignerSettingFromSite(Func<SPSite, bool> sink)
	{
		bool enabled = true;
		using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
		{
			try
			{
				enabled = sink(Site);
			}
			catch (UnauthorizedAccessException)
			{
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					enabled = sink(new SPSite(Site.ID));
				});
			}
		}
		return enabled;
	}

	[ClientCallableExceptionConstraint(FixedId = "1", ErrorType = typeof(ArgumentNullException), Condition = "Null value passed for any of the required arguments.")]
	[ClientCallableExceptionConstraint(FixedId = "2", ErrorType = typeof(UnauthorizedAccessException), Condition = "Caller does not have permissions over the site.")]
	[ClientCallableMethod]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPPushNotificationSubscriber RegisterPushNotificationSubscriber(Guid deviceAppInstanceId, [ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)][ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] string serviceToken)
	{
		if (deviceAppInstanceId == Guid.Empty)
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(800419u, ULSCat.msoulscat_WSS_General, "deviceAppInstanceId", typeof(ArgumentNullException));
		}
		if (string.IsNullOrEmpty(serviceToken))
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(800448u, ULSCat.msoulscat_WSS_General, "serviceToken", typeof(ArgumentNullException));
		}
		SPPushNotificationSubscriberProvider sPPushNotificationSubscriberProvider = new SPPushNotificationSubscriberProvider(this);
		sPPushNotificationSubscriberProvider.CreateSubscriber(deviceAppInstanceId, serviceToken, CurrentUser);
		SQM.DpIncrementOne(SQMDP.DATAID_NOTIFICATIONREGISTERCOUNT);
		return sPPushNotificationSubscriberProvider.ReadSubscriber(deviceAppInstanceId, CurrentUser);
	}

	[ClientCallableExceptionConstraint(FixedId = "1", ErrorType = typeof(ArgumentNullException), Condition = "Null value passed for any of the required arguments.")]
	[ClientCallableExceptionConstraint(FixedId = "2", ErrorType = typeof(UnauthorizedAccessException), Condition = "Caller does not have permissions over the site.")]
	[ClientCallableMethod]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void UnregisterPushNotificationSubscriber(Guid deviceAppInstanceId)
	{
		if (deviceAppInstanceId == Guid.Empty)
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(800450u, ULSCat.msoulscat_WSS_General, "deviceAppInstanceId", typeof(ArgumentNullException));
		}
		SPPushNotificationSubscriberProvider sPPushNotificationSubscriberProvider = new SPPushNotificationSubscriberProvider(this);
		sPPushNotificationSubscriberProvider.DeleteSubscriber(deviceAppInstanceId, CurrentUser);
	}

	[ClientCallableExceptionConstraint(FixedId = "1", ErrorType = typeof(UnauthorizedAccessException), Condition = "Caller does not have permissions over the web.")]
	[ClientCallableMethod(OperationType = OperationType.Read)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPPushNotificationSubscriberCollection GetPushNotificationSubscribersByArgs(string customArgs)
	{
		SPPushNotificationSubscriberProvider sPPushNotificationSubscriberProvider = new SPPushNotificationSubscriberProvider(this);
		return sPPushNotificationSubscriberProvider.QuerySubscribers(null, skipCustomArgsFilter: false, customArgs);
	}

	[ClientCallableExceptionConstraint(FixedId = "1", ErrorType = typeof(ArgumentNullException), Condition = "Null value passed for any of the required arguments.")]
	[ClientCallableExceptionConstraint(FixedId = "2", ErrorType = typeof(UnauthorizedAccessException), Condition = "Caller does not have permissions over the web.")]
	[ClientCallableMethod(OperationType = OperationType.Read)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPPushNotificationSubscriberCollection GetPushNotificationSubscribersByUser([ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)][ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] string userName)
	{
		if (string.IsNullOrEmpty(userName))
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(1345302u, ULSCat.msoulscat_WSS_General, "userName", typeof(ArgumentNullException));
		}
		SPPushNotificationSubscriberProvider sPPushNotificationSubscriberProvider = new SPPushNotificationSubscriberProvider(this);
		return sPPushNotificationSubscriberProvider.QuerySubscribers(userName);
	}

	[ClientCallableExceptionConstraint(FixedId = "1", ErrorType = typeof(ArgumentNullException), Condition = "Null value passed for any of the required arguments.")]
	[ClientCallableExceptionConstraint(FixedId = "2", ErrorType = typeof(UnauthorizedAccessException), Condition = "Caller does not have permissions over the web.")]
	[ClientCallableMethod(OperationType = OperationType.Read)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool DoesPushNotificationSubscriberExist(Guid deviceAppInstanceId)
	{
		if (deviceAppInstanceId == Guid.Empty)
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(800455u, ULSCat.msoulscat_WSS_General, "deviceAppInstanceId", typeof(ArgumentNullException));
		}
		SPPushNotificationSubscriberProvider sPPushNotificationSubscriberProvider = new SPPushNotificationSubscriberProvider(this);
		SPPushNotificationSubscriber sPPushNotificationSubscriber = sPPushNotificationSubscriberProvider.ReadSubscriber(deviceAppInstanceId, CurrentUser, throwIfNotExists: false);
		if (sPPushNotificationSubscriber != null)
		{
			return true;
		}
		return false;
	}

	[ClientCallableExceptionConstraint(FixedId = "1", ErrorType = typeof(ArgumentNullException), Condition = "Null value passed for any of the required arguments.")]
	[ClientCallableExceptionConstraint(FixedId = "2", ErrorType = typeof(UnauthorizedAccessException), Condition = "Caller does not have permissions over the web.")]
	[ClientCallableMethod(OperationType = OperationType.Read)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPPushNotificationSubscriber GetPushNotificationSubscriber(Guid deviceAppInstanceId)
	{
		if (deviceAppInstanceId == Guid.Empty)
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(800457u, ULSCat.msoulscat_WSS_General, "deviceAppInstanceId", typeof(ArgumentNullException));
		}
		SPPushNotificationSubscriberProvider sPPushNotificationSubscriberProvider = new SPPushNotificationSubscriberProvider(this);
		return sPPushNotificationSubscriberProvider.ReadSubscriber(deviceAppInstanceId, CurrentUser);
	}

	internal string GetMasterCssUrl(bool clientThemed)
	{
		return ConstructCorrectCssFileLink(MasterDefaultCss, clientThemed);
	}

	private string ConstructCorrectCssFileLink(string fileName, bool clientThemed = false)
	{
		string canonicalCssReference = CssLink.MakeCssUrl(this, fileName, bInDesign: false);
		bool value = !clientThemed || !ThemingUtils.UseClientSideTheming || ThemingUtils.UseClientSideThemingWithoutProcessingFiles;
		return ThmxTheme.GetThemedCssReference(canonicalCssReference, value);
	}

	internal void ClearMasterCssUrlCache()
	{
		Properties["vti_mastercssfilecache"] = null;
		Properties.Update();
	}

	internal bool NeedsFeatureUpgradeByType(SPSiteUpgradeType upgradeType)
	{
		return Features.NeedsFeatureUpgradeByType(upgradeType, Site.UpgradeManager, Site.CompatibilityLevel);
	}

	private void ReloadAppSiteDomainPrefixFromLookupSiteInfo()
	{
		if (!m_bInited && !m_bPublicPropertiesInited)
		{
			ULS.SendTraceTag(1713179u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "The SPWeb has not been initialized yet so cannot attempt to reload the web's SPSite app site domain prefix.");
			throw new InvalidOperationException();
		}
		if (!string.IsNullOrEmpty(m_appWebDomainId) && string.IsNullOrEmpty(Site.AppSiteDomainPrefix))
		{
			Site.ReloadAppSiteDomainPrefixFromLookupSiteInfo();
		}
	}

	internal SPSiteMapNode GetWebAncestorParent(SiteMapProvider provider, SiteMapNode node, ref bool bInContextWeb)
	{
		SPSiteMapNode result = null;
		bInContextWeb = false;
		EnsureWebAncestry();
		if (m_strWebId == null)
		{
			m_strWebId = ID.ToString();
		}
		string key = node.Key;
		bool flag = key == m_strWebId;
		int num = ((!flag) ? GetWebAncestorIndex(key, AncestorColumn.Id) : ((m_rgAncestors != null) ? m_rgAncestors.GetLength(1) : 0));
		SPSiteMapNodeType type = ((SPSiteMapNode)node).Type;
		bool flag2 = type != SPSiteMapNodeType.WebAncestor;
		if (num > 0)
		{
			if (!flag2 || (flag ? (NavParentWebId != Guid.Empty) : (!IsUniqueNavAncestor(num))))
			{
				result = CreateWebAncestorNode(provider, NextParent(num, !flag2), type);
			}
		}
		else if (!flag2 && num == 0)
		{
			result = CreatePortalNode(provider, node.Url);
		}
		if (num >= 0 || num == -2)
		{
			bInContextWeb = true;
		}
		return result;
	}

	internal SiteMapNode GetFirstUniqueNavWebNode(SPSiteMapProvider provider)
	{
		SiteMapNode siteMapNode = null;
		if (NavParentWebId != Guid.Empty)
		{
			EnsureWebAncestry();
			int ixAncestor = ((m_rgAncestors != null) ? m_rgAncestors.GetLength(1) : 0);
			ixAncestor = NextParent(ixAncestor, bUniqueNav: true);
			if (ixAncestor >= 0)
			{
				siteMapNode = CreateWebAncestorNode(provider, ixAncestor, SPSiteMapNodeType.WebAncestor);
			}
		}
		if (siteMapNode == null)
		{
			siteMapNode = SPContentMapProvider.CreateWebNode(provider, this, SPSiteMapNodeType.WebAncestor);
		}
		return siteMapNode;
	}

	internal SPSiteMapNode GetWebAncestorById(SiteMapProvider provider, string strId)
	{
		return GetWebAncestorCore(provider, strId, AncestorColumn.Id);
	}

	internal SPSiteMapNode GetWebAncestorByUrl(SiteMapProvider provider, string url)
	{
		return GetWebAncestorCore(provider, url, AncestorColumn.Url);
	}

	private SPSiteMapNode GetWebAncestorCore(SiteMapProvider provider, string strProp, AncestorColumn byColumn)
	{
		EnsureWebAncestry();
		if (m_rgAncestors == null)
		{
			return null;
		}
		SPSiteMapNode result = null;
		int webAncestorIndex = GetWebAncestorIndex(strProp, byColumn);
		if (webAncestorIndex >= 0)
		{
			result = CreateWebAncestorNode(provider, webAncestorIndex, SPSiteMapNodeType.WebAncestor);
		}
		return result;
	}

	private int GetWebAncestorIndex(string strProperty, AncestorColumn byColumn)
	{
		int num = -1;
		if (byColumn == AncestorColumn.Id && strProperty == m_strCachedAncestorId)
		{
			num = m_ixCachedAncestor;
		}
		else if (m_rgAncestors != null)
		{
			num = m_rgAncestors.GetLength(1);
			while (num-- > 0)
			{
				string text = Convert.ToString(m_rgAncestors[(int)byColumn, num], CultureInfo.InvariantCulture);
				if (strProperty == text)
				{
					break;
				}
			}
			if (num < 0)
			{
				ClearAncestorCache();
			}
		}
		return num;
	}

	private SPSiteMapNode CreateWebAncestorNode(SiteMapProvider provider, int ixAncestor, SPSiteMapNodeType type)
	{
		string strId = Convert.ToString(m_rgAncestors[0, ixAncestor], CultureInfo.InvariantCulture);
		string urlNode = Convert.ToString(m_rgAncestors[2, ixAncestor], CultureInfo.InvariantCulture);
		string strTitle = Convert.ToString(m_rgAncestors[3, ixAncestor], CultureInfo.InvariantCulture);
		CacheAncestor(ixAncestor, strId);
		return SPContentMapProvider.CreateSPNodeCore(provider, strId, urlNode, strTitle, type);
	}

	private SPSiteMapNode CreatePortalNode(SiteMapProvider provider, string urlNode)
	{
		SPSiteMapNode result = null;
		if (PortalMember && !string.IsNullOrEmpty(PortalName) && !string.IsNullOrEmpty(PortalUrl) && PortalUrl != urlNode && !PortalUrl.StartsWith(urlNode + "/"))
		{
			CacheAncestor(-2, "Portal");
			result = SPContentMapProvider.CreateSPNodeCore(provider, "Portal", PortalUrl, PortalName, SPSiteMapNodeType.WebAncestor);
		}
		return result;
	}

	private int NextParent(int ixAncestor, bool bUniqueNav)
	{
		if (!bUniqueNav)
		{
			return ixAncestor - 1;
		}
		int num = ixAncestor;
		while (--num > 0 && !IsUniqueNavAncestor(num))
		{
		}
		return num;
	}

	private bool IsUniqueNavAncestor(int ixAncestor)
	{
		return Convert.ToBoolean(m_rgAncestors[1, ixAncestor], CultureInfo.InvariantCulture);
	}

	private void CacheAncestor(int ix, string strId)
	{
		m_ixCachedAncestor = ix;
		m_strCachedAncestorId = strId;
	}

	private void ClearAncestorCache()
	{
		CacheAncestor(-1, null);
	}

	private void EnsureWebAncestry()
	{
		if (!m_bAncestorsInit)
		{
			m_rgAncestors = (object[,])Request.GetWebAncestry(Url);
			m_bAncestorsInit = true;
		}
	}

	internal void InvalidatePermsCollections()
	{
		m_SiteUsers = null;
		m_SiteGroups = null;
		m_SiteAdmins = null;
		m_RoleDefs = null;
	}

	internal void BreakRoleDefinitionsInheritance(bool CopyRoleDefinitions, bool KeepRoleAssignments)
	{
		SecurableObjectImpl.BreakRoleDefinitionsInheritance(CopyRoleDefinitions, KeepRoleAssignments);
		m_RoleDefs = null;
	}

	[ClientCallableExceptionConstraint(FixedId = "Microsoft.SharePoint.SPException$-2146232832", ErrorType = typeof(SPException), Condition = "User cannot be found.", ErrorCode = -2146232832)]
	[ClientCallableExceptionConstraint(FixedId = "System.UnauthorizedAccessException$-2147024891", ErrorType = typeof(UnauthorizedAccessException), Condition = "Access is denied.")]
	[ClientCallableMethod(CacheReturnValue = true, OperationType = OperationType.Read)]
	internal SPUser GetUserById(int userId)
	{
		return SiteUsers.GetByID(userId);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public IEnumerable<SPSiteAppPrincipalInfo> GetSiteAppPrincipals()
	{
		CheckPermissions(SPBasePermissions.BrowseUserInfo);
		List<SPSiteAppPrincipalInfo> list = new List<SPSiteAppPrincipalInfo>();
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_SecGetAppPrincipals(Site.ID);
		using SqlDataReader sqlDataReader = Site.SqlSession.ExecuteReader(sPSqlCommand);
		while (sqlDataReader.Read())
		{
			int num = 0;
			int @int = sqlDataReader.GetInt32(num++);
			string identityClaim = sqlDataReader.GetString(num++);
			string displayName = sqlDataReader.GetString(num++);
			list.Add(new SPSiteAppPrincipalInfo(@int, identityClaim, displayName));
		}
		return list;
	}

	internal string GetSiteUserAccountDirectoryPath()
	{
		string value = null;
		if (Site.SiteSubscription != null)
		{
			SPServiceContext context = SPServiceContext.GetContext(Site);
			SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(context);
			settings.TryGetAdminProperty("UserAccountDirectoryPath", out value);
		}
		if (string.IsNullOrEmpty(value))
		{
			value = SiteUserAccountDirectoryPath;
		}
		return value;
	}

	internal SPWeb GetFirstUniqueRoleDefinitionWeb(bool bFetchMetaInfo)
	{
		string webUrl = Request.GetWebUrl(Site.ID, RoleDefinitions.WebId, Site.DefaultPageUrl);
		if (webUrl == ServerRelativeUrl)
		{
			return this;
		}
		return Site.OpenWeb(webUrl, bFetchMetaInfo ? 256 : 0);
	}

	internal SPWeb GetFirstUniqueAncestorWeb(bool bFetchMetaInfo)
	{
		return (SPWeb)GetFirstUniqueAncestorWebSecurableObject(bFetchMetaInfo);
	}

	internal int[] GetAllGroupIdsForCurrentUser()
	{
		object pvarGroupData = null;
		uint pdwRowCount = 0u;
		int[] array = null;
		Request.GetAllGroupsForCurrentUser(Url, out pdwRowCount, out pvarGroupData);
		return (int[])pvarGroupData;
	}

	internal SPRoleDefinitionBindingCollection GetAllRolesForCurrentUserAtScope(Guid scopeId)
	{
		object pvarRoleData = null;
		uint pdwRowCount = 0u;
		object[,] array = null;
		Request.GetAllRolesForCurrentUser(Url, scopeId, out pdwRowCount, out pvarRoleData);
		array = (object[,])pvarRoleData;
		SPRoleDefinitionBindingCollection sPRoleDefinitionBindingCollection = new SPRoleDefinitionBindingCollection();
		SPRoleDefinitionCollection roleDefinitions = RoleDefinitions;
		for (int i = 0; i < pdwRowCount; i++)
		{
			sPRoleDefinitionBindingCollection.AddInternal(roleDefinitions.GetById((int)array[0, i]));
		}
		return sPRoleDefinitionBindingCollection;
	}

	internal SPSecurableObject GetFirstUniqueAncestorWebSecurableObject(bool bFetchMetaInfo)
	{
		InitWebPublic();
		if (!m_bFirstUniqueAncestorWebInited)
		{
			string firstUniqueAncestorWebUrl = Request.GetFirstUniqueAncestorWebUrl(Url);
			if (firstUniqueAncestorWebUrl == null)
			{
				m_FirstUniqueAncestorWeb = null;
			}
			else if (firstUniqueAncestorWebUrl == m_strServerRelativeUrl)
			{
				m_FirstUniqueAncestorWeb = this;
			}
			else
			{
				m_FirstUniqueAncestorWeb = Site.OpenWeb(firstUniqueAncestorWebUrl, bFetchMetaInfo ? 256 : 0);
			}
			m_bFirstUniqueAncestorWebInited = true;
		}
		return m_FirstUniqueAncestorWeb;
	}

	internal override SPReusableAcl GetReusableAcl(bool requirePermissionCheck, bool useCache)
	{
		if (useCache && !requirePermissionCheck)
		{
			if (m_acl == null)
			{
				m_acl = new SPReusableAcl(this, requirePermissionCheck);
			}
			return m_acl;
		}
		return new SPReusableAcl(this, requirePermissionCheck);
	}

	/// <summary>Recalculates whether the Web site contains a list or list item that has unique permissions, and updates the value of the <see cref="P:Microsoft.SharePoint.SPWeb.AllowAutomaticASPXPageIndexing" /> property.</summary>
	public void RecalculateWebFineGrainedPermissions()
	{
		Request.ReCalculateWebFGP(Url);
	}

	/// <summary>Accesses the Web site by bypassing the SOAP, WebDAV and Microsoft Office SharePoint Designer 2007 interfaces.</summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void BypassUseRemoteApis()
	{
		Request.BypassUseRemoteApis(bBypassUseRemoteApis: true);
	}

	/// <summary>Returns a Boolean value that specifies whether the current user is a member of the specified group. </summary>
	/// <returns>true if the user is a member of the group; otherwise, false. </returns>
	/// <param name="groupId">A 32-bit integer that specifies the group identifier (ID). </param>
	public bool IsCurrentUserMemberOfGroup(int groupId)
	{
		return Request.IsCurrentUserMemberOfGroup(groupId);
	}

	[ClientCallableMethod(Name = "DoesUserHavePermissions", OperationType = OperationType.Read)]
	internal bool DoesUserHavePermissions_Client([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPBasePermissions_Client permissionMask)
	{
		if (permissionMask == null)
		{
			throw new ArgumentNullException("permissionMask");
		}
		return DoesUserHavePermissions(permissionMask.BasePermissions);
	}

	internal void CheckAccessContentTypesPermission(bool update)
	{
		if (update)
		{
			CheckPermissions(SPBasePermissions.ManageLists);
		}
		else
		{
			CheckPermissions(SPBasePermissions.Open);
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPBasePermissions" />.</returns>
	/// <param name="userName"></param>
	public override SPBasePermissions GetUserEffectivePermissions(string userName)
	{
		return Microsoft.SharePoint.Utilities.SPUtility.GetPermissions(userName, this, this, useCache: false);
	}

	[ClientCallableMethod(Name = "GetUserEffectivePermissions", OperationType = OperationType.Read)]
	internal SPBasePermissions_Client GetUserEffectivePermissions_Client([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] string userName)
	{
		if (string.IsNullOrEmpty(userName))
		{
			throw new ArgumentNullException("userName");
		}
		return new SPBasePermissions_Client(GetUserEffectivePermissions(userName));
	}

	internal override SPBasePermissions GetUserEffectivePermissionsOptimized(SPUser user)
	{
		return Microsoft.SharePoint.Utilities.SPUtility.GetPermissionsOptimized(user, this, this);
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPPermissionInfo" />.</returns>
	/// <param name="userName"></param>
	public override SPPermissionInfo GetUserEffectivePermissionInfo(string userName)
	{
		return Microsoft.SharePoint.Utilities.SPUtility.GetPermissionInfo(userName, this, this);
	}

	/// <summary>Checks permissions of the specified user for a specified set of rights and returns a Boolean value.</summary>
	/// <returns>true if the user has the specified rights; otherwise, false. </returns>
	/// <param name="login">A string that contains the user name (DOMAIN\User_Alias) of a Web site user.</param>
	/// <param name="permissionMask">An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> value that specifies the rights.</param>
	public bool DoesUserHavePermissions(string login, SPBasePermissions permissionMask)
	{
		SPBasePermissions userEffectivePermissions = GetUserEffectivePermissions(login);
		return (userEffectivePermissions & permissionMask) == permissionMask;
	}

	/// <summary>Resets the role inheritance for the Web site. </summary>
	[ClientCallableExceptionConstraint(FixedId = "b", ErrorType = typeof(InvalidOperationException), Condition = "There are uncommitted changes on the site", ErrorCode = -1)]
	[ClientCallable]
	public override void ResetRoleInheritance()
	{
		if (IsRootWeb)
		{
			throw new SPException(SPResource.GetString("CannotChangeRootwebPerm", Url));
		}
		base.ResetRoleInheritance();
		m_RoleDefs = null;
	}

	/// <param name="CopyRoleAssignments"></param>
	/// <param name="ClearSubScopes"></param>
	[ClientCallableExceptionConstraint(FixedId = "b", ErrorType = typeof(InvalidOperationException), Condition = "There are uncommitted changes on the site", ErrorCode = -1)]
	[ClientCallable]
	public override void BreakRoleInheritance(bool copyRoleAssignments, bool clearSubscopes)
	{
		if (IsRootWeb)
		{
			throw new SPException(SPResource.GetString("CannotChangeRootwebPerm", Url));
		}
		base.BreakRoleInheritance(copyRoleAssignments, clearSubscopes);
	}

	internal void CheckCurrentUserIsSiteAdmin()
	{
		if (CurrentUser == null || !CurrentUser.IsSiteAdmin)
		{
			SPGlobal.HandleUnauthorizedAccessException(new UnauthorizedAccessException());
		}
	}

	/// <returns>Returns <see cref="T:System.Collections.ObjectModel.Collection`1" />.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.CollectionOfSPTypesReturnType)]
	public Collection<SPWebListInfo> GetWebsAndListsWithUniquePermissions()
	{
		CheckCurrentUserIsSiteAdmin();
		Collection<Guid> webIds = new Collection<Guid>();
		Collection<SPWebListInfo> collection = new Collection<SPWebListInfo>();
		using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_SecGetWebsAndListsWithUniquePermissions(Site.ID, ID, StoreRelativeUrl))
		{
			using SqlDataReader sqlDataReader = Site.SqlSession.ExecuteReader(sPSqlCommand);
			if (sqlDataReader.HasRows)
			{
				while (sqlDataReader.Read())
				{
					ProcessWebListInfo(sqlDataReader, collection, webIds, includeListInfo: false);
				}
			}
			if (sqlDataReader.NextResult() && sqlDataReader.HasRows)
			{
				while (sqlDataReader.Read())
				{
					ProcessWebListInfo(sqlDataReader, collection, webIds, includeListInfo: false);
				}
			}
			if (sqlDataReader.NextResult() && sqlDataReader.HasRows)
			{
				while (sqlDataReader.Read())
				{
					ProcessWebListInfo(sqlDataReader, collection, webIds, includeListInfo: true);
				}
			}
			if (sqlDataReader.NextResult() && sqlDataReader.HasRows)
			{
				while (sqlDataReader.Read())
				{
					ProcessWebListInfo(sqlDataReader, collection, webIds, includeListInfo: true);
				}
			}
		}
		return collection;
	}

	private void ProcessWebListInfo(SqlDataReader dr, Collection<SPWebListInfo> webListInfos, Collection<Guid> webIds, bool includeListInfo)
	{
		string url = dr.GetString(0);
		Guid guid = dr.GetGuid(1);
		string title = dr.GetString(2);
		if (!webIds.Contains(guid))
		{
			webIds.Add(guid);
			SPWebListInfo item = new SPWebListInfo(url, guid, title, SPObjectType.Web, Guid.Empty, !includeListInfo);
			webListInfos.Add(item);
		}
		if (includeListInfo)
		{
			string url2 = dr.GetString(3);
			Guid guid2 = dr.GetGuid(4);
			string title2 = dr.GetString(5);
			bool boolean = dr.GetBoolean(6);
			SPWebListInfo item2 = new SPWebListInfo(url2, guid, title2, SPObjectType.List, guid2, boolean);
			webListInfos.Add(item2);
		}
	}

	private void EnsureAssociatedGroupInited()
	{
		if (m_associatedGroupInited)
		{
			return;
		}
		int key = 0;
		int key2 = 0;
		int key3 = 0;
		List<int> list = new List<int>();
		string text = AllProperties["vti_associateownergroup"] as string;
		if (!string.IsNullOrEmpty(text) && int.TryParse(text, out var result) && result > 0)
		{
			key = result;
			list.Add(result);
		}
		text = AllProperties["vti_associatemembergroup"] as string;
		if (!string.IsNullOrEmpty(text) && int.TryParse(text, out result) && result > 0)
		{
			key2 = result;
			list.Add(result);
		}
		text = AllProperties["vti_associatevisitorgroup"] as string;
		if (!string.IsNullOrEmpty(text) && int.TryParse(text, out result) && result > 0)
		{
			key3 = result;
			list.Add(result);
		}
		List<int> list2 = new List<int>();
		text = AllProperties["vti_associategroups"] as string;
		if (!string.IsNullOrEmpty(text))
		{
			string[] array = text.Split(';');
			foreach (string s in array)
			{
				if (int.TryParse(s, out result) && result > 0)
				{
					list.Add(result);
					list2.Add(result);
				}
			}
		}
		SPGroupCollection collection = SiteGroups.GetCollection(list.ToArray());
		Dictionary<int, SPGroup> dictionary = new Dictionary<int, SPGroup>();
		foreach (SPGroup item in collection)
		{
			dictionary[item.ID] = item;
		}
		SPGroup value = null;
		if (dictionary.TryGetValue(key, out value))
		{
			m_ownerGroup = value;
		}
		if (dictionary.TryGetValue(key2, out value))
		{
			m_memberGroup = value;
		}
		if (dictionary.TryGetValue(key3, out value))
		{
			m_visitorGroup = value;
		}
		m_associatedGroupList = new List<SPGroup>();
		foreach (int item2 in list2)
		{
			if (dictionary.TryGetValue(item2, out value) && value != null)
			{
				m_associatedGroupList.Add(value);
			}
		}
		m_associatedGroupInited = true;
	}

	private void SetAssociatedGroupsToPropertyBag()
	{
		if (!m_associatedGroupInited)
		{
			return;
		}
		if (m_ownerGroup == null)
		{
			AllProperties.Remove("vti_associateownergroup");
		}
		else
		{
			AllProperties["vti_associateownergroup"] = m_ownerGroup.ID.ToString(CultureInfo.InvariantCulture);
		}
		if (m_memberGroup == null)
		{
			AllProperties.Remove("vti_associatemembergroup");
		}
		else
		{
			AllProperties["vti_associatemembergroup"] = m_memberGroup.ID.ToString(CultureInfo.InvariantCulture);
		}
		if (m_visitorGroup == null)
		{
			AllProperties.Remove("vti_associatevisitorgroup");
		}
		else
		{
			AllProperties["vti_associatevisitorgroup"] = m_visitorGroup.ID.ToString(CultureInfo.InvariantCulture);
		}
		StringBuilder stringBuilder = new StringBuilder();
		foreach (SPGroup associatedGroup in m_associatedGroupList)
		{
			if (stringBuilder.Length > 0)
			{
				stringBuilder.Append(';');
			}
			stringBuilder.Append(associatedGroup.ID.ToString(CultureInfo.InvariantCulture));
		}
		AllProperties["vti_associategroups"] = stringBuilder.ToString();
	}

	private void AddToAssociatedGroupList(SPGroup group, bool addAtBegin)
	{
		if (m_associatedGroupList == null || group == null)
		{
			return;
		}
		for (int i = 0; i < m_associatedGroupList.Count; i++)
		{
			if (m_associatedGroupList[i].ID == group.ID)
			{
				if (addAtBegin)
				{
					m_associatedGroupList.RemoveAt(i);
					m_associatedGroupList.Insert(0, group);
				}
				return;
			}
		}
		if (addAtBegin)
		{
			m_associatedGroupList.Insert(0, group);
		}
		else
		{
			m_associatedGroupList.Add(group);
		}
	}

	/// <param name="userLogin"></param>
	/// <param name="userLogin2"></param>
	/// <param name="groupNameSeed"></param>
	public void CreateDefaultAssociatedGroups(string userLogin, string userLogin2, string groupNameSeed)
	{
		SPUtilityInternal.CreateDefaultSharePointGroups(this, userLogin, userLogin2, groupNameSeed);
	}
}
