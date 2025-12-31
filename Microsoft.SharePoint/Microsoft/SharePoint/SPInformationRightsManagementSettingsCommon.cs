using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;
using Microsoft.Win32;

namespace Microsoft.SharePoint;

internal sealed class SPInformationRightsManagementSettingsCommon
{
	internal const int MaxLicenseCacheExpireDays = 2555;

	internal const int MinLicenseCacheExpireDays = 0;

	internal const int MaxDocAccessExpireDays = 365;

	internal const int MinDocAccessExpireDays = 1;

	internal const int PropertyBool = 2;

	private const string PropertyPrefix = "vti_irm_";

	private const string PropertyTitle = "vti_irm_IrmTitle";

	private const string PropertyDescription = "vti_irm_IrmDescription";

	private const string PropertyLicenseCacheExpire = "vti_irm_IrmLicenseCacheExpire";

	private const string PropertyLicenseCacheExpireDays = "vti_irm_IrmLicenseCacheExpireDays";

	private const string PropertyDisableDocumentBrowserView = "vti_irm_IrmDisableDocumentBrowserView";

	private const string PropertyEnableDocumentBrowserPublishingView = "vti_irm_IrmEnableDocumentBrowserPublishingView";

	private const string PropertyPrint = "vti_irm_IrmPrint";

	private const string PropertyScript = "vti_irm_IrmVBA";

	private const string PropertyWriteCopy = "vti_irm_IrmWriteCopy";

	private const string PropertyDocAccessExpire = "vti_irm_IrmOffline";

	private const string PropertyDocAccessExpireDays = "vti_irm_IrmOfflineDays";

	private const string PropertyGroupProtection = "vti_irm_IrmGroupProtection";

	private const string PropertyGroupName = "vti_irm_IrmGroupName";

	private const string PropertyExpireDate = "vti_irm_IrmExpireDate";

	private const string DefaultPolicyTitle = "";

	private const string DefaultPolicyDescription = "";

	private const bool DefaultEnableLicenseCacheExpire = false;

	private const int DefaultLicenseCacheExpireDays = 30;

	private const bool DefaultDisableDocumentBrowserView = false;

	private const bool DefaultEnableDocumentBrowserPublishingView = false;

	private const bool DefaultAllowPrint = false;

	private const bool DefaultAllowScript = false;

	private const bool DefaultAllowWriteCopy = false;

	private const bool DefaultEnableDocAccessExpire = false;

	private const int DefaultDocAccessExpireDays = 90;

	private const bool DefaultEnableGroupProtection = false;

	private const string DefaultGroupName = "";

	private const int DefaultExpireDays = 30;

	private const int MaxLengthOfPolicyTitle = 255;

	private const int MaxLengthOfPolicyDescription = 1000;

	private const string IrmProtectorsKeyName = "IrmProtectors";

	private const string ExtensionsValueName = "Extensions";

	private SPList m_spList;

	private SPFolder m_spFolder;

	private SPFile m_spFile;

	private static string IrmProtectorsKeyPath = SPUtilityInternal.VKEY_FPSEVer + "\\IrmProtectors";

	private static string IrmSupportedExtensions = GetSupportedExtensions();

	public bool IrmEnabled
	{
		get
		{
			if (m_spList != null)
			{
				return m_spList.IrmEnabled;
			}
			return m_spFile.IrmEnabled;
		}
	}

	public SPEffectiveInformationRightsManagementSettingsSource SettingSource
	{
		get
		{
			if (m_spList != null && m_spList.IrmEnabled)
			{
				return SPEffectiveInformationRightsManagementSettingsSource.List;
			}
			if (m_spFile.IrmEnabled)
			{
				return SPEffectiveInformationRightsManagementSettingsSource.File;
			}
			return SPEffectiveInformationRightsManagementSettingsSource.None;
		}
	}

	public string PolicyTitle
	{
		get
		{
			return GetPropertyAsString("vti_irm_IrmTitle", "");
		}
		set
		{
			if (!IsTitleLengthValid(value))
			{
				throw new SPException(SPResource.GetString("InvalidPolicyTitleLength", 0, 255));
			}
			if (!IsTitleCharacterValid(value))
			{
				throw new SPException(SPResource.GetString("InvalidTitleDesc"));
			}
			SetProperty("vti_irm_IrmTitle", value);
		}
	}

	public string PolicyDescription
	{
		get
		{
			return GetPropertyAsString("vti_irm_IrmDescription", "");
		}
		set
		{
			if (!IsDescriptionLengthValid(value))
			{
				throw new SPException(SPResource.GetString("InvalidPolicyTitleLength", 0, 1000));
			}
			if (!IsDescriptionCharacterValid(value))
			{
				throw new SPException(SPResource.GetString("InvalidTitleDesc"));
			}
			SetProperty("vti_irm_IrmDescription", value);
		}
	}

	public bool EnableLicenseCacheExpire
	{
		get
		{
			return GetPropertyAsBool("vti_irm_IrmLicenseCacheExpire", defaultValue: false);
		}
		set
		{
			SetBoolProperty("vti_irm_IrmLicenseCacheExpire", value);
		}
	}

	public int LicenseCacheExpireDays
	{
		get
		{
			if (IrmEnabled && EnableLicenseCacheExpire)
			{
				return GetPropertyAsInt32("vti_irm_IrmLicenseCacheExpireDays", 30);
			}
			return 30;
		}
		set
		{
			if (!IsLicenseCacheExpireDaysValid(value))
			{
				throw new SPException(SPResource.GetString("LicenseCacheExpireTimeOutOfRange", 0, 2555));
			}
			SetProperty("vti_irm_IrmLicenseCacheExpireDays", value);
		}
	}

	public bool DisableDocumentBrowserView
	{
		get
		{
			return GetPropertyAsBool("vti_irm_IrmDisableDocumentBrowserView", defaultValue: false);
		}
		set
		{
			SetBoolProperty("vti_irm_IrmDisableDocumentBrowserView", value);
		}
	}

	public bool EnableDocumentBrowserPublishingView
	{
		get
		{
			return GetPropertyAsBool("vti_irm_IrmEnableDocumentBrowserPublishingView", defaultValue: false);
		}
		set
		{
			SetBoolProperty("vti_irm_IrmEnableDocumentBrowserPublishingView", value);
		}
	}

	public bool AllowPrint
	{
		get
		{
			return GetPropertyAsBool("vti_irm_IrmPrint", defaultValue: false);
		}
		set
		{
			SetBoolProperty("vti_irm_IrmPrint", value);
		}
	}

	public bool AllowScript
	{
		get
		{
			return GetPropertyAsBool("vti_irm_IrmVBA", defaultValue: false);
		}
		set
		{
			SetBoolProperty("vti_irm_IrmVBA", value);
		}
	}

	public bool AllowWriteCopy
	{
		get
		{
			return GetPropertyAsBool("vti_irm_IrmWriteCopy", defaultValue: false);
		}
		set
		{
			SetBoolProperty("vti_irm_IrmWriteCopy", value);
		}
	}

	public bool EnableDocumentAccessExpire
	{
		get
		{
			return GetPropertyAsBool("vti_irm_IrmOffline", defaultValue: false);
		}
		set
		{
			SetBoolProperty("vti_irm_IrmOffline", value);
		}
	}

	public int DocumentAccessExpireDays
	{
		get
		{
			if (IrmEnabled && EnableDocumentAccessExpire)
			{
				return GetPropertyAsInt32("vti_irm_IrmOfflineDays", 90);
			}
			return 90;
		}
		set
		{
			if (!IsDocumentAccessExpireDaysValid(value))
			{
				throw new SPException(SPResource.GetString("DocAccessExpireTimeOutOfRange", 1, 365));
			}
			SetProperty("vti_irm_IrmOfflineDays", value);
		}
	}

	public bool EnableGroupProtection
	{
		get
		{
			return GetPropertyAsBool("vti_irm_IrmGroupProtection", defaultValue: false);
		}
		set
		{
			SetBoolProperty("vti_irm_IrmGroupProtection", value);
		}
	}

	public string GroupName
	{
		get
		{
			if (IrmEnabled && EnableGroupProtection)
			{
				return GetPropertyAsString("vti_irm_IrmGroupName", "");
			}
			return "";
		}
		set
		{
			if (!IsGroupNameValid(value))
			{
				throw new SPException(SPResource.GetString("InvalidGroupName"));
			}
			SetProperty("vti_irm_IrmGroupName", value);
		}
	}

	public DateTime DocumentLibraryProtectionExpireDate
	{
		get
		{
			if (m_spList == null || m_spFolder == null)
			{
				throw new InvalidOperationException();
			}
			DateTime result = GetDateFromDays(30);
			string text = result.ToString("r", CultureInfo.InvariantCulture);
			string s = text;
			if (m_spList.IrmEnabled && m_spList.IrmExpire)
			{
				s = GetPropertyAsString("vti_irm_IrmExpireDate", text);
			}
			try
			{
				if (DateTime.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.None, out var result2))
				{
					result = result2.AddDays(-1.0);
				}
			}
			catch (ArgumentException)
			{
			}
			catch (NotSupportedException)
			{
			}
			return result;
		}
		set
		{
			if (m_spList == null || m_spFolder == null)
			{
				throw new InvalidOperationException();
			}
			if (!IsDocumentLibraryProtectionExpireDateValid(value))
			{
				throw new SPException(SPResource.GetString("ExpireDateInPast"));
			}
			try
			{
				DateTime dateTime = value.ToUniversalTime().AddDays(1.0);
				m_spFolder.Properties["vti_irm_IrmExpireDate"] = dateTime.ToString("r", CultureInfo.InvariantCulture);
			}
			catch (FormatException)
			{
				throw new SPException(SPResource.GetString("InvalidExpireDateTimeFormat"));
			}
		}
	}

	internal static string SupportedExtensions => IrmSupportedExtensions;

	internal SPInformationRightsManagementSettingsCommon(SPList spList)
	{
		if (spList == null)
		{
			throw SPUtility.GetStandardArgumentException("spList");
		}
		m_spList = spList;
		m_spFolder = m_spList.RootFolder;
		if (m_spFolder == null)
		{
			throw SPUtility.GetStandardArgumentException("spList.RootFolder");
		}
	}

	internal SPInformationRightsManagementSettingsCommon(SPFile spFile)
	{
		if (spFile == null)
		{
			throw SPUtility.GetStandardArgumentException("spFile");
		}
		m_spFile = spFile;
	}

	private SPInformationRightsManagementSettingsCommon()
	{
	}

	public void Reset()
	{
		PolicyTitle = "";
		PolicyDescription = "";
		EnableLicenseCacheExpire = false;
		LicenseCacheExpireDays = 30;
		EnableDocumentAccessExpire = false;
		DocumentAccessExpireDays = 90;
		EnableGroupProtection = false;
		GroupName = "";
		EnableDocumentBrowserPublishingView = false;
		DisableDocumentBrowserView = false;
		AllowPrint = false;
		AllowScript = false;
		AllowWriteCopy = false;
		if (m_spFolder != null)
		{
			DocumentLibraryProtectionExpireDate = GetDateFromDays(30);
		}
	}

	public void Update()
	{
		if (m_spFolder != null)
		{
			m_spFolder.Update();
		}
		else
		{
			m_spFile.Update();
		}
	}

	internal static bool IsTitleLengthValid(string title)
	{
		if (title == null)
		{
			return false;
		}
		if (title.Length > 255)
		{
			return false;
		}
		return true;
	}

	internal static bool IsTitleCharacterValid(string title)
	{
		char[] anyOf = new char[2] { ';', ':' };
		if (title == null)
		{
			return false;
		}
		if (title.IndexOfAny(anyOf) >= 0)
		{
			return false;
		}
		return true;
	}

	internal static bool IsDescriptionLengthValid(string description)
	{
		if (description == null)
		{
			return false;
		}
		if (description.Length > 1000)
		{
			return false;
		}
		return true;
	}

	internal static bool IsDescriptionCharacterValid(string description)
	{
		char[] anyOf = new char[2] { ';', ':' };
		if (description == null)
		{
			return false;
		}
		if (description.IndexOfAny(anyOf) >= 0)
		{
			return false;
		}
		return true;
	}

	internal static bool IsDocumentLibraryProtectionExpireDateValid(DateTime expireDate)
	{
		expireDate = expireDate.ToUniversalTime();
		DateTime dateTime = DateTime.UtcNow.AddDays(-1.0);
		if (expireDate < dateTime)
		{
			return false;
		}
		return true;
	}

	internal static bool IsDocumentAccessExpireDaysValid(int expireDays)
	{
		if (expireDays < 1 || expireDays > 365)
		{
			return false;
		}
		return true;
	}

	internal static bool IsLicenseCacheExpireDaysValid(int expireDays)
	{
		if (expireDays < 0 || expireDays > 2555)
		{
			return false;
		}
		return true;
	}

	internal static bool IsGroupNameValid(string groupName)
	{
		if (groupName == null)
		{
			return false;
		}
		if (groupName.Length == 0)
		{
			return true;
		}
		Regex regex = new Regex("^([\\w-\\.]+)@((\\[[0-9]{1,3}\\.[0-9]{1,3}\\.[0-9]{1,3}\\.)|(([\\w-]+)+))(\\.([\\w-]){1,64}){0,127}(\\]?)$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
		if (!regex.Match(groupName).Success)
		{
			return false;
		}
		return true;
	}

	private string GetPropertyAsString(string propertyName, string defaultValue)
	{
		if (!IrmEnabled)
		{
			return defaultValue;
		}
		if (string.IsNullOrEmpty(defaultValue))
		{
			defaultValue = string.Empty;
		}
		object property = GetProperty(propertyName);
		if (property == null)
		{
			return defaultValue;
		}
		return (string)property;
	}

	private int GetPropertyAsInt32(string propertyName, int defaultValue)
	{
		object property = GetProperty(propertyName);
		if (property == null)
		{
			return defaultValue;
		}
		return (int)property;
	}

	private bool GetPropertyAsBool(string propertyName, bool defaultValue)
	{
		if (!IrmEnabled)
		{
			return false;
		}
		object property = GetProperty(propertyName);
		if (property == null)
		{
			return defaultValue;
		}
		return (int)property == 2;
	}

	private void SetBoolProperty(string propertyName, bool settingsValue)
	{
		SetProperty(propertyName, settingsValue ? 2 : 0);
	}

	private DateTime GetDateFromDays(int days)
	{
		if (days < 0)
		{
			throw SPUtility.GetStandardArgumentException("days");
		}
		return DateTime.UtcNow.AddDays(days + 1);
	}

	private object GetProperty(string propertyName)
	{
		if (m_spFolder != null)
		{
			return m_spFolder.Properties[propertyName];
		}
		return m_spFile.GetProperty(propertyName);
	}

	private void SetProperty(string propertyName, object propertyValue)
	{
		if (m_spFolder != null)
		{
			m_spFolder.Properties[propertyName] = propertyValue;
		}
		else
		{
			m_spFile.SetProperty(propertyName, propertyValue);
		}
	}

	private static string GetSupportedExtensions()
	{
		string text = null;
		try
		{
			using RegistryKey registryKey = Registry.LocalMachine.OpenSubKey(IrmProtectorsKeyPath);
			if (registryKey != null)
			{
				List<string> list = new List<string>();
				string[] valueNames = registryKey.GetValueNames();
				foreach (string text2 in valueNames)
				{
					if (registryKey.GetValueKind(text2) != RegistryValueKind.String || !Guid.TryParse(text2, out var result))
					{
						continue;
					}
					string text3 = registryKey.GetValue(text2) as string;
					ULS.SendTraceTag(6689370u, ULSCat.msoulscat_WSS_IRM, ULSTraceLevel.Verbose, "Discovered IRM protector CLSID:{0}  Name:{1}", result, text3);
					if (!string.IsNullOrEmpty(text3))
					{
						int num = text3.LastIndexOf('.') + 1;
						if (num > 0)
						{
							list.Add(text3.Substring(num));
						}
					}
				}
				StringBuilder stringBuilder = new StringBuilder();
				foreach (string item in list)
				{
					using RegistryKey registryKey2 = registryKey.OpenSubKey(item);
					if (registryKey2 == null || registryKey2.GetValueKind("Extensions") != RegistryValueKind.String)
					{
						continue;
					}
					string text4 = registryKey2.GetValue("Extensions") as string;
					ULS.SendTraceTag(6689371u, ULSCat.msoulscat_WSS_IRM, ULSTraceLevel.Verbose, "Discovered supported extensions for protector: Name:{0}  Extensions:{1}", item, text4);
					if (!string.IsNullOrEmpty(text4))
					{
						if (stringBuilder.Length > 0)
						{
							stringBuilder.Append(',');
						}
						stringBuilder.Append(text4.ToLowerInvariant());
					}
				}
				text = stringBuilder.ToString();
				ULS.SendTraceTag(6689372u, ULSCat.msoulscat_WSS_IRM, ULSTraceLevel.Medium, "Discovered IRM supported file types from registry: {0}", text);
			}
		}
		catch (ThreadAbortException)
		{
		}
		catch (OutOfMemoryException)
		{
			throw;
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(6689373u, ULSCat.msoulscat_WSS_IRM, ULSTraceLevel.Unexpected, "Exception extracting IRM supported file types from registry: {0}", ex3);
		}
		return text;
	}
}
