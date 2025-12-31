using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Security;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles.Synchronization;
using Microsoft.Office.Server.Utilities;
using Microsoft.ResourceManagement.WebServices;
using Microsoft.ResourceManagement.WebServices.Client;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.Win32;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Manages the user profile configuration. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class UserProfileConfigManager
{
	internal const string USER_PROFILE_NAME = "UserProfile";

	internal const string MAPREFIX_BASEPREFIX = "MOSS";

	internal const string MAPREFIX_MOSS = "MOSS-";

	internal const string MAPREFIX_BDC = "MOSSBDC-";

	internal const string MAPREFIX_AD = "MOSSAD-";

	internal const string MAPREFIX_AD_LOGON = "MOSSADL-";

	internal const string MAPREFIX_AD_RESOURCE = "MOSSADR-";

	internal const string MAPREFIX_LDAP = "MOSSLDAP-";

	internal const string MAPREFIX_ADImport = "MOSSADIMPORT-";

	internal const string RUNPROFILEPREFIX_DS_FULLIMPORT = "DS_FULLIMPORT";

	internal const string RUNPROFILEPREFIX_DS_DELTAIMPORT = "DS_DELTAIMPORT";

	internal const string RUNPROFILEPREFIX_DS_FULLSYNC = "DS_FULLSYNC";

	internal const string RUNPROFILEPREFIX_DS_DELTASYNC = "DS_DELTASYNC";

	internal const string RUNPROFILEPREFIX_DS_EXPORT = "DS_EXPORT";

	internal const string RUNPROFILEPREFIX_MOSS_FULLIMPORT = "MOSS_FULLIMPORT";

	internal const string RUNPROFILEPREFIX_MOSS_DELTAIMPORT = "MOSS_DELTAIMPORT";

	internal const string RUNPROFILEPREFIX_MOSS_FULLSYNC = "MOSS_FULLSYNC";

	internal const string RUNPROFILEPREFIX_MOSS_DELTASYNC = "MOSS_DELTASYNC";

	internal const string RUNPROFILEPREFIX_MOSS_EXPORT = "MOSS_EXPORT";

	internal const string LDAP_IPLANET_CUSTOMDATA_PREFIX = "ipma-partition-data";

	internal const string LDAP_EDIRECTORY_CUSTOMDATA_PREFIX = "edma-partition-data";

	internal const string LDAP_IBMDIRECTORY_CUSTOMDATA_PREFIX = "dsma-partition-data";

	internal const int DefaultSyncWebClientTimeout = 300000;

	private const int PROFILE_CS_ID = 2;

	private const int DL_CS_ID = 3;

	private const string MossExtensionDll = "Microsoft.Office.Server.UserProfiles.ManagementAgent.dll";

	internal static bool PostProcessingRunning;

	internal static bool PermissionUpdateInProgress;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UserProfileApplicationProxy;

	private Guid m_partitionID;

	private static string IlmInstallPath
	{
		get
		{
			using (RegistryKey registryKey = Registry.LocalMachine.OpenSubKey("SYSTEM\\CurrentControlSet\\Services\\FIMSynchronizationService\\Parameters"))
			{
				if (registryKey != null)
				{
					return (string)registryKey.GetValue("Path");
				}
			}
			return null;
		}
	}

	private Guid PartitionID => m_partitionID;

	/// <summary>Gets the ConnectionManager object that represents the data store from which user profile information is imported.</summary>
	public ConnectionManager ConnectionManager => new ConnectionManager(m_UserProfileApplicationProxy, m_partitionID);

	/// <summary>Gets a ProfilePropertyManager object that enables you to manage profile property definitions.</summary>
	public ProfilePropertyManager ProfilePropertyManager => ProfilePropertyManager.Get(m_UserProfileApplicationProxy, m_partitionID);

	internal static string GetObjectClassFromProfileType(ProfileType type, bool inMetaverse, MAConfiguration maConfig)
	{
		try
		{
			if (inMetaverse)
			{
				return type switch
				{
					ProfileType.User => "person", 
					ProfileType.Group => "group", 
					ProfileType.Organization => "organization", 
					_ => throw new ArgumentException("profileType"), 
				};
			}
			if (maConfig == null)
			{
				throw new ArgumentException("maConfig");
			}
			switch (maConfig.Category)
			{
			case MAConfiguration.CategoryType.AD:
			case MAConfiguration.CategoryType.iPlanet:
			case MAConfiguration.CategoryType.eDirectory:
			case MAConfiguration.CategoryType.IBMDS:
			{
				bool flag = maConfig.Category == MAConfiguration.CategoryType.AD;
				return type switch
				{
					ProfileType.User => flag ? "user" : "inetOrgPerson", 
					ProfileType.Group => "group", 
					ProfileType.Organization => "organization", 
					_ => throw new ArgumentException("profileType"), 
				};
			}
			case MAConfiguration.CategoryType.Extensible:
			{
				string text = (string)((ResourceManager)maConfig)["DisplayName"].Value;
				if (!text.StartsWith("MOSSBDC-", StringComparison.OrdinalIgnoreCase))
				{
					return type switch
					{
						ProfileType.User => "user", 
						ProfileType.Group => "group", 
						ProfileType.Organization => "organization", 
						_ => throw new ArgumentException("profileType"), 
					};
				}
				LDIFXMAConfiguration lDIFXMAConfiguration = new LDIFXMAConfiguration(((ResourceManager)maConfig).ResourceIdentifier.GetGuid());
				if (lDIFXMAConfiguration == null)
				{
					throw new ArgumentException("profileType");
				}
				LDIFXMAPrivateConfiguration lDIFXConfiguration = lDIFXMAConfiguration.LDIFXConfiguration;
				if (lDIFXConfiguration == null)
				{
					throw new ArgumentException("profileType");
				}
				LDIFPrimaryClassMapping lDIFPrimaryClassMapping = lDIFXConfiguration.PrimaryClassMappings[0];
				if (lDIFPrimaryClassMapping == null)
				{
					throw new ArgumentException("profileType");
				}
				return lDIFPrimaryClassMapping.PrimaryClass;
			}
			case MAConfiguration.CategoryType.ADAM:
				break;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1667642163u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "GetObjectClassFromProfileType. Exception: {0}.", ex);
		}
		throw new ArgumentException("profileType");
	}

	internal static ProfileType? GetProfileTypeFromObjectClass(string objectClass)
	{
		switch (objectClass)
		{
		case "user":
		case "person":
			return ProfileType.User;
		case "group":
			return ProfileType.Group;
		case "organization":
			return ProfileType.Organization;
		default:
			ULS.SendTraceTag(1630763126u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfileConfigManager.GetProfileTypeFromObjectClass() pass invalid objectClass '{0}', ignored.", objectClass);
			return null;
		}
	}

	internal static string GetSynchronizationStageString(SynchronizationStage stage)
	{
		string empty = string.Empty;
		switch (stage)
		{
		case SynchronizationStage.ActiveDirectoryImport:
		case SynchronizationStage.ActiveDirectoryConfirmingImport:
		case SynchronizationStage.ActiveDirectoryFullImport:
			return StringResourceManager.GetString("SynchronizationStage_ActiveDirectoryImport");
		case SynchronizationStage.ActiveDirectoryExport:
			return StringResourceManager.GetString("SynchronizationStage_ActiveDirectoryExport");
		case SynchronizationStage.ActiveDirectorySync:
		case SynchronizationStage.ActiveDirectoryFullSync:
			return StringResourceManager.GetString("SynchronizationStage_ActiveDirectorySync");
		case SynchronizationStage.ActiveDirectoryResourceSync:
		case SynchronizationStage.ActiveDirectoryResourceFullSync:
			return StringResourceManager.GetString("SynchronizationStage_ActiveDirectoryResourceSync");
		case SynchronizationStage.BusinessDataCatalogImport:
		case SynchronizationStage.BusinessDataCatalogFullImport:
			return StringResourceManager.GetString("SynchronizationStage_BusinessDataCatalogImport");
		case SynchronizationStage.BusinessDataCatalogSync:
		case SynchronizationStage.BusinessDataCatalogFullSync:
			return StringResourceManager.GetString("SynchronizationStage_BusinessDataCatalogSync");
		case SynchronizationStage.LdapDirectoryImport:
		case SynchronizationStage.LdapDirectoryConfirmingImport:
		case SynchronizationStage.LdapDirectoryFullImport:
			return StringResourceManager.GetString("SynchronizationStage_LdapDirectoryImport");
		case SynchronizationStage.LdapDirectoryExport:
			return StringResourceManager.GetString("SynchronizationStage_LdapDirectoryExport");
		case SynchronizationStage.LdapDirectorySync:
		case SynchronizationStage.LdapDirectoryFullSync:
			return StringResourceManager.GetString("SynchronizationStage_LdapDirectorySync");
		case SynchronizationStage.StartExportSteps:
		case SynchronizationStage.MossExport:
		case SynchronizationStage.MossFinalExport:
			return StringResourceManager.GetString("SynchronizationStage_MossExport");
		case SynchronizationStage.MossImport:
		case SynchronizationStage.MossFullImport:
			return StringResourceManager.GetString("SynchronizationStage_MossImport");
		case SynchronizationStage.MossSync:
		case SynchronizationStage.MossFullSync:
			return StringResourceManager.GetString("SynchronizationStage_MossSync");
		case SynchronizationStage.StartSynchronization:
			return "History Cleanup";
		case SynchronizationStage.PreProcessing:
			return "Pre-processing";
		case SynchronizationStage.PostProcessing:
			return "Post-processing";
		default:
			return StringResourceManager.GetString("SynchronizationStage_None");
		}
	}

	internal static void EnsureResourceManagementClientAvailable(string ILMMachineName, int FIMWebClientTimeOut)
	{
		if (!string.IsNullOrEmpty(ILMMachineName))
		{
			ResourceManagementClient.SetBaseAddress(new Uri("http://" + ILMMachineName + ":5725"));
			ResourceManagementClient.SetTimeout(FIMWebClientTimeOut);
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileConfigManager" /> class.</summary>
	public UserProfileConfigManager()
		: this(SPServiceContext.Current)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileConfigManager" /> class.</summary>
	/// <param name="serverContext">The server context associated with the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileConfigManager" /> object.</param>
	[Obsolete("ServerContext parameter is obsolete, use SPServiceContext instead.")]
	public UserProfileConfigManager(ServerContext serverContext)
		: this(serverContext?.ServiceContext)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileConfigManager" /> class with the specified <see cref="T:Microsoft.SharePoint.SPServiceContext" />.</summary>
	/// <param name="serviceContext"></param>
	public UserProfileConfigManager(SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		Initialize(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext), partitionID);
	}

	internal UserProfileConfigManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		Initialize(userProfileApplicationProxy, partitionID);
	}

	private void Initialize(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		m_UserProfileApplicationProxy = userProfileApplicationProxy;
		m_partitionID = partitionID;
	}

	/// <summary>Gets the current collection of <see cref="T:Microsoft.Office.Server.UserProfiles.Property" /> objects.</summary>
	/// <returns>The <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyCollection" /> object that represents the current collection of <see cref="T:Microsoft.Office.Server.UserProfiles.Property" /> objects.</returns>
	[Obsolete("Please use ProfileSubtypeManager to retrieve PropertyCollection for a subtype.")]
	public PropertyCollection GetProperties()
	{
		return new PropertyCollection(m_UserProfileApplicationProxy, m_partitionID);
	}

	/// <summary>Gets the current collection of <see cref="T:Microsoft.Office.Server.UserProfiles.Property" /> objects with their section (a separator for user interface grouping purposes).</summary>
	/// <returns>The <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyCollection" /> object that represents the current collection of <see cref="T:Microsoft.Office.Server.UserProfiles.Property" /> objects with section. A section serves as a separator for user interface grouping purposes.</returns>
	[Obsolete("Please use ProfileSubtypeManager to retrieve PropertyCollection for a subtype.")]
	public PropertyCollection GetPropertiesWithSection()
	{
		return new PropertyCollection(m_UserProfileApplicationProxy, m_partitionID, fIncludeSection: true);
	}

	/// <summary>Gets the current collection of <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyDataType" />objects.</summary>
	/// <returns>The <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyDataTypeCollection" /> represents the current collection of <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyDataType" /> objects.</returns>
	public PropertyDataTypeCollection GetPropertyDataTypes()
	{
		return PropertyDataTypeCollection.Get(m_UserProfileApplicationProxy, m_partitionID);
	}

	/// <summary>Gets the number of profiles with a particular property. </summary>
	/// <returns>The number of profiles.</returns>
	/// <param name="propertyName">The name of the property.</param>
	public int CountProfilesWithProperty(string propertyName)
	{
		propertyName = Microsoft.Office.Server.UserProfiles.Validation.SqlStringValidate("PropertyName", propertyName, 50, fTrimRequired: true, fAllowEmpty: false, fIsURI: false);
		int num = 0;
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetProfileCountWithProperty");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@PropertyName", SqlDbType.NVarChar, 50);
		sqlParameter.Value = propertyName;
		SqlParameter sqlParameter2 = sqlCommand.Parameters.Add("@NoOfProfiles", SqlDbType.Int);
		sqlParameter2.Direction = ParameterDirection.Output;
		SqlParameter sqlParameter3 = sqlCommand.Parameters.Add("@Error", SqlDbType.Int);
		sqlParameter3.Direction = ParameterDirection.Output;
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			if ((int)sqlParameter3.Value != 0)
			{
				throw new PropertyNotDefinedException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfileConfigManager_cs0"), new object[1] { propertyName }));
			}
			return (int)sqlParameter2.Value;
		}
		catch (SqlException ex)
		{
			ULS.SendExceptionTag(1869052012u, ULSCat.msoulscat_SPS_UserProfiles, ex);
			throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfileConfigManager_cs1"));
		}
	}

	/// <summary>Gets the user profile import status.</summary>
	public SynchronizationStatus GetSynchronizationStatus()
	{
		return GetSynchronizationStatus(m_UserProfileApplicationProxy);
	}

	private static SynchronizationStatus GetSynchronizationStatus(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy)
	{
		Microsoft.Office.Server.UserProfiles.UserProfileImportJob job = userProfileApplicationProxy.UserProfileApplication.GetJob<Microsoft.Office.Server.UserProfiles.UserProfileImportJob>();
		return job.SynchronizationStatus;
	}

	/// <summary>Gets a value indicating whether a user profile import job is running.</summary>
	public bool IsSynchronizationRunning()
	{
		return IsSynchronizationRunning(m_UserProfileApplicationProxy);
	}

	internal static bool IsSynchronizationRunning(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy)
	{
		try
		{
			return userProfileApplicationProxy.UserProfileApplication.IsSynchronizationRunning;
		}
		catch (UserProfileApplicationNotAvailableException)
		{
			return userProfileApplicationProxy.IsSynchronizationRunning;
		}
	}

	/// <summary>Starts an incremental user profile import.</summary>
	public void StartSynchronization()
	{
		StartSynchronization(fullSynchronization: false);
	}

	public void StartSynchronization(bool fullSynchronization)
	{
		StartSynchronization(m_UserProfileApplicationProxy, fullSynchronization);
	}

	internal static void StartSynchronization(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, bool fullSynchronization)
	{
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = userProfileApplicationProxy.UserProfileApplication;
		userProfileApplication.StartImport(fullSynchronization);
	}

	/// <summary>Stops an incremental user profile import.</summary>
	public void StopSynchronization()
	{
		if (m_UserProfileApplicationProxy.NoILMUsed || !string.IsNullOrEmpty(m_UserProfileApplicationProxy.ILMMachineName))
		{
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = m_UserProfileApplicationProxy.UserProfileApplication;
			userProfileApplication.StopImport();
		}
	}

	internal static bool IsMossMaConfigured(Microsoft.Office.Server.Administration.UserProfileApplication application)
	{
		if (string.IsNullOrEmpty(application.ILMMachineName))
		{
			return false;
		}
		Microsoft.Office.Server.UserProfiles.Synchronization.ManagementAgent.ManagementAgentCollection instances = Microsoft.Office.Server.UserProfiles.Synchronization.ManagementAgent.GetInstances(application.ILMMachineName);
		foreach (Microsoft.Office.Server.UserProfiles.Synchronization.ManagementAgent item in instances)
		{
			if (item.Name.StartsWith("MOSS-", StringComparison.OrdinalIgnoreCase))
			{
				return true;
			}
		}
		return false;
	}

	internal void CreateInitialManagementAgents(string username, SecureString password, bool bForceCreate)
	{
		if (bForceCreate || !IsMossMaConfigured(m_UserProfileApplicationProxy.UserProfileApplication))
		{
			EnsureMetaverseConfiguration();
			CreateMossMa(m_UserProfileApplicationProxy, username, password);
		}
	}

	internal static void UpdateILMMA()
	{
		try
		{
			ILMMAConfiguration iLMMAConfiguration = new ILMMAConfiguration(new Guid("F2CC710F-99E1-45A2-8F9F-D6A5D1A3CAC4"));
			if (iLMMAConfiguration != null)
			{
				ULS.SendTraceTag(1731277621u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpdateILMMA: Ready to update '{0}'.", iLMMAConfiguration.DisplayName);
				iLMMAConfiguration.UpdateSQLConnectionInformation();
				ULS.SendTraceTag(1731277622u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UpdateILMMA: Updated '{0}'.", iLMMAConfiguration.DisplayName);
			}
			else
			{
				ULS.SendTraceTag(1731491699u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UpdateILMMA: Failed to update database credentials. No ILM MA found");
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1731491700u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UpdateILMMA: Failed to update password. Exception: {0}.", ex);
			throw;
		}
	}

	internal static void UpdateStoreAndCredentialsForInitialManagementAgents(Microsoft.Office.Server.Administration.UserProfileApplication application, string domainUser, SecureString password)
	{
		//IL_00cb: Unknown result type (might be due to invalid IL or missing references)
		//IL_00d1: Expected O, but got Unknown
		ULS.SendTraceTag(1731277433u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpdateStoreAndCredentialsForInitialManagementAgents: entering with username {0}", domainUser);
		if (application == null || string.IsNullOrEmpty(application.ILMMachineName) || string.IsNullOrEmpty(domainUser) || password == null || string.IsNullOrEmpty(SPSecureString.ToString(password)))
		{
			ULS.SendTraceTag(1731491701u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UpdateStoreAndCredentialsForInitialManagementAgents: Failed because of invalid arguments");
			return;
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(application);
		string text = CreateImportExportServiceUri(proxy);
		if (string.IsNullOrEmpty(text))
		{
			ULS.SendTraceTag(1070981u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UpdateStoreAndCredentialsForInitialManagementAgents: Cannot obtain a valid ImportExportService URL.");
			return;
		}
		ULS.SendTraceTag(1731277434u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UpdateStoreAndCredentialsForInitialManagementAgents: ILMMachine {0}, Username {1}", application.ILMMachineName, domainUser);
		ResourceManager val = new ResourceManager("ma-data");
		val.RetrieveResources();
		val.Reset();
		while (val.MoveNext())
		{
			LDIFXMAConfiguration lDIFXMAConfiguration = new LDIFXMAConfiguration(val.ResourceIdentifier.GetGuid());
			string text2 = (string)((ResourceManager)lDIFXMAConfiguration)["DisplayName"].Value;
			bool flag = text2.StartsWith("MOSS-", StringComparison.OrdinalIgnoreCase);
			if (!flag && !text2.StartsWith("MOSSBDC-", StringComparison.OrdinalIgnoreCase))
			{
				continue;
			}
			ULS.SendTraceTag(1731277616u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpdateStoreAndCredentialsForInitialManagementAgents: Ready to update '{0}' credentials", text2);
			try
			{
				LDIFXMAPrivateConfiguration lDIFXConfiguration = lDIFXMAConfiguration.LDIFXConfiguration;
				if (lDIFXConfiguration != null)
				{
					if (string.Compare(lDIFXConfiguration.ConnectionString, text, StringComparison.OrdinalIgnoreCase) != 0)
					{
						lDIFXConfiguration.ConnectionString = text;
						if (flag)
						{
							Microsoft.Office.Server.UserProfiles.UserProfileImportJob job = application.GetJob<Microsoft.Office.Server.UserProfiles.UserProfileImportJob>();
							if (job.RunAsFullImport.Add("MOSS"))
							{
								job.Update();
							}
						}
					}
					lDIFXConfiguration.ConnectionUser = domainUser;
					lDIFXMAConfiguration.LDIFXConfiguration = lDIFXConfiguration;
				}
				lDIFXMAConfiguration.ExtensibleMAPassword = SPSecureString.ToString(password);
				((ResourceManager)lDIFXMAConfiguration).UpdateResource();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1667642164u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UpdateStoreAndCredentialsForInitialManagementAgents: Failed to update password for {0}. Exception: {1}.", text2, ex);
				throw;
			}
			ULS.SendTraceTag(1731277617u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UpdateStoreAndCredentialsForInitialManagementAgents: Updated '{0}' credentials", text2);
		}
	}

	internal static string CreateMossMAName()
	{
		return "MOSS-UserProfile";
	}

	internal static void EnsureAttributesInDSML(MAConfiguration maConfiguration, bool fIsAD)
	{
	}

	internal static string CreateImportExportServiceUri(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy)
	{
		SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
		if (local == null)
		{
			return null;
		}
		SPSite sPSite = local.Sites["/"];
		if (sPSite == null)
		{
			return null;
		}
		string text = sPSite.Url;
		if (!userProfileApplicationProxy.IsUpscaleILMUsed && text.StartsWith("http", StringComparison.OrdinalIgnoreCase))
		{
			text = "direct" + text.Substring(4);
		}
		Guid appID = userProfileApplicationProxy.AppID;
		if (appID == Guid.Empty)
		{
			return null;
		}
		string text2 = SPHttpUtility.UrlKeyValueEncode("ApplicationID", appID.ToString());
		return text + "/_vti_bin/ProfileImportExportService.asmx?" + text2;
	}

	internal static void UpgradeEnsureAttributeInMASchema(DSML dsml, DSMLObject dsmlObject, string strAttributeName, DSMLSyntax dsmlSyntax)
	{
		if (dsml.FindAttributeDefinition(strAttributeName) == null)
		{
			DSMLAttribute dSMLAttribute = new DSMLAttribute();
			dSMLAttribute.Indexible = false;
			dSMLAttribute.Name = strAttributeName;
			dSMLAttribute.ID = strAttributeName;
			dSMLAttribute.SingleValued = true;
			dSMLAttribute.Syntax = dsmlSyntax;
			dsml.AttributeDefinitions.Add(dSMLAttribute);
			if (dSMLAttribute != null)
			{
				dsmlObject?.Attributes.Add("#" + strAttributeName, value: false);
			}
		}
	}

	internal static void UpgradeMetaverseAndManagementAgents(UserProfileConfigManager userProfileConfigManager)
	{
		//IL_00c2: Unknown result type (might be due to invalid IL or missing references)
		//IL_00c9: Expected O, but got Unknown
		checked
		{
			try
			{
				MVConfiguration mVConfiguration = new MVConfiguration();
				DSML schema = mVConfiguration.Schema;
				bool flag = false;
				DSMLAttribute dSMLAttribute = schema.FindAttributeDefinition("distinguishedName");
				if (dSMLAttribute != null && !dSMLAttribute.Indexed)
				{
					ULS.SendTraceTag(1731803498u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UpgradeMetaverseAndManagementAgent(): Indexing MV distionguishedName. It may take a long time.");
					dSMLAttribute.Indexed = true;
					mVConfiguration.Schema = schema;
					flag = true;
				}
				bool flag2 = false;
				if (EnsureAttributeInMetaverse(mVConfiguration, "person", "SPS-UserPrincipalName", DSMLSyntax.String, singleValued: true, indexible: false, required: false))
				{
					ULS.SendTraceTag(1714308u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UpgradeMetaverseAndManagementAgent(): Adding SPS-UserPrincipalName to MV.");
					flag2 = true;
					flag = true;
				}
				if (flag)
				{
					try
					{
						ResourceManagementClient.SetTimeout(int.MaxValue);
						((ResourceManager)mVConfiguration).UpdateResource();
						ULS.SendTraceTag(129118u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UpgradeMetaverseAndManagementAgent(): Indexing MV distionguishedName completed successfully.");
						mVConfiguration = null;
					}
					finally
					{
						ResourceManagementClient.SetTimeout(ResourceManagementClientSection.Instance.TimeoutInMilliseconds);
					}
				}
				ResourceManager val = new ResourceManager("ma-data");
				val.RetrieveResources();
				val.Reset();
				while (val.MoveNext())
				{
					MAConfiguration mAConfiguration = new MAConfiguration(val.ResourceIdentifier);
					string text = (string)((ResourceManager)mAConfiguration)["DisplayName"].Value;
					if (!text.StartsWith("MOSS", StringComparison.OrdinalIgnoreCase))
					{
						if (string.CompareOrdinal(text, "ILMMA") != 0 || !mAConfiguration.Schema.Contains("Person"))
						{
							continue;
						}
						ULS.SendTraceTag(129119u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpgradeMetaverseAndManagementAgent(): Remove mappings for ILMMA.");
						Guid objectID = mAConfiguration.ObjectID;
						ILMMAConfiguration iLMMAConfiguration = new ILMMAConfiguration(objectID);
						string schema2 = iLMMAConfiguration.Schema;
						iLMMAConfiguration.Upgrade();
						iLMMAConfiguration.Schema = schema2;
						((ResourceManager)iLMMAConfiguration).UpdateResource();
						if (mVConfiguration == null)
						{
							mVConfiguration = new MVConfiguration();
						}
						ImportFlow importAttributeFlow = mVConfiguration.ImportAttributeFlow;
						bool flag3 = false;
						foreach (ImportFlowObject objectFlow in importAttributeFlow.ObjectFlows)
						{
							for (int i = 0; i < objectFlow.AttributeFlows.Count; i++)
							{
								ImportFlowAttribute importFlowAttribute = objectFlow.AttributeFlows[i];
								for (int j = 0; j < importFlowAttribute.SourceFlows.Count; j++)
								{
									if (importFlowAttribute.SourceFlows[j].SourceMA == objectID)
									{
										importFlowAttribute.SourceFlows.RemoveAt(j);
										j--;
										flag3 = true;
										if (importFlowAttribute.SourceFlows.Count == 0)
										{
											objectFlow.AttributeFlows.RemoveAt(i);
											i--;
										}
									}
								}
							}
						}
						if (flag3)
						{
							mVConfiguration.ImportAttributeFlow = importAttributeFlow;
							mVConfiguration.UpdateAttributeImportFlow();
							((ResourceManager)mVConfiguration).UpdateResource();
							mVConfiguration = null;
						}
						iLMMAConfiguration = new ILMMAConfiguration(objectID);
						iLMMAConfiguration.Upgrade();
						((ResourceManager)iLMMAConfiguration).UpdateResource();
						ULS.SendTraceTag(129120u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpgradeMetaverseAndManagementAgent(): saved updates for ILMMA");
						continue;
					}
					List<ExportFlow> exportAttributeFlow = mAConfiguration.ExportAttributeFlow;
					bool flag4 = false;
					DSML dSML = null;
					foreach (ExportFlow item in exportAttributeFlow)
					{
						DSMLObject dSMLObject = null;
						foreach (ExportFlowAttributeMapping item2 in item.AttributeFlow)
						{
							if (!item2.SuppressDeletions)
							{
								continue;
							}
							if (dSML == null)
							{
								dSML = DSML.Deserialize(mAConfiguration.Schema);
							}
							if (dSMLObject == null)
							{
								dSMLObject = dSML.FindObjectDefinition(item.CDObjectType);
							}
							bool value = false;
							if (dSMLObject != null)
							{
								DSMLAttribute dSMLAttribute2 = dSML.FindAttributeDefinition(item2.CDAttribute);
								if (dSMLAttribute2 != null)
								{
									dSMLObject.Attributes.TryGetValue('#' + dSMLAttribute2.ID, out value);
								}
							}
							if (!value)
							{
								item2.SuppressDeletions = false;
								flag4 = true;
							}
						}
					}
					if (flag4)
					{
						mAConfiguration.ExportAttributeFlow = exportAttributeFlow;
						ULS.SendTraceTag(129121u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpgradeMetaverseAndManagementAgent(): updating export flows for {0}.", text);
					}
					if (text.StartsWith("MOSSAD-", StringComparison.OrdinalIgnoreCase) || text.StartsWith("MOSSADL-", StringComparison.OrdinalIgnoreCase) || text.StartsWith("MOSSADR-", StringComparison.OrdinalIgnoreCase))
					{
						Guid objectID2 = mAConfiguration.ObjectID;
						bool flag5 = false;
						if (mAConfiguration.RemoveProjection("contact"))
						{
							flag4 = true;
							ULS.SendTraceTag(129122u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpgradeMetaverseAndManagementAgent(): fixing contacts for {0}.", text);
							if (mVConfiguration == null)
							{
								mVConfiguration = new MVConfiguration();
							}
							ImportFlow importAttributeFlow2 = mVConfiguration.ImportAttributeFlow;
							ImportFlowObject importFlowObject = importAttributeFlow2.ObjectFlows.Find((ImportFlowObject impFlow) => string.Compare(impFlow.MVObjectType, "contact", StringComparison.OrdinalIgnoreCase) == 0);
							if (importFlowObject != null)
							{
								for (int num = 0; num < importFlowObject.AttributeFlows.Count; num++)
								{
									ImportFlowAttribute importFlowAttribute2 = importFlowObject.AttributeFlows[num];
									for (int num2 = 0; num2 < importFlowAttribute2.SourceFlows.Count; num2++)
									{
										ImportFlowSource importFlowSource = importFlowAttribute2.SourceFlows[num2];
										if (!(importFlowSource.SourceMA == objectID2) || string.Compare(importFlowSource.CDObjectType, "contact", StringComparison.OrdinalIgnoreCase) != 0)
										{
											continue;
										}
										if (string.Compare(importFlowAttribute2.MVAttribute, "sourceObjectDN", StringComparison.OrdinalIgnoreCase) == 0)
										{
											mAConfiguration.AddJoinProfile("contact", "", "msDS-SourceObjectDN", "distinguishedName");
										}
										if (string.Compare(importFlowAttribute2.MVAttribute, "SPS-ObjectExists", StringComparison.OrdinalIgnoreCase) == 0 && importFlowSource.MappingType == PropertyMappingType.ConstantMapping)
										{
											if (string.CompareOrdinal(importFlowSource.attribute, "0") != 0)
											{
												flag5 = true;
												importFlowSource.attribute = "0";
											}
										}
										else
										{
											importFlowAttribute2.SourceFlows.RemoveAt(num2);
											num2--;
											flag5 = true;
										}
									}
									if (importFlowAttribute2.SourceFlows.Count == 0)
									{
										importFlowObject.AttributeFlows.RemoveAt(num);
										num--;
									}
								}
							}
							if (flag5)
							{
								mVConfiguration.ImportAttributeFlow = importAttributeFlow2;
							}
						}
						if (flag2)
						{
							ULS.SendTraceTag(1714309u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpgradeMetaverseAndManagementAgent(): adding UPN mapping for {0}.", text);
							if (dSML == null)
							{
								dSML = DSML.Deserialize(mAConfiguration.Schema);
							}
							string objectClassFromProfileType = GetObjectClassFromProfileType(ProfileType.User, inMetaverse: false, mAConfiguration);
							string objectClassFromProfileType2 = GetObjectClassFromProfileType(ProfileType.User, inMetaverse: true, mAConfiguration);
							DSMLObject dsmlObject = dSML.FindObjectDefinition(objectClassFromProfileType);
							string upnAttrName;
							if (DSML.DSMLObjectContainsAttribute(dSML, dsmlObject, "msOnline-UserPrincipalName"))
							{
								upnAttrName = "msOnline-UserPrincipalName";
							}
							else
							{
								upnAttrName = "userPrincipalName";
							}
							List<string> attributeInclusion = mAConfiguration.AttributeInclusion;
							if (attributeInclusion.TrueForAll((string attr) => !attr.Equals(upnAttrName, StringComparison.OrdinalIgnoreCase)))
							{
								attributeInclusion.Add(upnAttrName);
								mAConfiguration.AttributeInclusion = attributeInclusion;
								flag4 = true;
							}
							if (mVConfiguration == null)
							{
								mVConfiguration = new MVConfiguration();
							}
							if (mVConfiguration.AddPropertyMapping(upnAttrName, "SPS-UserPrincipalName", objectClassFromProfileType, objectClassFromProfileType2, objectID2))
							{
								flag5 = true;
							}
						}
						if (ActiveDirectoryConnection.SetProjectionType(mAConfiguration, userProfileConfigManager.m_UserProfileApplicationProxy.IsUsersOnlyILMImport ? ProjectionType.UsersOnly : ProjectionType.UsersAndGroups))
						{
							flag4 = true;
						}
						if (flag5)
						{
							mVConfiguration.UpdateAttributeImportFlow();
							((ResourceManager)mVConfiguration).UpdateResource();
							mVConfiguration = null;
							ULS.SendTraceTag(1714310u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpgradeMetaverseAndManagementAgent(): saved MV updates for {0}.", text);
						}
					}
					if (text.StartsWith("MOSSBDC-", StringComparison.OrdinalIgnoreCase))
					{
						string text2 = "<action>make-explicit-disconnector</action>";
						if (string.CompareOrdinal(text2, ((ResourceManager)mAConfiguration)["SyncConfig-provisioning-cleanup"].ReadValueAsString()) != 0)
						{
							flag4 = true;
							ULS.SendTraceTag(129123u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpgradeMetaverseAndManagementAgent(): fixing deprovisioning for {0}.", text);
							((ResourceManager)mAConfiguration)["SyncConfig-provisioning-cleanup"].Value = text2;
						}
						LDIFXMAPrivateConfiguration lDIFXMAPrivateConfiguration = LDIFXMAPrivateConfiguration.Deserialize(mAConfiguration.PrivateConfiguration);
						if (SetUseDnAsAnchor(lDIFXMAPrivateConfiguration, text))
						{
							mAConfiguration.PrivateConfiguration = LDIFXMAPrivateConfiguration.Serialize(lDIFXMAPrivateConfiguration);
							flag4 = true;
						}
					}
					if (text.StartsWith("MOSS-", StringComparison.OrdinalIgnoreCase))
					{
						string text3 = CreateMossMAName();
						if (string.CompareOrdinal(text, text3) != 0)
						{
							ULS.SendTraceTag(1731491697u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpgradeMetaverseAndManagementAgent(): Renaming MOSS MA to: {0}.", text3);
							((ResourceManager)mAConfiguration)["DisplayName"].Value = text3;
							flag4 = true;
							string path = Path.Combine(Path.Combine(IlmInstallPath, "MaData"), text3);
							if (System.IO.Directory.Exists(path))
							{
								System.IO.Directory.Delete(path, recursive: true);
							}
						}
						if (mAConfiguration.RemoveAllJoins())
						{
							flag4 = true;
						}
						if (mAConfiguration.AddProjection("user", "person", fScripted: false))
						{
							flag4 = true;
						}
						if (mAConfiguration.AddProjection("group", "group", fScripted: false))
						{
							flag4 = true;
						}
						if (mAConfiguration.AddProjection("contact", "contact", fScripted: false))
						{
							flag4 = true;
						}
						LDIFXMAPrivateConfiguration lDIFXMAPrivateConfiguration2 = LDIFXMAPrivateConfiguration.Deserialize(mAConfiguration.PrivateConfiguration);
						if (!lDIFXMAPrivateConfiguration2.ParameterAttributes.ContainsKey("ConfirmingImportKeepTime"))
						{
							lDIFXMAPrivateConfiguration2.ParameterAttributes.Add("ConfirmingImportKeepTime", "7");
							mAConfiguration.PrivateConfiguration = LDIFXMAPrivateConfiguration.Serialize(lDIFXMAPrivateConfiguration2);
							flag4 = true;
						}
						if (SetUseDnAsAnchor(lDIFXMAPrivateConfiguration2, "MOSS-"))
						{
							mAConfiguration.PrivateConfiguration = LDIFXMAPrivateConfiguration.Serialize(lDIFXMAPrivateConfiguration2);
							flag4 = true;
						}
						if (mAConfiguration.RuleExtension == null || string.IsNullOrEmpty(mAConfiguration.RuleExtension.AssemblyName))
						{
							ULS.SendTraceTag(641029u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpgradeMetaverseAndManagementAgent(): Adding the domain export flows.");
							if (mVConfiguration == null)
							{
								mVConfiguration = new MVConfiguration();
							}
							mAConfiguration.RuleExtension = CreateMossRuleExtensionSettings();
							AddDomainPropertyMappings(mAConfiguration, mVConfiguration, dSML);
							flag4 = true;
						}
						if (mVConfiguration == null)
						{
							mVConfiguration = new MVConfiguration();
						}
						if (AddDisplayNameMapping(mAConfiguration, mVConfiguration, "user", "person", dSML))
						{
							ULS.SendTraceTag(1070982u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpgradeMetaverseAndManagementAgent(): adding scripted rule for user.PreferredName.");
							flag4 = true;
						}
						if (!userProfileConfigManager.m_UserProfileApplicationProxy.IsUsersOnlyILMImport && AddDisplayNameMapping(mAConfiguration, mVConfiguration, "group", "group", dSML))
						{
							ULS.SendTraceTag(1070983u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpgradeMetaverseAndManagementAgent(): adding scripted rule for group.PreferredName.");
							flag4 = true;
						}
						if (AddDisplayNameMapping(mAConfiguration, mVConfiguration, "contact", "contact", dSML))
						{
							ULS.SendTraceTag(1070984u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpgradeMetaverseAndManagementAgent(): adding scripted rule for contact.PreferredName.");
							flag4 = true;
						}
						if (flag2)
						{
							ULS.SendTraceTag(1714311u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpgradeMetaverseAndManagementAgent(): adding UPN mapping for {0}.", text);
							if (dSML == null)
							{
								dSML = DSML.Deserialize(mAConfiguration.Schema);
							}
							string objectClassFromProfileType3 = GetObjectClassFromProfileType(ProfileType.User, inMetaverse: false, mAConfiguration);
							string objectClassFromProfileType4 = GetObjectClassFromProfileType(ProfileType.User, inMetaverse: true, mAConfiguration);
							DSMLObject dSMLObject2 = dSML.FindObjectDefinition(objectClassFromProfileType3);
							DSMLAttribute dSMLAttribute3 = dSML.FindAttributeDefinition("SPS-UserPrincipalName");
							if (dSMLAttribute3 == null)
							{
								dSMLAttribute3 = new DSMLAttribute();
								dSMLAttribute3.Indexible = false;
								dSMLAttribute3.Name = "SPS-UserPrincipalName";
								dSMLAttribute3.ID = "SPS-UserPrincipalName";
								dSMLAttribute3.SingleValued = true;
								dSMLAttribute3.Syntax = DSMLSyntax.String;
								dSML.AttributeDefinitions.Add(dSMLAttribute3);
								dSMLObject2.Attributes.Add("#" + dSMLAttribute3.Name, value: false);
								mAConfiguration.Schema = DSML.Serialize(dSML);
								ObjectAttributeDefinition objectAttributeDefinition = new ObjectAttributeDefinition(dSMLAttribute3.Name, multival: false, dSMLAttribute3.Syntax);
								objectAttributeDefinition.IsMultiValued = false;
								LDIFXMAPrivateConfiguration.AddAttributeToConfiguration(lDIFXMAPrivateConfiguration2, objectAttributeDefinition, dSMLObject2.Name);
								mAConfiguration.PrivateConfiguration = LDIFXMAPrivateConfiguration.Serialize(lDIFXMAPrivateConfiguration2);
								flag4 = true;
							}
							List<string> attributeInclusion2 = mAConfiguration.AttributeInclusion;
							if (attributeInclusion2.TrueForAll((string attr) => !attr.Equals("SPS-UserPrincipalName", StringComparison.OrdinalIgnoreCase)))
							{
								attributeInclusion2.Add("SPS-UserPrincipalName");
								mAConfiguration.AttributeInclusion = attributeInclusion2;
								flag4 = true;
							}
							if (mVConfiguration == null)
							{
								mVConfiguration = new MVConfiguration();
							}
							if (mAConfiguration.AddPropertyMapping("SPS-UserPrincipalName", "SPS-UserPrincipalName", objectClassFromProfileType3, objectClassFromProfileType4, mVConfiguration, PropertyMappingType.DirectMaping, null, dSML))
							{
								flag4 = true;
							}
						}
						bool flag6 = false;
						if (!userProfileConfigManager.m_UserProfileApplicationProxy.IsUsersOnlyILMImport)
						{
							if (mVConfiguration == null)
							{
								mVConfiguration = new MVConfiguration();
							}
							if (AddMOSSMAGroupPropertyMappingsAndJoinProfile(mAConfiguration, mVConfiguration, dSML))
							{
								flag4 = true;
								flag6 = true;
							}
						}
						else if (RemoveMOSSMAGroupPropertyMappingsAndJoinProfile(mAConfiguration))
						{
							flag4 = true;
						}
						if (flag6)
						{
							mVConfiguration.UpdateAttributeImportFlow();
							((ResourceManager)mVConfiguration).UpdateResource();
							mVConfiguration = null;
						}
					}
					if (flag4)
					{
						((ResourceManager)mAConfiguration).UpdateResource();
						ULS.SendTraceTag(129152u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpgradeMetaverseAndManagementAgent(): saved updates for {0}.", text);
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1731803500u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UpgradeMetaverseAndManagementAgent(): Failed to upgrade metaverse and Moss MA to current. Exception: {0}", ex.ToString());
				throw;
			}
		}
	}

	private static bool SetUseDnAsAnchor(LDIFXMAPrivateConfiguration privateConfig, string maName)
	{
		bool flag = false;
		if (privateConfig.ImportAnchorAttributes != null)
		{
			privateConfig.ImportAnchorAttributes = null;
			flag = true;
		}
		if (privateConfig.PerClassAnchorSettings != null)
		{
			IList<string> list = new List<string>(privateConfig.PerClassAnchorSettings.Keys);
			foreach (string item in list)
			{
				if (privateConfig.PerClassAnchorSettings[item] != null)
				{
					privateConfig.PerClassAnchorSettings[item] = null;
					flag = true;
				}
			}
		}
		if (flag)
		{
			ULS.SendTraceTag(1061406u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpgradeMetaverseAndManagementAgent(): fixing anchors for {0}.", maName);
		}
		return flag;
	}

	private static void EnsureMetaverseConfiguration()
	{
		MVConfiguration mVConfiguration = new MVConfiguration();
		DSML schema = mVConfiguration.Schema;
		List<DSMLObject> objectDefinitions = schema.ObjectDefinitions;
		if (objectDefinitions.Find((DSMLObject obj) => obj.Name.Equals("contact")) == null)
		{
			DSMLObject dSMLObject = new DSMLObject();
			dSMLObject.Name = "contact";
			dSMLObject.ID = dSMLObject.Name;
			objectDefinitions.Add(dSMLObject);
			schema.ObjectDefinitions = objectDefinitions;
			mVConfiguration.Schema = schema;
		}
		EnsureAttributeInMetaverse(mVConfiguration, "domain", "distinguishedName", DSMLSyntax.String, singleValued: true, indexible: true, required: false, indexed: true);
		EnsureAttributeInMetaverse(mVConfiguration, "domain", "type", DSMLSyntax.String, singleValued: true, indexible: true, required: false);
		EnsureAttributeInMetaverse(mVConfiguration, "group", "objectSid", DSMLSyntax.Binary, singleValued: true, indexible: false, required: false);
		EnsureAttributeInMetaverse(mVConfiguration, "group", "distinguishedName", DSMLSyntax.String, singleValued: true, indexible: true, required: false, indexed: true);
		EnsureAttributeInMetaverse(mVConfiguration, "group", "url", DSMLSyntax.String, singleValued: true, indexible: true, required: false);
		EnsureAttributeInMetaverse(mVConfiguration, "group", "groupType", DSMLSyntax.Integer, singleValued: true, indexible: false, required: false);
		EnsureAttributeInMetaverse(mVConfiguration, "person", "distinguishedName", DSMLSyntax.String, singleValued: true, indexible: true, required: false, indexed: true);
		EnsureAttributeInMetaverse(mVConfiguration, "contact", "displayName", DSMLSyntax.String, singleValued: true, indexible: false, required: false);
		EnsureAttributeInMetaverse(mVConfiguration, "contact", "distinguishedName", DSMLSyntax.String, singleValued: true, indexible: true, required: false, indexed: true);
		EnsureAttributeInMetaverse(mVConfiguration, "contact", "sAMAccountName", DSMLSyntax.String, singleValued: true, indexible: false, required: false);
		EnsureAttributeInMetaverse(mVConfiguration, "contact", "sourceObjectDN", DSMLSyntax.String, singleValued: true, indexible: false, required: false);
		EnsureAttributeInMetaverse(mVConfiguration, "person", "SPS-ObjectExists", DSMLSyntax.String, singleValued: true, indexible: false, required: false);
		EnsureAttributeInMetaverse(mVConfiguration, "contact", "SPS-ObjectExists", DSMLSyntax.String, singleValued: true, indexible: false, required: false);
		EnsureAttributeInMetaverse(mVConfiguration, "group", "SPS-ObjectExists", DSMLSyntax.String, singleValued: true, indexible: false, required: false);
		EnsureAttributeInMetaverse(mVConfiguration, "domain", "SPS-ObjectExists", DSMLSyntax.String, singleValued: true, indexible: false, required: false);
		if (mVConfiguration.RuleExtension == null || string.IsNullOrEmpty(mVConfiguration.RuleExtension.AssemblyName))
		{
			RuleExtensionSetting ruleExtensionSetting = new RuleExtensionSetting();
			ruleExtensionSetting.AssemblyName = "Microsoft.Office.Server.UserProfiles.MetaverseExtension.dll";
			ruleExtensionSetting.IsRuleExtensionEnabled = true;
			ruleExtensionSetting.IsProvisioningEnabled = true;
			ruleExtensionSetting.IsInSeperateProcess = false;
			mVConfiguration.RuleExtension = ruleExtensionSetting;
		}
		CreateCrossRefMVObjectType(mVConfiguration);
		((ResourceManager)mVConfiguration).UpdateResource();
	}

	private void CreateMossMa(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, string username, SecureString password)
	{
		string text = userProfileApplicationProxy.AppID.ToString();
		string value = CreateMossMAName();
		LDIFXMAConfiguration lDIFXMAConfiguration = new LDIFXMAConfiguration(fInSeperateProcess: false);
		try
		{
			((ResourceManager)lDIFXMAConfiguration)["DisplayName"].Value = value;
			lDIFXMAConfiguration.MaListName = (string)((ResourceManager)lDIFXMAConfiguration)["DisplayName"].Value;
			lDIFXMAConfiguration.ExtensibleMAPassword = SPSecureString.ToString(password);
			string text2 = "<dsml:dsml xmlns:dsml=\"http://www.dsml.org/DSML\" xmlns:ms-dsml=\"http://www.microsoft.com/MMS/DSML\"><dsml:directory-schema ms-dsml:no-objectclass-validation=\"true\"><dsml:class id=\"user\" type=\"structural\"><dsml:name>user</dsml:name><dsml:attribute ref=\"#SID\" required=\"true\" /><dsml:attribute ref=\"#SPS-DistinguishedName\" required=\"true\" /><dsml:attribute ref=\"#Manager\" required=\"false\" /><dsml:attribute ref=\"#ADGuid\" required=\"false\" /><dsml:attribute ref=\"#domain\" required=\"false\" /><dsml:attribute ref=\"#FirstName\" required=\"false\" /><dsml:attribute ref=\"#LastName\" required=\"false\" /><dsml:attribute ref=\"#PreferredName\" required=\"false\" /><dsml:attribute ref=\"#WorkPhone\" required=\"false\" /><dsml:attribute ref=\"#WorkEmail\" required=\"false\" /><dsml:attribute ref=\"#Office\" required=\"false\" /><dsml:attribute ref=\"#Title\" required=\"false\" /><dsml:attribute ref=\"#Department\" required=\"false\" /><dsml:attribute ref=\"#UserName\" required=\"true\" /><dsml:attribute ref=\"#PublicSiteRedirect\" required=\"false\" /><dsml:attribute ref=\"#SPS-MemberOf\" required=\"false\" /><dsml:attribute ref=\"#SPS-SipAddress\" required=\"false\" /><dsml:attribute ref=\"#SPS-SourceObjectDN\" required=\"false\" /><dsml:attribute ref=\"#SPS-ClaimProviderID\" required=\"false\" /><dsml:attribute ref=\"#SPS-ClaimProviderType\" required=\"false\" /><dsml:attribute ref=\"#SPS-PhoneticDisplayName\" required=\"false\" /><dsml:attribute ref=\"#SPS-PhoneticFirstName\" required=\"false\" /><dsml:attribute ref=\"#SPS-PhoneticLastName\" required=\"false\" /><dsml:attribute ref=\"#SPS-DisplayOrder\" required=\"false\" /><dsml:attribute ref=\"#SPS-JobTitle\" required=\"false\" /><dsml:attribute ref=\"#SPS-ClaimID\" required=\"false\" /><dsml:attribute ref=\"#SPS-UserPrincipalName\" required=\"false\" /><dsml:attribute ref=\"#SPS-Department\" required=\"false\" /></dsml:class><dsml:class id=\"group\" type=\"structural\"><dsml:name>group</dsml:name><dsml:attribute ref=\"#domain\" required=\"false\" /><dsml:attribute ref=\"#SID\" required=\"true\" /><dsml:attribute ref=\"#SourceReference\" required=\"true\" /><dsml:attribute ref=\"#Description\" required=\"false\" /><dsml:attribute ref=\"#MailNickName\" required=\"false\" /><dsml:attribute ref=\"#Url\" required=\"false\" /><dsml:attribute ref=\"#PreferredName\" required=\"false\" /><dsml:attribute ref=\"#Member\" required=\"false\" /><dsml:attribute ref=\"#GroupType\" required=\"false\" /></dsml:class><dsml:class id=\"contact\" type=\"structural\"><dsml:name>contact</dsml:name><dsml:attribute ref=\"#SPS-DistinguishedName\" required=\"true\" /><dsml:attribute ref=\"#domain\" required=\"false\" /><dsml:attribute ref=\"#PreferredName\" required=\"false\" /><dsml:attribute ref=\"#SPS-SourceObjectDN\" required=\"false\" /><dsml:attribute ref=\"#UserName\" required=\"false\" /></dsml:class><dsml:attribute-type id=\"SPS-DistinguishedName\" single-value=\"true\"><dsml:name>SPS-DistinguishedName</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"PreferredName\" single-value=\"true\" ms-dsml:immutable=\"true\"><dsml:name>PreferredName</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"SPS-SourceObjectDN\" single-value=\"true\"><dsml:name>SPS-SourceObjectDN</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"SID\" single-value=\"true\"><dsml:name>SID</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.5</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"Manager\" single-value=\"true\"><dsml:name>Manager</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.12</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"domain\" single-value=\"true\"><dsml:name>domain</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"ADGuid\" single-value=\"true\"><dsml:name>ADGuid</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.5</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"FirstName\" single-value=\"true\"><dsml:name>FirstName</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"LastName\" single-value=\"true\"><dsml:name>LastName</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"WorkPhone\" single-value=\"true\"><dsml:name>WorkPhone</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"WorkEmail\" single-value=\"true\"><dsml:name>WorkEmail</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"Office\" single-value=\"true\"><dsml:name>Office</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"Title\" single-value=\"true\"><dsml:name>Title</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"Department\" single-value=\"true\"><dsml:name>Department</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"UserName\" single-value=\"true\"><dsml:name>UserName</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"PublicSiteRedirect\" single-value=\"true\"><dsml:name>PublicSiteRedirect</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"SPS-MemberOf\" single-value=\"false\"><dsml:name>SPS-MemberOf</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"SPS-SipAddress\" single-value=\"true\"><dsml:name>SPS-SipAddress</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"Description\" single-value=\"true\"><dsml:name>Description</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"MailNickName\" single-value=\"true\"><dsml:name>MailNickName</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"SourceReference\" single-value=\"true\"><dsml:name>SourceReference</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"Url\" single-value=\"true\"><dsml:name>Url</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"Member\" single-value=\"false\"><dsml:name>Member</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.12</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"GroupType\" single-value=\"true\"><dsml:name>GroupType</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.27</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"SPS-ClaimProviderID\" single-value=\"true\"><dsml:name>SPS-ClaimProviderID</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"SPS-ClaimProviderType\" single-value=\"true\"><dsml:name>SPS-ClaimProviderType</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"SPS-PhoneticDisplayName\" single-value=\"true\"><dsml:name>SPS-PhoneticDisplayName</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"SPS-PhoneticFirstName\" single-value=\"true\"><dsml:name>SPS-PhoneticFirstName</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"SPS-PhoneticLastName\" single-value=\"true\"><dsml:name>SPS-PhoneticLastName</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"SPS-DisplayOrder\" single-value=\"true\"><dsml:name>SPS-DisplayOrder</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.27</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"SPS-JobTitle\" single-value=\"true\"><dsml:name>SPS-JobTitle</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"SPS-ClaimID\" single-value=\"true\"><dsml:name>SPS-ClaimID</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"SPS-UserPrincipalName\" single-value=\"true\"><dsml:name>SPS-UserPrincipalName</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type><dsml:attribute-type id=\"SPS-Department\" single-value=\"true\"><dsml:name>SPS-Department</dsml:name><dsml:syntax>1.3.6.1.4.1.1466.115.121.1.15</dsml:syntax></dsml:attribute-type></dsml:directory-schema></dsml:dsml>";
			((ResourceManager)lDIFXMAConfiguration)["SyncConfig-schema"].Value = text2;
			List<MAPartition> list = new List<MAPartition>();
			MAPartition mAPartition = new MAPartition();
			mAPartition.Name = "default";
			mAPartition.Selected = true;
			mAPartition.FilterObjectClasses.Add("user");
			mAPartition.FilterObjectClasses.Add("group");
			mAPartition.FilterObjectClasses.Add("contact");
			mAPartition.ID = Guid.NewGuid();
			list.Add(mAPartition);
			lDIFXMAConfiguration.MaPartitionData = list;
			DSML dSML = DSML.Deserialize(text2);
			LDIFXMAPrivateConfiguration lDIFXMAPrivateConfiguration = (lDIFXMAConfiguration.LDIFXConfiguration = CreateExtensibleMaPrivateConfiguration(userProfileApplicationProxy, dSML, username, mAPartition.ID));
			((ResourceManager)lDIFXMAConfiguration)["SyncConfig-schema"].Value = DSML.Serialize(dSML);
			lDIFXMAConfiguration.RuleExtension = CreateMossRuleExtensionSettings();
			List<string> list2 = new List<string>();
			foreach (ObjectAttributeDefinition objectAttributeDefinition in lDIFXMAPrivateConfiguration.ObjectAttributeDefinitionList)
			{
				list2.Add(objectAttributeDefinition.AttributeName);
			}
			lDIFXMAConfiguration.AttributeInclusion = list2;
			UniqueIdentifier val = ((ResourceManager)lDIFXMAConfiguration).CreateResource();
			lDIFXMAConfiguration = new LDIFXMAConfiguration(val.GetGuid());
			CreateMossRunProfiles(lDIFXMAConfiguration, mAPartition.ID);
			lDIFXMAConfiguration = new LDIFXMAConfiguration(val.GetGuid());
			MVConfiguration mVConfiguration = new MVConfiguration();
			List<string> attributeInclusion = lDIFXMAConfiguration.AttributeInclusion;
			ProfileTypePropertyManager profileTypeProperties = ProfilePropertyManager.GetProfileTypeProperties(ProfileType.User);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("SPS-DistinguishedName"), "distinguishedName", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("SID"), "objectSid", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("Manager"), "manager", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("ADGuid"), "objectGuid", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("SPS-UserPrincipalName"), "SPS-UserPrincipalName", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			AddDisplayNameMapping(lDIFXMAConfiguration, mVConfiguration, "user", "person", dSML);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("FirstName"), "givenName", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("LastName"), "sn", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("WorkPhone"), "telephoneNumber", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("WorkEmail"), "mail", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("Office"), "physicalDeliveryOfficeName", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("Title"), "title", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("Department"), "department", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("UserName"), "sAMAccountName", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("PublicSiteRedirect"), "wWWHomePage", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("SPS-SipAddress"), "SPS-SipAddress", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("SPS-SourceObjectDN"), "msDS-SourceObjectDN", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("SPS-ClaimProviderID"), "SPS-ClaimProviderID", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("SPS-ClaimProviderType"), "SPS-ClaimProviderType", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("SPS-PhoneticDisplayName"), "SPS-PhoneticDisplayName", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("SPS-PhoneticFirstName"), "SPS-PhoneticFirstName", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("SPS-PhoneticLastName"), "SPS-PhoneticLastName", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("SPS-DisplayOrder"), "SPS-DisplayOrder", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("SPS-JobTitle"), "title", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("SPS-ClaimID"), "SPS-ClaimID", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			CreateAttributeMapping(mVConfiguration, lDIFXMAConfiguration, attributeInclusion, profileTypeProperties.GetPropertyByName("SPS-Department"), "department", usePropertyNameAsCDAttributeName: true, import: true, export: false, isLDAP: false, dSML);
			lDIFXMAConfiguration.AddPropertyMapping("SPS-SourceObjectDN", "sourceObjectDN", "contact", "contact", mVConfiguration, dSML);
			AddDisplayNameMapping(lDIFXMAConfiguration, mVConfiguration, "contact", "contact", dSML);
			lDIFXMAConfiguration.AddPropertyMapping("UserName", "sAMAccountName", "contact", "contact", mVConfiguration, dSML);
			lDIFXMAConfiguration.AddPropertyMapping("SPS-DistinguishedName", "distinguishedName", "contact", "contact", mVConfiguration, dSML);
			lDIFXMAConfiguration.AddPropertyMapping("SourceReference", "distinguishedName", "group", "group", mVConfiguration, dSML);
			AddDomainPropertyMappings(lDIFXMAConfiguration, mVConfiguration, dSML);
			lDIFXMAConfiguration.AttributeInclusion = attributeInclusion;
			lDIFXMAConfiguration.AddProjection("user", "person", fScripted: false);
			lDIFXMAConfiguration.AddProjection("group", "group", fScripted: false);
			lDIFXMAConfiguration.AddProjection("contact", "contact", fScripted: false);
			if (!userProfileApplicationProxy.IsUsersOnlyILMImport)
			{
				AddMOSSMAGroupPropertyMappingsAndJoinProfile(lDIFXMAConfiguration, mVConfiguration, dSML);
			}
			lDIFXMAConfiguration.UpdateConfigParameters();
			mVConfiguration.UpdateAttributeImportFlow();
			((ResourceManager)mVConfiguration).UpdateResource();
			((ResourceManager)lDIFXMAConfiguration).UpdateResource();
			try
			{
				string[] files = System.IO.Directory.GetFiles(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), string.Format(CultureInfo.InvariantCulture, "ConfirmingImport{0}*.ldif", new object[1] { text }));
				string[] array = files;
				foreach (string path in array)
				{
					File.Delete(path);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(129154u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Failed to delete stale confirming imports. Exception: {0}.", ex);
			}
		}
		catch
		{
			if (lDIFXMAConfiguration != null)
			{
				((ResourceManager)lDIFXMAConfiguration).DeleteResource();
				lDIFXMAConfiguration = null;
			}
			throw;
		}
	}

	private static RuleExtensionSetting CreateMossRuleExtensionSettings()
	{
		RuleExtensionSetting ruleExtensionSetting = new RuleExtensionSetting();
		ruleExtensionSetting.AssemblyName = "Microsoft.Office.Server.UserProfiles.ManagementAgent.dll";
		ruleExtensionSetting.IsRuleExtensionEnabled = true;
		ruleExtensionSetting.IsProvisioningEnabled = false;
		ruleExtensionSetting.IsInSeperateProcess = false;
		return ruleExtensionSetting;
	}

	private static void AddDomainPropertyMappings(MAConfiguration maConfiguration, MVConfiguration mvConfiguration, DSML maDSML)
	{
		AddDomainPropertyMapping(maConfiguration, mvConfiguration, "user", "person", maDSML);
		AddDomainPropertyMapping(maConfiguration, mvConfiguration, "group", "group", maDSML);
		AddDomainPropertyMapping(maConfiguration, mvConfiguration, "contact", "contact", maDSML);
	}

	private static void AddDomainPropertyMapping(MAConfiguration maConfiguration, MVConfiguration mvConfiguration, string cdType, string mvType, DSML maDSML)
	{
		maConfiguration.AddPropertyMapping("domain", "distinguishedName", cdType, mvType, mvConfiguration, PropertyMappingType.ScriptedMapping, "GetDomain:distinguishedName,domain", maDSML);
	}

	private static bool AddDisplayNameMapping(MAConfiguration maConfiguration, MVConfiguration mvConfiguration, string cdType, string mvType, DSML maDSML)
	{
		return maConfiguration.AddPropertyMapping("PreferredName", new string[2] { "displayName", "distinguishedName" }, cdType, mvType, mvConfiguration, PropertyMappingType.ScriptedMapping, "GetDisplayName:displayName,PreferredName", maDSML);
	}

	internal static void AddMOSSMAGroupPropertyMappingsAndJoinProfile(UniqueIdentifier uid)
	{
		LDIFXMAConfiguration lDIFXMAConfiguration = new LDIFXMAConfiguration(uid.GetGuid());
		MVConfiguration mVConfiguration = new MVConfiguration();
		DSML maDSML = DSML.Deserialize(lDIFXMAConfiguration.Schema);
		if (AddMOSSMAGroupPropertyMappingsAndJoinProfile(lDIFXMAConfiguration, mVConfiguration, maDSML))
		{
			lDIFXMAConfiguration.UpdateConfigParameters();
			mVConfiguration.UpdateAttributeImportFlow();
			((ResourceManager)mVConfiguration).UpdateResource();
			((ResourceManager)lDIFXMAConfiguration).UpdateResource();
		}
	}

	private static bool AddMOSSMAGroupPropertyMappingsAndJoinProfile(MAConfiguration maConfiguration, MVConfiguration mvConfiguration, DSML maDSML)
	{
		bool result = false;
		if (maConfiguration.AddPropertyMapping("SourceReference", "distinguishedName", "group", "group", mvConfiguration))
		{
			result = true;
		}
		if (maConfiguration.AddPropertyMapping("SID", "objectSid", "group", "group", mvConfiguration, maDSML))
		{
			result = true;
		}
		if (AddDisplayNameMapping(maConfiguration, mvConfiguration, "group", "group", maDSML))
		{
			result = true;
		}
		if (maConfiguration.AddPropertyMapping("Description", "description", "group", "group", mvConfiguration, maDSML))
		{
			result = true;
		}
		if (maConfiguration.AddPropertyMapping("Url", "url", "group", "group", mvConfiguration, maDSML))
		{
			result = true;
		}
		if (maConfiguration.AddPropertyMapping("Member", "member", "group", "group", mvConfiguration, maDSML))
		{
			result = true;
		}
		if (maConfiguration.AddPropertyMapping("GroupType", "groupType", "group", "group", mvConfiguration, maDSML))
		{
			result = true;
		}
		if (maConfiguration.AddPropertyMapping("MailNickName", "mail", "group", "group", mvConfiguration, maDSML))
		{
			result = true;
		}
		return result;
	}

	internal static void RemoveMOSSMAGroupPropertyMappingsAndJoinProfile(UniqueIdentifier uid)
	{
		LDIFXMAConfiguration lDIFXMAConfiguration = new LDIFXMAConfiguration(uid.GetGuid());
		if (RemoveMOSSMAGroupPropertyMappingsAndJoinProfile((MAConfiguration)lDIFXMAConfiguration))
		{
			lDIFXMAConfiguration.UpdateConfigParameters();
			((ResourceManager)lDIFXMAConfiguration).UpdateResource();
		}
	}

	internal static bool RemoveMOSSMAGroupPropertyMappingsAndJoinProfile(MAConfiguration maConfiguration)
	{
		bool result = false;
		if (maConfiguration.RemovePropertyMapping("SourceReference", "distinguishedName", "group", "group"))
		{
			result = true;
		}
		if (maConfiguration.RemovePropertyMapping("SID", "group"))
		{
			result = true;
		}
		if (maConfiguration.RemovePropertyMapping("PreferredName", "group"))
		{
			result = true;
		}
		if (maConfiguration.RemovePropertyMapping("Description", "group"))
		{
			result = true;
		}
		if (maConfiguration.RemovePropertyMapping("Url", "group"))
		{
			result = true;
		}
		if (maConfiguration.RemovePropertyMapping("Member", "group"))
		{
			result = true;
		}
		if (maConfiguration.RemovePropertyMapping("GroupType", "group"))
		{
			result = true;
		}
		if (maConfiguration.RemovePropertyMapping("MailNickName", "group"))
		{
			result = true;
		}
		return result;
	}

	private LDIFXMAPrivateConfiguration CreateExtensibleMaPrivateConfiguration(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, DSML dsml, string userName, Guid partitionID)
	{
		string text = CreateImportExportServiceUri(userProfileApplicationProxy);
		if (string.IsNullOrEmpty(text))
		{
			return null;
		}
		LDIFXMAPrivateConfiguration lDIFXMAPrivateConfiguration = new LDIFXMAPrivateConfiguration();
		lDIFXMAPrivateConfiguration.ExtensionFileName = "Microsoft.Office.Server.UserProfiles.ManagementAgent.dll";
		lDIFXMAPrivateConfiguration.ExportMode = LDIFXMAPrivateConfiguration.ExportModeType.CallBased;
		lDIFXMAPrivateConfiguration.ExportEnabled = true;
		lDIFXMAPrivateConfiguration.ImportEnabled = true;
		lDIFXMAPrivateConfiguration.ConnectionString = text;
		lDIFXMAPrivateConfiguration.ConnectionUser = userName;
		lDIFXMAPrivateConfiguration.DSMLCodePage = "65001";
		Dictionary<string, IList<string>> dictionary = new Dictionary<string, IList<string>>();
		dictionary.Add("user", null);
		dictionary.Add("group", null);
		dictionary.Add("contact", null);
		lDIFXMAPrivateConfiguration.PerClassAnchorSettings = dictionary;
		List<LDIFPrimaryClassMapping> list = new List<LDIFPrimaryClassMapping>();
		LDIFPrimaryClassMapping lDIFPrimaryClassMapping = new LDIFPrimaryClassMapping();
		lDIFPrimaryClassMapping.PrimaryClass = "user";
		lDIFPrimaryClassMapping.ObjectClassValue = "user";
		list.Add(lDIFPrimaryClassMapping);
		lDIFPrimaryClassMapping = new LDIFPrimaryClassMapping();
		lDIFPrimaryClassMapping.PrimaryClass = "group";
		lDIFPrimaryClassMapping.ObjectClassValue = "group";
		list.Add(lDIFPrimaryClassMapping);
		lDIFPrimaryClassMapping = new LDIFPrimaryClassMapping();
		lDIFPrimaryClassMapping.PrimaryClass = "contact";
		lDIFPrimaryClassMapping.ObjectClassValue = "contact";
		list.Add(lDIFPrimaryClassMapping);
		lDIFXMAPrivateConfiguration.PrimaryClassMappings = list;
		lDIFXMAPrivateConfiguration.ObjectClassDefinitionList = new List<ObjectClassDefinition>();
		lDIFXMAPrivateConfiguration.ObjectAttributeDefinitionList = new List<ObjectAttributeDefinition>();
		ObjectClassDefinition objectClassDefinition = new ObjectClassDefinition("user");
		ObjectClassDefinition objectClassDefinition2 = new ObjectClassDefinition("group");
		ObjectClassDefinition objectClassDefinition3 = new ObjectClassDefinition("contact");
		lDIFXMAPrivateConfiguration.ObjectClassDefinitionList.Add(objectClassDefinition);
		lDIFXMAPrivateConfiguration.ObjectClassDefinitionList.Add(objectClassDefinition2);
		lDIFXMAPrivateConfiguration.ObjectClassDefinitionList.Add(objectClassDefinition3);
		objectClassDefinition3.AttributeList.Add("domain", value: false);
		lDIFXMAPrivateConfiguration.ObjectAttributeDefinitionList.Add(new ObjectAttributeDefinition("domain", multival: false));
		objectClassDefinition3.AttributeList.Add("SPS-DistinguishedName", value: true);
		objectClassDefinition3.AttributeList.Add("PreferredName", value: false);
		objectClassDefinition3.AttributeList.Add("SPS-SourceObjectDN", value: false);
		objectClassDefinition3.AttributeList.Add("UserName", value: true);
		lDIFXMAPrivateConfiguration.ObjectAttributeDefinitionList.Add(new ObjectAttributeDefinition("SPS-DistinguishedName", multival: false));
		lDIFXMAPrivateConfiguration.ObjectAttributeDefinitionList.Add(new ObjectAttributeDefinition("PreferredName", multival: false));
		lDIFXMAPrivateConfiguration.ObjectAttributeDefinitionList.Add(new ObjectAttributeDefinition("SPS-SourceObjectDN", multival: false));
		lDIFXMAPrivateConfiguration.ObjectAttributeDefinitionList.Add(new ObjectAttributeDefinition("UserName", multival: false));
		objectClassDefinition.AttributeList.Add("domain", value: false);
		EnsureAttributeInDSML(dsml, "domain", DSMLSyntax.String, singleValued: true, indexible: false, indexed: false);
		ProfileTypePropertyManager profileTypeProperties = ProfilePropertyManager.GetProfileTypeProperties(ProfileType.User);
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("SPS-DistinguishedName"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("SID"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("AccountName"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("Manager"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("UserProfile_GUID"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("ADGuid"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("FirstName"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("LastName"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("PreferredName"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("WorkPhone"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("WorkEmail"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("Office"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("Title"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("Department"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("UserName"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("PublicSiteRedirect"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("SPS-MemberOf"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("SPS-SipAddress"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("SPS-SourceObjectDN"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("SPS-ClaimProviderID"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("SPS-ClaimProviderType"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("SPS-PhoneticDisplayName"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("SPS-PhoneticFirstName"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("SPS-PhoneticLastName"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("SPS-DisplayOrder"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("SPS-JobTitle"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("SPS-ClaimID"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("SPS-UserPrincipalName"));
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, profileTypeProperties.GetPropertyByName("SPS-Department"));
		objectClassDefinition2.AttributeList.Add("domain", value: false);
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, objectClassDefinition2, "SourceReference", DSMLSyntax.String, isRequired: true, isIndexable: false, isMultiValue: false);
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, objectClassDefinition2, "SID", DSMLSyntax.Binary, isRequired: true, isIndexable: false, isMultiValue: false);
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, objectClassDefinition2, "PreferredName", DSMLSyntax.String, isRequired: false, isIndexable: false, isMultiValue: false);
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, objectClassDefinition2, "Description", DSMLSyntax.String, isRequired: false, isIndexable: false, isMultiValue: false);
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, objectClassDefinition2, "Url", DSMLSyntax.String, isRequired: false, isIndexable: false, isMultiValue: false);
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, objectClassDefinition2, "Member", DSMLSyntax.DN, isRequired: false, isIndexable: false, isMultiValue: true);
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, objectClassDefinition2, "GroupType", DSMLSyntax.Integer, isRequired: false, isIndexable: false, isMultiValue: false);
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, objectClassDefinition2, "MailNickName", DSMLSyntax.String, isRequired: false, isIndexable: false, isMultiValue: false);
		EnsureAttributeInMAConfiguration(dsml, lDIFXMAPrivateConfiguration, objectClassDefinition2, "SPS-DistinguishedName", DSMLSyntax.String, isRequired: false, isIndexable: false, isMultiValue: false);
		Dictionary<string, string> dictionary2 = new Dictionary<string, string>();
		dictionary2.Add("PageSize", "50");
		dictionary2.Add("PictureUrls", "PictureURL,SPS-LogoURL");
		dictionary2.Add("ConfirmingImportKeepTime", "7");
		lDIFXMAPrivateConfiguration.ParameterAttributes = dictionary2;
		lDIFXMAPrivateConfiguration.DefaultMAPartitionGUID = partitionID;
		return lDIFXMAPrivateConfiguration;
	}

	private static bool IsProfilePropertyIndexable(ProfileTypeProperty property)
	{
		bool result = false;
		switch (property.Name)
		{
		case "ADGuid":
		case "SID":
		case "SPS-DistinguishedName":
			result = true;
			break;
		}
		return result;
	}

	private static bool IsProfilePropertyRequired(ProfileTypeProperty property)
	{
		bool result = false;
		if (property.ProfileType == ProfileType.User && (property.Name.Equals("AccountName", StringComparison.OrdinalIgnoreCase) || property.Name.Equals("SID", StringComparison.OrdinalIgnoreCase) || property.Name.Equals("SPS-DistinguishedName", StringComparison.OrdinalIgnoreCase) || property.Name.Equals("UserName", StringComparison.OrdinalIgnoreCase)))
		{
			result = true;
		}
		if (property.ProfileType == ProfileType.Group && property.Name.Equals("SPS-DistinguishedName", StringComparison.OrdinalIgnoreCase))
		{
			result = true;
		}
		if (property.ProfileType == ProfileType.Organization && (property.Name.Equals("PreferredName", StringComparison.OrdinalIgnoreCase) || property.Name.Equals("UserProfile_GUID", StringComparison.OrdinalIgnoreCase)))
		{
			result = true;
		}
		return result;
	}

	internal static void EnsureAttributeInMAConfiguration(DSML dsml, LDIFXMAPrivateConfiguration privateConfig, ProfileTypeProperty property)
	{
		ObjectClassDefinition objectClassDefinition = null;
		foreach (ObjectClassDefinition objectClassDefinition2 in privateConfig.ObjectClassDefinitionList)
		{
			if ((objectClassDefinition2.Cd_Name == "user" && property.ProfileType == ProfileType.User) || (objectClassDefinition2.Cd_Name == "group" && property.ProfileType == ProfileType.Group) || (objectClassDefinition2.Cd_Name == "organization" && property.ProfileType == ProfileType.Organization))
			{
				objectClassDefinition = objectClassDefinition2;
				break;
			}
		}
		bool value = IsProfilePropertyRequired(property);
		objectClassDefinition.AttributeList.Add(property.Name, value);
		if (privateConfig.ObjectAttributeDefinitionList.TrueForAll((ObjectAttributeDefinition oad) => !oad.AttributeName.Equals(property.Name, StringComparison.OrdinalIgnoreCase)))
		{
			ObjectAttributeDefinition item = new ObjectAttributeDefinition(property.Name, property.CoreProperty.IsMultivalued, GetDsmlSyntaxFromProfileProperty(property));
			privateConfig.ObjectAttributeDefinitionList.Add(item);
		}
		EnsureAttributeInDSML(dsml, property.Name, GetDsmlSyntaxFromProfileProperty(property), !property.CoreProperty.IsMultivalued, IsProfilePropertyIndexable(property), indexed: false);
	}

	internal static void EnsureAttributeInMAConfiguration(DSML dsml, LDIFXMAPrivateConfiguration privateConfig, ObjectClassDefinition ocdToMap, string propertyName, DSMLSyntax dsmlSyntax, bool isRequired, bool isIndexable, bool isMultiValue)
	{
		ocdToMap.AttributeList.Add(propertyName, isRequired);
		if (privateConfig.ObjectAttributeDefinitionList.TrueForAll((ObjectAttributeDefinition oad) => !oad.AttributeName.Equals(propertyName, StringComparison.OrdinalIgnoreCase)))
		{
			ObjectAttributeDefinition item = new ObjectAttributeDefinition(propertyName, isMultiValue, dsmlSyntax);
			privateConfig.ObjectAttributeDefinitionList.Add(item);
		}
		EnsureAttributeInDSML(dsml, propertyName, dsmlSyntax, !isMultiValue, isIndexable, indexed: false);
	}

	/// <param name="str"></param>
	public static string EnsureHashPrefix(string str)
	{
		if (str == null)
		{
			throw new ArgumentNullException("str");
		}
		if (!str.StartsWith("#", StringComparison.Ordinal))
		{
			return "#" + str;
		}
		return str;
	}

	/// <param name="property"></param>
	public static DSMLSyntax GetDsmlSyntaxFromProfileProperty(ProfileTypeProperty property)
	{
		if (property == null)
		{
			return DSMLSyntax.String;
		}
		PropertyDataType pdt = property.CoreProperty.DataTypes[property.CoreProperty.Type];
		return GetDsmlSyntaxFromProfilePropertyDataType(pdt, property.Name);
	}

	/// <param name="pdt"></param>
	/// <param name="propertyName"></param>
	public static DSMLSyntax GetDsmlSyntaxFromProfilePropertyDataType(PropertyDataType pdt, string propertyName)
	{
		if (!string.IsNullOrEmpty(propertyName))
		{
			if (pdt.IsPerson && !propertyName.Equals("AccountName", StringComparison.OrdinalIgnoreCase))
			{
				return DSMLSyntax.DN;
			}
			if (propertyName.Equals("PictureURL") || propertyName.Equals("SPS-LogoURL"))
			{
				return DSMLSyntax.OctetString;
			}
		}
		else if (pdt.IsPerson)
		{
			return DSMLSyntax.DN;
		}
		switch (pdt.SqlType.ToUpperInvariant())
		{
		case "NVARCHAR":
			return DSMLSyntax.String;
		case "NTEXT":
			return DSMLSyntax.NumericString;
		case "SMALLDATETIME":
		case "DATETIME":
			return DSMLSyntax.Date;
		case "BIT":
			return DSMLSyntax.Boolean;
		case "INT":
			return DSMLSyntax.Integer;
		case "BIGINT":
			return DSMLSyntax.LargeInteger;
		case "FLOAT":
			return DSMLSyntax.String;
		default:
			return DSMLSyntax.Binary;
		}
	}

	/// <param name="pdt"></param>
	/// <param name="propertyName"></param>
	public static List<DSMLSyntax> GetSupportedDsmlSyntaxesFromProfilePropertyDataType(PropertyDataType pdt, string propertyName)
	{
		List<DSMLSyntax> list = new List<DSMLSyntax>();
		if (!string.IsNullOrEmpty(propertyName))
		{
			if (pdt.IsPerson && !propertyName.Equals("AccountName", StringComparison.OrdinalIgnoreCase))
			{
				list.Add(DSMLSyntax.DN);
				return list;
			}
			if (propertyName.Equals("PictureURL") || propertyName.Equals("SPS-LogoURL"))
			{
				list.Add(DSMLSyntax.OctetString);
				return list;
			}
		}
		else if (pdt.IsPerson)
		{
			list.Add(DSMLSyntax.DN);
			return list;
		}
		switch (pdt.SqlType.ToUpperInvariant())
		{
		case "NVARCHAR":
			list.Add(DSMLSyntax.String);
			list.Add(DSMLSyntax.CaseIgnoreString);
			list.Add(DSMLSyntax.IA5String);
			list.Add(DSMLSyntax.NumericString);
			list.Add(DSMLSyntax.PrintableString);
			list.Add(DSMLSyntax.CaseExactString);
			break;
		case "NTEXT":
			list.Add(DSMLSyntax.NumericString);
			break;
		case "SMALLDATETIME":
		case "DATETIME":
			list.Add(DSMLSyntax.Date);
			list.Add(DSMLSyntax.UTCTime);
			break;
		case "BIT":
			list.Add(DSMLSyntax.Boolean);
			break;
		case "INT":
			list.Add(DSMLSyntax.Integer);
			break;
		case "BIGINT":
			list.Add(DSMLSyntax.Integer);
			list.Add(DSMLSyntax.LargeInteger);
			break;
		case "FLOAT":
			list.Add(DSMLSyntax.String);
			break;
		default:
			list.Add(DSMLSyntax.OctetString);
			break;
		}
		return list;
	}

	private static bool EnsureAttributeInMetaverse(MVConfiguration mvConfiguration, string mvObjectClass, string attributeName, DSMLSyntax syntax, bool singleValued, bool indexible, bool required)
	{
		return EnsureAttributeInMetaverse(mvConfiguration, mvObjectClass, attributeName, syntax, singleValued, indexible, required, indexed: false);
	}

	private static bool EnsureAttributeInMetaverse(MVConfiguration mvConfiguration, string mvObjectClass, string attributeName, DSMLSyntax syntax, bool singleValued, bool indexible, bool required, bool indexed)
	{
		DSML schema = mvConfiguration.Schema;
		bool flag = EnsureAttributeInDSML(schema, attributeName, syntax, singleValued, indexible, indexed);
		DSMLObject dSMLObject = schema.FindObjectDefinition(mvObjectClass);
		if (dSMLObject == null)
		{
			throw new InvalidOperationException("cannot find MV class");
		}
		Dictionary<string, bool> attributes = dSMLObject.Attributes;
		if (!attributes.ContainsKey(EnsureHashPrefix(attributeName)))
		{
			attributes.Add(EnsureHashPrefix(attributeName), required);
			flag = true;
		}
		if (flag)
		{
			mvConfiguration.Schema = schema;
		}
		return flag;
	}

	private static bool EnsureAttributeInDSML(DSML dsml, string attributeName, DSMLSyntax syntax, bool singleValued, bool indexible, bool indexed)
	{
		List<DSMLAttribute> attributeDefinitions = dsml.AttributeDefinitions;
		DSMLAttribute dSMLAttribute = dsml.FindAttributeDefinition(attributeName);
		if (dSMLAttribute == null)
		{
			dSMLAttribute = new DSMLAttribute();
			dSMLAttribute.Name = attributeName;
			dSMLAttribute.ID = attributeName;
			dSMLAttribute.Indexible = indexible;
			dSMLAttribute.SingleValued = singleValued;
			dSMLAttribute.Syntax = syntax;
			dSMLAttribute.Indexed = indexed;
			attributeDefinitions.Add(dSMLAttribute);
			return true;
		}
		if (dSMLAttribute.Syntax != syntax)
		{
			throw new ArgumentException("syntax");
		}
		if (dSMLAttribute.SingleValued != singleValued)
		{
			throw new ArgumentException("singleValued");
		}
		return false;
	}

	internal static void EnsureAttributesInInclusionList(MAConfiguration maConfiguration, List<string> attributes)
	{
		if (maConfiguration == null)
		{
			return;
		}
		MAConfiguration mAConfiguration = new MAConfiguration(((ResourceManager)maConfiguration).ResourceIdentifier);
		bool flag = false;
		List<string> attributeInclusion = mAConfiguration.AttributeInclusion;
		foreach (string attribute in attributes)
		{
			if (!attributeInclusion.Contains(attribute))
			{
				attributeInclusion.Add(attribute);
				flag = true;
			}
		}
		if (flag)
		{
			mAConfiguration.AttributeInclusion = attributeInclusion;
			((ResourceManager)mAConfiguration).UpdateResource();
		}
	}

	internal static bool CreateAttributeMapping(MVConfiguration mvConfiguration, MAConfiguration maConfiguration, List<string> attributeInclusion, ProfileTypeProperty property, string attributeName, bool usePropertyNameAsCDAttributeName, bool import, bool export, bool isLDAP, DSML maDSML)
	{
		if (maDSML == null)
		{
			throw new ArgumentException(" Target MA DSML Schema not found ");
		}
		return CreateAttributeMapping(mvConfiguration, maConfiguration, attributeInclusion, property, attributeName, attributeName, usePropertyNameAsCDAttributeName, import, export, isLDAP, isOOB: false, maDSML);
	}

	internal static bool CreateAttributeMapping(MVConfiguration mvConfiguration, MAConfiguration maConfiguration, List<string> attributeInclusion, ProfileTypeProperty property, string attributeName, bool usePropertyNameAsCDAttributeName, bool import, bool export, bool isLDAP, bool isOOB, DSML maDSML)
	{
		if (maDSML == null)
		{
			throw new ArgumentException(" Target MA DSML Schema not found ");
		}
		return CreateAttributeMapping(mvConfiguration, maConfiguration, attributeInclusion, property, attributeName, attributeName, usePropertyNameAsCDAttributeName, import, export, isLDAP, isOOB, maDSML);
	}

	internal static bool CreateAttributeMapping(MVConfiguration mvConfiguration, MAConfiguration maConfiguration, List<string> attributeInclusion, ProfileTypeProperty property, string attributeName, string cdAttributeName, bool usePropertyNameAsCDAttributeName, bool import, bool export, bool isLDAP, DSML maDSML)
	{
		if (maDSML == null)
		{
			throw new ArgumentException(" Target MA DSML Schema not found ");
		}
		return CreateAttributeMapping(mvConfiguration, maConfiguration, attributeInclusion, property, attributeName, cdAttributeName, usePropertyNameAsCDAttributeName, import, export, isLDAP, isOOB: false, maDSML);
	}

	internal static bool CreateAttributeMapping(MVConfiguration mvConfiguration, MAConfiguration maConfiguration, List<string> attributeInclusion, ProfileTypeProperty property, string attributeName, string cdAttributeName, bool usePropertyNameAsCDAttributeName, bool import, bool export, bool isLDAP, bool isOOB, DSML maDSML)
	{
		bool flag = true;
		bool flag2 = GetDsmlSyntaxFromProfileProperty(property) == DSMLSyntax.DN;
		bool result = false;
		DSMLAttribute dSMLAttribute = null;
		if (usePropertyNameAsCDAttributeName)
		{
			cdAttributeName = property.Name;
		}
		if (usePropertyNameAsCDAttributeName)
		{
			EnsureAttributeInMetaverse(mvConfiguration, GetObjectClassFromProfileType(property.ProfileType, inMetaverse: true, maConfiguration), attributeName, GetDsmlSyntaxFromProfileProperty(property), !property.CoreProperty.IsMultivalued, IsProfilePropertyIndexable(property), IsProfilePropertyRequired(property));
		}
		else
		{
			DSMLAttribute dSMLAttribute2 = mvConfiguration.Schema.FindAttributeDefinition(attributeName);
			if (maDSML == null)
			{
				throw new ArgumentException(" Target MA DSML Schema not found ");
			}
			dSMLAttribute = maDSML.FindAttributeDefinition(cdAttributeName);
			if (dSMLAttribute2 == null || dSMLAttribute == null || dSMLAttribute2.SingleValued != dSMLAttribute.SingleValued || (dSMLAttribute2.Syntax != dSMLAttribute.Syntax && (dSMLAttribute2.Syntax != DSMLSyntax.OctetString || dSMLAttribute.Syntax != DSMLSyntax.Binary) && (dSMLAttribute2.Syntax != DSMLSyntax.Binary || dSMLAttribute.Syntax != DSMLSyntax.OctetString)))
			{
				flag = false;
				if (dSMLAttribute2 != null && dSMLAttribute != null && isLDAP && dSMLAttribute2.SingleValued != dSMLAttribute.SingleValued)
				{
					flag = true;
				}
			}
		}
		if (!flag)
		{
			throw new ArgumentException("The attribute name '" + attributeName + "' was not found.");
		}
		cdAttributeName = IgnoreCase(dSMLAttribute, cdAttributeName);
		if (attributeInclusion.TrueForAll((string attr) => !attr.Equals(cdAttributeName, StringComparison.OrdinalIgnoreCase)))
		{
			attributeInclusion.Add(cdAttributeName);
			result = true;
		}
		string objectClassFromProfileType = GetObjectClassFromProfileType(property.ProfileType, inMetaverse: true, maConfiguration);
		string objectClassFromProfileType2 = GetObjectClassFromProfileType(property.ProfileType, inMetaverse: false, maConfiguration);
		bool flag3 = isOOB && !property.CoreProperty.IsMultivalued && !flag2;
		if (import && maConfiguration.AddPropertyMapping(cdAttributeName, attributeName, objectClassFromProfileType2, objectClassFromProfileType, mvConfiguration, maDSML))
		{
			result = true;
		}
		if (export)
		{
			if (flag3)
			{
				mvConfiguration.AddPropertyMapping(cdAttributeName, attributeName, objectClassFromProfileType2, objectClassFromProfileType, ((ResourceManager)maConfiguration).ResourceIdentifier.GetGuid(), isIntrinsic: false, PropertyMappingType.ScriptedMapping, "OOBScriptedRuleMap:" + cdAttributeName + "," + attributeName);
			}
			else
			{
				mvConfiguration.AddPropertyMapping(cdAttributeName, attributeName, objectClassFromProfileType2, objectClassFromProfileType, ((ResourceManager)maConfiguration).ResourceIdentifier.GetGuid());
			}
		}
		return result;
	}

	private static string IgnoreCase(DSMLAttribute dsmlMa, string cdAttributeName)
	{
		if (dsmlMa != null)
		{
			return dsmlMa.Name;
		}
		return cdAttributeName;
	}

	internal static void CreateConstantValueAttributeMapping(MVConfiguration mvConfiguration, MAConfiguration maConfiguration, List<string> attributeInclusion, ProfileTypeProperty property, string attributeName, string constantValue)
	{
		EnsureAttributeInMetaverse(mvConfiguration, GetObjectClassFromProfileType(property.ProfileType, inMetaverse: true, maConfiguration), attributeName, GetDsmlSyntaxFromProfileProperty(property), !property.CoreProperty.IsMultivalued, IsProfilePropertyIndexable(property), IsProfilePropertyRequired(property));
		string objectClassFromProfileType = GetObjectClassFromProfileType(property.ProfileType, inMetaverse: true, maConfiguration);
		string objectClassFromProfileType2 = GetObjectClassFromProfileType(property.ProfileType, inMetaverse: false, maConfiguration);
		mvConfiguration.AddConstantPropertyMapping(constantValue, attributeName, objectClassFromProfileType2, objectClassFromProfileType, ((ResourceManager)maConfiguration).ResourceIdentifier.GetGuid());
	}

	internal static void CreateInternalStringConstantAttributeMapping(MVConfiguration mvConfiguration, MAConfiguration maConfiguration, ProfileType profileType, string attributeName, string constantValue)
	{
		EnsureAttributeInMetaverse(mvConfiguration, GetObjectClassFromProfileType(profileType, inMetaverse: true, maConfiguration), attributeName, DSMLSyntax.String, singleValued: true, indexible: false, required: false);
		string objectClassFromProfileType = GetObjectClassFromProfileType(profileType, inMetaverse: true, maConfiguration);
		string objectClassFromProfileType2 = GetObjectClassFromProfileType(profileType, inMetaverse: false, maConfiguration);
		mvConfiguration.AddConstantPropertyMapping(constantValue, "SPS-ObjectExists", objectClassFromProfileType2, objectClassFromProfileType, ((ResourceManager)maConfiguration).ResourceIdentifier.GetGuid());
	}

	internal static void CreateCrossRefMVObjectType(MVConfiguration mvConfiguration)
	{
		DSML schema = mvConfiguration.Schema;
		List<DSMLObject> objectDefinitions = schema.ObjectDefinitions;
		if (schema.ObjectDefinitions.Find((DSMLObject obj) => obj.Name.Equals("crossref")) == null)
		{
			DSMLObject dSMLObject = new DSMLObject();
			dSMLObject.Name = "crossref";
			dSMLObject.ID = dSMLObject.Name;
			dSMLObject.ParentID = string.Empty;
			objectDefinitions.Add(dSMLObject);
			schema.ObjectDefinitions = objectDefinitions;
			mvConfiguration.Schema = schema;
		}
		EnsureAttributeInMetaverse(mvConfiguration, "crossref", "nETBIOSName", DSMLSyntax.String, singleValued: true, indexible: false, required: false, indexed: false);
		EnsureAttributeInMetaverse(mvConfiguration, "crossref", "nCName", DSMLSyntax.String, singleValued: true, indexible: true, required: true, indexed: true);
		EnsureAttributeInMetaverse(mvConfiguration, "crossref", "SPS-ObjectExists", DSMLSyntax.String, singleValued: true, indexible: false, required: false, indexed: false);
	}

	internal static void CreateRunProfiles(MAConfiguration maConfiguration, List<Guid> partitionList, Guid partitionsPartitionID, ConnectionType connectionType)
	{
		MARunData mARunData = new MARunData();
		mARunData.Name = "DS_EXPORT";
		mARunData.ID = Guid.NewGuid();
		foreach (Guid partition in partitionList)
		{
			MARunDataStep mARunDataStep = new MARunDataStep();
			mARunDataStep.StepType = MARunDataStep.StepTypeType.Export;
			mARunDataStep.PartitionID = partition;
			mARunData.RunSteps.Add(mARunDataStep);
		}
		MARunData mARunData2 = new MARunData();
		mARunData2.Name = "DS_FULLSYNC";
		mARunData2.ID = Guid.NewGuid();
		if (partitionsPartitionID != Guid.Empty)
		{
			MARunDataStep mARunDataStep2 = new MARunDataStep();
			mARunDataStep2.StepType = MARunDataStep.StepTypeType.ApplyRules;
			mARunDataStep2.ApplyRulesStepType = MARunDataStep.ApplyRulesStepTypeType.ReevaluateFlowConnectors;
			mARunDataStep2.PartitionID = partitionsPartitionID;
			mARunData2.RunSteps.Add(mARunDataStep2);
		}
		foreach (Guid partition2 in partitionList)
		{
			MARunDataStep mARunDataStep3 = new MARunDataStep();
			mARunDataStep3.StepType = MARunDataStep.StepTypeType.ApplyRules;
			mARunDataStep3.ApplyRulesStepType = MARunDataStep.ApplyRulesStepTypeType.ReevaluateFlowConnectors;
			mARunDataStep3.PartitionID = partition2;
			mARunData2.RunSteps.Add(mARunDataStep3);
		}
		MARunData mARunData3 = new MARunData();
		mARunData3.Name = "DS_DELTASYNC";
		mARunData3.ID = Guid.NewGuid();
		if (partitionsPartitionID != Guid.Empty)
		{
			MARunDataStep mARunDataStep4 = new MARunDataStep();
			mARunDataStep4.StepType = MARunDataStep.StepTypeType.ApplyRules;
			if (connectionType == ConnectionType.LdapEdirectory)
			{
				mARunDataStep4.ApplyRulesStepType = MARunDataStep.ApplyRulesStepTypeType.ReevaluateFlowConnectors;
			}
			else
			{
				mARunDataStep4.ApplyRulesStepType = MARunDataStep.ApplyRulesStepTypeType.ApplyPending;
			}
			mARunDataStep4.PartitionID = partitionsPartitionID;
			mARunData3.RunSteps.Add(mARunDataStep4);
		}
		foreach (Guid partition3 in partitionList)
		{
			MARunDataStep mARunDataStep5 = new MARunDataStep();
			mARunDataStep5.StepType = MARunDataStep.StepTypeType.ApplyRules;
			if (connectionType == ConnectionType.LdapEdirectory)
			{
				mARunDataStep5.ApplyRulesStepType = MARunDataStep.ApplyRulesStepTypeType.ReevaluateFlowConnectors;
			}
			else
			{
				mARunDataStep5.ApplyRulesStepType = MARunDataStep.ApplyRulesStepTypeType.ApplyPending;
			}
			mARunDataStep5.PartitionID = partition3;
			mARunData3.RunSteps.Add(mARunDataStep5);
		}
		MARunData mARunData4 = new MARunData();
		mARunData4.Name = "DS_FULLIMPORT";
		mARunData4.ID = Guid.NewGuid();
		if (partitionsPartitionID != Guid.Empty)
		{
			MARunDataStep mARunDataStep6 = new MARunDataStep();
			mARunDataStep6.StepType = MARunDataStep.StepTypeType.FullImport;
			mARunDataStep6.ImportStepType = MARunDataStep.ImportStepTypeType.ToCS;
			mARunDataStep6.PartitionID = partitionsPartitionID;
			mARunData4.RunSteps.Add(mARunDataStep6);
		}
		foreach (Guid partition4 in partitionList)
		{
			MARunDataStep mARunDataStep7 = new MARunDataStep();
			mARunDataStep7.StepType = MARunDataStep.StepTypeType.FullImport;
			mARunDataStep7.ImportStepType = MARunDataStep.ImportStepTypeType.ToCS;
			mARunDataStep7.PartitionID = partition4;
			mARunData4.RunSteps.Add(mARunDataStep7);
		}
		MARunData mARunData5 = new MARunData();
		mARunData5.Name = "DS_DELTAIMPORT";
		mARunData5.ID = Guid.NewGuid();
		if (partitionsPartitionID != Guid.Empty)
		{
			MARunDataStep mARunDataStep8 = new MARunDataStep();
			if (connectionType == ConnectionType.LdapEdirectory)
			{
				mARunDataStep8.StepType = MARunDataStep.StepTypeType.FullImport;
			}
			else
			{
				mARunDataStep8.StepType = MARunDataStep.StepTypeType.DeltaImport;
			}
			mARunDataStep8.ImportStepType = MARunDataStep.ImportStepTypeType.ToCS;
			mARunDataStep8.PartitionID = partitionsPartitionID;
			mARunData5.RunSteps.Add(mARunDataStep8);
		}
		foreach (Guid partition5 in partitionList)
		{
			MARunDataStep mARunDataStep9 = new MARunDataStep();
			if (connectionType == ConnectionType.LdapEdirectory)
			{
				mARunDataStep9.StepType = MARunDataStep.StepTypeType.FullImport;
			}
			else
			{
				mARunDataStep9.StepType = MARunDataStep.StepTypeType.DeltaImport;
			}
			mARunDataStep9.ImportStepType = MARunDataStep.ImportStepTypeType.ToCS;
			mARunDataStep9.PartitionID = partition5;
			mARunData5.RunSteps.Add(mARunDataStep9);
		}
		maConfiguration.AddRunData(mARunData, maConfiguration.Category);
		maConfiguration.AddRunData(mARunData2, maConfiguration.Category);
		maConfiguration.AddRunData(mARunData3, maConfiguration.Category);
		maConfiguration.AddRunData(mARunData4, maConfiguration.Category);
		maConfiguration.AddRunData(mARunData5, maConfiguration.Category);
	}

	internal static void EditRunProfiles(MAConfiguration maConfiguration, List<Guid> partitionList, List<Guid> removePartitionList, ConnectionType connectionType)
	{
		List<MARunData> maRunData = maConfiguration.MaRunData;
		foreach (MARunData item in maRunData)
		{
			foreach (Guid partitionID in removePartitionList)
			{
				List<MARunDataStep> runSteps = item.RunSteps;
				Predicate<MARunDataStep> match = (MARunDataStep maRunDataStep) => maRunDataStep.PartitionID == partitionID;
				MARunDataStep mARunDataStep = runSteps.Find(match);
				if (mARunDataStep != null)
				{
					item.RunSteps.Remove(mARunDataStep);
				}
			}
			switch (item.Name)
			{
			case "DS_EXPORT":
				foreach (Guid partition in partitionList)
				{
					MARunDataStep mARunDataStep6 = new MARunDataStep();
					mARunDataStep6.StepType = MARunDataStep.StepTypeType.Export;
					mARunDataStep6.PartitionID = partition;
					item.RunSteps.Add(mARunDataStep6);
				}
				break;
			case "DS_FULLSYNC":
				foreach (Guid partition2 in partitionList)
				{
					MARunDataStep mARunDataStep5 = new MARunDataStep();
					mARunDataStep5.StepType = MARunDataStep.StepTypeType.ApplyRules;
					mARunDataStep5.ApplyRulesStepType = MARunDataStep.ApplyRulesStepTypeType.ReevaluateFlowConnectors;
					mARunDataStep5.PartitionID = partition2;
					item.RunSteps.Add(mARunDataStep5);
				}
				break;
			case "DS_DELTASYNC":
				foreach (Guid partition3 in partitionList)
				{
					MARunDataStep mARunDataStep4 = new MARunDataStep();
					mARunDataStep4.StepType = MARunDataStep.StepTypeType.ApplyRules;
					if (connectionType == ConnectionType.LdapEdirectory)
					{
						mARunDataStep4.ApplyRulesStepType = MARunDataStep.ApplyRulesStepTypeType.ReevaluateFlowConnectors;
					}
					else
					{
						mARunDataStep4.ApplyRulesStepType = MARunDataStep.ApplyRulesStepTypeType.ApplyPending;
					}
					mARunDataStep4.PartitionID = partition3;
					item.RunSteps.Add(mARunDataStep4);
				}
				break;
			case "DS_FULLIMPORT":
				foreach (Guid partition4 in partitionList)
				{
					MARunDataStep mARunDataStep3 = new MARunDataStep();
					mARunDataStep3.StepType = MARunDataStep.StepTypeType.FullImport;
					mARunDataStep3.ImportStepType = MARunDataStep.ImportStepTypeType.ToCS;
					mARunDataStep3.PartitionID = partition4;
					item.RunSteps.Add(mARunDataStep3);
				}
				break;
			case "DS_DELTAIMPORT":
				foreach (Guid partition5 in partitionList)
				{
					MARunDataStep mARunDataStep2 = new MARunDataStep();
					if (connectionType == ConnectionType.LdapEdirectory)
					{
						mARunDataStep2.StepType = MARunDataStep.StepTypeType.FullImport;
					}
					else
					{
						mARunDataStep2.StepType = MARunDataStep.StepTypeType.DeltaImport;
					}
					mARunDataStep2.ImportStepType = MARunDataStep.ImportStepTypeType.ToCS;
					mARunDataStep2.PartitionID = partition5;
					item.RunSteps.Add(mARunDataStep2);
				}
				break;
			}
		}
		maConfiguration.ReplaceMaRunData(maRunData);
	}

	internal static void CreateMossRunProfiles(MAConfiguration maConfiguration, Guid partitionID)
	{
		MARunData mARunData = new MARunData();
		mARunData.Name = "MOSS_EXPORT_" + partitionID.ToString();
		mARunData.ID = Guid.NewGuid();
		MARunDataStep mARunDataStep = new MARunDataStep();
		mARunDataStep.StepType = MARunDataStep.StepTypeType.Export;
		mARunDataStep.PartitionID = partitionID;
		mARunData.RunSteps.Add(mARunDataStep);
		MARunData mARunData2 = new MARunData();
		mARunData2.Name = "MOSS_FULLSYNC_" + partitionID.ToString();
		mARunData2.ID = Guid.NewGuid();
		MARunDataStep mARunDataStep2 = new MARunDataStep();
		mARunDataStep2.StepType = MARunDataStep.StepTypeType.ApplyRules;
		mARunDataStep2.ApplyRulesStepType = MARunDataStep.ApplyRulesStepTypeType.ReevaluateFlowConnectors;
		mARunDataStep2.PartitionID = partitionID;
		mARunData2.RunSteps.Add(mARunDataStep2);
		MARunData mARunData3 = new MARunData();
		mARunData3.Name = "MOSS_DELTASYNC_" + partitionID.ToString();
		mARunData3.ID = Guid.NewGuid();
		MARunDataStep mARunDataStep3 = new MARunDataStep();
		mARunDataStep3.StepType = MARunDataStep.StepTypeType.ApplyRules;
		mARunDataStep3.ApplyRulesStepType = MARunDataStep.ApplyRulesStepTypeType.ApplyPending;
		mARunDataStep3.PartitionID = partitionID;
		mARunData3.RunSteps.Add(mARunDataStep3);
		MARunData mARunData4 = new MARunData();
		mARunData4.Name = "MOSS_FULLIMPORT_" + partitionID.ToString();
		mARunData4.ID = Guid.NewGuid();
		MARunDataStep mARunDataStep4 = new MARunDataStep();
		mARunDataStep4.StepType = MARunDataStep.StepTypeType.FullImport;
		mARunDataStep4.ExtensibleConfiguration.InputFile = "ProfileData.ldf";
		mARunDataStep4.ImportStepType = MARunDataStep.ImportStepTypeType.ToCS;
		mARunDataStep4.PartitionID = partitionID;
		mARunData4.RunSteps.Add(mARunDataStep4);
		MARunData mARunData5 = new MARunData();
		mARunData5.Name = "MOSS_DELTAIMPORT_" + partitionID.ToString();
		mARunData5.ID = Guid.NewGuid();
		MARunDataStep mARunDataStep5 = new MARunDataStep();
		mARunDataStep5.StepType = MARunDataStep.StepTypeType.DeltaImport;
		mARunDataStep5.ExtensibleConfiguration.InputFile = "ProfileData.ldf";
		mARunDataStep5.ImportStepType = MARunDataStep.ImportStepTypeType.ToCS;
		mARunDataStep5.PartitionID = partitionID;
		mARunData5.RunSteps.Add(mARunDataStep5);
		maConfiguration.AddRunData(mARunData, maConfiguration.Category);
		maConfiguration.AddRunData(mARunData2, maConfiguration.Category);
		maConfiguration.AddRunData(mARunData3, maConfiguration.Category);
		maConfiguration.AddRunData(mARunData4, maConfiguration.Category);
		maConfiguration.AddRunData(mARunData5, maConfiguration.Category);
	}

	internal static void CreateBDCRunProfiles(MAConfiguration maConfiguration, Guid partitionID)
	{
		MARunData mARunData = new MARunData();
		mARunData.Name = "DS_FULLSYNC_" + partitionID.ToString();
		mARunData.ID = Guid.NewGuid();
		MARunDataStep mARunDataStep = new MARunDataStep();
		mARunDataStep.StepType = MARunDataStep.StepTypeType.ApplyRules;
		mARunDataStep.ApplyRulesStepType = MARunDataStep.ApplyRulesStepTypeType.ReevaluateFlowConnectors;
		mARunDataStep.PartitionID = partitionID;
		mARunData.RunSteps.Add(mARunDataStep);
		MARunData mARunData2 = new MARunData();
		mARunData2.Name = "DS_DELTASYNC_" + partitionID.ToString();
		mARunData2.ID = Guid.NewGuid();
		MARunDataStep mARunDataStep2 = new MARunDataStep();
		mARunDataStep2.StepType = MARunDataStep.StepTypeType.ApplyRules;
		mARunDataStep2.ApplyRulesStepType = MARunDataStep.ApplyRulesStepTypeType.ApplyPending;
		mARunDataStep2.PartitionID = partitionID;
		mARunData2.RunSteps.Add(mARunDataStep2);
		MARunData mARunData3 = new MARunData();
		mARunData3.Name = "DS_FULLIMPORT_" + partitionID.ToString();
		mARunData3.ID = Guid.NewGuid();
		MARunDataStep mARunDataStep3 = new MARunDataStep();
		mARunDataStep3.StepType = MARunDataStep.StepTypeType.FullImport;
		mARunDataStep3.ExtensibleConfiguration.InputFile = "ProfileData.ldf";
		mARunDataStep3.ImportStepType = MARunDataStep.ImportStepTypeType.ToCS;
		mARunDataStep3.PartitionID = partitionID;
		mARunData3.RunSteps.Add(mARunDataStep3);
		MARunData mARunData4 = new MARunData();
		mARunData4.Name = "DS_DELTAIMPORT_" + partitionID.ToString();
		mARunData4.ID = Guid.NewGuid();
		MARunDataStep mARunDataStep4 = new MARunDataStep();
		mARunDataStep4.StepType = MARunDataStep.StepTypeType.FullImport;
		mARunDataStep4.ExtensibleConfiguration.InputFile = "ProfileData.ldf";
		mARunDataStep4.ImportStepType = MARunDataStep.ImportStepTypeType.ToCS;
		mARunDataStep4.PartitionID = partitionID;
		mARunData4.RunSteps.Add(mARunDataStep4);
		maConfiguration.AddRunData(mARunData, maConfiguration.Category);
		maConfiguration.AddRunData(mARunData2, maConfiguration.Category);
		maConfiguration.AddRunData(mARunData3, maConfiguration.Category);
		maConfiguration.AddRunData(mARunData4, maConfiguration.Category);
	}

	internal static void UpdateBDCRunProfiles(MAConfiguration maConfiguration, Guid partitionID)
	{
		List<MARunData> maRunData = maConfiguration.MaRunData;
		foreach (MARunData item in maRunData)
		{
			if (!item.Name.StartsWith("DS_DELTASYNC"))
			{
				continue;
			}
			foreach (MARunDataStep runStep in item.RunSteps)
			{
				runStep.ApplyRulesStepType = MARunDataStep.ApplyRulesStepTypeType.ApplyPending;
			}
		}
		maConfiguration.ReplaceMaRunData(maRunData);
	}
}
