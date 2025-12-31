using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles.Synchronization;
using Microsoft.ResourceManagement.WebServices;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Defines Active Directory and Lightweight Directory Access Protocol (LDAP) connections.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public abstract class DirectoryServiceConnection : Connection
{
	private string server;

	private bool useSSL;

	private string accountUsername;

	private SecureString accountPassword;

	protected string spsClaimProviderTypeValue;

	private string spsClaimProviderIdValue;

	protected List<DirectoryServiceNamingContext> namingContexts = new List<DirectoryServiceNamingContext>();

	/// <summary>Gets or sets a value that represents the server associated with the connection.</summary>
	public string Server
	{
		get
		{
			return server;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				throw new ArgumentNullException(StringResourceManager.GetString("Exception_DataSource_cs47"));
			}
			if (value.Length > 256)
			{
				throw new InvalidValueException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_DataSource_cs21"), new object[1] { 256 }));
			}
			server = value.Trim();
			base.Changed = true;
		}
	}

	/// <summary>Gets or sets a value determining whether the SSL protocol will be used for the connection.</summary>
	public bool UseSSL
	{
		get
		{
			return useSSL;
		}
		set
		{
			useSSL = value;
			base.Changed = true;
		}
	}

	/// <summary>Gets or sets a list of directory service naming contexts associated with the connection.</summary>
	public List<DirectoryServiceNamingContext> NamingContexts
	{
		get
		{
			return new List<DirectoryServiceNamingContext>(namingContexts);
		}
		set
		{
			if (value == null || value.Count == 0)
			{
				throw new ArgumentNullException("NamingContexts");
			}
			namingContexts = value;
			base.Changed = true;
		}
	}

	/// <summary>Gets the user name associated with the connection credentials.</summary>
	public string AccountUsername
	{
		get
		{
			base.Parent.AdminCheck("Access denied! Only SRP admin can access Datasource authentication info.");
			return accountUsername;
		}
	}

	internal abstract MAConfiguration.CategoryType Category { get; }

	internal DirectoryServiceConnection(ConnectionManager ds, ConnectionType type, MAConfiguration maConfiguration)
		: base(ds, type, maConfiguration)
	{
		bool flag = type == ConnectionType.ActiveDirectory || type == ConnectionType.ActiveDirectoryLogon || type == ConnectionType.ActiveDirectoryResource;
		bool flag2 = true;
		foreach (MAPartition maPartitionDatum in maConfiguration.MaPartitionData)
		{
			if (maPartitionDatum.Selected)
			{
				string domainName = string.Empty;
				bool isDomain = false;
				Guid objectId = Guid.Empty;
				List<string> preferredDomainControllers = null;
				bool useOnlyPreferredDomainControllers = false;
				if (this is ActiveDirectoryConnection)
				{
					ADMAPartitionCustomData aDMAPartitionCustomData = maPartitionDatum.ADMAPartitionCustomData;
					domainName = aDMAPartitionCustomData.DomainName;
					isDomain = aDMAPartitionCustomData.IsDomain;
					objectId = aDMAPartitionCustomData.ADGuid;
					preferredDomainControllers = aDMAPartitionCustomData.PreferredDomainControllers;
					useOnlyPreferredDomainControllers = aDMAPartitionCustomData.UseOnlyPreferredDomainControllers;
				}
				DirectoryServiceNamingContext item = new DirectoryServiceNamingContext(maPartitionDatum.Name, domainName, isDomain, objectId, maPartitionDatum.FilterInclusionContainers, maPartitionDatum.FilterExclusionContainers, preferredDomainControllers, useOnlyPreferredDomainControllers, flag2 && flag);
				namingContexts.Add(item);
				flag2 = false;
			}
		}
	}

	internal DirectoryServiceConnection(ConnectionManager ds, ConnectionType type, string displayName, string server, bool useSSL, string accountUsername, SecureString accountPassword, List<DirectoryServiceNamingContext> namingContexts, string spsClaimProviderTypeValue, string spsClaimProviderIdValue)
		: base(ds, type, displayName)
	{
		if (type == ConnectionType.BusinessDataCatalog)
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_DataSource_cs16"), "type");
		}
		Server = server;
		this.useSSL = useSSL;
		_SetCredentials(accountUsername, accountPassword);
		this.spsClaimProviderTypeValue = spsClaimProviderTypeValue;
		this.spsClaimProviderIdValue = spsClaimProviderIdValue;
		if (namingContexts != null)
		{
			NamingContexts = namingContexts;
		}
	}

	internal void Initialize(string srv, bool ssl, string username)
	{
		server = srv;
		useSSL = ssl;
		accountUsername = username;
	}

	internal void _SetCredentials(string username, SecureString password)
	{
		accountUsername = username;
		accountPassword = password;
	}

	internal List<FilterSet> GetExclusionFilters()
	{
		if (originalMaConfiguration != null)
		{
			return originalMaConfiguration.FilterSets;
		}
		return new List<FilterSet>();
	}

	internal void SetExclusionFilters(List<FilterSet> exclusionFilters)
	{
		if (originalMaConfiguration != null)
		{
			List<string> attributesUsedInFilterSets = FilterSet.GetAttributesUsedInFilterSets(exclusionFilters);
			UserProfileConfigManager.EnsureAttributesInInclusionList(originalMaConfiguration, attributesUsedInFilterSets);
			originalMaConfiguration = new MAConfiguration(((ResourceManager)originalMaConfiguration).ResourceIdentifier);
			originalMaConfiguration.FilterSets = exclusionFilters;
			((ResourceManager)originalMaConfiguration).UpdateResource();
		}
	}

	public void RefreshSchema(SecureString password)
	{
		if (password == null)
		{
			throw new ArgumentNullException("password");
		}
		if (originalMaConfiguration == null)
		{
			accountPassword = password;
			Update();
			return;
		}
		MAConfiguration mAConfiguration = new MAConfiguration(((ResourceManager)originalMaConfiguration).ResourceIdentifier);
		mAConfiguration.AutoRefreshSchema = "1";
		mAConfiguration.Password = password;
		((ResourceManager)mAConfiguration).UpdateResource();
	}

	internal void CheckNetBIOSDomainNameSupport(bool isNew)
	{
		DirectoryServiceNamingContext configurationNamingContext = NamingContexts.Find((DirectoryServiceNamingContext directoryServiceNamingContext) => directoryServiceNamingContext.IsConfigurationNamingContext);
		if (configurationNamingContext != null && ((!isNew) ? (!originalMaConfiguration.MaPartitionData.Exists((MAPartition maPartition) => maPartition.Name == configurationNamingContext.DistinguishedName)) : (!base.Parent.UserProfileApplicationProxy.NetBIOSDomainNamesEnabled)))
		{
			namingContexts.Remove(configurationNamingContext);
		}
	}

	internal override void UpdateInternal()
	{
		if (base.Parent.MossConnection == null)
		{
			throw new ArgumentException("MOSS MA not found.");
		}
		List<MAPartition> list = new List<MAPartition>();
		List<MAPartition> list2 = new List<MAPartition>();
		bool flag = originalMaConfiguration == null;
		if (!flag)
		{
			((ResourceManager)originalMaConfiguration).UpdateResource();
			originalMaConfiguration = new MAConfiguration(((ResourceManager)originalMaConfiguration).ResourceIdentifier);
			foreach (MAPartition maPartition in originalMaConfiguration.MaPartitionData)
			{
				List<DirectoryServiceNamingContext> list3 = NamingContexts;
				Predicate<DirectoryServiceNamingContext> match = (DirectoryServiceNamingContext directoryServiceNamingContext) => maPartition.Name.Equals(directoryServiceNamingContext.DistinguishedName);
				if (!list3.Exists(match))
				{
					list2.Add(maPartition);
					maPartition.Selected = false;
					maPartition.FilterObjectClasses.Clear();
					if (this is ActiveDirectoryConnection)
					{
						maPartition.FilterObjectClasses.Add("contact");
						maPartition.FilterObjectClasses.Add("container");
						maPartition.FilterObjectClasses.Add("domainDNS");
						maPartition.FilterObjectClasses.Add("group");
						maPartition.FilterObjectClasses.Add("inetOrgPerson");
						maPartition.FilterObjectClasses.Add("user");
						maPartition.FilterObjectClasses.Add("crossRef");
					}
					else
					{
						maPartition.FilterObjectClasses.Add("inetOrgPerson");
					}
					maPartition.FilterObjectClasses.Add("organizationalUnit");
					maPartition.FilterExclusionContainers.Clear();
					maPartition.FilterExclusionContainers.Add(maPartition.Name);
					maPartition.FilterInclusionContainers.Clear();
					list.Add(maPartition);
				}
			}
		}
		UniqueIdentifier val = (flag ? null : ((ResourceManager)originalMaConfiguration).ResourceIdentifier);
		if (flag)
		{
			originalMaConfiguration = new MAConfiguration();
			originalMaConfiguration.Category = Category;
			((ResourceManager)originalMaConfiguration)["SyncConfig-provisioning-cleanup"].Value = "<action>make-normal-disconnector</action>";
		}
		else
		{
			originalMaConfiguration = new MAConfiguration(val);
		}
		originalMaConfiguration.Description = base.DisplayName;
		bool flag2 = !(this is ActiveDirectoryConnection);
		originalMaConfiguration.Configuration = CreatePrivateConfiguration();
		if (flag)
		{
			originalMaConfiguration.AutoRefreshSchema = "1";
			originalMaConfiguration.Schema = "";
			((ResourceManager)originalMaConfiguration)["DisplayName"].Value = DisplayNamePrefix + base.DisplayName;
		}
		originalMaConfiguration.Password = accountPassword;
		if (!flag2)
		{
			CheckNetBIOSDomainNameSupport(flag);
		}
		Guid partitionsPartitionID = Guid.Empty;
		string text = string.Empty;
		foreach (DirectoryServiceNamingContext namingContext in namingContexts)
		{
			MAPartition mAPartition = null;
			if (!flag)
			{
				try
				{
					foreach (MAPartition maPartitionDatum in originalMaConfiguration.MaPartitionData)
					{
						if (maPartitionDatum.Name.Equals(namingContext.DistinguishedName))
						{
							mAPartition = maPartitionDatum;
							break;
						}
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1718104686u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Could not find existing partitions {0}", ex);
				}
			}
			if (mAPartition == null)
			{
				mAPartition = new MAPartition();
				mAPartition.Name = namingContext.DistinguishedName;
			}
			mAPartition.Selected = true;
			mAPartition.FilterObjectClasses.Clear();
			if (!flag2)
			{
				mAPartition.FilterObjectClasses.Add("contact");
				mAPartition.FilterObjectClasses.Add("container");
				mAPartition.FilterObjectClasses.Add("domainDNS");
				if (base.Parent.UserProfileApplicationProxy == null || !base.Parent.UserProfileApplicationProxy.IsUsersOnlyILMImport)
				{
					mAPartition.FilterObjectClasses.Add("group");
				}
				mAPartition.FilterObjectClasses.Add("inetOrgPerson");
				mAPartition.FilterObjectClasses.Add("user");
				mAPartition.FilterObjectClasses.Add("crossRef");
				if (namingContext.IsConfigurationNamingContext)
				{
					text = mAPartition.Name;
				}
			}
			else
			{
				mAPartition.FilterObjectClasses.Add("inetOrgPerson");
			}
			mAPartition.FilterObjectClasses.Add("organizationalUnit");
			mAPartition.FilterExclusionContainers.Clear();
			mAPartition.FilterInclusionContainers.Clear();
			foreach (string item in namingContext.ContainersExcluded)
			{
				mAPartition.FilterExclusionContainers.Add(item);
			}
			foreach (string item2 in namingContext.ContainersIncluded)
			{
				mAPartition.FilterInclusionContainers.Add(item2);
			}
			mAPartition.CustomData = CreateCustomData(namingContext);
			list.Add(mAPartition);
		}
		string text2 = "Create Connection ";
		try
		{
			originalMaConfiguration.MaPartitionData = list;
			if (flag)
			{
				val = ((ResourceManager)originalMaConfiguration).CreateResource();
			}
			else
			{
				text2 = "Update PartitionData and Connection";
				((ResourceManager)originalMaConfiguration).UpdateResource();
			}
			originalMaConfiguration = new MAConfiguration(val);
			text2 = "Entering Run Profiles";
			List<string> list4 = new List<string>();
			foreach (string item3 in base.Parent.MossConnection.MAConfiguration.AttributeInclusion)
			{
				if (originalMaConfiguration.Schema.Contains("\"" + item3 + "\""))
				{
					list4.Add(item3);
				}
			}
			List<Guid> list5 = new List<Guid>();
			List<Guid> list6 = new List<Guid>();
			foreach (MAPartition maPartitionDatum2 in originalMaConfiguration.MaPartitionData)
			{
				bool flag3 = false;
				foreach (MARunData maRunDatum in originalMaConfiguration.MaRunData)
				{
					foreach (MARunDataStep runStep in maRunDatum.RunSteps)
					{
						if (runStep.PartitionID == maPartitionDatum2.ID)
						{
							flag3 = true;
							break;
						}
					}
					if (flag3)
					{
						break;
					}
				}
				if (maPartitionDatum2.Name == text)
				{
					partitionsPartitionID = ((!flag3) ? maPartitionDatum2.ID : Guid.Empty);
				}
				else if (maPartitionDatum2.Selected)
				{
					if (!flag3)
					{
						list5.Add(maPartitionDatum2.ID);
					}
				}
				else if (flag3)
				{
					list6.Add(maPartitionDatum2.ID);
				}
			}
			if (list5.Count != 0 || list6.Count != 0)
			{
				if (flag)
				{
					UserProfileConfigManager.CreateRunProfiles(originalMaConfiguration, list5, partitionsPartitionID, base.Type);
				}
				else
				{
					UserProfileConfigManager.EditRunProfiles(originalMaConfiguration, list5, list6, base.Type);
				}
			}
			originalMaConfiguration = new MAConfiguration(val);
			List<string> attributeInclusion = originalMaConfiguration.AttributeInclusion;
			MVConfiguration mVConfiguration = new MVConfiguration();
			DSML dsmlMASchema = DSML.Deserialize(originalMaConfiguration.Schema);
			text2 = "Entering Attributes";
			if (flag)
			{
				AddAttributeFlows(mVConfiguration, dsmlMASchema, attributeInclusion);
				AddJoinsAndProjections(dsmlMASchema);
			}
			originalMaConfiguration.AttributeInclusion = attributeInclusion;
			originalMaConfiguration.UpdateConfigParameters();
			text2 = "Setting MA Attributes";
			((ResourceManager)originalMaConfiguration).UpdateResource();
			text2 = "Setting MV Attributes";
			mVConfiguration.UpdateAttributeImportFlow();
			((ResourceManager)mVConfiguration).UpdateResource();
			originalMaConfiguration = new MAConfiguration(val);
			RuleExtensionSetting ruleExtensionSetting = new RuleExtensionSetting();
			if (flag2)
			{
				ruleExtensionSetting.AssemblyName = "Microsoft.Office.Server.UserProfiles.LDAPMAExtension.dll";
			}
			else
			{
				ruleExtensionSetting.AssemblyName = "Microsoft.Office.Server.UserProfiles.ActiveDirectoryMAExtension.dll";
			}
			ruleExtensionSetting.IsRuleExtensionEnabled = true;
			ruleExtensionSetting.IsProvisioningEnabled = true;
			ruleExtensionSetting.IsInSeperateProcess = false;
			originalMaConfiguration.RuleExtension = ruleExtensionSetting;
			((ResourceManager)originalMaConfiguration).UpdateResource();
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1664299369u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "originalMaConfiguration.Create or UpdateResource failed at step {0} --- {1}", text2, ex2);
			if (flag && val != (UniqueIdentifier)null)
			{
				originalMaConfiguration = new MAConfiguration(val);
				if (originalMaConfiguration != null)
				{
					((ResourceManager)originalMaConfiguration).DeleteResource();
				}
			}
			throw;
		}
	}

	internal abstract PrivateConfigurationBase CreatePrivateConfiguration();

	internal abstract string CreateCustomData(DirectoryServiceNamingContext partition);

	internal abstract void AddAttributeFlows(MVConfiguration mvConfiguration, DSML dsmlMASchema, List<string> attributeInclusions);

	internal abstract void AddJoinsAndProjections(DSML dsmlMASchema);

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	internal static void ValidateImportAccount(bool isAD, string strServer, int port, bool useSSL, string UserID, SecureString Password)
	{
	}

	internal void AddCommonUserPropertiesAttributeFlows(ProfileTypePropertyManager ptpmUser, MVConfiguration mvConfiguration, DSMLObject dsmlObject, DSML dsmlMASchema, List<string> attributeInclusions, bool fisLDAP, bool fProxyAddressesAvailable)
	{
		UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, ptpmUser.GetPropertyByName("Manager"), "manager", usePropertyNameAsCDAttributeName: false, import: false, export: true, fisLDAP, isOOB: true, dsmlMASchema);
		UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, ptpmUser.GetPropertyByName("FirstName"), "givenName", usePropertyNameAsCDAttributeName: false, import: false, export: true, fisLDAP, isOOB: true, dsmlMASchema);
		UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, ptpmUser.GetPropertyByName("LastName"), "sn", usePropertyNameAsCDAttributeName: false, import: false, export: true, fisLDAP, isOOB: true, dsmlMASchema);
		UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, ptpmUser.GetPropertyByName("WorkPhone"), "telephoneNumber", usePropertyNameAsCDAttributeName: false, import: false, export: true, fisLDAP, isOOB: true, dsmlMASchema);
		if (!fProxyAddressesAvailable)
		{
			UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, ptpmUser.GetPropertyByName("WorkEmail"), "mail", usePropertyNameAsCDAttributeName: false, import: false, export: true, fisLDAP, isOOB: true, dsmlMASchema);
		}
		UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, ptpmUser.GetPropertyByName("Office"), "physicalDeliveryOfficeName", usePropertyNameAsCDAttributeName: false, import: false, export: true, fisLDAP, isOOB: true, dsmlMASchema);
		UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, ptpmUser.GetPropertyByName("Title"), "title", usePropertyNameAsCDAttributeName: false, import: false, export: true, fisLDAP, isOOB: true, dsmlMASchema);
		UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, ptpmUser.GetPropertyByName("SPS-JobTitle"), "title", usePropertyNameAsCDAttributeName: false, import: false, export: true, fisLDAP, isOOB: true, dsmlMASchema);
		if (dsmlObject != null)
		{
			if (DSML.DSMLObjectContainsAttribute(dsmlMASchema, dsmlObject, "msDS-PhoneticDisplayName"))
			{
				UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, ptpmUser.GetPropertyByName("SPS-PhoneticDisplayName"), "SPS-PhoneticDisplayName", "msDS-PhoneticDisplayName", usePropertyNameAsCDAttributeName: false, import: false, export: true, fisLDAP, isOOB: true, dsmlMASchema);
			}
			if (DSML.DSMLObjectContainsAttribute(dsmlMASchema, dsmlObject, "msDS-PhoneticFirstName"))
			{
				UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, ptpmUser.GetPropertyByName("SPS-PhoneticFirstName"), "SPS-PhoneticFirstName", "msDS-PhoneticFirstName", usePropertyNameAsCDAttributeName: false, import: false, export: true, fisLDAP, isOOB: true, dsmlMASchema);
			}
			if (DSML.DSMLObjectContainsAttribute(dsmlMASchema, dsmlObject, "msDS-PhoneticLastName"))
			{
				UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, ptpmUser.GetPropertyByName("SPS-PhoneticLastName"), "SPS-PhoneticLastName", "msDS-PhoneticLastName", usePropertyNameAsCDAttributeName: false, import: false, export: true, fisLDAP, isOOB: true, dsmlMASchema);
			}
			if (DSML.DSMLObjectContainsAttribute(dsmlMASchema, dsmlObject, "msDS-SeniorityIndex"))
			{
				UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, ptpmUser.GetPropertyByName("SPS-DisplayOrder"), "SPS-DisplayOrder", "msDS-SeniorityIndex", usePropertyNameAsCDAttributeName: false, import: false, export: true, fisLDAP, isOOB: true, dsmlMASchema);
			}
		}
	}

	internal void AddClaimFlows(ProfileTypePropertyManager ptpmUser, MVConfiguration mvConfiguration, List<string> attributeInclusions)
	{
		UserProfileConfigManager.CreateConstantValueAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, ptpmUser.GetPropertyByName("SPS-ClaimProviderType"), "SPS-ClaimProviderType", spsClaimProviderTypeValue);
		UserProfileConfigManager.CreateConstantValueAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, ptpmUser.GetPropertyByName("SPS-ClaimProviderID"), "SPS-ClaimProviderID", spsClaimProviderIdValue);
		UserProfileConfigManager.CreateInternalStringConstantAttributeMapping(mvConfiguration, originalMaConfiguration, ProfileType.User, "SPS-ObjectExists", "1");
	}
}
