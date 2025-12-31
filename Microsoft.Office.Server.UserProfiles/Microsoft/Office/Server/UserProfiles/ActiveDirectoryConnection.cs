using System;
using System.Collections.Generic;
using System.Security;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles.Synchronization;
using Microsoft.ResourceManagement.WebServices;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class ActiveDirectoryConnection : DirectoryServiceConnection
{
	internal const int ActiveDirectorySslPort = 636;

	internal const int ActiveDirectoryNonSslPort = 389;

	internal const string mailMAAttribute = "mail";

	private string accountDomain;

	private string adClaimIDMapAttribute;

	public string AccountDomain
	{
		get
		{
			base.Parent.AdminCheck("Access denied! Only SRP admin can access Datasource authentication info.");
			return accountDomain;
		}
	}

	internal override string DisplayNamePrefix => base.Type switch
	{
		ConnectionType.ActiveDirectory => "MOSSAD-", 
		ConnectionType.ActiveDirectoryLogon => "MOSSADL-", 
		ConnectionType.ActiveDirectoryResource => "MOSSADR-", 
		_ => "MOSSAD-", 
	};

	internal override MAConfiguration.CategoryType Category => MAConfiguration.CategoryType.AD;

	internal ActiveDirectoryConnection(ConnectionManager ds, MAConfiguration maConfiguration)
		: base(ds, _GetConnectionTypeFomMA(maConfiguration), maConfiguration)
	{
		ADPrivateConfiguration aDPrivateConfiguration = (ADPrivateConfiguration)maConfiguration.Configuration;
		if (aDPrivateConfiguration != null)
		{
			Initialize(aDPrivateConfiguration.ForestName, aDPrivateConfiguration.SSLBind, aDPrivateConfiguration.ForestLoginUser);
			accountDomain = aDPrivateConfiguration.ForestLoginDomain;
		}
	}

	internal ActiveDirectoryConnection(ConnectionManager ds, ConnectionType type, string displayName, string server, bool useSSL, string accountDomain, string accountUsername, SecureString accountPassword, List<DirectoryServiceNamingContext> namingContexts, string spsClaimProviderTypeValue, string spsClaimProviderIdValue)
		: this(ds, type, displayName, server, useSSL, accountDomain, accountUsername, accountPassword, namingContexts, spsClaimProviderTypeValue, spsClaimProviderIdValue, string.Empty)
	{
	}

	internal ActiveDirectoryConnection(ConnectionManager ds, ConnectionType type, string displayName, string server, bool useSSL, string accountDomain, string accountUsername, SecureString accountPassword, List<DirectoryServiceNamingContext> namingContexts, string spsClaimProviderTypeValue, string spsClaimProviderIdValue, string adClaimIDMapAttribute)
		: base(ds, type, displayName, server, useSSL, accountUsername, accountPassword, namingContexts, spsClaimProviderTypeValue, spsClaimProviderIdValue)
	{
		this.accountDomain = accountDomain;
		this.adClaimIDMapAttribute = adClaimIDMapAttribute;
	}

	private static ConnectionType _GetConnectionTypeFomMA(MAConfiguration maConfiguration)
	{
		string text = ((ResourceManager)maConfiguration)["DisplayName"].ReadValueAsString();
		if (text.StartsWith("MOSSAD-", StringComparison.OrdinalIgnoreCase))
		{
			return ConnectionType.ActiveDirectory;
		}
		if (text.StartsWith("MOSSADL-", StringComparison.OrdinalIgnoreCase))
		{
			return ConnectionType.ActiveDirectoryLogon;
		}
		if (text.StartsWith("MOSSADR-", StringComparison.OrdinalIgnoreCase))
		{
			return ConnectionType.ActiveDirectoryResource;
		}
		return ConnectionType.ActiveDirectory;
	}

	internal override void SetProjectionType(ProjectionType projectionType)
	{
		UniqueIdentifier resourceIdentifier = ((ResourceManager)originalMaConfiguration).ResourceIdentifier;
		try
		{
			originalMaConfiguration = new MAConfiguration(resourceIdentifier);
			if (SetProjectionType(originalMaConfiguration, projectionType))
			{
				originalMaConfiguration.UpdateConfigParameters();
				((ResourceManager)originalMaConfiguration).UpdateResource();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1667642162u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SetProjectionType failed  --- {0}", ex);
			throw;
		}
	}

	internal static bool SetProjectionType(MAConfiguration maConfiguration, ProjectionType projectionType)
	{
		bool flag = false;
		List<MAPartition> list = new List<MAPartition>();
		foreach (MAPartition maPartitionDatum in maConfiguration.MaPartitionData)
		{
			if (projectionType == ProjectionType.UsersAndGroups)
			{
				if (!maPartitionDatum.FilterObjectClasses.Contains("group"))
				{
					maPartitionDatum.FilterObjectClasses.Clear();
					maPartitionDatum.FilterObjectClasses.Add("contact");
					maPartitionDatum.FilterObjectClasses.Add("container");
					maPartitionDatum.FilterObjectClasses.Add("domainDNS");
					maPartitionDatum.FilterObjectClasses.Add("group");
					maPartitionDatum.FilterObjectClasses.Add("inetOrgPerson");
					maPartitionDatum.FilterObjectClasses.Add("user");
					maPartitionDatum.FilterObjectClasses.Add("crossRef");
					maPartitionDatum.FilterObjectClasses.Add("organizationalUnit");
					flag = true;
				}
			}
			else if (maPartitionDatum.FilterObjectClasses.Contains("group"))
			{
				maPartitionDatum.FilterObjectClasses.Clear();
				maPartitionDatum.FilterObjectClasses.Add("contact");
				maPartitionDatum.FilterObjectClasses.Add("container");
				maPartitionDatum.FilterObjectClasses.Add("domainDNS");
				maPartitionDatum.FilterObjectClasses.Add("inetOrgPerson");
				maPartitionDatum.FilterObjectClasses.Add("user");
				maPartitionDatum.FilterObjectClasses.Add("crossRef");
				maPartitionDatum.FilterObjectClasses.Add("organizationalUnit");
				flag = true;
			}
			list.Add(maPartitionDatum);
		}
		if (flag)
		{
			maConfiguration.MaPartitionData = list;
		}
		if (projectionType == ProjectionType.UsersAndGroups)
		{
			if (maConfiguration.AddProjection("group", "group", fScripted: true))
			{
				flag = true;
			}
		}
		else if (maConfiguration.RemoveProjection("group"))
		{
			flag = true;
		}
		return flag;
	}

	public void SetCredentials(string domain, string username, SecureString password)
	{
		base.Parent.AdminCheck("Access denied! Only SRP admin can update Connection authentication info.");
		DirectoryServiceConnection.ValidateImportAccount(isAD: true, base.Server, base.UseSSL ? 636 : 389, base.UseSSL, domain + "\\" + username, password);
		accountDomain = domain;
		_SetCredentials(username, password);
	}

	internal override PrivateConfigurationBase CreatePrivateConfiguration()
	{
		ADPrivateConfiguration aDPrivateConfiguration = new ADPrivateConfiguration();
		aDPrivateConfiguration.ForestLoginDomain = accountDomain;
		aDPrivateConfiguration.ForestLoginUser = base.AccountUsername;
		aDPrivateConfiguration.CrlCheck = false;
		aDPrivateConfiguration.SSLBind = base.UseSSL;
		aDPrivateConfiguration.ForestName = base.Server;
		return aDPrivateConfiguration;
	}

	internal override string CreateCustomData(DirectoryServiceNamingContext partition)
	{
		ADMAPartitionCustomData aDMAPartitionCustomData = new ADMAPartitionCustomData(partition.DistinguishedName, partition.DomainName, partition.ObjectId, partition.IsDomain, partition.PreferredDomainControllers, partition.UseOnlyPreferredDomainControllers);
		aDMAPartitionCustomData.IsSSLBind = base.UseSSL;
		aDMAPartitionCustomData.IsCrlCheck = false;
		return aDMAPartitionCustomData.Serialize();
	}

	internal override void AddAttributeFlows(MVConfiguration mvConfiguration, DSML dsmlMASchema, List<string> attributeInclusions)
	{
		mvConfiguration.AddIntrinsicPropertyMapping("dn", "distinguishedName", "domainDNS", "domain", ((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid());
		attributeInclusions.Add("name");
		mvConfiguration.AddPropertyMapping("name", "dc", "domainDNS", "domain", ((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid());
		mvConfiguration.AddConstantPropertyMapping("DomainInfo", "type", "domainDNS", "domain", ((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid());
		mvConfiguration.AddConstantPropertyMapping("1", "SPS-ObjectExists", "domainDNS", "domain", ((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid());
		attributeInclusions.Add("nETBIOSName");
		attributeInclusions.Add("nCName");
		mvConfiguration.AddPropertyMapping("nETBIOSName", "nETBIOSName", "crossRef", "crossref", ((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid());
		mvConfiguration.AddPropertyMapping("nCName", "nCName", "crossRef", "crossref", ((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid(), isIntrinsic: false, PropertyMappingType.ScriptedMapping, "ConvertToString:nCName,nCName");
		mvConfiguration.AddConstantPropertyMapping("1", "SPS-ObjectExists", "crossRef", "crossref", ((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid());
		ProfileTypePropertyManager profileTypeProperties = base.Parent.ProfilePropertyManager.GetProfileTypeProperties(ProfileType.User);
		string objectClassFromProfileType = UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.User, inMetaverse: false, originalMaConfiguration);
		string objectClassFromProfileType2 = UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.User, inMetaverse: true, originalMaConfiguration);
		DSMLObject dsmlObject = dsmlMASchema.FindObjectDefinition(objectClassFromProfileType);
		bool flag = DSML.DSMLObjectContainsAttribute(dsmlMASchema, dsmlObject, "msDS-SourceObjectDN");
		bool flag2 = DSML.DSMLObjectContainsAttribute(dsmlMASchema, dsmlObject, "proxyAddresses");
		bool flag3 = DSML.DSMLObjectContainsAttribute(dsmlMASchema, dsmlObject, "msOnline-UserPrincipalName");
		if (base.Type != ConnectionType.ActiveDirectoryResource)
		{
			mvConfiguration.AddIntrinsicPropertyMapping("dn", "distinguishedName", objectClassFromProfileType, objectClassFromProfileType2, ((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid());
			if (flag3)
			{
				UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, profileTypeProperties.GetPropertyByName("UserName"), "sAMAccountName", "msOnline-UserPrincipalName", usePropertyNameAsCDAttributeName: false, import: false, export: true, isLDAP: false, isOOB: true, dsmlMASchema);
				UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, profileTypeProperties.GetPropertyByName("SPS-UserPrincipalName"), "SPS-UserPrincipalName", "msOnline-UserPrincipalName", usePropertyNameAsCDAttributeName: false, import: false, export: true, isLDAP: false, isOOB: true, dsmlMASchema);
			}
			else
			{
				UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, profileTypeProperties.GetPropertyByName("UserName"), "sAMAccountName", usePropertyNameAsCDAttributeName: false, import: false, export: true, isLDAP: false, isOOB: true, dsmlMASchema);
				UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, profileTypeProperties.GetPropertyByName("SPS-UserPrincipalName"), "SPS-UserPrincipalName", "userPrincipalName", usePropertyNameAsCDAttributeName: false, import: false, export: true, isLDAP: false, isOOB: true, dsmlMASchema);
			}
			UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, profileTypeProperties.GetPropertyByName("SID"), "objectSid", usePropertyNameAsCDAttributeName: false, import: false, export: true, isLDAP: false, isOOB: true, dsmlMASchema);
			if (!spsClaimProviderTypeValue.Equals(ClaimsProviderConstants.Windows) && !string.IsNullOrEmpty(adClaimIDMapAttribute) && DSML.DSMLObjectContainsAttribute(dsmlMASchema, dsmlObject, adClaimIDMapAttribute))
			{
				UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, profileTypeProperties.GetPropertyByName("SPS-ClaimID"), "SPS-ClaimID", adClaimIDMapAttribute, usePropertyNameAsCDAttributeName: false, import: false, export: true, isLDAP: false, isOOB: true, dsmlMASchema);
			}
			AddClaimFlows(profileTypeProperties, mvConfiguration, attributeInclusions);
		}
		else if (!flag)
		{
			throw new InvalidOperationException();
		}
		if (base.Type != ConnectionType.ActiveDirectoryLogon)
		{
			AddCommonUserPropertiesAttributeFlows(profileTypeProperties, mvConfiguration, dsmlObject, dsmlMASchema, attributeInclusions, fisLDAP: false, flag2);
			UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, profileTypeProperties.GetPropertyByName("PreferredName"), "displayName", usePropertyNameAsCDAttributeName: false, import: false, export: true, isLDAP: false, isOOB: true, dsmlMASchema);
			UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, profileTypeProperties.GetPropertyByName("Department"), "department", usePropertyNameAsCDAttributeName: false, import: false, export: true, isLDAP: false, isOOB: true, dsmlMASchema);
			UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, profileTypeProperties.GetPropertyByName("PublicSiteRedirect"), "wWWHomePage", usePropertyNameAsCDAttributeName: false, import: false, export: true, isLDAP: false, isOOB: true, dsmlMASchema);
			if (flag)
			{
				UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, profileTypeProperties.GetPropertyByName("SPS-SourceObjectDN"), "msDS-SourceObjectDN", usePropertyNameAsCDAttributeName: false, import: false, export: true, isLDAP: false, isOOB: true, dsmlMASchema);
			}
			if (flag2)
			{
				attributeInclusions.Add("proxyAddresses");
				mvConfiguration.AddPropertyMapping("proxyAddresses", "SPS-SipAddress", "user", "person", ((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid(), isIntrinsic: false, PropertyMappingType.ScriptedMapping, "ProxyAddressesToSipAddress:proxyAddresses,SPS-SipAddress");
				DSML dsml = mvConfiguration.Schema;
				DSMLObject dsmlObject2 = dsml.FindObjectDefinition(objectClassFromProfileType2);
				if (DSML.EnsureAttributeInDSML(ref dsml, ref dsmlObject2, "mail", singleValued: true, DSMLSyntax.String))
				{
					mvConfiguration.Schema = dsml;
				}
				mvConfiguration.AddPropertyMapping("proxyAddresses", "mail", "user", "person", ((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid(), isIntrinsic: false, PropertyMappingType.ScriptedMapping, "ProxyAddressesToSmtpAddress:proxyAddresses,mail");
			}
		}
		if (flag && base.Type != ConnectionType.ActiveDirectoryResource)
		{
			mvConfiguration.AddPropertyMapping("msDS-SourceObjectDN", "sourceObjectDN", "user", "contact", ((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid());
			mvConfiguration.AddPropertyMapping("displayName", "displayName", "user", "contact", ((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid());
			mvConfiguration.AddPropertyMapping("sAMAccountName", "sAMAccountName", "user", "contact", ((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid());
			mvConfiguration.AddIntrinsicPropertyMapping("dn", "distinguishedName", "user", "contact", ((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid());
			mvConfiguration.AddConstantPropertyMapping("1", "SPS-ObjectExists", "user", "contact", ((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid());
		}
		if (!attributeInclusions.Contains("objectSid"))
		{
			attributeInclusions.Add("objectSid");
		}
		if (!attributeInclusions.Contains("displayName"))
		{
			attributeInclusions.Add("displayName");
		}
		attributeInclusions.Add("description");
		attributeInclusions.Add("url");
		attributeInclusions.Add("member");
		attributeInclusions.Add("groupType");
		mvConfiguration.AddIntrinsicPropertyMapping("dn", "distinguishedName", UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.Group, inMetaverse: false, originalMaConfiguration), UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.Group, inMetaverse: true, originalMaConfiguration), ((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid());
		mvConfiguration.AddPropertyMapping("objectSid", "objectSid", UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.Group, inMetaverse: false, originalMaConfiguration), UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.Group, inMetaverse: true, originalMaConfiguration), ((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid());
		mvConfiguration.AddPropertyMapping("displayName", "displayName", UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.Group, inMetaverse: false, originalMaConfiguration), UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.Group, inMetaverse: true, originalMaConfiguration), ((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid());
		mvConfiguration.AddPropertyMapping("description", "description", UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.Group, inMetaverse: false, originalMaConfiguration), UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.Group, inMetaverse: true, originalMaConfiguration), ((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid());
		mvConfiguration.AddPropertyMapping("url", "url", UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.Group, inMetaverse: false, originalMaConfiguration), UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.Group, inMetaverse: true, originalMaConfiguration), ((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid());
		mvConfiguration.AddPropertyMapping("member", "member", UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.Group, inMetaverse: false, originalMaConfiguration), UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.Group, inMetaverse: true, originalMaConfiguration), ((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid());
		mvConfiguration.AddPropertyMapping("groupType", "groupType", UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.Group, inMetaverse: false, originalMaConfiguration), UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.Group, inMetaverse: true, originalMaConfiguration), ((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid());
		UserProfileConfigManager.CreateInternalStringConstantAttributeMapping(mvConfiguration, originalMaConfiguration, ProfileType.Group, "SPS-ObjectExists", "1");
		DSML dsml2 = mvConfiguration.Schema;
		string objectClassFromProfileType3 = UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.Group, inMetaverse: true, originalMaConfiguration);
		DSMLObject dsmlObject3 = dsml2.FindObjectDefinition(objectClassFromProfileType3);
		if (DSML.EnsureAttributeInDSML(ref dsml2, ref dsmlObject3, "mail", singleValued: true, DSMLSyntax.String))
		{
			mvConfiguration.Schema = dsml2;
		}
		string objectClassFromProfileType4 = UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.Group, inMetaverse: false, originalMaConfiguration);
		DSMLObject dsmlObject4 = dsmlMASchema.FindObjectDefinition(objectClassFromProfileType4);
		if (DSML.DSMLObjectContainsAttribute(dsmlMASchema, dsmlObject4, "hideDLMembership"))
		{
			attributeInclusions.Add("hideDLMembership");
		}
		if (string.IsNullOrEmpty(objectClassFromProfileType3) || string.IsNullOrEmpty(objectClassFromProfileType4))
		{
			return;
		}
		dsmlObject3 = dsml2.FindObjectDefinition(objectClassFromProfileType3);
		DSMLObject dSMLObject = dsmlMASchema.FindObjectDefinition(objectClassFromProfileType4);
		if (dsmlObject3 == null || dSMLObject == null)
		{
			return;
		}
		DSMLAttribute dSMLAttribute = dsmlMASchema.FindAttributeDefinition("mail");
		if (dSMLAttribute != null && dsmlObject3.Attributes.ContainsKey("#mail") && dSMLObject.Attributes.ContainsKey("#" + dSMLAttribute.ID))
		{
			if (!attributeInclusions.Contains("mail"))
			{
				attributeInclusions.Add("mail");
			}
			mvConfiguration.AddPropertyMapping("mail", "mail", UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.Group, inMetaverse: false, originalMaConfiguration), UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.Group, inMetaverse: true, originalMaConfiguration), ((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid());
		}
	}

	internal override void AddJoinsAndProjections(DSML dsmlMASchema)
	{
		string objectClassFromProfileType = UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.User, inMetaverse: false, originalMaConfiguration);
		string objectClassFromProfileType2 = UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.User, inMetaverse: true, originalMaConfiguration);
		if (base.Type == ConnectionType.ActiveDirectoryResource)
		{
			originalMaConfiguration.AddJoinProfile(objectClassFromProfileType, objectClassFromProfileType2, "msDS-SourceObjectDN", "distinguishedName");
		}
		else
		{
			originalMaConfiguration.AddProjection(objectClassFromProfileType, objectClassFromProfileType2, fScripted: true);
		}
		if (!(base.Parent.UserProfileApplicationProxy != null) || !base.Parent.UserProfileApplicationProxy.IsUsersOnlyILMImport)
		{
			originalMaConfiguration.AddProjection("group", "group", fScripted: true);
		}
		originalMaConfiguration.AddProjection("domainDNS", "domain", fScripted: false);
		DSMLObject dSMLObject = dsmlMASchema.FindObjectDefinition("contact");
		if (dSMLObject != null && DSML.DSMLObjectContainsAttribute(dsmlMASchema, dSMLObject, "msDS-SourceObjectDN"))
		{
			originalMaConfiguration.AddJoinProfile("contact", "", "msDS-SourceObjectDN", "distinguishedName");
		}
		originalMaConfiguration.AddProjection("crossRef", "crossref", fScripted: false);
	}
}
