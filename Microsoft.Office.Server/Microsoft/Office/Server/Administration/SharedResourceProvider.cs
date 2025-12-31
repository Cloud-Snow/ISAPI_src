using System;
using System.Collections;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Principal;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Administration;

[Guid("9D95E78B-FA6F-4349-AD9A-43BD3EF44E99")]
[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true, ApplyToMembers = false)]
[Obsolete("Deprecated object. Do not use except for upgrade scenarios.", false)]
[Upgradable]
internal sealed class SharedResourceProvider : SPPersistedObject
{
	[Persisted]
	private string m_ApplicationName;

	[Persisted]
	private SharedDatabase m_SharedServiceDatabase;

	[Persisted]
	private Guid m_AdministrationSiteId;

	[Persisted]
	private bool m_UseHttpsForWebServices;

	[Persisted]
	private string m_SecurityXml;

	[Persisted]
	private Guid m_AdministrationWebApplicationId;

	[Persisted]
	private Guid m_SharedServiceDatabaseId;

	[Persisted]
	private bool m_NeedsRestore;

	[Persisted]
	private byte[] m_TripleDESKey;

	[Persisted]
	private string m_LastProvisioningExceptionMessage;

	[Persisted]
	private string m_LastProvisioningExceptionDetail;

	private SPProcessIdentity m_ProcessIdentity;

	public Guid ApplicationId => new Guid(m_ApplicationName);

	internal string ApplicationName
	{
		get
		{
			return m_ApplicationName;
		}
		set
		{
			m_ApplicationName = value;
		}
	}

	public override string TypeName => StringResourceManager.GetString("SharedResourceProviderTypeName");

	public SharedDatabase ServiceDatabase
	{
		get
		{
			return m_SharedServiceDatabase;
		}
		set
		{
			m_SharedServiceDatabase = value;
		}
	}

	public Guid AdministrationSiteId => m_AdministrationSiteId;

	internal bool NeedsRestore
	{
		get
		{
			return m_NeedsRestore;
		}
		set
		{
			m_NeedsRestore = value;
		}
	}

	internal byte[] TripleDESKey => m_TripleDESKey;

	public string UserName
	{
		get
		{
			SPProcessIdentity processIdentity = GetProcessIdentity();
			if (null == processIdentity)
			{
				return null;
			}
			return processIdentity.Username;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			SecurityIdentifier securityIdentifier = (SecurityIdentifier)new NTAccount(value).Translate(typeof(SecurityIdentifier));
			IdentityType identityType = ((!securityIdentifier.IsWellKnown(WellKnownSidType.LocalSystemSid)) ? (securityIdentifier.IsWellKnown(WellKnownSidType.LocalServiceSid) ? IdentityType.LocalService : ((!securityIdentifier.IsWellKnown(WellKnownSidType.NetworkServiceSid)) ? IdentityType.SpecificUser : IdentityType.NetworkService)) : IdentityType.LocalSystem);
			if (null == m_ProcessIdentity)
			{
				m_ProcessIdentity = EnsureProcessIdentity();
			}
			m_ProcessIdentity.CurrentIdentityType = identityType;
			if (IdentityType.SpecificUser == identityType)
			{
				m_ProcessIdentity.Username = value;
			}
		}
	}

	public string Password
	{
		internal get
		{
			SPProcessIdentity processIdentity = GetProcessIdentity();
			if (null == processIdentity)
			{
				return null;
			}
			return SPSecureString.ToString(processIdentity.SecurePassword);
		}
		set
		{
			if (null == m_ProcessIdentity)
			{
				m_ProcessIdentity = EnsureProcessIdentity();
			}
			m_ProcessIdentity.SecurePassword = SPSecureString.FromString(value);
		}
	}

	public SecureString SecurePassword
	{
		get
		{
			SPProcessIdentity processIdentity = GetProcessIdentity();
			if (null == processIdentity)
			{
				return null;
			}
			return processIdentity.SecurePassword;
		}
	}

	private IdentityType IdentityType
	{
		get
		{
			SPProcessIdentity processIdentity = GetProcessIdentity();
			if (null == processIdentity)
			{
				return IdentityType.SpecificUser;
			}
			return processIdentity.CurrentIdentityType;
		}
	}

	public bool UseHttpsForWebServices
	{
		get
		{
			return m_UseHttpsForWebServices;
		}
		set
		{
			m_UseHttpsForWebServices = value;
		}
	}

	public IEnumerable WebApplications => GetWebApplications(AssociationType.Explicit | AssociationType.ImplicitDefault);

	public SharedResourceProvider()
	{
	}

	internal SharedResourceProvider(string name, SPFarm farm, string userName, string password, SPWebApplication administrationWebApplication, SharedDatabase sharedServiceDatabase)
		: base(name, farm)
	{
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		if (null == farm)
		{
			throw new ArgumentNullException("farm");
		}
		if (userName == null)
		{
			throw new ArgumentNullException("userName");
		}
		if (null == administrationWebApplication)
		{
			throw new ArgumentNullException("administrationWebApplication");
		}
		if (null == sharedServiceDatabase)
		{
			throw new ArgumentNullException("sharedServiceDatabase");
		}
		m_ApplicationName = Guid.NewGuid().ToString("D");
		m_AdministrationWebApplicationId = administrationWebApplication.Id;
		m_SharedServiceDatabase = sharedServiceDatabase;
		UserName = userName;
		Password = password;
		base.Status = SPObjectStatus.Provisioning;
	}

	private SPProcessIdentity GetProcessIdentity()
	{
		SPProcessIdentity sPProcessIdentity = m_ProcessIdentity;
		if (null == sPProcessIdentity)
		{
			SPProcessIdentityCollection sPProcessIdentityCollection = new SPProcessIdentityCollection(this);
			sPProcessIdentity = sPProcessIdentityCollection.GetValue<SPProcessIdentity>();
		}
		return sPProcessIdentity;
	}

	private SPProcessIdentity EnsureProcessIdentity()
	{
		SPProcessIdentityCollection sPProcessIdentityCollection = new SPProcessIdentityCollection(this);
		SPProcessIdentity sPProcessIdentity = sPProcessIdentityCollection.GetValue<SPProcessIdentity>();
		if (null == sPProcessIdentity)
		{
			sPProcessIdentity = new SPProcessIdentity(string.Empty, this);
			sPProcessIdentity.CurrentIdentityType = IdentityType.SpecificUser;
		}
		return sPProcessIdentity;
	}

	public override void Update()
	{
		base.Update();
		if (null != m_ProcessIdentity)
		{
			m_ProcessIdentity.Update();
			m_ProcessIdentity = null;
		}
	}

	internal void BaseDelete()
	{
		base.Delete();
	}

	internal IEnumerable GetWebApplications(AssociationType association)
	{
		ServerFarm serverFarm = ServerFarm.Open(base.Farm);
		SharedResourceProviderCollection srpCollection = serverFarm.SharedResourceProviders;
		SharedResourceProvider defaultSrp = serverFarm.DefaultSharedResourceProvider;
		SharedResourceProvider childSrp = serverFarm.ChildSharedResourceProvider;
		bool isDefaultSrp = null != defaultSrp && base.Id == defaultSrp.Id;
		bool isChildSrp = null != childSrp && base.Id == childSrp.Id;
		SPWebService wssService = base.Farm.Services.GetValue<SPWebService>();
		if (!(null != wssService))
		{
			yield break;
		}
		SPWebApplicationCollection webApplications = new SPWebApplicationCollection(wssService);
		foreach (SPWebApplication webApplication in webApplications)
		{
			if (webApplication.Status == SPObjectStatus.Online)
			{
				SharedResourceProvider srp = srpCollection[webApplication];
				if ((AssociationType.Explicit == (association & AssociationType.Explicit) && null != srp && srp.Id == base.Id) || (AssociationType.ImplicitDefault == (association & AssociationType.ImplicitDefault) && null == srp && isDefaultSrp) || (AssociationType.ImplicitChild == (association & AssociationType.ImplicitChild) && isChildSrp && serverFarm.IsChildWebApplication(webApplication)))
				{
					yield return webApplication;
				}
			}
		}
	}
}
