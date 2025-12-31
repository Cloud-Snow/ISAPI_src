using System;
using System.Collections.Generic;
using System.Configuration;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Cryptography.X509Certificates;
using System.Security.Permissions;
using System.Security.Principal;
using System.ServiceModel;
using Microsoft.SharePoint.Administration.AccessControl;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

[Guid("0BF643A0-F042-45E3-A7B8-B8E473901BBA")]
[SPIisWebServiceBehavior]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SPIisWebServiceApplication : SPServiceApplication, ISharedServiceApplication, IBackupRestore
{
	private const int MaxCommentLength = 256;

	[Persisted]
	private SPIisWebServiceEndpoint m_DefaultEndpoint;

	[Persisted]
	private bool m_Shared;

	[Persisted]
	private string m_Comments;

	[Persisted]
	private Uri m_TermsOfServiceUri;

	[Persisted]
	private string m_SerializedAcl;

	[Persisted]
	private SPIisWebServiceApplicationPool m_ApplicationPool;

	private SPIisWebServiceApplicationAcl m_Acl;

	private bool m_ProvisioningRequired;

	private IisWebServiceApplicationBackupBehaviorAttribute m_BackupBehaviorAttribute;

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.SPIisWebServiceApplication" />.</returns>
	public new static SPIisWebServiceApplication Current => SPServiceApplication.Current as SPIisWebServiceApplication;

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	protected abstract string InstallPath { get; }

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	protected abstract string VirtualPath { get; }

	public string IisVirtualDirectoryPath => ServiceSettings.IisSiteName + "\\" + IisApplicationName;

	protected virtual string DefaultEndpointName => string.Empty;

	internal string InternalServicePath => VirtualPath;

	internal virtual string IisApplicationName => base.Id.ToString("N");

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.SPIisWebServiceApplicationPool" />.</returns>
	public virtual SPIisWebServiceApplicationPool ApplicationPool
	{
		get
		{
			return m_ApplicationPool;
		}
		set
		{
			if (null == value)
			{
				throw new ArgumentNullException("value");
			}
			m_ProvisioningRequired = true;
			m_ApplicationPool = value;
		}
	}

	internal X509Certificate2 ServiceCertificate => ServiceSettings.LocalSslCertificate;

	public override SPAdministrationLink PermissionsLink => new SPAdministrationLink("/_admin/ServiceApplicationPermissions.aspx?id=" + base.Id.ToString("N") + "&PermissionType=Security");

	internal SPIisWebServiceSettings ServiceSettings => ((SPIisWebService)base.Service).Settings;

	/// <returns>Returns <see cref="T:System.Collections.Generic.IEnumerable`1" />.</returns>
	public virtual IEnumerable<IServiceEndpoint> Endpoints
	{
		get
		{
			SPIisWebServiceEndpointCollection endpoints = new SPIisWebServiceEndpointCollection(this);
			foreach (SPIisWebServiceEndpoint item in endpoints)
			{
				yield return item;
			}
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.SPIisWebServiceEndpoint" />.</returns>
	public virtual SPIisWebServiceEndpoint DefaultEndpoint
	{
		get
		{
			SPIisWebServiceEndpoint sPIisWebServiceEndpoint = m_DefaultEndpoint;
			if (null == sPIisWebServiceEndpoint)
			{
				sPIisWebServiceEndpoint = GetChild<SPIisWebServiceEndpoint>(DefaultEndpointName);
			}
			return sPIisWebServiceEndpoint;
		}
		set
		{
			if (null == value)
			{
				throw new ArgumentNullException("value");
			}
			m_DefaultEndpoint = value;
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.IServiceEndpoint" />.</returns>
	IServiceEndpoint ISharedServiceApplication.DefaultEndpoint
	{
		get
		{
			return DefaultEndpoint;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			SPIisWebServiceEndpoint sPIisWebServiceEndpoint = value as SPIisWebServiceEndpoint;
			if (null == sPIisWebServiceEndpoint)
			{
				throw new NotSupportedException();
			}
			DefaultEndpoint = sPIisWebServiceEndpoint;
		}
	}

	/// <returns>Returns <see cref="T:System.Uri" />.</returns>
	public virtual Uri Uri => new SPLoadBalancedUri(this);

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public virtual bool Shared
	{
		get
		{
			return m_Shared;
		}
		set
		{
			m_Shared = value;
		}
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public virtual string Comments
	{
		get
		{
			return m_Comments;
		}
		set
		{
			if (value != null && value.Length > 256)
			{
				throw new ArgumentOutOfRangeException();
			}
			m_Comments = value;
		}
	}

	/// <returns>Returns <see cref="T:System.Uri" />.</returns>
	public virtual Uri TermsOfServiceUri
	{
		get
		{
			return m_TermsOfServiceUri;
		}
		set
		{
			m_TermsOfServiceUri = value;
		}
	}

	internal SPIisWebServiceApplicationAcl InternalAcl => m_Acl;

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.AccessControl.SPNamedIisWebServiceApplicationRights" />.</returns>
	protected virtual SPNamedIisWebServiceApplicationRights[] AccessRights => new SPNamedIisWebServiceApplicationRights[1] { SPNamedIisWebServiceApplicationRights.FullControl };

	internal IisWebServiceApplicationBackupBehaviorAttribute BackupBehavior
	{
		get
		{
			if (m_BackupBehaviorAttribute == null)
			{
				m_BackupBehaviorAttribute = Attribute.GetCustomAttribute(GetType(), typeof(IisWebServiceApplicationBackupBehaviorAttribute)) as IisWebServiceApplicationBackupBehaviorAttribute;
				if (m_BackupBehaviorAttribute == null)
				{
					m_BackupBehaviorAttribute = new IisWebServiceApplicationBackupBehaviorAttribute(initialFlagValue: false);
				}
				m_BackupBehaviorAttribute.SetServiceApplication(this);
			}
			return m_BackupBehaviorAttribute;
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	bool IBackupRestore.CanSelectForBackup
	{
		get
		{
			return BackupBehavior.CanSelectForBackup;
		}
		set
		{
		}
	}

	/// <returns>Returns <see cref="T:System.UInt64" />.</returns>
	ulong IBackupRestore.DiskSizeRequired => BackupBehavior.DiskSizeRequired;

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	bool IBackupRestore.CanSelectForRestore
	{
		get
		{
			return BackupBehavior.CanSelectForRestore;
		}
		set
		{
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	bool IBackupRestore.CanRenameOnRestore => BackupBehavior.CanRenameOnRestore;

	protected SPIisWebServiceApplication()
	{
	}

	/// <param name="name"></param>
	/// <param name="service"></param>
	/// <param name="applicationPool"></param>
	protected SPIisWebServiceApplication(string name, SPIisWebService service, SPIisWebServiceApplicationPool applicationPool)
		: base(name, service)
	{
		if (null == applicationPool)
		{
			throw new ArgumentNullException("applicationPool");
		}
		m_Shared = false;
		m_Comments = null;
		m_TermsOfServiceUri = null;
		m_ApplicationPool = applicationPool;
		m_Acl = null;
	}

	/// <param name="serviceHost"></param>
	/// <param name="authenticationMode"></param>
	public static void ConfigureServiceHost(ServiceHostBase serviceHost, SPServiceAuthenticationMode authenticationMode)
	{
		if (serviceHost == null)
		{
			throw new ArgumentNullException("serviceHost");
		}
		serviceHost.Configure(authenticationMode);
	}

	/// <param name="processSecurityIdentifier"></param>
	protected virtual void OnProcessIdentityChanged(SecurityIdentifier processSecurityIdentifier)
	{
		SPProcessIdentity.GrantAccessToConfigurationDatabaseStoredProcedures(processSecurityIdentifier, base.Farm);
	}

	internal void RaiseOnProcessIdentityChangedEvent(SecurityIdentifier processSecurityIdentifier)
	{
		ULS.SendTraceTag(1718039654u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Raising the OnProcessIdentityChanged event for service application with name '{0}' and type '{1}'.", base.Name, GetType().FullName);
		OnProcessIdentityChanged(processSecurityIdentifier);
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.SPIisWebServiceEndpoint" />.</returns>
	/// <param name="name"></param>
	/// <param name="bindingType"></param>
	public virtual SPIisWebServiceEndpoint AddServiceEndpoint(string name, SPIisWebServiceBindingType bindingType)
	{
		return AddServiceEndpoint(name, bindingType, null);
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.SPIisWebServiceEndpoint" />.</returns>
	/// <param name="name"></param>
	/// <param name="bindingType"></param>
	/// <param name="relativeAddress"></param>
	public virtual SPIisWebServiceEndpoint AddServiceEndpoint(string name, SPIisWebServiceBindingType bindingType, string relativeAddress)
	{
		if (name == null)
		{
			throw new ArgumentOutOfRangeException("name");
		}
		string bindingName = SPIisWebServiceSettings.GetBindingName(bindingType);
		if (string.IsNullOrEmpty(bindingName))
		{
			throw new ArgumentOutOfRangeException("bindingType");
		}
		SPIisWebServiceEndpoint sPIisWebServiceEndpoint = new SPIisWebServiceEndpoint(name, this, bindingName, relativeAddress);
		sPIisWebServiceEndpoint.Update();
		return sPIisWebServiceEndpoint;
	}

	public override void Provision()
	{
		RaiseOnProcessIdentityChangedEvent(m_ApplicationPool.GetSecurityIdentifier());
		SPIisWebServiceEndpointCollection sPIisWebServiceEndpointCollection = new SPIisWebServiceEndpointCollection(this);
		if (sPIisWebServiceEndpointCollection.Count == 0)
		{
			ULS.SendTraceTag(1718039655u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Creating a default http endpoint for service application with name '{0}' and type '{1}'.", base.Name, GetType().FullName);
			SPIisWebServiceEndpoint sPIisWebServiceEndpoint = new SPIisWebServiceEndpoint(DefaultEndpointName, this, SPIisWebServiceSettings.GetBindingName(SPIisWebServiceBindingType.Http), null);
			sPIisWebServiceEndpoint.Update();
		}
		if (SPServerRoleManager.IsMinRoleFeatureEnabled() && !base.Service.AutoProvision)
		{
			base.Service.AutoProvision = true;
			base.Service.Update();
		}
		ProvisionInstances();
		base.Provision();
	}

	public override void Unprovision(bool deleteData)
	{
		if (SPServerRoleManager.IsMinRoleFeatureEnabled() && base.Service.AutoProvision && base.Service.Applications.Count == 1)
		{
			base.Service.AutoProvision = false;
			base.Service.Update();
		}
		UnprovisionInstances();
		base.Unprovision(deleteData);
	}

	public override void Update()
	{
		base.Update();
		if (!m_ProvisioningRequired)
		{
			return;
		}
		m_ProvisioningRequired = false;
		if (base.Status != SPObjectStatus.Online)
		{
			return;
		}
		ProvisionInstances();
		SPIisWebServiceApplicationPool applicationPool = ApplicationPool;
		if (null != applicationPool)
		{
			SecurityIdentifier securityIdentifier = applicationPool.GetSecurityIdentifier();
			if (null != securityIdentifier)
			{
				RaiseOnProcessIdentityChangedEvent(securityIdentifier);
			}
		}
	}

	public override void Delete()
	{
		m_DefaultEndpoint = null;
		base.Update();
		SPIisWebServiceEndpointCollection sPIisWebServiceEndpointCollection = new SPIisWebServiceEndpointCollection(this);
		foreach (SPIisWebServiceEndpoint item in sPIisWebServiceEndpointCollection)
		{
			item.Delete();
		}
		base.Delete();
	}

	protected override void OnDeserialization()
	{
		base.OnDeserialization();
		InitializeAcl();
	}

	private void InitializeAcl()
	{
		if (!string.IsNullOrEmpty(m_SerializedAcl))
		{
			m_Acl = new SPIisWebServiceApplicationAcl(m_SerializedAcl);
			return;
		}
		SPIisWebServiceApplicationSecurity sPIisWebServiceApplicationSecurity = new SPIisWebServiceApplicationSecurity(AccessRights, new SPIisWebServiceApplicationAcl());
		AddDefaultAccessRules(sPIisWebServiceApplicationSecurity);
		m_Acl = (SPIisWebServiceApplicationAcl)sPIisWebServiceApplicationSecurity.ToAcl();
	}

	private void AddDefaultAccessRules(SPIisWebServiceApplicationSecurity security)
	{
		if (security == null)
		{
			throw new ArgumentNullException("security");
		}
		SPClaim claim = SPSystemClaimProvider.CreateFarmClaim(base.Farm.Id);
		security.SetAccessRule(new SPAclAccessRule<SPIisWebServiceApplicationRights>(claim, SPIisWebServiceApplicationRights.FullControl));
	}

	/// <returns>Returns <see cref="T:System.Configuration.Configuration" />.</returns>
	protected Configuration OpenInstanceConfiguration()
	{
		return ServiceSettings.OpenConfiguration(IisApplicationName);
	}

	/// <param name="serviceInstance"></param>
	protected override void ProvisionLocal(SPServiceInstance serviceInstance)
	{
		if (null == serviceInstance)
		{
			throw new ArgumentNullException("serviceInstance");
		}
		if (!(serviceInstance is SPIisWebServiceInstance))
		{
			throw new InvalidOperationException(SPResource.GetString("TypeNotSupported"));
		}
		base.ProvisionLocal(serviceInstance);
		ProvisionApplicationInstance();
		ProvisionApplicationInstanceSettings();
	}

	/// <param name="serviceInstance"></param>
	protected override void UnprovisionLocal(SPServiceInstance serviceInstance)
	{
		if (null == serviceInstance)
		{
			throw new ArgumentNullException("serviceInstance");
		}
		SPIisManager.UnprovisionApplication(ServiceSettings.IisSiteName, "/" + IisApplicationName, removeApplicationPool: true);
		base.UnprovisionLocal(serviceInstance);
	}

	private void ProvisionApplicationInstance()
	{
		string text = null;
		m_ApplicationPool.ProvisionLocal();
		text = m_ApplicationPool.IisObjectName;
		SPIisApplicationSettings sPIisApplicationSettings = new SPIisApplicationSettings();
		sPIisApplicationSettings.EnabledProtocols.Clear();
		foreach (SPIisWebServiceEndpoint endpoint in Endpoints)
		{
			SPIisBinding binding = endpoint.Binding;
			if (binding != null)
			{
				sPIisApplicationSettings.EnabledProtocols.Add(binding.Protocol);
			}
		}
		SPIisManager.ProvisionApplication(ServiceSettings.IisSiteName, "/" + IisApplicationName, InstallPath, text, sPIisApplicationSettings);
	}

	private void ProvisionApplicationInstanceSettings()
	{
		Configuration configuration = OpenInstanceConfiguration();
		if (configuration == null)
		{
			throw new InvalidOperationException(SPResource.GetString("WebServiceInstanceConfigurationNotFound"));
		}
		ULS.SendTraceTag(1970102644u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Verbose, "Opened web.config at '{0}'.", configuration.FilePath);
		bool flag = false;
		SPServiceApplicationConfigurationSection sPServiceApplicationConfigurationSection = (SPServiceApplicationConfigurationSection)configuration.GetSection("microsoft.sharepoint/serviceApplications");
		if (sPServiceApplicationConfigurationSection == null)
		{
			throw new InvalidOperationException(SPResource.GetString("ServiceApplicationConfigurationSectionNotFound"));
		}
		if (sPServiceApplicationConfigurationSection.ApplicationId != base.Id)
		{
			ULS.SendTraceTag(1970102646u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Updating web service application id to '{0}' for web.config '{1}'.", base.Id, configuration.FilePath);
			sPServiceApplicationConfigurationSection.ApplicationId = base.Id;
			flag = true;
		}
		if (flag)
		{
			ULS.SendTraceTag(1970102647u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Updating web.config '{0}' for web service application '{1}' ({2}).", configuration.FilePath, base.Name, IisApplicationName);
			configuration.Save();
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="proxy"></param>
	public override bool IsConnected(SPServiceApplicationProxy proxy)
	{
		SPIisWebServiceApplicationProxy sPIisWebServiceApplicationProxy = proxy as SPIisWebServiceApplicationProxy;
		if (null == sPIisWebServiceApplicationProxy)
		{
			return false;
		}
		bool result = false;
		Uri serviceEndpointUri = sPIisWebServiceApplicationProxy.ServiceEndpointUri;
		if (serviceEndpointUri.AbsoluteUri.IndexOf(base.Id.ToString(), StringComparison.OrdinalIgnoreCase) > 0 || serviceEndpointUri.AbsoluteUri.IndexOf(base.Id.ToString("N"), StringComparison.OrdinalIgnoreCase) > 0)
		{
			return true;
		}
		foreach (SPIisWebServiceEndpoint endpoint in Endpoints)
		{
			if (endpoint.Uri == serviceEndpointUri)
			{
				result = true;
				break;
			}
		}
		return result;
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="rights"></param>
	protected virtual bool CheckAccess(SPIisWebServiceApplicationRights rights)
	{
		using (new SPMonitoredScope("SPIisWebServiceApplication.CheckAccess"))
		{
			SPIisWebServiceApplicationAcl acl = m_Acl;
			if (m_Acl == null)
			{
				return false;
			}
			return acl.DoesUserHavePermissions(rights);
		}
	}

	/// <param name="rights"></param>
	protected virtual void DemandAccess(SPIisWebServiceApplicationRights rights)
	{
		if (!CheckAccess(rights))
		{
			throw new SecurityException();
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.AccessControl.SPIisWebServiceApplicationSecurity" />.</returns>
	public virtual SPIisWebServiceApplicationSecurity GetAccessControl()
	{
		SPIisWebServiceApplicationAcl acl = new SPIisWebServiceApplicationAcl(m_SerializedAcl);
		SPIisWebServiceApplicationSecurity sPIisWebServiceApplicationSecurity = new SPIisWebServiceApplicationSecurity(AccessRights, acl);
		if (string.IsNullOrEmpty(m_SerializedAcl))
		{
			AddDefaultAccessRules(sPIisWebServiceApplicationSecurity);
		}
		return sPIisWebServiceApplicationSecurity;
	}

	/// <param name="security"></param>
	public virtual void SetAccessControl(SPIisWebServiceApplicationSecurity security)
	{
		if (base.PersistedStoreProvider != null && !base.PersistedStoreProvider.DoesCurrentUserHaveWritePermission(this))
		{
			throw new SecurityException(SPResource.GetString("AccessDenied"));
		}
		if (security == null)
		{
			throw new ArgumentNullException("security");
		}
		string serializedAcl = null;
		SPIisWebServiceApplicationAcl sPIisWebServiceApplicationAcl = (SPIisWebServiceApplicationAcl)security.ToAcl();
		if (sPIisWebServiceApplicationAcl != null)
		{
			serializedAcl = sPIisWebServiceApplicationAcl.Serialize();
		}
		string serializedAcl2 = m_SerializedAcl;
		try
		{
			m_SerializedAcl = serializedAcl;
			Update();
		}
		catch
		{
			m_SerializedAcl = serializedAcl2;
			throw;
		}
		m_Acl = sPIisWebServiceApplicationAcl;
	}

	protected internal override bool MigrateUserAccount(Guid subscriptionId, string oldPrincipalName, string newPrincipalName, IEnumerable<byte[]> allowedOldBinaryIds, byte[] newBinaryId)
	{
		SPIisWebServiceApplicationAcl sPIisWebServiceApplicationAcl = (SPIisWebServiceApplicationAcl)GetAccessControl().ToAcl();
		bool flag = sPIisWebServiceApplicationAcl.MigrateUserAccount(oldPrincipalName, newPrincipalName, allowedOldBinaryIds);
		if (flag)
		{
			SPIisWebServiceApplicationSecurity accessControl = new SPIisWebServiceApplicationSecurity(AccessRights, sPIisWebServiceApplicationAcl);
			SetAccessControl(accessControl);
		}
		bool result = base.MigrateUserAccount(subscriptionId, oldPrincipalName, newPrincipalName, allowedOldBinaryIds, newBinaryId);
		if (!flag)
		{
			return result;
		}
		return true;
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="sender"></param>
	/// <param name="info"></param>
	bool IBackupRestore.OnAbort(object sender, SPBackupRestoreInformation info)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		return BackupBehavior.OnAbort(sender, info);
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="sender"></param>
	/// <param name="info"></param>
	bool IBackupRestore.OnPrepareBackup(object sender, SPBackupInformation info)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		info.SetParameter("SPName", base.Name);
		SPServiceBackupRestoreUtilities.StoreObjectParentInformation(info, base.Parent);
		SPServiceBackupRestoreUtilities.StoreApplicationPoolInformation(info, ApplicationPool);
		SPServiceBackupRestoreUtilities.StoreDefaultEndpointName(info, this);
		SPServiceBackupRestoreUtilities.StoreFarmIdentifierClaim(info, base.Farm);
		return BackupBehavior.OnPrepareBackup(sender, info);
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="sender"></param>
	/// <param name="info"></param>
	bool IBackupRestore.OnBackup(object sender, SPBackupInformation info)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		return BackupBehavior.OnBackup(sender, info);
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="sender"></param>
	/// <param name="info"></param>
	bool IBackupRestore.OnBackupComplete(object sender, SPBackupInformation info)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		return BackupBehavior.OnBackupComplete(sender, info);
	}

	/// <param name="parent"></param>
	void IBackupRestore.AddBackupObjects(SPBackupRestoreObject parent)
	{
		if (parent == null)
		{
			throw new ArgumentNullException("parent");
		}
		if (BackupBehavior.SupportsBackupRestore)
		{
			SPBackupRestoreObject sPBackupRestoreObject = parent.AddChild(this);
			string text = TypeName;
			if (string.IsNullOrEmpty(text))
			{
				text = GetType().Name;
			}
			sPBackupRestoreObject.Information.SetParameter("SPDescription", SPResource.GetString("SSVCBRApplicationAndProxyDescription", text));
			SPServiceBackupRestoreUtilities.AddEndpointsToBackupTree(sPBackupRestoreObject, this);
			SPServiceBackupRestoreUtilities.AddDatabasesToBackupTree(sPBackupRestoreObject, this);
			BackupBehavior.AddChildObjects(sPBackupRestoreObject);
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="sender"></param>
	/// <param name="info"></param>
	bool IBackupRestore.OnPreRestore(object sender, SPRestoreInformation info)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		return BackupBehavior.OnPreRestore(sender, info);
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="sender"></param>
	/// <param name="info"></param>
	bool IBackupRestore.OnRestore(object sender, SPRestoreInformation info)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		SPService sPService = SPServiceBackupRestoreUtilities.RetrieveApplicationParent(info);
		if (null == sPService)
		{
			throw new SPException(SPResource.GetString("SSVCBRObjectParentNotFound"));
		}
		if (SPRestoreMethodType.New == info.RestoreMethod)
		{
			SPServiceBackupRestoreUtilities.RenameApplication(info, sPService);
			info.Log(SPBackupRestoreLogSeverity.Verbose, SPResource.GetString("SSVCBRApplicationSuccessfullyRenamed", base.Name));
		}
		info.ChangePersistedObjectParentId(sPService.Id);
		if (!BackupBehavior.OnRestore(sender, info))
		{
			return false;
		}
		Update(ensure: true);
		return true;
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="sender"></param>
	/// <param name="info"></param>
	bool IBackupRestore.OnPostRestore(object sender, SPRestoreInformation info)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		ApplicationPool = SPServiceBackupRestoreUtilities.RetrieveOrCreateApplicationPool(info);
		SPServiceBackupRestoreUtilities.AttachDatabases(info, this);
		SPServiceBackupRestoreUtilities.RestoreAdministrationAcl(info, this);
		SPServiceBackupRestoreUtilities.RestorePermissionsAcl(info, this);
		if (!BackupBehavior.OnPostRestore(sender, info))
		{
			return false;
		}
		Update();
		SPServiceBackupRestoreUtilities.AttachServiceEndpoints(info, this);
		Provision();
		return true;
	}
}
