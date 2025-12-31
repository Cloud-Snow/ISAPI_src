using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy.ContentTypeSync.Internal;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.SharePoint.Taxonomy;

[Guid("361789E9-7EFB-4b5a-AC08-2526ECA608B9")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class MetadataWebService : SPIisWebService, IServiceAdministration, IBackupRestore
{
	public override string TypeName => Resources.GetString("ServiceName");

	public override string Description => Resources.GetString("ServiceDescription");

	bool IBackupRestore.CanRenameOnRestore => false;

	bool IBackupRestore.CanSelectForBackup
	{
		get
		{
			return true;
		}
		set
		{
		}
	}

	bool IBackupRestore.CanSelectForRestore
	{
		get
		{
			return true;
		}
		set
		{
		}
	}

	ulong IBackupRestore.DiskSizeRequired => 0uL;

	public MetadataWebService()
	{
	}

	internal MetadataWebService(SPFarm farm)
		: base(farm)
	{
	}

	internal MetadataWebService(string name, SPFarm farm)
		: base(farm)
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public SPServiceApplication CreateApplication(string name, Type serviceApplicationType, SPServiceProvisioningContext provisioningContext)
	{
		CommonUtilities.ConfirmNotNullOrEmpty(name, "name");
		if (serviceApplicationType != typeof(MetadataWebServiceApplication))
		{
			throw new NotSupportedException();
		}
		SPDatabaseParameters databaseParameters = SPDatabaseParameters.CreateParameters(name, SPDatabaseParameterOptions.GenerateUniqueName);
		MetadataWebServiceApplication metadataWebServiceApplication = base.Farm.GetObject(name, base.Id, serviceApplicationType) as MetadataWebServiceApplication;
		if (null == metadataWebServiceApplication)
		{
			SPIisWebServiceApplicationPool applicationPool = null;
			if (provisioningContext != null && provisioningContext.IisWebServiceApplicationPool != null)
			{
				applicationPool = provisioningContext.IisWebServiceApplicationPool;
			}
			metadataWebServiceApplication = MetadataWebServiceApplication.Create(name, this, databaseParameters, applicationPool);
		}
		return metadataWebServiceApplication;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public SPServiceApplicationProxy CreateProxy(string name, SPServiceApplication serviceApplication, SPServiceProvisioningContext provisioningContext)
	{
		CommonUtilities.ConfirmNotNullOrEmpty(name, "name");
		if (null == serviceApplication)
		{
			throw new ArgumentNullException("serviceApplication");
		}
		if (serviceApplication.GetType() != typeof(MetadataWebServiceApplication))
		{
			throw new NotSupportedException();
		}
		MetadataWebServiceApplicationProxy metadataWebServiceApplicationProxy = CreateProxy(name, ((MetadataWebServiceApplication)serviceApplication).Uri) as MetadataWebServiceApplicationProxy;
		SetConfigDefaultProxyValues(metadataWebServiceApplicationProxy);
		return metadataWebServiceApplicationProxy;
	}

	public SPPersistedTypeDescription GetApplicationTypeDescription(Type serviceApplicationType)
	{
		if (serviceApplicationType != typeof(MetadataWebServiceApplication))
		{
			throw new NotSupportedException();
		}
		return new SPPersistedTypeDescription(Resources.GetString("ServiceApplicationName"), Resources.GetString("MetadataServiceApplicationDescription"));
	}

	public Type[] GetApplicationTypes()
	{
		return new Type[1] { typeof(MetadataWebServiceApplication) };
	}

	public override SPAdministrationLink GetCreateApplicationLink(Type serviceApplicationType)
	{
		return new SPAdministrationLink("/_admin/ManageMetadataService.aspx");
	}

	internal SPServiceApplicationProxy CreateProxy(string name, Uri serviceApplicationUri)
	{
		CommonUtilities.ConfirmNotNullOrEmpty(name, "name");
		CommonUtilities.ConfirmNotNull(serviceApplicationUri, "serviceApplicationUri");
		MetadataWebServiceProxy metadataWebServiceProxy = (MetadataWebServiceProxy)base.Farm.GetObject(string.Empty, base.Farm.Id, typeof(MetadataWebServiceProxy));
		if (null == metadataWebServiceProxy)
		{
			throw new InvalidOperationException(Resources.GetString("ErrorProxyNotExisting"));
		}
		return metadataWebServiceProxy.CreateProxy(name, serviceApplicationUri);
	}

	internal static void EnableQuotaAndSetQuotaValues(Guid contentDatabaseId, int groupsPerPartition, int termSetsPerPartition, int termsPerPartition, int labelsPerPartition, int propertiesPerPartition)
	{
		ULS.SendTraceTag(7354332u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Metadata quota updated via MetadataWebService.EnableQuotaAndSetQuotaValues");
		SPContentDatabase contentDatabase = SPServiceDsnObjectProvider.GetContentDatabase(contentDatabaseId);
		TaxonomyDatabaseExtensionConnectionInfo connectionInfo = new TaxonomyDatabaseExtensionConnectionInfo(contentDatabase);
		TaxonomyDatabaseAdapter taxonomyDatabaseAdapter = new TaxonomyDatabaseAdapter(connectionInfo);
		taxonomyDatabaseAdapter.EnableAndUpdatePartitionQuota(groupsPerPartition, termSetsPerPartition, termsPerPartition, labelsPerPartition, propertiesPerPartition);
	}

	internal static void DisableQuota(Guid contentDatabaseId)
	{
		ULS.SendTraceTag(7354333u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Metadata quota disabled via MetadataWebService.DisableQuota");
		SPContentDatabase contentDatabase = SPServiceDsnObjectProvider.GetContentDatabase(contentDatabaseId);
		TaxonomyDatabaseExtensionConnectionInfo connectionInfo = new TaxonomyDatabaseExtensionConnectionInfo(contentDatabase);
		TaxonomyDatabaseAdapter taxonomyDatabaseAdapter = new TaxonomyDatabaseAdapter(connectionInfo);
		taxonomyDatabaseAdapter.DisablePartitionQuota();
	}

	internal static void SetConfigDefaultProxyValues(MetadataWebServiceApplicationProxy defaultProxy)
	{
		SPFarm local = SPFarm.Local;
		bool flag = false;
		bool flag2 = false;
		MetadataWebServiceProxy value = local.Services.GetValue<MetadataWebServiceProxy>();
		if (value != null)
		{
			SPServiceApplicationProxyCollection applicationProxies = value.ApplicationProxies;
			foreach (SPServiceApplicationProxy item in applicationProxies)
			{
				MetadataWebServiceApplicationProxy metadataWebServiceApplicationProxy = null;
				if (item != null)
				{
					metadataWebServiceApplicationProxy = item as MetadataWebServiceApplicationProxy;
				}
				if (metadataWebServiceApplicationProxy != null)
				{
					if (metadataWebServiceApplicationProxy.IsDefaultKeywordTaxonomy)
					{
						flag = true;
					}
					if (metadataWebServiceApplicationProxy.IsDefaultSiteCollectionTaxonomy)
					{
						flag2 = true;
					}
				}
			}
		}
		bool flag3 = false;
		if (!flag)
		{
			defaultProxy.IsDefaultKeywordTaxonomy = true;
			flag3 = true;
		}
		if (!flag2)
		{
			defaultProxy.IsDefaultSiteCollectionTaxonomy = true;
			flag3 = true;
		}
		if (flag3)
		{
			defaultProxy.Update();
		}
		ULS.SendTraceTag(1647865397u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "MetadataWebServiceApplicationProxy '{0}' configured default values. IsDefaultKeywordTaxonomy: {1} IsDefaultSiteCollectionTaxonomy: {2}", defaultProxy.Name, !flag, !flag2);
	}

	void IBackupRestore.AddBackupObjects(SPBackupRestoreObject parent)
	{
		CommonUtilities.ConfirmNotNull(parent, "parent");
		if (base.Applications.Count == 0)
		{
			ULS.SendTraceTag(947531827u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "MetadataWebService does not have any application in the farm; so it does not have objects to back up");
			return;
		}
		SPBackupRestoreObject sPBackupRestoreObject = parent.AddChild(this);
		sPBackupRestoreObject.Information.SetParameter("SPTypeName", Resources.GetString("ServiceName"));
		sPBackupRestoreObject.Information.SetParameter("SPDescription", Resources.GetFormattedString("ServiceOrProxyBRDescription", Resources.GetString("ServiceName")));
		foreach (SPServiceApplication application in base.Applications)
		{
			MetadataWebServiceApplication metadataWebServiceApplication = application as MetadataWebServiceApplication;
			if (metadataWebServiceApplication != null)
			{
				((IBackupRestore)metadataWebServiceApplication)?.AddBackupObjects(sPBackupRestoreObject);
			}
		}
		foreach (SPJobDefinition jobDefinition in base.JobDefinitions)
		{
			HubTimerJobDefinition hubTimerJobDefinition = jobDefinition as HubTimerJobDefinition;
			if (hubTimerJobDefinition != null)
			{
				((IBackupRestore)hubTimerJobDefinition)?.AddBackupObjects(sPBackupRestoreObject);
			}
		}
	}

	bool IBackupRestore.OnAbort(object sender, SPBackupRestoreInformation info)
	{
		return true;
	}

	bool IBackupRestore.OnBackup(object sender, SPBackupInformation info)
	{
		if (info != null)
		{
			info.CurrentProgress = 50;
		}
		return true;
	}

	bool IBackupRestore.OnBackupComplete(object sender, SPBackupInformation info)
	{
		if (info != null)
		{
			info.CurrentProgress = 100;
		}
		return true;
	}

	bool IBackupRestore.OnPostRestore(object sender, SPRestoreInformation info)
	{
		if (info != null)
		{
			info.CurrentProgress = 100;
		}
		return true;
	}

	bool IBackupRestore.OnPreRestore(object sender, SPRestoreInformation info)
	{
		return true;
	}

	bool IBackupRestore.OnPrepareBackup(object sender, SPBackupInformation info)
	{
		return true;
	}

	bool IBackupRestore.OnRestore(object sender, SPRestoreInformation info)
	{
		if (info != null)
		{
			info.CurrentProgress = 50;
		}
		return true;
	}
}
