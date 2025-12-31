using System;
using System.Management.Automation;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.SharePoint.Taxonomy.Cmdlet;

[Cmdlet("Set", "SPSiteSubscriptionMetadataConfig", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High)]
internal class SPCmdletSetSiteSubscriptionMetadataConfig : SPSetCmdletBase<MetadataWebServiceApplicationProxy>
{
	private SPSiteSubscriptionPipeBind identity;

	private SPMetadataServiceProxyCmdletPipeBind serviceProxy;

	private bool doNotUnpublishAllPackages;

	private SwitchParameter errorReportEnabled;

	private bool errorReportEnabledIsPresent;

	private string hubUri;

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0)]
	public SPSiteSubscriptionPipeBind Identity
	{
		get
		{
			return identity;
		}
		set
		{
			identity = value;
		}
	}

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0)]
	public SPMetadataServiceProxyCmdletPipeBind ServiceProxy
	{
		get
		{
			return serviceProxy;
		}
		set
		{
			serviceProxy = value;
		}
	}

	[Parameter(Mandatory = false, ValueFromPipelineByPropertyName = true)]
	public string HubUri
	{
		get
		{
			return hubUri;
		}
		set
		{
			hubUri = value;
		}
	}

	[Parameter(Mandatory = false)]
	public SwitchParameter DoNotUnpublishAllPackages
	{
		get
		{
			return doNotUnpublishAllPackages;
		}
		set
		{
			doNotUnpublishAllPackages = value;
		}
	}

	[Parameter(Mandatory = false)]
	public SwitchParameter SyndicationErrorReportEnabled
	{
		get
		{
			return errorReportEnabled;
		}
		set
		{
			errorReportEnabled = value;
			errorReportEnabledIsPresent = true;
		}
	}

	protected override void InternalValidate()
	{
		if (!Validate())
		{
			SkipProcessCurrentRecord();
		}
	}

	private bool Validate()
	{
		if (ServiceProxy != null)
		{
			base.DataObject = ServiceProxy.Read();
		}
		if (null == base.DataObject)
		{
			ULS.SendTraceTag(8250709u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "SPCmdletSetSiteSubscriptionMetadataConfig: SPMetadataServiceProxy is null.");
			return false;
		}
		if (!string.IsNullOrEmpty(HubUri))
		{
			if (!CommonValidator.IsValidHubUrl(HubUri))
			{
				ULS.SendTraceTag(8250710u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "SPCmdletSetSiteSubscriptionMetadataConfig: [{0}] is not a valid Hub Url.", HubUri);
				if (base.Host != null)
				{
					WriteError(new InvalidOperationException(Resources.GetFormattedString("ErrorInvalidHubUrl", HubUri)), ErrorCategory.InvalidArgument, this);
				}
				return false;
			}
			if (!ShouldProcessHubUrlChange())
			{
				ULS.SendTraceTag(8250711u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "SPCmdletSetSiteSubscriptionMetadataConfig: ShouldProcessHubUrlChange is false.");
				return false;
			}
		}
		return true;
	}

	protected override void UpdateDataObject()
	{
		if (!ProvisionSiteSubscriptionMetadataConfigInternal())
		{
			WriteWarning(Resources.GetString("ErrorFailedToProvisionHub"));
		}
	}

	private bool ProvisionSiteSubscriptionMetadataConfigInternal()
	{
		bool result = true;
		Guid rawPartitionId = base.DataObject.GetRawPartitionId(Identity.Read());
		if (errorReportEnabledIsPresent || !string.IsNullOrEmpty(HubUri))
		{
			bool flag = false;
			flag = ((!errorReportEnabledIsPresent) ? base.DataObject.GetIsSyndicationErrorReportEnabled(rawPartitionId) : SyndicationErrorReportEnabled.ToBool());
			string settingsXml;
			if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.TaxonomyDeterministicSearchTermSetProvisioning))
			{
				bool isSearchNotified = base.DataObject.ReadApplicationSettings(rawPartitionId)?.isSearchNotified ?? false;
				settingsXml = PartitionSettings.GenerateServiceSettingsXml(HubUri, flag, isSearchNotified);
			}
			else
			{
				settingsXml = PartitionSettings.GenerateServiceSettingsXml(HubUri, flag, isSearchNotified: false);
			}
			base.DataObject.SetServiceSettings(rawPartitionId, settingsXml, !DoNotUnpublishAllPackages);
		}
		if (!string.IsNullOrEmpty(HubUri))
		{
			result = TaxonomyDatabaseMapper.ProvisionContentTypeSyndicationHub(new Uri(HubUri));
		}
		return result;
	}

	private bool ShouldProcessHubUrlChange()
	{
		bool flag = true;
		Guid rawPartitionId = base.DataObject.GetRawPartitionId(Identity.Read());
		PartitionSettings partitionSettings = base.DataObject.ReadApplicationSettings(rawPartitionId);
		Uri uri = null;
		if (partitionSettings != null)
		{
			uri = partitionSettings.hubUri;
		}
		ULS.SendTraceTag(8250712u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "SPCmdletSetSiteSubscriptionMetadataConfig: ExistingHubUri: [{0}], new Hub Uri: [{1}].", (uri != null) ? uri.ToString() : string.Empty, HubUri);
		return SPCmdletSetMetadataService.ShouldProcessHubUriChange(this, base.DataObject.Name, uri, new Uri(HubUri), DoNotUnpublishAllPackages);
	}

	internal bool ProvisionSiteSubscriptionMetadataConfig()
	{
		if (!Validate())
		{
			return false;
		}
		return ProvisionSiteSubscriptionMetadataConfigInternal();
	}
}
