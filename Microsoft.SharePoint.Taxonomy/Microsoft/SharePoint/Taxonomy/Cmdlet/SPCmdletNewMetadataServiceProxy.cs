using System;
using System.Management.Automation;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.SharePoint.Taxonomy.Cmdlet;

[Cmdlet("New", "SPMetadataServiceApplicationProxy", SupportsShouldProcess = true)]
internal class SPCmdletNewMetadataServiceProxy : SPNewCmdletBase<MetadataWebServiceApplicationProxy>
{
	private SwitchParameter contentTypePushdownEnabled;

	private SwitchParameter contentTypeSyndicationEnabled;

	private SwitchParameter defaultProxyGroup;

	private SwitchParameter defaultKeywordTaxonomy;

	private SwitchParameter defaultSiteCollectionTaxonomy;

	private string name;

	private SwitchParameter partitionMode;

	private SPMetadataServiceCmdletPipeBind serviceApplication;

	private string uri;

	[Parameter(Mandatory = false)]
	public SwitchParameter ContentTypePushdownEnabled
	{
		get
		{
			return contentTypePushdownEnabled;
		}
		set
		{
			contentTypePushdownEnabled = value;
		}
	}

	[Parameter(Mandatory = false)]
	public SwitchParameter ContentTypeSyndicationEnabled
	{
		get
		{
			return contentTypeSyndicationEnabled;
		}
		set
		{
			contentTypeSyndicationEnabled = value;
		}
	}

	[Parameter(Mandatory = false)]
	public SwitchParameter DefaultProxyGroup
	{
		get
		{
			return defaultProxyGroup;
		}
		set
		{
			defaultProxyGroup = value;
		}
	}

	[Parameter(Mandatory = false)]
	public SwitchParameter DefaultKeywordTaxonomy
	{
		get
		{
			return defaultKeywordTaxonomy;
		}
		set
		{
			defaultKeywordTaxonomy = value;
		}
	}

	[Parameter(Mandatory = false)]
	public SwitchParameter DefaultSiteCollectionTaxonomy
	{
		get
		{
			return defaultSiteCollectionTaxonomy;
		}
		set
		{
			defaultSiteCollectionTaxonomy = value;
		}
	}

	[Parameter(Mandatory = true)]
	public string Name
	{
		get
		{
			return name;
		}
		set
		{
			name = value;
		}
	}

	[Parameter(Mandatory = false)]
	public SwitchParameter PartitionMode
	{
		get
		{
			return partitionMode;
		}
		set
		{
			partitionMode = value;
		}
	}

	[Parameter(Mandatory = false)]
	public SPMetadataServiceCmdletPipeBind ServiceApplication
	{
		get
		{
			return serviceApplication;
		}
		set
		{
			serviceApplication = value;
		}
	}

	[Parameter(Mandatory = false)]
	public string Uri
	{
		get
		{
			return uri;
		}
		set
		{
			uri = value;
		}
	}

	protected override void InternalValidate()
	{
		if (!string.IsNullOrEmpty(Name))
		{
			InvalidOperationException ex = SPCmdletSetMetadataService.ValidateName(Name);
			if (ex != null)
			{
				WriteError(ex, ErrorCategory.InvalidArgument, this);
				SkipProcessCurrentRecord();
			}
		}
	}

	protected override MetadataWebServiceApplicationProxy CreateDataObject()
	{
		Uri uri = null;
		MetadataWebServiceApplication metadataWebServiceApplication = null;
		if (ServiceApplication != null)
		{
			metadataWebServiceApplication = ServiceApplication.Read();
			if (metadataWebServiceApplication == null)
			{
				WriteError(new InvalidOperationException(Resources.GetString("ErrorNonexistingServiceApplication")), ErrorCategory.InvalidArgument, this);
				SkipProcessCurrentRecord();
			}
			else
			{
				uri = metadataWebServiceApplication.Uri;
			}
		}
		else if (!string.IsNullOrEmpty(Uri))
		{
			uri = new Uri(Uri);
		}
		else
		{
			WriteError(new InvalidOperationException(Resources.GetString("ErrorCmdletMissingSharedApp")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		MetadataWebServiceApplicationProxy metadataWebServiceApplicationProxy = null;
		if (uri != null)
		{
			if (PartitionMode.ToBool() && !ContentTypeSyndicationEnabled.ToBool())
			{
				WriteWarning(Resources.GetString("WarningSyndicationEnabledInPartitionMode"));
			}
			metadataWebServiceApplicationProxy = MetadataWebServiceApplicationProxy.CreateProxy(uri, Name, DefaultKeywordTaxonomy.ToBool(), DefaultSiteCollectionTaxonomy.ToBool(), isContentTypeSyndicationEnabled: false, null, ContentTypePushdownEnabled.ToBool(), DefaultProxyGroup.ToBool(), PartitionMode.ToBool());
			bool flag = ContentTypeSyndicationEnabled.ToBool();
			if (flag && !metadataWebServiceApplicationProxy.IsPartitioned)
			{
				Uri hubUrl = null;
				SPCmdletSetMetadataServiceProxy.VerifySyndicationSetting(metadataWebServiceApplicationProxy, flag, out hubUrl);
				if (ShouldProcess(metadataWebServiceApplicationProxy.Name, Resources.GetFormattedString("HubUrlConfirmation", hubUrl.ToString())))
				{
					metadataWebServiceApplicationProxy.Update(doSetDefaultKeyword: false, isDefaultKeywordTaxonomy: false, doSetDefaultSiteCollection: false, isDefaultSiteCollectionTaxonomy: false, doSetContentTypeSyndication: true, flag, hubUrl, doSetContentTypePushdown: false, isContentTypePushdownEnabled: false);
				}
			}
		}
		return metadataWebServiceApplicationProxy;
	}
}
