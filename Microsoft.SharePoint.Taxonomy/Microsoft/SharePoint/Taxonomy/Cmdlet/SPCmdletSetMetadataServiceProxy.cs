using System;
using System.Management.Automation;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.SharePoint.Taxonomy.Cmdlet;

[Cmdlet("Set", "SPMetadataServiceApplicationProxy", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High)]
internal class SPCmdletSetMetadataServiceProxy : SPSetCmdletBase<MetadataWebServiceApplicationProxy>
{
	private SwitchParameter contentTypeSyndicationEnabled;

	private SwitchParameter contentTypeSyndicationEnabledIsPresent;

	private SwitchParameter contentTypePushdownEnabled;

	private bool contentTypePushdownEnabledIsPresent;

	private SwitchParameter defaultKeywordTaxonomy;

	private bool defaultKeywordTaxonomyIsPresent;

	private SwitchParameter defaultProxyGroup;

	private bool defaultProxyGroupIsPresent;

	private SwitchParameter defaultSiteCollectionTaxonomy;

	private bool defaultSiteCollectionTaxonomyIsPresent;

	private SPMetadataServiceProxyCmdletPipeBind identity;

	private string name;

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
			contentTypeSyndicationEnabledIsPresent = true;
		}
	}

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
			contentTypePushdownEnabledIsPresent = true;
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
			defaultKeywordTaxonomyIsPresent = true;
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
			defaultProxyGroupIsPresent = true;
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
			defaultSiteCollectionTaxonomyIsPresent = true;
		}
	}

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0)]
	public SPMetadataServiceProxyCmdletPipeBind Identity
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

	[Parameter(Mandatory = false)]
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

	protected override void InternalValidate()
	{
		if (Identity != null)
		{
			base.DataObject = Identity.Read();
		}
		if (null == base.DataObject)
		{
			WriteError(new InvalidOperationException(Resources.GetString("ErrorNonexistingServiceProxy")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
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

	protected override void UpdateDataObject()
	{
		if (!string.IsNullOrEmpty(Name))
		{
			base.DataObject.Name = Name;
		}
		bool flag = (bool)contentTypeSyndicationEnabledIsPresent && ContentTypeSyndicationEnabled.ToBool();
		Uri hubUrl = null;
		if (base.DataObject.IsPartitioned && !ContentTypeSyndicationEnabled.ToBool())
		{
			WriteWarning(Resources.GetString("WarningSyndicationEnabledInPartitionMode"));
		}
		if (flag && !base.DataObject.IsPartitioned)
		{
			VerifySyndicationSetting(base.DataObject, flag, out hubUrl);
			string text = string.Empty;
			if (hubUrl != null)
			{
				text = hubUrl.ToString();
			}
			if (!ShouldProcess(base.DataObject.Name, Resources.GetFormattedString("HubUrlConfirmation", text)))
			{
				return;
			}
		}
		base.DataObject.Update(defaultKeywordTaxonomyIsPresent, DefaultKeywordTaxonomy.ToBool(), defaultSiteCollectionTaxonomyIsPresent, DefaultSiteCollectionTaxonomy.ToBool(), contentTypeSyndicationEnabledIsPresent, ContentTypeSyndicationEnabled.ToBool(), hubUrl, contentTypePushdownEnabledIsPresent, ContentTypePushdownEnabled.ToBool(), defaultProxyGroupIsPresent, DefaultProxyGroup.ToBool());
	}

	internal static void VerifySyndicationSetting(MetadataWebServiceApplicationProxy metadataProxy, bool isSyndicationEnabled, out Uri hubUrl)
	{
		hubUrl = null;
		if (isSyndicationEnabled && !metadataProxy.IsPartitioned)
		{
			hubUrl = metadataProxy.GetContentTypeSyndicationHub(MetadataWebServiceApplicationProxy.DefaultRawPartitionId);
			if (hubUrl == null)
			{
				throw new InvalidOperationException(Resources.GetString("ErrorSyndicationEnabledWithoutHub"));
			}
		}
	}
}
