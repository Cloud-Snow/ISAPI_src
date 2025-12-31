using System;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.UI;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Taxonomy.Internal;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Taxonomy.OM.CodeBehind;

/// <summary>Reserved for internal use.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class ManageMetadataProxyPage : GlobalAdminPageBase
{
	/// <summary>Reserved for internal use.</summary>
	protected CheckBox keywordCheckBox;

	/// <summary>Reserved for internal use.</summary>
	protected CheckBox siteCollectionCheckbox;

	/// <summary>Reserved for internal use.</summary>
	protected InputFormCheckBox syndicationCheckbox;

	/// <summary>Reserved for internal use.</summary>
	protected CheckBox pushdownCheckBox;

	protected EncodedLiteral keywordDefaultWarningLiteral;

	protected EncodedLiteral siteCollectionDefaultWarningLiteral;

	protected override bool AccessibleByDelegatedAdminGroup => false;

	private Uri HubUrl
	{
		get
		{
			object obj = ViewState["SyndicationHubUri"];
			Uri result = null;
			if (obj != null)
			{
				result = new Uri((string)obj);
			}
			return result;
		}
		set
		{
			ViewState["SyndicationHubUri"] = ((value == null) ? null : value.ToString());
		}
	}

	private Guid ProxyId
	{
		get
		{
			Guid guid = Guid.Empty;
			if (SPRequestParameterUtility.IsNotNull(base.Request))
			{
				try
				{
					guid = SPRequestParameterUtility.GetValue<Guid?>(base.Request, "appid").Value;
				}
				catch (FormatException)
				{
					throw new SPException(Resources.GetString("ErrorInvalidProxyIdQueryString"));
				}
			}
			if (guid == Guid.Empty)
			{
				throw new SPException(Resources.GetString("ErrorInvalidProxyIdQueryString"));
			}
			return guid;
		}
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (!Page.IsPostBack)
		{
			LoadValues();
		}
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		((DialogMaster)Page.Master).OkButton.Click += OkButton_Click;
		keywordCheckBox.CheckedChanged += DefaultCheckbox_CheckedChanged;
		siteCollectionCheckbox.CheckedChanged += DefaultCheckbox_CheckedChanged;
	}

	/// <summary>Reserved for internal use.</summary>
	protected void LoadValues()
	{
		Guid proxyId = ProxyId;
		MetadataWebServiceApplicationProxy metadataWebServiceApplicationProxy = MetadataWebServiceApplicationProxy.Get(proxyId);
		if (metadataWebServiceApplicationProxy != null)
		{
			InitializeForEdit(metadataWebServiceApplicationProxy);
			return;
		}
		throw new SPException(Resources.GetString("ErrorInvalidProxyIdQueryString"));
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="sender"></param>
	/// <param name="e"></param>
	protected void OkButton_Click(object sender, EventArgs e)
	{
		SPUtility.ValidateFormDigest();
		Guid proxyId = ProxyId;
		MetadataWebServiceApplicationProxy metadataWebServiceApplicationProxy = MetadataWebServiceApplicationProxy.Get(proxyId);
		if (metadataWebServiceApplicationProxy != null)
		{
			metadataWebServiceApplicationProxy.Update(doSetDefaultKeyword: true, keywordCheckBox.Checked, doSetDefaultSiteCollection: true, siteCollectionCheckbox.Checked, doSetContentTypeSyndication: true, syndicationCheckbox.Checked, HubUrl, doSetContentTypePushdown: true, pushdownCheckBox.Checked);
			ManageMetadataServicePage.CommitPopup(this);
			return;
		}
		throw new SPException(Resources.GetString("ErrorInvalidProxyIdQueryString"));
	}

	private void GetDefaultsConfiguredOnFarm(out bool isDefaultKeywordSet, out bool isDefaultSiteCollectionSet)
	{
		SPFarm local = SPFarm.Local;
		if (null == local)
		{
			ULS.SendTraceTag(1719087462u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "Failed to find a local farm for checking metadata default keyword and site collection settings.");
			isDefaultKeywordSet = true;
			isDefaultSiteCollectionSet = true;
			return;
		}
		isDefaultKeywordSet = false;
		isDefaultSiteCollectionSet = false;
		MetadataWebServiceProxy value = local.Services.GetValue<MetadataWebServiceProxy>();
		if (!(value != null))
		{
			return;
		}
		SPServiceApplicationProxyCollection applicationProxies = value.ApplicationProxies;
		foreach (SPServiceApplicationProxy item in applicationProxies)
		{
			MetadataWebServiceApplicationProxy metadataWebServiceApplicationProxy = null;
			if (item != null)
			{
				metadataWebServiceApplicationProxy = item as MetadataWebServiceApplicationProxy;
			}
			if (metadataWebServiceApplicationProxy != null && metadataWebServiceApplicationProxy.Id != ProxyId)
			{
				if (metadataWebServiceApplicationProxy.IsDefaultKeywordTaxonomy)
				{
					isDefaultKeywordSet = true;
				}
				if (metadataWebServiceApplicationProxy.IsDefaultSiteCollectionTaxonomy)
				{
					isDefaultSiteCollectionSet = true;
				}
			}
		}
	}

	protected void DefaultCheckbox_CheckedChanged(object sender, EventArgs e)
	{
		InitializeDefaultWarnings();
	}

	private void InitializeDefaultWarnings()
	{
		bool isDefaultKeywordSet = false;
		bool isDefaultSiteCollectionSet = false;
		if (keywordCheckBox.Checked || siteCollectionCheckbox.Checked)
		{
			GetDefaultsConfiguredOnFarm(out isDefaultKeywordSet, out isDefaultSiteCollectionSet);
		}
		keywordDefaultWarningLiteral.Visible = keywordCheckBox.Checked && isDefaultKeywordSet;
		siteCollectionDefaultWarningLiteral.Visible = siteCollectionCheckbox.Checked && isDefaultSiteCollectionSet;
	}

	private void InitializeForEdit(MetadataWebServiceApplicationProxy metadataProxy)
	{
		keywordCheckBox.Checked = metadataProxy.IsDefaultKeywordTaxonomy;
		siteCollectionCheckbox.Checked = metadataProxy.IsDefaultSiteCollectionTaxonomy;
		pushdownCheckBox.Checked = metadataProxy.IsContentTypePushdownEnabled;
		InitializeDefaultWarnings();
		if (!metadataProxy.IsPartitioned)
		{
			bool isNPContentTypeSyndicationEnabled = metadataProxy.IsNPContentTypeSyndicationEnabled;
			HubUrl = metadataProxy.GetContentTypeSyndicationHub(MetadataWebServiceApplicationProxy.DefaultRawPartitionId);
			if (HubUrl == null)
			{
				syndicationCheckbox.Checked = false;
				syndicationCheckbox.Enabled = false;
				syndicationCheckbox.LabelText = Resources.GetString("SyndicationCheckboxTextDisabled");
			}
			else
			{
				syndicationCheckbox.Checked = isNPContentTypeSyndicationEnabled;
				syndicationCheckbox.LabelText = Resources.GetFormattedString("SyndicationCheckboxTextEnabled", HubUrl.ToString());
			}
		}
		else
		{
			syndicationCheckbox.Visible = false;
		}
	}

	/// <summary>Reserved for internal use.</summary>
	public ManageMetadataProxyPage()
	{
	}
}
