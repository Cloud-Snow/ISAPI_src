using System;
using System.Security.Permissions;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Taxonomy.Internal;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Taxonomy.OM.CodeBehind;

/// <summary>Reserved for internal use.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class TaxonomyTreePicker : LayoutsPageBase
{
	/// <summary>Reserved for internal use.</summary>
	protected HtmlGenericControl ServerTestPanel;

	protected TreeControl TermStoreTree;

	/// <summary>Reserved for internal use.</summary>
	protected Literal dialogTitle;

	/// <summary>Reserved for internal use.</summary>
	protected TaxonomyWebTaggingControl keywordControl;

	private readonly string scriptKey = "treepickerScript";

	/// <summary>Reserved for internal use.</summary>
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		ULS.SendTraceTag(909473328u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "TaxonomyTreePicker.OnLoad");
		if (base.IsPostBack && !SPUtility.ValidateFormDigest())
		{
			throw new SPException(Resources.GetString("TSMTDataCorruption"));
		}
		ScriptLink.RegisterScriptAfterUI(Page, "sp.js", localizable: false);
		ScriptLink.RegisterScriptAfterUI(Page, "ScriptResources.resx", localizable: false, defer: true);
		ScriptLink.RegisterScriptAfterUI(Page, "TreeControl.js", localizable: false);
		ScriptLink.RegisterOnDemand(Page, "TermStoreManager.js", localizable: false);
		((DialogMaster)base.Master).OkButton.Attributes.Add("onclick", "return Microsoft.SharePoint.Taxonomy.TaxonomyTreePicker.onOKButtonClicked();");
		if (!base.IsPostBack)
		{
			((DialogMaster)base.Master).OkButton.Enabled = false;
		}
		keywordControl.IsMulti = false;
		keywordControl.IsAddTerms = false;
		keywordControl.IsIgnoreFormatting = true;
		keywordControl.IsIncludeDeprecated = true;
		keywordControl.IsIncludeTermSetName = true;
		keywordControl.IsIncludeUnavailable = true;
		keywordControl.IsSpanTermSets = true;
		keywordControl.IsSpanTermStores = false;
		keywordControl.IsIncludePathData = true;
		keywordControl.ExcludeKeyword = true;
		keywordControl.TermSetList = Guid.Empty.ToString();
		keywordControl.WebServiceUrl = new Uri(SPContext.Current.Web.Url + "/_vti_bin/TaxonomyInternalService.json");
		if (!SPPageContentManager.IsClientScriptBlockRegistered(Page, scriptKey))
		{
			SPPageContentManager.RegisterClientScriptBlock(Page, Page.GetType(), scriptKey, "function getKeywordControlId()\r\n                    {   return '" + keywordControl.ContainerId + "';}");
		}
		base.OnLoad(e);
	}

	/// <summary>Reserved for internal use.</summary>
	public TaxonomyTreePicker()
	{
	}
}
