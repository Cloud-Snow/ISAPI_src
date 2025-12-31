using System;
using System.Security.Permissions;
using System.Web.UI.Design.WebControls;
using System.Web.UI.WebControls;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Provides design-time support in a visual designer for the AspMenu control.</summary>
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public sealed class AspMenuDesigner : MenuDesigner
{
	[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
	protected override void DataBind(BaseDataBoundControl dataBoundControl)
	{
		try
		{
			dataBoundControl.DataBind();
		}
		catch
		{
			base.DataBind(dataBoundControl);
		}
	}

	/// <summary>Displays the HTML source code for the AspMenu control.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the HTML source code for the AspMenu control.</returns>
	[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
	public override string GetDesignTimeHtml()
	{
		AspMenu aspMenu = (AspMenu)base.ViewControl;
		int maximumDynamicDisplayLevels = aspMenu.MaximumDynamicDisplayLevels;
		string result = string.Empty;
		try
		{
			if (!aspMenu.UseSimpleRendering)
			{
				aspMenu.MaximumDynamicDisplayLevels = 0;
			}
			result = base.GetDesignTimeHtml();
		}
		catch (Exception e)
		{
			result = GetErrorDesignTimeHtml(e);
		}
		finally
		{
			aspMenu.MaximumDynamicDisplayLevels = maximumDynamicDisplayLevels;
		}
		return result;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.AspMenuDesigner" /> class.</summary>
	public AspMenuDesigner()
	{
	}
}
