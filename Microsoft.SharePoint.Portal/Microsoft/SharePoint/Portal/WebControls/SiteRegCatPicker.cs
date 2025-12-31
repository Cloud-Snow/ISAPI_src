using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This class is obsolete.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class SiteRegCatPicker : InputFormCategoryPicker
{
	public SiteRegCatPicker()
	{
	}

	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
	}

	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
	}

	/// <param name="e"></param>
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
	}

	internal static SPList GetList(HttpRequest request)
	{
		SPWeb sPWeb = null;
		sPWeb = SPControl.GetContextWeb(HttpContext.Current);
		if (request.Params.Get("Data") != null)
		{
			string strListName = request.Params.Get("Data").ToString();
			return sPWeb.Lists[strListName];
		}
		string leftPart = request.Url.GetLeftPart(UriPartial.Path);
		string[] array = leftPart.Split('/');
		checked
		{
			int num = array.Length - 2;
			int num2 = array.Length - 3;
			string value = array[num2] + "/" + array[num];
			sPWeb.Lists.IncludeRootFolder = true;
			foreach (SPList list in sPWeb.Lists)
			{
				if (list.RootFolder.Url.Equals(value))
				{
					return list;
				}
			}
			return null;
		}
	}
}
