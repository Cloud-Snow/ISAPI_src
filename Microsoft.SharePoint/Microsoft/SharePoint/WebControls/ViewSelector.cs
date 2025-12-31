using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents a server control that is used to select a view of a list. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ViewSelector : SPControl
{
	private string m_strList;

	/// <summary>Gets or sets the list to which the view selector applies. </summary>
	/// <returns>A string that contains the name of the list.</returns>
	public string List
	{
		get
		{
			if (m_strList == null)
			{
				Guid listId = SPContext.Current.ListId;
				if (listId != Guid.Empty)
				{
					m_strList = listId.ToString("B");
				}
			}
			return m_strList;
		}
		set
		{
			m_strList = value;
		}
	}

	/// <summary>Sends the content of the control to the specified HtmlTextWriter object, which writes the content that is rendered on the client.</summary>
	/// <param name="output">The HtmlTextWriter object that receives the server control content.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		using (SPControl.NewSPMonitoredScope("ViewSelector Control Render"))
		{
			if (Context == null)
			{
				return;
			}
			SPWeb contextWeb = SPControl.GetContextWeb(Context);
			SPRequest request = contextWeb.Request;
			string value = SPRequestParameterUtility.GetValue<string>(Context.Request, "ShowWebPart");
			SPStringCallback sPStringCallback = new SPStringCallback();
			string originalString = SPAlternateUrl.ContextUri.OriginalString;
			if (value != null)
			{
				request.SetVar(originalString, "ShowWebPart", value);
			}
			string value2 = SPRequestParameterUtility.GetValue<string>(Context.Request, "RootFolder");
			if (value2 != null)
			{
				request.SetVar(originalString, "RootFolder", value2);
			}
			string value3 = SPRequestParameterUtility.GetValue<string>(Context.Request, "TopicsView");
			if (value3 != null)
			{
				request.SetVar(originalString, "TopicsView", value3);
			}
			string text = SPRequestParameterUtility.GetValue<string>(Context.Request, "FolderCTID");
			if (string.IsNullOrEmpty(text) && !string.IsNullOrEmpty(value2))
			{
				SPList list = SPContext.Current.List;
				if (list.ContentTypesEnabled)
				{
					text = list.GetContentTypeIdByUrl(value2).ToString();
				}
			}
			if (text != null)
			{
				request.SetVar(originalString, "FolderCTID", text);
			}
			request.RenderListProperty(base.PageUri.ToString(), List, "ViewSelector", sPStringCallback);
			output.Write(sPStringCallback.StringResult);
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.ViewSelector" /> class.</summary>
	public ViewSelector()
	{
	}
}
