using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Inserts a view search form into the .aspx page. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ViewSearchForm : SPControl, IAttributeAccessor
{
	private string m_strPrompt;

	private string m_strGo;

	private string m_strView;

	private string m_strAction;

	/// <summary>Gets or sets the title of the &lt;INPUT&gt; tag on the search form, which is displayed in the tool tip for the input box and which is used by screen readers for accessibility. </summary>
	/// <returns>A string that contains the title of the &lt;INPUT&gt; tag.</returns>
	public string Prompt
	{
		get
		{
			return m_strPrompt;
		}
		set
		{
			m_strPrompt = value;
		}
	}

	/// <summary>Gets or sets the title of the &lt;A&gt; tag that surrounds the go button on the search form, which is displayed in the tool tip for the button and which is used by screen readers for accessibility.</summary>
	/// <returns>A string that contains the title of the &lt;A&gt; tag.</returns>
	public string Go
	{
		get
		{
			return m_strGo;
		}
		set
		{
			m_strGo = value;
		}
	}

	public string View
	{
		get
		{
			return m_strView;
		}
		set
		{
			m_strView = value;
		}
	}

	/// <summary>Gets or sets the target page in the LAYOUTS directory to which the search form is submitted. </summary>
	/// <returns>A string that contains the file name of the target page in the LAYOUTS directory.</returns>
	public string Action
	{
		get
		{
			return m_strAction;
		}
		set
		{
			m_strAction = value;
		}
	}

	/// <summary>Sends the content of the control to the specified HtmlTextWriter object, which writes the content that is rendered on the client.</summary>
	/// <param name="output">The HtmlTextWriter object that receives the server control content.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		using (SPControl.NewSPMonitoredScope("ViewSearchForm Control Render"))
		{
			if (Context == null)
			{
				return;
			}
			SPWeb contextWeb = SPControl.GetContextWeb(Context);
			SPRequest request = contextWeb.Request;
			if (!FShowSearchForm(Context, contextWeb, View))
			{
				return;
			}
			bool bRenderFormTag = false;
			if (Action != null)
			{
				Control parent = Parent;
				while (parent != null && !(parent is HtmlForm))
				{
					parent = parent.Parent;
				}
				bRenderFormTag = parent == null;
			}
			string value = request.RenderSearchForm(base.PageUri.ToString(), Prompt, Go, Action, View, bRenderFormTag);
			output.Write(value);
		}
	}

	/// <param name="context"></param>
	/// <param name="web"></param>
	/// <param name="viewGuid"></param>
	public bool FShowSearchForm(HttpContext context, SPWeb web, string viewGuid)
	{
		return true;
	}

	/// <param name="key"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public string GetAttribute(string key)
	{
		return null;
	}

	/// <param name="key"></param>
	/// <param name="value"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void SetAttribute(string key, string value)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.ViewSearchForm" /> class.</summary>
	public ViewSearchForm()
	{
	}
}
