using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Inserts the Actions section of the View bar into the .aspx page. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class RelatedTasks : SPControl
{
	private string m_strList;

	private bool m_bListSet;

	/// <summary>Gets or sets the list to which the Actions section of the View bar applies. </summary>
	/// <returns>A string that contains the name of the list.</returns>
	public string List
	{
		get
		{
			if (!m_bListSet)
			{
				SPList list = SPContext.Current.List;
				if (list != null)
				{
					m_strList = list.InternalName;
				}
				m_bListSet = true;
			}
			return m_strList;
		}
		set
		{
			m_bListSet = true;
			m_strList = value;
		}
	}

	/// <summary>Sends the content of the control to the specified HtmlTextWriter object, which writes the content that is rendered on the client.</summary>
	/// <param name="output">The HtmlTextWriter object that receives the server control content.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		using (SPControl.NewSPMonitoredScope("RelatedTasks Control Render"))
		{
			if (Context == null)
			{
				return;
			}
			SPWeb contextWeb = SPControl.GetContextWeb(Context);
			string bstrUrl = base.PageUri.ToString();
			string bstrContainingFormID = null;
			if (contextWeb.PortalMember)
			{
				for (Control parent = Parent; parent != null; parent = parent.Parent)
				{
					if (parent is HtmlForm)
					{
						bstrContainingFormID = parent.ClientID;
						break;
					}
				}
			}
			string value = SPRequestParameterUtility.GetValue<string>(Context.Request, "ShowWebPart");
			if (value != null)
			{
				contextWeb.Request.SetVar(SPAlternateUrl.ContextUri.ToString(), "ShowWebPart", value);
			}
			SPStringCallback sPStringCallback = new SPStringCallback();
			contextWeb.Request.RenderListRelatedTasks(bstrUrl, List, bstrContainingFormID, sPStringCallback);
			output.Write(SPHttpUtility.NoEncode(sPStringCallback.StringResult));
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.RelatedTasks" /> class.</summary>
	public RelatedTasks()
	{
	}
}
