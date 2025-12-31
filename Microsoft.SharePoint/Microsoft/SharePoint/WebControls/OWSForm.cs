using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Inserts a server control on the .aspx page and renders the JavaScript that is used in the form. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This class has been deprecated.")]
[ParseChildren(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class OWSForm : SPControl
{
	private string m_strFieldPrefix = "";

	private HtmlForm m_parentFrm;

	/// <summary>Gets or sets the string that identifies the application namespace for the form. </summary>
	/// <returns>A string that identifies the application namespace.</returns>
	public string FieldPrefix
	{
		get
		{
			return m_strFieldPrefix;
		}
		set
		{
			m_strFieldPrefix = value;
		}
	}

	/// <summary>Gets the name of the form. </summary>
	/// <returns>A string that contains the name.</returns>
	public string Name => "frm";

	/// <summary>Gets the parent form for the form. </summary>
	/// <returns>A System.Web.UI.HtmlControls.HtmlForm object that represents the parent form.</returns>
	public HtmlForm ParentForm
	{
		get
		{
			if (m_parentFrm != null)
			{
				return m_parentFrm;
			}
			for (Control parent = Parent; parent != null; parent = parent.Parent)
			{
				if (parent is HtmlForm)
				{
					m_parentFrm = (HtmlForm)parent;
					return m_parentFrm;
				}
			}
			return null;
		}
	}

	/// <param name="e"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		SPControl.GetContextWeb(Context);
		ScriptLink.Register(this, Page, "bform.js", SPUtility.ContextCompatibilityLevel < 15);
	}

	/// <summary>Sends the content of the control to the specified HtmlTextWriter object, which writes the content that is rendered on the client.</summary>
	/// <param name="output">The HtmlTextWriter object that receives the server control content.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		using (SPControl.NewSPMonitoredScope("OWSForm Control Render"))
		{
			if (Context != null)
			{
				SPWeb contextWeb = SPControl.GetContextWeb(Context);
				if (ParentForm == null)
				{
					throw new SPException(SPResource.GetString("InvalidOWSFormUse"));
				}
				string valueToEncode = SPHttpUtility.UrlPathEncode(contextWeb.Url, allowHashParameter: true);
				output.WriteLine("<script type=\"text/javascript\">");
				output.WriteLine("var " + Name + " = new OWSForm(\"" + ParentForm.ClientID + "\", true, \"" + SPHttpUtility.NoEncode(valueToEncode) + "/" + SPUtility.ContextLayoutsFolder + "/\");");
				output.WriteLine(Name + ".stImagesPath = \"" + SPHttpUtility.NoEncode(valueToEncode) + "/" + SPUtility.ContextLayoutsFolder + "/images/\";");
				output.WriteLine(Name + ".stFieldPrefix = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(FieldPrefix) + "\";");
				output.WriteLine("function SubmitForm()");
				output.WriteLine("{");
				output.WriteLine("\t" + SPHttpUtility.NoEncode(Name) + ".ValidateAndSubmit(true);");
				output.WriteLine("}");
				output.WriteLine("</script>");
				RenderChildren(output);
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.OWSForm" /> class.</summary>
	public OWSForm()
	{
	}
}
