using System;
using System.Collections.Specialized;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents a server control for a field that contains numbers. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This class has been deprecated.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class OWSNumberField : OWSControl, IPostBackDataHandler
{
	private string m_strDisplayName = "";

	private string m_strValue = "";

	private string m_strMin = "";

	private string m_strMax = "";

	private bool m_fRequired;

	/// <summary>Gets or sets the display name for the number field. </summary>
	/// <returns>A string that contains the name.</returns>
	public string DisplayName
	{
		get
		{
			return m_strDisplayName;
		}
		set
		{
			m_strDisplayName = value;
		}
	}

	/// <summary>Gets or sets the value contained in the number field. </summary>
	/// <returns>A string that contains the value.</returns>
	public string Value
	{
		get
		{
			return m_strValue;
		}
		set
		{
			m_strValue = value;
		}
	}

	/// <summary>Gets or sets the minimum value that can be contained in the number field. </summary>
	/// <returns>A string that contains the minimum value.</returns>
	public string Min
	{
		get
		{
			return m_strMin;
		}
		set
		{
			m_strMin = value;
		}
	}

	/// <summary>Gets or sets the maximum value that can be contained in the number field. </summary>
	/// <returns>A string that contains the maximum value.</returns>
	public string Max
	{
		get
		{
			return m_strMax;
		}
		set
		{
			m_strMax = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the number field must contain a value. </summary>
	/// <returns>true if the number field requires a value.</returns>
	public bool Required
	{
		get
		{
			return m_fRequired;
		}
		set
		{
			m_fRequired = value;
		}
	}

	/// <summary>Processes post back data for the server control. </summary>
	/// <returns>true if the state of the server control changes as a result of the post back; otherwise, false.</returns>
	/// <param name="postDataKey">The key identifier for the control.</param>
	/// <param name="postCollection">The collection of all incoming name values.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public bool LoadPostData(string postDataKey, NameValueCollection postCollection)
	{
		string text = postCollection[postDataKey];
		if (text != null && text != "" && text != Value)
		{
			Value = text;
			return true;
		}
		return false;
	}

	/// <summary>Signals the server control to notify Microsoft Windows SharePoint Services that the state of the control has changed. </summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void RaisePostDataChangedEvent()
	{
	}

	/// <summary>Sends the content of the control to the specified HtmlTextWriter object, which writes the content that is rendered on the client.</summary>
	/// <param name="output">The HtmlTextWriter object that receives the server control content.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		output.WriteLine("<script type=\"text/javascript\">fld=new NumberField(" + base.ParentOWSForm.Name + ", \"" + UniqueID + "\", \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(DisplayName) + "\", \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(Value) + "\");");
		output.WriteLine("fld.wMin = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(Min) + "\";");
		output.WriteLine("fld.wMax = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(Max) + "\";");
		output.WriteLine("fld.BuildUI();");
		output.WriteLine("</script>");
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.OWSNumberField" /> class.</summary>
	public OWSNumberField()
	{
	}
}
