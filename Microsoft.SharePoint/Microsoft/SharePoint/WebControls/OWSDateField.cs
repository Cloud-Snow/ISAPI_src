using System;
using System.Collections.Specialized;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents a server control for a field that contains date and time values. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This class has been deprecated.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class OWSDateField : OWSControl, IPostBackDataHandler
{
	private string m_strDisplayName = "";

	private string m_strValue = "";

	private bool m_fRequired;

	private bool m_fDateOnly;

	private bool m_fHideDescription;

	/// <summary>Gets or sets the display name for the date field. </summary>
	/// <returns>A string that contains the display name.</returns>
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

	/// <summary>Gets or sets the value contained in the date field. </summary>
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

	/// <summary>Gets or sets a Boolean value that specifies whether the date field must contain a value. </summary>
	/// <returns>true if the date field requires a value.</returns>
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

	/// <summary>Gets or sets a Boolean value that specifies whether the date field contains only date values and not time values. </summary>
	/// <returns>true if the date field contains only date values.</returns>
	public bool DateOnly
	{
		get
		{
			return m_fDateOnly;
		}
		set
		{
			m_fDateOnly = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the description of the date field is hidden. </summary>
	/// <returns>true if the description is hidden.</returns>
	public bool HideDescription
	{
		get
		{
			return m_fHideDescription;
		}
		set
		{
			m_fHideDescription = value;
		}
	}

	/// <summary>Processes post back data for the server control. </summary>
	/// <returns>true if the post back data is successfully processed; otherwise, false.</returns>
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
		if (Context != null)
		{
			if (Value == "[Today]")
			{
				Value = DateTime.Now.ToString("u");
			}
			output.WriteLine("<script type=\"text/javascript\">");
			output.WriteLine("\tg_fld=new DateField(" + base.ParentOWSForm.Name + ", \"" + UniqueID + "\", \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(DisplayName) + "\", \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(Value) + "\");");
			output.WriteLine("\tg_fld.fDateOnly = " + DateOnly.ToString().ToLower() + ";");
			output.WriteLine("\tg_fld.fHideDescription = " + HideDescription.ToString().ToLower() + ";");
			output.WriteLine("\tg_fld.caltype = " + (int)SPControl.GetContextWeb(Context).RegionalSettings.CalendarType + ";");
			output.WriteLine("\tg_fld.fRequired = " + Required.ToString().ToLower() + ";");
			output.WriteLine("\tg_fld.BuildUI();");
			output.WriteLine("</script>");
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.OWSDateField" /> class.</summary>
	public OWSDateField()
	{
	}
}
