using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Returns a property of a list item. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[ToolboxData("<{0}:ListItemProperty runat=\"server\" />")]
public class ListItemProperty : SPControl
{
	private string m_strList;

	private string m_strListItemID;

	private string m_strListItemVersion;

	private string m_strProperty;

	private int m_iMaxLength = -1;

	/// <summary>Gets or sets the GUID of the list to which the list item property pertains. </summary>
	/// <returns>A string that contains the GUID of the list.</returns>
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

	/// <summary>Gets or sets the ID assigned to the list item. </summary>
	/// <returns>A string that contains the ID.</returns>
	public string ListItemID
	{
		get
		{
			if (m_strListItemID == null)
			{
				int itemId = SPContext.Current.ItemId;
				if (itemId != 0)
				{
					m_strListItemID = itemId.ToString(CultureInfo.InvariantCulture);
				}
			}
			return m_strListItemID;
		}
		set
		{
			m_strListItemID = value;
		}
	}

	public string ListItemVersion
	{
		get
		{
			if (m_strListItemVersion == null)
			{
				if (SPContext.Current.FormContext.FormMode != SPControlMode.Invalid)
				{
					m_strListItemVersion = SPRequestParameterUtility.GetValue<string>(Context.Request, "VersionNo");
					if (string.IsNullOrEmpty(m_strListItemVersion))
					{
						m_strListItemVersion = SPRequestParameterUtility.GetValue<string>(Context.Request, "PageVersion");
					}
				}
				else
				{
					m_strListItemVersion = SPRequestParameterUtility.GetValue<string>(Context.Request, "PageVersion");
				}
			}
			return m_strListItemVersion;
		}
		set
		{
			m_strListItemVersion = value;
		}
	}

	/// <summary>Gets or sets the internal name of the field to render for the server control. </summary>
	/// <returns>A string that contains the internal name of a field in the current list.</returns>
	public string Property
	{
		get
		{
			return m_strProperty;
		}
		set
		{
			m_strProperty = value;
		}
	}

	/// <summary>Gets or sets the maximum number of characters that the list item can contain. </summary>
	/// <returns>A 32-bit integer that specifies the number of characters.</returns>
	public int MaxLength
	{
		get
		{
			return m_iMaxLength;
		}
		set
		{
			m_iMaxLength = value;
		}
	}

	/// <summary>Sends the content of the control to the specified HtmlTextWriter object, which writes the content that is rendered on the client.</summary>
	/// <param name="output">The HtmlTextWriter object that receives the server control content.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		using (SPControl.NewSPMonitoredScope("ListItemProperty Control Render"))
		{
			if (Context == null || SPContext.Current.InSavePostBack)
			{
				return;
			}
			SPWeb contextWeb = SPControl.GetContextWeb(Context);
			string bstrUrl = base.PageUri.ToString();
			string bstrVarName = null;
			string value = SPRequestParameterUtility.GetValue<string>(Context.Request, "RootFolder");
			if (!string.IsNullOrEmpty(value))
			{
				bstrVarName = "RootFolder";
			}
			string bstrVarName2 = null;
			if (!string.IsNullOrEmpty(ListItemID))
			{
				bstrVarName2 = "ID";
			}
			string bstrVarName3 = null;
			string listItemVersion = ListItemVersion;
			if (!string.IsNullOrEmpty(listItemVersion))
			{
				bstrVarName3 = "VersionNo";
			}
			if (string.IsNullOrEmpty(Property))
			{
				SPContext current = SPContext.Current;
				string text = null;
				text = ((current.List == null || !current.List.HasExternalDataSource) ? current.ListItemDisplayName : SPExternalList.GetEntityName(current.List));
				if (text != null)
				{
					output.Write(SPHttpUtility.HtmlEncode(text));
					return;
				}
			}
			if (!string.IsNullOrEmpty(List) && !string.IsNullOrEmpty(ListItemID))
			{
				SPStringCallback sPStringCallback = new SPStringCallback();
				contextWeb.Request.RenderColumn(bstrUrl, List, Property, MaxLength, bRenderAsHtml: false, bstrVarName, value, bstrVarName2, ListItemID, bstrVarName3, listItemVersion, sPStringCallback);
				output.Write(sPStringCallback.StringResult);
				if (!string.IsNullOrEmpty(listItemVersion))
				{
					contextWeb.Request.SetVar(bstrUrl, "VersionNo", null);
				}
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.ListItemProperty" /> class.</summary>
	public ListItemProperty()
	{
	}
}
