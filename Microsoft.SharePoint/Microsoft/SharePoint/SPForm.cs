using System;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Represents a form creating, displaying, or editing a list item in a list. </summary>
[ClientCallableType(Name = "Form", FactoryType = typeof(SPObjectFactory), ObjectUrlPathPropertyName = "Microsoft.SharePoint.SPObjectUrlPath.GetUrlPath", ObjectIdentityPropertyName = "CanonicalId", ServerTypeId = "{50aaca3c-fa54-47d2-b946-a2839ee956a9}", SampleUrl = "{apiroot}/web/lists({listid})/forms({formid})")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPForm
{
	private SPFormCollection m_Forms;

	private XmlNode m_node;

	internal SPFormCollection Forms => m_Forms;

	/// <summary>Gets the parent list of the form. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the list.</returns>
	public SPList ParentList => m_Forms.List;

	/// <summary>Gets the Web site–relative URL of the form.</summary>
	/// <returns>A string that contains the Web site–relative URL.</returns>
	public string Url
	{
		get
		{
			string namedStringItem = SPGlobal.GetNamedStringItem(m_node, "Url");
			if (SPUtility.StsStartsWith(namedStringItem, "_layouts/"))
			{
				return namedStringItem;
			}
			return SPUtility.ConvertToServiceRelUrl(SPGlobal.GetNamedStringItem(m_node, "Url"), ParentList.ParentWebUrl);
		}
	}

	public string MobileUrl
	{
		get
		{
			string text = SPGlobal.GetNamedStringItem(m_node, "MobileUrl");
			if (string.IsNullOrEmpty(text))
			{
				switch (Type)
				{
				case PAGETYPE.PAGE_NEWFORM:
					text = SPMobileUtility.GetAppRootDirName() + SPMobileUtility.GetNewFormFileNameForVersion(SPUtility.ContextCompatibilityLevel);
					break;
				case PAGETYPE.PAGE_EDITFORM:
					text = SPMobileUtility.GetAppRootDirName() + SPMobileUtility.GetEditFormFileNameForVersion(SPUtility.ContextCompatibilityLevel);
					break;
				case PAGETYPE.PAGE_DISPLAYFORM:
					text = SPMobileUtility.GetAppRootDirName() + SPMobileUtility.GetDispFormFileNameForVersion(SPUtility.ContextCompatibilityLevel);
					break;
				}
			}
			else if (!SPUtility.StsStartsWith(text, "_layouts/"))
			{
				return SPUtility.ConvertToServiceRelUrl(text, ParentList.ParentWebUrl);
			}
			return text;
		}
	}

	/// <summary>Gets the server-relative URL of the form.</summary>
	/// <returns>A string containing the server-relative URL.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.ServerRelativeUrl)]
	[ClientCallable]
	public string ServerRelativeUrl
	{
		get
		{
			string namedStringItem = SPGlobal.GetNamedStringItem(m_node, "Url");
			if (SPUtility.StsStartsWith(namedStringItem, "_layouts/"))
			{
				return ParentList.Lists.Web.Url + "/" + namedStringItem;
			}
			return namedStringItem;
		}
	}

	/// <summary>Gets the GUID that identifies the form. </summary>
	/// <returns>A GUID that identifies the form.</returns>
	[ClientCallable(Name = "Id")]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)]
	public Guid ID => new Guid(SPGlobal.GetNamedStringItem(m_node, "Name"));

	internal string CanonicalId => SPObjectFactory.GetFormCanonicalId(this);

	/// <summary>Gets the type of the form.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.PAGETYPE" /> value that indicates the type of the form.</returns>
	[ClientCallable(Name = "FormType")]
	public PAGETYPE Type
	{
		get
		{
			string namedStringItem = SPGlobal.GetNamedStringItem(m_node, "Type");
			return SPFormCollection.FormString2Type(namedStringItem);
		}
	}

	internal bool UseLegacyForm => SPGlobal.GetNamedBoolItem(m_node, "UseLegacyForm");

	/// <summary>Gets the name of a predefined control template for the form toolbar.</summary>
	/// <returns>A string that contains the name of the control template.</returns>
	public string ToolbarTemplateName => SPGlobal.GetNamedStringItem(m_node, "ToolbarTemplate");

	/// <summary>Gets the name of a predefined control template for the form.</summary>
	/// <returns>A string containing the name of the control template.</returns>
	public string TemplateName
	{
		get
		{
			string text = SPGlobal.GetNamedStringItem(m_node, "Template");
			if (string.IsNullOrEmpty(text))
			{
				text = Forms.List.BaseType switch
				{
					SPBaseType.DocumentLibrary => "DocumentLibraryForm", 
					SPBaseType.Survey => (Type != PAGETYPE.PAGE_DISPLAYFORM) ? "SurveyForm" : "ListForm", 
					_ => "ListForm", 
				};
			}
			return text;
		}
	}

	public string JSLink
	{
		get
		{
			return SPGlobal.GetNamedStringItem(m_node, "JSLink");
		}
		set
		{
			SPGlobal.SetNamedStringItem(m_node.OwnerDocument, m_node, "JSLink", value);
		}
	}

	/// <summary>Gets the schema in Collaborative Application Markup Language (CAML) that defines the form.</summary>
	/// <returns>A string that contains the CAML Schema.</returns>
	public string SchemaXml
	{
		get
		{
			SPFormCollection sPFormCollection = new SPFormCollection(ParentList);
			return sPFormCollection[Type].m_node.OuterXml;
		}
	}

	internal SPForm(SPFormCollection forms, XmlNode node)
	{
		m_Forms = forms;
		m_node = node;
	}
}
