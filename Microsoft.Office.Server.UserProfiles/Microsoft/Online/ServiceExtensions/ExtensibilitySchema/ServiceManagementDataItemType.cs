using System;
using System.CodeDom.Compiler;
using System.ComponentModel;
using System.Diagnostics;
using System.Xml.Serialization;

namespace Microsoft.Online.ServiceExtensions.ExtensibilitySchema;

[DebuggerStepThrough]
[DesignerCategory("code")]
[GeneratedCode("xsd", "4.0.30319.1")]
[Serializable]
[XmlType(Namespace = "http://schemas.microsoft.com/online/serviceextensions/2009/08/ExtensibilitySchema.xsd")]
public class ServiceManagementDataItemType : OfferDependentItem
{
	private string titleField;

	private string descriptionField;

	private string managementUrlField;

	private string managementTooltipField;

	private string shellHeaderLinkTextField;

	private string shellHeaderLinkUrlField;

	private ShellHeaderNavSubItemType[] shellHeaderSubItemField;

	private string learnMoreUrlField;

	private string learnMoreTooltipField;

	private ManagementSubitemType[] managementSubitemField;

	public string Title
	{
		get
		{
			return titleField;
		}
		set
		{
			titleField = value;
		}
	}

	public string Description
	{
		get
		{
			return descriptionField;
		}
		set
		{
			descriptionField = value;
		}
	}

	public string ManagementUrl
	{
		get
		{
			return managementUrlField;
		}
		set
		{
			managementUrlField = value;
		}
	}

	public string ManagementTooltip
	{
		get
		{
			return managementTooltipField;
		}
		set
		{
			managementTooltipField = value;
		}
	}

	public string ShellHeaderLinkText
	{
		get
		{
			return shellHeaderLinkTextField;
		}
		set
		{
			shellHeaderLinkTextField = value;
		}
	}

	public string ShellHeaderLinkUrl
	{
		get
		{
			return shellHeaderLinkUrlField;
		}
		set
		{
			shellHeaderLinkUrlField = value;
		}
	}

	[XmlElement("ShellHeaderSubItem")]
	public ShellHeaderNavSubItemType[] ShellHeaderSubItem
	{
		get
		{
			return shellHeaderSubItemField;
		}
		set
		{
			shellHeaderSubItemField = value;
		}
	}

	public string LearnMoreUrl
	{
		get
		{
			return learnMoreUrlField;
		}
		set
		{
			learnMoreUrlField = value;
		}
	}

	public string LearnMoreTooltip
	{
		get
		{
			return learnMoreTooltipField;
		}
		set
		{
			learnMoreTooltipField = value;
		}
	}

	[XmlElement("ManagementSubitem")]
	public ManagementSubitemType[] ManagementSubitem
	{
		get
		{
			return managementSubitemField;
		}
		set
		{
			managementSubitemField = value;
		}
	}
}
