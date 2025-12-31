using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Workflow;

/// <summary>Represents a workflow modification.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPWorkflowModification
{
	private Guid m_subId;

	private Guid m_modificationId;

	private Guid m_modificationTypeId;

	private string m_contextData;

	private string m_nameFormatData;

	internal Guid SubscriptionId => m_subId;

	/// <summary>The ID of the workflow modification.</summary>
	/// <returns>A Guid that represents the workflow modification ID.</returns>
	public Guid Id => m_modificationId;

	public Guid TypeId => m_modificationTypeId;

	/// <summary>The context data that the user submitted by using the modification form</summary>
	/// <returns>A String that represents the context data.</returns>
	public string ContextData => m_contextData;

	public string NameFormatData => m_nameFormatData;

	internal string Xml
	{
		get
		{
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("<Mod>");
			stringBuilder.Append("<SubId>");
			stringBuilder.Append(SubscriptionId.ToString("B", CultureInfo.InvariantCulture).ToUpperInvariant());
			stringBuilder.Append("</SubId>");
			stringBuilder.Append("<Id>");
			stringBuilder.Append(Id.ToString("B", CultureInfo.InvariantCulture).ToUpperInvariant());
			stringBuilder.Append("</Id>");
			if (!object.Equals(Id, TypeId))
			{
				stringBuilder.Append("<TemplateId>");
				stringBuilder.Append(TypeId.ToString("B", CultureInfo.InvariantCulture).ToUpperInvariant());
				stringBuilder.Append("</TemplateId>");
			}
			if (!string.IsNullOrEmpty(ContextData))
			{
				stringBuilder.Append("<Data>");
				stringBuilder.Append(SPEncode.HtmlEncode(ContextData));
				stringBuilder.Append("</Data>");
			}
			if (!string.IsNullOrEmpty(NameFormatData))
			{
				stringBuilder.Append("<FormatData>");
				stringBuilder.Append(SPEncode.HtmlEncode(NameFormatData));
				stringBuilder.Append("</FormatData>");
			}
			stringBuilder.Append("</Mod>");
			return stringBuilder.ToString();
		}
	}

	internal SPWorkflowModification(Guid subscriptionId, Guid modificationId, Guid modificationTypeId, string contextData, string nameFormatData)
	{
		m_subId = subscriptionId;
		m_modificationId = modificationId;
		m_modificationTypeId = modificationTypeId;
		m_contextData = contextData;
		m_nameFormatData = nameFormatData;
	}
}
