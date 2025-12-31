using System;
using System.CodeDom.Compiler;
using System.ComponentModel;
using System.Diagnostics;
using System.Xml.Serialization;

namespace Microsoft.Office.Server.UserProfiles.ManagementAgent;

[DebuggerStepThrough]
[DesignerCategory("code")]
[GeneratedCode("System.Xml", "2.0.50727.3074")]
[Serializable]
[XmlType(Namespace = "http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService")]
public class ProfileChangeData
{
	private string profileIdentifierField;

	private string distinguishedNameField;

	private Guid objectGuidField;

	private string objectClassField;

	private PropertyChangeData[] propertyChangesField;

	private ChangeTypes changeTypeField;

	public string ProfileIdentifier
	{
		get
		{
			return profileIdentifierField;
		}
		set
		{
			profileIdentifierField = value;
		}
	}

	public string DistinguishedName
	{
		get
		{
			return distinguishedNameField;
		}
		set
		{
			distinguishedNameField = value;
		}
	}

	public Guid ObjectGuid
	{
		get
		{
			return objectGuidField;
		}
		set
		{
			objectGuidField = value;
		}
	}

	public string ObjectClass
	{
		get
		{
			return objectClassField;
		}
		set
		{
			objectClassField = value;
		}
	}

	public PropertyChangeData[] PropertyChanges
	{
		get
		{
			return propertyChangesField;
		}
		set
		{
			propertyChangesField = value;
		}
	}

	public ChangeTypes ChangeType
	{
		get
		{
			return changeTypeField;
		}
		set
		{
			changeTypeField = value;
		}
	}
}
