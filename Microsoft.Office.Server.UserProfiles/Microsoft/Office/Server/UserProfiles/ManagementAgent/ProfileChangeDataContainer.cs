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
public class ProfileChangeDataContainer
{
	private ProfileChangeData[] profileChangeDataField;

	private long lastIdField;

	private string lastChangeTokenField;

	public ProfileChangeData[] ProfileChangeData
	{
		get
		{
			return profileChangeDataField;
		}
		set
		{
			profileChangeDataField = value;
		}
	}

	public long LastId
	{
		get
		{
			return lastIdField;
		}
		set
		{
			lastIdField = value;
		}
	}

	public string LastChangeToken
	{
		get
		{
			return lastChangeTokenField;
		}
		set
		{
			lastChangeTokenField = value;
		}
	}
}
