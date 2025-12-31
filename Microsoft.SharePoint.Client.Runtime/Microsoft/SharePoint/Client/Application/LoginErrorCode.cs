using System;
using System.CodeDom.Compiler;
using System.Xml.Serialization;

namespace Microsoft.SharePoint.Client.Application;

[GeneratedCode("wsdl", "2.0.50727.42")]
[Serializable]
[XmlType(Namespace = "http://schemas.microsoft.com/sharepoint/soap/")]
public enum LoginErrorCode
{
	NoError,
	NotInFormsAuthenticationMode,
	PasswordNotMatch
}
