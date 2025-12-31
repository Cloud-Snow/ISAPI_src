using System;
using System.Data.SqlClient;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Web.Services.Protocols;
using System.Xml;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.SoapServer;

/// <summary>A wrapper class that converts a SharePoint or COM exception to a SOAP exception so that it can be deserialized on the Visual Studio .NET client.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SoapServerException : SoapException
{
	private static string SharePointSoapNamespace = "http://schemas.microsoft.com/sharepoint/soap/";

	/// <summary>Gets a string representation of the frames on the call stack at the time the current exception was thrown.</summary>
	/// <returns>A string that contains stack trace information.</returns>
	public override string StackTrace => "";

	/// <summary>Gets the piece of code that caused the exception.</summary>
	/// <returns>A string that contains the piece of code that caused the exception.</returns>
	protected static string MyActor => null;

	/// <summary>Gets the value of the namespace URI (Uniform Resource Identifier) of the node on the SharePoint server where the exception occurred.</summary>
	/// <returns>A string representing the URI value of the namespace where the exception occurred.</returns>
	protected static string InfoNodeNameSpace => SharePointSoapNamespace;

	/// <summary>Gets the value of the the namespace URI (Uniform Resource Identifier) of the node on the server where the exception occurred.</summary>
	/// <returns>A string that represents the namespace URI where the exception occurred.</returns>
	protected static string DetailsNodeNameSpace => SoapException.DetailElementName.Namespace;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SoapServer.SoapServerException" /> class based on the specified XML node.</summary>
	/// <param name="details">A string that contains an XmlNode representing the application-specific error information.</param>
	protected SoapServerException(XmlNode details)
		: base(null, SoapException.ServerFaultCode, MyActor, details)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SoapServer.SoapServerException" /> class based on the specified message and fault code.</summary>
	/// <param name="message">Describes the current exception.</param>
	/// <param name="code">Specifies a SOAP fault code representing an error that occurred on the server.</param>
	protected SoapServerException(string message, XmlQualifiedName code)
		: base(message, code, MyActor)
	{
	}

	private static XmlNode MakeDetailsNode()
	{
		XmlDocument xmlDocument = new XmlDocument();
		return xmlDocument.CreateNode(XmlNodeType.Element, SoapException.DetailElementName.Name, DetailsNodeNameSpace);
	}

	/// <summary>Adds the error description to a node in a SOAP exception.</summary>
	/// <param name="node">Represents a single XML node in the SOAP message.</param>
	/// <param name="strError">Represents the error description.</param>
	protected static void AddErrorString(XmlNode node, string strError)
	{
		XmlNode xmlNode = node.OwnerDocument.CreateNode(XmlNodeType.Element, "errorstring", InfoNodeNameSpace);
		xmlNode.InnerText = strError;
		node.AppendChild(xmlNode);
	}

	/// <summary>Adds the error code to a node in a SOAP exception.</summary>
	/// <param name="node">Represents a single XML node in the SOAP message.</param>
	/// <param name="code">Represents the error code.</param>
	protected static void AddErrorCode(XmlNode node, int code)
	{
		XmlNode xmlNode = node.OwnerDocument.CreateNode(XmlNodeType.Element, "errorcode", InfoNodeNameSpace);
		xmlNode.InnerText = "0x" + code.ToString("x8");
		node.AppendChild(xmlNode);
	}

	/// <summary>Creates a node that contains the error description and the error code.</summary>
	/// <returns>A System.Xml.XmlNode that represents a single node in the SOAP message.</returns>
	/// <param name="strError">A string that contains the error description.</param>
	/// <param name="code">A 32-bit integer that represents the error code.</param>
	protected static XmlNode MakeDetailsNode(string strError, int code)
	{
		XmlNode xmlNode = MakeDetailsNode();
		AddErrorString(xmlNode, strError);
		AddErrorCode(xmlNode, code);
		return xmlNode;
	}

	/// <summary>Creates a node that contains the error description.</summary>
	/// <returns>A System.Xml.XmlNode that represents a single node in the SOAP message.</returns>
	/// <param name="strError">A string that contains the error description.</param>
	protected static XmlNode MakeDetailsNode(string strError)
	{
		XmlNode xmlNode = MakeDetailsNode();
		AddErrorString(xmlNode, strError);
		return xmlNode;
	}

	/// <summary>Creates a SOAP exception event and passes in the error description and the error code.</summary>
	/// <returns>A System.Web.Services.Protocols.SoapException that represents the exception that was thrown.</returns>
	/// <param name="strError">A string that contains the error description.</param>
	/// <param name="strCode">A 32-bit integer that specifies the error code.</param>
	protected static SoapException MakeSoapException(string strError, int strCode)
	{
		string strError2 = SPException.RemoveNativeStackMessage(strError);
		return new SoapServerException(MakeDetailsNode(strError2, strCode));
	}

	/// <summary>Creates a SOAP exception event and passes in the error description, error code, and the related exception that caused the current exception.</summary>
	/// <returns>A System.Web.Services.Protocols.SoapException that represents the SOAP exception that was thrown.</returns>
	/// <param name="strError">A string that contains the error description.</param>
	/// <param name="strCode">A 32-bit integer that specifies the error code.</param>
	/// <param name="e">An Exception that contains the related exception that caused the current exception.</param>
	protected static SoapException MakeSoapException(string strError, int strCode, Exception e)
	{
		string strError2 = SPException.RemoveNativeStackMessage(strError);
		return new SoapServerException(MakeDetailsNode(strError2, strCode));
	}

	/// <summary>Creates a SOAP exception event and passes in the error description.</summary>
	/// <returns>A System.Web.Services.Protocols.SoapException that represents the exception that was thrown.</returns>
	/// <param name="strError">A string that contains the error description.</param>
	protected static SoapException MakeSoapException(string strError)
	{
		string strError2 = SPException.RemoveNativeStackMessage(strError);
		return new SoapServerException(MakeDetailsNode(strError2));
	}

	/// <summary>Creates a SOAP exception event and passes in the SOAP fault code and an XML qualified name.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SoapServer.SoapServerException" /> object that represents the exception that was thrown.</returns>
	/// <param name="message">A string that describes the current exception.</param>
	/// <param name="code">Specifies a SOAP fault code representing an error that occurred on the server.</param>
	public static SoapServerException MakeSoapException(string message, XmlQualifiedName code)
	{
		string message2 = SPException.RemoveNativeStackMessage(message);
		return new SoapServerException(message2, code);
	}

	/// <summary>Throws an exception and provides additional details about the exception, including the description and the error code.</summary>
	/// <param name="strError">A string that contains the error description.</param>
	/// <param name="strCode">A 32-bit integer that specifies the error code.</param>
	public static void ThrowSoapException(string strError, int strCode)
	{
		throw MakeSoapException(strError, strCode);
	}

	/// <summary>Throws an exception and provides additional details about the exception including the description, the error code, and the InnerException information.</summary>
	/// <param name="strError">A string that contains the error description.</param>
	/// <param name="strCode">A 32-bit integer that specifies the error code.</param>
	/// <param name="inner">A System.Exception object that describes the error that caused the current exception.</param>
	public static void ThrowSoapException(string strError, int strCode, Exception inner)
	{
		throw MakeSoapException(strError, strCode, inner);
	}

	/// <summary>Handles an exception that is thrown.</summary>
	/// <returns>A System.Exception that is the base class of exceptions.</returns>
	/// <param name="ex">Contains the exception that is thrown.</param>
	public static Exception HandleException(Exception ex)
	{
		if (ex == null)
		{
			return MakeSoapException("NULL SOAP exception.");
		}
		if (ex is UnauthorizedAccessException)
		{
			return ex;
		}
		ULS.SendTraceTag(1635149432u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SOAP exception: {0}", ex);
		if (ex is SoapServerException)
		{
			return ex;
		}
		if (ex is NeedSsoCredentialsException)
		{
			return new SoapServerException(ex.Message, new XmlQualifiedName("Passthrough"));
		}
		if (ex is NeedHybridSsoCredentialsException)
		{
			return new SoapServerException(ex.Message, new XmlQualifiedName("Passthrough"));
		}
		if (ex is DataSourceControlDisabledException)
		{
			return new SoapServerException(ex.Message, new XmlQualifiedName("Passthrough"));
		}
		if (ex is SPException)
		{
			if (ex.InnerException is COMException ex2)
			{
				return MakeSoapException(ex2.Message, ex2.ErrorCode);
			}
			SPException ex3 = (SPException)ex;
			return MakeSoapException(ex.Message, ex3.ErrorCode);
		}
		if (ex is OutOfMemoryException)
		{
			return MakeSoapException(ex.Message, -2147024882);
		}
		if (ex is COMException)
		{
			COMException ex4 = (COMException)ex;
			return MakeSoapException(ex4.Message, ex4.ErrorCode);
		}
		if (ex is SqlException)
		{
			return MakeSoapException(SPResource.GetString(CultureInfo.CurrentUICulture, "GenericWebPartError"));
		}
		return MakeSoapException(ex.Message);
	}
}
