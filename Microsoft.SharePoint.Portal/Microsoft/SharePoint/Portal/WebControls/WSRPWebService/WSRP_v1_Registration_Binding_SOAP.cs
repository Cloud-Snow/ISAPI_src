using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Security.Permissions;
using System.Threading;
using System.Web.Services;
using System.Web.Services.Description;
using System.Web.Services.Protocols;
using System.Xml;
using System.Xml.Serialization;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls.WSRPWebService;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[DebuggerStepThrough]
[DesignerCategory("code")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[WebServiceBinding(Name = "WSRP_v1_Registration_Binding_SOAP", Namespace = "urn:oasis:names:tc:wsrp:v1:bind")]
public class WSRP_v1_Registration_Binding_SOAP : SoapHttpClientProtocol
{
	private SendOrPostCallback registerOperationCompleted;

	private SendOrPostCallback deregisterOperationCompleted;

	private SendOrPostCallback modifyRegistrationOperationCompleted;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public event registerCompletedEventHandler registerCompleted;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public event deregisterCompletedEventHandler deregisterCompleted;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public event modifyRegistrationCompletedEventHandler modifyRegistrationCompleted;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public WSRP_v1_Registration_Binding_SOAP()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="register1"></param>
	[SoapDocumentMethod("urn:oasis:names:tc:wsrp:v1:register", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[return: XmlElement("registerResponse", Namespace = "urn:oasis:names:tc:wsrp:v1:types")]
	public RegistrationContext register([XmlElement("register", Namespace = "urn:oasis:names:tc:wsrp:v1:types")] RegistrationData register1)
	{
		object[] array = Invoke("register", new object[1] { register1 });
		return (RegistrationContext)array[0];
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="register1"></param>
	/// <param name="callback"></param>
	/// <param name="asyncState"></param>
	public IAsyncResult Beginregister(RegistrationData register1, AsyncCallback callback, object asyncState)
	{
		return BeginInvoke("register", new object[1] { register1 }, callback, asyncState);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="asyncResult"></param>
	public RegistrationContext Endregister(IAsyncResult asyncResult)
	{
		object[] array = EndInvoke(asyncResult);
		return (RegistrationContext)array[0];
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="register1"></param>
	public void registerAsync(RegistrationData register1)
	{
		registerAsync(register1, null);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="register1"></param>
	/// <param name="userState"></param>
	public void registerAsync(RegistrationData register1, object userState)
	{
		if (registerOperationCompleted == null)
		{
			registerOperationCompleted = OnregisterOperationCompleted;
		}
		InvokeAsync("register", new object[1] { register1 }, registerOperationCompleted, userState);
	}

	private void OnregisterOperationCompleted(object arg)
	{
		if (this.registerCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.registerCompleted(this, new registerCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="deregister1"></param>
	[SoapDocumentMethod("urn:oasis:names:tc:wsrp:v1:deregister", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[return: XmlArray("deregisterResponse", Namespace = "urn:oasis:names:tc:wsrp:v1:types")]
	[return: XmlArrayItem("extensions", IsNullable = false)]
	public XmlElement[] deregister([XmlElement("deregister", Namespace = "urn:oasis:names:tc:wsrp:v1:types")] RegistrationContext deregister1)
	{
		object[] array = Invoke("deregister", new object[1] { deregister1 });
		return (XmlElement[])array[0];
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="deregister1"></param>
	/// <param name="callback"></param>
	/// <param name="asyncState"></param>
	public IAsyncResult Beginderegister(RegistrationContext deregister1, AsyncCallback callback, object asyncState)
	{
		return BeginInvoke("deregister", new object[1] { deregister1 }, callback, asyncState);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="asyncResult"></param>
	public XmlElement[] Endderegister(IAsyncResult asyncResult)
	{
		object[] array = EndInvoke(asyncResult);
		return (XmlElement[])array[0];
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="deregister1"></param>
	public void deregisterAsync(RegistrationContext deregister1)
	{
		deregisterAsync(deregister1, null);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="deregister1"></param>
	/// <param name="userState"></param>
	public void deregisterAsync(RegistrationContext deregister1, object userState)
	{
		if (deregisterOperationCompleted == null)
		{
			deregisterOperationCompleted = OnderegisterOperationCompleted;
		}
		InvokeAsync("deregister", new object[1] { deregister1 }, deregisterOperationCompleted, userState);
	}

	private void OnderegisterOperationCompleted(object arg)
	{
		if (this.deregisterCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.deregisterCompleted(this, new deregisterCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="modifyRegistration1"></param>
	[SoapDocumentMethod("urn:oasis:names:tc:wsrp:v1:modifyRegistration", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[return: XmlElement("modifyRegistrationResponse", Namespace = "urn:oasis:names:tc:wsrp:v1:types")]
	public RegistrationState modifyRegistration([XmlElement("modifyRegistration", Namespace = "urn:oasis:names:tc:wsrp:v1:types")] modifyRegistration modifyRegistration1)
	{
		object[] array = Invoke("modifyRegistration", new object[1] { modifyRegistration1 });
		return (RegistrationState)array[0];
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="modifyRegistration1"></param>
	/// <param name="callback"></param>
	/// <param name="asyncState"></param>
	public IAsyncResult BeginmodifyRegistration(modifyRegistration modifyRegistration1, AsyncCallback callback, object asyncState)
	{
		return BeginInvoke("modifyRegistration", new object[1] { modifyRegistration1 }, callback, asyncState);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="asyncResult"></param>
	public RegistrationState EndmodifyRegistration(IAsyncResult asyncResult)
	{
		object[] array = EndInvoke(asyncResult);
		return (RegistrationState)array[0];
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="modifyRegistration1"></param>
	public void modifyRegistrationAsync(modifyRegistration modifyRegistration1)
	{
		modifyRegistrationAsync(modifyRegistration1, null);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="modifyRegistration1"></param>
	/// <param name="userState"></param>
	public void modifyRegistrationAsync(modifyRegistration modifyRegistration1, object userState)
	{
		if (modifyRegistrationOperationCompleted == null)
		{
			modifyRegistrationOperationCompleted = OnmodifyRegistrationOperationCompleted;
		}
		InvokeAsync("modifyRegistration", new object[1] { modifyRegistration1 }, modifyRegistrationOperationCompleted, userState);
	}

	private void OnmodifyRegistrationOperationCompleted(object arg)
	{
		if (this.modifyRegistrationCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.modifyRegistrationCompleted(this, new modifyRegistrationCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="userState"></param>
	public new void CancelAsync(object userState)
	{
		base.CancelAsync(userState);
	}
}
