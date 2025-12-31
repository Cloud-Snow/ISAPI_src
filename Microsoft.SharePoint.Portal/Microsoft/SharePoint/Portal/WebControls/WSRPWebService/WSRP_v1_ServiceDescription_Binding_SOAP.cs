using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Security.Permissions;
using System.Threading;
using System.Web.Services;
using System.Web.Services.Description;
using System.Web.Services.Protocols;
using System.Xml.Serialization;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls.WSRPWebService;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[DebuggerStepThrough]
[DesignerCategory("code")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[WebServiceBinding(Name = "WSRP_v1_ServiceDescription_Binding_SOAP", Namespace = "urn:oasis:names:tc:wsrp:v1:bind")]
public class WSRP_v1_ServiceDescription_Binding_SOAP : SoapHttpClientProtocol
{
	private SendOrPostCallback getServiceDescriptionOperationCompleted;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public event getServiceDescriptionCompletedEventHandler getServiceDescriptionCompleted;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public WSRP_v1_ServiceDescription_Binding_SOAP()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="getServiceDescription1"></param>
	[SoapDocumentMethod("urn:oasis:names:tc:wsrp:v1:getServiceDescription", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[return: XmlElement("getServiceDescriptionResponse", Namespace = "urn:oasis:names:tc:wsrp:v1:types")]
	public ServiceDescription getServiceDescription([XmlElement("getServiceDescription", Namespace = "urn:oasis:names:tc:wsrp:v1:types")] getServiceDescription getServiceDescription1)
	{
		object[] array = Invoke("getServiceDescription", new object[1] { getServiceDescription1 });
		return (ServiceDescription)array[0];
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="getServiceDescription1"></param>
	/// <param name="callback"></param>
	/// <param name="asyncState"></param>
	public IAsyncResult BegingetServiceDescription(getServiceDescription getServiceDescription1, AsyncCallback callback, object asyncState)
	{
		return BeginInvoke("getServiceDescription", new object[1] { getServiceDescription1 }, callback, asyncState);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="asyncResult"></param>
	public ServiceDescription EndgetServiceDescription(IAsyncResult asyncResult)
	{
		object[] array = EndInvoke(asyncResult);
		return (ServiceDescription)array[0];
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="getServiceDescription1"></param>
	public void getServiceDescriptionAsync(getServiceDescription getServiceDescription1)
	{
		getServiceDescriptionAsync(getServiceDescription1, null);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="getServiceDescription1"></param>
	/// <param name="userState"></param>
	public void getServiceDescriptionAsync(getServiceDescription getServiceDescription1, object userState)
	{
		if (getServiceDescriptionOperationCompleted == null)
		{
			getServiceDescriptionOperationCompleted = OngetServiceDescriptionOperationCompleted;
		}
		InvokeAsync("getServiceDescription", new object[1] { getServiceDescription1 }, getServiceDescriptionOperationCompleted, userState);
	}

	private void OngetServiceDescriptionOperationCompleted(object arg)
	{
		if (this.getServiceDescriptionCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.getServiceDescriptionCompleted(this, new getServiceDescriptionCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="userState"></param>
	public new void CancelAsync(object userState)
	{
		base.CancelAsync(userState);
	}
}
