using System;
using System.CodeDom.Compiler;
using System.ComponentModel;
using System.Diagnostics;
using System.Net;
using System.Threading;
using System.Web.Services;
using System.Web.Services.Description;
using System.Web.Services.Protocols;

namespace Microsoft.SharePoint.Client.Application;

[DebuggerStepThrough]
[DesignerCategory("code")]
[GeneratedCode("wsdl", "2.0.50727.42")]
[WebServiceBinding(Name = "AuthenticationSoap", Namespace = "http://schemas.microsoft.com/sharepoint/soap/")]
public class Authentication : SoapHttpClientProtocol
{
	private SendOrPostCallback LoginOperationCompleted;

	private SendOrPostCallback ModeOperationCompleted;

	public event LoginCompletedEventHandler LoginCompleted;

	public event ModeCompletedEventHandler ModeCompleted;

	public Authentication(Uri uri)
	{
		base.Url = uri.ToString();
		base.Credentials = CredentialCache.DefaultCredentials;
	}

	[SoapDocumentMethod("http://schemas.microsoft.com/sharepoint/soap/Login", RequestNamespace = "http://schemas.microsoft.com/sharepoint/soap/", ResponseNamespace = "http://schemas.microsoft.com/sharepoint/soap/", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Wrapped)]
	public LoginResult Login(string username, string password)
	{
		object[] array = Invoke("Login", new object[2] { username, password });
		return (LoginResult)array[0];
	}

	public IAsyncResult BeginLogin(string username, string password, AsyncCallback callback, object asyncState)
	{
		return BeginInvoke("Login", new object[2] { username, password }, callback, asyncState);
	}

	public LoginResult EndLogin(IAsyncResult asyncResult)
	{
		object[] array = EndInvoke(asyncResult);
		return (LoginResult)array[0];
	}

	public void LoginAsync(string username, string password)
	{
		LoginAsync(username, password, null);
	}

	public void LoginAsync(string username, string password, object userState)
	{
		if (LoginOperationCompleted == null)
		{
			LoginOperationCompleted = OnLoginOperationCompleted;
		}
		InvokeAsync("Login", new object[2] { username, password }, LoginOperationCompleted, userState);
	}

	private void OnLoginOperationCompleted(object arg)
	{
		if (this.LoginCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.LoginCompleted(this, new LoginCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	[SoapDocumentMethod("http://schemas.microsoft.com/sharepoint/soap/Mode", RequestNamespace = "http://schemas.microsoft.com/sharepoint/soap/", ResponseNamespace = "http://schemas.microsoft.com/sharepoint/soap/", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Wrapped)]
	public AuthenticationMode Mode()
	{
		object[] array = Invoke("Mode", new object[0]);
		return (AuthenticationMode)array[0];
	}

	public IAsyncResult BeginMode(AsyncCallback callback, object asyncState)
	{
		return BeginInvoke("Mode", new object[0], callback, asyncState);
	}

	public AuthenticationMode EndMode(IAsyncResult asyncResult)
	{
		object[] array = EndInvoke(asyncResult);
		return (AuthenticationMode)array[0];
	}

	public void ModeAsync()
	{
		ModeAsync(null);
	}

	public void ModeAsync(object userState)
	{
		if (ModeOperationCompleted == null)
		{
			ModeOperationCompleted = OnModeOperationCompleted;
		}
		InvokeAsync("Mode", new object[0], ModeOperationCompleted, userState);
	}

	private void OnModeOperationCompleted(object arg)
	{
		if (this.ModeCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.ModeCompleted(this, new ModeCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	public new void CancelAsync(object userState)
	{
		base.CancelAsync(userState);
	}

	protected override WebRequest GetWebRequest(Uri uri)
	{
		WebRequest webRequest = base.GetWebRequest(uri);
		if (webRequest is HttpWebRequest)
		{
			HttpWebRequest httpWebRequest = (HttpWebRequest)webRequest;
			httpWebRequest.KeepAlive = false;
		}
		return webRequest;
	}
}
