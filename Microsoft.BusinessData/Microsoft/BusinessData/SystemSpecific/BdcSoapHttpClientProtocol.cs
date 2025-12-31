using System;
using System.Collections.Generic;
using System.Net;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Permissions;
using System.Text;
using System.Threading;
using System.Web.Services.Protocols;
using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.BusinessData.SystemSpecific;

/// <summary>Represents a wrapper implementation of the <see cref="T:Microsoft.BusinessData.SystemSpecific.BdcSoapHttpClientProtocol" /> class where the implementation sets the implementation's credentials by reading the metadata defined in the external system instance object.</summary>
public class BdcSoapHttpClientProtocol : SoapHttpClientProtocol
{
	private IBdcSoapHttpClientProtocolExtension extension;

	private ILobSystemInstance lobSystemInstance;

	private Dictionary<string, SecureString> customHeaderCollection;

	private static Type extensionType;

	private static Type throttledWebResponseType;

	private static object syncRoot = new object();

	/// <summary>Gets or sets the external system instance object.</summary>
	/// <returns>The external system instance object.</returns>
	public ILobSystemInstance LobSystemInstance
	{
		get
		{
			return lobSystemInstance;
		}
		set
		{
			lobSystemInstance = value;
		}
	}

	/// <summary>Gets or sets the extension type.</summary>
	/// <returns>The extension type.</returns>
	public static Type ExtensionType
	{
		get
		{
			return extensionType;
		}
		set
		{
			if (!(extensionType == null))
			{
				return;
			}
			lock (syncRoot)
			{
				if (value == null || !typeof(IBdcSoapHttpClientProtocolExtension).IsAssignableFrom(value))
				{
					throw new InvalidOperationException();
				}
				if (extensionType == null)
				{
					extensionType = value;
				}
			}
		}
	}

	/// <summary>Gets or sets the ThrottledWebResponseType object.</summary>
	/// <returns>The ThrottledWebResponseType object.</returns>
	public static Type ThrottledWebResponseType
	{
		get
		{
			return throttledWebResponseType;
		}
		set
		{
			if (!(throttledWebResponseType == null))
			{
				return;
			}
			lock (syncRoot)
			{
				if (value == null || !value.IsSubclassOf(typeof(WebResponse)))
				{
					throw new InvalidOperationException();
				}
				if (throttledWebResponseType == null)
				{
					throttledWebResponseType = value;
				}
			}
		}
	}

	/// <summary>Gets the custom header collection.</summary>
	/// <returns>The custom header collection.</returns>
	public IDictionary<string, SecureString> BdcHttpCustomHeaderCollection
	{
		get
		{
			if (customHeaderCollection == null)
			{
				customHeaderCollection = new Dictionary<string, SecureString>(2);
			}
			return customHeaderCollection;
		}
	}

	internal IBdcSoapHttpClientProtocolExtension Extension
	{
		[ReflectionPermission(SecurityAction.Assert, MemberAccess = true, RestrictedMemberAccess = true)]
		[SecurityPermission(SecurityAction.Assert, ControlEvidence = true, ControlPolicy = true, UnmanagedCode = true)]
		get
		{
			if (extension == null)
			{
				lock (syncRoot)
				{
					extension = (IBdcSoapHttpClientProtocolExtension)Activator.CreateInstance(extensionType, this);
				}
			}
			return extension;
		}
	}

	/// <summary>Constructs a new instance of the class.</summary>
	public BdcSoapHttpClientProtocol()
	{
	}

	/// <summary>Overrides the implementation of the Invoke method of the <see cref="T:Microsoft.BusinessData.SystemSpecific.BdcSoapHttpClientProtocol" /> base class.</summary>
	/// <returns>The output object array.</returns>
	/// <param name="methodName">The method name.</param>
	/// <param name="parameters">The parameter object array.</param>
	protected new object[] Invoke(string methodName, object[] parameters)
	{
		if (methodName == null)
		{
			throw new ArgumentNullException("methodName");
		}
		VerifyExtensionIsAvailable();
		return extension.Invoke(methodName, parameters);
	}

	/// <summary>Overrides the implementation of the BeginInvoke method of the <see cref="T:Microsoft.BusinessData.SystemSpecific.BdcSoapHttpClientProtocol" /> base class.</summary>
	/// <returns>The asynchronous result.</returns>
	/// <param name="methodName">The method name.</param>
	/// <param name="parameters">The parameter object array.</param>
	/// <param name="callback">The callback function.</param>
	/// <param name="asyncState">The asynchronous state.</param>
	protected new IAsyncResult BeginInvoke(string methodName, object[] parameters, AsyncCallback callback, object asyncState)
	{
		if (methodName == null)
		{
			throw new ArgumentNullException("methodName");
		}
		VerifyExtensionIsAvailable();
		return extension.BeginInvoke(methodName, parameters, callback, asyncState);
	}

	/// <summary>Overrides the implementation of the EndInvoke method of the <see cref="T:Microsoft.BusinessData.SystemSpecific.BdcSoapHttpClientProtocol" /> base class.</summary>
	/// <returns>The object array.</returns>
	/// <param name="asyncResult">The asynchronous result.</param>
	protected new object[] EndInvoke(IAsyncResult asyncResult)
	{
		VerifyExtensionIsAvailable();
		return extension.EndInvoke(asyncResult);
	}

	/// <summary>Overrides the implementation of the InvokeAsync method of the <see cref="T:Microsoft.BusinessData.SystemSpecific.BdcSoapHttpClientProtocol" /> base class.</summary>
	/// <param name="methodName">The method name.</param>
	/// <param name="parameters">The parameter object array.</param>
	/// <param name="callback">The callback function.</param>
	protected new void InvokeAsync(string methodName, object[] parameters, SendOrPostCallback callback)
	{
		if (methodName == null)
		{
			throw new ArgumentNullException("methodName");
		}
		VerifyExtensionIsAvailable();
		extension.InvokeAsync(methodName, parameters, callback);
	}

	/// <summary>Overrides the implementation of the InvokeAsync method of the <see cref="T:Microsoft.BusinessData.SystemSpecific.BdcSoapHttpClientProtocol" /> base class.</summary>
	/// <param name="methodName">The method name.</param>
	/// <param name="parameters">The parameter object array.</param>
	/// <param name="callback">The callback function.</param>
	/// <param name="userState">The user state.</param>
	protected new void InvokeAsync(string methodName, object[] parameters, SendOrPostCallback callback, object userState)
	{
		if (methodName == null)
		{
			throw new ArgumentNullException("methodName");
		}
		VerifyExtensionIsAvailable();
		extension.InvokeAsync(methodName, parameters, callback, userState);
	}

	/// <summary>Overrides the GetWebReponse method of the SoapHttpClientProtocol base class and provides the ThrottledWebResponse object.</summary>
	/// <returns>The Web response.</returns>
	/// <param name="request">The Web request.</param>
	protected override WebResponse GetWebResponse(WebRequest request)
	{
		if (request == null)
		{
			throw new ArgumentNullException("request");
		}
		return Activator.CreateInstance(ThrottledWebResponseType, base.GetWebResponse(request), lobSystemInstance) as WebResponse;
	}

	/// <summary>Overrides the base class functionality to add custom HTTP headers.</summary>
	/// <returns>The Web request.</returns>
	/// <param name="uri">The URI of the Web service.</param>
	protected override WebRequest GetWebRequest(Uri uri)
	{
		WebRequest webRequest = base.GetWebRequest(uri);
		if (customHeaderCollection != null && webRequest != null)
		{
			foreach (string key in customHeaderCollection.Keys)
			{
				if (string.IsNullOrEmpty(key))
				{
					continue;
				}
				SecureString secureString = customHeaderCollection[key];
				if (secureString != null)
				{
					string text = null;
					IntPtr ptr = IntPtr.Zero;
					try
					{
						ptr = Marshal.SecureStringToBSTR(secureString);
						text = Marshal.PtrToStringBSTR(ptr);
					}
					finally
					{
						Marshal.FreeBSTR(ptr);
					}
					if (text != null)
					{
						webRequest.Headers.Add(key, Convert.ToBase64String(Encoding.UTF8.GetBytes(text)));
					}
				}
			}
		}
		return webRequest;
	}

	private void VerifyExtensionIsAvailable()
	{
		if (Extension == null)
		{
			throw new NotSupportedException();
		}
	}
}
