using System;
using System.Threading;

namespace Microsoft.BusinessData.SystemSpecific;

/// <summary>Represents an extension interface for the <see cref="T:Microsoft.BusinessData.SystemSpecific.BdcSoapHttpClientProtocol" /> class.</summary>
public interface IBdcSoapHttpClientProtocolExtension
{
	/// <summary>Invokes a method with the method name and returns the output.</summary>
	/// <returns>The output object array.</returns>
	/// <param name="methodName">The method name.</param>
	/// <param name="parameters">The parameter array.</param>
	object[] Invoke(string methodName, object[] parameters);

	/// <summary>Begins the invocation of a method.</summary>
	/// <returns>Returns <see cref="T:System.IAsyncResult" />.The asynchronous result.</returns>
	/// <param name="methodName">The method name.</param>
	/// <param name="parameters">The parameter object array.</param>
	/// <param name="callback">The callback function.</param>
	/// <param name="asyncState">The asynchronous state.</param>
	IAsyncResult BeginInvoke(string methodName, object[] parameters, AsyncCallback callback, object asyncState);

	/// <summary>Ends the invocation of a method.</summary>
	/// <returns>Returns <see cref="T:System.Object" />.The output object array.</returns>
	/// <param name="asyncResult">The asynchronous result.</param>
	object[] EndInvoke(IAsyncResult asyncResult);

	/// <summary>Invokes an asynchronous operation by using the method name, the parameter object array, and the callback function.</summary>
	/// <param name="methodName">The method name.</param>
	/// <param name="parameters">The parameter object array.</param>
	/// <param name="callback">The callback function.</param>
	void InvokeAsync(string methodName, object[] parameters, SendOrPostCallback callback);

	/// <summary>Invokes an asynchronous operation by using the method name, the parameter object array, the callback function, and the user state.</summary>
	/// <param name="methodName">The method name.</param>
	/// <param name="parameters">The parameter object array.</param>
	/// <param name="callback">The callback function.</param>
	/// <param name="userState">The user state.</param>
	void InvokeAsync(string methodName, object[] parameters, SendOrPostCallback callback, object userState);
}
