using System;
using System.Xml;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.Query;

/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
public interface ILocationRuntime : IDisposable
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	bool SupportsAsync { get; }

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.Search.Administration.LocationConfiguration" />
	/// .</returns>
	LocationConfiguration Config { set; }

	Location Location { get; set; }

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Xml.XmlDocument" />
	/// .</returns>
	/// <param name="queryURL"></param>
	XmlDocument SendRequest(string queryURL);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.IAsyncResult" />
	/// .</returns>
	/// <param name="queryURL"></param>
	/// <param name="callback"></param>
	IAsyncResult SendRequest(string queryURL, ResultCallback callback);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Exception" />
	/// .</returns>
	Exception GetException();

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	/// <param name="str"></param>
	string EncodeForLocationQueryFormat(string str);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	/// <param name="str"></param>
	string DecodeForLocationQueryFormat(string str);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	void Close();
}
