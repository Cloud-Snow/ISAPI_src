using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Utilities;

/// <summary>Provides methods for encoding strings.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPEncode
{
	/// <summary>Applies no encoding to the specified string and writes the string to the HTTP output content stream.</summary>
	/// <param name="response">The System.HttpResponse object for the current HTTP request.</param>
	/// <param name="str">The string to write but not encode.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static void WriteNoEncode(HttpResponse response, string str)
	{
		response.Write(NoEncode(str));
	}

	/// <summary>Applies no encoding to the specified integer and writes the integer to the HTTP output content stream.</summary>
	/// <param name="response">The System.HttpResponse object for the current HTTP request.</param>
	/// <param name="number">The 32-bit integer to write but not encode.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static void WriteNoEncode(HttpResponse response, int number)
	{
		response.Write(number);
	}

	/// <summary>Applies no encoding to the specified decimal value and writes the value to the HTTP output content stream.</summary>
	/// <param name="response">The System.HttpResponse object for the current HTTP request.</param>
	/// <param name="number">The decimal value to write but not encode.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static void WriteNoEncode(HttpResponse response, decimal number)
	{
		response.Write(number);
	}

	/// <summary>Encodes the specified string so that characters in embedded HTML tags are displayed as text in the browser, and writes the string to the HTTP output content stream.</summary>
	/// <param name="response">The System.HttpResponse object for the current HTTP request.</param>
	/// <param name="str">The string to encode.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static void WriteHtmlEncode(HttpResponse response, string str)
	{
		response.Write(HtmlEncode(str));
	}

	/// <summary>Encodes the specified string so that characters in embedded HTML tags are displayed as text in the browser and writes the string to the HTTP output content stream, but preserves multiple spaces within the string.</summary>
	/// <param name="response">The System.HttpResponse object for the current HTTP request.</param>
	/// <param name="str">The string to encode.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static void WriteHtmlEncodePreserveSpaces(HttpResponse response, string str)
	{
		response.Write(HtmlEncodePreserveSpaces(str));
	}

	/// <summary>Encodes the specified string, converting special characters to quoted UTF-8 format, and writes the string to the HTTP output content stream.</summary>
	/// <param name="response">The System.HttpResponse object for the current HTTP request.</param>
	/// <param name="str">The string to encode.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static void WriteUrlEncode(HttpResponse response, string str)
	{
		response.Write(UrlEncode(str));
	}

	/// <summary>Encodes the specified string and writes it to the HTTP output content stream, converting special characters to quoted UTF-8 format, but assumes that the string is a path component of a Universal Resource Locator (URL).</summary>
	/// <param name="response">The System.HttpResponse object for the current HTTP request.</param>
	/// <param name="str">The string to encode as a URL.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static void WriteUrlEncodeAsUrl(HttpResponse response, string str)
	{
		response.Write(UrlEncodeAsUrl(str));
	}

	/// <summary>Encodes a string for use in script and writes the string to the HTTP output content stream.</summary>
	/// <param name="response">The System.HttpResponse object for the current HTTP request.</param>
	/// <param name="str">The string to encode.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static void WriteScriptEncode(HttpResponse response, string str)
	{
		response.Write(ScriptEncode(str));
	}

	/// <summary>Applies no encoding to the specified string and writes the string in quotation marks to the HTTP output content stream.</summary>
	/// <param name="response">The System.HttpResponse object for the current HTTP request.</param>
	/// <param name="str">The string to write but not encode.</param>
	/// <param name="quoteChar">A System.Char object that specifies the character to use for quotation marks.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static void WriteNoEncodeWithQuote(HttpResponse response, string str, char quoteChar)
	{
		response.Write(quoteChar);
		response.Write(NoEncode(str));
		response.Write(quoteChar);
	}

	/// <summary>Applies no encoding to the specified integer and writes the integer in quotation marks to the HTTP output content stream.</summary>
	/// <param name="response">The System.HttpResponse object for the current HTTP request.</param>
	/// <param name="number">The 32-bit integer to write but not encode.</param>
	/// <param name="quoteChar">A System.Char object that specifies the character to use for quotation marks.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static void WriteNoEncodeWithQuote(HttpResponse response, int number, char quoteChar)
	{
		response.Write(quoteChar + number.ToString(CultureInfo.InvariantCulture) + quoteChar);
	}

	/// <summary>Applies no encoding to the specified decimal value and writes the value in quotation marks to the HTTP output content stream.</summary>
	/// <param name="response">The System.HttpResponse object for the current HTTP request.</param>
	/// <param name="number">The decimal value to write but not encode.</param>
	/// <param name="quoteChar">A System.Char object that specifies the character to use for quotation marks.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static void WriteNoEncodeWithQuote(HttpResponse response, decimal number, char quoteChar)
	{
		response.Write(quoteChar);
		response.Write(number.ToString(CultureInfo.InvariantCulture));
		response.Write(quoteChar);
	}

	/// <summary>Encodes the specified string so that characters in embedded HTML tags are displayed as text in the browser and writes the string to the HTTP output content stream, but preserves multiple spaces within the string and surrounds the string with quotation marks.</summary>
	/// <param name="response">The System.HttpResponse object for the current HTTP request.</param>
	/// <param name="str">The string to encode.</param>
	/// <param name="quoteChar">A System.Char object that specifies the character to use for quotation marks.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static void WriteHtmlEncodePreserveSpacesWithQuote(HttpResponse response, string str, char quoteChar)
	{
		response.Write(quoteChar);
		response.Write(HtmlEncodePreserveSpaces(str));
		response.Write(quoteChar);
	}

	/// <summary>Encodes the specified string so that characters in embedded HTML tags are displayed as text in the browser, and writes the string in quotation marks to the HTTP output content stream.</summary>
	/// <param name="response">The System.HttpResponse object for the current HTTP request.</param>
	/// <param name="str">The string to encode.</param>
	/// <param name="quoteChar">A System.Char that specifies the character to use for quotation marks.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static void WriteHtmlEncodeWithQuote(HttpResponse response, string str, char quoteChar)
	{
		response.Write(quoteChar);
		response.Write(HtmlEncode(str));
		response.Write(quoteChar);
	}

	/// <summary>Encodes the specified string, converting special characters to quoted UTF-8 format, and writes the string in quotation marks to the HTTP output content stream.</summary>
	/// <param name="response">The System.HttpResponse object for the current HTTP request.</param>
	/// <param name="str">The string to encode as a URL.</param>
	/// <param name="quoteChar">A System.Char object that specifies the character to use for quotation marks.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static void WriteUrlEncodeWithQuote(HttpResponse response, string str, char quoteChar)
	{
		response.Write(quoteChar);
		response.Write(UrlEncode(str));
		response.Write(quoteChar);
	}

	/// <summary>Encodes the specified string and writes it in quotation marks to the HTTP output content stream, converting special characters to quoted UTF-8 format, but assumes that the string is a path component of a URL.</summary>
	/// <param name="response">The System.HttpResponse object for the current HTTP request.</param>
	/// <param name="str">The string to encode as a URL.</param>
	/// <param name="quoteChar">A System.Char object that specifies the character to use for quotation marks.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static void WriteUrlEncodeAsUrlWithQuote(HttpResponse response, string str, char quoteChar)
	{
		response.Write(quoteChar);
		response.Write(UrlEncodeAsUrl(str));
		response.Write(quoteChar);
	}

	/// <summary>Encodes a string for use in script and writes the string in quotation marks to the HTTP output content stream.</summary>
	/// <param name="response">The System.HttpResponse object for the current HTTP request.</param>
	/// <param name="str">The string to encode.</param>
	/// <param name="quoteChar">A System.Char object that specifies the character to use for quotation marks.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static void WriteScriptEncodeWithQuote(HttpResponse response, string str, char quoteChar)
	{
		response.Write(quoteChar);
		response.Write(ScriptEncode(str));
		response.Write(quoteChar);
	}

	/// <summary>Applies no encoding to the specified string.</summary>
	/// <returns>A string that is not encoded. </returns>
	/// <param name="str">The string not to encode.</param>
	public static string NoEncode(string str)
	{
		return str;
	}

	/// <summary>Encodes the specified string so that special characters used in HTML are encoded as HTML entities.</summary>
	/// <returns>The encoded version of the string that is passed to the method. </returns>
	/// <param name="str">The string to encode.</param>
	public static string HtmlEncode(string str)
	{
		return SPHttpUtility.HtmlEncode(str);
	}

	/// <summary>Decodes the specified encoded string, replacing entities with HTML characters.</summary>
	/// <returns>The decoded version of the string that is passed to the method. </returns>
	/// <param name="str">The string to decode.</param>
	public static string HtmlDecode(string str)
	{
		return SPHttpUtility.HtmlDecode(str);
	}

	/// <summary>Encodes the specified string so that special characters used in HTML are encoded as HTML entities but spaces are preserved.</summary>
	/// <returns>The encoded version of the string that is passed to the method. </returns>
	/// <param name="str">The string to encode.</param>
	public static string HtmlEncodePreserveSpaces(string str)
	{
		return SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(str);
	}

	/// <summary>Encodes the specified string, converting special characters to quoted UTF-8 format.</summary>
	/// <returns>The encoded string. </returns>
	/// <param name="str">The string to encode.</param>
	public static string UrlEncode(string str)
	{
		return SPHttpUtility.UrlKeyValueEncode(str);
	}

	/// <summary>Encodes the specified string, converting special characters to quoted UTF-8 format, but assumes that the string is a path component of a URL.</summary>
	/// <returns>The encoded string. </returns>
	/// <param name="str">The string to encode as a URL.</param>
	public static string UrlEncodeAsUrl(string str)
	{
		return UrlEncodeAsUrl(str, encodeUnicodeCharacters: false);
	}

	/// <summary>Encodes the specified string, converting special characters to quoted UTF-8 format, but assumes that the string is a path component of a URL and encodes Unicode characters only if the <paramref name="encodeUnicodeCharacters" /> parameter is true.</summary>
	/// <returns>The encoded string. </returns>
	/// <param name="str">The string to encode as a URL.</param>
	/// <param name="encodeUnicodeCharacters">true to encode Unicode characters; otherwise, false.</param>
	public static string UrlEncodeAsUrl(string str, bool encodeUnicodeCharacters)
	{
		return SPHttpUtility.UrlPathEncode(str, allowHashParameter: true, encodeUnicodeCharacters);
	}

	/// <summary>Encodes a string for use in script.</summary>
	/// <returns>An encoded string for use in script. </returns>
	/// <param name="str">The string to encode.</param>
	public static string ScriptEncode(string str)
	{
		return SPHttpUtility.EcmaScriptStringLiteralEncode(str);
	}

	/// <summary>Encodes the specified XML string and removes control characters.</summary>
	/// <returns>The encoded string. </returns>
	/// <param name="str">The string to encode. </param>
	public static string XmlRemoveControlChars(string str)
	{
		return SPStringUtility.RemoveControlChars(str);
	}

	/// <summary>Returns a Boolean value that indicates whether the specified character is a legal character in Universal Resource Locator (URL) protocol.</summary>
	/// <returns>If true, the character is legal in URL protocol; otherwise, false. </returns>
	/// <param name="ch">A System.Char object that represents the character to evaluate.</param>
	public static bool IsLegalCharInUrl(char ch)
	{
		return SPUrlUtility.IsLegalCharInUrl(ch);
	}

	/// <summary>Decodes the encoded Universal Resource Locator (URL) string, removing quoted UTF-8 formatting for special characters.</summary>
	/// <returns>The decoded URL string. </returns>
	/// <param name="strEncodedUrl">The URL string to decode.</param>
	public static string UrlDecodeAsUrl(string strEncodedUrl)
	{
		return SPHttpUtility.UrlPathDecode(strEncodedUrl, allowHashParameter: true);
	}

	/// <summary> Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Utilities.SPEncode" /> class.</summary>
	public SPEncode()
	{
	}
}
