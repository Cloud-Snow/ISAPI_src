using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Utilities;

/// <summary>Provides access to methods that operate on URLs.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPUrlUtility
{
	private static readonly string[] s_rgstrAllowedProtocols = new string[12]
	{
		"http://", "https://", "file://", "file:\\\\", "ftp://", "mailto:", "news:", "nntp:", "rtsp://", "tel:",
		"pnm://", "mms://"
	};

	/// <summary>Returns an array of allowed URL protocols.</summary>
	/// <returns>A string array that contains the allowed protocols.</returns>
	public static string[] AllowedProtocols => s_rgstrAllowedProtocols.Clone() as string[];

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Utilities.SPUrlUtility" /> class.</summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedConstructor)]
	protected SPUrlUtility()
	{
	}

	/// <summary>Gets a Boolean value indicating whether the specified URL is a full URL and not a relative URL.</summary>
	/// <returns>true if the URL is a full URL; otherwise, false.</returns>
	/// <param name="url">A string that contains the URL.</param>
	public static bool IsUrlFull(string url)
	{
		Uri result;
		return Uri.TryCreate(url, UriKind.Absolute, out result);
	}

	/// <summary>Gets a Boolean value indicating whether the specified URL is a relative URL and not a full URL.</summary>
	/// <returns>true if the URL is a relative URL; otherwise, false.</returns>
	/// <param name="url">A string that contains the URL.           </param>
	public static bool IsUrlRelative(string url)
	{
		Uri result;
		return Uri.TryCreate(url, UriKind.Relative, out result);
	}

	/// <summary>Gets a Boolean value indicating whether the specified URL uses a supported protocol.</summary>
	/// <returns>true if the URL uses a supported protocol; otherwise, false.</returns>
	/// <param name="fullOrRelativeUrl">A string that contains the full or relative URL.</param>
	public static bool IsProtocolAllowed(string fullOrRelativeUrl)
	{
		return IsProtocolAllowed(fullOrRelativeUrl, allowRelativeUrl: true);
	}

	/// <summary>Gets a Boolean value indicating whether the specified URL uses a supported protocol.</summary>
	/// <returns>true if the URL uses a supported protocol; otherwise, false.</returns>
	/// <param name="fullOrRelativeUrl">A string that contains the full or relative URL.</param>
	/// <param name="allowRelativeUrl">true to allow a relative URL as the <paramref name="fullOrRelativeUrl" /> parameter; otherwise, false. </param>
	public static bool IsProtocolAllowed(string fullOrRelativeUrl, bool allowRelativeUrl)
	{
		if (fullOrRelativeUrl == null || fullOrRelativeUrl.Length <= 0)
		{
			if (allowRelativeUrl)
			{
				return true;
			}
			return false;
		}
		fullOrRelativeUrl = fullOrRelativeUrl.Split('?')[0];
		int num = fullOrRelativeUrl.IndexOf(':');
		if (num == -1)
		{
			if (allowRelativeUrl)
			{
				return true;
			}
			return false;
		}
		if (s_rgstrAllowedProtocols == null)
		{
			return false;
		}
		fullOrRelativeUrl = fullOrRelativeUrl.ToLower(CultureInfo.InvariantCulture).TrimStart();
		string[] array = s_rgstrAllowedProtocols;
		foreach (string value in array)
		{
			if (fullOrRelativeUrl.StartsWith(value))
			{
				return true;
			}
		}
		return false;
	}

	/// <summary>Gets a Boolean value that indicates whether the specified character can be used in a URL.</summary>
	/// <returns>true if the character can be used in a URL; otherwise, false.</returns>
	/// <param name="character">A 16-bit <see cref="T:System.Char" /> representing the character.</param>
	public static bool IsLegalCharInUrl(char character)
	{
		return SPUtilityInternal.IsLegalCharInUrl(character, fAllowSlash: false);
	}

	/// <summary>Returns the integer index of an illegal character in the specified URL leaf name.</summary>
	/// <returns>A 32-bit integer representing the index of the illegal character within the leaf name. </returns>
	/// <param name="strLeafName">A string that contains the leaf name.</param>
	public static int IndexOfIllegalCharInUrlLeafName(string strLeafName)
	{
		return SPGlobal.IndexOfIllegalCharInUrlLeafName(strLeafName);
	}

	public static bool IsLegalFileName(string name)
	{
		return IsLegalFileName(name, fAllowSlash: false);
	}

	internal static bool IsLegalFileName(string name, bool fAllowSlash)
	{
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		if (name.Length == 0)
		{
			return false;
		}
		for (int i = 0; i < name.Length; i++)
		{
			if (!SPUtilityInternal.IsLegalCharInUrl(name[i], fAllowSlash))
			{
				return false;
			}
			if (name[i] == '.' && ((i == 0 && SPFarm.CheckFlag(ServerDebugFlags.DisallowLeadingDotInFileNames)) || i == name.Length - 1))
			{
				return false;
			}
		}
		return true;
	}

	public static bool AbsolutePathsEqual(Uri uriA, Uri uriB)
	{
		if (!uriA.IsAbsoluteUri || !uriB.IsAbsoluteUri)
		{
			return string.Equals(uriA.OriginalString, uriB.OriginalString, StringComparison.OrdinalIgnoreCase);
		}
		if (string.Equals(uriA.Scheme, uriB.Scheme, StringComparison.OrdinalIgnoreCase) && uriA.Port == uriB.Port && string.Equals(uriA.Host, uriB.Host, StringComparison.OrdinalIgnoreCase))
		{
			return string.Equals(SPHttpUtility.UrlPathDecode(uriA.AbsolutePath, allowHashParameter: true), SPHttpUtility.UrlPathDecode(uriB.AbsolutePath, allowHashParameter: true), StringComparison.OrdinalIgnoreCase);
		}
		return false;
	}

	/// <summary>Combines a specified URL path and nodes.</summary>
	/// <returns>A string that contains the combined path and nodes.</returns>
	/// <param name="baseUrlPath">A string representing a URL path.</param>
	/// <param name="additionalNodes">A string representing a node or nodes to combine with the path.</param>
	public static string CombineUrl(string baseUrlPath, string additionalNodes)
	{
		if (baseUrlPath == null)
		{
			return additionalNodes;
		}
		if (additionalNodes == null)
		{
			return additionalNodes;
		}
		if (baseUrlPath.EndsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			if (additionalNodes.StartsWith("/", StringComparison.OrdinalIgnoreCase))
			{
				baseUrlPath = baseUrlPath.TrimEnd('/');
			}
			return baseUrlPath + additionalNodes;
		}
		if (additionalNodes.StartsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			return baseUrlPath + additionalNodes;
		}
		return baseUrlPath + "/" + additionalNodes;
	}

	internal static string CombineUrl(params string[] segments)
	{
		if (segments == null || segments.Length == 0)
		{
			return string.Empty;
		}
		StringBuilder stringBuilder = new StringBuilder(segments[0]);
		for (int i = 1; i < segments.Length; i++)
		{
			string text = ExtractSegment(segments, i);
			string text2 = ExtractSegment(segments, i - 1);
			bool flag = text.StartsWith("/", StringComparison.Ordinal);
			bool flag2 = text2.EndsWith("/", StringComparison.Ordinal);
			if (flag2 != flag)
			{
				stringBuilder.Append(text);
			}
			else if (flag)
			{
				stringBuilder.Append(text, 1, text.Length - 1);
			}
			else
			{
				stringBuilder.Append("/").Append(text);
			}
		}
		return stringBuilder.ToString();
	}

	private static string ExtractSegment(string[] segments, int index)
	{
		string text = segments[index];
		if (text == null)
		{
			text = "/";
		}
		else if (text.Equals("/", StringComparison.Ordinal))
		{
			text = string.Empty;
		}
		return text;
	}
}
