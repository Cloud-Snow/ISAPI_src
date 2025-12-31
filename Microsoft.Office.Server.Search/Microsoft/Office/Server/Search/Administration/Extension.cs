using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a file name extension.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class Extension
{
	private const int MaxExtensionLength = 15;

	private string extension;

	private ExtensionCollection parent;

	private bool hasBeenDeleted;

	/// <summary>Gets the file name extension.</summary>
	/// <returns>A string containing the file name extension.</returns>
	public string FileExtension
	{
		get
		{
			ThrowIfDeleted();
			return extension;
		}
	}

	/// <summary>Gets the extension collection containing the <see cref="T:Microsoft.Office.Server.Search.Administration.Extension" /> object.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.ExtensionCollection" /> object that contains the file name extension.</returns>
	public ExtensionCollection Parent
	{
		get
		{
			ThrowIfDeleted();
			return parent;
		}
	}

	internal Extension(ExtensionCollection parent, string extension)
	{
		this.extension = FixExtensionFormat(extension);
		this.parent = parent;
	}

	private void ThrowIfDeleted()
	{
		if (hasBeenDeleted)
		{
			ULS.SendTraceTag(1684813434u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Extension '{0}' already deleted.", extension);
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectDeletedExceptionMessage), new object[1] { extension }));
		}
	}

	internal static string FixExtensionFormat(string ext)
	{
		if (ext[0] == '.')
		{
			ext = ext.Substring(1);
		}
		if (ext.Length > 15)
		{
			ULS.SendTraceTag(1684813616u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "'{0}' is not a valid length for an extension.", ext);
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TooLongMessage), new object[1] { 15 }));
		}
		return ext;
	}

	/// <summary>Deletes the file name extension.</summary>
	public void Delete()
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(parent.Parent.SearchApplication, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		ThrowIfDeleted();
		parent.Remove(this);
		hasBeenDeleted = true;
	}
}
