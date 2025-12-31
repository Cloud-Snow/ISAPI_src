using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.Office.Server.Search.Administration.Extension" /> objects.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class ExtensionCollection : IEnumerable<Extension>, IEnumerable
{
	private Content parent;

	private bool isInclusionList;

	private List<Extension> extensions;

	/// <summary>Gets the parent <see cref="T:Microsoft.Office.Server.Search.Administration.Content" /> object for the file name extension collection.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.Content" /> object that represents the parent of the file name extension collection.</returns>
	public Content Parent => parent;

	/// <summary>Gets a Boolean value indicating whether file types in the extension list should be crawled or not.</summary>
	/// <returns>true if only the file types in the extension list are crawled; otherwise, false if the file types in the extension list are not crawled, but other file types are.</returns>
	public bool IsInclusionList => isInclusionList;

	/// <summary>Gets the number of <see cref="T:Microsoft.Office.Server.Search.Administration.Extension" /> objects in the collection.</summary>
	/// <returns>A 32-bit integer that indicates the number of file name extensions.</returns>
	public int Count => extensions.Count;

	/// <summary>Gets the specified extension in the collection.</summary>
	/// <returns>An <see cref="T:Microsoft.Office.Server.Search.Administration.Extension" />.object.</returns>
	/// <param name="ext">A string that contains the file name extension.</param>
	public Extension this[string ext]
	{
		get
		{
			ext = Extension.FixExtensionFormat(ext);
			foreach (Extension extension in extensions)
			{
				if (extension.FileExtension == ext)
				{
					return extension;
				}
			}
			ULS.SendTraceTag(1684813617u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Extension '{0}' not found.", ext);
			throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { ext }));
		}
	}

	internal ExtensionCollection(Content parent)
	{
		this.parent = parent;
		extensions = new List<Extension>();
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(this.parent.SearchApplication, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
		string[] array = null;
		isInclusionList = this.parent.SearchApplication.SearchApi.IsExtensionIncludeList();
		array = this.parent.SearchApplication.SearchApi.GetExtensionList();
		for (int i = 0; i < array.Length; i++)
		{
			extensions.Add(new Extension(this, array[i]));
		}
	}

	internal void Remove(Extension extension)
	{
		parent.SearchApplication.SearchApi.RemoveExtension(extension.FileExtension);
		extensions.Remove(extension);
	}

	IEnumerator<Extension> IEnumerable<Extension>.GetEnumerator()
	{
		return extensions.GetEnumerator();
	}

	/// <summary>Returns an enumerator that iterates through the extensions in the collection.</summary>
	/// <returns>An IEnumerator object that can be used to iterate through the collection.</returns>
	public IEnumerator GetEnumerator()
	{
		return extensions.GetEnumerator();
	}

	/// <summary>Creates the specified extension in the collection.</summary>
	/// <returns>An <see cref="T:Microsoft.Office.Server.Search.Administration.Extension" /> object representing the extension that was created.</returns>
	/// <param name="extension">A string specifying the extension to create.</param>
	public Extension Create(string extension)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(parent.SearchApplication, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		Extension extension2 = new Extension(this, extension);
		parent.SearchApplication.SearchApi.AddExtension(extension2.FileExtension);
		extensions.Add(extension2);
		return extension2;
	}

	/// <summary>Clears the extension collection.</summary>
	public void Clear()
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(parent.SearchApplication, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		parent.SearchApplication.SearchApi.ClearExtensionList();
		extensions.Clear();
	}

	/// <summary>Sets the value for the <see cref="P:Microsoft.Office.Server.Search.Administration.ExtensionCollection.IsInclusionList" /> property of the <see cref="T:Microsoft.Office.Server.Search.Administration.ExtensionCollection" /> class.</summary>
	/// <param name="isInclude">A Boolean value indicating whether file types listed in the extensions list are crawled.  true if only the file types in the extension list are crawled; otherwise, false if the file types in the extension list are not crawled, but other file types are. </param>
	public void SetIsInclusionList(bool isInclude)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(parent.SearchApplication, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		parent.SearchApplication.SearchApi.SetIsExtensionIncludeList(isInclude);
		isInclusionList = isInclude;
	}
}
