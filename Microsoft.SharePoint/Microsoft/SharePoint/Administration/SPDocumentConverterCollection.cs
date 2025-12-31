using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.Administration.SPDocumentConverter" /> objects that are available to a Web application.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPDocumentConverterCollection : SPPersistedChildCollection<SPDocumentConverter>
{
	/// <summary>Returns a sorted ArrayList of document converters that are available in the Web application.</summary>
	/// <returns>A System.Collections.ArrayList object that represents the document converters.</returns>
	/// <param name="fForUI">true to specify that the document converters appear in the user interface; otherwise, false.</param>
	public ArrayList SortedList(bool fForUI)
	{
		ArrayList arrayList = new ArrayList(base.Count);
		using (IEnumerator<SPDocumentConverter> enumerator = GetEnumerator())
		{
			while (enumerator.MoveNext())
			{
				SPDocumentConverter current = enumerator.Current;
				if (!fForUI || current.DisplayInUI)
				{
					arrayList.Add(current);
				}
			}
		}
		arrayList.Sort(new SPDocumentTransformerSorter());
		return arrayList;
	}

	/// <summary>Returns a sorted ArrayList of document converters that are available in the Web application and that support transformation of the specified file.</summary>
	/// <returns>A System.Collections.ArrayList object that represents the document converters.</returns>
	/// <param name="fileName">A string that specifies the name of a file to verify.</param>
	/// <param name="fForUI">true to specify that the document converters appear in the user interface; otherwise, false.</param>
	public ArrayList SortedList(string fileName, bool fForUI)
	{
		ArrayList arrayList = new ArrayList(base.Count);
		using (IEnumerator<SPDocumentConverter> enumerator = GetEnumerator())
		{
			while (enumerator.MoveNext())
			{
				SPDocumentConverter current = enumerator.Current;
				if (current.SupportsFile(fileName) && (!fForUI || current.DisplayInUI))
				{
					arrayList.Add(current);
				}
			}
		}
		arrayList.Sort(new SPDocumentTransformerSorter());
		return arrayList;
	}

	/// <summary>Returns the specified document converter from the collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPDocumentConverter" /> object that represents the document converter.</returns>
	/// <param name="ConverterId">A System.Guid that specifies the document converter.</param>
	public SPDocumentConverter GetConverter(Guid ConverterId)
	{
		using (IEnumerator<SPDocumentConverter> enumerator = GetEnumerator())
		{
			while (enumerator.MoveNext())
			{
				SPDocumentConverter current = enumerator.Current;
				if (current.ConverterId == ConverterId)
				{
					return current;
				}
			}
		}
		return null;
	}

	/// <summary>Removes the specified document converter from the collection.</summary>
	/// <param name="ConverterId">A System.Guid that specifies the document converter.</param>
	public void RemoveConverter(Guid ConverterId)
	{
		using IEnumerator<SPDocumentConverter> enumerator = GetEnumerator();
		while (enumerator.MoveNext())
		{
			SPDocumentConverter current = enumerator.Current;
			if (current.ConverterId == ConverterId)
			{
				Remove(current.Id);
				break;
			}
		}
	}

	/// <summary>Returns a Boolean value that indicates whether the document converter supports transformation of the specified file.</summary>
	/// <returns>true if the document converter supports transformation of the file; otherwise, false. The default value is false.</returns>
	/// <param name="fileName">A string that specifies the name of the file to verify.</param>
	public bool SystemSupportsFile(string fileName)
	{
		using (IEnumerator<SPDocumentConverter> enumerator = GetEnumerator())
		{
			while (enumerator.MoveNext())
			{
				SPDocumentConverter current = enumerator.Current;
				if (current.SupportsFile(fileName))
				{
					return true;
				}
			}
		}
		return false;
	}

	internal SPDocumentConverterCollection(SPPersistedObject parent)
		: base(parent)
	{
	}
}
