using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Supports iterating over a <see cref="T:Microsoft.Office.Server.Search.Administration.CategoryCollection" /> object and reading its individual <see cref="T:Microsoft.Office.Server.Search.Administration.Category" /> objects.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class CategoriesEnumerator : IEnumerator<Category>, IDisposable, IEnumerator
{
	private CategoryCollection categories;

	private Dictionary<string, Category>.Enumerator enumerator;

	object IEnumerator.Current => Current;

	/// <summary>Gets the current element in the collection.</summary>
	/// <returns>The current <see cref="T:Microsoft.Office.Server.Search.Administration.Category" /> object in the collection.</returns>
	public Category Current => enumerator.Current.Value;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.CategoriesEnumerator" /> class.</summary>
	/// <param name="categories">The <see cref="T:Microsoft.Office.Server.Search.Administration.CategoryCollection" /> object through which to iterate.</param>
	public CategoriesEnumerator(CategoryCollection categories)
	{
		if (categories == null)
		{
			throw new ArgumentNullException("categories");
		}
		SearchObjectLevel level = ((categories.Schema.Owner == null) ? SearchObjectLevel.Ssa : categories.Schema.Owner.Level);
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(categories.SearchApplication, level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
		this.categories = categories;
		enumerator = this.categories.GetEnumeratorInternal();
	}

	/// <summary>Advances the enumerator to the next element of the collection.</summary>
	/// <returns>true if the enumerator was successfully advanced to the next element; otherwise, false if the enumerator has passed to the end of the collection.</returns>
	public bool MoveNext()
	{
		return enumerator.MoveNext();
	}

	/// <summary>Sets the enumerator to its initial position, which is before the first element in the collection.</summary>
	public void Reset()
	{
		enumerator = categories.GetEnumeratorInternal();
	}

	public void Dispose()
	{
		enumerator.Dispose();
	}
}
