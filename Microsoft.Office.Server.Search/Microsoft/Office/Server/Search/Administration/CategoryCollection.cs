using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.Office.Server.Search.Administration.Category" /> objects.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class CategoryCollection : IEnumerable<Category>, IEnumerable
{
	private Dictionary<string, Category> categoriesDictionary;

	private Schema schema;

	/// <summary>Gets the category with the specified name from the collection of categories.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.Category" /> object that represents the category.</returns>
	/// <param name="name"></param>
	public Category this[string name] => categoriesDictionary[name];

	/// <summary>Gets the category with the specified GUID from the collection of categories.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.Category" /> object that represents a category.</returns>
	/// <param name="propset">A GUID identifying the property set.</param>
	public Category this[Guid propset]
	{
		get
		{
			using (IEnumerator<Category> enumerator = GetEnumerator())
			{
				while (enumerator.MoveNext())
				{
					Category current = enumerator.Current;
					if (current != null && current.Contains(propset))
					{
						return current;
					}
				}
			}
			string text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { propset });
			ULS.SendTraceTag(1684878187u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "{0}", text);
			throw new KeyNotFoundException(text);
		}
	}

	/// <summary>Gets the number of <see cref="T:Microsoft.Office.Server.Search.Administration.Category" /> objects in the collection.</summary>
	/// <returns>A 32-bit integer containing the number of <see cref="T:Microsoft.Office.Server.Search.Administration.Category" /> objects in the collection.</returns>
	public int Count => categoriesDictionary.Count;

	internal Microsoft.Office.Server.Search.Administration.ISchemaDatabase Database => schema.Database;

	internal Schema Schema => schema;

	internal IInternalSearchServiceApplication SearchApplication => schema.SearchApplication;

	/// <summary>Returns a Boolean value that indicates whether the collection of categories contains the <see cref="T:Microsoft.Office.Server.Search.Administration.Category" /> object with the specified name.</summary>
	/// <returns>true indicates the <see cref="T:Microsoft.Office.Server.Search.Administration.CategoryCollection" /> class contains the specified <see cref="T:Microsoft.Office.Server.Search.Administration.Category" />; otherwise, false.</returns>
	/// <param name="name">A string specifying the name of the category.</param>
	public bool Contains(string name)
	{
		return categoriesDictionary.ContainsKey(name);
	}

	/// <summary>Returns a Boolean value that indicates whether the collection of categories contains the <see cref="T:Microsoft.Office.Server.Search.Administration.Category" /> object with the specified property set.</summary>
	/// <returns>true indicates the <see cref="T:Microsoft.Office.Server.Search.Administration.CategoryCollection" /> class contains the specified <see cref="T:Microsoft.Office.Server.Search.Administration.Category" />; otherwise, false.</returns>
	/// <param name="propset">A GUID identifying the property set.</param>
	public bool Contains(Guid propset)
	{
		using (IEnumerator<Category> enumerator = GetEnumerator())
		{
			while (enumerator.MoveNext())
			{
				Category current = enumerator.Current;
				if (current != null && current.Contains(propset))
				{
					return true;
				}
			}
		}
		return false;
	}

	/// <summary>Returns an enumerator that iterates through the categories in the collection.</summary>
	/// <returns>An IEnumerator object that can be used to iterate through the categories in the collection.</returns>
	public IEnumerator<Category> GetEnumerator()
	{
		return new CategoriesEnumerator(this);
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}

	/// <summary>Adds a new category to the category collection.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.Category" /> object that represents the category to add to the collection.</returns>
	/// <param name="name">A string that specifies the name for the category.</param>
	/// <param name="propset">A GUID that identifies the category's property set.</param>
	public Category Create(string name, Guid propset)
	{
		SecurityCheckForWriters();
		SecurityCheckForCentralAdmin();
		if (!Microsoft.Office.Server.Search.DataVerification.IsValidString(name, Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, Schema.MaxCharactersInName, out var message))
		{
			message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectInvalidName_FormatMessage), new object[3]
			{
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Category_Name),
				name,
				message
			});
			ULS.SendTraceTag(2115800u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, message);
			throw new InvalidNameException(message);
		}
		if (Contains(propset))
		{
			message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.PropsetGuidAlreadyOwned), new object[2]
			{
				propset,
				this[propset].name
			});
			ULS.SendTraceTag(1684878188u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, message);
			throw new CouldNotModifySchemaException(message);
		}
		Category category = new Category(schema, name, propset);
		categoriesDictionary.Add(category.name, category);
		Database.AddCategory(name, propset);
		category.MarkAsBacked();
		return category;
	}

	internal Dictionary<string, Category>.Enumerator GetEnumeratorInternal()
	{
		return categoriesDictionary.GetEnumerator();
	}

	internal CategoryCollection(Schema schema)
	{
		this.schema = schema;
		SecurityCheckForReaders();
		categoriesDictionary = new Dictionary<string, Category>(StringComparer.CurrentCultureIgnoreCase);
		Populate();
	}

	internal void Remove(Category category)
	{
		categoriesDictionary.Remove(category.name);
	}

	private void SecurityCheckForReaders()
	{
		if (schema.Owner == null)
		{
			Microsoft.Office.Server.Search.Query.UserVerification.ThrowIfNotSearchAdmin(schema.SearchApplication);
		}
		else
		{
			Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(schema.SearchApplication, schema.Owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
		}
	}

	private void SecurityCheckForWriters()
	{
		if (schema.Owner == null)
		{
			Microsoft.Office.Server.Search.Query.UserVerification.ThrowIfNotSearchAdmin(schema.SearchApplication);
		}
		else
		{
			Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(schema.SearchApplication, schema.Owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		}
	}

	private void SecurityCheckForCentralAdmin()
	{
		if (!schema.IsCentralAdmin)
		{
			throw new UnauthorizedAccessException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SecurityCheckForCentralAdmin_Exception));
		}
	}

	private void Populate()
	{
		categoriesDictionary = Database.GetCategories(schema);
	}
}
