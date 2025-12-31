using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>The members of this namespace or class are reserved for internal use and are not intended to be used directly from your code.</summary>
/// <typeparam name="T"></typeparam>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class ListItemBasedCollection<T> : ListItemBasedReadOnlyCollection<T> where T : ListItemWrapper
{
	internal const uint MaxNumberItems = 2000u;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="name"></param>
	public T this[string name] => GetItem(name);

	protected internal virtual string MaxNumberItemsExceededErrorMsg => Resources.GetFormattedString("CDErrorMaxItemsExceededError", 2000u);

	internal ListItemBasedCollection(SPListItemCollection listItemCollection)
		: base(listItemCollection)
	{
	}

	internal T GetItem(string name)
	{
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentNullException("name");
		}
		CamlQueryHelper camlQueryHelper = new CamlQueryHelper(base.ListItemCollection.SourceQuery);
		camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.Eq, "Name", SPFieldType.Text, name);
		SPQuery query = camlQueryHelper.Query;
		query.RowLimit = 2u;
		SPListItemCollection items = base.ListItemCollection.List.GetItems(query);
		if (items.Count != 1)
		{
			throw new ArgumentOutOfRangeException("name", Resources.GetString("ErrorInvalidCollectionIndexer"));
		}
		return CreateItemInstance(items[0]);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="id"></param>
	/// <exception cref="T:System.ArgumentOutOfRangeException"></exception>
	public T GetItemById(Guid id)
	{
		if (id.Equals(Guid.Empty))
		{
			throw new ArgumentNullException("id");
		}
		CamlQueryHelper camlQueryHelper = new CamlQueryHelper(base.ListItemCollection.SourceQuery);
		camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.Eq, "ItemId", SPFieldType.Text, id.ToString());
		SPQuery query = camlQueryHelper.Query;
		query.RowLimit = 1u;
		SPListItemCollection items = base.ListItemCollection.List.GetItems(query);
		if (items.Count != 1)
		{
			throw new ArgumentOutOfRangeException("id", Resources.GetString("ErrorInvalidCollectionIndexer"));
		}
		return CreateItemInstance(items[0]);
	}

	internal abstract T CreateItemInstance();

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public T Add()
	{
		EnsureItemsLimit();
		T result = CreateItemInstance();
		result.Initialize(base.ListItemCollection.Add(), isNew: true);
		MarkAsModified();
		return result;
	}

	protected internal void EnsureItemsLimit()
	{
		if ((base.ListItemCollection != null && base.ListItemCollection.List != null && (long)base.ListItemCollection.List.ItemCount >= 2000L) || (base.ListItemCollection != null && (long)base.ListItemCollection.Count >= 2000L))
		{
			throw new InvalidOperationException(MaxNumberItemsExceededErrorMsg);
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="index"></param>
	public void Delete(int index)
	{
		InternalDelete(index);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="id"></param>
	public void DeleteById(int id)
	{
		InternalDeleteById(id);
	}
}
