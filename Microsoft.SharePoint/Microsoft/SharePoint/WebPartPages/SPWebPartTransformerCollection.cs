using System;
using System.Collections;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Represents a collection of WebPartTransformer objects.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPWebPartTransformerCollection : CollectionBase
{
	private bool _readOnly;

	/// <summary>Gets the read-only property. </summary>
	public bool IsReadOnly => _readOnly;

	/// <summary>Gets or sets the Item property.</summary>
	/// <param name="index"></param>
	public WebPartTransformer this[int index]
	{
		get
		{
			return (WebPartTransformer)base.List[index];
		}
		set
		{
			base.List[index] = value;
		}
	}

	/// <summary>Adds a Web Part transformer to the collection.</summary>
	/// <param name="transformer"></param>
	public int Add(WebPartTransformer transformer)
	{
		return base.List.Add(transformer);
	}

	private void CheckReadOnly()
	{
		if (_readOnly)
		{
			throw new InvalidOperationException(WebPartPageResource.GetString("SPWebPartTransformerCollection_ReadOnly"));
		}
	}

	/// <param name="transformer"></param>
	public bool Contains(WebPartTransformer transformer)
	{
		return base.List.Contains(transformer);
	}

	/// <summary>Copies the collection to an array of WebPartTransformer objects.</summary>
	/// <param name="array"></param>
	/// <param name="index"></param>
	public void CopyTo(WebPartTransformer[] array, int index)
	{
		base.List.CopyTo(array, index);
	}

	/// <summary>Gets the Web Part transformer at a particular index in the collection.</summary>
	/// <param name="transformer"></param>
	public int IndexOf(WebPartTransformer transformer)
	{
		return base.List.IndexOf(transformer);
	}

	/// <summary>Inserts a Web Part transformer at a specified index in the collection.</summary>
	/// <param name="index"></param>
	/// <param name="transformer"></param>
	public void Insert(int index, WebPartTransformer transformer)
	{
		base.List.Insert(index, transformer);
	}

	protected override void OnClear()
	{
		CheckReadOnly();
		base.OnClear();
	}

	protected override void OnInsert(int index, object value)
	{
		CheckReadOnly();
		if (base.List.Count > 0)
		{
			throw new InvalidOperationException(WebPartPageResource.GetString("SPWebPartTransformerCollection_NotEmpty"));
		}
		base.OnInsert(index, value);
	}

	protected override void OnRemove(int index, object value)
	{
		CheckReadOnly();
		base.OnRemove(index, value);
	}

	protected override void OnSet(int index, object oldValue, object newValue)
	{
		CheckReadOnly();
		base.OnSet(index, oldValue, newValue);
	}

	protected override void OnValidate(object value)
	{
		base.OnValidate(value);
		if (value == null)
		{
			throw new ArgumentNullException("value", WebPartPageResource.GetString("Collection_CantAddNull"));
		}
		if (!(value is WebPartTransformer))
		{
			throw new ArgumentException(WebPartPageResource.GetString("Collection_InvalidType", "WebPartTransformer"), "value");
		}
	}

	/// <summary>Removes the first occurrence of a specific transformer.</summary>
	/// <param name="transformer"></param>
	public void Remove(WebPartTransformer transformer)
	{
		base.List.Remove(transformer);
	}

	internal void SetReadOnly()
	{
		_readOnly = true;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.SPWebPartTransformerCollection" />class.</summary>
	public SPWebPartTransformerCollection()
	{
	}
}
