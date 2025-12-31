using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a query against the Recycle Bin.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPRecycleBinQuery
{
	private SPRecycleBinItemCollectionPosition m_itemCollectionPosition = SPRecycleBinItemCollectionPosition.FirstPage;

	private SPRecycleBinOrderBy m_orderBy;

	private bool m_ascending = true;

	private int m_rowLimit = 50;

	private SPRecycleBinItemState m_itemState = SPRecycleBinItemState.FirstStageRecycleBin;

	/// <summary>Gets or sets an object that is used to obtain the next set of rows in a paged view of the Recycle Bin.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRecycleBinItemCollectionPosition" /> object.</returns>
	public SPRecycleBinItemCollectionPosition ItemCollectionPosition
	{
		get
		{
			return m_itemCollectionPosition;
		}
		set
		{
			m_itemCollectionPosition = value;
		}
	}

	/// <summary>Gets or sets the column by which to order the Recycle Bin query.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRecycleBinOrderBy" /> value that specifies the column by which to order the query.</returns>
	public SPRecycleBinOrderBy OrderBy
	{
		get
		{
			return m_orderBy;
		}
		set
		{
			m_orderBy = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to sort in ascending order.</summary>
	/// <returns>true to sort in ascending order; otherwise, false.</returns>
	public bool IsAscending
	{
		get
		{
			return m_ascending;
		}
		set
		{
			m_ascending = value;
		}
	}

	/// <summary>Gets or sets a limit for the number of items returned in the query per page.</summary>
	/// <returns>A 32-bit integer that specifies the row limit.</returns>
	public int RowLimit
	{
		get
		{
			return m_rowLimit;
		}
		set
		{
			if (value <= 0)
			{
				throw new ArgumentException("value");
			}
			m_rowLimit = value;
		}
	}

	/// <summary>Gets or sets the Recycle Bin stage of items to return in the query.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRecycleBinItemState" /> value that specifies the Recycle Bin stage.</returns>
	public SPRecycleBinItemState ItemState
	{
		get
		{
			return m_itemState;
		}
		set
		{
			m_itemState = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPRecycleBinQuery" /> class.</summary>
	public SPRecycleBinQuery()
	{
	}
}
