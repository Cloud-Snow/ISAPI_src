using System;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class SmtGridView : SPGridView
{
	private int thumbcols;

	public int ThumbnailColumns
	{
		get
		{
			return thumbcols;
		}
		set
		{
			thumbcols = value;
		}
	}

	private int NumberOfCellsWithDataInLastRow
	{
		get
		{
			int num = 0;
			checked
			{
				if (Rows.Count > 0)
				{
					GridViewRow gridViewRow = Rows[Rows.Count - 1];
					foreach (TableCell cell in gridViewRow.Cells)
					{
						if (cell.Controls[0] is SmtPictureLibraryCell smtPictureLibraryCell && !string.IsNullOrEmpty(smtPictureLibraryCell.ThumbnailUrl))
						{
							num++;
						}
					}
				}
				return num;
			}
		}
	}

	protected override void OnInit(EventArgs e)
	{
		AutoGenerateColumns = false;
		base.OnInit(e);
	}

	protected override void OnDataBinding(EventArgs arguments)
	{
	}

	protected override void OnDataBound(EventArgs args)
	{
		base.DataBoundHasBeenRaised = true;
		base.OnDataBound(args);
		checked
		{
			if (ThumbnailColumns != 0)
			{
				if (Rows.Count > 0)
				{
					m_LowestDataItemIndex = PageIndex * PageSize * ThumbnailColumns;
					m_HighestDataItemIndex = m_LowestDataItemIndex + (Rows.Count - 1) * ThumbnailColumns + NumberOfCellsWithDataInLastRow - 1;
				}
				else
				{
					m_LowestDataItemIndex = -1;
					m_LowestDataItemIndex = -1;
				}
			}
		}
	}
}
