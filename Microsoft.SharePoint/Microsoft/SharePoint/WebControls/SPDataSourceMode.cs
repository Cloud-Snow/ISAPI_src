using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Used to specify the mode of a SPDataSource.</summary>
[SubsetCallableType]
public enum SPDataSourceMode
{
	List,
	ListOfLists,
	CrossList,
	Webs,
	ListItem
}
