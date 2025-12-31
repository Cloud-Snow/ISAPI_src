using System;
using System.Collections;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

internal class ActivityHelper
{
	internal static void DoCorrectUpdateMethod(WorkflowContext theContext, int item, Guid listId, Hashtable properties, IListItemService hostInterface)
	{
		DoCorrectUpdateMethod(theContext, new SPItemKey(item), listId, properties, hostInterface);
	}

	internal static void DoCorrectUpdateMethod(WorkflowContext theContext, SPItemKey item, Guid listId, Hashtable properties, IListItemService hostInterface)
	{
		if (properties != null)
		{
			if (theContext == null)
			{
				throw new ArgumentNullException("theContext");
			}
			if (hostInterface == null)
			{
				throw new ArgumentNullException("hostInterface");
			}
			SPWeb web = theContext.Web;
			if (web == null)
			{
				throw new InvalidOperationException();
			}
			SPList sPList = web.Lists[listId];
			if (sPList == null)
			{
				throw new ArgumentException("listId");
			}
			if (sPList.BaseType == SPBaseType.DocumentLibrary)
			{
				hostInterface.UpdateDocument(Guid.Empty, listId, item.Id, properties, overwriteFromTemplate: false, null);
				return;
			}
			IListItemByKeyService listItemByKeyService = (IListItemByKeyService)hostInterface;
			listItemByKeyService.UpdateListItem(Guid.Empty, listId, item, properties);
		}
	}
}
