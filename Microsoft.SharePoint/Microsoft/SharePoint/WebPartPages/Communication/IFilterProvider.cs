using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Used to communicate with a Web Part that implements <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IFilterConsumer" /> interface to provide filter information to the consumer.</summary>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartParameters instead")]
public interface IFilterProvider
{
	/// <summary>Provides the filter expression for the consumer Web Part.</summary>
	event SetFilterEventHandler SetFilter;

	/// <summary>Notifies the consumer Web Part to clear the current filter.</summary>
	event ClearFilterEventHandler ClearFilter;

	/// <summary>Notifies the consumer Web Part that no filter will be provided.</summary>
	event NoFilterEventHandler NoFilter;

	/// <summary>An event handler for the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IFilterConsumer.FilterConsumerInit" /> event that receives the list of fields, and optionally field display names.</summary>
	/// <param name="sender">Reference to the object calling this method, which is typically this.</param>
	/// <param name="filterConsumerInitEventArgs">A FilterConsumerInitEventArgs object which contains the field list and optional field display names sent to the consumer Web Part.</param>
	void FilterConsumerInit(object sender, FilterConsumerInitEventArgs filterConsumerInitEventArgs);
}
