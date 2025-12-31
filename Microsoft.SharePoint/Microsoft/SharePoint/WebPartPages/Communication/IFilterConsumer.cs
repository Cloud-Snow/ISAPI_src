using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Used to consume a filter expression from a Web Part that has implemented an <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IFilterProvider" /> interface.</summary>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartParameters instead")]
public interface IFilterConsumer
{
	/// <summary>The initialization event for receiving the list of fields, and optionally field display names used to filter a list.</summary>
	event FilterConsumerInitEventHandler FilterConsumerInit;

	/// <summary>Responds to a request to set a filter from the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IFilterProvider.SetFilter" /> event of a provider Web Part.</summary>
	/// <param name="sender">A reference to the object that implements the IFilterProvider interface on the provider Web Part.</param>
	/// <param name="setFilterEventArgs">A <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.SetFilterEventArgs" /> object received from the SetFilter event which describes the filter to be used for the consumer Web Part.</param>
	void SetFilter(object sender, SetFilterEventArgs setFilterEventArgs);

	/// <summary>Used to respond to a request to clear a filter from a <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IFilterProvider.ClearFilter" /> event of a provider Web Part.</summary>
	/// <param name="sender">A reference to the object that implements the interface on the provider Web Part.</param>
	/// <param name="e">The event arguments that are passed from the ClearFilter event. This will be a NULL object.</param>
	void ClearFilter(object sender, EventArgs e);

	/// <summary>Used to respond to a message that no filter will be provided from the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IFilterProvider.NoFilter" /> event of a provider Web Part.</summary>
	/// <param name="sender">A reference to the object that implements the IFilterProvider interface on the provider Web Part.</param>
	/// <param name="e">The event arguments that are passed from the NoFilter Event. This will be a null object.</param>
	void NoFilter(object sender, EventArgs e);
}
