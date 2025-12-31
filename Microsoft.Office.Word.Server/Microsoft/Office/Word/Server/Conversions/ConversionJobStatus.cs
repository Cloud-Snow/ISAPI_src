using System;
using System.Collections.ObjectModel;
using Microsoft.Office.ConversionServices.Conversions;
using Microsoft.Office.Word.Server.Service;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Word.Server.Conversions;

/// <summary>Represents the state of an existing conversion job.</summary>
public class ConversionJobStatus : Microsoft.Office.ConversionServices.Conversions.ConversionJobStatus
{
	/// <summary>Gets the total number of items in this job.</summary>
	/// <value>An integer specifying the total number of conversion items in the job.</value>
	public new int Count => base.Count;

	/// <summary>Gets the total number of items that have not yet been processed within this job.</summary>
	/// <value>An integer specifying the total number of conversion items with a status of NotStarted.</value>
	public new int NotStarted => base.NotStarted;

	/// <summary>Gets the total number of items that are currently processing within this job.</summary>
	/// <value>An integer specifying the total number of conversion items with a status of InProgress.</value>
	public new int InProgress => base.InProgress;

	/// <summary>Gets the total number of items that have completed successfully within this job.</summary>
	/// <value>An integer specifying the total number of conversion items with a status of Succeeded.</value>
	public new int Succeeded => base.Succeeded;

	/// <summary>Gets the total number of items that have been canceled within this job.</summary>
	/// <value>An integer specifying the total number of conversion items with a status of Canceled.</value>
	public new int Canceled => base.Canceled;

	/// <summary>Gets the total number of items that have failed within this job.</summary>
	/// <value>An integer specifying the total number of conversion items with a status of Failed.</value>
	public new int Failed => base.Failed;

	/// <summary>Gets a value that specifies the friendly name for the current conversion job.</summary>
	/// <value>A string specifying the name for the job.</value>
	public new string Name => base.Name;

	/// <summary>Get the status for a single conversion job. A job can only be queried using the same credentials passed to the <see cref="P:Microsoft.Office.Word.Server.Conversions.ConversionJob.UserToken" /> property at creation time, or those of a farm administrator.</summary>
	/// <param name="serviceApplicationProxy">A <see cref="T:Microsoft.Office.Word.Server.Service.WordServiceApplicationProxy" /> used to communicate with the Word Automation Services service application being queried.</param>
	/// <param name="jobId">A Guid specfifying the unique ID of the conversion job being queried.</param>
	/// <param name="subscriptionId">A Guid specifying the ID for the site subscription used to filter the job list. If the SharePoint farm was not set up for multiple site subscriptions, this parameter can be <c>null</c>.</param>
	public ConversionJobStatus(WordServiceApplicationProxy serviceApplicationProxy, Guid jobId, Guid? subscriptionId)
		: base(serviceApplicationProxy, jobId, subscriptionId)
	{
	}

	/// <summary>Get the status for a single conversion job. A job can only be queried using the same credentials passed to the <see cref="P:Microsoft.Office.Word.Server.Conversions.ConversionJob.UserToken" /> property at creation time, or those of a farm administrator.</summary>
	/// <param name="name">A string specifying the name of the Word Automation Services service application being queried.</param>
	/// <param name="jobId">A Guid specfifying the unique ID of the conversion job being queried.</param>
	/// <param name="subscriptionId">A Guid specifying the ID for the site subscription used to filter the job list. If the SharePoint farm was not set up for multiple site subscriptions, this parameter can be <c>null</c>.</param>
	public ConversionJobStatus(string name, Guid jobId, Guid? subscriptionId)
		: this(WordServiceProxy.FindServiceProxy(SPFarm.Local, throwIfNotFound: true).FindProxy(name, throwIfNotFound: true), jobId, subscriptionId)
	{
	}

	/// <summary>Get the status for a single conversion job. A job can only be queried using the same credentials passed to the <see cref="P:Microsoft.Office.Word.Server.Conversions.ConversionJob.UserToken" /> property at creation time, or those of a farm administrator.</summary>&gt;
	/// <param name="id">A Guid specifying the ID of the Word Automation Services service application being queried.</param>
	/// <param name="jobId">A Guid specfifying the unique ID of the conversion job being queried.</param>
	/// <param name="subscriptionId">A Guid specifying the ID for the site subscription used to filter the job list. If the SharePoint farm was not set up for multiple site subscriptions, this parameter can be <c>null</c>.</param>
	public ConversionJobStatus(Guid id, Guid jobId, Guid? subscriptionId)
		: this(WordServiceProxy.FindServiceProxy(SPFarm.Local, throwIfNotFound: true).FindProxy(id, throwIfNotFound: true), jobId, subscriptionId)
	{
	}

	/// <summary>Get information about particular groups of items within the conversion job, based on their final status.</summary>
	/// <param name="types">An <see cref="T:Microsoft.Office.Word.Server.Conversions.ItemTypes" /> value that specifies the type(s) of items to retrieve.</param>
	/// <returns>A collection of <see cref="T:Microsoft.Office.Word.Server.Conversions.ConversionItemInfo" /> objects.</returns>
	public new ReadOnlyCollection<ConversionItemInfo> GetItems(ItemTypes types)
	{
		return base.GetItems(types);
	}

	/// <summary>Refresh the status of the conversion job.</summary>
	public new void Refresh()
	{
		base.Refresh();
	}

	/// <summary>Get all conversion jobs with one or more active items (items with a status of InProgress or NotStarted).</summary>
	/// <param name="serviceApplicationProxy">A <see cref="T:Microsoft.Office.Word.Server.Service.WordServiceApplicationProxy" /> used to communicate with the Word Automation Services service application being queried.</param>
	/// <param name="subscriptionId">A Guid specifying the ID for the site subscription used to filter the job list. If the SharePoint farm was not set up for multiple site subscriptions, this parameter can be <c>null</c>.</param>
	/// <returns>A collection of ID values corresponding to the job ID values for active conversion jobs.</returns>
	public static ReadOnlyCollection<ConversionJobInfo> GetAllActiveJobs(WordServiceApplicationProxy serviceApplicationProxy, Guid? subscriptionId)
	{
		return GetAllActiveJobs(serviceApplicationProxy, null, subscriptionId);
	}

	/// <summary>Get all conversion jobs with one or more active items (items with a status of InProgress or NotStarted).</summary>
	/// <param name="serviceApplicationProxy">A <see cref="T:Microsoft.Office.Word.Server.Service.WordServiceApplicationProxy" /> used to communicate with the Word Automation Services service application being queried.</param>
	/// <param name="subscriptionId">A Guid specifying the ID for the site subscription used to filter the job list. If the SharePoint farm was not set up for multiple site subscriptions, this parameter can be <c>null</c>.</param>
	/// <param name="user">An SPUserToken specifying the user credentials used to filter the job list.</param>
	/// <returns>A collection of ID values corresponding to the job ID values for active conversion jobs.</returns>
	public static ReadOnlyCollection<ConversionJobInfo> GetAllActiveJobs(WordServiceApplicationProxy serviceApplicationProxy, SPUserToken user, Guid? subscriptionId)
	{
		if (serviceApplicationProxy == null)
		{
			throw new ArgumentNullException("serviceApplicationProxy");
		}
		ConversionJobInfo[] jobs = Microsoft.Office.ConversionServices.Conversions.ConversionJobStatus.GetJobs(serviceApplicationProxy, user, subscriptionId, activeOnly: true, submittedOnly: true);
		return new ReadOnlyCollection<ConversionJobInfo>(jobs);
	}

	/// <summary>Get all conversion jobs with one or more active items (items with a status of InProgress or NotStarted).</summary>
	/// <param name="name">A string specifying the name of the Word Automation Services service application being queried.</param>
	/// <param name="subscriptionId">A Guid specifying the ID for the site subscription used to filter the job list. If the SharePoint farm was not set up for multiple site subscriptions, this parameter can be <c>null</c>.</param>
	/// <returns>A collection of ID values corresponding to the job ID values for active conversion jobs.</returns>
	public static ReadOnlyCollection<ConversionJobInfo> GetAllActiveJobs(string name, Guid? subscriptionId)
	{
		return GetAllActiveJobs(name, null, subscriptionId);
	}

	/// <summary>Get all conversion jobs with one or more active items (items with a status of InProgress or NotStarted).</summary>
	/// <param name="name">A string specifying the name of the Word Automation Services service application being queried.</param>
	/// <param name="subscriptionId">A Guid specifying the ID for the site subscription used to filter the job list. If the SharePoint farm was not set up for multiple site subscriptions, this parameter can be <c>null</c>.</param>
	/// <param name="user">An SPUserToken specifying the user credentials used to filter the job list.</param>
	/// <returns>A collection of ID values corresponding to the job ID values for active conversion jobs.</returns>
	public static ReadOnlyCollection<ConversionJobInfo> GetAllActiveJobs(string name, SPUserToken user, Guid? subscriptionId)
	{
		WordServiceApplicationProxy serviceApplicationProxy = WordServiceProxy.FindServiceProxy(SPFarm.Local, throwIfNotFound: true).FindProxy(name, throwIfNotFound: true);
		return GetAllActiveJobs(serviceApplicationProxy, user, subscriptionId);
	}

	/// <summary>Get all conversion jobs with one or more active items (items with a status of InProgress or NotStarted).</summary>
	/// <param name="id">A Guid specifying the ID of the Word Automation Services service application being queried.</param>
	/// <param name="subscriptionId">A Guid specifying the ID for the site subscription used to filter the job list. If the SharePoint farm was not set up for multiple site subscriptions, this parameter can be <c>null</c>.</param>
	/// <returns>A collection of ID values corresponding to the job ID values for active conversion jobs.</returns>
	public static ReadOnlyCollection<ConversionJobInfo> GetAllActiveJobs(Guid id, Guid? subscriptionId)
	{
		return GetAllActiveJobs(id, null, subscriptionId);
	}

	/// <summary>Get all conversion jobs with one or more active items (items with a status of InProgress or NotStarted).</summary>
	/// <param name="id">A Guid specifying the ID of the Word Automation Services service application being queried.</param>
	/// <param name="subscriptionId">A Guid specifying the ID for the site subscription used to filter the job list. If the SharePoint farm was not set up for multiple site subscriptions, this parameter can be <c>null</c>.</param>
	/// <param name="user">An SPUserToken specifying the user credentials used to filter the job list.</param>
	/// <returns>A collection of ID values corresponding to the job ID values for active conversion jobs.</returns>
	public static ReadOnlyCollection<ConversionJobInfo> GetAllActiveJobs(Guid id, SPUserToken user, Guid? subscriptionId)
	{
		WordServiceApplicationProxy serviceApplicationProxy = WordServiceProxy.FindServiceProxy(SPFarm.Local, throwIfNotFound: true).FindProxy(id, throwIfNotFound: true);
		return GetAllActiveJobs(serviceApplicationProxy, user, subscriptionId);
	}

	/// <summary>Get all conversion jobs.</summary>
	/// <param name="serviceApplicationProxy">A <see cref="T:Microsoft.Office.Word.Server.Service.WordServiceApplicationProxy" /> used to communicate with the Word Automation Services service application being queried.</param>
	/// <param name="subscriptionId">A Guid specifying the ID for the site subscription used to filter the job list. If the SharePoint farm was not set up for multiple site subscriptions, this parameter can be <c>null</c>.</param>&gt;
	/// <returns>List of job ids.</returns>
	public static ReadOnlyCollection<ConversionJobInfo> GetAllJobs(WordServiceApplicationProxy serviceApplicationProxy, Guid? subscriptionId)
	{
		return GetAllJobs(serviceApplicationProxy, null, subscriptionId);
	}

	/// <summary>Get all conversion jobs.</summary>
	/// <param name="serviceApplicationProxy">A <see cref="T:Microsoft.Office.Word.Server.Service.WordServiceApplicationProxy" /> used to communicate with the Word Automation Services service application being queried.</param>
	/// <param name="subscriptionId">A Guid specifying the ID for the site subscription used to filter the job list. If the SharePoint farm was not set up for multiple site subscriptions, this parameter can be <c>null</c>.</param>
	/// <param name="user">An SPUserToken specifying the user credentials used to filter the job list.</param>
	/// <returns>A collection of ID values corresponding to the job ID values for all conversion jobs.</returns>
	public static ReadOnlyCollection<ConversionJobInfo> GetAllJobs(WordServiceApplicationProxy serviceApplicationProxy, SPUserToken user, Guid? subscriptionId)
	{
		if (serviceApplicationProxy == null)
		{
			throw new ArgumentNullException("serviceApplicationProxy");
		}
		ConversionJobInfo[] jobs = Microsoft.Office.ConversionServices.Conversions.ConversionJobStatus.GetJobs(serviceApplicationProxy, user, subscriptionId, activeOnly: false, submittedOnly: true);
		return new ReadOnlyCollection<ConversionJobInfo>(jobs);
	}

	/// <summary>Get all conversion jobs.</summary>
	/// <param name="name">A string specifying the name of the Word Automation Services service application being queried.</param>
	/// <param name="subscriptionId">A Guid specifying the ID for the site subscription used to filter the job list. If the SharePoint farm was not set up for multiple site subscriptions, this parameter can be <c>null</c>.</param>
	/// <returns>A collection of ID values corresponding to the job ID values for all conversion jobs.</returns>
	public static ReadOnlyCollection<ConversionJobInfo> GetAllJobs(string name, Guid? subscriptionId)
	{
		return GetAllJobs(name, null, subscriptionId);
	}

	/// <summary>Get all conversion jobs.</summary>
	/// <param name="name">A string specifying the name of the Word Automation Services service application being queried.</param>
	/// <param name="subscriptionId">A Guid specifying the ID for the site subscription used to filter the job list. If the SharePoint farm was not set up for multiple site subscriptions, this parameter can be <c>null</c>.</param>
	/// <param name="user">An SPUserToken specifying the user credentials used to filter the job list.</param>
	/// <returns>A collection of ID values corresponding to the job ID values for all conversion jobs.</returns>
	public static ReadOnlyCollection<ConversionJobInfo> GetAllJobs(string name, SPUserToken user, Guid? subscriptionId)
	{
		WordServiceApplicationProxy serviceApplicationProxy = WordServiceProxy.FindServiceProxy(SPFarm.Local, throwIfNotFound: true).FindProxy(name, throwIfNotFound: true);
		return GetAllJobs(serviceApplicationProxy, user, subscriptionId);
	}

	/// <summary>Get all conversion jobs.</summary>
	/// <param name="id">A Guid specifying the ID of the Word Automation Services service application being queried.</param>
	/// <param name="subscriptionId">A Guid specifying the ID for the site subscription used to filter the job list. If the SharePoint farm was not set up for multiple site subscriptions, this parameter can be <c>null</c>.</param>
	/// <returns>A collection of ID values corresponding to the job ID values for all conversion jobs.</returns>
	public static ReadOnlyCollection<ConversionJobInfo> GetAllJobs(Guid id, Guid? subscriptionId)
	{
		return GetAllJobs(id, null, subscriptionId);
	}

	/// <summary>Get all conversion jobs.</summary>
	/// <param name="id">A Guid specifying the ID of the Word Automation Services service application being queried.</param>
	/// <param name="subscriptionId">A Guid specifying the ID for the site subscription used to filter the job list. If the SharePoint farm was not set up for multiple site subscriptions, this parameter can be <c>null</c>.</param>
	/// <param name="user">An SPUserToken specifying the user credentials used to filter the job list.</param>
	/// <returns>A collection of ID values corresponding to the job ID values for all conversion jobs.</returns>
	public static ReadOnlyCollection<ConversionJobInfo> GetAllJobs(Guid id, SPUserToken user, Guid? subscriptionId)
	{
		WordServiceApplicationProxy serviceApplicationProxy = WordServiceProxy.FindServiceProxy(SPFarm.Local, throwIfNotFound: true).FindProxy(id, throwIfNotFound: true);
		return GetAllJobs(serviceApplicationProxy, user, subscriptionId);
	}
}
