using System;
using Microsoft.Office.ConversionServices.Conversions;
using Microsoft.Office.Word.Server.Service;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Word.Server.Conversions;

/// <summary>Represents a group of conversions tracked as a unit.</summary>
public class ConversionJob : Microsoft.Office.ConversionServices.Conversions.ConversionJob
{
	/// <summary>Gets a value that specifies the unique ID corresponding to the current conversion job.</summary>
	/// <value>A Guid value specifying the unique ID for the job.</value>
	public new Guid JobId => base.JobId;

	/// <summary>Gets a value that specifies the collection of settings used for all conversions within the job.</summary>
	/// <value>A <see cref="T:Microsoft.Office.Word.Server.Conversions.ConversionJobSettings" /> object.</value>
	public new ConversionJobSettings Settings => base.Settings;

	/// <summary>Gets or sets a value that specifies the friendly name for the current conversion job.</summary>
	/// <value>A string value specifying the name for the job.</value>
	/// <remarks>The default value is <c>null</c>.</remarks>
	public new string Name
	{
		get
		{
			return base.Name;
		}
		set
		{
			base.Name = value;
		}
	}

	/// <summary>Gets a value that indicates whether the conversion job was cancelled.</summary>
	/// <value>If <c>true</c>, the processing of this job was cancelled.</value>
	public new bool Canceled => base.Canceled;

	/// <summary>Gets a value that indicates whether this job has been started using the <see cref="M:Microsoft.Office.Word.Server.Conversions.ConversionJob.Start" /> method. Once started, additional files cannot be added to the conversion job.</summary>
	/// <value>If <c>true</c>, the processing of this job has started.</value>
	public new bool Started => base.Started;

	/// <summary>Gets or sets a value that specifies the user credentials used to retrieve input files and save output files for the conversion job.</summary>
	/// <value>An SPUserToken value that specifies the user credentials.</value>
	/// <remarks>The default value is <c>null</c>, which uses Anonymous access.</remarks>
	public new SPUserToken UserToken
	{
		get
		{
			return base.UserToken;
		}
		set
		{
			base.UserToken = value;
		}
	}

	/// <summary>Gets or sets a value that specifies the site subscription of the conversion job.</summary>
	/// <value>A Guid value that specifies the subscription ID for the user's site subscription.</value>
	/// <remarks>The default value is <c>null</c>, which means that the SharePoint farm was not set up for multiple site subscriptions.</remarks>
	public new Guid? SubscriptionId
	{
		get
		{
			return base.SubscriptionId;
		}
		set
		{
			base.SubscriptionId = value;
		}
	}

	internal override SPUserToken ContextUserToken => UserToken;

	/// <summary>Creates a new <see cref="T:Microsoft.Office.Word.Server.Conversions.ConversionJob" /> with the specified <see cref="T:Microsoft.Office.Word.Server.Conversions.ConversionJobSettings" />.</summary>
	/// <param name="serviceApplicationProxy">A <see cref="T:Microsoft.Office.Word.Server.Service.WordServiceApplicationProxy" /> used to communicate with the Word Automation Services service application used to run the job.</param>
	/// <param name="settings">A <see cref="T:Microsoft.Office.Word.Server.Conversions.ConversionJobSettings" /> specifying the default settings for the conversion job.</param>
	public ConversionJob(WordServiceApplicationProxy serviceApplicationProxy, ConversionJobSettings settings)
		: base(serviceApplicationProxy, settings)
	{
	}

	/// <summary>Creates a new <see cref="T:Microsoft.Office.Word.Server.Conversions.ConversionJob" /> with default settings.</summary>
	/// <param name="serviceApplicationProxy">A <see cref="T:Microsoft.Office.Word.Server.Service.WordServiceApplicationProxy" /> used to communicate with the Word Automation Services service application used to run the job.</param>
	public ConversionJob(WordServiceApplicationProxy serviceApplicationProxy)
		: this(serviceApplicationProxy, new ConversionJobSettings())
	{
	}

	/// <summary>Creates a new <see cref="T:Microsoft.Office.Word.Server.Conversions.ConversionJob" /> with default settings.</summary>
	/// <param name="name">A string specifying the name of the Word Automation Services service application used to run the job.</param>
	public ConversionJob(string name)
		: this(WordServiceProxy.FindServiceProxy(SPFarm.Local, throwIfNotFound: true).FindProxy(name, throwIfNotFound: true))
	{
	}

	/// <summary>Creates a new <see cref="T:Microsoft.Office.Word.Server.Conversions.ConversionJob" /> with default settings.</summary>
	/// <param name="id">A Guid specifying the ID of the Word Automation Services service application used to run the job.</param>
	public ConversionJob(Guid id)
		: this(WordServiceProxy.FindServiceProxy(SPFarm.Local, throwIfNotFound: true).FindProxy(id, throwIfNotFound: true))
	{
	}

	/// <summary>Creates a new <see cref="T:Microsoft.Office.Word.Server.Conversions.ConversionJob" /> with the specified <see cref="T:Microsoft.Office.Word.Server.Conversions.ConversionJobSettings" />.</summary>
	/// <param name="name">A string specifying the name of the Word Automation Services service application used to run the job.</param>
	/// <param name="settings">A <see cref="T:Microsoft.Office.Word.Server.Conversions.ConversionJobSettings" /> specifying the default settings for the conversion job.</param>
	public ConversionJob(string name, ConversionJobSettings settings)
		: this(WordServiceProxy.FindServiceProxy(SPFarm.Local, throwIfNotFound: true).FindProxy(name, throwIfNotFound: true), settings)
	{
	}

	/// <summary>Creates a new <see cref="T:Microsoft.Office.Word.Server.Conversions.ConversionJob" /> with the specified <see cref="T:Microsoft.Office.Word.Server.Conversions.ConversionJobSettings" />.</summary>
	/// <param name="id">A Guid specifying the ID of the Word Automation Services service application used to run the job.</param>
	/// <param name="settings">A <see cref="T:Microsoft.Office.Word.Server.Conversions.ConversionJobSettings" /> specifying the default settings for the conversion job.</param>
	public ConversionJob(Guid id, ConversionJobSettings settings)
		: this(WordServiceProxy.FindServiceProxy(SPFarm.Local, throwIfNotFound: true).FindProxy(id, throwIfNotFound: true), settings)
	{
	}

	/// <summary>Adds a file to the list of conversions performed when the <see cref="M:Microsoft.Office.Word.Server.Conversions.ConversionJob.Start" /> method is called.</summary>
	/// <param name="inputFile">A string specifying the location of the input file. This location must be within the SharePoint farm.</param>
	/// <param name="outputFile">A string specifying the location where the output file will be saved. This location must be within the SharePoint farm.</param>
	public new void AddFile(string inputFile, string outputFile)
	{
		base.AddFile(inputFile, outputFile);
	}

	/// <summary>Adds all Word documents in a folder to the list of conversions performed when the <see cref="M:Microsoft.Office.Word.Server.Conversions.ConversionJob.Start" /> method is called.</summary>
	/// <param name="inputFolder">An <c>SPFolder</c> specifying the folder from which input files are obtained.</param>
	/// <param name="outputFolder">An <c>SPFolder</c> specifying the folder where output files are saved.</param>
	/// <param name="recursion"><c>True</c> to search this folder and all subfolders. Otherwise, only the current folder is searched.</param>
	public new void AddFolder(SPFolder inputFolder, SPFolder outputFolder, bool recursion)
	{
		base.AddFolder(inputFolder, outputFolder, recursion);
	}

	/// <summary>Adds all Word documents in a library to the list of conversions performed when the <see cref="M:Microsoft.Office.Word.Server.Conversions.ConversionJob.Start" /> method is called.</summary>
	/// <param name="inputList">An <c>SPList</c> specifying the library from which input files are obtained.</param>
	/// <param name="outputList">An <c>SPList</c> specifying the library where output files are saved.</param>
	public new void AddLibrary(SPList inputList, SPList outputList)
	{
		base.AddLibrary(inputList, outputList);
	}

	/// <summary>Start the processing of the conversion job.</summary>
	/// <remarks>Until this method is called, none of the conversions in the conversion job are started.</remarks>
	public new void Start()
	{
		base.Start();
	}

	/// <summary>Cancels the current conversion job.</summary>
	/// <remarks>When canceled, items with status NotStarted are not processed. However, InProgress items continue executing, and completed conversions are not deleted.</remarks>
	public new void Cancel()
	{
		base.Cancel();
	}

	/// <summary>Cancels the specified conversion job.</summary>
	/// <param name="serviceApplicationProxy">A <see cref="T:Microsoft.Office.Word.Server.Service.WordServiceApplicationProxy" /> used to communicate with the Word Automation Services service running the job.</param>
	/// <param name="jobId">A Guid specifying the JobId of the conversion job to be cancelled.</param>
	/// <param name="subscriptionId">A Guid specifying the ID for the site subscription of the job's creator. If the SharePoint farm was not set up for multiple site subscriptions, this parameter can be <c>null</c>.</param>
	/// <remarks>When canceled, items with status NotStarted are not processed. However, InProgress items continue executing, and completed conversions are not deleted.</remarks>
	public static void CancelJob(WordServiceApplicationProxy serviceApplicationProxy, Guid jobId, Guid? subscriptionId)
	{
		Microsoft.Office.ConversionServices.Conversions.ConversionJob.CancelJob(serviceApplicationProxy, jobId, subscriptionId);
	}

	/// <summary>Cancels the specified conversion job.</summary>
	/// <param name="name">A string specifying the name of the Word Automation Services service application running the job.</param>
	/// <param name="jobId">A Guid specifying the JobId of the conversion job to be cancelled.</param>
	/// <param name="subscriptionId">A Guid specifying the ID for the site subscription of the job's creator. If the SharePoint farm was not set up for multiple site subscriptions, this parameter can be <c>null</c>.</param>
	public static void CancelJob(string name, Guid jobId, Guid? subscriptionId)
	{
		WordServiceApplicationProxy serviceApplicationProxy = WordServiceProxy.FindServiceProxy(SPFarm.Local, throwIfNotFound: true).FindProxy(name, throwIfNotFound: true);
		CancelJob(serviceApplicationProxy, jobId, subscriptionId);
	}

	/// <summary>Cancels the specified conversion job.</summary>
	/// <param name="id">A Guid specifying the ID of the Word Automation Services service application running the job.</param>
	/// <param name="jobId">A Guid specifying the JobId of the conversion job to be cancelled.</param>
	/// <param name="subscriptionId">A Guid specifying the ID for the site subscription of the job's creator. If the SharePoint farm was not set up for multiple site subscriptions, this parameter can be <c>null</c>.</param>
	public static void CancelJob(Guid id, Guid jobId, Guid? subscriptionId)
	{
		WordServiceApplicationProxy serviceApplicationProxy = WordServiceProxy.FindServiceProxy(SPFarm.Local, throwIfNotFound: true).FindProxy(id, throwIfNotFound: true);
		CancelJob(serviceApplicationProxy, jobId, subscriptionId);
	}
}
