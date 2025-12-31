using System;
using System.Security.Permissions;
using System.Xml.Serialization;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Administration;

/// <summary>The ReportMessage object is the base class for report messaging.</summary>
[Serializable]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlType("ReportMessage")]
public sealed class ReportMessage
{
	private string title;

	private DateTime time;

	private MessageSeverity severity;

	private string description;

	private string recommendation;

	private string objectName;

	private string phase;

	/// <summary>Gets or sets the title of this message.</summary>
	/// <returns>The title of this report message.</returns>
	[XmlAttribute(AttributeName = "Title")]
	public string Title
	{
		get
		{
			return title;
		}
		set
		{
			title = value;
		}
	}

	/// <summary>Gets or sets the time when this message occurs.</summary>
	/// <returns>A DateTime object that represents when this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ReportMessage" /> occurs.</returns>
	[XmlAttribute(AttributeName = "Time")]
	public DateTime Time
	{
		get
		{
			return time;
		}
		set
		{
			time = value;
		}
	}

	/// <summary>Gets or sets the severity for this message.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.Publishing.Administration.MessageSeverity" /> object that is associated with this message.</returns>
	[XmlAttribute(AttributeName = "Severity")]
	public MessageSeverity Severity
	{
		get
		{
			return severity;
		}
		set
		{
			severity = value;
		}
	}

	/// <summary>Gets or sets the message description.</summary>
	/// <returns>A string that describes the message.</returns>
	[XmlAttribute(AttributeName = "Description")]
	public string Description
	{
		get
		{
			return description;
		}
		set
		{
			description = value;
		}
	}

	/// <summary>Gets or sets the recommendation for this message.</summary>
	/// <returns>A string that contains this message recommendation.</returns>
	[XmlAttribute(AttributeName = "Recommendation")]
	public string Recommendation
	{
		get
		{
			return recommendation;
		}
		set
		{
			recommendation = value;
		}
	}

	/// <summary>Gets or sets the object name for this message.</summary>
	/// <returns>The name of the object with which this message is associated.</returns>
	[XmlAttribute(AttributeName = "ObjectName")]
	public string ObjectName
	{
		get
		{
			return objectName;
		}
		set
		{
			objectName = value;
		}
	}

	/// <summary>Gets or sets the phase for this message.</summary>
	[XmlAttribute(AttributeName = "Phase")]
	public string Phase
	{
		get
		{
			return phase;
		}
		set
		{
			phase = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Administration.ReportMessage" /> object.</summary>
	public ReportMessage()
	{
		time = DateTime.UtcNow;
	}

	/// <summary>Constructs a new <see cref="T:Microsoft.SharePoint.Publishing.Administration.ReportMessage" />object with one or more of the following parameters defined.</summary>
	/// <param name="title">The title of the report message.</param>
	/// <param name="severity">The <see cref="T:Microsoft.SharePoint.Publishing.Administration.MessageSeverity" /> object that is associated with this report message.</param>
	/// <param name="phase">The job phase in which this message occurs.</param>
	/// <param name="description">The report message text.</param>
	/// <param name="recommendation">A string that contains this message recommendation.</param>
	/// <param name="objectName">The name of the object with which this message is associated.</param>
	public ReportMessage(string title, MessageSeverity severity, string phase, string description, string recommendation, string objectName)
	{
		time = DateTime.UtcNow;
		this.title = title;
		this.severity = severity;
		this.phase = phase;
		this.description = description;
		this.recommendation = recommendation;
		this.objectName = objectName;
	}
}
