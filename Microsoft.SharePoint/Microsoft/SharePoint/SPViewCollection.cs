using System;
using System.Collections;
using System.Collections.Specialized;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Xml;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.SPView" /> objects.</summary>
[ClientCallableType(Name = "ViewCollection", CollectionChildItemType = typeof(SPView), CollectionIndexerMethodClientName = "GetById", CollectionCreateEntityMethodClientName = "Create", ServerTypeId = "{03C5D7A9-9541-4482-9919-CA0CCCF565A0}", SampleUrl = "{apiroot}/web/lists({listid})/Views")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPViewCollection : SPBaseCollection
{
	/// <summary>Specifies the type of view implemented for a list.</summary>
	[ClientCallableType(Name = "ViewType")]
	[SubsetCallableType]
	public enum SPViewType
	{
		[ClientCallable(Name = "None")]
		Invalid = 0,
		/// <summary>Represents a standard HTML view.</summary>
		Html = 1,
		/// <summary>Represents a datasheet view.</summary>
		Grid = 2048,
		/// <summary>Represents a calendar view.</summary>
		Calendar = 524288,
		/// <summary>Represents a view that displays recurring events.</summary>
		Recurrence = 8193,
		/// <summary>Represents a chart view.</summary>
		Chart = 131072,
		/// <summary>Represents a Gantt chart, which provides a graphical illustration of a schedule for planning, coordinating, and tracking specific tasks in a project.</summary>
		Gantt = 67108864
	}

	private SPList m_List;

	private int m_iCount;

	private object[,] m_arrViewSchema;

	private bool m_bViewsDataInited;

	private bool m_bPartialViewsDataInited;

	private int m_iDefaultViewIndex;

	private int m_iMobileDefaultViewIndex;

	private bool m_bFullBlownSchema;

	private bool m_bPartialViewSchema;

	/// <summary>Gets the parent list for the view collection. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the list.</returns>
	public SPList List => m_List;

	internal override bool IsDirty
	{
		get
		{
			if (m_bPartialViewSchema)
			{
				return !m_bPartialViewsDataInited;
			}
			return !m_bViewsDataInited;
		}
	}

	/// <summary>Gets the number of views in the collection. </summary>
	/// <returns>A 32-bit integer that indicates the number of views.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			EnsureViewSchema(m_bFullBlownSchema, !m_bPartialViewSchema);
			return m_iCount;
		}
	}

	/// <summary>Gets the complete view schemas for the collection. </summary>
	/// <returns>A Collaborative Application Markup Language (CAML) string that contains the view schemas.</returns>
	public string SchemaXml
	{
		get
		{
			if (m_List.HasExternalDataSource)
			{
				using (SPChunkedStringBuffer sPChunkedStringBuffer = new SPChunkedStringBuffer())
				{
					using (SPXmlTextWriter sPXmlTextWriter = new SPXmlTextWriter(sPChunkedStringBuffer))
					{
						sPXmlTextWriter.WriteStartElement("Views");
						IEnumerator enumerator = GetEnumerator();
						try
						{
							while (enumerator.MoveNext())
							{
								SPView sPView = (SPView)enumerator.Current;
								sPView.GetSchemaXml(sPXmlTextWriter);
							}
						}
						finally
						{
							IDisposable disposable = enumerator as IDisposable;
							if (disposable != null)
							{
								disposable.Dispose();
							}
						}
						sPXmlTextWriter.WriteEndElement();
						sPXmlTextWriter.Flush();
					}
					return sPChunkedStringBuffer.ToString();
				}
			}
			if (!m_bFullBlownSchema)
			{
				EnsureViewSchema(fullBlownSchema: true, bNeedInitallViews: true);
			}
			SPSecurity.SetListInHttpContext(HttpContext.Current, m_List.InternalName);
			SPStringCallback sPStringCallback = new SPStringCallback();
			m_List.Lists.Web.Request.GetSchemaXML(m_List.Lists.Web.Url, m_List.InternalName, 1u, bOnlyViewAttributes: false, bExtendedFieldsProperties: false, bNeedInitAll: true, sPStringCallback);
			return sPStringCallback.StringResult;
		}
	}

	internal SPView DefaultView
	{
		get
		{
			if (m_iDefaultViewIndex == -1)
			{
				return null;
			}
			return this[m_iDefaultViewIndex];
		}
	}

	internal SPView MobileDefaultView
	{
		get
		{
			if (m_iMobileDefaultViewIndex == -1)
			{
				return null;
			}
			return this[m_iMobileDefaultViewIndex];
		}
	}

	/// <summary>Gets the view object at the specified index in the collection. In Microsoft Visual C#, this property is an indexer for the <see cref="T:Microsoft.SharePoint.SPViewCollection" /> class.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPView" /> object that represents the view.</returns>
	/// <param name="iIndex">A 32-bit integer that specifies the index.</param>
	public SPView this[int iIndex]
	{
		get
		{
			if (iIndex < 0 || iIndex >= Count)
			{
				throw new ArgumentOutOfRangeException();
			}
			return new SPView(this, m_arrViewSchema, iIndex);
		}
	}

	/// <summary>Gets the view object with the specified name from the collection. In Microsoft Visual C#, this property is an indexer for the <see cref="T:Microsoft.SharePoint.SPViewCollection" /> class.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPView" /> object that represents the view.</returns>
	/// <param name="strDisplayName">A string that contains the name of the view.</param>
	public SPView this[[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] string strTitle]
	{
		[ClientCallableMethod(Name = "GetByTitle", CacheReturnValue = true, OperationType = OperationType.Read)]
		get
		{
			for (int i = 0; i < Count; i++)
			{
				SPView sPView = new SPView(this, m_arrViewSchema, i);
				if (sPView.Title == strTitle)
				{
					return sPView;
				}
			}
			throw new ArgumentException(SPResource.GetString("InvalidViewSpecified"));
		}
	}

	/// <summary>Gets the view object with the specified GUID from the collection. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPView" /> object that represents the view.</returns>
	/// <param name="guid"></param>
	public SPView this[Guid guid]
	{
		get
		{
			for (int i = 0; i < Count; i++)
			{
				Guid guid2 = new Guid((string)m_arrViewSchema[0, i]);
				if (guid == guid2)
				{
					return new SPView(this, m_arrViewSchema, i);
				}
			}
			throw new ArgumentException(SPResource.GetString("InvalidViewSpecified"));
		}
	}

	internal SPViewCollection(SPList list)
	{
		m_List = list;
		EnsureViewSchema(fullBlownSchema: true, bNeedInitallViews: true);
	}

	internal SPViewCollection(SPList list, bool fullBlownSchema)
	{
		m_List = list;
		EnsureViewSchema(fullBlownSchema, bNeedInitallViews: true);
	}

	internal SPViewCollection(SPList list, bool fullBlownSchema, bool needInitAllViews)
	{
		m_List = list;
		EnsureViewSchema(fullBlownSchema, needInitAllViews);
	}

	internal override object ItemAtIndex(int iIndex)
	{
		return this[iIndex];
	}

	internal override void Undirty()
	{
		EnsureViewSchema(m_bFullBlownSchema, !m_bPartialViewSchema);
	}

	internal void SetViewsStateAsDirty()
	{
		m_bViewsDataInited = false;
		m_bPartialViewsDataInited = false;
		m_arrViewSchema = null;
		m_List.Lists.SetListsStateAsDirty();
	}

	internal void EnsureViewSchema(bool fullBlownSchema, bool bNeedInitallViews)
	{
		if ((!m_bViewsDataInited && (bNeedInitallViews || !m_bPartialViewsDataInited)) || (!m_bFullBlownSchema && fullBlownSchema))
		{
			SPSecurity.SetListInHttpContext(HttpContext.Current, m_List.InternalName);
			SP2DSafeArrayWriter sP2DSafeArrayWriter = new SP2DSafeArrayWriter();
			m_List.Lists.Web.Request.GetViewsSchemaXml(m_List.Lists.Web.Url, m_List.InternalName, fullBlownSchema, bNeedInitallViews, sP2DSafeArrayWriter, out var plDefaultViewIndex, out var plMobileDefaultViewIndex);
			m_iDefaultViewIndex = plDefaultViewIndex;
			m_iMobileDefaultViewIndex = plMobileDefaultViewIndex;
			if (bNeedInitallViews)
			{
				m_bViewsDataInited = true;
				m_bPartialViewsDataInited = true;
			}
			else
			{
				m_iDefaultViewIndex = plDefaultViewIndex;
				m_bPartialViewsDataInited = true;
			}
			m_arrViewSchema = sP2DSafeArrayWriter.DataArray;
			m_iCount = sP2DSafeArrayWriter.RowCount;
			m_bFullBlownSchema = fullBlownSchema;
			m_bPartialViewSchema = !bNeedInitallViews;
		}
	}

	[ClientCallableMethod(CacheReturnValue = true, OperationType = OperationType.Read)]
	internal SPView GetById(Guid guidId)
	{
		return this[guidId];
	}

	internal SPView TryGetById(Guid guid)
	{
		for (int i = 0; i < Count; i++)
		{
			Guid guid2 = new Guid((string)m_arrViewSchema[0, i]);
			if (guid == guid2)
			{
				return new SPView(this, m_arrViewSchema, i);
			}
		}
		return null;
	}

	public SPView GetViewByBaseViewId(string baseViewId)
	{
		IEnumerator enumerator = GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				SPView sPView = (SPView)enumerator.Current;
				if (sPView.BaseViewID == baseViewId)
				{
					return sPView;
				}
			}
		}
		finally
		{
			IDisposable disposable = enumerator as IDisposable;
			if (disposable != null)
			{
				disposable.Dispose();
			}
		}
		return null;
	}

	internal SPView GetViewByDisplayName(string strDisplayName)
	{
		for (int i = 0; i < Count; i++)
		{
			SPView sPView = new SPView(this, m_arrViewSchema, i);
			if (sPView.Title == strDisplayName)
			{
				return sPView;
			}
		}
		return null;
	}

	internal SPView GetDefaultViewForContentType(SPContentTypeId id)
	{
		IEnumerator enumerator = GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				SPView sPView = (SPView)enumerator.Current;
				if (sPView.DefaultViewForContentType && sPView.ContentTypeId == id)
				{
					return sPView;
				}
			}
		}
		finally
		{
			IDisposable disposable = enumerator as IDisposable;
			if (disposable != null)
			{
				disposable.Dispose();
			}
		}
		return DefaultView;
	}

	internal SPView GetMobileDefaultViewForContentType(SPContentTypeId id)
	{
		IEnumerator enumerator = GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				SPView sPView = (SPView)enumerator.Current;
				if (sPView.DefaultViewForContentType && sPView.ContentTypeId == id && sPView.MobileView)
				{
					return sPView;
				}
			}
		}
		finally
		{
			IDisposable disposable = enumerator as IDisposable;
			if (disposable != null)
			{
				disposable.Dispose();
			}
		}
		return MobileDefaultView;
	}

	/// <summary>Returns a string representation of the specified view type.</summary>
	/// <returns>A string that contains a representation of the view type.</returns>
	/// <param name="type"></param>
	public static string SPViewTypeToString(SPViewType type)
	{
		string result = null;
		switch (type)
		{
		case SPViewType.Html:
			result = "HTML";
			break;
		case SPViewType.Grid:
			result = "GRID";
			break;
		case SPViewType.Calendar:
			result = "CALENDAR";
			break;
		case SPViewType.Recurrence:
			result = "RECURRENCE";
			break;
		case SPViewType.Chart:
			result = "CHART";
			break;
		case SPViewType.Gantt:
			result = "GANTT";
			break;
		}
		return result;
	}

	/// <summary>Returns a view type for the specified string.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPViewCollection.SPViewType" /> value that represents the view type.</returns>
	/// <param name="type"></param>
	public static SPViewType StringToSPViewType(string type)
	{
		return type switch
		{
			"HTML" => SPViewType.Html, 
			"GRID" => SPViewType.Grid, 
			"CALENDAR" => SPViewType.Calendar, 
			"RECURRENCE" => SPViewType.Recurrence, 
			"CHART" => SPViewType.Chart, 
			"GANTT" => SPViewType.Gantt, 
			_ => throw new ArgumentException(), 
		};
	}

	/// <summary>Creates a view in the collection with the specified name, view fields, query string, row limit, and Boolean values that specify whether the view displays items page by page and whether it is the default view. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPView" /> object that represents the new view.</returns>
	/// <param name="strViewName">A string that contains the name of the view.</param>
	/// <param name="strCollViewFields">A System.Collections.Specialized.StringCollection object that contains the internal names of the view fields.</param>
	/// <param name="strQuery">A Collaborative Application Markup Language string that contains the Where clause for the query.</param>
	/// <param name="iRowLimit">A 32-bit unsigned integer that specifies the maximum number of items to return in the view. Specifying a value greater than Int32.MaxValue (2,147,483,647 or hexadecimal 0x7FFFFFFF) throws an exception because the value is out of range.</param>
	/// <param name="bPaged">true to specify that the view supports displaying more items page by page; otherwise, false.</param>
	/// <param name="bMakeViewDefault">true to make the view the default view; otherwise, false.</param>
	public SPView Add(string strViewName, StringCollection strCollViewFields, string strQuery, uint iRowLimit, bool bPaged, bool bMakeViewDefault)
	{
		return Add(strViewName, strCollViewFields, strQuery, iRowLimit, bPaged, bMakeViewDefault, SPViewType.Html, bPersonalView: false);
	}

	/// <summary>Creates in the collection a view with the specified name, view fields, query string, row limit, Boolean values specifying whether the view displays items page by page and whether it is the default view, the view type, and a Boolean value specifying whether the view is personal or public. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPView" /> object that represents the view.</returns>
	/// <param name="strViewName">A string that contains the name of the view.</param>
	/// <param name="strCollViewFields">A System.Collections.Specialized.StringCollection object that contains the internal names of the view fields.</param>
	/// <param name="strQuery">A Collaborative Application Markup Language (CAML) string that contains the Where clause for the query.</param>
	/// <param name="iRowLimit">A 32-bit unsigned integer that specifies the maximum number of items to return in the view. Specifying a value greater than Int32.MaxValue (2,147,483,647 or hexadecimal 0x7FFFFFFF) throws an exception because the value is out of range.</param>
	/// <param name="bPaged">true to specify that the view supports displaying more items page by page; otherwise, false.</param>
	/// <param name="bMakeViewDefault">true to make the view the default view; otherwise, false.</param>
	/// <param name="type"></param>
	/// <param name="bPersonalView">true to create a personal view; false to create a public view.</param>
	public SPView Add(string strViewName, StringCollection strCollViewFields, string strQuery, uint iRowLimit, bool bPaged, bool bMakeViewDefault, SPViewType type, bool bPersonalView)
	{
		return Add(strViewName, strCollViewFields, strQuery, null, null, iRowLimit, bPaged, bMakeViewDefault, type, bPersonalView, -1);
	}

	public SPView Add(string strViewName, StringCollection strCollViewFields, string strQuery, string strJoins, string strProjectedFields, uint iRowLimit, bool bPaged, bool bMakeViewDefault, SPViewType type, bool bPersonalView)
	{
		return Add(strViewName, strCollViewFields, strQuery, strJoins, strProjectedFields, iRowLimit, bPaged, bMakeViewDefault, type, bPersonalView, -1);
	}

	[ClientCallableExceptionConstraint(FixedId = "invalidViewType", Condition = "The view type is invalid for the list template type.", ErrorType = typeof(InvalidOperationException))]
	[ClientCallableMethod(Name = "Add", ReturnObjectIdentity = true, AddReturnValueToCollection = true, ClientLibraryTargets = ClientLibraryTargets.NonRESTful, ClientMethodEndCodeSnippet = "ret.InitFromCreationInformation({0});")]
	internal SPView Add([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPViewCreationInformation parameters)
	{
		if (parameters == null)
		{
			throw new ArgumentNullException("parameters");
		}
		string title = parameters.Title;
		StringCollection stringCollection = parameters.ViewFields;
		if ((stringCollection == null || stringCollection.Count == 0) && DefaultView != null)
		{
			stringCollection = DefaultView.ViewFields.ToStringCollection();
		}
		string query = parameters.Query;
		uint rowLimit = parameters.RowLimit;
		bool paged = parameters.Paged;
		bool setAsDefaultView = parameters.SetAsDefaultView;
		SPViewType sPViewType = parameters.ViewType;
		if (sPViewType == SPViewType.Invalid)
		{
			sPViewType = SPViewType.Html;
		}
		bool personalView = parameters.PersonalView;
		return Add(title, stringCollection, query, null, null, rowLimit, paged, setAsDefaultView, sPViewType, personalView, -1);
	}

	internal SPView Add(string strViewName, StringCollection strCollViewFields, string strQuery, string strJoins, string strProjectedFields, uint iRowLimit, bool bPaged, bool bMakeViewDefault, SPViewType type, bool bPersonalView, int lBaseViewId)
	{
		if ((type == SPViewType.Calendar && m_List.BaseTemplate == SPListTemplateType.Survey) || (type == SPViewType.Recurrence && m_List.BaseTemplate != SPListTemplateType.Events))
		{
			throw new InvalidOperationException();
		}
		XmlDocument xmlDocument = new XmlDocument();
		xmlDocument.LoadXml("<View />");
		XmlElement documentElement = xmlDocument.DocumentElement;
		SPGlobal.SetNamedStringItem(xmlDocument, documentElement, "Type", SPViewTypeToString(type));
		SPSecurity.SetListInHttpContext(HttpContext.Current, m_List.InternalName);
		string pbstrFileUrl = null;
		m_List.Lists.Web.Request.GetFileUrlFromViewTitle(m_List.Lists.Web.Url, m_List.InternalName, strViewName, out pbstrFileUrl);
		string text = pbstrFileUrl;
		string text2 = List.ParentWebUrl;
		if (!SPUtilityInternal.StsEndsWith(text2, "/"))
		{
			text2 += "/";
		}
		text = text2 + text;
		SPGlobal.SetNamedStringItem(xmlDocument, documentElement, "Url", text);
		SPGlobal.SetNamedBoolItem(xmlDocument, documentElement, "Personal", bPersonalView);
		SPGlobal.SetNamedStringItem(xmlDocument, documentElement, "DisplayName", strViewName);
		SPView sPView = new SPView(this, xmlDocument);
		sPView.DefaultView = bMakeViewDefault;
		sPView.Joins = strJoins;
		sPView.ProjectedFields = strProjectedFields;
		SPViewFieldCollection viewFields = sPView.ViewFields;
		if (strCollViewFields != null)
		{
			for (int i = 0; i < strCollViewFields.Count; i++)
			{
				viewFields.Add(strCollViewFields[i]);
			}
		}
		sPView.Query = ((strQuery == null) ? "" : strQuery);
		sPView.RowLimit = iRowLimit;
		sPView.Paged = bPaged;
		if (type == SPViewType.Calendar)
		{
			SPViewStyle viewStyle = m_List.Lists.Web.ViewStyles.StyleByID(9);
			sPView.ApplyStyle(viewStyle);
		}
		uint num = Convert.ToUInt32(type, CultureInfo.InvariantCulture);
		if (bPersonalView)
		{
			num |= 0x40000;
		}
		if (lBaseViewId < 0)
		{
			SPListTemplateType baseTemplate = m_List.BaseTemplate;
			if (baseTemplate != SPListTemplateType.Survey && baseTemplate != SPListTemplateType.PictureLibrary && baseTemplate != SPListTemplateType.UserInformation)
			{
				num |= 4;
			}
		}
		string pbstrGuid = null;
		m_List.Lists.Web.Request.CreateView(m_List.Lists.Web.Url, m_List.InternalName, strViewName, lBaseViewId, documentElement.InnerXml, pbstrFileUrl, num, bMakeViewDefault, out pbstrGuid);
		SPGlobal.SetNamedStringItem(xmlDocument, documentElement, "Name", pbstrGuid);
		sPView.ExistsInDatabase = true;
		SetViewsStateAsDirty();
		return sPView;
	}

	[ClientCallableMethod(Name = "Create", ClientLibraryTargets = ClientLibraryTargets.IntrinsicRESTful)]
	internal SPView Create_Client([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPViewCreationInformation parameters)
	{
		if (parameters == null)
		{
			throw new ArgumentNullException("parameters");
		}
		StringCollection stringCollection = parameters.ViewFields;
		if ((stringCollection == null || stringCollection.Count == 0) && DefaultView != null)
		{
			stringCollection = DefaultView.ViewFields.ToStringCollection();
		}
		SPViewType sPViewType = parameters.ViewType;
		if (sPViewType == SPViewType.Invalid)
		{
			sPViewType = SPViewType.Html;
		}
		bool personalView = parameters.PersonalView;
		SPView sPView = Add(parameters.Title, stringCollection, parameters.Query, null, null, parameters.RowLimit, parameters.Paged, parameters.SetAsDefaultView, sPViewType, personalView, -1);
		if (RESTfulCreateOperationContext.Current != null)
		{
			RESTfulCreateOperationContext.Current.Update(sPView);
			sPView.Update();
		}
		return sPView;
	}

	/// <summary>Deletes the view with the specified GUID from the collection. </summary>
	/// <param name="id">A GUID that specifies the view to delete.</param>
	public void Delete(Guid id)
	{
		SPSecurity.SetListInHttpContext(HttpContext.Current, m_List.InternalName);
		SPView sPView = this[id];
		m_List.Lists.Web.Request.DeleteView(m_List.Lists.Web.Url, m_List.InternalName, sPView.InternalName);
		SetViewsStateAsDirty();
	}
}
