using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.ApplicationRegistry.Infrastructure;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.Office.Server.ApplicationRegistry.Runtime;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class BdcDataSourceView : DataSourceView, IStateManager
{
	private const int MaxSampleRows = 20;

	private const string BDFilterNameParameter = "BDFilterName";

	private const string BDFilterValueParameter = "BDFilterValue";

	private BdcDataSource associatedDataSource;

	private HttpContext httpContext;

	private bool trackingViewState;

	private System.Web.UI.WebControls.ParameterCollection selectParameters;

	private System.Web.UI.WebControls.ParameterCollection filterParameters;

	private System.Web.UI.WebControls.ParameterCollection sourceEntityParameters;

	private string sortExpression;

	private StateBag stateBag;

	private LobSystemInstance associatedLobSystemInstance;

	private bool enabled = true;

	private bool showSampleData;

	private bool returnedAnyData;

	private string errorMessage;

	private EntityInstanceCollection parentEntityInstances;

	private LobSystemInstance LobSystem
	{
		get
		{
			if (associatedLobSystemInstance == null)
			{
				associatedLobSystemInstance = ApplicationRegistry.GetLobSystemInstanceByName(Application);
			}
			return associatedLobSystemInstance;
		}
	}

	public string Application
	{
		get
		{
			object obj = ViewState["Application"];
			if (obj == null)
			{
				return string.Empty;
			}
			return (string)obj;
		}
		set
		{
			ViewState["Application"] = value;
		}
	}

	public string EntityName
	{
		get
		{
			object obj = ViewState["Entity"];
			if (obj == null)
			{
				return string.Empty;
			}
			return (string)obj;
		}
		set
		{
			ViewState["Entity"] = value;
		}
	}

	public string AssociationName
	{
		get
		{
			object obj = ViewState["Association"];
			if (obj == null)
			{
				return string.Empty;
			}
			return (string)obj;
		}
		set
		{
			ViewState["Association"] = value;
		}
	}

	public object[] ItemIDs
	{
		get
		{
			return (object[])ViewState["ItemID"];
		}
		set
		{
			ViewState["ItemID"] = value;
		}
	}

	public string ViewName
	{
		get
		{
			object obj = ViewState["ViewName"];
			if (obj == null)
			{
				return string.Empty;
			}
			return (string)obj;
		}
		set
		{
			ViewState["ViewName"] = value;
		}
	}

	public int MaxRows
	{
		get
		{
			object obj = ViewState["MaxRows"];
			if (obj != null)
			{
				return (int)obj;
			}
			return 0;
		}
		set
		{
			if (value < 0)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			ViewState["MaxRows"] = value;
		}
	}

	public BdcDataSourceMode Mode
	{
		get
		{
			object obj = ViewState["Mode"];
			if (obj != null)
			{
				return (BdcDataSourceMode)obj;
			}
			return BdcDataSourceMode.List;
		}
		set
		{
			ViewState["Mode"] = value;
		}
	}

	public string SharedResourceProviderName
	{
		get
		{
			object obj = ViewState["SRPName"];
			if (obj == null)
			{
				return "";
			}
			return (string)obj;
		}
		set
		{
			ViewState["SRPName"] = value;
		}
	}

	public bool Enabled
	{
		get
		{
			return enabled;
		}
		set
		{
			enabled = value;
		}
	}

	public bool ShowSampleData
	{
		get
		{
			return showSampleData;
		}
		set
		{
			showSampleData = value;
		}
	}

	public bool ReturnedAnyData => returnedAnyData;

	public string ErrorMessage => errorMessage;

	public EntityInstanceCollection ParentEntityInstances
	{
		get
		{
			if (parentEntityInstances == null)
			{
				parentEntityInstances = new EntityInstanceCollection();
			}
			return parentEntityInstances;
		}
	}

	public System.Web.UI.WebControls.ParameterCollection SelectParameters
	{
		get
		{
			if (selectParameters == null)
			{
				selectParameters = new System.Web.UI.WebControls.ParameterCollection();
				selectParameters.ParametersChanged += SelectParametersChangedEventHandler;
				if (trackingViewState)
				{
					((IStateManager)selectParameters).TrackViewState();
				}
			}
			return selectParameters;
		}
	}

	public System.Web.UI.WebControls.ParameterCollection FilterParameters
	{
		get
		{
			if (filterParameters == null)
			{
				filterParameters = new System.Web.UI.WebControls.ParameterCollection();
				filterParameters.ParametersChanged += SelectParametersChangedEventHandler;
				if (trackingViewState)
				{
					((IStateManager)filterParameters).TrackViewState();
				}
			}
			return filterParameters;
		}
	}

	public System.Web.UI.WebControls.ParameterCollection SourceEntityParameters
	{
		get
		{
			if (sourceEntityParameters == null)
			{
				sourceEntityParameters = new System.Web.UI.WebControls.ParameterCollection();
				sourceEntityParameters.ParametersChanged += SelectParametersChangedEventHandler;
				if (trackingViewState)
				{
					((IStateManager)sourceEntityParameters).TrackViewState();
				}
			}
			return sourceEntityParameters;
		}
	}

	public string Sort
	{
		get
		{
			return sortExpression;
		}
		set
		{
			sortExpression = value;
		}
	}

	public override bool CanDelete => false;

	public override bool CanInsert => false;

	public override bool CanUpdate => false;

	public override bool CanPage => false;

	public override bool CanSort => false;

	private StateBag ViewState
	{
		get
		{
			if (stateBag == null)
			{
				stateBag = new StateBag();
				if (trackingViewState)
				{
					((IStateManager)stateBag).TrackViewState();
				}
			}
			return stateBag;
		}
	}

	private bool IsTrackingViewState => trackingViewState;

	bool IStateManager.IsTrackingViewState => IsTrackingViewState;

	public BdcDataSourceView(BdcDataSource owner, string name, HttpContext context)
		: base(owner, name)
	{
		associatedDataSource = owner;
		httpContext = context;
	}

	public IEnumerable Select(DataSourceSelectArguments arguments)
	{
		return ExecuteSelect(arguments);
	}

	public void OpenConnection()
	{
		if (LobSystem.CurrentConnection == null)
		{
			LobSystem.OpenConnection();
		}
	}

	public void CloseConnection()
	{
		if (LobSystem.CurrentConnection != null)
		{
			LobSystem.CloseConnection();
		}
	}

	private void TrackViewState()
	{
		trackingViewState = true;
		if (stateBag != null)
		{
			((IStateManager)stateBag).TrackViewState();
		}
		if (selectParameters != null)
		{
			((IStateManager)selectParameters).TrackViewState();
		}
	}

	private object SaveViewState()
	{
		object[] array = new object[1] { (stateBag != null) ? ((IStateManager)stateBag).SaveViewState() : null };
		if (array[0] == null)
		{
			return null;
		}
		return array;
	}

	private void LoadViewState(object savedState)
	{
		if (savedState != null)
		{
			object[] array = (object[])savedState;
			if (array[0] != null)
			{
				((IStateManager)ViewState).LoadViewState(array[0]);
			}
		}
	}

	protected override IEnumerable ExecuteSelect(DataSourceSelectArguments args)
	{
		if (!Enabled && !ShowSampleData)
		{
			return null;
		}
		CheckRequiredParameters();
		Entity entity = GetEntity(EntityName);
		return GetEntityInstances(entity);
	}

	private Entity GetEntity(string Entity)
	{
		if (string.IsNullOrEmpty(SharedResourceProviderName) && SPServiceContext.Current == null)
		{
			SqlSessionProvider.Instance().SetSharedResourceProviderToUse(SharedResourceProviderName);
		}
		return LobSystem.GetEntities()[Entity];
	}

	private void SelectParametersChangedEventHandler(object o, EventArgs e)
	{
		OnDataSourceViewChanged(EventArgs.Empty);
	}

	private void CheckRequiredParameters()
	{
		switch (Mode)
		{
		case BdcDataSourceMode.List:
			CheckListParameters();
			break;
		case BdcDataSourceMode.Item:
			CheckItemParameters();
			break;
		case BdcDataSourceMode.AssociationList:
			CheckAssociationParameters();
			break;
		}
	}

	private void CheckListParameters()
	{
		CheckApplicationProperty();
		CheckEntityProperty();
		CheckMaxRowsProperty();
	}

	private void CheckItemParameters()
	{
		CheckApplicationProperty();
		CheckEntityProperty();
		if (!ShowSampleData)
		{
			CheckItemIdProperty();
		}
	}

	private void CheckAssociationParameters()
	{
		CheckApplicationProperty();
		CheckEntityProperty();
		CheckAssociationProperty();
		CheckMaxRowsProperty();
	}

	private void CheckApplicationProperty()
	{
		if (string.IsNullOrEmpty(Application))
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.BDCDataSourceView_ApplicationNameInValid));
		}
	}

	private void CheckMaxRowsProperty()
	{
		if (MaxRows != 0 && MaxRows < 1)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.BDCDataSourceView_MaxRowOutOfRange));
		}
	}

	private void CheckEntityProperty()
	{
		if (string.IsNullOrEmpty(EntityName))
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.BDCDataSourceView_EntityNameInValid));
		}
	}

	private void CheckItemIdProperty()
	{
		if (ItemIDs == null && ParentEntityInstances.Count == 0)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.BDCDataSourceView_ItemIdInValid));
		}
	}

	private void CheckAssociationProperty()
	{
		if (string.IsNullOrEmpty(AssociationName))
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.BDCDataSourceView_AssociationNameInValid));
		}
	}

	private IEnumerable GetEntityInstances(Entity entity)
	{
		return Mode switch
		{
			BdcDataSourceMode.List => GetList(entity), 
			BdcDataSourceMode.Item => GetItem(entity), 
			BdcDataSourceMode.AssociationList => GetAssociationList(entity), 
			_ => null, 
		};
	}

	private void SetFilters(FilterCollection filterCollection)
	{
		Dictionary<string, FilterBase> dictionary = new Dictionary<string, FilterBase>(filterCollection.Count);
		foreach (FilterBase item in filterCollection)
		{
			if (item != null)
			{
				dictionary[item.Name] = item;
			}
		}
		List<BusinessDataParameter> list = new List<BusinessDataParameter>();
		IOrderedDictionary values = SelectParameters.GetValues(httpContext, associatedDataSource);
		uint num = 0u;
		checked
		{
			while (true)
			{
				string text = (string)values["BDFilterName" + num.ToString(CultureInfo.InvariantCulture)];
				if (text == null)
				{
					break;
				}
				if (dictionary.TryGetValue(text, out var _))
				{
					string defaultValue = (string)values["BDFilterValue" + num.ToString(CultureInfo.InvariantCulture)];
					BusinessDataParameter businessDataParameter = new BusinessDataParameter();
					businessDataParameter.Name = text;
					businessDataParameter.DefaultValue = defaultValue;
					businessDataParameter.Operator = FilterOperator.Equals;
					list.Add(businessDataParameter);
				}
				num++;
			}
			foreach (System.Web.UI.WebControls.Parameter selectParameter in SelectParameters)
			{
				if (!dictionary.TryGetValue(selectParameter.Name, out var value2))
				{
					continue;
				}
				BusinessDataParameter businessDataParameter2 = selectParameter as BusinessDataParameter;
				if (businessDataParameter2 == null)
				{
					businessDataParameter2 = new BusinessDataParameter();
					businessDataParameter2.Name = selectParameter.Name;
					businessDataParameter2.DefaultValue = selectParameter.DefaultValue;
					businessDataParameter2.Operator = FilterOperator.Equals;
				}
				else if (value2 is WildcardFilter)
				{
					string text2 = WildcardFilter.Escape(businessDataParameter2.DefaultValue);
					switch (businessDataParameter2.Operator)
					{
					case FilterOperator.Contains:
						text2 = "*" + text2 + "*";
						break;
					case FilterOperator.StartsWith:
						text2 += "*";
						break;
					case FilterOperator.EndsWith:
						text2 = "*" + text2;
						break;
					}
					businessDataParameter2.DefaultValue = text2;
				}
				list.Add(businessDataParameter2);
			}
			foreach (BusinessDataParameter item2 in list)
			{
				FilterBase filterBase = dictionary[item2.Name];
				if (filterBase is WildcardFilter)
				{
					((WildcardFilter)filterBase).SystemIndependentValue = item2.DefaultValue;
				}
				else if (filterBase is ComparisonFilter)
				{
					ComparisonFilter comparisonFilter = (ComparisonFilter)filterBase;
					try
					{
						comparisonFilter.Value = StringUtils.ChangeType(item2.DefaultValue, comparisonFilter.GetFilterValueType(), CultureInfo.CurrentCulture);
					}
					catch (InvalidCastException ex)
					{
						LogInvalidQueryValue(ex, comparisonFilter, item2.DefaultValue);
					}
					catch (FormatException ex2)
					{
						LogInvalidQueryValue(ex2, comparisonFilter, item2.DefaultValue);
					}
					catch (OverflowException ex3)
					{
						LogInvalidQueryValue(ex3, comparisonFilter, item2.DefaultValue);
					}
				}
				else if (filterBase is EqualsFilter)
				{
					EqualsFilter equalsFilter = (EqualsFilter)filterBase;
					equalsFilter.Value = StringUtils.ChangeType(item2.DefaultValue, equalsFilter.GetFilterValueType(), CultureInfo.CurrentCulture);
				}
			}
			int maxRows = MaxRows;
			if (maxRows == 0)
			{
				return;
			}
			foreach (FilterBase item3 in filterCollection)
			{
				if (item3 is LimitFilter limitFilter)
				{
					limitFilter.Value = Math.Min((uint)maxRows, limitFilter.MaximumValue);
				}
			}
		}
	}

	private IEnumerable GetList(Entity entity)
	{
		ULS.SendTraceTag(926508600u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Entering BDCDataSourceView::GetList");
		if (ShowSampleData && (SelectParameters.Count == 0 || HasComplexFieldsWithoutRenderers(entity)))
		{
			return GetSampleData(entity, 20);
		}
		FilterCollection finderFilters = entity.GetFinderFilters();
		SetFilters(finderFilters);
		IEntityInstanceEnumerator entityInstanceDataReader = entity.FindFiltered(finderFilters, LobSystem);
		IEnumerable dataView = GetDataView(entityInstanceDataReader);
		ULS.SendTraceTag(926508601u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Leaving BDCDataSourceView::GetList");
		return dataView;
	}

	private IEnumerable GetSampleData(Entity entity, int numberOfRows)
	{
		DataTable dataTable = new DataTable(entity.Name);
		dataTable.Locale = CultureInfo.CurrentCulture;
		Microsoft.Office.Server.ApplicationRegistry.MetadataModel.View bdcView = GetBdcView(entity);
		foreach (Field field in bdcView.Fields)
		{
			Type type = GetFieldType(field);
			if (type.IsGenericType && !type.ContainsGenericParameters)
			{
				Type genericTypeDefinition = type.GetGenericTypeDefinition();
				if (genericTypeDefinition == typeof(Nullable<>))
				{
					type = type.GetGenericArguments()[0];
				}
			}
			if (IsComplexType(type))
			{
				type = typeof(string);
			}
			dataTable.Columns.Add(field.Name, type);
		}
		for (int i = 0; i < numberOfRows; i = checked(i + 1))
		{
			DataRow dataRow = dataTable.NewRow();
			foreach (DataColumn column in dataTable.Columns)
			{
				switch (Type.GetTypeCode(column.DataType))
				{
				case TypeCode.SByte:
				case TypeCode.Byte:
				case TypeCode.Int16:
				case TypeCode.UInt16:
				case TypeCode.Int32:
				case TypeCode.UInt32:
				case TypeCode.Int64:
				case TypeCode.UInt64:
					dataRow[column] = i % 128;
					continue;
				case TypeCode.Single:
				case TypeCode.Double:
					dataRow[column] = 1.2345 * (double)i;
					continue;
				case TypeCode.Decimal:
					dataRow[column] = 1.01m * (decimal)i;
					continue;
				case TypeCode.Boolean:
					dataRow[column] = i % 2 == 0;
					continue;
				case TypeCode.String:
					dataRow[column] = column.ColumnName + " " + i.ToString(CultureInfo.CurrentCulture);
					continue;
				case TypeCode.DateTime:
					dataRow[column] = DateTime.Now;
					continue;
				}
				if (column.DataType == typeof(Guid))
				{
					dataRow[column] = Guid.NewGuid();
				}
				else
				{
					dataRow[column] = DBNull.Value;
				}
			}
			dataTable.Rows.Add(dataRow);
		}
		return new DataView(dataTable);
	}

	private IEntityInstance FindOne(Entity entity, object[] userValues)
	{
		return BdcClientUtil.FindEntity(entity, userValues, LobSystem);
	}

	private IEnumerable GetItem(Entity entity)
	{
		if (ShowSampleData && ((ParentEntityInstances.Count == 0 && ItemIDs == null) || HasComplexFieldsWithoutRenderers(entity)))
		{
			return GetSampleData(entity, 1);
		}
		IEntityInstance entityInstance = ((ParentEntityInstances.Count != 1) ? FindOne(entity, ItemIDs) : ParentEntityInstances[0]);
		if (!string.IsNullOrEmpty(ViewName))
		{
			entityInstance = entityInstance.GetView(ViewName);
		}
		DataTable entityAsFormattedDataTable = entityInstance.EntityAsFormattedDataTable;
		ULS.SendTraceTag(926508641u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "BDCDataSourceView::GetItem returning a table with rowcount = " + entityAsFormattedDataTable.Rows.Count);
		return new DataView(entityAsFormattedDataTable);
	}

	private IEnumerable GetAssociationList(Entity entity)
	{
		Association byName = Association.GetByName(AssociationName, entity.GetLobSystem());
		if (ShowSampleData)
		{
			return GetSampleData(byName.GetDestination(), 20);
		}
		if (ParentEntityInstances.Count == 0)
		{
			NamedEntityDictionary entities = LobSystem.GetEntities();
			IOrderedDictionary values = SourceEntityParameters.GetValues(httpContext, associatedDataSource);
			foreach (DictionaryEntry item2 in values)
			{
				string[] userValues = new string[1] { item2.Value.ToString() };
				IEntityInstance item = FindOne(entities[item2.Key.ToString()], userValues);
				ParentEntityInstances.Add(item);
			}
		}
		FilterCollection filters = byName.GetFilters();
		SetFilters(filters);
		IEntityInstanceEnumerator entityInstanceDataReader = entity.FindAssociated(ParentEntityInstances, byName, filters, LobSystem);
		return GetDataView(entityInstanceDataReader);
	}

	private IEnumerable GetDataView(IEntityInstanceEnumerator entityInstanceDataReader)
	{
		DataView dataView;
		if (entityInstanceDataReader != null)
		{
			EntityDataTableAdapter entityDataTableAdapter = new EntityDataTableAdapter(entityInstanceDataReader, createSerializedIdColumn: true);
			dataView = new DataView(entityDataTableAdapter.EntitiesAsDataTable);
			dataView.RowFilter = GetFilterExpression(dataView.Table);
			if (!string.IsNullOrEmpty(Sort))
			{
				try
				{
					dataView.Sort = Sort;
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(947482995u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Invalid sorting expression '{0}'. Error was: {1}", Sort, ex.ToString());
				}
			}
		}
		else
		{
			DataTable dataTable = new DataTable();
			dataTable.Locale = CultureInfo.InvariantCulture;
			dataView = new DataView(dataTable);
		}
		ULS.SendTraceTag(946173796u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "BDCDataSourceView::GetDataView returning a table with rowcount = " + dataView.Table.Rows.Count);
		returnedAnyData = dataView.Table.Rows.Count > 0;
		return dataView;
	}

	private void LogInvalidFilterValue(Exception ex, DataColumn column, string filterValue)
	{
		ULS.SendTraceTag(947482996u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Unable to convert filter value '" + filterValue + "' to type " + column.DataType.FullName + " for the '" + column.ColumnName + "' field of the '" + EntityName + "' entity." + ((ex == null) ? "" : (" Exception was: " + ex.ToString())));
	}

	private void LogInvalidQueryValue(Exception ex, ComparisonFilter filter, string filterValue)
	{
		ULS.SendTraceTag(947482997u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Unable to convert query value '" + filterValue + "' to type " + filter.GetFilterValueType().FullName + " for the '" + filter.Name + "' filter of the '" + EntityName + "' entity." + ((ex == null) ? "" : (" Exception was: " + ex.ToString())));
	}

	private Microsoft.Office.Server.ApplicationRegistry.MetadataModel.View GetBdcView(Entity entity)
	{
		switch (Mode)
		{
		case BdcDataSourceMode.AssociationList:
			return entity.GetAssociationView(Association.GetByName(AssociationName, entity.GetLobSystem()));
		case BdcDataSourceMode.Item:
			if (!string.IsNullOrEmpty(ViewName))
			{
				return entity.GetViewDefinition(ViewName);
			}
			return entity.GetSpecificFinderView();
		case BdcDataSourceMode.List:
			return entity.GetFinderView();
		default:
			throw new InvalidOperationException("Unknown data mode: " + Mode);
		}
	}

	private bool HasComplexFieldsWithoutRenderers(Entity entity)
	{
		foreach (Field field in GetBdcView(entity).Fields)
		{
			if (IsComplexType(GetFieldType(field)) && !BdcClientUtil.HasRenderer(field))
			{
				return true;
			}
		}
		return false;
	}

	private static Type GetFieldType(Field field)
	{
		return field.TypeDescriptor.GetParameter().TypeReflector.GetDotNetType(field.TypeDescriptor);
	}

	private static bool IsComplexType(Type type)
	{
		TypeCode typeCode = Type.GetTypeCode(type);
		if (typeCode == TypeCode.Object)
		{
			if (type != typeof(Guid))
			{
				return type != typeof(byte[]);
			}
			return false;
		}
		return typeCode == TypeCode.Empty;
	}

	void IStateManager.LoadViewState(object savedState)
	{
		LoadViewState(savedState);
	}

	object IStateManager.SaveViewState()
	{
		return SaveViewState();
	}

	void IStateManager.TrackViewState()
	{
		TrackViewState();
	}

	private string GetFilterExpression(DataTable table)
	{
		StringBuilder stringBuilder = new StringBuilder();
		foreach (System.Web.UI.WebControls.Parameter filterParameter in FilterParameters)
		{
			DataColumn dataColumn = table.Columns[filterParameter.Name];
			if (dataColumn == null)
			{
				continue;
			}
			FilterOperator filterOperator = ((filterParameter is BusinessDataParameter businessDataParameter) ? businessDataParameter.Operator : FilterOperator.Equals);
			if (stringBuilder.Length != 0)
			{
				stringBuilder.Append(" AND ");
			}
			string value = EscapeFilterColumnName(filterParameter.Name);
			string text = filterParameter.DefaultValue;
			DateTime result;
			if (text == null)
			{
				switch (filterOperator)
				{
				case FilterOperator.Equals:
				case FilterOperator.LessEq:
					stringBuilder.Append(value).Append(" IS NULL");
					break;
				case FilterOperator.NotEquals:
				case FilterOperator.Greater:
					stringBuilder.Append(value).Append(" IS NOT NULL");
					break;
				case FilterOperator.Less:
					return "0=1";
				}
			}
			else if ((filterOperator == FilterOperator.Equals || filterOperator == FilterOperator.NotEquals) && dataColumn.DataType == typeof(DateTime) && DateTime.TryParse(text, DateTimeFormatInfo.CurrentInfo, DateTimeStyles.None, out result))
			{
				TimeSpan timeOfDay = result.TimeOfDay;
				DateTime date = ((timeOfDay.Seconds != 0 || timeOfDay.Milliseconds != 0) ? result.AddSeconds(1.0) : ((timeOfDay.Ticks == 0) ? result.AddDays(1.0) : result.AddMinutes(1.0)));
				if (filterOperator == FilterOperator.Equals)
				{
					stringBuilder.Append(value).Append(">='").Append(FilterConversions.DateToString(result))
						.Append("' AND ")
						.Append(value)
						.Append("<'")
						.Append(FilterConversions.DateToString(date))
						.Append('\'');
				}
				else
				{
					stringBuilder.Append('(').Append(value).Append("<'")
						.Append(FilterConversions.DateToString(result))
						.Append("' OR ")
						.Append(value)
						.Append(">='")
						.Append(FilterConversions.DateToString(date))
						.Append("')");
				}
			}
			else
			{
				if ((filterOperator == FilterOperator.Contains || filterOperator == FilterOperator.EndsWith || filterOperator == FilterOperator.StartsWith) && dataColumn.DataType != typeof(string))
				{
					continue;
				}
				try
				{
					switch (Type.GetTypeCode(dataColumn.DataType))
					{
					case TypeCode.SByte:
					case TypeCode.Byte:
					case TypeCode.Int16:
					case TypeCode.UInt16:
					case TypeCode.Int32:
					case TypeCode.UInt32:
					case TypeCode.Int64:
					case TypeCode.UInt64:
					case TypeCode.Single:
					case TypeCode.Double:
					case TypeCode.Decimal:
					{
						object obj = Convert.ChangeType(text, dataColumn.DataType, CultureInfo.CurrentCulture);
						text = Convert.ToString(obj, CultureInfo.InvariantCulture);
						goto IL_0464;
					}
					case TypeCode.Char:
						if (text.Length == 1)
						{
							text = ((int)text[0]).ToString(CultureInfo.InvariantCulture);
							goto IL_0464;
						}
						LogInvalidFilterValue(null, dataColumn, text);
						return "0=1";
					case TypeCode.Boolean:
						text = (Convert.ToBoolean(text, CultureInfo.CurrentCulture) ? "0" : "1");
						goto IL_0464;
					case TypeCode.DateTime:
					{
						DateTime date2 = Convert.ToDateTime(text, CultureInfo.CurrentCulture);
						text = "'" + FilterConversions.DateToString(date2) + "'";
						goto IL_0464;
					}
					case TypeCode.String:
						text = EscapeFilterExpressionLiteral(text);
						switch (filterOperator)
						{
						case FilterOperator.Contains:
							text = "%" + text + "%";
							break;
						case FilterOperator.StartsWith:
							text += "%";
							break;
						case FilterOperator.EndsWith:
							text = "%" + text;
							break;
						}
						text = "'" + text + "'";
						goto IL_0464;
					case TypeCode.Object:
						if (dataColumn.DataType == typeof(Guid))
						{
							text = "'" + new Guid(text).ToString("D") + "'";
							goto IL_0464;
						}
						break;
					case TypeCode.Empty:
					case TypeCode.DBNull:
					case (TypeCode)17:
						break;
					}
				}
				catch (InvalidCastException ex)
				{
					LogInvalidFilterValue(ex, dataColumn, text);
					return "0=1";
				}
				catch (FormatException ex2)
				{
					LogInvalidFilterValue(ex2, dataColumn, text);
					return "0=1";
				}
				catch (OverflowException ex3)
				{
					LogInvalidFilterValue(ex3, dataColumn, text);
					return "0=1";
				}
			}
			continue;
			IL_0464:
			stringBuilder.Append(value).Append(FilterOperatorString(filterOperator)).Append(text);
		}
		return stringBuilder.ToString();
	}

	private static string EscapeFilterColumnName(string str)
	{
		return "[" + str.Replace("]", "\\]") + "]";
	}

	private static string EscapeFilterExpressionLiteral(string str)
	{
		StringBuilder stringBuilder = new StringBuilder(str.Length);
		foreach (char c in str)
		{
			if (c == '\'' || c == '%' || c == '*' || c == '[' || c == ']')
			{
				stringBuilder.Append('[').Append(c).Append(']');
			}
			else
			{
				stringBuilder.Append(c);
			}
		}
		return stringBuilder.ToString();
	}

	private static string FilterOperatorString(FilterOperator op)
	{
		switch (op)
		{
		case FilterOperator.Equals:
			return "=";
		case FilterOperator.Less:
			return "<";
		case FilterOperator.LessEq:
			return "<=";
		case FilterOperator.Greater:
			return ">";
		case FilterOperator.GreaterEq:
			return ">=";
		case FilterOperator.NotEquals:
			return "<>";
		case FilterOperator.StartsWith:
		case FilterOperator.Contains:
		case FilterOperator.EndsWith:
			return " LIKE ";
		default:
			throw new ArgumentException("No such filter operator: " + op);
		}
	}
}
