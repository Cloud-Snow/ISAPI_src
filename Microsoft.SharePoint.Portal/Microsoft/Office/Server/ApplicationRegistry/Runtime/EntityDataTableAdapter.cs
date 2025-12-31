using System;
using System.Data;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Runtime;

/// <summary>Transforms an IEntityInstanceEnumerator object into a Microsoft ADO.NET DataTable object. Each data row in the table represents an entity instance in the enumerator. </summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class EntityDataTableAdapter
{
	/// <summary>Represents the column name of the serialized ID column in the DataTable object. </summary>
	public const string ColNameSerializedId = "__serializedId";

	private const int ALL_ROWS_SENTINEL = -1;

	private SharedEntityState sharedEntityState;

	private IEntityInstanceEnumerator dataSource;

	private DataTable dataTable;

	private bool createSerializedIdColumn;

	/// <summary>Returns the DataTable object containing the entity instances as data rows.</summary>
	/// <returns>A DataTable object containing the entity instances as data rows.</returns>
	public DataTable EntitiesAsDataTable => dataTable;

	/// <summary>Returns the entity instance contained in the specified data row from the DataTable object.</summary>
	/// <returns>An IEntityInstance object contained in the specified data row from the DataTable object.</returns>
	/// <param name="index">The index of the row to retrieve.</param>
	public IEntityInstance this[int index]
	{
		get
		{
			IEntityInstance entityInstance = null;
			try
			{
				return (IEntityInstance)sharedEntityState.LobSystem.SystemEntityConstructor.Invoke(new object[2]
				{
					sharedEntityState,
					dataTable.Rows[index]
				});
			}
			catch (TargetInvocationException ex)
			{
				if (PortalLog.ShouldLog(PortalLogLevel.Critical, ULSCat.msoulscat_SPS_BusinessData))
				{
					PortalLog.LogStringTag(925987694u, ULSCat.msoulscat_SPS_BusinessData, "Error while instantiating IEntityInstance in EntityDataTableAdapter");
					Exception ex2 = ex;
					int num = 1;
					while (ex2 != null)
					{
						PortalLog.LogStringTag(925987695u, ULSCat.msoulscat_SPS_BusinessData, "Inner exception " + num + ": ");
						PortalLog.LogStringTag(925987696u, ULSCat.msoulscat_SPS_BusinessData, ex2.ToString());
						ex2 = ex2.InnerException;
						num = checked(num + 1);
					}
				}
				throw ex.InnerException;
			}
		}
	}

	/// <summary>Transforms an IEntityInstanceEnumerator object into a Microsoft ADO.NET DataTable object. Each data row in the table represents an entity instance in the enumerator. </summary>
	/// <param name="dataSource">An IEntityInstanceEnumerator object to be transformed.</param>
	public EntityDataTableAdapter(IEntityInstanceEnumerator dataSource)
	{
		if (dataSource == null)
		{
			throw new ArgumentNullException("dataSource");
		}
		Initialize(dataSource, 0u, -1);
	}

	/// <summary>Transforms an IEntityInstanceEnumerator object into a Microsoft ADO.NET DataTable object, and serializes the identifier column. Each data row in the table represents an entity instance in the enumerator. </summary>
	/// <param name="dataSource">An IEntityInstanceEnumerator object to be transformed.</param>
	/// <param name="createSerializedIdColumn">true or false, depending on whether you want the identifier column in the data table to be serialized. An Entity can have multiple identifiers, and therefore to uniquely identify an instance, you may need more than one field to make up a composite key. Setting this flag to true, will result in an extra column being added to the DataTable created, with colName '__serializedId'. This will contain a String that represents an encoded, serialized form of all the identifier values for the entity instance represented by the row in the DataTable.</param>
	public EntityDataTableAdapter(IEntityInstanceEnumerator dataSource, bool createSerializedIdColumn)
	{
		this.createSerializedIdColumn = createSerializedIdColumn;
		if (dataSource == null)
		{
			throw new ArgumentNullException("dataSource");
		}
		Initialize(dataSource, 0u, -1);
	}

	/// <summary>Transforms the specified number of entity instances in an IEntityInstanceEnumerator object into a Microsoft ADO.NET DataTable object. Each data row in the table represents an entity instance in the enumerator. </summary>
	/// <param name="dataSource">An IEntityInstanceEnumerator object to be transformed.</param>
	/// <param name="rowCount">The number of entity instances to be transformed. Unlike an enumerator that supports streaming, you lose streaming when you convert an enumerator into a data table because the entire set of rows is loaded into memory. You can use this constructor to limit the number of rows in the data table.</param>
	public EntityDataTableAdapter(IEntityInstanceEnumerator dataSource, int rowCount)
	{
		if (dataSource == null)
		{
			throw new ArgumentNullException("dataSource");
		}
		Initialize(dataSource, 0u, rowCount);
	}

	/// <summary>Transforms the specified number of entity instances in an IEntityInstanceEnumerator object into a Microsoft ADO.NET DataTable object, also serializing the ID column. Each data row in the table represents an entity instance in the enumerator. </summary>
	/// <param name="dataSource">An IEntityInstanceEnumerator object to be transformed.</param>
	/// <param name="rowCount">The number of entity instances to be transformed. Unlike an enumerator that supports streaming, you lose streaming when you convert an enumerator into a table because the entire set of rows is loaded into memory. You can use this constructor to limit the number of rows in the data table.</param>
	/// <param name="createSerializedIdColumn">true or false, depending on whether you want to serialize the ID column in the data table. </param>
	public EntityDataTableAdapter(IEntityInstanceEnumerator dataSource, int rowCount, bool createSerializedIdColumn)
	{
		this.createSerializedIdColumn = createSerializedIdColumn;
		if (dataSource == null)
		{
			throw new ArgumentNullException("dataSource");
		}
		Initialize(dataSource, 0u, rowCount);
	}

	/// <summary>Transforms the specified number of entity instances starting from the specified offset in an IEntityInstanceEnumerator object into a Microsoft ADO.NET DataTable object. Each data row in the table represents an entity instance in the enumerator. </summary>
	/// <param name="dataSource">An IEntityInstanceEnumerator object that needs to be transformed.</param>
	/// <param name="offsetFromStart">The offset from the start of the enumerator. The transform starts from this offset and transforms the number of entity instances specified in the <paramref name="rowCount" /> parameter.</param>
	/// <param name="rowCount">The number of entity instances to be transformed. Unlike an enumerator that supports streaming, you lose streaming when you convert an enumerator into a table because the entire set of rows is loaded into memory. You can use this constructor to limit the number of rows in the data table.</param>
	public EntityDataTableAdapter(IEntityInstanceEnumerator dataSource, uint offsetFromStart, int rowCount)
	{
		if (dataSource == null)
		{
			throw new ArgumentNullException("dataSource");
		}
		Initialize(dataSource, offsetFromStart, rowCount);
	}

	/// <summary>Transforms the specified number of entity instances starting from the specified offset in an IEntityInstanceEnumerator object into a Microsoft ADO.NET DataTable object, and serializes the ID column. Each data row in the table represents an entity instance in the enumerator. </summary>
	/// <param name="dataSource">An IEntityInstanceEnumerator object t to be transformed.</param>
	/// <param name="offsetFromStart">The offset from the start of the enumerator. The transform starts from this offset and transforms the number of entity instances specified in the <paramref name="rowCount" /> parameter.</param>
	/// <param name="rowCount">The number of entity instances to be transformed. Unlike an enumerator that supports streaming, you lose streaming when you convert an enumerator into a table because the entire set of rows is loaded into memory. You can use this constructor to limit the number of rows in the data table.</param>
	/// <param name="createSerializedIdColumn">true or false, depending on whether you want to serialize the ID column in the data table. </param>
	public EntityDataTableAdapter(IEntityInstanceEnumerator dataSource, uint offsetFromStart, int rowCount, bool createSerializedIdColumn)
	{
		this.createSerializedIdColumn = createSerializedIdColumn;
		if (dataSource == null)
		{
			throw new ArgumentNullException("dataSource");
		}
		Initialize(dataSource, offsetFromStart, rowCount);
	}

	private void Initialize(IEntityInstanceEnumerator dataSource, uint offsetFromStart, int rowCount)
	{
		sharedEntityState = dataSource.SharedEntityState;
		this.dataSource = dataSource;
		try
		{
			dataTable = dataSource.SharedEntityState.DataTableForm.Clone();
			if (createSerializedIdColumn)
			{
				dataTable.Columns.Add(new DataColumn("__serializedId", typeof(string)));
			}
			Populate(offsetFromStart, rowCount);
		}
		finally
		{
			dataSource.Close();
		}
	}

	/// <summary>Populates the DataTable object. This is not a public method. This method is reserved for future use.</summary>
	/// <param name="offsetFromStart">The offset from the start of the enumerator. The transform starts from this offset and transforms the number of entity instances specified in the rowCount parameter.</param>
	/// <param name="rowCount">The number of entity instances to be transformed. Unlike an enumerator that supports streaming, you lose streaming when you convert an enumerator into a table because the entire set of rows is loaded into memory. You can use this constructor to limit the number of rows in the data table.</param>
	protected void Populate(uint offsetFromStart, int rowCount)
	{
		if (rowCount < 0)
		{
			rowCount = int.MaxValue;
		}
		checked
		{
			for (int i = 0; i < offsetFromStart; i++)
			{
				if (!dataSource.MoveNext())
				{
					break;
				}
			}
			int num = 0;
			while (dataSource.MoveNext() && num < rowCount)
			{
				IEntityInstance current = dataSource.Current;
				current.EntityAsFormattedDataRow(dataTable);
				num++;
			}
		}
	}
}
