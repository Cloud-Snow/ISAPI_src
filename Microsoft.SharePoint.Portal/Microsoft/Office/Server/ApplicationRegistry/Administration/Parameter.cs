using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Xml;
using Microsoft.Office.Server.ApplicationRegistry.Infrastructure;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataAccess;
using Microsoft.Office.Server.ApplicationRegistry.SystemSpecific.Db;
using Microsoft.Office.Server.ApplicationRegistry.SystemSpecific.WebService;
using Microsoft.Office.Server.Data;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Administration;

/// <summary>Represents the in, inout, out and return parameters of each method.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class Parameter : AccessControlledMetadataObject
{
	internal const string SpGetParameterById = "proc_ar_GetParameterById";

	internal const string SpCreateParameter = "proc_ar_CreateParameter";

	internal const string SpUpdateParameterById = "proc_ar_UpdateParameterById";

	internal const string SpDeleteParameterById = "proc_ar_DeleteParameterById";

	internal const string SpGetRootTypeDescriptorByParameterId = "proc_ar_GetRootTypeDescriptorForParameter";

	internal const string SpGetTypeDescriptorsByNameAndParameter = "proc_ar_GetTypeDescriptorsByNameAndParameter";

	internal const string ColNameMethodId = "MethodId";

	internal const string ColNameOrdinalNumber = "OrdinalNumber";

	internal const string ColNameDirection = "Direction";

	internal const string ColNameTypeReflectorTypeName = "TypeReflectorTypeName";

	internal const string ParamNameMethodId = "@MethodId";

	internal const string ParamNameOrdinalNumber = "@OrdinalNumber";

	internal const string ParamNameDirection = "@Direction";

	internal const string ParamNameTypeReflectorTypeName = "@TypeReflectorTypeName";

	internal const int MultipleReturnParameters = -100;

	internal const int DirectionIsInWhenUsedAsReturnParameter = -102;

	private const int MaxParametersPerMethod = 255;

	private uint methodId;

	private byte ordinalNumber;

	private uint rootTypeDescriptorId;

	private DirectionType direction;

	private Type typeReflectorType;

	/// <summary>Gets the method the parameter belongs to.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Administration.Method" /> object.</returns>
	public Method Method => Method.GetById(methodId);

	/// <summary>Sets or gets the ordinal number of the parameter in the method signature.</summary>
	/// <returns>The ordinal number.</returns>
	public byte OrdinalNumber
	{
		get
		{
			return ordinalNumber;
		}
		set
		{
			ordinalNumber = value;
		}
	}

	/// <summary>Gets the root type descriptor for the parameter.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Administration.TypeDescriptor" /> object.</returns>
	public TypeDescriptor RootTypeDescriptor
	{
		get
		{
			rootTypeDescriptorId = FindRootTypeDescriptorId();
			if (rootTypeDescriptorId != 0)
			{
				return TypeDescriptor.GetById(rootTypeDescriptorId);
			}
			return null;
		}
	}

	/// <summary>Gets or sets the direction in which the parameter is passed between the Business Data Catalog and the system </summary>
	/// <returns>One of In, Out, InOut, or Return.</returns>
	public DirectionType Direction
	{
		get
		{
			return direction;
		}
		set
		{
			direction = value;
		}
	}

	/// <summary>Gets or sets the TypeName of the Typedescriptor object.</summary>
	/// <returns>A Type object.</returns>
	public Type TypeReflectorType
	{
		get
		{
			return typeReflectorType;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			if (!typeof(ITypeReflector).IsAssignableFrom(value))
			{
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Parameter_ReflectorTypeException), "value");
			}
			typeReflectorType = value;
		}
	}

	internal Parameter(uint id, string name, bool isCached, int version, uint methodId, byte ordinalNumber, DirectionType direction, Type typeReflectorType)
		: base(id, name, isCached, version)
	{
		this.methodId = methodId;
		if (this.methodId == 0)
		{
			throw new ArgumentOutOfRangeException("methodId");
		}
		OrdinalNumber = ordinalNumber;
		Direction = direction;
		TypeReflectorType = typeReflectorType;
	}

	public TypeDescriptor GetTypeDescriptorByNameAndLevel(string name, int level)
	{
		SqlCommand sqlCommand = new SqlCommand("proc_ar_GetTypeDescriptorsByNameAndParameter");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		SqlParameter sqlParameter = new SqlParameter("@ParameterId", base.Id);
		sqlParameter.SqlDbType = SqlDbType.Int;
		sqlCommand.Parameters.Add(sqlParameter);
		sqlParameter = new SqlParameter("@Name", name);
		sqlParameter.SqlDbType = SqlDbType.NVarChar;
		sqlCommand.Parameters.Add(sqlParameter);
		SqlSession sqlSession = SqlSessionProvider.Instance().GetSqlSession();
		SqlDataReader sqlDataReader = null;
		IList<TypeDescriptor> list = new List<TypeDescriptor>();
		try
		{
			sqlDataReader = sqlSession.ExecuteReader(sqlCommand);
			while (sqlDataReader.Read())
			{
				object obj = sqlDataReader["ParentTypeDescriptorId"];
				object obj2 = sqlDataReader["IdentifierId"];
				object obj3 = sqlDataReader["FilterDescriptorId"];
				list.Add(new TypeDescriptor(Convert.ToUInt32((int)sqlDataReader["Id"]), (string)sqlDataReader["Name"], (bool)sqlDataReader["IsCached"], (int)sqlDataReader["Version"], Convert.ToUInt32((int)sqlDataReader["ParameterId"]), (obj != DBNull.Value) ? Convert.ToUInt32((int)obj) : 0u, (string)sqlDataReader["TypeName"], (bool)sqlDataReader["ContainsIdentifier"], (obj2 != DBNull.Value) ? Convert.ToUInt32((int)obj2) : 0u, (bool)sqlDataReader["ContainsFilterDescriptor"], (obj3 != DBNull.Value) ? Convert.ToUInt32((int)obj3) : 0u, (bool)sqlDataReader["IsCollection"]));
			}
		}
		finally
		{
			sqlDataReader?.Close();
		}
		if (list.Count == 0 || (level < 0 && list.Count > 1))
		{
			throw new MetadataObjectNotFoundException(typeof(TypeDescriptor), string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_TypeDescriptorAdmin_NotFoundByNameAndLevel), new object[2]
			{
				(level < 0) ? "?" : level.ToString(CultureInfo.CurrentCulture),
				name
			}));
		}
		if (list.Count == 1 && level < 0)
		{
			return list[0];
		}
		foreach (TypeDescriptor item in list)
		{
			if (Convert.ToInt32(item.GetLevel()) == level)
			{
				return item;
			}
		}
		throw new MetadataObjectNotFoundException(typeof(TypeDescriptor), string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_TypeDescriptorAdmin_NotFoundByNameAndLevel), new object[2]
		{
			(level < 0) ? "?" : level.ToString(CultureInfo.CurrentCulture),
			name
		}));
	}

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Administration.Parameter" /> object given its ID.</summary>
	/// <returns>A Parameter object.</returns>
	/// <param name="id">The ID of the Parameter object.</param>
	public static Parameter GetById(uint id)
	{
		SqlCommand sqlCommand = new SqlCommand("proc_ar_GetParameterById");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		SqlParameter sqlParameter = new SqlParameter("@MetadataObjectId", id);
		sqlParameter.SqlDbType = SqlDbType.Int;
		sqlCommand.Parameters.Add(sqlParameter);
		SqlSession sqlSession = SqlSessionProvider.Instance().GetSqlSession();
		SqlDataReader sqlDataReader = null;
		try
		{
			sqlDataReader = sqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.Read())
			{
				try
				{
					byte b = (byte)sqlDataReader["Direction"];
					if (!Enum.IsDefined(typeof(DirectionType), (int)b))
					{
						throw new InvalidMetadataObjectException(id, StringResourceManager.GetString(LocStringId.ApplicationRegistry_MetadataException_Unknown), "Direction", typeof(Parameter));
					}
					return new Parameter(id, (string)sqlDataReader["Name"], (bool)sqlDataReader["IsCached"], (int)sqlDataReader["Version"], Convert.ToUInt32((int)sqlDataReader["MethodId"]), (byte)sqlDataReader["OrdinalNumber"], (DirectionType)Enum.ToObject(typeof(DirectionType), (byte)sqlDataReader["Direction"]), Type.GetType((string)sqlDataReader["TypeReflectorTypeName"], throwOnError: true));
				}
				catch (TypeLoadException inner)
				{
					throw new InvalidMetadataObjectException(null, inner, id, (string)sqlDataReader["Name"], "TypeReflectorTypeName", typeof(Parameter));
				}
				catch (FileNotFoundException inner2)
				{
					throw new InvalidMetadataObjectException(null, inner2, id, (string)sqlDataReader["Name"], "TypeReflectorTypeName", typeof(Parameter));
				}
				catch (FileLoadException inner3)
				{
					throw new InvalidMetadataObjectException(null, inner3, id, (string)sqlDataReader["Name"], "TypeReflectorTypeName", typeof(Parameter));
				}
				catch (ArgumentException inner4)
				{
					throw new InvalidMetadataObjectException(null, inner4, id, (string)sqlDataReader["Name"], "TypeReflectorTypeName", typeof(Parameter));
				}
			}
			throw new MetadataObjectNotFoundException(typeof(Parameter), string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Admin_MetadataObjectNotFoundById), new object[1] { id.ToString(CultureInfo.CurrentCulture) }));
		}
		finally
		{
			sqlDataReader?.Close();
		}
	}

	/// <summary>Gets the ID of the root TypeDescriptor object.</summary>
	/// <returns>The ID of the root TypeDescriptor object.</returns>
	public uint FindRootTypeDescriptorId()
	{
		SqlCommand sqlCommand = new SqlCommand("proc_ar_GetRootTypeDescriptorForParameter");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		SqlParameter sqlParameter = new SqlParameter("@parameterId", base.Id);
		sqlParameter.SqlDbType = SqlDbType.Int;
		sqlCommand.Parameters.Add(sqlParameter);
		SqlSession sqlSession = SqlSessionProvider.Instance().GetSqlSession();
		SqlDataReader sqlDataReader = null;
		uint result = 0u;
		try
		{
			sqlDataReader = sqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.Read())
			{
				result = Convert.ToUInt32((int)sqlDataReader["Id"]);
			}
		}
		finally
		{
			sqlDataReader?.Close();
		}
		return result;
	}

	/// <summary>Creates a root <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Administration.TypeDescriptor" /> object for this parameter.</summary>
	/// <returns>A new TypeDescriptor object.</returns>
	/// <param name="name">The name of the root TypeDescriptor object.</param>
	/// <param name="isCached">Boolean value indicating whether the TypeDescriptor object should be cached for run-time use.</param>
	/// <param name="typeName">The .NET Type name.</param>
	/// <param name="identifier">The Identifier object, if this parameter or column represents an identifier.</param>
	/// <param name="filterDescriptor">The FilterDescriptor object, if this parameter or column represents a filter.</param>
	/// <param name="isCollection">Boolean value indicating whether the type is a collection.</param>
	public TypeDescriptor CreateRootTypeDescriptor(string name, bool isCached, string typeName, Identifier identifier, FilterDescriptor filterDescriptor, bool isCollection)
	{
		FormDigestWrapper.ValidateFormDigest();
		return TypeDescriptor.Create(name, isCached, typeName, identifier, filterDescriptor, isCollection, this, null);
	}

	/// <summary>Gets a Boolean value indicating whether the parameter is a return parameter.</summary>
	/// <returns>true or false.</returns>
	public bool IsReturnParameter()
	{
		SqlCommand sqlCommand = new SqlCommand("SELECT TOP 1 Id FROM AR_MethodInstance WHERE ReturnParameterId = @parameterId");
		sqlCommand.CommandType = CommandType.Text;
		SqlParameter sqlParameter = new SqlParameter("@parameterId", base.Id);
		sqlParameter.SqlDbType = SqlDbType.Int;
		sqlCommand.Parameters.Add(sqlParameter);
		SqlSession sqlSession = SqlSessionProvider.Instance().GetSqlSession();
		SqlDataReader sqlDataReader = null;
		try
		{
			sqlDataReader = sqlSession.ExecuteReader(sqlCommand);
			return sqlDataReader.Read();
		}
		finally
		{
			sqlDataReader?.Close();
		}
	}

	internal static Parameter Create(string name, bool isCached, DirectionType direction, string typeReflectorTypeName, Method method)
	{
		if (method == null)
		{
			throw new ArgumentNullException("method");
		}
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Admin_BadMetadataObjectName), new object[1] { "Parameter" }), "name");
		}
		if (name.Length > 255)
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Admin_BadMetadataObjectNameLength), new object[1] { "Parameter" }), "name");
		}
		if (string.IsNullOrEmpty(typeReflectorTypeName))
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_ParameterAdmin_BadTypeReflectorName), new object[1] { "Parameter" }), "typeReflectorTypeName");
		}
		if (typeReflectorTypeName.Length > 255)
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_ParameterAdmin_TypeReflectorNameTooLong), new object[1] { "Parameter" }), "typeReflectorTypeName");
		}
		if (!Enum.IsDefined(typeof(DirectionType), direction))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Parameter_DirectionInvalidException), "direction");
		}
		if (!method.GetAccessControlList().AccessCheck(BdcRights.Edit))
		{
			throw new AccessDeniedException(method.GetAccessControlList(), method.GetType(), method.Name);
		}
		Type type = null;
		try
		{
			type = Type.GetType(typeReflectorTypeName, throwOnError: true);
		}
		catch (TypeLoadException innerException)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Parameter_TypeLoadException), "typeReflectorTypeName", innerException);
		}
		catch (FileNotFoundException innerException2)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Parameter_FileNotFoundException), "typeReflectorTypeName", innerException2);
		}
		catch (FileLoadException innerException3)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Parameter_FileLoadException), "typeReflectorTypeName", innerException3);
		}
		if (!typeof(ITypeReflector).IsAssignableFrom(type))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Parameter_ReflectorTypeException), "typeReflectorTypeName");
		}
		SqlCommand sqlCommand = new SqlCommand("proc_ar_CreateParameter");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		MetadataObject.CreateInternal(sqlCommand, name, isCached);
		SqlParameter sqlParameter = new SqlParameter("@TypeReflectorTypeName", typeReflectorTypeName);
		sqlParameter.SqlDbType = SqlDbType.NVarChar;
		sqlCommand.Parameters.Add(sqlParameter);
		sqlParameter = new SqlParameter("@MethodId", method.Id);
		sqlParameter.SqlDbType = SqlDbType.Int;
		sqlCommand.Parameters.Add(sqlParameter);
		sqlParameter = new SqlParameter("@Direction", checked((byte)direction));
		sqlParameter.SqlDbType = SqlDbType.TinyInt;
		sqlCommand.Parameters.Add(sqlParameter);
		SqlSession sqlSession = SqlSessionProvider.Instance().GetSqlSession();
		sqlSession.ExecuteNonQuery(sqlCommand);
		int num = (int)sqlCommand.Parameters["@ErrorCode"].Value;
		uint num2 = 0u;
		switch (num)
		{
		case 0:
			num2 = Convert.ToUInt32((int)sqlCommand.Parameters["@CreatedId"].Value);
			AbstractMaterializer.DistributedCacheInvalidate(typeof(Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Parameter), objectCache: false);
			return GetById(num2);
		case -1:
			throw new DuplicateMetadataObjectException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Parameter_DuplicateMetaDataObjectException), new object[1] { name }), name, "name", typeof(Parameter));
		case -100:
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Parameter_MultipleReturnParameters), "direction");
		case -3:
			throw new ExceededMetadataObjectLimitException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Parameter_ExceededMetaDataObjectLimitException), new object[1] { 255 }), typeof(Parameter), 255);
		default:
			throw new MetadataException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Parameter_MetaDataException), new object[1] { num }), typeof(Parameter));
		}
	}

	/// <summary>Reads a <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Administration.Parameter" /> object from the Business Data Catalog.</summary>
	public override void Read()
	{
		SqlCommand sqlCommand = new SqlCommand("proc_ar_GetParameterById");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		ReadInternal(sqlCommand);
		SqlSession sqlSession = SqlSessionProvider.Instance().GetSqlSession();
		SqlDataReader sqlDataReader = null;
		try
		{
			sqlDataReader = sqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.Read())
			{
				byte b = (byte)sqlDataReader["Direction"];
				if (!Enum.IsDefined(typeof(DirectionType), (int)b))
				{
					throw new InvalidMetadataObjectException(base.Id, base.Name, "Direction", typeof(Parameter));
				}
				Direction = (DirectionType)Enum.ToObject(typeof(DirectionType), (byte)sqlDataReader["Direction"]);
				version = (int)sqlDataReader["Version"];
				base.Name = (string)sqlDataReader["Name"];
				base.IsCached = (bool)sqlDataReader["IsCached"];
				OrdinalNumber = (byte)sqlDataReader["OrdinalNumber"];
				if (methodId != Convert.ToUInt32((int)sqlDataReader["MethodId"]))
				{
					throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Parameter_MethodChanged));
				}
				try
				{
					TypeReflectorType = Type.GetType((string)sqlDataReader["TypeReflectorTypeName"], throwOnError: true);
					return;
				}
				catch (TypeLoadException inner)
				{
					throw new InvalidMetadataObjectException(null, inner, Convert.ToUInt32((int)sqlDataReader["Id"]), (string)sqlDataReader["Name"], "TypeReflectorTypeName", typeof(Parameter));
				}
				catch (FileNotFoundException inner2)
				{
					throw new InvalidMetadataObjectException(null, inner2, Convert.ToUInt32((int)sqlDataReader["Id"]), (string)sqlDataReader["Name"], "TypeReflectorTypeName", typeof(Parameter));
				}
				catch (FileLoadException inner3)
				{
					throw new InvalidMetadataObjectException(null, inner3, Convert.ToUInt32((int)sqlDataReader["Id"]), (string)sqlDataReader["Name"], "TypeReflectorTypeName", typeof(Parameter));
				}
				catch (ArgumentException inner4)
				{
					throw new InvalidMetadataObjectException(null, inner4, Convert.ToUInt32((int)sqlDataReader["Id"]), (string)sqlDataReader["Name"], "TypeReflectorTypeName", typeof(Parameter));
				}
			}
			throw new MetadataObjectNotFoundException(typeof(Parameter), string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Admin_MetadataObjectNotFoundById), new object[1] { base.Id.ToString(CultureInfo.CurrentCulture) }));
		}
		finally
		{
			sqlDataReader?.Close();
		}
	}

	/// <summary>Updates the parameter metadata with the changes.</summary>
	public override void Update()
	{
		FormDigestWrapper.ValidateFormDigest();
		base.Update();
		SqlCommand sqlCommand = new SqlCommand("proc_ar_UpdateParameterById");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		UpdateInternal(sqlCommand);
		SqlSession sqlSession = SqlSessionProvider.Instance().GetSqlSession();
		sqlSession.ExecuteNonQuery(sqlCommand);
		int num = (int)sqlCommand.Parameters["@ErrorCode"].Value;
		switch (num)
		{
		case 0:
			version = (int)sqlCommand.Parameters["@Version"].Value;
			OrdinalNumber = (byte)sqlCommand.Parameters["@OrdinalNumber"].Value;
			AbstractMaterializer.DistributedCacheInvalidate(typeof(Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Parameter), objectCache: true);
			break;
		case -1:
			throw new DuplicateMetadataObjectException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Parameter_DuplicateMetaDataObjectException), new object[1] { base.Name }));
		case -2:
			throw new MetadataObjectNotFoundException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Parameter_MetaDataObjectNotFoundException), new object[1] { base.Id }), GetType(), "Id=");
		case -4:
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Parameter_InvalidFieldException), new object[1] { base.Id }));
		case -6:
			throw new ConcurrentModificationException(base.Id, GetType());
		case -100:
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Parameter_MultipleReturnParametersObjectException), new object[1] { base.Id }));
		case -102:
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Parameter_DirectionIsInWhenUsedAsReturnParameter), new object[1] { base.Id }));
		default:
			throw new MetadataException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Parameter_MetaDataException), new object[1] { num }), typeof(Parameter));
		}
	}

	/// <summary>Updates the parameter metadata directly with SQL statements.</summary>
	/// <param name="sqlCmd">SQL statements.</param>
	protected override void UpdateInternal(SqlCommand sqlCmd)
	{
		base.UpdateInternal(sqlCmd);
		SqlParameter sqlParameter = new SqlParameter("@TypeReflectorTypeName", TypeReflectorType.FullName);
		sqlParameter.SqlDbType = SqlDbType.NVarChar;
		sqlCmd.Parameters.Add(sqlParameter);
		sqlParameter = new SqlParameter("@Direction", checked((byte)Direction));
		sqlParameter.SqlDbType = SqlDbType.TinyInt;
		sqlCmd.Parameters.Add(sqlParameter);
		sqlParameter = new SqlParameter("@OrdinalNumber", OrdinalNumber);
		sqlParameter.SqlDbType = SqlDbType.TinyInt;
		sqlParameter.Direction = ParameterDirection.InputOutput;
		sqlCmd.Parameters.Add(sqlParameter);
	}

	/// <summary>Deletes the parameter from the Business Data Catalog.</summary>
	public override void Delete()
	{
		FormDigestWrapper.ValidateFormDigest();
		base.Delete();
		if (RootTypeDescriptor != null)
		{
			RootTypeDescriptor.Delete();
		}
		SqlCommand sqlCommand = new SqlCommand("proc_ar_DeleteParameterById");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		DeleteInternal(sqlCommand);
		SqlSession sqlSession = SqlSessionProvider.Instance().GetSqlSession();
		sqlSession.ExecuteNonQuery(sqlCommand);
		int num = (int)sqlCommand.Parameters["@ErrorCode"].Value;
		switch (num)
		{
		case -2:
			throw new MetadataObjectNotFoundException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Parameter_MetaDataObjectNotFoundException), new object[1] { base.Id }), GetType(), "Id=");
		case -5:
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Parameter_InvalidOperationException), new object[1] { base.Id }));
		case -6:
			throw new ConcurrentModificationException(base.Id, GetType());
		default:
			throw new MetadataException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Parameter_MetaDataException), new object[1] { num }), typeof(Parameter));
		case 0:
			AbstractMaterializer.DistributedCacheInvalidate(typeof(Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Parameter), objectCache: true);
			AbstractMaterializer.DistributedCacheInvalidate(typeof(Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Parameter), objectCache: false);
			AbstractMaterializer.DistributedCacheInvalidate(typeof(Microsoft.Office.Server.ApplicationRegistry.MetadataModel.TypeDescriptor), objectCache: true);
			break;
		}
	}

	public static Parameter MergeXml(XmlReader xmlReader, ParseContext context, Method method, PackageContents packageContents)
	{
		if (xmlReader == null)
		{
			throw new ArgumentNullException("xmlReader");
		}
		if (method == null)
		{
			throw new ArgumentNullException("method");
		}
		if ((packageContents & PackageContents.Model) == PackageContents.Model)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_MergeXml_CannotHaveModel), "packageContents");
		}
		Parameter parameter = null;
		if (xmlReader.Name != null && xmlReader.Name.Equals("Parameter") && xmlReader.NamespaceURI != null && xmlReader.NamespaceURI.Equals("http://schemas.microsoft.com/office/2006/03/BusinessDataCatalog"))
		{
			string text = MetadataObject.ReadXmlName(xmlReader, context);
			foreach (Parameter parameter2 in method.Parameters)
			{
				if (parameter2.Name.Equals(text))
				{
					parameter = parameter2;
					break;
				}
			}
			if (parameter == null)
			{
				throw new PackageFormatException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_MetadataObject_ModelMismatch), new object[2]
				{
					typeof(Parameter).Name,
					text
				}));
			}
			xmlReader.Read();
			ReadChildren(xmlReader, parameter, context, packageContents);
		}
		else
		{
			MetadataObject.ResolveMissingElement("Parameter", xmlReader, context);
		}
		if ("Parameter".Equals(xmlReader.Name) && xmlReader.NodeType == XmlNodeType.EndElement)
		{
			xmlReader.Read();
		}
		return parameter;
	}

	public static Parameter ReadXml(XmlReader xmlReader, ParseContext context, Method method, PackageContents packageContents)
	{
		if (xmlReader == null)
		{
			throw new ArgumentNullException("xmlReader");
		}
		if (method == null)
		{
			throw new ArgumentNullException("method");
		}
		if ((packageContents & PackageContents.Model) != PackageContents.Model)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_ReadXml_NeedsModel), "packageContents");
		}
		Parameter parameter = null;
		if (xmlReader.Name != null && xmlReader.Name.Equals("Parameter") && xmlReader.NamespaceURI != null && xmlReader.NamespaceURI.Equals("http://schemas.microsoft.com/office/2006/03/BusinessDataCatalog"))
		{
			string text = MetadataObject.ReadXmlName(xmlReader, context);
			string text2 = MetadataObject.ReadXmlDisplayName(xmlReader, context);
			bool flag = MetadataObject.ReadXmlIsCached(xmlReader, context);
			string attribute = xmlReader.GetAttribute("Direction");
			if (attribute == null)
			{
				MetadataObject.ResolveMissingAttribute("Direction", xmlReader, context);
			}
			DirectionType directionType = (DirectionType)Enum.Parse(typeof(DirectionType), attribute);
			string text3 = xmlReader.GetAttribute("TypeReflectorTypeName");
			if (text3 == null)
			{
				text3 = (method.Entity.LobSystem.SystemUtilityTypeName.Contains("Microsoft.Office.Server.ApplicationRegistry.SystemSpecific.WebService.WebServiceSystemUtility") ? typeof(WebServiceTypeReflector).FullName : ((!method.Entity.LobSystem.SystemUtilityTypeName.Contains("Microsoft.Office.Server.ApplicationRegistry.SystemSpecific.Db.DbSystemUtility")) ? typeof(DotNetTypeReflector).FullName : typeof(DbTypeReflector).FullName));
			}
			ParameterCollection parameters = method.Parameters;
			parameter = parameters.Create(text, flag, directionType, text3);
			parameter.DefaultDisplayName = ((text2 != null) ? text2 : text);
			xmlReader.Read();
			ReadChildren(xmlReader, parameter, context, packageContents);
		}
		else
		{
			MetadataObject.ResolveMissingElement("Parameter", xmlReader, context);
		}
		if ("Parameter".Equals(xmlReader.Name) && xmlReader.NodeType == XmlNodeType.EndElement)
		{
			xmlReader.Read();
		}
		return parameter;
	}

	private static void ReadChildren(XmlReader xmlReader, Parameter parameter, ParseContext context, PackageContents packageContents)
	{
		parameter.ReadXmlLocalizedNames(xmlReader, context, (packageContents & PackageContents.LocalizedNames) == PackageContents.LocalizedNames);
		parameter.ReadXmlProperties(xmlReader, context, (packageContents & PackageContents.Properties) == PackageContents.Properties);
		while (xmlReader.NodeType != XmlNodeType.Element && !xmlReader.EOF)
		{
			xmlReader.Read();
			xmlReader.MoveToContent();
		}
		if (xmlReader.Name.Equals("TypeDescriptor"))
		{
			if ((packageContents & PackageContents.Model) == PackageContents.Model)
			{
				TypeDescriptor.ReadXml(xmlReader, context, parameter, null, packageContents);
			}
			else
			{
				TypeDescriptor.MergeXml(xmlReader, context, parameter, null, packageContents);
			}
		}
	}

	public override void WriteXml(XmlWriter xmlWriter, PackageContents packageContents)
	{
		if (xmlWriter == null)
		{
			throw new ArgumentNullException("xmlWriter");
		}
		xmlWriter.WriteStartElement("Parameter");
		if ((packageContents & PackageContents.Model) == PackageContents.Model)
		{
			xmlWriter.WriteAttributeString("Direction", Direction.ToString());
			LobSystem lobSystem = Method.Entity.LobSystem;
			if (typeof(DbSystemUtility).FullName.Contains(lobSystem.SystemUtilityTypeName) && !typeof(DbTypeReflector).FullName.Contains(TypeReflectorType.FullName))
			{
				xmlWriter.WriteAttributeString("TypeReflectorTypeName", TypeReflectorType.FullName);
			}
			else if (typeof(WebServiceSystemUtility).FullName.Contains(lobSystem.SystemUtilityTypeName) && !typeof(WebServiceTypeReflector).FullName.Contains(TypeReflectorType.FullName))
			{
				xmlWriter.WriteAttributeString("TypeReflectorTypeName", TypeReflectorType.FullName);
			}
			else if (!typeof(DotNetTypeReflector).FullName.Contains(TypeReflectorType.FullName) && !typeof(DbSystemUtility).FullName.Contains(lobSystem.SystemUtilityTypeName) && !typeof(WebServiceSystemUtility).FullName.Contains(lobSystem.SystemUtilityTypeName))
			{
				xmlWriter.WriteAttributeString("TypeReflectorTypeName", TypeReflectorType.FullName);
			}
		}
		base.WriteXml(xmlWriter, packageContents);
		RootTypeDescriptor.WriteXml(xmlWriter, packageContents);
		xmlWriter.WriteEndElement();
	}

	/// <summary>Gets the nearest individually securable parent.</summary>
	/// <returns>A metadata object.</returns>
	protected override IndividuallySecurableMetadataObject GetNearestIndividuallySecurableMetadataObjectAncestor()
	{
		return Method;
	}
}
