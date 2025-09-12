using MISReports_Api.DBAccess;
using MISReports_Api.Models.SolarInformation;
using NLog;
using System;
using System.Collections.Generic;
using System.Data.OleDb;

namespace MISReports_Api.DAL.SolarPVConnections
{
    public class PVBulkConnectionDao
    {
        private readonly DBConnection _dbConnection = new DBConnection();
        private static readonly Logger logger = LogManager.GetCurrentClassLogger();

        public bool TestConnection(out string errorMessage)
        {
            return _dbConnection.TestConnection(out errorMessage, true);
        }

        public List<SolarPVBulkConnectionModel> GetPVConnections(SolarPVBulkConnectionRequest request)
        {
            var results = new List<SolarPVBulkConnectionModel>();

            try
            {
                logger.Info("=== START GetPVConnections ===");
                logger.Info($"Request: {request.CycleType}Cycle={request.BillCycle ?? request.CalcCycle}, ReportType={request.ReportType}");

                string sql = BuildPVConnectionQuery(request);
                logger.Debug($"Generated SQL: {sql}");

                using (var conn = _dbConnection.GetConnection(true))
                {
                    conn.Open();

                    using (var cmd = new OleDbCommand(sql, conn))
                    {
                        // Set command timeout for large queries
                        cmd.CommandTimeout = 300; // 5 minutes

                        AddParameters(cmd, request);

                        using (var reader = cmd.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                var pvConnection = MapPVConnectionFromReader(reader);
                                results.Add(pvConnection);
                            }
                        }
                    }
                }

                logger.Info($"=== END GetPVConnections (Success) - {results.Count} records ===");
                return results;
            }
            catch (Exception ex)
            {
                logger.Error(ex, "Error occurred while fetching PV connections");
                throw;
            }
        }

        private string BuildPVConnectionQuery(SolarPVBulkConnectionRequest request)
        {
            string cycleField = request.CycleType == "A" ? "n.bill_cycle" : "n.calc_cycle";

            string baseQuery;

            switch (request.ReportType)
            {
                case SolarReportType.Area:
                    baseQuery = @"
                SELECT 
                    n.acc_nbr,
                    n.net_type,
                    n.imp_kwo_units,
                    n.imp_kwd_units,
                    n.imp_kwp_units,
                    n.exp_kwo_units,
                    n.exp_kwd_units,
                    n.exp_kwp_units,
                    n.bill_kwo_units,
                    n.bill_kwd_units,
                    n.bill_kwp_units,
                    n.gen_cap,
                    n.tariff,
                    e.agrmnt_date,
                    c.name,
                    c.crnt_depot,
                    c.substn_code,
                    
                    i.inst_id,
                    a.area_name
                FROM netmtcons n
                JOIN netmeter e ON n.acc_nbr = e.acc_nbr
                JOIN customer c ON n.acc_nbr = c.acc_nbr
                JOIN inst_info i ON c.inst_id = i.inst_id
                JOIN areas a ON a.area_code = n.area_cd
                WHERE " + cycleField + " = ? AND n.area_cd = ? ORDER BY n.acc_nbr";
                    break;

                case SolarReportType.Province:
                    baseQuery = @"
                SELECT 
                    n.acc_nbr,
                    n.net_type,
                    n.imp_kwo_units,
                    n.imp_kwd_units,
                    n.imp_kwp_units,
                    n.exp_kwo_units,
                    n.exp_kwd_units,
                    n.exp_kwp_units,
                    n.bill_kwo_units,
                    n.bill_kwd_units,
                    n.bill_kwp_units,
                    n.gen_cap,
                    n.tariff,
                    e.agrmnt_date,
                    c.name,
                    c.crnt_depot,
                    c.substn_code,
                    
                    i.inst_id,
                    a.area_name,
                    p.prov_name
                FROM netmtcons n
                JOIN netmeter e ON n.acc_nbr = e.acc_nbr
                JOIN customer c ON n.acc_nbr = c.acc_nbr
                JOIN inst_info i ON c.inst_id = i.inst_id
                JOIN areas a ON a.area_code = n.area_cd
                JOIN provinces p ON a.prov_code = p.prov_code
                WHERE " + cycleField + " = ? AND p.prov_code = ? ORDER BY n.acc_nbr";
                    break;

                case SolarReportType.Region:
                    baseQuery = @"
                SELECT 
                    n.acc_nbr,
                    n.net_type,
                    n.imp_kwo_units,
                    n.imp_kwd_units,
                    n.imp_kwp_units,
                    n.exp_kwo_units,
                    n.exp_kwd_units,
                    n.exp_kwp_units,
                    n.bill_kwo_units,
                    n.bill_kwd_units,
                    n.bill_kwp_units,
                    n.gen_cap,
                    n.tariff,
                    e.agrmnt_date,
                    c.name,
                    c.crnt_depot,
                    c.substn_code,
                    
                    i.inst_id,
                    a.area_name,
                    a.region
                FROM netmtcons n
                JOIN netmeter e ON n.acc_nbr = e.acc_nbr
                JOIN customer c ON n.acc_nbr = c.acc_nbr
                JOIN inst_info i ON c.inst_id = i.inst_id
                JOIN areas a ON a.area_code = n.area_cd
                WHERE " + cycleField + " = ? AND a.region = ? ORDER BY n.acc_nbr";
                    break;

                case SolarReportType.EntireCEB:
                default:
                    baseQuery = @"
                SELECT 
                    n.acc_nbr,
                    n.net_type,
                    n.imp_kwo_units,
                    n.imp_kwd_units,
                    n.imp_kwp_units,
                    n.exp_kwo_units,
                    n.exp_kwd_units,
                    n.exp_kwp_units,
                    n.bill_kwo_units,
                    n.bill_kwd_units,
                    n.bill_kwp_units,
                    n.gen_cap,
                    n.tariff,
                    e.agrmnt_date,
                    c.name,
                    c.crnt_depot,
                    c.substn_code,
                    i.inst_id,
                    a.area_name,
                    a.region,
                    p.prov_name
                FROM netmtcons n
                JOIN netmeter e ON n.acc_nbr = e.acc_nbr
                JOIN customer c ON n.acc_nbr = c.acc_nbr
                JOIN inst_info i ON c.inst_id = i.inst_id
                JOIN areas a ON a.area_code = n.area_cd
                JOIN provinces p ON a.prov_code = p.prov_code
                WHERE " + cycleField + " = ? ORDER BY n.acc_nbr";
                    break;
            }

            return baseQuery;
        }



        private void AddParameters(OleDbCommand cmd, SolarPVBulkConnectionRequest request)
        {
            string cycleValue = request.CycleType == "A" ? request.BillCycle : request.CalcCycle;

            // Add cycle parameters
            cmd.Parameters.AddWithValue("@cycle1", cycleValue);
            cmd.Parameters.AddWithValue("@cycle2", cycleValue);

            // Add specific filters based on report type
            switch (request.ReportType)
            {
                case SolarReportType.Area:
                    if (!string.IsNullOrEmpty(request.AreaCode))
                    {
                        cmd.Parameters.AddWithValue("@areaCode", request.AreaCode);
                    }
                    break;
                case SolarReportType.Province:
                    if (!string.IsNullOrEmpty(request.ProvCode))
                    {
                        cmd.Parameters.AddWithValue("@provCode", request.ProvCode);
                    }
                    break;
                case SolarReportType.Region:
                    if (!string.IsNullOrEmpty(request.Region))
                    {
                        cmd.Parameters.AddWithValue("@region", request.Region);
                    }
                    break;
            }
        }

        private SolarPVBulkConnectionModel MapPVConnectionFromReader(OleDbDataReader reader)
        {
            var model = new SolarPVBulkConnectionModel();

            try
            {
                model.AccountNumber = GetColumnValue(reader, "acc_nbr");
                model.Area = GetColumnValue(reader, "area_name");
                model.Province = GetColumnValue(reader, "prov_name");
                model.Division = GetColumnValue(reader, "region");
                model.PanelCapacity = GetDecimalValue(reader, "gen_cap");
                model.EnergyExported = GetDecimalValue(reader, "exp_kwo_units");
                model.EnergyImported = GetDecimalValue(reader, "imp_kwo_units");
                model.Tariff = GetColumnValue(reader, "tariff");
                model.AgreementDate = GetColumnValue(reader, "agrmnt_date");
                model.SinNumber = GetColumnValue(reader, "substn_code") ?? GetColumnValue(reader, "crnt_depot");

                // Single "name" field from customer table
                model.CustomerName = GetColumnValue(reader, "name");

                // Institution info
                //model.InstitutionName = GetColumnValue(reader, "inst_name");
                //model.InstitutionId = GetColumnValue(reader, "inst_id");

                // Customer type
                string netType = GetColumnValue(reader, "net_type");
                model.CustomerType = MapNetTypeToCustomerType(netType);

                // B/F and C/F units
                model.BFUnits = 0;
                model.CFUnits = model.BFUnits + model.EnergyExported - model.EnergyImported;

                model.ErrorMessage = string.Empty;
            }
            catch (Exception ex)
            {
                logger.Error(ex, $"Error mapping PV connection data for account {model.AccountNumber}");
                model.ErrorMessage = ex.Message;
            }

            return model;
        }


        private string MapNetTypeToCustomerType(string netType)
        {
            if (string.IsNullOrEmpty(netType))
                return "Unknown";

            switch (netType.Trim())
            {
                case "1":
                    return "Net Metering";
                case "2":
                    return "Net Accounting";
                case "3":
                    return "Net Plus";
                case "4":
                    return "Net Plus Plus";
                case "5":
                    return "Convert from Net Metering to Net Accounting";
                default:
                    return "Unknown";
            }

        }

        // Helper methods
        private string GetColumnValue(OleDbDataReader reader, string columnName)
        {
            try
            {
                var value = reader[columnName];
                return value == DBNull.Value ? null : value.ToString()?.Trim();
            }
            catch (IndexOutOfRangeException)
            {
                logger.Warn($"Column '{columnName}' not found in result set");
                return null;
            }
        }

        private decimal GetDecimalValue(OleDbDataReader reader, string columnName)
        {
            try
            {
                var value = reader[columnName];
                return value == DBNull.Value ? 0 : Convert.ToDecimal(value);
            }
            catch (IndexOutOfRangeException)
            {
                logger.Warn($"Column '{columnName}' not found in result set");
                return 0;
            }
            catch (FormatException ex)
            {
                logger.Warn(ex, $"Invalid decimal format in column '{columnName}'");
                return 0;
            }
        }
    }
}