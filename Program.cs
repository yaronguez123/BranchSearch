using System.Data.OleDb;

internal class Program
{
    private static void Main(string[] args)
    {
        var builder = WebApplication.CreateBuilder(args);
        var app = builder.Build();

        // serve wwwroot\index.html
        app.UseDefaultFiles();
        app.UseStaticFiles();

        // TODO: change the path to your real ACCDB:
        const string connectionString =
            @"Provider=Microsoft.ACE.OLEDB.16.0;
      Data Source=D:\Users\yaron-g\Documents\masad\masad2022.accdb;
      Persist Security Info=False;";

        // GET /api/branches?heker=101&q=ירושלים
        app.MapGet("/api/branches", (string? heker, string? q) =>
        {
            var result = new List<BranchDto>();

            using var conn = new OleDbConnection(connectionString);
            conn.Open();

            using var cmd = conn.CreateCommand();

            // Build WHERE clause dynamically
            var whereParts = new List<string>();

            if (!string.IsNullOrWhiteSpace(heker))
            {
                whereParts.Add("[היכר] = ?");
                cmd.Parameters.AddWithValue("@p1", heker);
            }

            if (!string.IsNullOrWhiteSpace(q))
            {
                string like = "%" + q + "%";

                // Replace these field names with the real column names from Access
                whereParts.Add(
                    "([שם היחידה] LIKE ? OR [ישוב] LIKE ? OR [כתובת] LIKE ? OR [טלפון] LIKE ?)"
                );

                cmd.Parameters.AddWithValue("@p2", like);
                cmd.Parameters.AddWithValue("@p3", like);
                cmd.Parameters.AddWithValue("@p4", like);
                cmd.Parameters.AddWithValue("@p5", like);
            }

            string where = whereParts.Count > 0
                ? "WHERE " + string.Join(" AND ", whereParts)
                : string.Empty;

            cmd.CommandText = $@"
        SELECT
            [היכר],
            [שם היחידה],
            [ישוב],
            [כתובת],
            [טלפון]
        FROM [יחידות מאור]
        {where}
        ORDER BY [היכר]";

            using var reader = cmd.ExecuteReader();
            while (reader.Read())
            {
                // Adjust types/indexes according to your table
                result.Add(new BranchDto(
                    Heker: Convert.ToInt32(reader["היכר"]),
                    ShemYehida: reader["שם היחידה"].ToString() ?? "",
                    Yishuv: reader["ישוב"].ToString() ?? "",
                    Ktovet: reader["כתובת"].ToString() ?? "",
                    Telefon: reader["טלפון"].ToString() ?? ""
                ));
            }

            return Results.Ok(result);
        });
        // GET /api/branches/101  -> full row as key/value pairs
        app.MapGet("/api/branches/{heker:int}", (int heker) =>
        {
            using var conn = new OleDbConnection(connectionString);
            conn.Open();

            using var cmd = conn.CreateCommand();
            cmd.CommandText = @"SELECT * FROM [יחידות מאור] WHERE [היכר] = ?";
            cmd.Parameters.AddWithValue("@p1", heker);

            using var reader = cmd.ExecuteReader();
            if (!reader.Read())
                return Results.NotFound();

            var data = new Dictionary<string, object?>();
            for (int i = 0; i < reader.FieldCount; i++)
            {
                var name = reader.GetName(i);        // column name (Hebrew)
                object? value = reader.IsDBNull(i) ? null : reader.GetValue(i);
                data[name] = value;
            }

            return Results.Ok(data);
        });

        app.Run();
    }
}

// Small record that goes back to the browser
public record BranchDto(
    int Heker,
    string ShemYehida,
    string Yishuv,
    string Ktovet,
    string Telefon
);
