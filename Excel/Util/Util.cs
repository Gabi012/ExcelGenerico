using OfficeOpenXml;
using System.Reflection;

namespace Excel.Util
{
    public static class Util
    {
        public class ResultadoConversao<T>
        {
            public List<T> Objetos { get; set; } = new List<T>();
            public List<string> Erros { get; set; } = new List<string>();
        }

        public static List<Dictionary<string, object>> LerExcelGenerico(string caminhoArquivo)
        {
            // Set EPPlus license context
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            var resultado = new List<Dictionary<string, object>>();

            FileInfo file = new FileInfo(caminhoArquivo);

            using (ExcelPackage package = new ExcelPackage(file))
            {
                ExcelWorksheet worksheet = package.Workbook.Worksheets.FirstOrDefault();
                if (worksheet == null) return resultado;

                int colunaCount = worksheet.Dimension.End.Column;
                int rowCount = worksheet.Dimension.End.Row;

                var cabecalhos = new List<string>();
                // Obter dados cabeçalho
                for (int coluna = 1; coluna <= colunaCount; coluna++)
                {
                    cabecalhos.Add(worksheet.Cells[1, coluna].Text);
                }

                // Obter dados - usando .Text em vez de .Value
                for (int row = 2; row <= rowCount; row++)
                {
                    var linha = new Dictionary<string, object>();
                    for (int col = 1; col <= colunaCount; col++)
                    {
                        linha[cabecalhos[col - 1]] = worksheet.Cells[row, col].Text;
                    }
                    resultado.Add(linha);
                }
            }
            return resultado;
        }
        // Método auxiliar para ler Excel de MemoryStream
        public static List<Dictionary<string, object>> LerExcelGenericoFromStream(Stream stream)
        {
            // Set EPPlus license context
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            var resultado = new List<Dictionary<string, object>>();

            using (ExcelPackage package = new ExcelPackage(stream))
            {
                ExcelWorksheet worksheet = package.Workbook.Worksheets.FirstOrDefault();
                if (worksheet == null) return resultado;

                int colunaCount = worksheet.Dimension.End.Column;
                int rowCount = worksheet.Dimension.End.Row;

                var cabecalhos = new List<string>();
                // Obter dados cabeçalho
                for (int coluna = 1; coluna <= colunaCount; coluna++)
                {
                    cabecalhos.Add(worksheet.Cells[1, coluna].Text);
                }

                // Obter dados - usando .Text em vez de .Value
                for (int row = 2; row <= rowCount; row++)
                {
                    var linha = new Dictionary<string, object>();
                    for (int col = 1; col <= colunaCount; col++)
                    {
                        linha[cabecalhos[col - 1]] = worksheet.Cells[row, col].Text;
                    }
                    resultado.Add(linha);
                }
            }
            return resultado;
        }

        public static ResultadoConversao<T> ConverterParaObjetosGenerico<T>(List<Dictionary<string, object>> dadosExcel) where T : new()
        {
            var resultado = new ResultadoConversao<T>();
            var propriedades = typeof(T).GetProperties(BindingFlags.Public | BindingFlags.Instance);

            int linhaExcel = 2;  // começa na linha 2 porque 1 é cabeçalho

            foreach (var linha in dadosExcel)
            {
                T obj = new T();
                bool linhaComErro = false;

                // --- 1) Valida chaves que não existem na classe ---
                foreach (var chave in linha.Keys)
                {
                    if (!propriedades.Any(p => p.Name.Equals(chave, StringComparison.OrdinalIgnoreCase)))
                    {
                        linhaComErro = true;
                        resultado.Erros.Add(
                            $"Erro na linha {linhaExcel}: coluna '{chave}' não corresponde a nenhuma propriedade do modelo.<br />"
                        );
                    }
                }

                foreach (var prop in propriedades)
                {
                    if (linha.ContainsKey(prop.Name) && linha[prop.Name] != null)
                    {
                        try
                        {
                            object valor = linha[prop.Name];

                            // Tratamento especial para datas
                            if (valor is DateTime dt)
                            {
                                if (prop.PropertyType == typeof(string))
                                    prop.SetValue(obj, dt.ToString("yyyy-MM-dd"), null);
                                else if (prop.PropertyType == typeof(DateTime) || prop.PropertyType == typeof(DateTime?))
                                    prop.SetValue(obj, dt, null);
                            }
                            else
                            {
                                // Conversão normal
                                object valorConvertido = Convert.ChangeType(valor, prop.PropertyType);
                                prop.SetValue(obj, valorConvertido, null);
                            }
                        }
                        catch
                        {
                            linhaComErro = true;
                            resultado.Erros.Add(
                                $"Erro na linha {linhaExcel}, coluna '{prop.Name}': valor '{linha[prop.Name]}' erro no formato do dado."
                            );
                        }
                    }
                }
                // Só adiciona o objeto se não houve erro na linha
                if (!linhaComErro)
                    resultado.Objetos.Add(obj);

                linhaExcel++;
            }
            return resultado;
        }
    }
}
