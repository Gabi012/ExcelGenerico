using Microsoft.AspNetCore.Mvc;
using Excel.Util;
using System.IO.Pipes;
namespace Excel.Controllers
{
    [ApiController]
    [Route("[controller]")]
    public class ExcelController : ControllerBase
    {
        [HttpPost("ExcelUpload")]
        public async Task<IActionResult> ExcelUpload(IFormFile arquivo)
        {
            if (arquivo == null || arquivo.Length == 0)
            {
                return BadRequest("Nenhum arquivo enviado.");
            }

            // Validar extensão do arquivo
            var extensoesPermitidas = new[] { ".xlsx", ".xls" };
            var extensao = Path.GetExtension(arquivo.FileName).ToLowerInvariant();

            if (!extensoesPermitidas.Contains(extensao))
            {
                return BadRequest("Formato de arquivo inválido. Apenas arquivos Excel (.xlsx, .xls) são permitidos.");
            }

            try
            {
                // Criar arquivo temporário
                var tempFilePath = Path.GetTempFileName();

                using (var stream = new FileStream(tempFilePath, FileMode.Create))
                {
                    await arquivo.CopyToAsync(stream);
                }

                // Ler dados do Excel
                var dados = Util.Util.LerExcelGenerico(tempFilePath);
                var resultado = Util.Util.ConverterParaObjetosGenerico<Pessoa>(dados);

                // Log dos dados processados
                foreach (var pessoa in resultado.Objetos)
                {
                    Console.WriteLine($"{pessoa.Id} - {pessoa.Nome} - {pessoa.Idade} - {pessoa.DataAdmissao}");
                }

                // Limpar arquivo temporário
                System.IO.File.Delete(tempFilePath);

                if (resultado.Erros.Any())
                {
                    Console.WriteLine("Erros encontrados:");
                    foreach (var erro in resultado.Erros)
                    {
                        Console.WriteLine(erro);
                    }
                    return BadRequest(resultado.Erros);
                }

                var pessoas = resultado.Objetos;
                return Ok(pessoas);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Erro ao processar arquivo: {ex.Message}");
                return StatusCode(500, $"Erro interno ao processar o arquivo: {ex.Message}");
            }
        }

        // Versão alternativa sem arquivo temporário (usando MemoryStream)
        [HttpPost("ExcelUploadMemory")]
        public async Task<IActionResult> ExcelUploadMemory(IFormFile arquivo)
        {
            if (arquivo == null || arquivo.Length == 0)
            {
                return BadRequest("Nenhum arquivo enviado.");
            }

            // Validar extensão do arquivo
            var extensoesPermitidas = new[] { ".xlsx", ".xls" };
            var extensao = Path.GetExtension(arquivo.FileName).ToLowerInvariant();

            if (!extensoesPermitidas.Contains(extensao))
            {
                return BadRequest("Formato de arquivo inválido. Apenas arquivos Excel (.xlsx, .xls) são permitidos.");
            }

            try
            {
                using (var memoryStream = new MemoryStream())
                {
                    // Copiar arquivo para MemoryStream
                    await arquivo.CopyToAsync(memoryStream);
                    memoryStream.Position = 0;

                    // Ler dados do Excel diretamente da MemoryStream
                    var dados = Util.Util.LerExcelGenericoFromStream(memoryStream);
                    var resultado = Util.Util.ConverterParaObjetosGenerico<Pessoa>(dados);

                    // Log dos dados processados
                    foreach (var pessoa in resultado.Objetos)
                    {
                        Console.WriteLine($"{pessoa.Id} - {pessoa.Nome} - {pessoa.Idade} - {pessoa.DataAdmissao}");
                    }

                    if (resultado.Erros.Any())
                    {
                        Console.WriteLine("Erros encontrados:");
                        foreach (var erro in resultado.Erros)
                        {
                            Console.WriteLine(erro);
                        }
                        return BadRequest(resultado.Erros);
                    }

                    var pessoas = resultado.Objetos;
                    return Ok(pessoas);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Erro ao processar arquivo: {ex.Message}");
                return StatusCode(500, $"Erro interno ao processar o arquivo: {ex.Message}");
            }
        }

        [HttpGet("ExcelTeste")]
        public IActionResult ExcelTeste()
        {
            string caminho = @"C:\Users\Public\Documents\pessoas.xlsx";
            var dados = Util.Util.LerExcelGenerico (caminho);
            var resultado = Util.Util.ConverterParaObjetosGenerico<Pessoa>(dados);

            foreach (var pessoa in resultado.Objetos)
            {
                Console.WriteLine($"{pessoa.Id} - {pessoa.Nome} - {pessoa.Idade} - {pessoa.DataAdmissao}");
            }

            if (resultado.Erros.Any())
            {
                Console.WriteLine("Erros encontrados:");
                foreach (var erro in resultado.Erros)
                {
                    Console.WriteLine(erro);
                }
                return BadRequest();
            }
            var p = resultado.Objetos;
            return Ok(p);
        }
        public class Pessoa
        {
            public int Id { get; set; }
            public string Nome { get; set; }
            public int Idade { get; set; }

            public DateTime DataAdmissao { get; set; }
        }

    }
}
