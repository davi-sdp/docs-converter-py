import os
import argparse
from pathlib import Path
import logging
from typing import List, Optional

# Configurando o logger
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# Bibliotecas para conversão
try:
    import docx
    from docx2pdf import convert as docx_to_pdf
    import PyPDF2
    from pdf2docx import Converter as pdf_to_docx_converter
    import mammoth
    from odf import text, teletype
    from odf.opendocument import load as odf_load
    from reportlab.lib.pagesizes import letter
    from reportlab.pdfgen import canvas
except ImportError as e:
    logger.error(f"Dependência não encontrada: {e}")
    logger.info("Execute: pip install python-docx docx2pdf PyPDF2 pdf2docx mammoth odfpy reportlab")
    exit(1)

class FileConverter:
    """Classe para conversão entre diferentes formatos de arquivo"""

    SUPPORTED_FORMATS = {
        'pdf': '.pdf',
        'docx': '.docx',
        'doc': '.doc',
        'odt': '.odt',
        'txt': '.txt',
        'html': '.html'
    }

    def __init__(self):
        pass

    def convert_file(self, input_file: str, output_format: str, output_path: Optional[str] = None) -> str:
        """
        Converte um arquivo para o formato especificado
        
        Args:
            input_file: Caminho para o arquivo de entrada
            output_format: Formato de saída desejado (sem o ponto)
            output_path: Caminho de saída opcional (se None, usa o mesmo diretório)
            
        Returns:
            Caminho do arquivo convertido
        """
        # Verificar se o formato de saída é suportado
        if output_format not in self.SUPPORTED_FORMATS:
            raise ValueError(f"Formato de saída '{output_format}' não suportado")
            
        input_path = Path(input_file)
        if not input_path.exists():
            raise FileNotFoundError(f"Arquivo não encontrado: {input_file}")
        
        # Determinar formato de entrada
        input_format = input_path.suffix.lower()[1:]  # Remover o ponto
        if input_format not in self.SUPPORTED_FORMATS.keys():
            raise ValueError(f"Formato de entrada '{input_format}' não suportado")
            
        # Se o arquivo já está no formato desejado
        if input_format == output_format:
            logger.info(f"Arquivo {input_file} já está no formato {output_format}")
            return input_file
            
        # Gerar caminho de saída
        if output_path:
            output_dir = Path(output_path)
            if not output_dir.is_dir():
                output_dir.mkdir(parents=True, exist_ok=True)
        else:
            output_dir = input_path.parent
            
        output_file = output_dir / f"{input_path.stem}{self.SUPPORTED_FORMATS[output_format]}"
        
        # Executar conversão baseada nos formatos
        conversion_method = f"_{input_format}_to_{output_format}"
        if hasattr(self, conversion_method):
            logger.info(f"Convertendo {input_file} para {output_file}")
            getattr(self, conversion_method)(input_file, str(output_file))
            return str(output_file)
        else:
            raise NotImplementedError(f"Conversão de {input_format} para {output_format} não implementada")
    
    def _docx_to_pdf(self, input_file: str, output_file: str) -> None:
        """Converte DOCX para PDF"""
        try:
            docx_to_pdf(input_file, output_file)
        except Exception as e:
            logger.error(f"Erro ao converter DOCX para PDF: {e}")
            raise
    
    def _pdf_to_docx(self, input_file: str, output_file: str) -> None:
        """Converte PDF para DOCX"""
        try:
            converter = pdf_to_docx_converter(input_file)
            converter.convert(output_file)
            converter.close()
        except Exception as e:
            logger.error(f"Erro ao converter PDF para DOCX: {e}")
            raise
    
    def _docx_to_txt(self, input_file: str, output_file: str) -> None:
        """Converte DOCX para TXT"""
        try:
            doc = docx.Document(input_file)
            with open(output_file, 'w', encoding='utf-8') as f:
                for para in doc.paragraphs:
                    f.write(para.text + '\n')
        except Exception as e:
            logger.error(f"Erro ao converter DOCX para TXT: {e}")
            raise
    
    def _txt_to_pdf(self, input_file: str, output_file: str) -> None:
        """Converte TXT para PDF"""
        try:
            c = canvas.Canvas(output_file, pagesize=letter)
            text_obj = c.beginText(40, 750)  # Posição inicial do texto
            text_obj.setFont("Helvetica", 12)
            
            with open(input_file, 'r', encoding='utf-8') as f:
                for line in f:
                    text_obj.textLine(line.strip())
            
            c.drawText(text_obj)
            c.save()
        except Exception as e:
            logger.error(f"Erro ao converter TXT para PDF: {e}")
            raise
    
    def _odt_to_txt(self, input_file: str, output_file: str) -> None:
        """Converte ODT para TXT"""
        try:
            doc = odf_load(input_file)
            with open(output_file, 'w', encoding='utf-8') as f:
                for paragraph in doc.getElementsByType(text.P):
                    f.write(teletype.extractText(paragraph) + '\n')
        except Exception as e:
            logger.error(f"Erro ao converter ODT para TXT: {e}")
            raise
    
    def _docx_to_html(self, input_file: str, output_file: str) -> None:
        """Converte DOCX para HTML"""
        try:
            with open(input_file, "rb") as docx_file:
                result = mammoth.convert_to_html(docx_file)
                with open(output_file, "w", encoding="utf-8") as html_file:
                    html_file.write(result.value)
        except Exception as e:
            logger.error(f"Erro ao converter DOCX para HTML: {e}")
            raise
    
    def _txt_to_docx(self, input_file: str, output_file: str) -> None:
        """Converte TXT para DOCX"""
        try:
            doc = docx.Document()
            with open(input_file, 'r', encoding='utf-8') as f:
                for line in f:
                    if line.strip():  # Evitar linhas vazias
                        doc.add_paragraph(line.strip())
            doc.save(output_file)
        except Exception as e:
            logger.error(f"Erro ao converter TXT para DOCX: {e}")
            raise
    
    def _odt_to_pdf(self, input_file: str, output_file: str) -> None:
        """Converte ODT para PDF (via TXT intermédio)"""
        temp_txt = f"{input_file}.temp.txt"
        self._odt_to_txt(input_file, temp_txt)
        self._txt_to_pdf(temp_txt, output_file)
        os.remove(temp_txt)  # Limpeza do arquivo temporário
    
    def _odt_to_docx(self, input_file: str, output_file: str) -> None:
        """Converte ODT para DOCX (via TXT intermédio)"""
        temp_txt = f"{input_file}.temp.txt"
        self._odt_to_txt(input_file, temp_txt)
        self._txt_to_docx(temp_txt, output_file)
        os.remove(temp_txt)  # Limpeza do arquivo temporário
        

def process_directory(converter: FileConverter, directory: str, target_format: str, 
                      output_dir: Optional[str] = None, recursive: bool = False) -> List[str]:
    """
    Processa todos os arquivos em um diretório para conversão
    
    Args:
        converter: Instância do conversor
        directory: Diretório para procurar arquivos
        target_format: Formato alvo para conversão
        output_dir: Diretório de saída opcional
        recursive: Se deve procurar em subdiretórios
    
    Returns:
        Lista de arquivos convertidos
    """
    converted_files = []
    
    # Criar uma lista de todos os formatos suportados
    supported_extensions = [ext for ext in converter.SUPPORTED_FORMATS.values()]
    
    # Função para processar um arquivo
    def process_file(file_path):
        # Verificar se o arquivo tem uma extensão suportada
        if any(file_path.lower().endswith(ext) for ext in supported_extensions):
            try:
                # Não converter se já estiver no formato alvo
                if not file_path.lower().endswith(converter.SUPPORTED_FORMATS[target_format]):
                    result = converter.convert_file(file_path, target_format, output_dir)
                    converted_files.append(result)
                    logger.info(f"Convertido: {file_path} -> {result}")
            except Exception as e:
                logger.error(f"Falha ao converter {file_path}: {e}")
    
    # Processar diretório
    if recursive:
        for root, _, files in os.walk(directory):
            for file in files:
                process_file(os.path.join(root, file))
    else:
        for file in os.listdir(directory):
            file_path = os.path.join(directory, file)
            if os.path.isfile(file_path):
                process_file(file_path)
    
    return converted_files


def main():
    parser = argparse.ArgumentParser(description='Conversor de formatos de arquivo')
    
    # Argumentos para arquivos de entrada
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument('-f', '--file', help='Arquivo específico para converter')
    group.add_argument('-d', '--directory', help='Diretório contendo arquivos para converter')
    
    # Formato alvo
    parser.add_argument('--to-pdf', action='store_true', help='Converter para PDF')
    parser.add_argument('--to-docx', action='store_true', help='Converter para DOCX')
    parser.add_argument('--to-txt', action='store_true', help='Converter para TXT')
    parser.add_argument('--to-html', action='store_true', help='Converter para HTML')
    
    # Opções adicionais
    parser.add_argument('-o', '--output', help='Diretório de saída para os arquivos convertidos')
    parser.add_argument('-r', '--recursive', action='store_true', help='Procurar arquivos recursivamente em subdiretórios')
    parser.add_argument('--auto', action='store_true', help='Converter automaticamente todos os arquivos suportados')
    
    args = parser.parse_args()
    
    # Determinar formato alvo
    target_format = None
    if args.to_pdf:
        target_format = 'pdf'
    elif args.to_docx:
        target_format = 'docx'
    elif args.to_txt:
        target_format = 'txt'
    elif args.to_html:
        target_format = 'html'
    else:
        parser.error("Você precisa especificar um formato de saída (--to-pdf, --to-docx, etc.)")
    
    converter = FileConverter()
    
    try:
        # Processar um único arquivo
        if args.file:
            if not os.path.isfile(args.file):
                logger.error(f"Arquivo não encontrado: {args.file}")
                return 1
                
            result = converter.convert_file(args.file, target_format, args.output)
            logger.info(f"Arquivo convertido com sucesso: {result}")
            
        # Processar um diretório
        elif args.directory:
            if not os.path.isdir(args.directory):
                logger.error(f"Diretório não encontrado: {args.directory}")
                return 1
                
            if args.auto:
                converted = process_directory(
                    converter, 
                    args.directory, 
                    target_format, 
                    args.output, 
                    args.recursive
                )
                
                logger.info(f"Conversão automática concluída. {len(converted)} arquivos convertidos.")
            else:
                logger.error("Modo diretório requer a flag --auto")
                return 1
                
        return 0
        
    except Exception as e:
        logger.error(f"Erro durante a conversão: {e}")
        return 1

if __name__ == "__main__":
    exit(main())