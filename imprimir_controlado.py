#!/usr/bin/env python3
"""
Script para controlar impressão de PDFs página por página com delay configurável.
Resolve problemas de impressoras que engasgam ao imprimir múltiplas páginas.
"""

import argparse
import os
import sys
import time
from pathlib import Path
from datetime import datetime
from typing import List, Optional
import tempfile
import shutil

try:
    import fitz  # PyMuPDF
except ImportError:
    print("ERRO: PyMuPDF não está instalado. Execute: pip install pymupdf")
    sys.exit(1)

# Importação condicional para Windows
if sys.platform == 'win32':
    try:
        import win32print
        import win32api
    except ImportError:
        print("ERRO: pywin32 não está instalado. Execute: pip install pywin32")
        sys.exit(1)
else:
    print("AVISO: Este script foi otimizado para Windows. Funcionalidade limitada em outros sistemas.")


class ImpressoraPDF:
    """Classe para gerenciar impressão controlada de PDFs"""

    POSICOES_NUMERACAO = {
        'superior-direito': ('right', 'top'),
        'superior-esquerdo': ('left', 'top'),
        'centro-inferior': ('center', 'bottom'),
        'inferior-direito': ('right', 'bottom'),
        'inferior-esquerdo': ('left', 'bottom'),
    }

    def __init__(self, arquivo_pdf: str, delay: int = 10, impressora: Optional[str] = None,
                 dry_run: bool = False, pausar_manual: bool = False,
                 numeracao_pos: str = 'superior-direito', sem_numeracao: bool = False):
        """
        Inicializa o controlador de impressão.

        Args:
            arquivo_pdf: Caminho para o arquivo PDF
            delay: Tempo em segundos entre cada impressão
            impressora: Nome da impressora (None = padrão do sistema)
            dry_run: Se True, simula impressão sem enviar para impressora
            pausar_manual: Se True, aguarda Enter entre cada página
            numeracao_pos: Posição da numeração na página
            sem_numeracao: Se True, não adiciona numeração
        """
        self.arquivo_pdf = Path(arquivo_pdf)
        self.delay = delay
        self.impressora = impressora
        self.dry_run = dry_run
        self.pausar_manual = pausar_manual
        self.numeracao_pos = numeracao_pos
        self.sem_numeracao = sem_numeracao
        self.log_impressoes = []
        self.temp_dir = None

        # Validações iniciais
        self._validar_arquivo()
        if not dry_run:
            self._validar_impressora()

    def _validar_arquivo(self):
        """Valida se o arquivo PDF existe e é legível"""
        if not self.arquivo_pdf.exists():
            raise FileNotFoundError(f"Arquivo não encontrado: {self.arquivo_pdf}")

        if not self.arquivo_pdf.is_file():
            raise ValueError(f"O caminho especificado não é um arquivo: {self.arquivo_pdf}")

        if self.arquivo_pdf.suffix.lower() != '.pdf':
            raise ValueError(f"O arquivo não é um PDF: {self.arquivo_pdf}")

        try:
            # Tenta abrir o PDF para validar
            doc = fitz.open(str(self.arquivo_pdf))
            doc.close()
        except Exception as e:
            raise ValueError(f"Erro ao abrir PDF: {e}")

    def _validar_impressora(self):
        """Valida se a impressora está disponível (Windows apenas)"""
        if sys.platform != 'win32':
            return

        if self.impressora is None:
            # Usar impressora padrão
            self.impressora = win32print.GetDefaultPrinter()
            print(f"📄 Usando impressora padrão: {self.impressora}")
        else:
            # Verificar se impressora especificada existe
            impressoras_disponiveis = [printer[2] for printer in win32print.EnumPrinters(2)]
            if self.impressora not in impressoras_disponiveis:
                print(f"\n❌ Impressora '{self.impressora}' não encontrada!")
                print(f"\nImpressoras disponíveis:")
                for imp in impressoras_disponiveis:
                    print(f"  - {imp}")
                raise ValueError(f"Impressora não disponível: {self.impressora}")

    def _adicionar_numeracao(self, pagina: fitz.Page, numero_pagina: int, total_paginas: int) -> fitz.Page:
        """
        Adiciona numeração na página.

        Args:
            pagina: Objeto Page do PyMuPDF
            numero_pagina: Número da página atual
            total_paginas: Total de páginas do documento

        Returns:
            Página modificada
        """
        if self.sem_numeracao:
            return pagina

        # Configurações de texto
        texto = f"Página {numero_pagina}"
        tamanho_fonte = 10
        cor = (0.5, 0.5, 0.5)  # Cinza discreto

        # Obter dimensões da página
        rect = pagina.rect
        largura = rect.width
        altura = rect.height

        # Margens
        margem_h = 30
        margem_v = 20

        # Determinar posição
        h_align, v_align = self.POSICOES_NUMERACAO.get(
            self.numeracao_pos,
            ('right', 'top')
        )

        # Calcular coordenadas
        if h_align == 'left':
            x = margem_h
        elif h_align == 'right':
            x = largura - margem_h
        else:  # center
            x = largura / 2

        if v_align == 'top':
            y = margem_v
        else:  # bottom
            y = altura - margem_v

        # Inserir texto
        point = fitz.Point(x, y)

        # Alinhar texto baseado na posição horizontal
        if h_align == 'right':
            align = fitz.TEXT_ALIGN_RIGHT
        elif h_align == 'center':
            align = fitz.TEXT_ALIGN_CENTER
        else:
            align = fitz.TEXT_ALIGN_LEFT

        # Adicionar texto com fundo semi-transparente para melhor legibilidade
        text_rect = fitz.Rect(x - 50, y - 12, x + 50, y + 5)
        if h_align == 'left':
            text_rect = fitz.Rect(x - 5, y - 12, x + 95, y + 5)
        elif h_align == 'right':
            text_rect = fitz.Rect(x - 95, y - 12, x + 5, y + 5)

        pagina.insert_textbox(
            text_rect,
            texto,
            fontsize=tamanho_fonte,
            color=cor,
            align=align
        )

        return pagina

    def _extrair_pagina(self, doc: fitz.Document, numero_pagina: int, total_paginas: int) -> str:
        """
        Extrai uma página específica e salva como PDF temporário.

        Args:
            doc: Documento PDF aberto
            numero_pagina: Número da página a extrair (1-indexed)
            total_paginas: Total de páginas

        Returns:
            Caminho para o arquivo temporário
        """
        # Criar documento temporário com apenas uma página
        temp_doc = fitz.open()

        # Copiar a página (PyMuPDF usa índice 0-based)
        temp_doc.insert_pdf(doc, from_page=numero_pagina - 1, to_page=numero_pagina - 1)

        # Adicionar numeração
        pagina_temp = temp_doc[0]
        self._adicionar_numeracao(pagina_temp, numero_pagina, total_paginas)

        # Salvar em arquivo temporário
        if self.temp_dir is None:
            self.temp_dir = tempfile.mkdtemp(prefix='pdf_print_')

        temp_path = os.path.join(self.temp_dir, f'pagina_{numero_pagina}.pdf')
        temp_doc.save(temp_path)
        temp_doc.close()

        return temp_path

    def _imprimir_arquivo(self, caminho_pdf: str, numero_pagina: int):
        """
        Envia arquivo PDF para impressora.

        Args:
            caminho_pdf: Caminho do arquivo PDF
            numero_pagina: Número da página para log
        """
        if self.dry_run:
            print(f"  [DRY-RUN] Simulando impressão de: {caminho_pdf}")
            return

        if sys.platform == 'win32':
            try:
                win32api.ShellExecute(
                    0,
                    "print",
                    caminho_pdf,
                    f'/d:"{self.impressora}"',
                    ".",
                    0
                )
                self.log_impressoes.append({
                    'pagina': numero_pagina,
                    'timestamp': datetime.now(),
                    'status': 'sucesso'
                })
            except Exception as e:
                print(f"  ⚠️  ERRO ao imprimir: {e}")
                self.log_impressoes.append({
                    'pagina': numero_pagina,
                    'timestamp': datetime.now(),
                    'status': 'erro',
                    'erro': str(e)
                })
                raise
        else:
            print("  ⚠️  Impressão não suportada neste sistema operacional")
            print(f"     Arquivo gerado: {caminho_pdf}")

    def _obter_paginas_para_imprimir(self, modo: str, total_paginas: int,
                                     paginas_custom: Optional[List[int]] = None) -> List[int]:
        """
        Determina quais páginas imprimir baseado no modo.

        Args:
            modo: Modo de impressão (impares, pares, todas, custom)
            total_paginas: Total de páginas do documento
            paginas_custom: Lista de páginas para modo custom

        Returns:
            Lista de números de páginas a imprimir
        """
        if modo == 'todas':
            return list(range(1, total_paginas + 1))
        elif modo == 'impares':
            return list(range(1, total_paginas + 1, 2))
        elif modo == 'pares':
            return list(range(2, total_paginas + 1, 2))
        elif modo == 'custom':
            if not paginas_custom:
                raise ValueError("Modo 'custom' requer lista de páginas (--paginas)")
            # Validar páginas
            for pag in paginas_custom:
                if pag < 1 or pag > total_paginas:
                    raise ValueError(f"Página {pag} fora do intervalo (1-{total_paginas})")
            return sorted(paginas_custom)
        else:
            raise ValueError(f"Modo inválido: {modo}")

    def imprimir(self, modo: str = 'todas', paginas_custom: Optional[List[int]] = None):
        """
        Executa a impressão controlada.

        Args:
            modo: Modo de impressão (impares, pares, todas, custom)
            paginas_custom: Lista de páginas para modo custom
        """
        print(f"\n{'='*60}")
        print(f"🖨️  IMPRESSÃO CONTROLADA DE PDF")
        print(f"{'='*60}")
        print(f"📄 Arquivo: {self.arquivo_pdf.name}")
        print(f"⏱️  Delay: {self.delay} segundos")
        print(f"🎯 Modo: {modo}")
        if not self.sem_numeracao:
            print(f"🔢 Numeração: {self.numeracao_pos}")
        else:
            print(f"🔢 Numeração: desabilitada")
        if self.dry_run:
            print(f"🧪 Modo: DRY-RUN (simulação)")
        if self.pausar_manual:
            print(f"⏸️  Pausa manual: ativada")
        print(f"{'='*60}\n")

        # Abrir documento
        doc = fitz.open(str(self.arquivo_pdf))
        total_paginas = len(doc)

        print(f"📊 Total de páginas no documento: {total_paginas}\n")

        # Determinar páginas a imprimir
        try:
            paginas_imprimir = self._obter_paginas_para_imprimir(modo, total_paginas, paginas_custom)
        except ValueError as e:
            doc.close()
            raise e

        print(f"📋 Páginas que serão impressas: {', '.join(map(str, paginas_imprimir))}")
        print(f"📈 Total a imprimir: {len(paginas_imprimir)} páginas\n")

        # Confirmação antes de iniciar
        if not self.dry_run:
            print("⚠️  Pressione Ctrl+C a qualquer momento para cancelar\n")
            time.sleep(2)

        # Imprimir cada página
        try:
            for idx, num_pagina in enumerate(paginas_imprimir, 1):
                print(f"[{idx}/{len(paginas_imprimir)}] Processando página {num_pagina}/{total_paginas}...")

                # Extrair e preparar página
                temp_pdf = self._extrair_pagina(doc, num_pagina, total_paginas)

                # Imprimir
                self._imprimir_arquivo(temp_pdf, num_pagina)

                print(f"  ✅ Página {num_pagina} enviada para impressão")

                # Aguardar delay (exceto na última página)
                if idx < len(paginas_imprimir):
                    if self.pausar_manual:
                        input(f"\n  ⏸️  Pressione Enter para continuar para a próxima página...")
                    else:
                        print(f"  ⏳ Aguardando {self.delay} segundos...\n")
                        time.sleep(self.delay)

        except KeyboardInterrupt:
            print(f"\n\n⚠️  Impressão cancelada pelo usuário!")
            print(f"📊 Páginas impressas: {len(self.log_impressoes)}/{len(paginas_imprimir)}")
        except Exception as e:
            print(f"\n\n❌ Erro durante impressão: {e}")
            raise
        finally:
            doc.close()
            self._limpar_temporarios()

        # Resumo final
        print(f"\n{'='*60}")
        print(f"✅ IMPRESSÃO CONCLUÍDA")
        print(f"{'='*60}")
        print(f"📊 Total de páginas processadas: {len(self.log_impressoes)}")

        # Verificar se houve erros
        erros = [log for log in self.log_impressoes if log['status'] == 'erro']
        if erros:
            print(f"⚠️  Páginas com erro: {len(erros)}")
            for err in erros:
                print(f"   - Página {err['pagina']}: {err['erro']}")

        print(f"{'='*60}\n")

        # Salvar log
        self._salvar_log()

    def _limpar_temporarios(self):
        """Remove arquivos temporários"""
        if self.temp_dir and os.path.exists(self.temp_dir):
            try:
                shutil.rmtree(self.temp_dir)
                print(f"🧹 Arquivos temporários removidos")
            except Exception as e:
                print(f"⚠️  Erro ao limpar temporários: {e}")

    def _salvar_log(self):
        """Salva log das impressões realizadas"""
        if not self.log_impressoes:
            return

        log_file = f"log_impressao_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"

        try:
            with open(log_file, 'w', encoding='utf-8') as f:
                f.write(f"LOG DE IMPRESSÃO\n")
                f.write(f"{'='*60}\n")
                f.write(f"Arquivo: {self.arquivo_pdf}\n")
                f.write(f"Data/Hora: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
                f.write(f"Impressora: {self.impressora}\n")
                f.write(f"{'='*60}\n\n")

                for log in self.log_impressoes:
                    f.write(f"Página {log['pagina']}: {log['status']} - {log['timestamp'].strftime('%H:%M:%S')}\n")
                    if 'erro' in log:
                        f.write(f"  Erro: {log['erro']}\n")

            print(f"📝 Log salvo em: {log_file}")
        except Exception as e:
            print(f"⚠️  Erro ao salvar log: {e}")


def main():
    """Função principal"""
    parser = argparse.ArgumentParser(
        description='Impressão controlada de PDFs com delay entre páginas',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Exemplos de uso:
  %(prog)s documento.pdf --modo impares --delay 12
  %(prog)s documento.pdf --modo pares --delay 12 --numeracao centro-inferior
  %(prog)s documento.pdf --modo custom --paginas "1,5,9,13" --delay 15
  %(prog)s documento.pdf --modo todas --dry-run
  %(prog)s documento.pdf --modo impares --pausar
        """
    )

    # Argumentos obrigatórios
    parser.add_argument(
        'arquivo',
        help='Caminho para o arquivo PDF'
    )

    # Argumentos opcionais
    parser.add_argument(
        '--modo',
        choices=['impares', 'pares', 'todas', 'custom'],
        default='todas',
        help='Modo de impressão (padrão: todas)'
    )

    parser.add_argument(
        '--delay',
        type=int,
        default=10,
        help='Delay em segundos entre cada impressão (padrão: 10)'
    )

    parser.add_argument(
        '--paginas',
        type=str,
        help='Lista de páginas para modo custom (ex: "1,3,5,7")'
    )

    parser.add_argument(
        '--impressora',
        type=str,
        help='Nome da impressora (padrão: impressora padrão do sistema)'
    )

    parser.add_argument(
        '--numeracao',
        choices=['superior-direito', 'superior-esquerdo', 'centro-inferior',
                 'inferior-direito', 'inferior-esquerdo'],
        default='superior-direito',
        help='Posição da numeração na página (padrão: superior-direito)'
    )

    parser.add_argument(
        '--sem-numeracao',
        action='store_true',
        help='Desabilita a numeração das páginas'
    )

    parser.add_argument(
        '--dry-run',
        action='store_true',
        help='Simula impressão sem enviar para impressora'
    )

    parser.add_argument(
        '--pausar',
        action='store_true',
        help='Aguarda Enter do usuário entre cada página'
    )

    args = parser.parse_args()

    # Processar lista de páginas custom
    paginas_custom = None
    if args.modo == 'custom':
        if not args.paginas:
            parser.error("Modo 'custom' requer --paginas")
        try:
            paginas_custom = [int(p.strip()) for p in args.paginas.split(',')]
        except ValueError:
            parser.error("Formato inválido para --paginas. Use números separados por vírgula (ex: 1,3,5)")

    # Executar impressão
    try:
        impressora = ImpressoraPDF(
            arquivo_pdf=args.arquivo,
            delay=args.delay,
            impressora=args.impressora,
            dry_run=args.dry_run,
            pausar_manual=args.pausar,
            numeracao_pos=args.numeracao,
            sem_numeracao=args.sem_numeracao
        )

        impressora.imprimir(modo=args.modo, paginas_custom=paginas_custom)

    except Exception as e:
        print(f"\n❌ ERRO: {e}\n")
        sys.exit(1)


if __name__ == '__main__':
    main()
