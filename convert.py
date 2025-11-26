import os
import argparse
from pathlib import Path
from rich.console import Console
from rich.progress import Progress, TaskID, BarColumn, TextColumn, SpinnerColumn, MofNCompleteColumn
from rich.table import Table
from rich.panel import Panel
from rich.text import Text
from rich import print as rprint

import converter


class FileConverter:
    def __init__(self, input_dir, output_dir):
        self.input_dir = Path(input_dir)
        self.pdf_output_dir = Path(output_dir) / "pdf"
        self.image_output_dir = Path(output_dir) / "image"
        self.console = Console()

        # 确保输出目录存在
        self.pdf_output_dir.mkdir(parents=True, exist_ok=True)
        self.image_output_dir.mkdir(parents=True, exist_ok=True)

    def find_convertible_files(self):
        """查找所有可转换的文件"""
        file_patterns = ['**/*.pdf', '**/*.doc', '**/*.docx', '**/*.ppt', '**/*.pptx']
        files = []

        for pattern in file_patterns:
            files.extend(self.input_dir.glob(pattern))

        return files

    def convert_single_file(self, file_path, progress, task_id):
        """转换单个文件"""
        file_type = converter.get_file_type(file_path)
        file_name = file_path.name

        try:
            # 第一步：转换为PDF（如果是Office文件）
            if file_type == 'unknown':
                self.console.print(f"[red]跳过不支持的文件: {file_name}[/red]")
                return False, None

            if file_type == 'pdf':
                # PDF文件直接复制
                pdf_path = converter.copy_pdf_to_converted(file_path, self.pdf_output_dir)
                progress.update(task_id, description=f"[cyan]复制PDF: {file_name}")
            else:
                # Office文件转换为PDF
                pdf_path = converter.convert_office_to_pdf(file_path, self.pdf_output_dir)
                progress.update(task_id, description=f"[blue]转换中: {file_name} -> PDF")

            if not pdf_path:
                self.console.print(f"[red]PDF转换失败: {file_name}[/red]")
                return False, None

            # 第二步：PDF转图片
            progress.update(task_id, description=f"[green]生成图片: {file_name}")
            image_paths = converter.pdf_to_images(pdf_path, self.image_output_dir)

            if not image_paths:
                self.console.print(f"[red]图片转换失败: {file_name}[/red]")
                return False, pdf_path

            # 转换成功
            self.console.print(f"[green]✓[/green] {file_name} -> [cyan]{len(image_paths)}[/cyan] 张图片")
            return True, pdf_path

        except Exception as e:
            self.console.print(f"[red]处理文件出错: {file_name} | 错误: {e}[/red]")
            return False, None

    def run(self):
        """运行转换流程"""
        # 查找所有文件
        files = self.find_convertible_files()

        if not files:
            self.console.print("[yellow]未找到可转换的文件[/yellow]")
            return

        # 显示欢迎信息
        welcome_text = Text.from_markup(
            f"[bold blue]文档转换器[/bold blue]\n"
            f"输入目录: [cyan]{self.input_dir}[/cyan]\n"
            f"PDF输出: [cyan]{self.pdf_output_dir}[/cyan]\n"
            f"图片输出: [cyan]{self.image_output_dir}[/cyan]\n\n"
            f"找到 [green]{len(files)}[/green] 个文件待处理"
        )
        self.console.print(Panel(welcome_text, border_style="blue"))

        # 统计信息
        stats = {
            'total': len(files),
            'success': 0,
            'failed': 0,
            'pdf_count': 0,
            'image_count': 0
        }

        # 使用rich进度条
        with Progress(
            SpinnerColumn(),
            TextColumn("[progress.description]{task.description}"),
            BarColumn(bar_width=40),
            MofNCompleteColumn(),
            console=self.console
        ) as progress:

            task = progress.add_task("[cyan]准备处理...", total=len(files))

            for file_path in files:
                success, pdf_path = self.convert_single_file(file_path, progress, task)

                if success:
                    stats['success'] += 1
                    # 统计生成的图片数量
                    file_type = converter.get_file_type(file_path)
                    if file_type == 'pdf':
                        stats['pdf_count'] += 1
                    else:
                        stats['image_count'] += 1
                else:
                    stats['failed'] += 1

                progress.advance(task)

        # 显示最终统计
        self.show_summary(stats)

        # 清理Office应用实例，释放内存
        try:
            converter.cleanup()
            self.console.print("[green]✓[/green] 已清理Office应用实例，释放内存")
        except Exception as e:
            self.console.print(f"[yellow]清理Office应用实例时出现警告: {e}[/yellow]")

    def show_summary(self, stats):
        """显示转换结果统计"""
        table = Table(title="转换结果统计", border_style="green")
        table.add_column("项目", style="cyan", no_wrap=True)
        table.add_column("数量", style="magenta", justify="right")

        table.add_row("总文件数", str(stats['total']))
        table.add_row("转换成功", f"[green]{stats['success']}[/green]")
        table.add_row("转换失败", f"[red]{stats['failed']}[/red]")
        table.add_row("PDF文件", str(stats['pdf_count']))
        table.add_row("转换PDF", str(stats['success'] - stats['pdf_count']))

        self.console.print(table)


def main():
    parser = argparse.ArgumentParser(description="文档转PDF和图片工具")
    parser.add_argument(
        '--input',
        default='data',
        help='输入目录路径 (默认: data)'
    )
    parser.add_argument(
        '--output',
        default='converted',
        help='输出目录路径 (默认: converted)'
    )

    args = parser.parse_args()

    # 检查输入目录
    if not os.path.exists(args.input):
        print(f"[red]错误: 输入目录不存在: {args.input}[/red]")
        return

    # 运行转换器
    converter = FileConverter(args.input, args.output)
    converter.run()


if __name__ == '__main__':
    main()