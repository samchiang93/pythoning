#!/usr/bin/env python3
"""
公文格式排版工具命令行接口
"""
import os
import sys
import click

from gongwen import __version__
from gongwen.core.document import DocumentHandler
from gongwen.core.format_checker import FormatChecker
from gongwen.core.numbering_fixer import NumberingFixer
from gongwen.core.style_unifier import StyleUnifier
from gongwen.models.exceptions import GongWenBaseException


@click.group()
@click.version_option(version=__version__, prog_name="gongwen")
def cli():
    """
    公文格式排版工具，符合GB/T 9704-2012国家标准。

    功能包括：
    - 格式合规性检查
    - 编号错误自动修正（仅修正错误，不重新生成所有编号）
    - 格式自动统一为国家标准
    """
    pass


@cli.command("format")
@click.argument("input_file", type=click.Path(exists=True, dir_okay=False, readable=True))
@click.argument("output_file", type=click.Path(dir_okay=False, writable=True), required=False)
@click.option("--check-only", "-c", is_flag=True, help="仅检查格式，不修改文档")
@click.option("--fix-numbering", "-n", is_flag=True, help="仅修正编号错误，不修改其他格式")
@click.option("--fix-format", "-f", is_flag=True, help="仅统一格式，不修改编号")
@click.option("--report", "-r", is_flag=True, help="生成格式检查报告")
@click.option("--verbose", "-v", is_flag=True, help="显示详细处理信息")
@click.option("--output", "-o", type=click.Path(dir_okay=False, writable=True), help="输出文件路径（同output_file参数）")
def format_command(
    input_file: str,
    output_file: str = None,
    check_only: bool = False,
    fix_numbering: bool = False,
    fix_format: bool = False,
    report: bool = False,
    verbose: bool = False,
    output: str = None
):
    """
    处理Word文档，进行格式检查、编号修正和格式统一。

    INPUT_FILE: 输入的Word文档路径（.docx格式）
    OUTPUT_FILE: 输出的Word文档路径，可选。如果不指定且不是--check-only模式，
                会默认生成"原文件名_formatted.docx"
    """
    # 处理输出文件路径
    output_path = output_file or output
    if not check_only and not output_path:
        # 自动生成输出文件名
        base, ext = os.path.splitext(input_file)
        output_path = f"{base}_formatted{ext}"
        click.echo(f"未指定输出文件，将保存为：{output_path}")

    try:
        # 1. 加载文档
        click.echo(f"正在加载文档：{input_file}")
        doc_handler = DocumentHandler(input_file)
        click.echo("文档加载成功，开始处理...")

        # 2. 格式检查（总是执行检查，用于后续处理）
        click.echo("\n正在进行格式检查...")
        checker = FormatChecker(doc_handler)
        check_report = checker.check()
        click.echo(f"格式检查完成：发现{check_report['summary']['total_errors']}个错误，"
                   f"{check_report['summary']['total_warnings']}个警告")

        # 如果需要生成报告，打印报告
        if report or verbose:
            click.echo("\n" + FormatChecker.format_report(check_report, show_details=verbose))

        # 如果是仅检查模式，直接退出
        if check_only:
            if check_report["summary"]["is_compliant"]:
                click.secho("\n✅ 文档完全符合GB/T 9704-2012国家标准！", fg="green")
            else:
                click.secho(f"\n❌ 文档不符合标准，共{check_report['summary']['total_errors']}个错误需要修正。", fg="red")
            return

        # 确定处理模式
        fix_all = not (fix_numbering or fix_format)
        numbering_report = None
        unify_report = None
        paragraph_types = checker.paragraph_types

        # 3. 修正编号
        if fix_all or fix_numbering:
            click.echo("\n正在修正编号错误...")
            fixer = NumberingFixer(doc_handler, paragraph_types)
            numbering_report = fixer.fix_numbering(auto_fix=True)
            click.echo(numbering_report["message"])

            if verbose and numbering_report["modifications"]:
                click.echo(NumberingFixer.format_fix_report(numbering_report, show_details=True))

        # 4. 统一格式
        if fix_all or fix_format:
            click.echo("\n正在统一文档格式...")
            unifier = StyleUnifier(doc_handler, paragraph_types)
            unify_report = unifier.unify_format()
            click.echo(unify_report["message"])

            if verbose and unify_report["modifications"]:
                click.echo(StyleUnifier.format_unify_report(unify_report, show_details=True))

        # 5. 保存文档
        click.echo(f"\n正在保存文档到：{output_path}")
        doc_handler.save(output_path)

        # 6. 处理完成，打印总结
        click.secho("\n🎉 处理完成！", fg="green", bold=True)
        click.echo("=" * 50)

        if numbering_report:
            click.echo(f"编号修正：{numbering_report['fixed_count']}个错误已修正")

        if unify_report:
            click.echo(f"格式统一：{unify_report['summary']['style_applications']}个段落样式已应用")

        click.echo(f"输出文件：{output_path}")
        click.echo("=" * 50)

        # 提示用户检查结果
        click.echo("\n⚠️  注意：自动处理可能存在遗漏，请务必手动检查文档格式是否符合要求。")

    except GongWenBaseException as e:
        click.secho(f"\n❌ 处理失败：{e.message}", fg="red")
        if verbose:
            import traceback
            traceback.print_exc()
        sys.exit(1)
    except Exception as e:
        click.secho(f"\n❌ 发生未知错误：{str(e)}", fg="red")
        if verbose:
            import traceback
            traceback.print_exc()
        sys.exit(1)


def main():
    """程序入口"""
    try:
        cli()
    except KeyboardInterrupt:
        click.echo("\n\n操作已取消。")
        sys.exit(0)


if __name__ == "__main__":
    main()
