from setuptools import setup, find_packages

setup(
    name="xml-generator",
    version="0.1.0",
    description="GUI-утилита для генерации XML-метаданных из Excel с поддержкой полей по ГОСТ и расчёта хэша.",
    long_description="Автоматизирует создание сопроводительных XML-файлов на основе табличных данных. Позволяет выбирать режимы обработки строк, задавать папку вывода и формировать имена файлов по заданным правилам.",
    long_description_content_type="text/markdown",
    packages=find_packages(),
    python_requires=">=3.9",
    install_requires=[
        "pandas>=2.0.0",
        "openpyxl>=3.1.0",
    ],
    author="Shulga Olga",
    author_email="olya.shulgaa@mail.ru",
    classifiers=[
        "Programming Language :: Python :: 3",
        "License :: OSI Approved :: MIT License",
        "Operating System :: Microsoft :: Windows",
        "Development Status :: 4 - Beta",
        "Intended Audience :: End Users/Desktop",
        "Topic :: Office/Business",
    ],
)
