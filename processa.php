<?php
Require 'vendor/autoload.php';  
/* Importa o autoload do Composer, que carrega automaticamente as bibliotecas instaladas, 
   no caso, a biblioteca PhpSpreadsheet */

use PhpOffice\PhpSpreadsheet\Spreadsheet;  
/* Importa a classe Spreadsheet (responsável por criar/manipular planilhas) */

use PhpOffice\PhpSpreadsheet\Writer\Xlsx;  
/* Importa a classe Writer para salvar a planilha no formato .xlsx (Excel) */

$spreadsheet = new Spreadsheet();  
/* Cria um novo objeto de planilha (Spreadsheet) */

$sheet = $spreadsheet->getActiveSheet();  
/* Pega a aba ativa da planilha (por padrão, a primeira aba) */

$campos = [  
    'Marca', 'Modelo', 'Acessório*', 'Cor*', 'Armazenamento*', 'Ram*', 'Sistema*',  
    'Conectividade*', 'Preço*', 'Lançamento*', 'Fabricante*', 'Tela*', 'Câmera*', 'Carregador*', 'Observações*'
];  
/* Cria um array com os nomes dos campos que serão as colunas da planilha */

foreach ($campos as $i => $campo) {  
    $sheet->setCellValueByColumnAndRow($i + 1, 1, $campo);  
}  
/* Loop para percorrer todos os campos e escrever cada um na primeira linha da planilha,
   usando $i+1 como número da coluna (pois o índice começa em 0).
   Ou seja, escreve "Marca" na coluna 1, "Modelo" na coluna 2, etc. */

foreach ($campos as $i => $campo) {  
    $valor = $_POST[strtolower(string: $campo)];  
    /* Pega o valor enviado pelo formulário (via POST) correspondente a cada campo.
       Usa strtolower() para transformar o nome do campo em minúsculas, 
       assumindo que o formulário use os names em letras minúsculas. */

    $sheet->setCellValueByColumnAndRow($i + 1, 2, $valor);  
    /* Escreve os valores dos campos na segunda linha da planilha, 
       correspondendo a cada coluna da primeira linha */
}

$writer = new Xlsx($spreadsheet);  
/* Cria um objeto "Writer" do tipo Xlsx, que vai gerar um arquivo Excel baseado na planilha criada */

$writer->save('cadastro_celular.xlsx');  
/* Salva o arquivo Excel com o nome "cadastro_celular.xlsx" na mesma pasta do script */

echo "cadastro realizado com sucesso!";  
/* Exibe uma mensagem confirmando que o cadastro foi feito com sucesso */
?>
