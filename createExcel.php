<?php

    # Hoja 1, para QB
        $BackgroundColor3 = new PHPExcel_Style_Color();
        $BackgroundColor3->setRGB("1D295B"); //azul
        $FontColor = new PHPExcel_Style_Color();
        $FontColor->setRGB("FFFFFF"); //blanco
        $objPHPExcel->getActiveSheet()->getStyle('A1:L1')->getFont()->setBold(true);
        $objPHPExcel->getActiveSheet()->getStyle('A1:L1')->getFont()->getColor()->setARGB(PHPExcel_Style_Color::COLOR_RED);

        $letra3 = 'M';
        for ($i = 'A'; $i !== $letra3; $i++) {
            $objPHPExcel->setActiveSheetIndex(0)->getColumnDimension($i)->setAutoSize(TRUE);
        }
        $objPHPExcel->getActiveSheet()->setAutoFilter('A1:H200');
    
        $linea = 1;
        $objPHPExcel->getActiveSheet()->getStyle("A1:L1")->getFill()->setFillType(PHPExcel_Style_Fill::FILL_SOLID);
        $objPHPExcel->getActiveSheet()->getStyle("A1:L1")->getFill()->setStartColor($BackgroundColor3);
        $objPHPExcel->getActiveSheet()->getStyle("A1:L1")->getFont()->setBold(true);
        $objPHPExcel->getActiveSheet()->getStyle("A1:L1")->getFont()->setColor($FontColor);

        $objPHPExcel->getActiveSheet()->getStyle("A" . $linea . ":L" . $linea)->getFill()->setFillType(PHPExcel_Style_Fill::FILL_SOLID);
        $objPHPExcel->getActiveSheet()->getStyle("A" . $linea . ":L" . $linea)->getFill()->setStartColor($BackgroundColor3);
        $objPHPExcel->getActiveSheet()->getStyle("A" . $linea . ":L" . $linea)->getFont()->setBold(true);
        $objPHPExcel->getActiveSheet()->getStyle("A" . $linea . ":L" . $linea)->getFont()->setColor($FontColor);

        $letra_qb = 'A';
        $objPHPExcel->getActiveSheet()->setCellValue($letra_qb++ . $linea, 'Customer');
        $objPHPExcel->getActiveSheet()->setCellValue($letra_qb++ . $linea, 'Item');
        $objPHPExcel->getActiveSheet()->setCellValue($letra_qb++ . $linea, 'Invoice number');
        $objPHPExcel->getActiveSheet()->setCellValue($letra_qb++ . $linea, 'Amount');
        $objPHPExcel->getActiveSheet()->setCellValue($letra_qb++ . $linea, 'Description');
        $objPHPExcel->getActiveSheet()->setCellValue($letra_qb++ . $linea, 'Price');
        $objPHPExcel->getActiveSheet()->setCellValue($letra_qb++ . $linea, 'Memo');
        $objPHPExcel->getActiveSheet()->setCellValue($letra_qb++ . $linea, 'Transaction date');

        $objPHPExcel->getActiveSheet()->getStyle('J1:L1')->getNumberFormat()->setFormatCode(PHPExcel_Style_NumberFormat::FORMAT_NUMBER_COMMA_SEPARATED1);
        $objPHPExcel->getActiveSheet()->setCellValue('J1', 'Importe Total');
        $objPHPExcel->getActiveSheet()->setCellValue('L1', '=SUM(F2:F100000)');
    #

    # Hoja 2, para el detalle -> Esto con el fin de la solicitud de Alicia, para que el reporte sea mas confiable, donde se agregara si esta o no cancelada, y por cual folio se cancelo, etc.
        $sheetDetalle = new PHPExcel_Worksheet($objPHPExcel, 'DETALLE');
            $objPHPExcel->addSheet($sheetDetalle, 1);
        $objPHPExcel->setActiveSheetIndex(1);

        $objPHPExcel->getActiveSheet()->setCellValue('A1', 'Reporte: '.$_GET['fechaf'].' Hasta '.$_GET['fechat'].' Reporte Generado: '.date('Y-m-d').' '.date('g:i A'));
        $objPHPExcel->getActiveSheet()->setCellValue('E1', 'From: '.date('Y-m-d').' to '.date('Y-m-d'));
        $objPHPExcel->getActiveSheet()->mergeCells('A1:M1');
        $objPHPExcel->getActiveSheet()->mergeCells('I1:M1');

        $objPHPExcel->getActiveSheet()->getStyle('A2:M2')->getFont()->setBold(true);
        $objPHPExcel->getActiveSheet()->getStyle('A2:M2')->getFont()->getColor()->setARGB(PHPExcel_Style_Color::COLOR_RED); 
        $objPHPExcel->getActiveSheet()->freezePane('A4');

        $letra3='N';
        for($i = 'B'; $i!==$letra3; $i++){
            $objPHPExcel->setActiveSheetIndex(1)->getColumnDimension($i)->setAutoSize(TRUE);
        }
        $objPHPExcel->getActiveSheet()->setAutoFilter('A3:M200');
        
        $linea2 = 3;
        $objPHPExcel->getActiveSheet()->getStyle("A1:M1")->getFill()->setFillType( PHPExcel_Style_Fill::FILL_SOLID );
        $objPHPExcel->getActiveSheet()->getStyle("A1:M1")->getFill()->setStartColor($BackgroundColor3);
        $objPHPExcel->getActiveSheet()->getStyle("A1:M1")->getFont()->setBold(true);
        $objPHPExcel->getActiveSheet()->getStyle("A1:M1")->getFont()->setColor($FontColor);

        $objPHPExcel->getActiveSheet()->getStyle("A".$linea2.":M".$linea2)->getFill()->setFillType( PHPExcel_Style_Fill::FILL_SOLID );
        $objPHPExcel->getActiveSheet()->getStyle("A".$linea2.":M".$linea2)->getFill()->setStartColor($BackgroundColor3);
        $objPHPExcel->getActiveSheet()->getStyle("A".$linea2.":M".$linea2)->getFont()->setBold(true);
        $objPHPExcel->getActiveSheet()->getStyle("A".$linea2.":M".$linea2)->getFont()->setColor($FontColor);
        
        $letra_detalle = 'A';
        $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,'Cuenta No.');
        $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,'Cancelada');
        $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,'Refacturada');
        $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,'Folio anterior');
        $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,'Supervisor');
        $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,'Cliente');
        $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,'Aduana');
        $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,'Referencia');
        $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,'Fecha');
        $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,'Por concepto de');
        $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,'Contenido');
        $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . 2,'Importe total');
        $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle . $linea2,'Anticipo');
        $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,'TOTAL');
        if ($usuario == 'xxxx.xxxx@xxxx.com')   $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,'FB');
        
        $objPHPExcel->getActiveSheet()->setCellValue( 'A2','Total de Cuentas' );
        $objPHPExcel->getActiveSheet()->setCellValue( 'B2',$_ENV['cuentas']);
    #

    do {
        $linea++;
        $linea2++;

        if ($row_R1['ca_cancelada'] == 'S') {
        $row_R1['ca_anticipo'] = 0;
        $row_R1['ca_totcta'] = 0;
        }

        # Hoja 1, para QB
            $objPHPExcel->setActiveSheetIndex(0);
            $letra_qb = 'A';
            
            $objPHPExcel->getActiveSheet()->setCellValue($letra_qb++ . $linea, utf8_decode(trim(ucwords(strtolower($row_R1['name'])))));
            $objPHPExcel->getActiveSheet()->setCellValue($letra_qb++ . $linea, 'Storage & Warehouse'); #Se cambio el 03-12-25 por Alicia, porque BI no dejaba subir facturas si estaba 'Storage and Warehouse'
            $objPHPExcel->getActiveSheet()->setCellValue($letra_qb++ . $linea, $row_R1['ca_ccta']);
            $objPHPExcel->getActiveSheet()->setCellValue($letra_qb++ . $linea, $row_R1['ca_totcta']);
                $objPHPExcel->getActiveSheet()->getStyle($letra_qb . $linea)->getNumberFormat()->setFormatCode(PHPExcel_Style_NumberFormat::FORMAT_NUMBER_COMMA_SEPARATED1);
            $objPHPExcel->getActiveSheet()->setCellValue($letra_qb++ . $linea, 'Storage & Warehouse'); #Se cambio el 03-12-25 por Alicia, para igualar el campo de 'Item'
            $objPHPExcel->getActiveSheet()->setCellValue($letra_qb++ . $linea, $row_R1['ca_totcta']);
                $objPHPExcel->getActiveSheet()->getStyle($letra_qb . $linea)->getNumberFormat()->setFormatCode(PHPExcel_Style_NumberFormat::FORMAT_NUMBER_COMMA_SEPARATED1);
            $objPHPExcel->getActiveSheet()->setCellValue($letra_qb++ . $linea, $row_R1['ca_referencia']);
            $objPHPExcel->getActiveSheet()->setCellValue($letra_qb++ . $linea, $row_R1['ca_fecha']);
            if ($usuario == 'xxxx.xxxx@xxxx.com') {
                if (trim($row_R1['ca_fb']) <> '')   $objPHPExcel->getActiveSheet()->setCellValue($letra_qb++ . $linea, 'FB: ' . $row_R1['ca_fb']);
            }
        #

        # Hoja 2, para el detalle -> Esto con el fin de la solicitud de Alicia, para que el reporte sea mas confiable, donde se agregara si esta o no cancelada, y por cual folio se cancelo, etc.
            $objPHPExcel->setActiveSheetIndex(1);
            $letra_detalle = 'A';

            $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,$row_R1['ca_ccta']); 
            $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,$row_R1['ca_cancelada']);
            $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,$row_R1['ca_refacturacion']);
            $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,$row_R1['ano_folio_original']);
            $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,trim(ucwords(strtolower($row_R1['supervisor_nombre']))));
            $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,trim(ucwords(strtolower($row_R1['name'])))); 
            $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,$row_R1['ca_aduana']);
            $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,$row_R1['ca_referencia']);
            $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,$row_R1['ca_fecha']);
            $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,trim(ucwords(strtolower($row_R1['ca_pcd']))));
            
            $objPHPExcel->getActiveSheet()->getStyle($letra_detalle . $linea2 )->getAlignment()->setHorizontal( PHPExcel_Style_Alignment::HORIZONTAL_LEFT );
                $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,trim(ucwords(strtolower($row_R1['ca_contenido']))));
                
            $letra_inicio = $letra_detalle;     $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,$row_R1['ca_anticipo']);
            $letra_totales = $letra_detalle;    $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,$row_R1['ca_totcta']);

                $objPHPExcel->getActiveSheet()->getStyle($letra_inicio . $linea2. ':' . $letra_detalle . $linea2)->getNumberFormat()->setFormatCode(PHPExcel_Style_NumberFormat::FORMAT_NUMBER_COMMA_SEPARATED1);
            if ($usuario == 'xxxx.xxxx@xxxx.com') {
                if (trim($row_R1['ca_fb']) <> '')   $objPHPExcel->getActiveSheet()->setCellValue($letra_detalle++ . $linea2,'FB: '.$row_R1['ca_fb']);
            }
        #

    } while ($row_R1 = mysqli_fetch_assoc($R1));

    $objPHPExcel->setActiveSheetIndex(1);    
        $objPHPExcel->getActiveSheet()->setCellValue($letra_totales . '2', '=SUM('. $letra_totales .'4:'. $letra_totales .'100000)');
        $objPHPExcel->getActiveSheet()->getStyle($letra_totales . '2')->getNumberFormat()->setFormatCode(PHPExcel_Style_NumberFormat::FORMAT_NUMBER_COMMA_SEPARATED1);

    $objPHPExcel->setActiveSheetIndex(0);

    if ($totalRows_R1 > 0) mysqli_free_result($R1);
    if ($totalRows_T1 > 0) mysqli_free_result($T1);

    $objPHPExcel->getActiveSheet()->setTitle('REPORTE');
    $highestColumn = $objPHPExcel->getActiveSheet()->getHighestColumn();
    $highestRow = $objPHPExcel->getActiveSHeet()->getHighestRow();

?>