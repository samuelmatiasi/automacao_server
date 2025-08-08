const { chromium, devices } = require('playwright');
const XLSX = require('xlsx');
const path = require('path');
const fs = require('fs'); // Add this missing import

(async () => {
  const browser = await chromium.launch({
    headless: false
  });
  const context = await browser.newContext({
    ...devices['Desktop Chrome'],
    colorScheme: 'dark'
  });
  const page = await context.newPage();

  const skippedRows = [];
  
  try {
    // Read Excel file
    const excelPath = path.join(__dirname, 'FlutterExcel.xlsx');
    const workbook = XLSX.readFile(excelPath);
    const sheetName = workbook.SheetNames[0]; // Get first sheet
    const worksheet = workbook.Sheets[sheetName];
    const data = XLSX.utils.sheet_to_json(worksheet, { header: 1 }); // Get as array of arrays
    
    console.log('Excel data loaded:', data.length, 'rows');
    
    // Login and navigation (same as before)
    await page.goto('https://www.serverobras.com.br/serverobrasweb/enebras/#');
    await page.getByRole('textbox', { name: 'Usuário' }).click();
    await page.getByRole('textbox', { name: 'Usuário' }).fill('willianf');
    await page.getByRole('textbox', { name: 'Usuário' }).press('Tab');
    await page.getByRole('textbox', { name: 'Senha' }).fill('willian2');
    await page.getByRole('textbox', { name: 'Senha' }).press('Tab');
    await page.getByRole('button', { name: 'Entrar' }).press('Enter');
    await page.getByRole('button', { name: 'Entrar' }).click();
    
    // Wait for navigation after login
    await page.waitForLoadState('networkidle');
    
    await page.getByRole('link', { name: ' Contratações ' }).click();
    await page.getByRole('link', { name: 'Tomada Preços', exact: true }).click();
    
    // Wait for iframe to be present and loaded
    await page.waitForSelector('iframe[name="ServerIframe"]', { timeout: 10000 });
    
    // Get the frame reference
    const frame = page.frameLocator('iframe[name="ServerIframe"]');
    
    // Wait for the search field to be visible and ready
    await frame.locator('#TmdPcBusca').waitFor({ state: 'visible', timeout: 10000 });
    
    await frame.locator('#TmdPcBusca').click();
    await frame.locator('#TmdPcBusca').fill('enebras');
    await frame.locator('#TmdPcBusca').press('Enter');
    await frame.locator('#TmdPcFornecedor').selectOption("2620"); // Skip first empty option
    await frame.locator('#TmdPcFornecedor').press("Tab");   
    await frame.locator('#TmdPcInserirFor').press("Enter");

    // Loop through Excel data (skip header row if exists)
    const startRow = data[0] && typeof data[0][0] === 'string' ? 1 : 0; // Skip header if first cell is string
    
    for (let i = startRow; i < data.length; i++) {
      const row = data[i];
      const rowNumber = i + 1; // Define rowNumber for consistent use
      
      // Skip empty rows
      if (!row || row.length < 5) {
        console.log(`Skipping empty row ${rowNumber}`);
        continue;
      }
      
      const os = row[0]?.toString().trim(); // First column
      var codigo = row[1]; // Second column
      if (codigo == "8.1") codigo = "9.1";
      var descricao = row[2]?.toString().trim().toLowerCase();
      if (descricao == "fixo") descricao = "projetos";// Third column
      if (descricao == "motorista") descricao = "MOTORISTA";// Third column
      if (descricao == "logistica") descricao = "almox";// Third column
      const valor = row[4].toFixed(); // Fifth column (index 4)
      
      if (!os || !codigo || !descricao || !valor) {
        const missingFields = [];
        if (!os) missingFields.push('OS');
        if (!codigo) missingFields.push('Código');
        if (!descricao) missingFields.push('Descrição');
        if (!valor) missingFields.push('Valor');
        
        const reason = `Row ${rowNumber} skipped - Missing data: ${missingFields.join(', ')}`;
        skippedRows.push({ rowNumber, reason, rowData: row });
        console.log(reason);
        continue;
      }

      console.log(`Processing row ${rowNumber}:`, { os, codigo, descricao, valor });
      
      try {        
        // Wait a bit for the search results to load
        await page.waitForTimeout(1000);
        
        // Wait for the obra select to be ready
        await frame.locator('#TmdPcObra').waitFor({ state: 'visible', timeout: 3000 });
        
        // FIXED: Changed from '#TmdPcobra' to '#TmdPcObra' (capital O)
        const optionValues = await frame.locator('#TmdPcObra option').evaluateAll(
          elements => elements.map(el => ({ value: el.value, text: el.textContent?.trim() }))
        );
        console.log('Available obra options:', optionValues);
        
        // Look for option value that contains the OS
        const targetOption = optionValues.find(opt => 
          opt.value.includes(os) || opt.text.includes(os)
        );

        if (targetOption) {
          console.log(`Found option for ${os}:`, targetOption);
          await frame.locator('#TmdPcObra').selectOption(targetOption.value);
          console.log('Option selected successfully');
        } else {
          console.log(`Option containing ${os} not found in:`, optionValues);
         
          // Try to select first non-empty option as fallback
          const nonEmptyOptions = optionValues.filter(opt => opt.value && opt.value.trim() !== '');
          if (nonEmptyOptions.length > 0) {
            console.log(`Using fallback option: ${nonEmptyOptions[0].value}`);
            await frame.locator('#TmdPcObra').selectOption(nonEmptyOptions[0].value);
          } else {
            console.log('No valid options found, skipping this row');
            continue;
          }
        }

        // Wait for obra selection to complete
        await page.waitForTimeout(1000);
        
        // Continue with the rest...
        // Replace the existing insumo selection section with this improved version

        await frame.locator('#TmdPcBuscaInsumo').click();
        await frame.locator('#TmdPcBuscaInsumo').fill(descricao);
        await frame.locator('#TmdPcBuscaInsumo').press('Enter');

        // Wait for insumo search results
        await page.waitForTimeout(1500);

        // Check available insumo options
        const insumoOptions = await frame.locator('#TmdPcInsumo option').evaluateAll(
          elements => elements.map(el => ({ value: el.value, text: el.textContent?.trim() }))
        );

        console.log('\n=== INSUMO OPTIONS DEBUG ===');
        console.log(`Row ${rowNumber} - Descricao: "${descricao}"`);
        console.log(`Total insumo options found: ${insumoOptions.length}`);
        console.log('All available options:');
        insumoOptions.forEach((opt, index) => {
          console.log(`  ${index}: "${opt.text}" (value: "${opt.value}")`);
        });

        if (insumoOptions.length > 1) {
          // Define labor-related keywords (add more as needed)
          const laborKeywords = [
            'EQUIPE', 'MOTORISTA', 'FUNC', 'FUNCIONARIO', 'OPERADOR', 'TECNICO', 
            'ELETRICISTA', 'ENCANADOR', 'PEDREIRO', 'SERVENTE', 'AJUDANTE',
            'SOLDADOR', 'MONTADOR', 'INSTALADOR', 'MANUTENCAO', 'PINTOR',
            'CARPINTEIRO', 'ARMADOR', 'AUXILIAR', 'MESTRE', 'SUPERVISOR', 
            'COORDENADOR', "FABRICAÇÃO", "MONTAGEM", "MANUTENÇÃO", "REPARO", 
            "SERVIÇO", "SERVIÇOS", "SERVICO", "SERVICOS", "PROJETO", "PROJETOS",
            "PROJETISTA", "PROJETISTA", "PROJETISTA", "PROJETISTAS", "MOTORISTAS", "ALMOX"
          ];
          
          // Define material keywords to avoid (these are NOT labor)
          const materialKeywords = [
            'CAIXA', 'CONDULETE', 'BANCO', 'FILTRO', 'CABO', 'FIO',
            'TUBULACAO', 'TUBO', 'CONEXAO', 'VALVULA', 'BOMBA', 'PAINEL',
            'CHAVE', 'DISJUNTOR', 'ADEQUAÇÃO', 'INSTALACAO', 'REFORMA', "BANCO"
          ];
          
          // Filter options to find labor-related ones
          const laborOptions = insumoOptions.filter(opt => {
            const optionText = opt.text.toUpperCase();
            const hasLaborKeyword = laborKeywords.some(keyword => optionText.includes(keyword));
            const hasMaterialKeyword = materialKeywords.some(keyword => optionText.includes(keyword));

            
            // Must have labor keyword and NOT have material keyword
            return hasLaborKeyword && !hasMaterialKeyword && opt.value && opt.value.trim() !== '';
          });
          
          console.log('\n--- LABOR OPTIONS FOUND ---');
          laborOptions.forEach((opt, index) => {
            console.log(`  Labor ${index}: "${opt.text}" (value: "${opt.value}")`);
          });
          
          let selectedOption = null;
          
          
          if (laborOptions.length > 0) {
            // Try to find the best match based on descricao
            
            const bestMatch = laborOptions.find(opt => {
              const optionText = opt.text.toUpperCase();
              const desc = descricao.toUpperCase();
              
              // Check if any word from descricao appears in the option
              const descWords = desc.split(/\s+/).filter(word => word.length > 2);
              return descWords.some(word => optionText.includes(word));
            });
            
            if (bestMatch) {
              selectedOption = bestMatch;
              console.log(`✓ BEST MATCH found: "${bestMatch.text}"`);
            } else {
              // Use first labor option as fallback
              selectedOption = laborOptions[0];
              console.log(`! Using first labor option as fallback: "${laborOptions[0].text}"`);
            }
          } else {
            // No labor options found, try original logic as last resort
            console.log('⚠️ No labor options found, trying original logic...');
            
            const targetInsumo = insumoOptions.find(opt => 
              opt.value.includes(descricao) && opt.value && opt.value.trim() !== ''
            );
            
            if (targetInsumo) {
              selectedOption = targetInsumo;
              console.log(`! Using original match: "${targetInsumo.text}"`);
            } else {
              const nonEmptyInsumo = insumoOptions.filter(opt => opt.value && opt.value.trim() !== '');
              if (nonEmptyInsumo.length > 0) {
                selectedOption = nonEmptyInsumo[0];
                console.log(`! Using first non-empty option: "${nonEmptyInsumo[0].text}"`);
              }
            }
          }
          
          if (selectedOption) {
            console.log(`→ FINAL SELECTION: "${selectedOption.text}"`);
            await frame.locator('#TmdPcInsumo').selectOption(selectedOption.value);
            await frame.locator('#TmdPcInsumo').press("Tab");
            console.log('✓ Option selected successfully');
          } else {
            console.log('✗ No valid option found, skipping this row');
            console.log('=== END DEBUG ===\n');
            continue;
          }
        } else {
          console.log('✗ No insumo options found (length <= 1), skipping this row');
          console.log('=== END DEBUG ===\n');
          continue;
        }

        console.log('=== END DEBUG ===\n');

        await frame.locator('#TmdPcQuant').fill('1');
        await frame.locator('#TmdPcQuant').press("Tab");
 
        // Handle any dialogs
        // Set up a promise to handle potential dialog
        const dialogPromise = page.waitForEvent('dialog', { timeout: 1000 }).then(async (dialog) => {
          console.log(`Dialog appeared with message: ${dialog.message()}`);
          
          if (dialog.message().includes('Quantidade Maior que o Saldo Orçado')) {
            console.log('Accepting quantity dialog');
            await dialog.accept();
            return 'accepted';
          } else {
            console.log('Dialog with different message, dismissing');
            await dialog.dismiss();
            return 'dismissed';
          }
        }).catch(() => {
          console.log('No dialog appeared within timeout');
          return 'none';
        });
       
        await page.locator('iframe[name="ServerIframe"]').contentFrame().locator('#TmdPcCodOrcam').selectOption(codigo.toString());  

        if(i <= 1){
          await page.locator('iframe[name="ServerIframe"]').contentFrame().getByRole('cell', { name: 'RATEIO GERAL Gravar' }).getByRole('textbox').click();
          await page.locator('iframe[name="ServerIframe"]').contentFrame().getByRole('cell', { name: 'RATEIO GERAL Gravar' }).getByRole('textbox').fill(valor.toString());
      
          try {
            await frame.locator('button.Button_Grd:has-text("Gravar")').click();
            console.log('Save button clicked successfully (Method 1)');
          } catch (saveError1) {
            console.log('Method 1 failed, trying Method 2');
          }
        } else {
          await page.locator('iframe[name="ServerIframe"]').contentFrame().getByRole('cell', { name: 'RATEIO GERAL Editar' }).getByRole('textbox').click();
          await page.locator('iframe[name="ServerIframe"]').contentFrame().getByRole('cell', { name: 'RATEIO GERAL Editar' }).getByRole('textbox').fill(valor.toString());
      
          try {
            await frame.locator('button.Button_Grd:has-text("Gravar")').click();
            console.log('Save button clicked successfully (Method 2)');
          } catch (saveError1) {
            console.log('Method 2 failed ');
          }
        }
        
        console.log(`Successfully processed row ${rowNumber}`);
        
        // Add a small delay between iterations to avoid overwhelming the server
        await page.waitForTimeout(2000);
        
      } catch (rowError) {
        const reason = `Row ${rowNumber} skipped - Processing error: ${rowError.message}`;
        skippedRows.push({ rowNumber, reason, rowData: row });
        console.error(reason);
        continue;
      }
    }
    
    console.log('Finished processing all rows');
    
  } catch (error) {
    console.error('Error occurred:', error);
    console.error('Stack trace:', error.stack);
  } finally {
    if (skippedRows.length > 0) {
      const reportPath = path.join(__dirname, 'skipped_rows_report.txt');
      let reportContent = `SKIPPED ROWS REPORT\n`;
      reportContent += `Generated at: ${new Date().toISOString()}\n`;
      reportContent += `Total skipped rows: ${skippedRows.length}\n\n`;
      
      skippedRows.forEach(entry => {
        reportContent += `=== Row ${entry.rowNumber} ===\n`;
        reportContent += `Reason: ${entry.reason}\n`;
        reportContent += `Data: ${JSON.stringify(entry.rowData)}\n\n`;
      });
      
      fs.writeFileSync(reportPath, reportContent);
      console.log(`Skipped rows report generated at: ${reportPath}`);
    } else {
      console.log('No rows were skipped');
    }

  }
})();