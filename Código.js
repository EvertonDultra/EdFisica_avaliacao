//|-------------------------------------------------------------------|
//|VARIÁVEIS GLOBAIS                                      
//|-------------------------------------------------------------------|
//#region
  

  //|-----------------------------------------------------------------|
  //| I. CLASSES MÃES
  //|-----------------------------------------------------------------|
    const Drive  = DriveApp;
    const Forms  = FormApp;
    const Sheets = SpreadsheetApp;
    const Docs   = DocumentApp;
    const GMail  = MailApp; 
    //const Calender = CalendarApp;
    //const Loker    = DataStudioApp;
    //const Slide    = SlidesApp;
    //const Contatos = ContactsApp;

 
  //|-----------------------------------------------------------------|
  //| II. DRIVE - Pasta
  //|-----------------------------------------------------------------|
    const idPasta = '19m8kdKmmm-S9qjc-mP8834F_vCX6cH06';
    const pasta   = Drive.getFolderById(idPasta);

    const idPastaArquivoTeste = '1qH6___0Q27a4vBRjX_JrAneSB2uB6LgM';
    const pastaDestino        = Drive.getFolderById(idPastaArquivoTeste);
  //|-----------------------------------------------------------------|
  //| III. FORMS  
  //|-----------------------------------------------------------------|
    const idForms = '1lIIUDFnMsgfMFmm-O7NAoAwWmCIOcJFXDqjphhrvNlY';

  //|-----------------------------------------------------------------|
  //| IV. PLANILHA 1 - RESPOSTAS FORMS
  //|-----------------------------------------------------------------|  
    const idPlanRespostas = '1WnIAUcafZL49POFYscm5h85H_2bgYP0SRMkWQeUqDv4';
    const planRespostas   = Sheets.openById(idPlanRespostas);
    
    //| ABA 1
    const nomeAbaRespostas  = 'Respostas ao formulário 1';
    const abaRespostas      = planRespostas.getSheetByName(nomeAbaRespostas);

  //|-----------------------------------------------------------------|
  //| V. PLANILHA 2 - TEMPLATE
  //|-----------------------------------------------------------------|
    const idPlanTemplate   = '1Q0OngYDVFxk8J0yvO0sczBpm79BCZ9z4od0PzsEefY0';
    const planTemplate = Sheets.openById(idPlanTemplate);
    
    //| ABA 1 - recebe as repostas do formulário para alimentar o template
    const nomeAbaTemplate1 = 'TemplateResponses';
    const abaTemplate1      = planTemplate.getSheetByName(nomeAbaTemplate1);

    //| ABA 2 - Template para ser preenchido e gerar o PDF
    const nomeAbaTemplate2 = 'Template1';
    const abaTemplate2      = planTemplate.getSheetByName(nomeAbaTemplate2);

  //|-----------------------------------------------------------------|
  //| VI. DOCS - TEMPLATE
  //|-----------------------------------------------------------------| 
    const idDocsTemplate  = '1UYGJHcxTvtxnhSxQP_XiczjSBdFOx2uis4sl_X5PoJI'; 
    const docsTamplate     = Docs.openById(idDocsTemplate);
  
 //#endregion

//|-----------------------------------------------------------------|
//|RESPOSTAS DO FORMS
//|-----------------------------------------------------------------|
//#region
  

    //ordem decrescente para respostas
    abaRespostas.sort(1,false);
    
    // intervalo da linha de respostas
    const idLinInicio    = 2; // iniciar após TÍTULO
    const idColumnInicio = 1;
    const numLins        = 1;
    const numColumns     = abaRespostas.getLastColumn();

    // Copiando toda linha com as respostas
    const  fromsRespostas  = abaRespostas.getRange(idLinInicio,idColumnInicio,numLins,numColumns).getValues()[0];
    
    // Objeto com respostas
    var respostas ={
      carimbo : Utilities.formatDate( fromsRespostas[0],Session.getScriptTimeZone(),'dd/MM/yyyy'), //'yyyy.MM.dd'
      email   : fromsRespostas[1],
      nome    : fromsRespostas[2]
    }
    // opção para caso método não seja inserido direto no objeto.
    //const carimboDataFormatada = Utilities.formatDate( respostas.carimbo,Session.getScriptTimeZone(),'yyyy.MM.dd');

    
    function Teste (){

      //|-----------------------------------------------------------------|
      //| DOCS
      //|-----------------------------------------------------------------|

        //copia da docs
        //|-----------------------------------------------------------------|
        
          var folderIdDestino = idPastaArquivoTeste; 

          var idFileCopyDocs = idDocsTemplate ;
          var nameCopyDocs   =  respostas.nome + "_Docs cópia teste";
          var copyDocs       = CopyFile(idFileCopyDocs, folderIdDestino, nameCopyDocs );
        
        //envio de dados para docs
        //|-----------------------------------------------------------------|
          var  dadosEnvioDocs = {
          string0  : Utilities.formatDate( fromsRespostas[0],Session.getScriptTimeZone(),'dd/MM/yyyy'), //'yyyy.MM.dd'
          string1  : fromsRespostas[1],
          string2  : fromsRespostas[2]}

          var docsPreenchido = EnvioDadosDocs(copyDocs, dadosEnvioDocs);

        //| Criação de PDF do docs
        //|-----------------------------------------------------------------|
          var idFolderDestinoDocs = idPastaArquivoTeste; ;
          var idDocs              = copyDocs ;  
          var fileNameDocs        = respostas.nome + "_Docs_cópia_teste";
          var docsPDF             = PdfDocs(idFolderDestinoDocs, idDocs,fileNameDocs );

      //|-----------------------------------------------------------------|
      //| SHEETS
      //|-----------------------------------------------------------------|

        //copia da planilha
        //|-----------------------------------------------------------------|
        
          var folderIdDestino = idPastaArquivoTeste; 

          var idFileCopyPlan      = idPlanTemplate;
          var nameCopyPlan        =  respostas.nome + "_Planilha cópia teste";
          var planCopy  = CopyFile(idFileCopyPlan, folderIdDestino, nameCopyPlan );

        //envio de dados 
        //|-----------------------------------------------------------------|
          var dadosEnvio          =   fromsRespostas;
          var spreadsheetIdEnvio  =   planCopy;
          var sheetNameEnvio      =   [nomeAbaTemplate1];
          var idLinInicioEnvio    =   2;
          var idColumnInicioEnvio =   1;

          var planpreenchida = EnvioDadosSheet(dadosEnvio,spreadsheetIdEnvio, sheetNameEnvio, idLinInicioEnvio , idColumnInicioEnvio);

        //| Criação de PDF
        //|-----------------------------------------------------------------|
          var fileNameSheets  = [nameCopyPlan + ".pdf"];
          var sheetNames      = [nomeAbaTemplate1];
          var anexos = PdfsSheets(folderIdDestino, planpreenchida, sheetNames, fileNameSheets);
      
      //|-----------------------------------------------------------------|
      // Enviando E-mail
      //|-----------------------------------------------------------------|
        // Adcionando pdf do docs no array
          anexos.push(docsPDF);
        
        var urlEditForms = e.response.getEditResponseUrl();
        var destinatario = respostas.email;
        var assunto = nameCopyPlan ;
        var texto = 
          ` 
            Olá, <strong>${respostas.nome}</strong>!<br><br> 

            Espero encontra-lhes bem.<br><br>

            Caso necessário, edite sua resposta: <a href="${urlEditForms} ">Editar</a><br><br>
          `
        ;  
      
        EnviarEmail(destinatario, assunto, texto, anexos )
      
      //|-----------------------------------------------------------------|
      //deletando arquivos temporário
      //|-----------------------------------------------------------------|
        const idFileApagar = [copyDocs, planpreenchida];
        DeleteFile(idFileApagar)

    }

  //#endregion


//|-------------------------------------------------------------------|//|-------------------------------------------------------------------|
//|-------------------------------------------------------------------|//|-------------------------------------------------------------------|

//|-------------------------------------------------------------------|
//|FUNÇÕES GATILHO DE ACIONAMENTO COM ENVIO DO FORMS
//|-------------------------------------------------------------------|
  function Gatilho(e) {
    //|-------------------------------------------------------------------|
    //|I. LOCK SERVICE (Gerenciamento de Bloqueio)                                                      
    //|-------------------------------------------------------------------|
      var lock = LockService.getScriptLock();
      var maxtime = 120000;   // 120.000 milisseg, 120 seg de timeout para aguardar o lock
      lock.waitLock(maxtime); // Tenta adquirir o lock; se falhar, lança exceção de espera (timeout)
      
    //|-------------------------------------------------------------------|
    //|II. TRY                                                
    //|-------------------------------------------------------------------|
      try {

        //|-----------------------------------------------------------------|
        //| DOCS
        //|-----------------------------------------------------------------|

          //copia da docs
          //|-----------------------------------------------------------------|
          
            var folderIdDestino = idPastaArquivoTeste; 

            var idFileCopyDocs = idDocsTemplate ;
            var nameCopyDocs   =  respostas.nome + "_Docs cópia teste"; 
            var copyDocs       = CopyFile(idFileCopyDocs, folderIdDestino, nameCopyDocs );
          
          //envio de dados para docs
          //|-----------------------------------------------------------------|
            var  dadosEnvioDocs = {
            string0  : Utilities.formatDate( fromsRespostas[0],Session.getScriptTimeZone(),'dd/MM/yyyy'), //'yyyy.MM.dd'
            string1  : fromsRespostas[1],
            string2  : fromsRespostas[2]}

            var docsPreenchido = EnvioDadosDocs(copyDocs, dadosEnvioDocs);

          //| Criação de PDF do docs
          //|-----------------------------------------------------------------|
            var idFolderDestinoDocs = idPastaArquivoTeste; ;
            var idDocs              = copyDocs ;  
            var fileNameDocs        = respostas.nome + "_Docs_cópia_teste";
            var docsPDF             = PdfDocs(idFolderDestinoDocs, idDocs,fileNameDocs );

        //|-----------------------------------------------------------------|
        //| SHEETS
        //|-----------------------------------------------------------------|

          //copia da planilha
          //|-----------------------------------------------------------------|
          
            var folderIdDestino = idPastaArquivoTeste; 

            var idFileCopyPlan  = idPlanTemplate;
            var nameCopyPlan    =  respostas.nome + "_Planilha cópia teste";
            var planCopy        = CopyFile(idFileCopyPlan, folderIdDestino, nameCopyPlan );

          //envio de dados 
          //|-----------------------------------------------------------------|
            var dadosEnvio          =   fromsRespostas;
            var spreadsheetIdEnvio  =   planCopy;
            var sheetNameEnvio      =   [nomeAbaTemplate1];
            var idLinInicioEnvio    =   2;
            var idColumnInicioEnvio =   1;

            var planpreenchida = EnvioDadosSheet(dadosEnvio,spreadsheetIdEnvio, sheetNameEnvio, idLinInicioEnvio , idColumnInicioEnvio);

          //| Criação de PDF
          //|-----------------------------------------------------------------|
            var fileNameSheets  = [nameCopyPlan];
            var sheetNames      = [nomeAbaTemplate1];
            var anexos = PdfsSheets(folderIdDestino, planpreenchida, sheetNames, fileNameSheets);
        
        //|-----------------------------------------------------------------|
        // Enviando E-mail
        //|-----------------------------------------------------------------|
          // Adcionando pdf do docs no array
            anexos.push(docsPDF);
          
          var urlEditForms = e.response.getEditResponseUrl();
          var destinatario = respostas.email;
          var assunto = nameCopyPlan ;
          var texto = 
            ` 
              Olá, <strong>${respostas.nome}</strong>!<br><br> 

              Espero encontra-lhes bem.<br><br>

              Caso seja necessário editar sua resposta, clique em  <a href="${urlEditForms} "> EDITAR</a> <br><br>
            `
          ;  
        
          EnviarEmail(destinatario, assunto, texto, anexos )
        
        //|-----------------------------------------------------------------|
        //deletando arquivos temporário
        //|-----------------------------------------------------------------|
          const idFileApagar = [copyDocs, planpreenchida];
          DeleteFile(idFileApagar)
      }

    //|-------------------------------------------------------------------|
    //|III.CATCH (Tratamento de Erros)                                                     
    //|-------------------------------------------------------------------|
      catch (error) {
        console.error('Erro na função Gatilho - ' + error.toString());
        console.error('Detalhes do erro: ' + error.stack); // Para debug completo

        // Opcional: Enviar e-mail de alerta para administrador
        MailApp.sendEmail('dev@evertondultra.com.br', 'Erro no Script', 'Detalhes: ' + error.toString());
      } 

    //|-------------------------------------------------------------------|
    //|IV. FINALLY (Finalizar)                                                   
    //|-------------------------------------------------------------------|
      finally {
        //|-------------------------------------------------------------------|
        //|VI. RELEASELOCK (libera o LOCK SERVICE, mesmo em caso de erro)
        //|-------------------------------------------------------------------|
          lock.releaseLock();
          console.log('LOCK SERVICE liberado com sucesso.');
      }
  }

//|-------------------------------------------------------------------|//|-------------------------------------------------------------------|
//|-------------------------------------------------------------------|//|-------------------------------------------------------------------|

//|-------------------------------------------------------------------|
//|FUNÇÃO PARA CRIAR CÓPIA DE ARQUIVO EM PASTA NO DRIVE
//|-------------------------------------------------------------------|
  function CopyFile(idFileCopy, folderIdDestino, nameCopy) {
    /*
     * Cria uma cópia de um arquivo e retorna o ID da nova cópia.
     * * @param {string} idFile - O ID do arquivo que será copiado.
     * @param {string} folderIdDestino - O ID da pasta onde a cópia será salva.
     * @param {string} novoNome - O nome que o novo arquivo receberá.
     * @return {string} O ID do arquivo recém-criado.
    */

    try {
      // Força cálculo de fórmulas na planilha template
      SpreadsheetApp.flush(); // ATUALIZAR TODOS OS CÁLCULOS

      // 1. Acessa o arquivo original e a pasta de destino
      const arquivoOriginal = DriveApp.getFileById(idFileCopy);
      const pastaAlvo = DriveApp.getFolderById(folderIdDestino); 

      // 2. Cria a cópia diretamente na pasta de destino com o novo nome
      const copia = arquivoOriginal.makeCopy(nameCopy, pastaAlvo); 

      // 3. Log de sucesso 
      Logger.log('Cópia criada com sucesso! Novo ID: ' + copia.getId());
      
      // 4. retorno do ID
      return copia.getId();

    } catch (error) {
      // Tratamento de erro seguindo o padrão do seu modelo [cite: 133, 134]
      console.error('Erro ao copiar arquivo: ' + error.toString());
      console.error('Detalhes: ' + error.stack);
      throw new Error('Falha na cópia do arquivo: ' + error.message);
    }
  }

//|-------------------------------------------------------------------|
//|FUNÇÕES PRA DOCS
//|-------------------------------------------------------------------|
  function EnvioDadosDocs(docId, dados) {

    /*
      O objeto deve seguir esse padrão:
        // intervalo da linha de respostas
        const idLinInicio    = 2; // iniciar após TÍTULO
        const idColumnInicio = 1;
        const numLins        = 1;
        const numColumns     = abaRespostas.getLastColumn();

        const  fromsRespostas  = abaRespostas.getRange(idLinInicio,idColumnInicio,numLins,numColumns).getValues()[0];
       
        var dadosResponses = {
				string0  : fromsRespostas[0 ],
				string1  : fromsRespostas[1]}
      
      o nomes no docs a ser substituidos deve seguir esse padrão:
      {{string0}}, {{string1}}, {{string2}}
    */
   
    // dados deve ser o objeto contendo os dados a ser enviado para o docs

    try {
      const doc = DocumentApp.openById(docId);
      const body = doc.getBody();

        //| Pausa para garantir salvamento antes do PDF
          //Utilities.sleep(400);  //  (500ms)
      
      // Itera sobre as chaves do objeto de forma flexível, independentemente do tamanho
      for (let key in dados) {
        if (dados.hasOwnProperty(key)) {
          const placeholder = '{{' + key + '}}'; // key = nome do item do objeto =  string0
          const valor = dados[key] || ''; // Usa string vazia se o valor for undefined/null
          body.replaceText(placeholder, valor);
        }
      }

      return doc.getUrl(); // Retorna a URL do documento atualizado para referência
    } 
    catch (error) {
      console.error('Erro ao preencher o documento: ' + error.toString());
      return null; // Ou lance o erro conforme necessário
    }
  }

  function PdfDocs(folderId, docId, fileName) { 
    /*
    
    */
    try {
      // 2. Configurações e Variáveis
      const folder = DriveApp.getFolderById(folderId); 
      
      var doc = DocumentApp.openById(docId);

        doc.saveAndClose();

        doc = DocumentApp.openById(docId);
      
      // URL de exportação utilizando o endpoint de exportação direta
      const fileUrl = 'https://docs.google.com/document/d/' + docId + '/export?';
      
      // Configurações de exportação
      const exportOptions = {
        exportFormat: 'pdf',
        format: 'pdf',
        size: 'A4',
        portrait: true,
        scale: 4, 
        top_margin: 0.75,
        bottom_margin: 0.75,
        left_margin: 0.75,
        right_margin: 0.75 
      };

      // Monta a string de parâmetros da URL de forma dinâmica
      let params = [];
      for (const key in exportOptions) {
        if (exportOptions.hasOwnProperty(key)) {
          params.push(key + '=' + exportOptions[key]);
        }
      }
      const fullUrl = fileUrl + params.join('&'); 

      // 3. Obter Token de Acesso para autorização
      const token = ScriptApp.getOAuthToken(); 
      
      // 4. Configuração da Requisição
      const requestOptions = {
        headers: {
          'Authorization': 'Bearer ' + token
        },
        method: 'get',
        muteHttpExceptions: true 
      };

      // 5. Executar o Fetch para obter o PDF
      Logger.log('Fazendo requisição para a exportação do Docs...'); 
      const response = UrlFetchApp.fetch(fullUrl, requestOptions); 

      // 6. Tratar a Resposta e Gerar o Blob
      if (response.getResponseCode() !== 200) {
        Logger.log('Erro ao exportar o Docs. Código: ' + response.getResponseCode()); 
        Logger.log('Conteúdo do erro: ' + response.getContentText());
        throw new Error('Falha ao gerar o PDF. Verifique se o ID do documento é válido e se a pausa foi suficiente.'); 
      }

      // Define o nome do arquivo e a extensão .pdf
      const pdfBlob = response.getBlob().setName(fileName + '.pdf'); 

      // 7. Salvar o PDF na pasta do Drive
      const newFile = folder.createFile(pdfBlob); 
      Logger.log('PDF salvo com sucesso: ' + fileName + '.pdf (ID: ' + newFile.getId() + ')'); 

      
      // Retornar o Blob para uso em outras funções (como envio de e-mail)
      return pdfBlob; 

    } 
    catch (error) {
      Logger.log('Erro na função PdfDocs: ' + error.toString()); 
      throw error; 
    }
  } 

//|-------------------------------------------------------------------|
//|FUNÇÕES PARA PLANILHAS
//|-------------------------------------------------------------------|
  function EnvioDadosSheet(dadosEnvio , spreadsheetIdEnvio, sheetNameEnvio, idLinInicioEnvio, idColumnInicioEnvio) {
    try {
      /*
        var dadosEnvio          =   fromsRespostas;
        var spreadsheetIdEnvio  =   planCopy;
        var sheetNameEnvio      =   [nomeAbaTemplate1];
        var idLinInicioEnvio    =   2;
        var idColumnInicioEnvio =   1;

        var planpreenchida = EnvioDadosSheet(dadosEnvio ,spreadsheetIdEnvio, sheetNameEnvio, idLinInicioEnvio, idColumnInicioEnvio);
      */
        
      // Força cálculo de fórmulas na planilha template
      SpreadsheetApp.flush(); // ATUALIZAR TODOS OS CÁLCULOS

      // Validações básicas de entrada
      if (!dadosEnvio  || !Array.isArray(dadosEnvio) || dadosEnvio.length === 0) {
        throw new Error('O parâmetro "dados" deve ser um array não vazio.');
      }
      if (!spreadsheetIdEnvio) {
        throw new Error('O ID da planilha de destino é obrigatório.');
      }
      if (!sheetNameEnvio ) {
        throw new Error('O nome da aba de destino é obrigatório.');
      }
      if (!idLinInicioEnvio || !idColumnInicioEnvio) {
        throw new Error('Os parâmetros de linha e coluna de início são obrigatórios.');
      }

      const planilha = SpreadsheetApp.openById(spreadsheetIdEnvio);
      const AbaDestino = planilha.getSheetByName(sheetNameEnvio);
      
      if (!AbaDestino) {
        throw new Error(`A aba "$sheetNameEnvio }" não foi encontrada na planilha.`);
      }

      let numRows = dadosEnvio .length; // Número de linhas = comprimento do array
      
      let valoresVerticais = dadosEnvio.map(function(valor) {
        return [valor]; // Cada item vira uma "linha" com 1 coluna
      });

      // Força cálculo de fórmulas na planilha template
      SpreadsheetApp.flush(); // ATUALIZAR TODOS OS CÁLCULOS
      
      AbaDestino.getRange(idLinInicioEnvio, idColumnInicioEnvio, numRows, 1).setValues(valoresVerticais); // Insere na coluna especificada, a partir da linha e coluna informadas

      // Log de sucesso (opcional, para depuração)
      console.log(`Dados inseridos com sucesso na aba "${sheetNameEnvio }" a partir da linha ${idLinInicioEnvio}, coluna ${idColumnInicioEnvio}. Total de linhas: ${numRows}`);

      
      // RETORNO: Retorna o ID da planilha processada
      return spreadsheetIdEnvio;

    } 
    catch (error) {
      // Log do erro para depuração
      console.error('Erro ao enviar dados para a planilha:', error.toString());
      
      // Opcional: Enviar email de erro ou tratar de outra forma
      // MailApp.sendEmail('seu-email@exemplo.com', 'Erro no EnvioDadosSheet', error.toString());
      
      // Re-lança o erro para que o chamador possa tratá-lo, se necessário
      throw error;
    }
  }

  function PdfsSheets(folderId, spreadsheetId, sheetNames, pdfFileNames) {
    // Força cálculo de fórmulas na planilha template
      SpreadsheetApp.flush(); // ATUALIZAR TODOS OS CÁLCULOS
    
    // 1. Validar e preparar dados
    if (sheetNames.length !== pdfFileNames.length) {
      Logger.log("ERRO: Os arrays de nomes de abas e nomes de PDFs devem ter o mesmo tamanho.");
      return [];
    }

    // Tratamento de erros para inicialização (Garantir que os IDs sejam válidos)
    try {
      // Apenas testando o acesso, as variáveis internas serão inicializadas no loop ou globalmente.
      SpreadsheetApp.openById(spreadsheetId);
      DriveApp.getFolderById(folderId);
    } catch (e) {
      Logger.log(`ERRO de inicialização (IDs/Permissões?): ${e.toString()}`);
      return [];
    }

    // Array que irá armazenar os Blobs dos PDFs gerados
    const pdfBlobs = [];

    //token: Esta função obtém o token de autorização (OAuth Token) do usuário (você) que está executando o script .
    const token = ScriptApp.getOAuthToken();

    // 2. Configurações de exportação padrão (URL Parameters)
    // Parâmetros aprimorados, incluindo controle de alinhamento, área de impressão e cabeçalhos congelados.
    const EXPORT_SETTINGS = 
      'format=pdf' +                      // Formato do arquivo
      '&size=A4' +                        // Tamanho do papel (A4)
      '&portrait=true' +                  // Orientação (Vertical)
      '&fitw=true' +                      // Ajustar à largura (fit-to-width) - Essencial para layout
      '&top_margin=0.5' +                 // Margens superiores (em polegadas)
      '&bottom_margin=0.5' +
      '&left_margin=0.5' +
      '&right_margin=0.5' +
      '&gridlines=false' +                // Ocultar linhas de grade
      '&printtitle=false' +               // Ocultar título da planilha
      '&pagenumbers=false' +              // Ocultar números de página
      '&sheetnames=false' +               // Ocultar nomes das abas
      '&fzr=false' +                      // Não repetir linhas congeladas (FreeZe Rows)
      '&fzc=false' +                      // Adicionado: Não repetir colunas congeladas (FreeZe Columns)
      '&printarea=all' +                  // Adicionado: Define a área de impressão como toda a folha
      '&vertical_alignment=TOP' +         // Adicionado: Alinhamento vertical
      '&horizontal_alignment=CENTER' +    // Adicionado: Alinhamento horizontal
      '&top_left_page_info=false';        // Adicionado: Oculta a informação de página no canto superior esquerdo

    Logger.log(`Iniciando exportação de ${sheetNames.length} abas...`);

    // 3. Iterar sobre as abas
    for (let i = 0; i < sheetNames.length; i++) {
      const sheetName = sheetNames[i];
      const pdfName = pdfFileNames[i];
      
      // Abrir a planilha e obter a aba dentro do loop para maior robustez
      const ss = SpreadsheetApp.openById(spreadsheetId);
      const sheet = ss.getSheetByName(sheetName);

      if (!sheet) {
        Logger.log(`Aba não encontrada: ${sheetName}. Pulando.`);
        continue;
      }

      const sheetGid = sheet.getSheetId();
      
      // 4. Construir a URL de exportação para a aba específica
      // O parâmetro 'gid' (ID da aba) é adicionado aqui para garantir o isolamento.
      const exportUrl = `https://docs.google.com/spreadsheets/d/${spreadsheetId}/export?` + 
                        `${EXPORT_SETTINGS}&gid=${sheetGid}`;

      // 5. Fazer a chamada HTTP para gerar o PDF
      try {
        /*1. UrlFetchApp: 
            a.serviço do Google Apps Script que permite que o seu código faça solicitações HTTP externas
          2. fetch(): 
            a. É o método que envia a requisição HTTP para essa URL
            b. exportUrl - O Destino, URL que construímos no passo anterior.
            c.headers: { 'Authorization': 'Bearer ' + token }
              i) 'Authorization':  É o nome do campo dentro do cabeçalho da requisição HTTP
              ii) 'Bearer '+ token: Significa: "Eu sou o portador (Bearer) deste token 
          3. muteHttpExceptions: true
            a. você está dizendo ao Apps Script: "Não lance uma exceção (não pare o script) 
               mesmo se o servidor retornar um código de erro.
        */
        const response = UrlFetchApp.fetch(exportUrl, {
          headers: {
            'Authorization': 'Bearer ' + token
          },
          muteHttpExceptions: true
        });

        // O blob é o conteúdo binário do arquivo PDF
        const blob = response.getBlob().setName(pdfName + '.pdf');

        // 6. Salvar o PDF na pasta do Drive (Mantendo o requisito de salvar no Drive)
          const folder = DriveApp.getFolderById(folderId);
          folder.createFile(blob); //Criando pdf 
          
          // .push: Adicionar o Blob gerado ao array de retorno
          pdfBlobs.push(blob);
          
          Logger.log(`PDF gerado com sucesso e adicionado aos anexos: ${pdfName}`);
          Logger.log(`Id do PDF: ${spreadsheetId}`);

      } 
      catch (erro) {
        Logger.log(`Erro ao gerar PDF para a aba ${sheetName}: ${erro.toString()}`);
      }
    }
    
    Logger.log(`Exportação finalizada. Total de Blobs de PDF gerados: ${pdfBlobs.length}`);
    
    return pdfBlobs; // Retorna o array de Blobs, conforme solicitado.
  }

//|-------------------------------------------------------------------|
//|FUNÇÃO PARA ENVIO DE EMAIL
//|-------------------------------------------------------------------|
  function EnviarEmail(destinatario, assunto, textoHTML, anexos) {
    /* 
      Para enviar email sem anexos,o último parâmetro é um array vazia
        Ex.: EnviarEmail(destinatarioTeste, assuntoTeste, corpoHtmlTeste, []);
    */

    const textoEanexos = {
      htmlBody: textoHTML,              // Define o corpo do email como HTML
      attachments: anexos || [],        // Garante que seja um Array, mesmo que vazio
      name: 'Everton Dultra da Costa' // Opcional: nome que aparece como remetente
    };
    
    try {
      // Usamos 'null' pois o conteúdo está no 'htmlBody' das opções.
      GmailApp.sendEmail(destinatario, assunto, null,textoEanexos);
      Logger.log(`Email enviado com sucesso para: ${destinatario}`);
    } 
    catch (erro) {
      console.error(`ERRO ao enviar email para ${destinatario}: ${erro.toString()}`);
      console.error('Detalhes do erro: ' + erro.stack); // Para debug completo
      MailApp.sendEmail('adm@gmail.com', 'ERRO ao enviar email para '+ destinatario, 'Detalhes: ' + erro.toString());
    }
  }
  
//|-------------------------------------------------------------------|
//|FUNÇÃO PARA APAGAR ARQUIVO
//|-------------------------------------------------------------------|
  function DeleteFile(idFile) {
    /** o que faz
     * Apaga (move para a lixeira) um ou mais arquivos do Google Drive.
     * @param {Array<string>} idsArquivos - Array contendo os IDs dos arquivos a serem removidos.
    */

    /** como usar 
      const arquivosParaLimpar = ['ID_DOC_COPIA', 'ID_PDF_GERADO'];
      apagarArquivosDrive(arquivosParaLimpar);
    */

    // Validação simples para garantir que recebemos um array
    if (!Array.isArray(idFile) || idFile.length === 0) {
      Logger.log("Aviso: Nenhum ID de arquivo fornecido para exclusão.");
      return;
    }

    Logger.log(`Iniciando processo de exclusão de ${idFile.length} arquivo(s)...`);

    idFile.forEach(
      function(id) {
        try {
          // Acessa o arquivo pelo ID e move para a lixeira
          const arquivo = Drive.getFileById(id); // Utilizando a constante global Drive definida no seu código 
          arquivo.setTrashed(true);
          
          Logger.log(`Arquivo removido com sucesso: ${id}`);
        } 
        catch (erro) {
          // Tratamento de erro individual para não interromper a exclusão dos demais arquivos no array
          console.error(`ERRO ao tentar apagar o arquivo ID ${id}: ${erro.toString()}`);
          console.error('Detalhes do erro: ' + erro.stack);
        }
      }
    );

    Logger.log("Processo de limpeza concluído.");
  }

//|-------------------------------------------------------------------|//|-------------------------------------------------------------------|
//|-------------------------------------------------------------------|//|-------------------------------------------------------------------|

//|-------------------------------------------------------------------|
//|FUNÇÕES 
//|-------------------------------------------------------------------|
  function Orquestrador() {
    // --- 1. CONFIGURAÇÕES DA PLANILHA/DRIVE ---
    
    // O ID da pasta no Google Drive onde os PDFs serão salvos
    // Ex: '1A_bCdEfGhIjKlMnOpQrStUvWxYz'
    const ID_DA_PASTA = 'ID_DA_SUA_PASTA_AQUI'; 
    
    // O ID da Planilha Google (Spreadsheet)
    // É a parte da URL entre /d/ e /edit
    const ID_DA_PLANILHA = 'ID_DA_SUA_PLANILHA_AQUI'; 

    // Array com os NOMES EXATOS das abas que você deseja exportar.
    const NOMES_DAS_ABAS = [
      'Relatório Mensal', 
      'Gráficos Detalhados', 
      'Capa do Documento'
    ];

    // Array com os NOMES que você deseja dar aos arquivos PDF resultantes.
    // Deve haver uma correspondência 1:1 com os NOMES_DAS_ABAS.
    const NOMES_DOS_ARQUIVOS = [
      'Relatorio_Outubro_2025', 
      'Dados_Visuais', 
      'PDF_Capa'
    ];
    
    // --- 2. CONFIGURAÇÕES DO EMAIL ---
    
    // O endereço de e-mail do destinatário
    const DESTINATARIO = 'seu.email@exemplo.com'; 
    
    // O assunto do e-mail
    const ASSUNTO = 'Relatórios Gerados Automaticamente - Outubro/2025';
    
    // O corpo do e-mail formatado em HTML.
    const CORPO_EMAIL_HTML = 
    `
      <p style="font-family: Arial;">Olá,</p>
      <p style="font-family: Arial;">Em anexo, você encontra os seguintes relatórios em formato PDF:</p>
      <ul style="font-family: Arial;">
        <li>${NOMES_DOS_ARQUIVOS[0]}</li>
        <li>${NOMES_DOS_ARQUIVOS[1]}</li>
        <li>${NOMES_DOS_ARQUIVOS[2]}</li>
      </ul>
      <p style="font-family: Arial; color: #153C7D;">Atenciosamente,<br>Seu Sistema de Automação</p>
    `;

    // --- EXECUÇÃO DO PROCESSO ---

    Logger.log("Iniciando o processo de geração e envio de PDFs...");

    // 1. GERAÇÃO: Chama a função principal. Ela retorna um array de Blobs (arquivos PDF).
    const blobsDosPdfsGerados = GerarPdfsDeAbas(ID_DA_PASTA,ID_DA_PLANILHA, NOMES_DAS_ABAS, NOMES_DOS_ARQUIVOS );

    // 2. ENVIO: Se arquivos foram gerados, chama a função para enviar o e-mail diretamente.
    if (blobsDosPdfsGerados.length > 0) {
      // A função enviarEmailGenerico aceita os blobs diretamente como anexos
      Logger.log("Anexos prontos. Enviando e-mail...");
      EnviarEmail(DESTINATARIO, ASSUNTO, CORPO_EMAIL_HTML, blobsDosPdfsGerados); // Passa o array de Blobs como anexos
      
    } else {
      Logger.log("Nenhum PDF foi gerado. O envio de e-mail foi ignorado.");
    }
    
    Logger.log("Processo concluído!");
  }
  
  function CriarFolder() {
  }
//|-------------------------------------------------------------------|
//|FUNÇÕES PARA COPIAR
//|-------------------------------------------------------------------|
  function ModeloLock() {
    //|-------------------------------------------------------------------|
    //|I. LOCK SERVICE (Gerenciamento de Bloqueio)                                                      
    //|-------------------------------------------------------------------|
      var lock = LockService.getScriptLock();
      var maxtime = 120000;   // 120.000 milisseg, 120 seg de timeout para aguardar o lock
      lock.waitLock(maxtime); // Tenta adquirir o lock; se falhar, lança exceção de espera (timeout)
      
    //|-------------------------------------------------------------------|
    //|II. TRY                                                
    //|-------------------------------------------------------------------|
      try {

      }

    //|-------------------------------------------------------------------|
    //|III.CATCH (Tratamento de Erros)                                                     
    //|-------------------------------------------------------------------|
      catch (error) {
        console.error('Erro na função XXXXX - ' + error.toString());
        console.error('Detalhes do erro: ' + error.stack); // Para debug completo

        // Opcional: Enviar e-mail de alerta para administrador
        MailApp.sendEmail('destinatário@gmail.com', 'Erro no Script', 'Detalhes: ' + error.toString());
      } 

    //|-------------------------------------------------------------------|
    //|IV. FINALLY (Finalizar)                                                   
    //|-------------------------------------------------------------------|
      finally {
        //|-------------------------------------------------------------------|
        //|VI. RELEASELOCK (libera o LOCK SERVICE, mesmo em caso de erro)
        //|-------------------------------------------------------------------|
          lock.releaseLock();
          console.log('LOCK SERVICE liberado com sucesso.');
      }
  }

  function ModeloTry() {
    //|-------------------------------------------------------------------|
    //|I. TRY                                                
    //|-------------------------------------------------------------------|
      try {
          //criação do código
      }

    //|-------------------------------------------------------------------|
    //|II.CATCH (Tratamento de Erros)                                                     
    //|-------------------------------------------------------------------|
      catch (error) {
        console.error('Erro na função XXXXX - ' + error.toString());
        console.error('Detalhes do erro: ' + error.stack); // Para debug completo

        // Opcional: Enviar e-mail de alerta para administrador
        MailApp.sendEmail('destinatário@gmail.com', 'Erro no Script', 'Detalhes: ' + error.toString());
      } 
  }
   











