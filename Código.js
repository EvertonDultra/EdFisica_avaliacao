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
    //const Docs   = DocumentApp;
    //const GMail  = MailApp; 

  //|-----------------------------------------------------------------|
  //| II. DRIVE - Pasta
  //|-----------------------------------------------------------------|
    const idPasta = '1ebCkz--OGQRJhrYvwiAUHafXT2maivmi';
    const pasta   = Drive.getFolderById(idPasta);

    const idPastaDestino  = '10-qo3Hr0xxdZWNz7mVXN8owVLVHWXmad';
    const pastaDestino        = Drive.getFolderById(idPastaDestino);

  //|-----------------------------------------------------------------|
  //| III. FORMS  
  //|-----------------------------------------------------------------|
    const idForms = '1gKwlAZdec4yJ7FdMgu7_7zvYK9O1J-DMAP4fXn6x7D4';

  //|-----------------------------------------------------------------|
  //| IV. PLANILHA 1 - RESPOSTAS FORMS
  //|-----------------------------------------------------------------|  
    const idPlanRespostas = '1L7wt8EXHTJ5eF27qOg_0iDwgZY0EPyR5fcGJ1lEJ9to';
    const planRespostas   = Sheets.openById(idPlanRespostas);
    
    //| ABA 1
    const nomeAbaRespostas  = 'Respostas ao formulário 1';
    const abaRespostas      = planRespostas.getSheetByName(nomeAbaRespostas);
    
    //| ABA 2
    const nomeAbaTemplate  = 'Template';
    const abaTemplate      = planRespostas.getSheetByName(nomeAbaTemplate);

 //#endregion

//|-----------------------------------------------------------------|
//|RESPOSTAS DO FORMS
//|-----------------------------------------------------------------|
//#region

    // Ordenar as respostas pela data de envio (coluna 1), do mais recente para o mais antigo
    abaRespostas.sort(1,false);
    
    // intervalo da linha de respostas
    // const idLinInicio    = 2; // iniciar após TÍTULO
    // const idColumnInicio = 1;
    // const numLins        = 1;
    const numColumns     = abaRespostas.getLastColumn();

    // Pegando os valores da linha de respostas mais recente (após ordenação), do intervalo definido, e armazenando em um array
    const  fromsRespostas  = abaRespostas.getRange(2,1,1,numColumns).getValues()[0]; 
    //[0] para pegar a primeira linha do intervalo, e [0] para pegar o array interno de valores (já que getValues retorna um array de arrays)
    
    // Criando objeto de respostas, onde cada propriedade é uma resposta específica do formulário, mapeada por sua posição na linha de respostas
    var respostas ={
      //string0  : Utilities.formatDate( fromsRespostas[0],Session.getScriptTimeZone(),'dd/MM/yyyy'), //'yyyy.MM.dd'	  // carimbo de data/hora
      string1  : fromsRespostas[1],	  // endereço de e-mail
      string2  : fromsRespostas[2]	  // nome
      // string3  : Utilities.formatDate( fromsRespostas[3],Session.getScriptTimeZone(),'dd/MM/yyyy'),	  // nascimento
      // string4  : fromsRespostas[4],	// idade
      // string5  : fromsRespostas[5],	// sexo
      // string6  : fromsRespostas[6],	// logradouro
      // string7  : fromsRespostas[7],	// nº
      // string8  : fromsRespostas[8],	// bairro
      // string9  : fromsRespostas[9],	// cidade
      // string10 : fromsRespostas[10],	// estado - uf
      // string11 : fromsRespostas[11],	// cep
      // string12 : fromsRespostas[12],	// qual sua meta com a prática de atividade física?
      // string13 : fromsRespostas[13],	// pratica qual tipo de atividade física?
      // string14 : fromsRespostas[14],	// pratica atividade física com qual frequência semanal ?
      // string15 : fromsRespostas[15],	// tem ou teve o hábito de fumar? caso sim, a quanto tempo?
      // string16 : fromsRespostas[16],	// possui restrições à atividade física?
      // string17 : fromsRespostas[17],	// utiliza algum medicamento atualmente?
      // string18 : fromsRespostas[18],	// sente dores no corpo?
      // string19 : fromsRespostas[19],	// sofreu algum acidente osteomuscular recentemente?
      // string20 : fromsRespostas[20],	// está em dieta para ganhar ou perder peso?
      // string21 : fromsRespostas[21],	// possui algum tipo de alergia?
      // string22 : fromsRespostas[22],	// coluna vertebral
      // string23 : fromsRespostas[23],	// cintura escapular
      // string24 : fromsRespostas[24],	// cintura pélvica
      // string25 : fromsRespostas[25],	// joelho direito
      // string26 : fromsRespostas[26],	// pé direito
      // string27 : fromsRespostas[27],	// joelho esquerdo
      // string28 : fromsRespostas[28],	// pé esquerdo
      // string29 : fromsRespostas[29],	// altura
      // string30 : fromsRespostas[30],	// peso atual
      // string31 : fromsRespostas[31],	// massa corporal
      // string32 : fromsRespostas[32],	// ombro
      // string33 : fromsRespostas[33],	// pescoço
      // string34 : fromsRespostas[34],	// tórax
      // string35 : fromsRespostas[35],	// cintura
      // string36 : fromsRespostas[36],	// abdome
      // string37 : fromsRespostas[37],	// quadril
      // string38 : fromsRespostas[38],	// braço
      // string39 : fromsRespostas[39],	// antebraço
      // string40 : fromsRespostas[40],	// coxa
      // string41 : fromsRespostas[41],	// panturrilha
      // string42 : fromsRespostas[42],	// braço
      // string43 : fromsRespostas[43],	// antebraço
      // string44 : fromsRespostas[44],	// coxa
      // string45 : fromsRespostas[45],	// panturrilha
      // string46 : fromsRespostas[46],	// tipo de padrão
      // string47 : fromsRespostas[47],	// tricipital - 1º medida
      // string48 : fromsRespostas[48],	// bicipital - 1º medida
      // string49 : fromsRespostas[49],	// peitoral - 1º medida
      // string50 : fromsRespostas[50],	// axilar-média - 1º medida
      // string51 : fromsRespostas[51],	// subescapular  - 1º medida
      // string52 : fromsRespostas[52],	// suprailíaca  - 1º medida
      // string53 : fromsRespostas[53],	// abdominal - 1º medida
      // string54 : fromsRespostas[54],	// coxa - 1º medida
      // string55 : fromsRespostas[55],	// panturrilha - 1º medida
      // string56 : fromsRespostas[56],	// tricipital - 2º medida
      // string57 : fromsRespostas[57],	// bicipital - 2º medida
      // string58 : fromsRespostas[58],	// peitoral - 2º medida
      // string59 : fromsRespostas[59],	// axilar-média - 2º medida
      // string60 : fromsRespostas[60],	// subescapular  - 2º medida
      // string61 : fromsRespostas[61],	// suprailíaca  - 2º medida
      // string62 : fromsRespostas[62],	// abdominal - 2º medida
      // string63 : fromsRespostas[63],	// coxa - 2º medida
      // string64 : fromsRespostas[64],	// panturrilha - 2º medida
      // string65 : fromsRespostas[65],	// tricipital - 3º medida
      // string66 : fromsRespostas[66],	// bicipital - 3º medida
      // string67 : fromsRespostas[67],	// peitoral - 3º medida
      // string68 : fromsRespostas[68],	// axilar-média - 3º medida
      // string69 : fromsRespostas[69],	// subescapular  - 3º medida
      // string70 : fromsRespostas[70],	// suprailíaca  - 3º medida
      // string71 : fromsRespostas[71],	// abdominal - 3º medida
      // string72 : fromsRespostas[72],	// coxa - 3º medida
      // string73 : fromsRespostas[73]	// panturrilha - 3º medida
    }

//#endregion

//|-------------------------------------------------------------------|
//|FUNÇÕES GATILHO DE ACIONAMENTO COM ENVIO DO FORMS
//|-------------------------------------------------------------------|
  function Gatilho(e) {
    //|-------------------------------------------------------------------|
    //|I. LOCK SERVICE (Gerenciamento de Bloqueio)                                                      
    //|-------------------------------------------------------------------|
      var lock = LockService.getScriptLock(); // Obtém um lock para evitar que múltiplas execuções concorrentes acessem os mesmos recursos compartilhados
      var maxtime = 60000;   // 60.000 milisseg, 60 seg de timeout para aguardar o lock
      lock.waitLock(maxtime); 
      /*
        * lock.waitLock(maxtime) é um método que faz com que o script aguarde até que o lock seja adquirido ou até que o tempo máximo de espera seja atingido.; 
        * Aguarda para adquirir o lock, com um tempo máximo de espera definido por maxtime. 
        * Se o lock não for adquirido dentro desse tempo, uma exceção é lançada. 
        * Isso é crucial para evitar que múltiplas execuções do script interfiram umas nas outras, especialmente quando acessam ou modificam os mesmos dados ou recursos.
        * Tenta adquirir o lock; se falhar, lança exceção de espera (timeout)
      */ 
      
    //|-------------------------------------------------------------------|
    //|II. TRY                                                 
    //|-------------------------------------------------------------------|
      try {
        
        //|-----------------------------------------------------------------|
        //| SHEETS
        //|-----------------------------------------------------------------|
          //|  url de edição do forms 
          //|-----------------------------------------------------------------|
            var urlEditForms = e.response.getEditResponseUrl(); // url edição do forms, para ser inserida na planilha de respostas, para facilitar o acesso futuro 
            abaRespostas.getRange(2,75).setValue(urlEditForms); // inserindo url de edição do forms na coluna após a última resposta 

          //| Criação de PDF
          //|-----------------------------------------------------------------|
            var folderIdDestino = idPastaDestino;
            var planpreenchida  = idPlanRespostas;
            var sheetNames      = [nomeAbaTemplate];
            var fileNameSheets  = [respostas.string2 + " - Avaliação Física 2026"];
            var anexos = PdfsSheets(folderIdDestino, planpreenchida, sheetNames, fileNameSheets);
        
        //|-----------------------------------------------------------------|
        // Enviando E-mail
        //|-----------------------------------------------------------------|
          // Adcionando pdf do docs no array
          // anexos.push(docsPDF);
          
          // var urlEditForms = e.response.getEditResponseUrl();
          // var destinatario = respostas.string1;
          // var assunto = nameCopyPlan ;
          // var texto = 
          //   ` 
          //     Olá, <strong>${respostas.string2}</strong>!<br><br> 

          //     Espero encontra-lhes bem.<br><br>

          //     Caso seja necessário editar sua resposta, clique em  <a href="${urlEditForms} "> EDITAR</a> <br><br>
          //   `
          // ;  
        
          // EnviarEmail(destinatario, assunto, texto, anexos )
        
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
          //console.log('LOCK SERVICE liberado com sucesso.');
      }
  }

//|============================================================================================|

//|-------------------------------------------------------------------|
//|FUNÇÕES PARA PLANILHAS
//|-------------------------------------------------------------------|
  function PdfsSheets(folderId, spreadsheetId, sheetNames, pdfFileNames) {
    /* 
      parametros:
        folderId: string - ID da pasta do Google Drive onde os PDFs serão salvos
        spreadsheetId: string - ID da planilha do Google Sheets que contém as abas a serem exportadas
        sheetNames: array of strings - Nomes das abas a serem exportadas como PDF
        pdfFileNames: array of strings - Nomes dos arquivos PDF a serem criados (sem extensão)
        Retorna: array de blobs - Blobs dos arquivos PDF gerados, para uso posterior (ex.: anexos de email)

      Exemplo de uso:
        const folderId = '1ebCkz--OGQRJhrYvwiAUHafXT2maivmi';
        const spreadsheetId = '1L7wt8EXHTJ5eF27qOg_0iDwgZY0EPyR5fcGJ1lEJ9to';
        const sheetNames = ['Template'];
        const pdfFileNames = ['Avaliação Física - ' + respostas.string2];
        const pdfsGerados = PdfsSheets(folderId, spreadsheetId, sheetNames, pdfFileNames);  
      
      explicação detalhada do código:
        1. A função começa garantindo que todas as operações anteriores sejam concluídas usando SpreadsheetApp.flush(), o que é importante para evitar conflitos de acesso à planilha durante a exportação.
        2. Em seguida, há uma validação básica para garantir que os arrays de nomes de abas e nomes de arquivos PDF tenham o mesmo tamanho, evitando erros de indexação.
        3. O token de autenticação é obtido usando ScriptApp.getOAuthToken(), garantindo que o script tenha as permissões necessárias para acessar a planilha e realizar a exportação.
        4. O código então abre os serviços necessários (SpreadsheetApp e DriveApp) uma única vez, fora do loop, para melhorar a performance e reduzir o número de chamadas.
        5. As configurações de exportação são definidas como uma string estática, já que não mudam durante o processo, o que também melhora a performance.
        6. O loop for 
          6.1. percorre cada nome de aba, 
          6.2. verifica se a aba existe, 
          6.3. constrói a URL de exportação específica para aquela aba usando seu GID, 
          6.4. e faz a requisição para exportar como PDF. Se a resposta for bem-s
            6.4.1. bem-sucedida, o PDF é salvo no Drive e o blob é armazenado para retorno; caso contrário, o erro de resposta é logado.
            6.4.2. O código também inclui tratamento de erros para cada etapa, garantindo que o processo continue mesmo se uma aba estiver faltando ou se ocorrer um erro durante a exportação.
    */

    // 1. Garantir que todas as operações anteriores sejam concluídas antes de iniciar a exportação (importante para evitar conflitos de acesso à planilha)
    SpreadsheetApp.flush(); 

    // 2. Validação básica de entrada (tamanho dos arrays)
    if (sheetNames.length !== pdfFileNames.length) {
      Logger.log("ERRO: Tamanho dos arrays divergentes.");
      return [];
    }
    // Array para armazenar os blobs dos PDFs gerados, que serão retornados no final da função para uso posterior (ex.: anexos de email)
    const pdfBlobs = [];

    // 3. Obter o token de autenticação para garantir acesso autorizado à planilha durante a exportação. O token é necessário para fazer requisições autenticadas ao Google Sheets API, especialmente quando se trata de exportar como PDF, garantindo que o script tenha as permissões necessárias para acessar a planilha e realizar a exportação.
    const token = ScriptApp.getOAuthToken();
    
    try {
      // 4. ABRA OS SERVIÇOS UMA ÚNICA VEZ (Performance aqui!) - Evita múltiplas chamadas dentro do loop, melhor para performance e menos propenso a erros de acesso
      const ss = SpreadsheetApp.openById(spreadsheetId);
      const folder = DriveApp.getFolderById(folderId);

      // 5. Configurações de exportação (String estática, sem mudanças) - Definida uma única vez, fora do loop, para evitar redundância e melhorar performance
      const EXPORT_SETTINGS = 
        'format=pdf&size=A4&portrait=true&fitw=true' +
        '&top_margin=0.20&bottom_margin=0.20&left_margin=0.00&right_margin=0.00' +
        '&gridlines=false&printtitle=false&pagenumbers=false&sheetnames=false' +
        '&fzr=false&fzc=false&printarea=all&vertical_alignment=TOP' +
        '&horizontal_alignment=CENTER&top_left_page_info=false';

      // 6. Loop de exportação - Exporta cada aba como PDF, salva no Drive e armazena o blob para retorno
      for (let i = 0; i < sheetNames.length; i++) {
        
        // 6.1. Verificar se a aba existe - Evita erros de acesso a abas inexistentes, garantindo que o processo continue mesmo se uma aba estiver faltando
        const sheet = ss.getSheetByName(sheetNames[i]);
        
        // 6.2. Se a aba não for encontrada, loga o erro e continua para a próxima iteração, evitando que o processo pare por causa de uma aba faltando
        if (!sheet) {
          Logger.log(`Aba não encontrada: ${sheetNames[i]}`);
          continue;
        }
        // 6.3. Construção da URL de exportação - Usa o ID da planilha, as configurações de exportação e o GID da aba para gerar a URL correta para exportar apenas aquela aba como PDF
        // 6.3.1. O GID é o identificador único da aba dentro da planilha, necessário para exportação específica
        const sheetGid  = sheet.getSheetId();
        
        // 6.3.2. Construção da URL de exportação - Usa o ID da planilha, as configurações de exportação e o GID da aba para gerar a URL correta para exportar apenas aquela aba como PDF
        const exportUrl = `https://docs.google.com/spreadsheets/d/${spreadsheetId}/export?${EXPORT_SETTINGS}&gid=${sheetGid}`;
        
        // 6.4. Requisição para exportar como PDF - Usa o token de autenticação para garantir acesso autorizado à planilha, e tenta exportar a aba como PDF. Se a resposta for bem-sucedida, salva o PDF no Drive e armazena o blob para retorno; caso contrário, loga o erro.
        try {
          // Realiza a requisição para exportar a aba como PDF, usando o token de autenticação para garantir acesso autorizado à planilha
          // UrlFetchApp.fetch é usado para fazer uma requisição HTTP para a URL de exportação, 
          // com o token de autenticação incluído nos headers para garantir acesso autorizado à planilha. 
          // A opção muteHttpExceptions: true é usada para evitar que erros HTTP interrompam o script, permitindo que o código trate os erros manualmente verificando o código de resposta.
          const response = UrlFetchApp.fetch(exportUrl, { 
            headers: { 'Authorization': 'Bearer ' + token },
            muteHttpExceptions: true
          });
            
          // Verifica se a resposta foi bem-sucedida (código 200). Se sim, cria um blob do PDF, salva no Drive e armazena o blob para retorno; caso contrário, loga o erro de resposta.
          if (response.getResponseCode() === 200) {
            
            // Cria um blob do PDF a partir da resposta da requisição, e define o nome do arquivo usando o nome correspondente do array pdfFileNames, adicionando a extensão .pdf
            const blob = response.getBlob().setName(pdfFileNames[i] + '.pdf');
            
            // Salva no Drive - O método createFile do DriveApp é usado para criar um arquivo a partir do blob do PDF gerado, e o arquivo é salvo na pasta especificada por folderId.
            folder.createFile(blob); 
            
            // Adiciona ao array de retorno
            pdfBlobs.push(blob);
            
            // Log de sucesso para cada PDF gerado, indicando o nome do arquivo PDF criado. Isso ajuda a monitorar o processo e identificar quais arquivos foram gerados com sucesso.
            Logger.log(`PDF gerado: ${pdfFileNames[i]}`);
          } else {
            // Se a resposta não for bem-sucedida, loga o código de resposta para ajudar na identificação do problema, como erros de autenticação, problemas de acesso à planilha ou outros erros HTTP.
            Logger.log(`Erro no fetch: ${response.getResponseCode()}`);
          }
        } catch (e) {
          // Tratamento de erros para a requisição de exportação - Se ocorrer um erro durante a requisição (ex.: problemas de rede, erros de autenticação, etc.), o erro é capturado e logado, garantindo que o processo continue mesmo em caso de falhas.
          Logger.log(`Erro na exportação da aba ${sheetNames[i]}: ${e.toString()}`);
        }
      }
    } catch (e) {
      // Tratamento de erros geral para a função - Se ocorrer um erro em qualquer parte do processo (ex.: problemas de acesso à planilha, problemas com o Drive, etc.), o erro é capturado e logado, garantindo que o processo seja monitorado e que falhas sejam identificadas.
      Logger.log(`Erro crítico de acesso: ${e.toString()}`);
      return [];
    }
    // Retorna o array de blobs dos PDFs gerados, para uso posterior (ex.: anexos de email). Mesmo que ocorram erros durante o processo, a função retorna os PDFs que foram gerados com sucesso, permitindo que o processo continue mesmo em caso de falhas parciais.
    return pdfBlobs;
  }

//|-------------------------------------------------------------------|
//|FUNÇÃO PARA ENVIO DE EMAIL
//|-------------------------------------------------------------------|
  // function EnviarEmail(destinatario, assunto, textoHTML, anexos) {
  //   /* 
  //     Para enviar email sem anexos,o último parâmetro é um array vazia
  //       Ex.: EnviarEmail(destinatarioTeste, assuntoTeste, corpoHtmlTeste, []);
  //   */

  //   const textoEanexos = {
  //     htmlBody: textoHTML,              // Define o corpo do email como HTML
  //     attachments: anexos || [],        // Garante que seja um Array, mesmo que vazio
  //     name: 'Everton Dultra da Costa' // Opcional: nome que aparece como remetente
  //   };
    
  //   try {
  //     // Usamos 'null' pois o conteúdo está no 'htmlBody' das opções.
  //     GmailApp.sendEmail(destinatario, assunto, null,textoEanexos);
  //     Logger.log(`Email enviado com sucesso para: ${destinatario}`);
  //   } 
  //   catch (erro) {
  //     console.error(`ERRO ao enviar email para ${destinatario}: ${erro.toString()}`);
  //     console.error('Detalhes do erro: ' + erro.stack); // Para debug completo
  //     MailApp.sendEmail('adm@gmail.com', 'ERRO ao enviar email para '+ destinatario, 'Detalhes: ' + erro.toString());
  //   }
  // }
  













