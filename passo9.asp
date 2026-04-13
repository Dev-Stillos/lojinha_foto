<!-- #include file="files/includes/miolo-superior.asp" -->
<%
'//////////////////////////////////////////////////////////////////////////////////////////////
If Request.QueryString("a") <> Empty And Request.QueryString("b") <> Empty  then
'Permite validação por querystring, somente se vier da página login.asp
	Session("codigo_formando") = Request.QueryString("a")
	Session("codigo_contrato") = Request.QueryString("b")
End if
'//////////////////////////////////////////////////////////////////////////////////////////////
Response.Write(Session("codigo_formando"))
Response.End

If Session("codigo_formando") = Empty Then
	Response.Redirect("adesao_indisponivel.asp?cod_erro_html=CONTRATO-SESSION")
End If
%>
<!-- #include file="files/includes/valida-pagina.asp" -->
<% 
'Funções em javascript exclusivas desta página
'-------------------------------------------------------------
%>
<script type="text/javascript">
$(function()
{
	/*
	$('.link_botao_imprimir_boleto').popupWindow({ 
		height:500,
		width:700,
		centerBrowser:1,
		scrollbars: 1
	});
	*/
});  
/*
$(document).ready(function() {
	jQuery.each($(".link_botao_imprimir_boleto"), function() {
		var caminho = 'http://www.stillos.net/formatura/'+$(this).attr('id');
		$(this).popupWindow({
				height:516, 
				width:493, 
				top:50, 
				left:50,
				windowURL:'http://www.stillos.net/formatura/'
		});
	});
});
*/

function imprimirBoleto(parcela){

}

function janelaReajuste(){

	 TINY.box.show({html:'As parcelas que tem vencimento após o reajuste anual previsto em contrato somente poderão ser emitidas após a respectiva data base <%=entidadeProximoReajuste(codigo_contrato,date(),3)%> (mês de assinatura do Contrato com a Comissão de Formatura de seu curso).<br /><br />Caso haja interesse no pagamento antecipado de parcelas, favor contactar:<br /><br />Central de Atendimento no fone: (11) 2672-9899.',boxid:'msg_tiny',width:350,height:220,fixed:false,maskid:'bluemask',opacity:40,maskopacity:40})	
	
}

function solicitarCancelamento(){
	TINY.box.show({iframe:'passo9_solicitar_cancelanento.asp?chave=<%=Request.QueryString("chave")%>',boxid:'msg_tiny',width:600,height:400,fixed:false,maskid:'bluemask',opacity:40,maskopacity:40})	
	$(".tmask").removeAttr("onclick");
}

</script>
<%
'-------------------------------------------------------------

'Estilo em CSS exclusivas desta página
'-------------------------------------------------------------
%>
<style type="text/css">
	.link_botao_imprimir_boleto, .link_botao_aguarde_reajuste{
		background-image:url(files/imagens/print_boleto.png);
		width:130px;
		display:block;
		background-position:left center;
		background-repeat:no-repeat;
		text-align:center;
		color:#30F;
	}
	.link_botao_aguarde_reajuste{
		background-image:url(files/imagens/interrogacao.jpg);	
	}
	.link_botao_imprimir_boleto:hover, .link_botao_aguarde_reajuste:hover{
		color:#009;
		text-decoration:underline;
		font-weight:bold;	
	}
</style>
<%
'-------------------------------------------------------------
%>
<table id="tabela_principal" width="751" cellpadding="0" cellspacing="0" align="center">
<!--<th colspan="2"> <a href="http://www.stillos.net" target="_blank"><img src="files/imagens/cabecalho_adesao_online.jpg" /></a></th>-->
<tr>
 <td width="85%" valign="top" class="conteudoGeral">
 <!-- #include file="files/includes/topo.asp" -->
  <div class="passoa_a_passo"><img src="files/imagens/passo6.png" alt="" /></div>
<div id="conteudo">
  <h1 style="margin-bottom:0px;">Ades&atilde;o Conclu&iacute;da</h1>
    <div class="introducao" style="padding-top:0px;"><table width="100%" border="0" cellspacing="5" cellpadding="0">
  <tr>
    <td width="14%" style="border:none"><img src="files/imagens/sucesso.png" width="64" height="64" alt="Carregando" /></td>
    <td width="86%" style="font-size:16px;border:none">
    <%
	Dim cod_msg, msg
	msg = Cstr(""&Request.QueryString("cod_msg"))
	
	If msg = "1" Then
		msg = "Você já aderiu a formatura, "
	Elseif msg = "" Then
		msg = "Obrigado por efetuar a ades&atilde;o online, "
	End If
	%>
    <%=msg%>imprima seus documentos abaixo:
    
    </td>
  </tr>
    </table>
    	<%
		Dim codigo_forma_pagamento
		codigo_forma_pagamento = adesaoOnlineFormandoInformacoes(Session("codigo_formando"),"codigo_forma_pagamento",1)
		
		If codigo_forma_pagamento <> "1" Then
		'Não é boleto bancário
		%>
        <h2>Forma de Pagamento: <%=adesaoOnlineFormaPagamento(codigo_forma_pagamento,"","","","","",1)%></h2>
            <div id="observacao_web">
        <%
			Dim qtd_parcelas, data_confirmacao_link, dia_vencimento, codigo_plano_adesao
			qtd_parcelas = adesaoOnlineFormandoInformacoes(Session("codigo_formando"),"qtd_parcelas",2)
			data_adesao = adesaoOnlineFormandoInformacoes(Session("codigo_formando"),"data_adesao",3)
			dia_vencimento = adesaoOnlineFormandoInformacoes(Session("codigo_formando"),"dia_vencimento",1)
			codigo_plano_adesao = adesaoOnlineFormandoInformacoes(Session("codigo_formando"),"codigo_plano_adesao",1)			
			'Checando se o pagamento foi realizado com cartão de crédito'
			Set rs_pagamento =objConexao(cod_base).Execute("SELECT COD_FORMANDO, TID FROM TB_ADESAO_ONLINE_PARCELAS_CARTAO WHERE COD_FORMANDO = "&sqlTexto(Session("codigo_formando")))
			dim tid
			tid = ""
			If not rs_pagamento.Eof Then
				tid = rs_pagamento("TID") 
				%>
					Imprima seu termo de adesão, assine e entregue à Stillos. 
				<%				
			Else
				%>
	        	<%=adesaoOnlineFormaPagamento(codigo_forma_pagamento,codigo_contrato,qtd_parcelas,data_adesao,dia_vencimento,codigo_plano_adesao,2)%>

	            <br />
				Imprima seu termo de adesão, assine e entregue no momento que for efetuar o pagamento. 
        	<% 
    		End if
    		%>	
               
            </div>
            
        <%Else
		'É boleto bancário
		%>

    	<h2>Boletos para pagamento</h2>
       Imprima o(s) boleto(s) e efetue o pagamento regularmente.<br />&nbsp;

        <table width="100%" align="center" cellpadding="5" cellspacing="0" style="border-left:solid 1px #CCC; border-right:solid 1px #CCC;border-top:solid 1px #CCC">
					   <tr bgcolor="whitesmoke">
          <td bgcolor="whitesmoke" width="85"><div align="center"><strong>Parcela</strong></div></td>
          <td bgcolor="whitesmoke" width="125"><div align="center"><strong>Vencimento</strong></div></td>
          <td width="163" bgcolor="whitesmoke"><div align="center"><strong>Valor</strong></div></td>
          <td bgcolor="whitesmoke" width="178" align="middle"><div align="center"><strong> Boleto</strong></div></td>
	    </tr>
		<%
		AbrirConexao(cod_base)
		
		Dim dias_proximo_reajuste
		
		Set rs=objConexao(cod_base).Execute("SELECT * FROM TB_AdesoesOnlineFormandosParcelas WHERE codigo_formando = "&sqlTexto(Session("codigo_formando")))
		
		If not rs.Eof Then
		
		While not rs.Eof
		
			data_vencimento = rs("data_vencimento")
			dias_proximo_reajuste = entidadeProximoReajuste(codigo_contrato,Year(data_vencimento)&"-"&Month(data_vencimento)&"-01",2)
		%>
    	<tr>
          <td  width="85"><div align="center"><%=rs("parcela")%>&nbsp;</div></td>
          <td width="125"><div align="center"><%=ArrumaData(data_vencimento,"")%></div></td>
          <td><div align="center">
		  	<%If dias_proximo_reajuste > 0 Then
			'Exibe valor somente se não tiver em período de reajuste
			%>
			<%=ArrumaNumero(rs("valor"),"",2)%>
            <%Else
				Response.Write("-")
			 End If
			%>
            </div></td>
          <td width="178">
          	<div align="center">
          	<%
			'Envia somente pelo mês e ano da parcela, para poder comparar corretamente com os próximos reajustes
			If dias_proximo_reajuste > 0 Then
			%>
                <a href="gerarBoletoPdf2.php?chave={<%=gerarQualquerNumeroAleatorio()%>}&c=<%=codigo_contrato%>&parcela=<%=gerarQualquerNumeroAleatorio()%><%=gerarQualquerNumeroAleatorio()%>&f=<%=Session("codigo_formando")%>&formando=<%=gerarQualquerNumeroAleatorio()%><%=gerarQualquerNumeroAleatorio()%><%=gerarQualquerNumeroAleatorio()%>&p=<%=rs("parcela")%>" target="_blank" class="link_botao_imprimir_boleto">Imprimir Boleto</a>
          	  <%
			Else
			%>
          	  <a href="javascript:janelaReajuste();" class="link_botao_aguarde_reajuste">Aguarde Reajuste</a>
          	  <%
			End If
			%>
        	  </div></td>
    	</tr>
    	<%
	
    rs.MoveNext()  
    Wend
	
	Else
		Response.Redirect("http://www.stillos.net")
	End If
	
	
rs.Close
Set rs = Nothing

FecharConexao(cod_base)

%>
      </table>
     		<br />
     		Acesse a área do formando disponível no site da Stillos <a href="http://www.stillos.net" target="_blank">www.stillos.net</a> para imprimir uma 2ª via do(s) boleto(s).
		    <%End If%>
        <br />
         <br />
        <h2>Contrato de Adesão</h2>
        Imprima o contrato de adesão preenchido
          <div class="caixa_botoes" style="padding-left:190px;">
  			<div class="botoes imprimir_contrato" onClick="abreNovaJanela('download_termo_pdf.asp','','')"></div>
  		  </div>
        
      
        
        <%
		If Request.QueryString("teste") <> Empty Then
		
				'/////////////////////////////////////////////////////////////////////////////
				'Verifica se o Formando/Responsável poderá efetuar o cancelamento de acordo com o prazo de 7 dias corridos.
				If adesaoOnlineFormandoPodeCancelar(Session("codigo_formando"),1) Then
				%>
								<div style="width:692px; position:relative; float:left; padding-top:10px;font-size:13px; padding-bottom:30px;">
         							<h2>Cancelamento desta Adesão</h2>
        Você poderá efetuar o cancelamento do contrato sem nenhum ônus dentro do prazo de 7(sete) dias corridos à contar da data de adesão.<br />

  									<div align="center"><a href="javascript:solicitarCancelamento()">Solicitar Cancelamento desta adesão</a></div>
 								</div>							
				<%
				End If
				'/////////////////////////////////////////////////////////////////////////////
		End If
		%>
        
         <div align="center" class="caixa_botoes" style="width:650px; position:relative; float:left; padding-top:10px;font-size:13px; padding-bottom:10px;">
         Para visualização do contrato é necessário Adobe Reader&reg; instalado, para fazer o download <a href="http://get.adobe.com/br/reader/" target="_blank" style="font-size:13px;">clique aqui</a>
        </div>
	
   
</div>
</tr>
</table>
<!-- #include file="files/includes/miolo-inferior.asp" -->