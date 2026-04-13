function confirma(cod_pedido) {
	if(YNconfirm("Tem certeza que os dados não foram alterados?")){
		location.href="parte2_inclusao_album.asp?cod_pedido="+cod_pedido;
	}
}

function modalEnderecoEntrega(cod_pedido, cod_endereco_entrega)
{
	$("#iframeEnderecoEntrega").prop("src", "/loja/cadastrar_endereco_entrega.asp?c="+cod_pedido+"&ce="+cod_endereco_entrega);
	$("#modalEnderecoEntrega").modal('show');
}

$(function(){
	$("#modalEnderecoEntrega").on('hide.bs.modal', function(e){
 		location.reload();
  	});
});