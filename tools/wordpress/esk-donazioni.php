<?php
/**
 * Plugin Name: ESK Donazioni
 * Description: Elenco pubblico delle donazioni, con i nomi mascherati, aggiornato da solo da PayPal e Ko-fi. Shortcode: [esk_donazioni] e [esk_donazioni_top].
 * Version: 1.4.0
 * Requires PHP: 7.4
 * License: GPL-2.0-or-later
 *
 * Nel database finiscono solo il nome gia' mascherato, data, importo, messaggio e codice della transazione:
 * mai il nome per intero ne' l'indirizzo email.
 */

defined( 'ABSPATH' ) || exit;

const ESK_DN_VER = '1.4.0';

function esk_dn_table() {
	global $wpdb;
	return $wpdb->prefix . 'esk_donazioni';
}

function esk_dn_opt( $k ) {
	$o = wp_parse_args( (array) get_option( 'esk_dn', array() ), array( 'paypal' => '', 'kofi' => '', 'esclusi' => '' ) );
	return (string) $o[ $k ];
}

add_action( 'admin_init', function () {
	if ( ESK_DN_VER === get_option( 'esk_dn_ver' ) ) {
		return;
	}
	global $wpdb;
	require_once ABSPATH . 'wp-admin/includes/upgrade.php';
	dbDelta( 'CREATE TABLE ' . esk_dn_table() . ' (
  id bigint(20) unsigned NOT NULL AUTO_INCREMENT,
  data datetime NOT NULL,
  nome varchar(120) NOT NULL,
  importo decimal(10,2) NOT NULL,
  valuta char(3) NOT NULL DEFAULT \'EUR\',
  messaggio text NOT NULL,
  canale varchar(20) NOT NULL,
  rif varchar(80) DEFAULT NULL,
  visibile tinyint(1) NOT NULL DEFAULT 1,
  nota varchar(120) NOT NULL DEFAULT \'\',
  PRIMARY KEY  (id),
  UNIQUE KEY rif (rif),
  KEY data (data)
) ' . $wpdb->get_charset_collate() );
	update_option( 'esk_dn_ver', ESK_DN_VER );
} );

/* ---------- Dati ---------- */

// "Mario Rossi" diventa "M***o R***i", come nell'elenco di sempre. Un nome gia' mascherato resta com'e'.
function esk_dn_mask( $name ) {
	$name = trim( preg_replace( '/\s+/u', ' ', (string) $name ) );
	if ( '' === $name ) {
		return 'Anonimo';
	}
	if ( false !== strpos( $name, '*' ) ) {
		return $name;
	}
	// Chi scrive un indirizzo email al posto del nome non deve vederlo pubblicato.
	$name = preg_replace( '/\S+@\S+/u', '', $name );
	$out  = array();
	foreach ( preg_split( '/ /', trim( $name ), -1, PREG_SPLIT_NO_EMPTY ) as $w ) {
		$n     = mb_strlen( $w );
		$out[] = $n < 3 ? $w : mb_strtoupper( mb_substr( $w, 0, 1 ) ) . str_repeat( '*', $n - 2 ) . mb_strtolower( mb_substr( $w, -1 ) );
	}
	return $out ? implode( ' ', $out ) : 'Anonimo';
}

// Lunghezza della parte sfocata, una per parola, da 0 a 7. Dipende da una chiave segreta e non dalla lunghezza vera del nome:
// e' sempre la stessa per lo stesso donatore, ma non dice nulla del nome.
function esk_dn_bars( $nome, $key ) {
	$h   = hash_hmac( 'sha256', $nome, $key, true );
	$out = array();
	foreach ( explode( ' ', $nome ) as $i => $w ) {
		$out[] = array( mb_strtoupper( mb_substr( $w, 0, 1 ) ), ord( $h[ $i % 32 ] ) % 8 );
	}
	return $out;
}

// La chiave si crea una volta sola. Fra 300 tentativi si tiene quella che distingue meglio i donatori con le stesse iniziali.
function esk_dn_key() {
	$key = (string) get_option( 'esk_dn_key', '' );
	if ( '' !== $key ) {
		return $key;
	}
	global $wpdb;
	$names = $wpdb->get_col( 'SELECT DISTINCT nome FROM ' . esk_dn_table() );
	$best  = PHP_INT_MAX;
	for ( $t = 0; $t < 300 && $best > 0; $t++ ) {
		$k    = bin2hex( random_bytes( 32 ) );
		$seen = array();
		$dup  = 0;
		foreach ( $names as $n ) {
			$id = '';
			foreach ( esk_dn_bars( $n, $k ) as $b ) {
				$id .= $b[0] . $b[1];
			}
			$dup        += isset( $seen[ $id ] ) ? 1 : 0;
			$seen[ $id ] = 1;
		}
		if ( $dup < $best ) {
			$best = $dup;
			$key  = $k;
		}
	}
	update_option( 'esk_dn_key', $key, false );
	return $key;
}

// Nome da pubblicare (HTML): per ogni parola solo l'iniziale vera, poi lettere FINTE sfocate, ricavate dalla chiave segreta.
// Chi toglie la sfocatura o guarda il codice trova solo quelle. Stanno in un attributo, cosi' non si copiano e non si leggono ad alta voce.
function esk_dn_public( $nome ) {
	if ( 'Anonimo' === $nome ) {
		return esk_dn_en() ? 'Anonymous' : 'Anonimo';
	}
	$h   = hash_hmac( 'sha512', 'lettere|' . $nome, esk_dn_key(), true );
	$p   = 0;
	$out = array();
	foreach ( esk_dn_bars( $nome, esk_dn_key() ) as $b ) {
		$f = '';
		for ( $i = 0; $i < 3 + $b[1]; $i++ ) {
			$set = $i % 2 ? 'nrsmcdbvp' : 'aeou';
			$f  .= $set[ ord( $h[ $p++ % 64 ] ) % strlen( $set ) ];
		}
		$out[] = '<span class="esk-dn-w">' . esc_html( $b[0] ) . '<i data-l="' . $f . '" aria-hidden="true"></i></span>';
	}
	return implode( ' ', $out );
}

function esk_dn_norm( $s ) {
	return trim( preg_replace( '/\s+/u', ' ', mb_strtolower( remove_accents( (string) $s ) ) ) );
}

function esk_dn_excluded( $name ) {
	$list = array_filter( array_map( 'esk_dn_norm', preg_split( '/\R/', esk_dn_opt( 'esclusi' ) ) ) );
	return in_array( esk_dn_norm( $name ), $list, true );
}

// Toglie indirizzi email e link: un messaggio pubblico non deve contenerne.
function esk_dn_clean_msg( $m ) {
	$m = wp_strip_all_tags( (string) $m );
	$m = preg_replace( array( '/\S+@\S+\.\S+/u', '~(https?://|www\.)\S+~iu' ), '', $m );
	return mb_substr( trim( preg_replace( '/\s+/u', ' ', $m ) ), 0, 500 );
}

// $r: data (Y-m-d H:i:s, ora del sito), nome, importo, valuta, messaggio, canale, rif. Restituisce l'esito, per il registro.
function esk_dn_add( $r ) {
	global $wpdb;
	$t = esk_dn_table();
	if ( ! empty( $r['rif'] ) && $wpdb->get_var( $wpdb->prepare( "SELECT id FROM $t WHERE rif=%s", $r['rif'] ) ) ) {
		return 'già presente';
	}
	$nome = esk_dn_mask( $r['nome'] );
	$vis  = 1;
	$nota = '';
	if ( esk_dn_excluded( $r['nome'] ) ) {
		$vis  = 0;
		$nota = 'Nome escluso';
	} elseif ( ! empty( $r['rif'] ) ) {
		// Una donazione Ko-fi pagata con PayPal potrebbe arrivare da tutti e due: la seconda resta nascosta.
		$dup = $wpdb->get_var( $wpdb->prepare(
			"SELECT id FROM $t WHERE canale<>%s AND rif IS NOT NULL AND importo=%f AND ABS(TIMESTAMPDIFF(SECOND,data,%s))<300",
			$r['canale'], $r['importo'], $r['data']
		) );
		if ( $dup ) {
			$vis  = 0;
			$nota = 'Possibile doppione, da controllare';
		}
	}
	$ok = $wpdb->insert( $t, array(
		'data'      => $r['data'],
		'nome'      => mb_substr( $nome, 0, 120 ),
		'importo'   => $r['importo'],
		'valuta'    => $r['valuta'] ? strtoupper( substr( $r['valuta'], 0, 3 ) ) : 'EUR',
		'messaggio' => esk_dn_clean_msg( $r['messaggio'] ),
		'canale'    => $r['canale'],
		'rif'       => empty( $r['rif'] ) ? null : substr( $r['rif'], 0, 80 ),
		'visibile'  => $vis,
		'nota'      => $nota,
	) );
	return ! $ok ? 'errore del database' : ( $vis ? 'pubblicata' : 'nascosta: ' . $nota );
}

function esk_dn_log( $canale, $esito ) {
	$l = (array) get_option( 'esk_dn_log', array() );
	array_unshift( $l, array( wp_date( 'd/m/Y H:i' ), $canale, $esito ) );
	update_option( 'esk_dn_log', array_slice( $l, 0, 20 ), false );
}

/* ---------- Ricezione da PayPal (IPN) e Ko-fi (webhook) ---------- */

add_action( 'rest_api_init', function () {
	foreach ( array( 'paypal', 'kofi' ) as $c ) {
		register_rest_route( 'esk-donazioni/v1', '/' . $c, array(
			'methods'             => 'POST',
			'callback'            => 'esk_dn_receive_' . $c,
			'permission_callback' => '__return_true', // L'origine si verifica nella funzione.
		) );
	}
} );

function esk_dn_receive_paypal( WP_REST_Request $q ) {
	$raw = $q->get_body();
	parse_str( $raw, $p );
	$me = strtolower( esk_dn_opt( 'paypal' ) );
	if ( '' === $me || strlen( $raw ) > 20000 ) {
		return new WP_REST_Response( null, 400 );
	}
	// Iscrizione, disdetta e sospensione di una donazione mensile non hanno un pagamento: si risponde "ricevuto",
	// altrimenti PayPal continuerebbe a riprovare per giorni.
	if ( empty( $p['txn_id'] ) || ! is_string( $p['txn_id'] ) ) {
		return new WP_REST_Response( null, 200 );
	}
	// PayPal chiede di rimandargli il messaggio identico: solo se risponde VERIFIED e' autentico.
	$res = wp_remote_post( 'https://ipnpb.paypal.com/cgi-bin/webscr', array(
		'timeout'     => 20,
		'httpversion' => '1.1',
		'user-agent'  => 'ESK-Donazioni/' . ESK_DN_VER,
		'headers'     => array( 'Content-Type' => 'application/x-www-form-urlencoded' ),
		'body'        => 'cmd=_notify-validate&' . $raw,
	) );
	if ( is_wp_error( $res ) || 200 !== wp_remote_retrieve_response_code( $res ) ) {
		esk_dn_log( 'PayPal', 'verifica non riuscita, PayPal riproverà' );
		return new WP_REST_Response( null, 503 );
	}
	if ( 'VERIFIED' !== trim( wp_remote_retrieve_body( $res ) ) ) {
		return new WP_REST_Response( null, 403 );
	}
	$g = function ( $k ) use ( $p ) {
		$v  = isset( $p[ $k ] ) && is_string( $p[ $k ] ) ? $p[ $k ] : '';
		$cs = isset( $p['charset'] ) && is_string( $p['charset'] ) ? $p['charset'] : 'UTF-8';
		$u  = strcasecmp( $cs, 'UTF-8' ) ? @iconv( $cs, 'UTF-8//IGNORE', $v ) : $v;
		return wp_check_invalid_utf8( false === $u ? $v : $u, true );
	};
	if ( ! in_array( $me, array( strtolower( $g( 'receiver_email' ) ), strtolower( $g( 'business' ) ) ), true ) || '1' === $g( 'test_ipn' ) ) {
		return new WP_REST_Response( null, 200 );
	}
	$st = $g( 'payment_status' );
	if ( in_array( $st, array( 'Refunded', 'Reversed' ), true ) && $g( 'parent_txn_id' ) ) {
		global $wpdb;
		$n = $wpdb->update( esk_dn_table(), array( 'visibile' => 0, 'nota' => 'Rimborsata o stornata' ), array( 'rif' => $g( 'parent_txn_id' ) ) );
		esk_dn_log( 'PayPal', $n ? 'rimborso: donazione nascosta' : 'rimborso di una donazione non in elenco' );
		return new WP_REST_Response( null, 200 );
	}
	// web_accept = donazione singola; subscr_payment e recurring_payment = rata di una donazione mensile.
	// Tutto il resto (acquisti, trasferimenti, Ko-fi, attivazione o disdetta di una mensile) non interessa.
	if ( ! in_array( $g( 'txn_type' ), array( 'web_accept', 'subscr_payment', 'recurring_payment' ), true ) || 'Completed' !== $st || (float) $g( 'mc_gross' ) <= 0 ) {
		esk_dn_log( 'PayPal', 'ignorata: non è una donazione completata' );
		return new WP_REST_Response( null, 200 );
	}
	$ts    = strtotime( $g( 'payment_date' ) );
	$esito = esk_dn_add( array(
		'data'      => wp_date( 'Y-m-d H:i:s', $ts ? $ts : time() ),
		'nome'      => $g( 'payer_business_name' ) ? $g( 'payer_business_name' ) : $g( 'first_name' ) . ' ' . $g( 'last_name' ),
		'importo'   => (float) $g( 'mc_gross' ),
		'valuta'    => $g( 'mc_currency' ),
		'messaggio' => $g( 'memo' ),
		'canale'    => 'PayPal',
		'rif'       => $g( 'txn_id' ),
	) );
	esk_dn_log( 'PayPal', $esito );
	return new WP_REST_Response( null, 'errore del database' === $esito ? 500 : 200 );
}

function esk_dn_receive_kofi( WP_REST_Request $q ) {
	$b = $q->get_body_params();
	$d = isset( $b['data'] ) && is_string( $b['data'] ) ? json_decode( $b['data'], true ) : null;
	$k = esk_dn_opt( 'kofi' );
	if ( '' === $k || ! is_array( $d ) || empty( $d['verification_token'] ) || ! hash_equals( $k, (string) $d['verification_token'] ) ) {
		return new WP_REST_Response( null, 403 );
	}
	$rif = (string) ( $d['kofi_transaction_id'] ?? $d['message_id'] ?? '' );
	// Il pulsante di prova di Ko-fi manda una transazione che comincia con otto zeri: conferma il collegamento, ma non va in elenco.
	if ( '' === $rif || 0 === strpos( $rif, '00000000-' ) ) {
		esk_dn_log( 'Ko-fi', 'prova ricevuta, collegamento funzionante' );
		return new WP_REST_Response( null, 200 );
	}
	if ( ! in_array( $d['type'] ?? '', array( 'Donation', 'Subscription' ), true ) || (float) ( $d['amount'] ?? 0 ) <= 0 ) {
		esk_dn_log( 'Ko-fi', 'ignorata: non è una donazione' );
		return new WP_REST_Response( null, 200 );
	}
	$pub   = ! empty( $d['is_public'] ); // Se il donatore ha scelto "privato", niente nome ne' messaggio.
	$ts    = strtotime( (string) ( $d['timestamp'] ?? '' ) );
	$nome  = (string) ( $d['from_name'] ?? '' );
	$esito = esk_dn_excluded( $nome ) ? 'ignorata: nome escluso' : esk_dn_add( array(
		'data'      => wp_date( 'Y-m-d H:i:s', $ts ? $ts : time() ),
		'nome'      => $pub ? $nome : '',
		'importo'   => (float) $d['amount'],
		'valuta'    => (string) ( $d['currency'] ?? 'EUR' ),
		'messaggio' => $pub ? (string) ( $d['message'] ?? '' ) : '',
		'canale'    => 'Ko-fi',
		'rif'       => $rif,
	) );
	esk_dn_log( 'Ko-fi', $esito );
	return new WP_REST_Response( null, 'errore del database' === $esito ? 500 : 200 );
}

/* ---------- Pagine pubbliche ---------- */

function esk_dn_en() {
	return 0 !== strpos( determine_locale(), 'it' );
}

function esk_dn_money( $v, $cur = 'EUR' ) {
	$v = (float) $v;
	return number_format_i18n( $v, floor( $v ) === $v ? 0 : 2 ) . ( 'EUR' === $cur ? ' €' : ' ' . $cur );
}

function esk_dn_css() {
	static $done = false;
	if ( $done ) {
		return '';
	}
	$done = true;
	return '<style>
.esk-dn{--c:var(--theme-palette-color-1,#1c5796);--ink:var(--theme-palette-color-4,#12243a);--soft:#55637a;--line:#dde6ef;color:var(--ink)}
.esk-dn-bar{display:flex;flex-wrap:wrap;align-items:center;gap:8px;margin:16px 0 14px}
.esk-dn [hidden]{display:none!important}
.esk-dn button{font:inherit;font-size:.92em;line-height:1.3;padding:8px 16px;min-height:40px;border:1px solid var(--line);border-radius:999px;background:#fff;color:var(--c);cursor:pointer}
.esk-dn button:hover{border-color:var(--c)}
.esk-dn button:focus-visible{outline:3px solid var(--c);outline-offset:2px}
.esk-dn button[aria-pressed=true]{background:var(--c);border-color:var(--c);color:#fff}
.esk-dn ul.esk-dn-l{list-style:none;margin:0;padding:0;border-top:1px solid var(--line)}
.esk-dn ul.esk-dn-l>li{display:grid;grid-template-columns:72px minmax(0,1fr) auto;gap:2px 16px;align-items:baseline;margin:0;padding:13px 4px;border-bottom:1px solid var(--line)}
.esk-dn ul.esk-dn-l>li[hidden]{display:none}
.esk-dn-a{font-weight:700;color:var(--c);text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}
.esk-dn-n{font-weight:600;overflow-wrap:anywhere}
.esk-dn-w{white-space:nowrap;margin-right:.35em}
.esk-dn-w i{font-style:normal}
.esk-dn-w i::before{content:attr(data-l);display:inline-block;padding:0 .12em;filter:blur(.24em);-webkit-user-select:none;user-select:none}
.esk-dn-d{font-size:.88em;color:var(--soft);font-variant-numeric:tabular-nums;white-space:nowrap}
.esk-dn-m{grid-column:2/-1;margin:2px 0 0;line-height:1.5;color:#33435a;overflow-wrap:anywhere}
.esk-dn-more{margin:16px 0 0;text-align:center}
.esk-dn-c{font-size:.88em;color:var(--soft);font-variant-numeric:tabular-nums}
.esk-dn-bar .esk-dn-c{margin-left:auto}
.esk-dn-more .esk-dn-c{display:block;margin-bottom:8px}
.esk-dn-top{list-style:none;margin:0;padding:0}
.esk-dn-top li{display:flex;justify-content:space-between;gap:12px;margin:0;padding:7px 2px;border-bottom:1px solid var(--line)}
.esk-dn-top li:last-child{border-bottom:0}
@media(max-width:520px){.esk-dn ul.esk-dn-l>li{grid-template-columns:58px minmax(0,1fr) auto;column-gap:12px}}
</style>';
}

add_shortcode( 'esk_donazioni', function ( $atts ) {
	global $wpdb;
	$a    = shortcode_atts( array( 'righe' => 15 ), $atts, 'esk_donazioni' );
	$n    = max( 5, absint( $a['righe'] ) );
	$rows = $wpdb->get_results( 'SELECT data,nome,importo,valuta,messaggio FROM ' . esk_dn_table() . ' WHERE visibile=1 ORDER BY DATE(data) DESC, id DESC' );
	if ( ! $rows ) {
		return '';
	}
	$en = esk_dn_en();
	$h  = esk_dn_css() . '<div class="esk-dn" data-n="' . $n . '" data-c="' . ( $en ? 'Donations|Donations with a message|of' : 'Donazioni|Donazioni con un messaggio|di' ) . '" data-no-translation><div class="esk-dn-bar" hidden><button type="button" data-f="0" aria-pressed="true">' . ( $en ? 'All' : 'Tutte' ) . '</button><button type="button" data-f="1" aria-pressed="false">' . ( $en ? 'With a message' : 'Con un messaggio' ) . '</button><span class="esk-dn-c" aria-live="polite"></span></div><ul class="esk-dn-l">';
	foreach ( $rows as $r ) {
		$ts = strtotime( $r->data );
		$h .= '<li' . ( '' !== $r->messaggio ? ' data-m' : '' ) . '><span class="esk-dn-a">' . esc_html( esk_dn_money( $r->importo, $r->valuta ) ) . '</span><span class="esk-dn-n" translate="no" data-no-translation>' . esk_dn_public( $r->nome ) . '</span><time class="esk-dn-d" datetime="' . gmdate( 'Y-m-d', $ts ) . '">' . gmdate( $en ? 'd M Y' : 'd/m/Y', $ts ) . '</time>'
			. ( '' !== $r->messaggio ? '<p class="esk-dn-m" data-no-translation>' . convert_smilies( esc_html( $r->messaggio ) ) . '</p>' : '' ) . '</li>';
	}
	$h .= '</ul><p class="esk-dn-more" hidden><span class="esk-dn-c" aria-hidden="true"></span><button type="button">' . ( $en ? 'Show more' : 'Mostra altre' ) . '</button></p></div>';
	// Senza JavaScript si vede l'elenco intero.
	return $h . '<script>(function(){document.querySelectorAll(".esk-dn[data-n]").forEach(function(b){if(b.dataset.ok)return;b.dataset.ok=1;var s=+b.dataset.n,n=s,f=0,c=b.dataset.c.split("|"),li=[].slice.call(b.querySelectorAll(".esk-dn-l>li")),bar=b.querySelector(".esk-dn-bar"),more=b.querySelector(".esk-dn-more");function draw(){var k=0;li.forEach(function(x){var ok=!f||x.hasAttribute("data-m");if(ok)k++;x.hidden=!ok||k>n;});more.hidden=k<=n;b.querySelectorAll(".esk-dn-c").forEach(function(x){x.textContent=c[f]+" "+(k?"1-"+Math.min(k,n):"0")+" "+c[2]+" "+k;});}bar.hidden=false;bar.addEventListener("click",function(e){var t=e.target.closest("button");if(!t)return;f=+t.dataset.f;n=s;bar.querySelectorAll("button").forEach(function(x){x.setAttribute("aria-pressed",x===t);});draw();});more.addEventListener("click",function(e){if(e.target.closest("button")){n+=s*3;draw();}});draw();});})();</script>';
} );

add_shortcode( 'esk_donazioni_top', function ( $atts ) {
	global $wpdb;
	$a    = shortcode_atts( array( 'n' => 10 ), $atts, 'esk_donazioni_top' );
	$rows = $wpdb->get_results( 'SELECT nome, SUM(importo) t FROM ' . esk_dn_table() . " WHERE visibile=1 AND valuta='EUR' AND nome<>'Anonimo' GROUP BY nome ORDER BY t DESC, MAX(data) DESC" );
	$n    = max( 1, absint( $a['n'] ) );
	$min  = isset( $rows[ $n - 1 ] ) ? (float) $rows[ $n - 1 ]->t : 0; // A pari merito si mostrano tutti.
	$h    = '';
	foreach ( $rows as $r ) {
		if ( (float) $r->t < $min ) {
			break;
		}
		$h .= '<li><span class="esk-dn-n" translate="no" data-no-translation>' . esk_dn_public( $r->nome ) . '</span><span class="esk-dn-a">' . esc_html( esk_dn_money( $r->t ) ) . '</span></li>';
	}
	return $h ? esk_dn_css() . '<div class="esk-dn"><ol class="esk-dn-top">' . $h . '</ol></div>' : '';
} );

/* ---------- Bacheca ---------- */

add_action( 'admin_menu', function () {
	add_menu_page( 'Donazioni', 'Donazioni', 'manage_options', 'esk-donazioni', 'esk_dn_admin', 'dashicons-coffee', 58 );
} );

// Righe "gg/mm/aaaa;Nome;Importo;Messaggio". Reimportare lo stesso testo non crea doppioni.
function esk_dn_import( $text ) {
	global $wpdb;
	$t    = esk_dn_table();
	$seen = array();
	$new  = 0;
	$skip = 0;
	$bad  = 0;
	foreach ( preg_split( '/\R/', $text ) as $line ) {
		if ( '' === trim( $line ) || 0 === stripos( ltrim( $line, "\xEF\xBB\xBF" ), 'Data;' ) ) {
			continue;
		}
		$c = str_getcsv( $line, ';', '"', '\\' );
		if ( count( $c ) < 3 || ! preg_match( '~^(\d{2})/(\d{2})/(\d{4})$~', trim( $c[0] ), $m ) || ! checkdate( (int) $m[2], (int) $m[1], (int) $m[3] ) || (float) str_replace( ',', '.', $c[2] ) <= 0 ) {
			$bad++;
			continue;
		}
		$d    = "$m[3]-$m[2]-$m[1]";
		$nome = esk_dn_mask( $c[1] );
		$imp  = (float) str_replace( ',', '.', $c[2] );
		$key  = "$d|$nome|$imp";
		if ( ! isset( $seen[ $key ] ) ) {
			$seen[ $key ] = (int) $wpdb->get_var( $wpdb->prepare( "SELECT COUNT(*) FROM $t WHERE DATE(data)=%s AND nome=%s AND importo=%f", $d, $nome, $imp ) );
		}
		if ( $seen[ $key ] > 0 ) {
			$seen[ $key ]--;
			$skip++;
			continue;
		}
		esk_dn_add( array( 'data' => "$d 12:00:00", 'nome' => $c[1], 'importo' => $imp, 'valuta' => 'EUR', 'messaggio' => $c[3] ?? '', 'canale' => 'Archivio', 'rif' => null ) );
		$new++;
	}
	return "Aggiunte $new, già presenti $skip, righe non valide $bad.";
}

function esk_dn_admin() {
	global $wpdb;
	$t   = esk_dn_table();
	$msg = '';
	if ( 'POST' === $_SERVER['REQUEST_METHOD'] && current_user_can( 'manage_options' ) ) {
		check_admin_referer( 'esk_dn' );
		$p  = wp_unslash( $_POST );
		$do = sanitize_key( $p['do'] ?? '' );
		$id = absint( $p['id'] ?? 0 );
		if ( 'opt' === $do ) {
			$k = trim( sanitize_text_field( $p['kofi'] ?? '' ) );
			update_option( 'esk_dn', array(
				'paypal'  => sanitize_email( $p['paypal'] ?? '' ),
				'kofi'    => '' === $k ? esk_dn_opt( 'kofi' ) : $k,
				'esclusi' => sanitize_textarea_field( $p['esclusi'] ?? '' ),
			), false );
			$msg = 'Impostazioni salvate.';
		} elseif ( 'import' === $do ) {
			$msg = esk_dn_import( (string) ( $p['csv'] ?? '' ) );
		} elseif ( 'vis' === $do && $id ) {
			$wpdb->query( $wpdb->prepare( "UPDATE $t SET visibile=1-visibile, nota='' WHERE id=%d", $id ) );
			$msg = 'Fatto.';
		} elseif ( 'msg' === $do && $id ) {
			$wpdb->update( $t, array( 'messaggio' => esk_dn_clean_msg( $p['messaggio'] ?? '' ) ), array( 'id' => $id ) );
			$msg = 'Messaggio salvato.';
		} elseif ( 'del' === $do && $id ) {
			$wpdb->delete( $t, array( 'id' => $id ) );
			$msg = 'Donazione eliminata.';
		}
	}
	$rows = $wpdb->get_results( "SELECT * FROM $t ORDER BY DATE(data) DESC, id DESC" );
	$hid  = count( array_filter( $rows, function ( $r ) { return ! $r->visibile; } ) );
	$btn  = function ( $do, $id, $label, $confirm = '' ) {
		return '<button class="button button-small" name="do" value="' . $do . '"' . ( $confirm ? ' onclick="return confirm(\'' . esc_js( $confirm ) . '\')"' : '' ) . '>' . $label . '</button> ';
	};
	echo '<div class="wrap"><h1>Donazioni</h1>' . ( $msg ? '<div class="notice notice-success"><p>' . esc_html( $msg ) . '</p></div>' : '' );
	echo '<p>In elenco: <strong>' . ( count( $rows ) - $hid ) . '</strong>. Nascoste: <strong>' . (int) $hid . '</strong>.</p>';

	echo '<h2>Ricezione automatica</h2><table class="widefat striped" style="max-width:900px"><tbody>';
	echo '<tr><td><strong>PayPal</strong></td><td>' . ( esk_dn_opt( 'paypal' ) ? 'Pronta' : 'Manca l’email del conto' ) . '</td><td><code>' . esc_html( rest_url( 'esk-donazioni/v1/paypal' ) ) . '</code></td></tr>';
	echo '<tr><td><strong>Ko-fi</strong></td><td>' . ( esk_dn_opt( 'kofi' ) ? 'Pronta' : 'Manca il codice di verifica' ) . '</td><td><code>' . esc_html( rest_url( 'esk-donazioni/v1/kofi' ) ) . '</code></td></tr></tbody></table>';
	$log = (array) get_option( 'esk_dn_log', array() );
	echo '<p><strong>Ultimi avvisi ricevuti:</strong> ' . ( $log ? '' : 'nessuno, per ora.' ) . '</p>';
	if ( $log ) {
		echo '<ul style="list-style:disc;margin-left:20px">';
		foreach ( array_slice( $log, 0, 8 ) as $l ) {
			echo '<li>' . esc_html( implode( ' – ', $l ) ) . '</li>';
		}
		echo '</ul>';
	}

	echo '<h2>Elenco</h2><div style="max-height:520px;overflow:auto"><table class="widefat striped"><thead><tr><th>Data</th><th>Nome</th><th>Importo</th><th>Messaggio</th><th>Da</th><th>Stato</th></tr></thead><tbody>';
	foreach ( $rows as $r ) {
		echo '<tr' . ( $r->visibile ? '' : ' style="opacity:.6"' ) . '><td>' . esc_html( mysql2date( 'd/m/Y', $r->data ) ) . '</td><td>' . esc_html( $r->nome ) . '</td><td>' . esc_html( esk_dn_money( $r->importo, $r->valuta ) ) . '</td>';
		echo '<td><details><summary>' . ( '' === $r->messaggio ? '<em>nessuno</em>' : esc_html( $r->messaggio ) ) . '</summary><form method="post">' . wp_nonce_field( 'esk_dn', '_wpnonce', true, false ) . '<input type="hidden" name="id" value="' . (int) $r->id . '"><textarea name="messaggio" rows="2" style="width:100%">' . esc_textarea( $r->messaggio ) . '</textarea>' . $btn( 'msg', $r->id, 'Salva messaggio' ) . '</form></details></td>';
		echo '<td>' . esc_html( $r->canale ) . '</td><td><form method="post">' . wp_nonce_field( 'esk_dn', '_wpnonce', true, false ) . '<input type="hidden" name="id" value="' . (int) $r->id . '">' . ( $r->nota ? esc_html( $r->nota ) . '<br>' : '' ) . $btn( 'vis', $r->id, $r->visibile ? 'Nascondi' : 'Mostra' ) . $btn( 'del', $r->id, 'Elimina', 'Eliminare questa donazione dall’elenco?' ) . '</form></td></tr>';
	}
	echo '</tbody></table></div>';

	echo '<h2>Aggiungi a mano</h2><form method="post" style="max-width:900px">' . wp_nonce_field( 'esk_dn', '_wpnonce', true, false ) . '<p>Una donazione per riga: <code>gg/mm/aaaa;Nome Cognome;importo;messaggio</code>. Il nome viene mascherato prima di essere salvato e le righe già presenti vengono saltate.</p><textarea name="csv" rows="4" style="width:100%"></textarea><p><button class="button button-primary" name="do" value="import">Aggiungi</button></p></form>';

	echo '<h2>Impostazioni</h2><form method="post" style="max-width:900px">' . wp_nonce_field( 'esk_dn', '_wpnonce', true, false );
	echo '<p><label>Email del conto PayPal<br><input type="email" name="paypal" class="regular-text" value="' . esc_attr( esk_dn_opt( 'paypal' ) ) . '"></label></p>';
	echo '<p><label>Codice di verifica di Ko-fi (Verification token)<br><input type="password" autocomplete="off" name="kofi" class="regular-text" placeholder="' . ( esk_dn_opt( 'kofi' ) ? 'Già inserito: scrivi solo per cambiarlo' : '' ) . '"></label></p>';
	echo '<p><label>Persone da non mettere mai in elenco (nome e cognome, una per riga)<br><textarea name="esclusi" rows="5" class="large-text">' . esc_textarea( esk_dn_opt( 'esclusi' ) ) . '</textarea></label></p>';
	echo '<p><button class="button button-primary" name="do" value="opt">Salva</button></p></form></div>';
}
