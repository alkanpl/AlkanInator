<?php
/**
 * Lustro produktow produkcji w AlkanLocal - czesc PHP (zapis przez WooCommerce).
 *
 * Wolane przez scripts/mirror_prod_to_alkanlocal.py, nie recznie:
 *   php alkanlocal_mirror.php <katalog_sklepu> <tryb> <plik_danych> [offset] [limit]
 *
 * Tryby:
 *   prepare   - brakujace atrybuty globalne, kategorie (z prod slugami), klasy wysylkowe, "Wysylka w ciagu"
 *   trash     - produkty, ktorych nie ma na produkcji, ida do kosza (plik: lista ID z produkcji)
 *   images    - zalaczniki dla plikow lezacych juz w uploads (plik: lista sciezek wzglednych)
 *   products  - tworzy (z ID z produkcji) i nadpisuje produkty (plik: JSONL)
 *   relations - Up-Sells, Cross-Sells, Produkty kompatybilne po SKU (plik: JSONL)
 *   finish    - przeliczenie licznikow terminow i czyszczenie cache
 *
 * Kazdy problem to jedna linia JSON na stdout: {"tryb":..,"id":..,"problem":..}.
 * Na koncu linia {"podsumowanie": {...}}.
 * Dziala tylko na AlkanLocal (odmawia, gdy siteurl nie jest lokalny).
 */

if ( $argc < 4 ) {
	fwrite( STDERR, "uzycie: php alkanlocal_mirror.php <katalog_sklepu> <tryb> <plik_danych> [offset] [limit]\n" );
	exit( 2 );
}

$site_root = rtrim( $argv[1], '/\\' );
$mode      = $argv[2];
$data_file = $argv[3];
$offset    = isset( $argv[4] ) ? (int) $argv[4] : 0;
$limit     = isset( $argv[5] ) ? (int) $argv[5] : 0;

$_SERVER['REQUEST_SCHEME'] = 'https';
$_SERVER['HTTP_HOST']      = 'alkanlocal.test:8443';
$_SERVER['HTTPS']          = 'on';
define( 'WP_IMPORTING', true );
require $site_root . '/wp-load.php';
require_once ABSPATH . 'wp-admin/includes/image.php';
require_once ABSPATH . 'wp-admin/includes/post.php';

$host = (string) wp_parse_url( get_option( 'siteurl' ), PHP_URL_HOST );
if ( ! preg_match( '/(\.test|localhost|127\.0\.0\.1)$/', $host ) ) {
	fwrite( STDERR, "Odmowa: siteurl ($host) nie wyglada na sklep lokalny.\n" );
	exit( 3 );
}

// Opisy z <script> JSON-LD (FAQ) maja zostac jak na produkcji.
kses_remove_filters();
wp_defer_term_counting( true );
$admins = get_users( array( 'role' => 'administrator', 'number' => 1, 'fields' => 'ID' ) );
if ( $admins ) {
	wp_set_current_user( (int) $admins[0] );
}

$stats = array();
function mirror_stat( $key, $n = 1 ) {
	global $stats;
	$stats[ $key ] = ( isset( $stats[ $key ] ) ? $stats[ $key ] : 0 ) + $n;
}
function mirror_problem( $id, $problem, $extra = array() ) {
	global $mode;
	mirror_stat( 'problemy' );
	echo wp_json_encode( array_merge( array( 'tryb' => $mode, 'id' => $id, 'problem' => $problem ), $extra ), JSON_UNESCAPED_UNICODE ) . "\n";
}
function mirror_lines( $file, $offset, $limit ) {
	$out = array();
	$fh  = fopen( $file, 'r' );
	$i   = 0;
	while ( ( $line = fgets( $fh ) ) !== false ) {
		if ( $i++ < $offset ) {
			continue;
		}
		if ( $limit && count( $out ) >= $limit ) {
			break;
		}
		$line = trim( $line );
		if ( '' !== $line ) {
			$out[] = json_decode( $line, true );
		}
	}
	fclose( $fh );
	return $out;
}
/**
 * Kolejnosc atrybutow jak na produkcji. WC_Product::set_attributes() zaczyna od kluczy, ktore produkt
 * mial wczesniej w AlkanLocal, wiec atrybuty o tej samej pozycji zostawaly w starej lokalnej kolejnosci
 * (1773 produkty przy pierwszym lustrze).
 */
function mirror_keep_attribute_order( $id, array $raw ) {
	$meta = get_post_meta( $id, '_product_attributes', true );
	if ( ! is_array( $meta ) || ! $meta ) {
		return;
	}
	$ordered = array();
	foreach ( array_keys( $raw ) as $key ) {
		if ( isset( $meta[ $key ] ) ) {
			$ordered[ $key ] = $meta[ $key ];
		}
	}
	$ordered += $meta;
	if ( array_keys( $ordered ) !== array_keys( $meta ) ) {
		update_post_meta( $id, '_product_attributes', $ordered );
		mirror_stat( 'kolejnosc atrybutow jak na produkcji' );
	}
}

/* ---------------------------------------------------------------- terminy */

$term_cache = array();
/** name => term_id dla taksonomii (dokladna nazwa wygrywa, potem bez wielkosci liter). */
function mirror_term_id( $taxonomy, $name, $slug = '' ) {
	global $term_cache;
	$name = trim( (string) $name );
	if ( '' === $name ) {
		return 0;
	}
	if ( ! isset( $term_cache[ $taxonomy ] ) ) {
		$exact = array();
		$lower = array();
		$terms = get_terms( array( 'taxonomy' => $taxonomy, 'hide_empty' => false ) );
		if ( ! is_wp_error( $terms ) ) {
			foreach ( $terms as $t ) {
				$n = html_entity_decode( $t->name, ENT_QUOTES, 'UTF-8' );
				if ( ! isset( $exact[ $n ] ) ) {
					$exact[ $n ] = (int) $t->term_id;
				}
				$k = mb_strtolower( $n );
				if ( ! isset( $lower[ $k ] ) ) {
					$lower[ $k ] = (int) $t->term_id;
				}
			}
		}
		$term_cache[ $taxonomy ] = array( 'exact' => $exact, 'lower' => $lower );
	}
	$c = &$term_cache[ $taxonomy ];
	if ( isset( $c['exact'][ $name ] ) ) {
		return $c['exact'][ $name ];
	}
	if ( isset( $c['lower'][ mb_strtolower( $name ) ] ) ) {
		return $c['lower'][ mb_strtolower( $name ) ];
	}
	$args    = $slug ? array( 'slug' => $slug ) : array();
	$created = wp_insert_term( $name, $taxonomy, $args );
	if ( is_wp_error( $created ) && $slug ) {
		$created = wp_insert_term( $name, $taxonomy );
	}
	if ( is_wp_error( $created ) ) {
		$existing = $created->get_error_data( 'term_exists' );
		if ( $existing ) {
			return (int) $existing;
		}
		mirror_problem( 0, 'nie mozna utworzyc terminu', array( 'taksonomia' => $taxonomy, 'termin' => $name, 'blad' => $created->get_error_message() ) );
		return 0;
	}
	mirror_stat( 'nowe terminy: ' . $taxonomy );
	$id                     = (int) $created['term_id'];
	$c['exact'][ $name ]    = $id;
	$c['lower'][ mb_strtolower( $name ) ] = $id;
	return $id;
}

$category_paths = null;
function mirror_category_paths() {
	global $category_paths;
	if ( null !== $category_paths ) {
		return $category_paths;
	}
	$terms  = get_terms( array( 'taxonomy' => 'product_cat', 'hide_empty' => false ) );
	$by_id  = array();
	foreach ( $terms as $t ) {
		$by_id[ $t->term_id ] = $t;
	}
	$category_paths = array();
	foreach ( $terms as $t ) {
		$parts = array();
		$x     = $t;
		$guard = 0;
		while ( $x && $guard++ < 20 ) {
			array_unshift( $parts, html_entity_decode( $x->name, ENT_QUOTES, 'UTF-8' ) );
			$x = $x->parent && isset( $by_id[ $x->parent ] ) ? $by_id[ $x->parent ] : null;
		}
		$path = implode( '>', $parts );
		if ( ! isset( $category_paths[ $path ] ) ) {
			$category_paths[ $path ] = (int) $t->term_id;
		}
	}
	return $category_paths;
}

$attachments = null;
function mirror_attachment_map() {
	global $attachments, $wpdb;
	if ( null === $attachments ) {
		$attachments = array();
		foreach ( $wpdb->get_results( "SELECT post_id, meta_value FROM {$wpdb->postmeta} WHERE meta_key = '_wp_attached_file'" ) as $r ) {
			if ( ! isset( $attachments[ $r->meta_value ] ) ) {
				$attachments[ $r->meta_value ] = (int) $r->post_id;
			}
		}
	}
	return $attachments;
}

/* ------------------------------------------------------------------ tryby */

if ( 'prepare' === $mode ) {
	$data = json_decode( file_get_contents( $data_file ), true );

	foreach ( $data['attributes'] as $a ) {
		$slug     = substr( $a['taxonomy'], 3 );
		$existing = wc_attribute_taxonomy_id_by_name( $a['taxonomy'] );
		if ( $existing ) {
			// Produkcja zmienia etykiety (np. "Konfiguracja styków (NO/NC)"), taksonomia zostaje ta sama.
			$current = wc_get_attribute( $existing );
			if ( $current && $current->name !== $a['label'] ) {
				$updated = wc_update_attribute(
					$existing,
					array(
						'name'         => $a['label'],
						'slug'         => $slug,
						'type'         => $current->type,
						'order_by'     => $current->order_by,
						'has_archives' => $current->has_archives,
					)
				);
				if ( is_wp_error( $updated ) ) {
					mirror_problem( 0, 'nie mozna zmienic etykiety atrybutu', array( 'atrybut' => $a['label'], 'blad' => $updated->get_error_message() ) );
				} else {
					mirror_stat( 'zmienione etykiety atrybutow' );
				}
			}
			continue;
		}
		$id = wc_create_attribute( array( 'name' => $a['label'], 'slug' => $slug, 'type' => 'select', 'order_by' => 'menu_order', 'has_archives' => false ) );
		if ( is_wp_error( $id ) ) {
			mirror_problem( 0, 'nie mozna utworzyc atrybutu', array( 'atrybut' => $a['label'], 'blad' => $id->get_error_message() ) );
			continue;
		}
		mirror_stat( 'nowe atrybuty' );
	}

	// Kategorie: rodzic przed dzieckiem (sciezka krotsza wczesniej).
	$cats = $data['categories'];
	usort( $cats, function ( $a, $b ) {
		return substr_count( $a['path'], '>' ) - substr_count( $b['path'], '>' );
	} );
	foreach ( $cats as $c ) {
		$paths = mirror_category_paths();
		if ( isset( $paths[ $c['path'] ] ) ) {
			continue;
		}
		$parent_path = strpos( $c['path'], '>' ) !== false ? substr( $c['path'], 0, strrpos( $c['path'], '>' ) ) : '';
		$parent      = $parent_path && isset( $paths[ $parent_path ] ) ? $paths[ $parent_path ] : 0;
		if ( $parent_path && ! $parent ) {
			mirror_problem( 0, 'brak kategorii nadrzednej', array( 'kategoria' => $c['path'] ) );
			continue;
		}
		$created = wp_insert_term( $c['name'], 'product_cat', array( 'slug' => $c['slug'], 'parent' => $parent ) );
		if ( is_wp_error( $created ) ) {
			$created = wp_insert_term( $c['name'], 'product_cat', array( 'parent' => $parent ) );
		}
		if ( is_wp_error( $created ) ) {
			mirror_problem( 0, 'nie mozna utworzyc kategorii', array( 'kategoria' => $c['path'], 'blad' => $created->get_error_message() ) );
			continue;
		}
		mirror_stat( 'nowe kategorie' );
		$category_paths[ $c['path'] ] = (int) $created['term_id'];
	}

	foreach ( $data['shipping_classes'] as $t ) {
		mirror_term_id( 'product_shipping_class', $t['name'], $t['slug'] );
	}
	if ( taxonomy_exists( 'shipping_within' ) ) {
		foreach ( $data['shipping_within'] as $t ) {
			mirror_term_id( 'shipping_within', $t['name'], $t['slug'] );
		}
	} else {
		mirror_problem( 0, 'brak taksonomii shipping_within w AlkanLocal' );
	}
}

if ( 'trash' === $mode ) {
	global $wpdb;
	$keep  = array_flip( array_map( 'intval', file( $data_file, FILE_IGNORE_NEW_LINES | FILE_SKIP_EMPTY_LINES ) ) );
	$local = $wpdb->get_col( "SELECT ID FROM {$wpdb->posts} WHERE post_type = 'product' AND post_status <> 'trash'" );
	foreach ( $local as $id ) {
		if ( isset( $keep[ (int) $id ] ) ) {
			continue;
		}
		if ( wp_trash_post( (int) $id ) ) {
			mirror_stat( 'do kosza' );
		} else {
			mirror_problem( (int) $id, 'nie mozna przeniesc do kosza' );
		}
	}
}

if ( 'images' === $mode ) {
	$rels    = array_slice( json_decode( file_get_contents( $data_file ), true ), $offset, $limit ? $limit : null );
	$map     = mirror_attachment_map();
	$uploads = wp_upload_dir();
	$thumbs  = getenv( 'MIRROR_THUMBNAILS' ) === '1';
	foreach ( $rels as $rel ) {
		if ( isset( $map[ $rel ] ) ) {
			continue;
		}
		$path = $uploads['basedir'] . '/' . $rel;
		if ( ! file_exists( $path ) ) {
			mirror_problem( 0, 'brak pliku zdjecia', array( 'plik' => $rel ) );
			continue;
		}
		$type = wp_check_filetype( basename( $path ) );
		$att  = wp_insert_attachment(
			array(
				'post_mime_type' => $type['type'] ? $type['type'] : 'image/jpeg',
				'post_title'     => preg_replace( '/\.[^.]+$/', '', wp_basename( $rel ) ),
				'post_status'    => 'inherit',
				'guid'           => $uploads['baseurl'] . '/' . $rel,
			),
			$path,
			0,
			true
		);
		if ( is_wp_error( $att ) ) {
			mirror_problem( 0, 'nie mozna dodac zalacznika', array( 'plik' => $rel, 'blad' => $att->get_error_message() ) );
			continue;
		}
		if ( $thumbs ) {
			$meta = wp_generate_attachment_metadata( $att, $path );
		} else {
			$size = wp_getimagesize( $path );
			$meta = array(
				'width'  => $size ? $size[0] : 0,
				'height' => $size ? $size[1] : 0,
				'file'   => $rel,
				'sizes'  => array(),
			);
		}
		wp_update_attachment_metadata( $att, $meta );
		$attachments[ $rel ] = $att;
		mirror_stat( 'nowe zalaczniki' );
	}
}

if ( 'create' === $mode ) {
	// Przed dodaniem zdjec: nowe zalaczniki dostalyby ID z produkcji przeznaczone dla produktow.
	global $wpdb;
	$rows      = mirror_lines( $data_file, 0, 0 );
	$max_prod  = 0;
	$to_create = array();
	foreach ( $rows as $r ) {
		$max_prod = max( $max_prod, (int) $r['id'] );
	}
	foreach ( $rows as $r ) {
		$id   = (int) $r['id'];
		$post = get_post( $id );
		if ( $post && 'product' === $post->post_type ) {
			continue;
		}
		if ( $post && 'attachment' === $post->post_type ) {
			$to_create[] = $r;
			continue;
		}
		if ( $post ) {
			mirror_problem( $id, 'ID zajete w AlkanLocal przez inny typ wpisu', array( 'typ' => $post->post_type, 'sku' => $r['sku'] ) );
			continue;
		}
		$to_create[] = $r;
	}
	foreach ( $to_create as $r ) {
		$id   = (int) $r['id'];
		$post = get_post( $id );
		if ( $post && 'attachment' === $post->post_type ) {
			// Zalacznik na ID produktu z produkcji przenosimy na nowe ID ponad wszystkimi ID produkcji.
			$new = max( (int) $wpdb->get_var( "SELECT MAX(ID) FROM {$wpdb->posts}" ), $max_prod ) + 1;
			$wpdb->update( $wpdb->posts, array( 'ID' => $new ), array( 'ID' => $id ) );
			$wpdb->update( $wpdb->postmeta, array( 'post_id' => $new ), array( 'post_id' => $id ) );
			$wpdb->update( $wpdb->postmeta, array( 'meta_value' => $new ), array( 'meta_key' => '_thumbnail_id', 'meta_value' => $id ) );
			clean_post_cache( $id );
			clean_post_cache( $new );
			mirror_stat( 'przeniesione zalaczniki' );
		}
		$created = wp_insert_post(
			array(
				'import_id'   => $id,
				'post_type'   => 'product',
				'post_status' => 'draft',
				'post_title'  => $r['title'],
			),
			true
		);
		if ( is_wp_error( $created ) || (int) $created !== $id ) {
			mirror_problem( $id, 'nie mozna utworzyc produktu z ID z produkcji', array( 'sku' => $r['sku'], 'nowe_id' => is_wp_error( $created ) ? $created->get_error_message() : $created ) );
			if ( ! is_wp_error( $created ) ) {
				wp_delete_post( $created, true );
			}
			continue;
		}
		wp_set_object_terms( $id, 'simple', 'product_type' );
		mirror_stat( 'nowe produkty' );
	}
}

if ( 'products' === $mode ) {
	$rows = mirror_lines( $data_file, $offset, $limit );
	$map  = mirror_attachment_map();
	foreach ( $rows as $r ) {
		$id   = (int) $r['id'];
		$post = get_post( $id );
		if ( $post && 'product' !== $post->post_type ) {
			mirror_problem( $id, 'ID zajete w AlkanLocal przez inny typ wpisu', array( 'typ' => $post->post_type, 'sku' => $r['sku'] ) );
			continue;
		}
		if ( ! $post ) {
			$new = wp_insert_post(
				array(
					'import_id'   => $id,
					'post_type'   => 'product',
					'post_status' => 'draft',
					'post_title'  => $r['title'],
				),
				true
			);
			if ( is_wp_error( $new ) || (int) $new !== $id ) {
				mirror_problem( $id, 'nie mozna utworzyc produktu z ID z produkcji', array( 'sku' => $r['sku'], 'nowe_id' => is_wp_error( $new ) ? $new->get_error_message() : $new ) );
				if ( ! is_wp_error( $new ) ) {
					wp_delete_post( $new, true );
				}
				continue;
			}
			wp_set_object_terms( $id, 'simple', 'product_type' );
			mirror_stat( 'nowe produkty' );
		} else {
			mirror_stat( 'zaktualizowane produkty' );
		}

		$p = wc_get_product( $id );
		if ( ! $p ) {
			mirror_problem( $id, 'wc_get_product nie zwrocil produktu', array( 'sku' => $r['sku'] ) );
			continue;
		}
		try {
			$p->set_name( $r['title'] );
			$p->set_description( $r['content'] );
			$p->set_short_description( $r['excerpt'] );
			$p->set_status( $r['status'] );
			if ( $r['slug'] ) {
				$p->set_slug( $r['slug'] );
			}
			$sku_fallback = false;
			try {
				$p->set_sku( $r['sku'] );
			} catch ( WC_Data_Exception $e ) {
				$sku_fallback = true;
			}
			$p->set_regular_price( $r['regular_price'] );
			$p->set_sale_price( $r['sale_price'] );
			if ( '' !== $r['stock'] && null !== $r['stock'] ) {
				$p->set_manage_stock( true );
				$p->set_stock_quantity( $r['stock'] );
			} else {
				$p->set_manage_stock( false );
			}
			$p->set_backorders( $r['backorders'] ? $r['backorders'] : 'no' );
			$p->set_stock_status( $r['stock_status'] ? $r['stock_status'] : 'instock' );
			$p->set_weight( $r['weight'] );
			$p->set_length( $r['length'] );
			$p->set_width( $r['width'] );
			$p->set_height( $r['height'] );
			$p->set_shipping_class_id( $r['shipping_class'] ? mirror_term_id( 'product_shipping_class', $r['shipping_class'] ) : 0 );

			$paths = mirror_category_paths();
			$cats  = array();
			foreach ( $r['categories'] as $path ) {
				if ( isset( $paths[ $path ] ) ) {
					$cats[] = $paths[ $path ];
				} else {
					mirror_problem( $id, 'brak kategorii', array( 'sku' => $r['sku'], 'kategoria' => $path ) );
				}
			}
			$p->set_category_ids( $cats );

			$tags = array();
			foreach ( $r['tags'] as $t ) {
				$tid = mirror_term_id( 'product_tag', $t[0], $t[1] );
				if ( $tid ) {
					$tags[] = $tid;
				}
			}
			$p->set_tag_ids( $tags );

			$images = array();
			foreach ( $r['images'] as $rel ) {
				if ( isset( $map[ $rel ] ) ) {
					$images[] = $map[ $rel ];
				} else {
					mirror_problem( $id, 'brak zdjecia w mediach', array( 'sku' => $r['sku'], 'plik' => $rel ) );
				}
			}
			$p->set_image_id( $images ? $images[0] : '' );
			$p->set_gallery_image_ids( array_slice( $images, 1 ) );

			$attrs = array();
			$raw   = $r['product_attributes'] ? unserialize( $r['product_attributes'], array( 'allowed_classes' => false ) ) : array();
			if ( ! is_array( $raw ) ) {
				mirror_problem( $id, 'nieczytelne Product Attributes', array( 'sku' => $r['sku'] ) );
				$raw = array();
			}
			foreach ( $raw as $a ) {
				$o = new WC_Product_Attribute();
				if ( ! empty( $a['is_taxonomy'] ) ) {
					$tax = $a['name'];
					$aid = wc_attribute_taxonomy_id_by_name( $tax );
					if ( ! $aid || ! taxonomy_exists( $tax ) ) {
						mirror_problem( $id, 'brak atrybutu globalnego', array( 'sku' => $r['sku'], 'atrybut' => $tax ) );
						continue;
					}
					$ids = array();
					foreach ( isset( $r['attributes'][ $tax ] ) ? $r['attributes'][ $tax ] : array() as $t ) {
						$tid = mirror_term_id( $tax, $t[0], $t[1] );
						if ( $tid ) {
							$ids[] = $tid;
						}
					}
					$o->set_id( $aid );
					$o->set_name( $tax );
					$o->set_options( $ids );
				} else {
					$o->set_id( 0 );
					$o->set_name( $a['name'] );
					$o->set_options( array_values( array_filter( array_map( 'trim', explode( WC_DELIMITER, (string) $a['value'] ) ), 'strlen' ) ) );
				}
				$o->set_position( (int) $a['position'] );
				$o->set_visible( ! empty( $a['is_visible'] ) );
				$o->set_variation( ! empty( $a['is_variation'] ) );
				$attrs[] = $o;
			}
			$p->set_attributes( $attrs );

			$ean_fallback = false;
			try {
				$p->set_global_unique_id( (string) $r['ean'] );
			} catch ( WC_Data_Exception $e ) {
				$ean_fallback = true;
			}
			$p->save();
			mirror_keep_attribute_order( $id, $raw );
			if ( '' !== (string) $r['sale_price'] && (string) $p->get_sale_price( 'edit' ) !== (string) $r['sale_price'] ) {
				// WooCommerce czysci promocje rowna cenie regularnej, a produkcja (ceny z Baselinkera) ja ma.
				update_post_meta( $id, '_sale_price', (string) $r['sale_price'] );
				mirror_problem( $id, 'promocja odrzucona przez WooCommerce (zapisana bez kontroli)', array( 'sku' => $r['sku'], 'promocja' => $r['sale_price'], 'cena' => $r['regular_price'] ) );
			}
			if ( $sku_fallback ) {
				// Produkcja ma powtorzone SKU (np. 001239/KOB na trzech produktach) - lustro je powtarza.
				update_post_meta( $id, '_sku', (string) $r['sku'] );
				mirror_problem( $id, 'SKU powtorzone na produkcji (zapisane bez kontroli)', array( 'sku' => $r['sku'] ) );
			}
			if ( $ean_fallback ) {
				// Produkcja ma powtorzone EAN-y (np. odcinki kabli), WooCommerce ich nie przyjmie przez setter.
				update_post_meta( $id, '_global_unique_id', (string) $r['ean'] );
				mirror_stat( 'EAN powtorzony (zapis bez kontroli)' );
			}

			if ( taxonomy_exists( 'shipping_within' ) ) {
				$within = array();
				foreach ( $r['shipping_within'] as $t ) {
					$tid = mirror_term_id( 'shipping_within', $t );
					if ( $tid ) {
						$within[] = $tid;
					}
				}
				wp_set_object_terms( $id, $within, 'shipping_within' );
			}
		} catch ( Throwable $e ) {
			mirror_problem( $id, 'blad zapisu', array( 'sku' => $r['sku'], 'blad' => $e->getMessage() ) );
		}
		clean_post_cache( $id );
	}
}

if ( 'relations' === $mode ) {
	global $wpdb;
	$rows = mirror_lines( $data_file, $offset, $limit );
	$sku  = array();
	foreach ( $wpdb->get_results( "SELECT m.post_id, m.meta_value FROM {$wpdb->postmeta} m JOIN {$wpdb->posts} p ON p.ID = m.post_id WHERE m.meta_key = '_sku' AND m.meta_value <> '' AND p.post_type = 'product' AND p.post_status <> 'trash'" ) as $x ) {
		$sku[ $x->meta_value ] = (int) $x->post_id;
	}
	$resolve = function ( $id, $list, $what ) use ( $sku ) {
		$ids = array();
		foreach ( $list as $s ) {
			if ( isset( $sku[ $s ] ) ) {
				$ids[] = $sku[ $s ];
			} else {
				mirror_problem( $id, 'nieznane SKU w ' . $what, array( 'sku_powiazania' => $s ) );
			}
		}
		return $ids;
	};
	foreach ( $rows as $r ) {
		$id = (int) $r['id'];
		$p  = wc_get_product( $id );
		if ( ! $p ) {
			continue;
		}
		$p->set_upsell_ids( $resolve( $id, $r['upsells'], 'Up-Sells' ) );
		$p->set_cross_sell_ids( $resolve( $id, $r['crosssells'], 'Cross-Sells' ) );
		$p->save();
		$compat = $resolve( $id, $r['compatible'], 'Produkty kompatybilne' );
		if ( class_exists( 'Alkan_Inator_Catalog' ) ) {
			Alkan_Inator_Catalog::set_compatible_ids( $id, $compat );
		} elseif ( $compat ) {
			update_post_meta( $id, '_alkan_compatible_product_ids', $compat );
		} else {
			delete_post_meta( $id, '_alkan_compatible_product_ids' );
		}
		mirror_stat( 'relacje' );
		clean_post_cache( $id );
	}
}

if ( 'finish' === $mode ) {
	wp_defer_term_counting( false );
	foreach ( array_merge( array( 'product_cat', 'product_tag', 'product_shipping_class', 'shipping_within' ), wc_get_attribute_taxonomy_names() ) as $tax ) {
		if ( ! taxonomy_exists( $tax ) ) {
			continue;
		}
		$ids = get_terms( array( 'taxonomy' => $tax, 'hide_empty' => false, 'fields' => 'ids' ) );
		if ( $ids && ! is_wp_error( $ids ) ) {
			wp_update_term_count_now( $ids, $tax );
		}
	}
	if ( function_exists( '_wc_term_recount' ) ) {
		_wc_term_recount( get_terms( array( 'taxonomy' => 'product_cat', 'hide_empty' => false ) ), get_taxonomy( 'product_cat' ), true, false );
		_wc_term_recount( get_terms( array( 'taxonomy' => 'product_tag', 'hide_empty' => false ) ), get_taxonomy( 'product_tag' ), true, false );
	}
	wc_delete_product_transients();
	delete_transient( 'wc_attribute_taxonomies' );
	if ( function_exists( 'rocket_clean_domain' ) ) {
		rocket_clean_domain();
	}
	wp_cache_flush();
	mirror_stat( 'zakonczone' );
}
// W pozostalych trybach liczniki terminow zostaja odroczone - przelicza je raz tryb finish.

echo wp_json_encode( array( 'podsumowanie' => $stats ), JSON_UNESCAPED_UNICODE ) . "\n";
