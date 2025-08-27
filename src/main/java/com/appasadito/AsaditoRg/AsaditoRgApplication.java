package com.appasadito.AsaditoRg;

import com.appasadito.AsaditoRg.modelos.Locales;
import com.appasadito.AsaditoRg.modelos.Precios;
import com.appasadito.AsaditoRg.modelos.Productos;
import com.appasadito.AsaditoRg.repositorios.LocalesRepository;
import com.appasadito.AsaditoRg.repositorios.PreciosRepository;
import com.appasadito.AsaditoRg.repositorios.ProductosRepository;
import net.bytebuddy.asm.Advice;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.boot.CommandLineRunner;
import org.springframework.boot.SpringApplication;
import org.springframework.boot.autoconfigure.SpringBootApplication;
import org.springframework.context.annotation.Bean;

// Lectura de Excel
import java.io.IOException;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.File;
import java.io.FileInputStream;


// Scrapping PrecioBajo
import org.springframework.stereotype.Component;
import org.springframework.stereotype.Service;

import javax.transaction.Transactional;
import java.time.LocalDate;
import java.time.ZoneId;
import java.util.Date;
import java.util.Optional;

@SpringBootApplication

public class AsaditoRgApplication {

	public static void main(String[] args) {
		SpringApplication.run(AsaditoRgApplication.class, args);

	}

	@Bean
	public CommandLineRunner initData(LocalesRepository localrepository, ProductosRepository productorepository, PreciosRepository preciorepository){
		return (args) -> {
			if(productorepository.findAll().isEmpty()){
				String[] nombre_productos = {
						"Tapa de Asado x Kg.",
						"Vacio x Kg.",
						"Asado x Kg.",
						"Molleja x Kg.",
						"Matambre x Kg.",
						"Salchicha Parrillera x Kg.",
						"Chorizo Bombón de Carne x Kg.",
						"Chinchulin x Kg.",
				};

				for (String nombre : nombre_productos){
					Productos producto = new Productos(nombre);
					productorepository.save(producto);
				}
			}

			if(localrepository.findAll().isEmpty()){

				String[][] listado_locales = {
						{"Mercado Concentrador de la Costa", "Islas Malvinas 734", "-53.77954", "-67.71504"},
						{"Carrefour", "Av. San Martin 685", "-53.78528", "-67.70340"},
						{"Alta Performance", "Comandante Tomas Espora 799", "-53.78901", "-67.69925"},
						{"El Príncipe", "Perito Moreno 99", "-53.79047", "-67.69615"},
						{"Sur Fruit SRL", "9 de Julio 936", "-53.79064", "-67.69958"},
						{"Trelew", "J. M. Estrada 803", "-53.78548", "-67.70625"},
						{"Mercadito El Jassmin", "Geronimo Vukasovic 2885", "-53.77171", "-67.73459"},
						{"El Monumental", "Islas Malvinas 2843", "-53.78841", "-67.72614"},
						{"El Roble", "Carlos Pellegrini 158", "-53.77263", "-67.72273"},
						{"El Puente", "Provincias Unidas 898", "-53.76512", "-67.72446"},
						{"La Anonima", "Av. San Martin 1678", "-53.77872", "-67.71660"},
						{"Los Flamencos", "Rio Grande 3162", "-53.79717", "-67.75510"},
						{"El Novillito", "Enrique Arteche 1069", "-53.79853", "-67.68717"},
				};

				for (String[] local : listado_locales){
					Locales localobj = new Locales(local[0],local[1],local[2],local[3]);
					localrepository.save(localobj);
				}


			}

			//CargarDatosExcel();
			//Locales localseleccionado = new Locales();
			Productos productoseleccionado = new Productos();


			/*
			Locales localseleccionado = LocalesController;
			productoseleccionado = productorepository.getReferenceById(2);

			Precios precio = new Precios(9500);

			precio.setLocal(localseleccionado);
			precio.setProducto(productoseleccionado);

			localseleccionado.addPrecio(precio);
			productoseleccionado.addPrecio(precio);

			preciorepository.save(precio);


			 */




		};
	}

/*
	@Component
	public class PreciosInitializer implements CommandLineRunner {

		private final PreciosService preciosService;

		public PreciosInitializer(PreciosService preciosService) {
			this.preciosService = preciosService;
		}

		@Override
		public void run(String... args) throws Exception {

			String archivoExcel = "/Users/foxmcloud/IdeaProjects/AsaditoRg/src/main/java/com/appasadito/AsaditoRg/DatosPrecioBajo.xlsx"; // Ruta del archivo Excel

			try (FileInputStream fis = new FileInputStream(new File(archivoExcel))) {
				// Cargar el archivo Excel
				Workbook workbook = new XSSFWorkbook(fis);

				// Obtener una sola hoja, usando el índice (por ejemplo, la primera hoja)
				Sheet sheet = workbook.getSheetAt(0); // Esto obtiene la primera hoja

				// O si quieres acceder a una hoja por su nombre:
				// Sheet sheet = workbook.getSheet("NombreDeLaHoja");

				// Recorrer las filas de la hoja
				for (Row row : sheet) {
					// Recorrer las celdas de cada fila

					Date fecha = DateUtil.getJavaDate(row.getCell(0).getNumericCellValue());

					LocalDate fechald = fecha.toInstant()                  // Convertir a Instant
							.atZone(ZoneId.systemDefault()) // Convertir a ZonedDateTime con la zona horaria del sistema
							.toLocalDate();

					float precio = (float) row.getCell(1).getNumericCellValue();
					Integer idproducto = (int) row.getCell(2).getNumericCellValue();
					Integer idlocal = (int) row.getCell(3).getNumericCellValue();

					preciosService.crearRegistroConEntidad(idlocal, idproducto, fechald, precio);
				}

				// Cerrar el workbook para liberar recursos
				workbook.close();
				System.out.println("Se cargaron todos los registros");
			} catch (IOException e) {
				e.printStackTrace();
			}



		}
	}


	@Service
	public class PreciosService {

		@Autowired
		private LocalesRepository localrepository;

		@Autowired
		private ProductosRepository productorepository;

		@Autowired
		private PreciosRepository preciosrepository;

		@Transactional
		public void crearRegistroConEntidad(Integer localid, Integer productoid, LocalDate fecha, float precio) {
			// 1. Buscar la entidad MiEntidad por su id
			Locales localseleccionado = localrepository.findById(localid)
					.orElseThrow(() -> new RuntimeException("Entidad no encontrada"));

			Productos productoseleccionado = productorepository.findById(productoid)
					.orElseThrow(() -> new RuntimeException("Entidad no encontrada"));

			// 2. Crear el nuevo Registro
			Precios precionuevo = new Precios(precio);
			precionuevo.setLocal(localseleccionado);
			precionuevo.setProducto(productoseleccionado);
			precionuevo.setFecha(fecha);

			// 3. Guardar el nuevo registro (y la relación con MiEntidad)
			preciosrepository.save(precionuevo);
			System.out.println("Registro nuevo");
		}
	}

	/*
	public void CargarDatosExcel(){


		String archivoExcel = "/Users/foxmcloud/IdeaProjects/AsaditoRg/src/main/java/com/appasadito/AsaditoRg/DatosPrecioBajo.xlsx"; // Ruta del archivo Excel

		try (FileInputStream fis = new FileInputStream(new File(archivoExcel))) {
			// Cargar el archivo Excel
			Workbook workbook = new XSSFWorkbook(fis);

			// Obtener una sola hoja, usando el índice (por ejemplo, la primera hoja)
			Sheet sheet = workbook.getSheetAt(0); // Esto obtiene la primera hoja

			// O si quieres acceder a una hoja por su nombre:
			// Sheet sheet = workbook.getSheet("NombreDeLaHoja");

			// Recorrer las filas de la hoja
			for (Row row : sheet) {
				// Recorrer las celdas de cada fila
				System.out.println(row.getCell(0));
				System.out.println(row.getCell(1));
				System.out.println(row.getCell(2));
				System.out.println(row.getCell(3));
				for (Cell cell : row) {
					// Imprimir el valor de cada celda dependiendo de su tipo
					switch (cell.getCellType()) {
						case STRING:
							System.out.print(cell.getStringCellValue() + "\t");
							break;
						case NUMERIC:
							if (DateUtil.isCellDateFormatted(cell)) {
								// Si la celda tiene formato de fecha, obtenerla como Date
								Date fecha = DateUtil.getJavaDate(cell.getNumericCellValue());

								LocalDate fechald = fecha.toInstant()                  // Convertir a Instant
										.atZone(ZoneId.systemDefault()) // Convertir a ZonedDateTime con la zona horaria del sistema
										.toLocalDate();

								System.out.print(fechald + "\t");
							} else {
								// Si no es una fecha, imprimir el valor numérico
								System.out.print(cell.getNumericCellValue() +  "\t");
							}
							break;
						case BOOLEAN:
							System.out.print(cell.getBooleanCellValue() + "\t");
							break;
						default:
							System.out.print("null\t");
							break;
					}
				}
				System.out.println(); // Nueva línea después de cada fila
			}

			// Cerrar el workbook para liberar recursos
			workbook.close();
		} catch (IOException e) {
			e.printStackTrace();
		}
	}*/

}
