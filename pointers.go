package main

import (
	"fmt"
)

func PointerMain() {

	//	this file is just because I want to study pointers
	//A variable is a pie ce of storage containing a value.
	//A pointer value is the address of a variable.
	var x int = 1
	p := &x
	fmt.Println("Address of X is : ", p)

	*p = 2
	fmt.Printf("The new value of X is : %v\n", x)
	slices := make([]int, 5)
	slicePointer := &slices[0]

	fmt.Printf("The pointer of slices is %v\n", slicePointer)
	var xPrime, y int
	fmt.Printf("x is %v, y is %v\n", xPrime, y)
}

//0x16719ed24138
